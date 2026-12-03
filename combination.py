"""COMBINATION test reports (internal bench) and their scores.

One report = ONE sample in ONE condition (e.g. 'Fnom', 'Fmin Qmin'), in two formats:
  - .xlsx (sheet whose name contains 'Combi'): one row per position (code A00..E2b, z, r, phi, weight k, 1/0)
  - .txt  (bench log): '... coordonnee z : 10, coordonnee r : 15, coordonnee phi : 30 : PASS'
The .xlsx gives the FINAL verdicts (after manual retest). The .txt also contains the first automatic pass,
then the manual retests after '-------- Mode : Manuel --------'.

Scores (same rules as the bench workbook):
  score (%)       = sum(k x verdict) / sum(k) x 100      k = 4 (r <= 15 mm), 2 (r = 25 mm)
  per height      : 0 cm (group A) ... 4 cm (group E), 'Card' criteria >= 90 / 80 / 70 / 60 / 50 %
  global criteria : score >= 90 %
"""
import os
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'     # Excel XML namespace
CARD_CRITERIA = {0: 90, 1: 80, 2: 70, 3: 60, 4: 50}                    # min score (%) per height (cm)
GLOBAL_CRITERIA = 90                                                   # min global score (%)
GROUPS = 'ABCDE'                                                       # group letter per height
TXT_RE = re.compile(r'coordonn\w*\s*z\s*:\s*([\d.]+).*?coordonn\w*\s*r\s*:\s*([\d.]+).*?'
                    r'coordonn\w*\s*phi\s*:\s*([\d.]+)\s*:\s*(PASS|FAIL)', re.I)
SAMPLE_TOKEN_RE = re.compile(r'(?:^|[_\-\s])(?:S|Sample)\s*(\d+)(?=[_\-\s.]|$)', re.I)   # '_S2_', '-Sample3 '


def _height(p):
    """Height in cm of a point (z in mm)."""
    return int(round(p['z'] / 10))


def _weight(r_mm):
    """Weight k of a position: positions on the edge (r = 25 mm) count half."""
    return 2 if r_mm >= 20 else 4


@dataclass
class CombiReport:
    """One Combination report. points = [{code, z (mm), r (mm), phi (deg), k, ok}]."""
    path: str
    bench: str = 'Combi'
    condition: str = ''
    reader: str = ''                                 # cell K3 of the workbook
    sheet: str = ''                                  # name of the sheet read
    points: list = field(default_factory=list)
    retested: list = field(default_factory=list)     # (z, r, phi) retested manually
    first_score: float = None                        # score of the first pass (before retest), from the .txt

    @property
    def name(self):
        return os.path.basename(self.path)

    @staticmethod
    def _score(pts):
        k = sum(p['k'] for p in pts)
        return 100.0 * sum(p['k'] for p in pts if p['ok']) / k if k else None

    @property
    def score(self):
        return self._score(self.points)

    @property
    def score_2cm(self):
        return self._score([p for p in self.points if p['z'] <= 20])

    @property
    def per_height(self):
        """{height cm: score %}"""
        return {h: self._score([p for p in self.points if _height(p) == h])
                for h in sorted({_height(p) for p in self.points})}

    @property
    def height_ok(self):
        """{height cm: True/False} against the 'Card' criteria."""
        return {h: s >= CARD_CRITERIA.get(h, 0) for h, s in self.per_height.items()}

    @property
    def passed(self):
        return self.score is not None and self.score >= GLOBAL_CRITERIA

    @property
    def sample_mismatch(self):
        """Sample number written in the SHEET name when it differs from the one in the FILE name
        (the data was probably copied from another sample)."""
        fm = list(SAMPLE_TOKEN_RE.finditer(os.path.splitext(self.name)[0]))
        sm = re.search(r'sample\s*(\d+)', self.sheet or '', re.I)
        if fm and sm and int(fm[-1].group(1)) != int(sm.group(1)):
            return int(sm.group(1))
        return None

    @property
    def dead_heights(self):
        """Heights (cm) where ALL positions fail."""
        return [h for h in self.per_height if all(not p['ok'] for p in self.points if _height(p) == h)]


def is_combination_file(path):
    """True if the file looks like a Combination report (checked on the content, not the name)."""
    low = path.lower()
    try:
        if low.endswith('.xlsx'):
            with zipfile.ZipFile(path) as z:
                return _combi_sheet(z) is not None
        if low.endswith('.txt'):
            with open(path, encoding='latin-1', errors='ignore') as f:
                head = f.read(4000)
            return bool(TXT_RE.search(head)) or 'LANE' in head
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    return False


def condition_of(path):
    """Test condition from the file name: '..._S1_Fnom_Qmin' -> 'Fnom Qmin' (text after the last 'S<n>')."""
    stem = os.path.splitext(os.path.basename(path))[0]
    tokens = list(SAMPLE_TOKEN_RE.finditer(stem))
    rest = stem[tokens[-1].end():] if tokens else stem
    return ' '.join(t for t in re.split(r'[_\s]+', rest) if t) or stem


def _code(z_mm, r_mm, phi):
    """Position code like the workbook ('B11'), rebuilt from the .txt: group + ring + angle (display only)."""
    g = GROUPS[min(int(round(z_mm / 10)), 4)]
    ring = 0 if r_mm == 0 else (7 if r_mm < 10 else (1 if r_mm < 20 else 2))
    return '%s%d%s' % (g, ring, '0123456789ab'[int(round(phi / 30)) % 12] if r_mm else '0')


def _combi_sheet(z):
    """(name, xml path) of the first sheet whose name contains 'Combi', or None."""
    rid_attr = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    target = {r.get('Id'): r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
    for sh in wb.iter(NS + 'sheet'):
        if 'combi' in (sh.get('name') or '').lower():
            t = target.get(sh.get(rid_attr), '').lstrip('/')
            return sh.get('name'), (t if t.startswith('xl/') else 'xl/' + t)
    return None


def _read_xlsx(path):
    """Combination sheet -> ({row: {column: value}}, reader, sheet name). Formulas are not recalculated."""
    with zipfile.ZipFile(path) as z:
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            shared = [''.join(t.text or '' for t in si.iter(NS + 't'))
                      for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(NS + 'si')]
        sheet_name, sheet_xml = _combi_sheet(z)
        root = ET.fromstring(z.read(sheet_xml))
    rows = {}
    for c in root.iter(NS + 'c'):
        col, row = re.match(r'([A-Z]+)(\d+)', c.get('r')).groups()     # 'G12' -> 'G', 12
        v, inline = c.find(NS + 'v'), c.find(NS + 'is')
        if c.get('t') == 's' and v is not None:                         # shared string
            val = shared[int(v.text)]
        elif c.get('t') == 'inlineStr' and inline is not None:
            val = ''.join(t.text or '' for t in inline.iter(NS + 't'))
        elif v is not None:                                             # number (or cached formula value)
            try:
                val = float(v.text)
            except (TypeError, ValueError):
                val = v.text
        else:
            continue
        rows.setdefault(int(row), {})[col] = val
    return rows, str(rows.get(3, {}).get('K', '') or ''), sheet_name


def _read_txt(path):
    """Bench log -> ordered list of (z, r, phi, ok): automatic pass then manual retests."""
    with open(path, encoding='latin-1', errors='ignore') as f:
        return [(float(m.group(1)), float(m.group(2)), float(m.group(3)), m.group(4).upper() == 'PASS')
                for m in TXT_RE.finditer(f.read())]


def parse_combination(path):
    """Read a Combination report (.xlsx preferred, .txt otherwise) -> CombiReport.

    The .txt with the same name, when present, is always used for the retests and the first-pass score.
    xlsx columns: A code, B z (mm), D r (mm), E phi (deg), F weight k, G verdict (1 = PASS), from row 6.
    """
    rep = CombiReport(path, condition=condition_of(path))
    stem = os.path.splitext(path)[0]
    xlsx, txt = stem + '.xlsx', stem + '.txt'
    if path.lower().endswith('.txt') and os.path.isfile(xlsx):
        path = xlsx
    log = _read_txt(txt) if os.path.isfile(txt) else []
    if path.lower().endswith('.xlsx'):
        rows, rep.reader, rep.sheet = _read_xlsx(path)
        for r in sorted(rows):
            d = rows[r]
            code = str(d.get('A', '')).strip()
            if r < 6 or not re.fullmatch(r'[A-E]\w{2}', code) or 'G' not in d:
                continue
            rep.points.append(dict(code=code, z=float(d.get('B', 0) or 0), r=float(d.get('D', 0) or 0),
                                   phi=float(d.get('E', 0) or 0), k=float(d.get('F', 0) or 0),
                                   ok=float(d['G']) >= 0.5))
    else:
        last = {(z, r, phi): ok for z, r, phi, ok in log}          # a retest overwrites the first pass
        for (z, r, phi), ok in last.items():
            rep.points.append(dict(code=_code(z, r, phi), z=z, r=r, phi=phi, k=_weight(r), ok=ok))
    if log:
        first, count = {}, {}
        for z, r, phi, ok in log:
            first.setdefault((z, r, phi), ok)
            count[(z, r, phi)] = count.get((z, r, phi), 0) + 1
        rep.retested = [k for k, n in count.items() if n > 1]
        k_tot = sum(_weight(r) for (z, r, phi) in first)
        rep.first_score = 100.0 * sum(_weight(r) for (z, r, phi), ok in first.items() if ok) / k_tot if k_tot else None
    return rep
