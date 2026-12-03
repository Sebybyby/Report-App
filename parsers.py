"""Read the EMVCo PICC analog test reports and return their raw data (no calculation here).

Supported files:
  - FIME    : Word report (.docx)
  - Keolabs : PDF report (.pdf), text extracted with pdftotext
  - FIME exported as PDF (best effort: verdicts + FDT only)
  - Combination (internal bench): .xlsx / .txt, see combination.py

Every EMVCo parser returns a Report:
    verdicts : {(test, pos): verdict}       e.g. ('CA131', '013') -> 'PASS' / 'FAIL' / 'INC' / 'ENV' / 'NA'
    lma      : {pos: {'min', 'max', 'mean', 'lim'}}   CA131, in mV
    fdt      : [ {cmd: [values in 1/fc]} ]  one dict per CA144 run
    cab      : {pos: {'picc', 'picc2', 'r'}}           CAB111, pos '000' / '100' / '200'
    fails    : [(test, pos, message)]       failure messages
    fdt_raw  : {key: [values in 1/fc]}      every FDTA,PICC value found (ATQA_AC, I-BLOCK_APDU1...)
    info     : misc (number of tests, DUT name)
"""
import os
import re
import shutil
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field

from combination import parse_combination

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'   # Word XML namespace
FDT_CMDS = ['ATQA', 'ACTIVATION', 'I-BLOCK', 'SWTX1', 'SWTX2']        # CA144 commands we keep
FDT_TOL_MAX = 5.424   # FDT window width in 1/fc (FDTmax = FDTmin + 0.4 us)


@dataclass
class Report:
    """Content of ONE report file (one run)."""
    path: str
    bench: str                                      # 'FIME' or 'Keolabs'
    verdicts: dict = field(default_factory=dict)
    lma: dict = field(default_factory=dict)
    fdt: list = field(default_factory=list)
    cab: dict = field(default_factory=dict)
    fails: list = field(default_factory=list)
    fdt_raw: dict = field(default_factory=dict)
    info: dict = field(default_factory=dict)

    @property
    def name(self):
        return os.path.basename(self.path)


def norm_verdict(v):
    """Raw verdict text -> 'PASS', 'FAIL', 'INC', 'ENV', 'NA', or None if the test was not executed."""
    v = (v or '').strip().upper()
    if v.startswith('PASS'):
        return 'PASS'
    if v.startswith('FAIL'):
        return 'FAIL'
    if v.startswith('INC') or 'NOT_TERMINATED' in v or 'NOT TERMINATED' in v:
        return 'INC'
    if v.startswith('ENV'):
        return 'ENV'
    if v.startswith('NOT APPLICABLE') or v in ('NA', 'N/A'):
        return 'NA'
    if v.startswith('UNEXECUTED') or v.startswith('NOT EXECUTED'):
        return None
    return v or None


def _num(s):
    """'1,167.507' -> 1167.507 (commas and non-breaking spaces are removed)."""
    return float(s.replace(',', '').replace('\u202f', '').replace('\xa0', ''))


# =========================================================================== FIME (.docx)
def _docx_blocks(path):
    """Word document -> ordered list of ('p', text) paragraphs and ('t', rows) tables."""
    body = ET.fromstring(zipfile.ZipFile(path).read('word/document.xml')).find(W + 'body')

    def txt(e):
        return ''.join(t.text or '' for t in e.iter(W + 't'))

    out = []
    for el in body:
        if el.tag == W + 'p' and txt(el).strip():
            out.append(('p', txt(el).strip()))
        elif el.tag == W + 'tbl':
            out.append(('t', [[txt(tc).strip() for tc in tr.findall(W + 'tc')] for tr in el.iter(W + 'tr')]))
    return out


def parse_fime_docx(path):
    """FIME Word report -> Report.

    The report has a global results table ('| n | Name | Description | Result') and, for each test, a
    'Test Code | CAxxx' table followed by a details table whose header starts with 'ZRF'.
    """
    rep = Report(path, 'FIME')
    current_test = None
    for kind, rows in _docx_blocks(path):
        if kind != 't' or not rows:
            continue
        hdr = [c.lower() for c in rows[0]]
        if len(hdr) >= 4 and hdr[1] == 'name' and hdr[-1] == 'result':         # global results table
            for r in rows[1:]:
                m = re.match(r'^(CAB?\d{3})\.(\d{3})$', r[1].strip())
                v = norm_verdict(r[-1]) if m else None
                if v:
                    rep.verdicts[(m.group(1), m.group(2))] = v
            continue
        for r in rows:                                                          # 'Test Code | CA131'
            if len(r) >= 2 and r[0].lower() == 'test code':
                current_test = r[1].strip()
        if hdr and hdr[0] == 'zrf' and 'comment' in hdr:                        # details table
            pos = None
            for r in rows[1:]:
                if re.fullmatch(r'\d{3}', r[0].strip()):
                    pos = r[0].strip()
                if len(r) >= 6 and r[5].strip().upper().startswith('FAIL'):
                    msg = (r[3].strip() + ' -> ' if r[3].strip() not in ('', '-') else '') + r[4].strip()
                    if (current_test, pos, msg) not in rep.fails:
                        rep.fails.append((current_test, pos, msg))
            if current_test == 'CA131':
                _fime_lma(rep, rows)
            elif current_test == 'CA144':
                _fime_fdt(rep, rows)
            elif current_test == 'CAB111':
                _fime_cab(rep, rows)
    rep.info['tests'] = len(rep.verdicts)
    return rep


def _fime_lma(rep, rows):
    """CA131: 'Minimum/Maximum/Average: x mV' in the last column, 'Minimum limit: x mV' in column 3.
    When a position has several attempts, the last attempt with measurements wins."""
    cur = None
    for r in rows[1:]:
        if re.fullmatch(r'\d{3}', r[0].strip()):
            cur = r[0].strip()
        if not cur:
            continue
        d = {}
        for key, lab in (('min', 'Minimum'), ('max', 'Maximum'), ('mean', 'Average')):
            m = re.search(lab + r':\s*([\d.,]+)\s*mV', r[-1])
            if m:
                d[key] = _num(m.group(1))
        if d:
            lim = rep.lma.get(cur, {}).get('lim')
            rep.lma[cur] = d
            if lim is not None:
                d['lim'] = lim
        if len(r) > 3 and cur in rep.lma and 'lim' not in rep.lma[cur]:
            ml = re.search(r'Minimum limit:\s*([\d.,]+)\s*mV', r[3])
            if ml:
                rep.lma[cur]['lim'] = _num(ml.group(1))


CAB_FIME_RE = [('picc2', re.compile(r'ΔVSense,PICC2\s*=\s*(-?[\d.,]+)\s*mV\s*$', re.I)),
               ('picc', re.compile(r'ΔVSense,PICC\s*=\s*(-?[\d.,]+)\s*mV\s*$', re.I)),
               ('r', re.compile(r'ΔVSense,R\s*=\s*(-?[\d.,]+)\s*$', re.I))]


def _fime_cab(rep, rows):
    """CAB111: a non-empty column 2 starts a new attempt; column 4 holds 'ΔVSense,PICC = x mV'...
    The last attempt with measurements wins."""
    cur, att = None, None
    for r in rows[1:]:
        if re.fullmatch(r'\d{3}', r[0].strip()):
            cur = r[0].strip()
        if len(r) > 2 and r[2].strip():
            att = {}
        if not cur or att is None or len(r) < 5:
            continue
        for key, rx in CAB_FIME_RE:
            m = rx.search(r[4].strip())
            if m:
                att[key] = _num(m.group(1))
                rep.cab[cur] = att
                break


def _fime_fdt(rep, rows):
    """CA144: column 3 = 'FDTA,PICC,ATQA', column 4 = 'FDTA,PICC,ATQA = 1171.9 1/fc'. One run per table."""
    run = {}
    for r in rows[1:]:
        if len(r) < 5:
            continue
        m = re.match(r'FDTA,PICC,([A-Za-z0-9\-]+)', r[3])
        if not m or m.group(1).upper() not in FDT_CMDS:
            continue
        mv = re.search(r'FDTA,PICC,[A-Za-z0-9\-]+\s*=\s*([\d.,]+)\s*1/fc', r[4])
        if mv:
            run.setdefault(m.group(1).upper(), []).append(_num(mv.group(1)))
        for k, v in re.findall(r'FDTA,PICC,([A-Za-z0-9_\-]+)\s*=\s*([\d.,]+)\s*1/fc', r[4]):
            rep.fdt_raw.setdefault(k.upper(), []).append(_num(v))
    if run:
        rep.fdt.append(run)


# =========================================================================== Keolabs (.pdf)
def find_pdftotext():
    """pdftotext.exe: app 'bin' folder, then PATH, then the Git for Windows folders."""
    for c in (os.path.join(os.path.dirname(os.path.abspath(__file__)), 'bin', 'pdftotext.exe'),
              shutil.which('pdftotext'),
              os.path.expandvars(r'%LOCALAPPDATA%\Programs\Git\mingw64\bin\pdftotext.exe'),
              r'C:\Program Files\Git\mingw64\bin\pdftotext.exe',
              r'C:\Program Files (x86)\Git\mingw64\bin\pdftotext.exe'):
        if c and os.path.isfile(c):
            return c
    raise RuntimeError("pdftotext not found (install Git for Windows or copy pdftotext.exe "
                       "into the app 'bin' folder).")


def pdf_text(path):
    """Raw text of a PDF ('-raw' keeps the reading order: one report line = one text line)."""
    out = subprocess.run([find_pdftotext(), '-raw', '-enc', 'UTF-8', path, '-'], capture_output=True,
                         creationflags=0x08000000 if os.name == 'nt' else 0)   # no console window
    if out.returncode != 0:
        raise RuntimeError('pdftotext failed: ' + out.stderr.decode(errors='ignore'))
    return out.stdout.decode('utf-8', errors='ignore')


TEST_HDR = re.compile(r'^(CAB111|CA1\d{2})(\s|$)')                    # test title: 'CA131 ...'
POS_RE = re.compile(r'position = \[(\d{3})\]')                         # old format: 'position = [013]'
VERD_RE = re.compile(r'^(PASS|FAIL|INC|ENV|NA)\b')                     # verdict at start of line
BREADCRUMB_RE = re.compile(r'→\s*(\d{3})\s*→')                         # 'Type A Tests → 010 → ...'
INLINE_VERD_RE = re.compile(r'\s(PASS|FAIL|INC|ENV|NA)\s+—'            # '... (z,0,0) PASS — — —'
                            r'|^(?:CAB111|CA1\d{2})\s+(PASS|FAIL|INC|ENV|NA)\b')   # 'CA134 PASS ...'
RESULT_HDR_RE = re.compile(r'^(CAB111|CA1\d{2})\.\[(\d{3})\]')         # Results section: 'CA131.[013]'
FDT_KEO_RE = re.compile(r'FDTA,PICC,([A-Z0-9_\-]+)\s*:\s*([\d.]+)\s*/fc')


def parse_keolabs_pdf(path, text=None):
    """Keolabs PDF report -> Report. Handles the different layouts of the Keolabs software versions.

    The PDF has a 'Results' section (summary per test/position) then a 'Details' section (one block per
    test) ending with 'Back to general results'.
    """
    rep = Report(path, 'Keolabs')
    text = text if text is not None else pdf_text(path)
    lines = [l.rstrip() for l in text.splitlines()]

    # ---- sections ('Details' usually appears twice: the Results part stops before the 2nd one)
    det_idx = [i for i, l in enumerate(lines) if l.strip() == 'Details']
    res_start = next((i for i, l in enumerate(lines) if l.strip() == 'Results'), 0)
    res_end = det_idx[1] if len(det_idx) > 1 else (det_idx[0] if det_idx else len(lines))
    results = '\n'.join(lines[res_start:res_end])
    det_end = next((i for i in range(res_end, len(lines)) if lines[i].strip() == 'Back to general results'),
                   len(lines))

    # ---- verdicts (Details section)
    # Position from the breadcrumb ('→ 010 →'): the FIRST verdict after the test title is kept.
    # Position from 'position = [010]' (old format): the LAST verdict is kept (INC attempts come first).
    test, pos, ctx, got, last_wins = None, None, None, True, False
    det_lma, lma_vals = {}, []
    for l in lines[res_end:det_end]:
        s = l.strip()
        mb = BREADCRUMB_RE.search(s)
        if mb:
            ctx, test = mb.group(1), None
            continue
        m = TEST_HDR.match(s)
        if m:
            test, pos, got, lma_vals, last_wins = m.group(1), ctx, False, [], False
            mi = INLINE_VERD_RE.search(s)
            if mi and pos:
                rep.verdicts[(test, pos)] = norm_verdict(mi.group(1) or mi.group(2))
                got = True
            continue
        if not test:
            continue
        mp = POS_RE.search(s)
        if mp:
            pos, got, lma_vals, last_wins = mp.group(1), False, [], True
            continue
        if test == 'CA131' and pos and len(lma_vals) < 3:           # Max, Min, Mean (mV) in the details
            lma_vals += [float(x) for x in re.findall(r'([\d.]+)\s*mV', s)]
            if len(lma_vals) >= 3:
                det_lma[pos] = {'max': lma_vals[0], 'min': lma_vals[1], 'mean': lma_vals[2]}
        mv = VERD_RE.match(s)
        if mv and pos and (last_wins or not got):
            rep.verdicts[(test, pos)] = norm_verdict(mv.group(1))
            got = True

    # Fallback: verdicts of the Results section ('CA131.[013]' then the verdict a few lines below),
    # only for positions missing from the Details.
    cur = None
    for l in lines[res_start:res_end]:
        s = l.strip()
        mr = RESULT_HDR_RE.match(s)
        if mr:
            cur = (mr.group(1), mr.group(2))
            continue
        mv = VERD_RE.match(s)
        if mv and cur:
            rep.verdicts.setdefault(cur, norm_verdict(mv.group(1)))
            cur = None

    # CAB111: one script covers z = 0, 1, 2 -> copied on positions 000 / 100 / 200 (FAIL if any FAIL)
    cab = [v for (t, p), v in rep.verdicts.items() if t == 'CAB111']
    if cab:
        v = 'FAIL' if 'FAIL' in cab else cab[-1]
        for k in [k for k in rep.verdicts if k[0] == 'CAB111']:
            del rep.verdicts[k]
        for p in ('000', '100', '200'):
            rep.verdicts[('CAB111', p)] = v

    # ---- LMA CA131 (3 possible layouts)
    m = re.search(r'CA131\.\[\d{3}\](.*?)(?=\nCA13[2-4]\.\[|\nCA14\d\.\[|\Z)', results, re.S)
    if m:                                    # '[pos]' followed by three 'mV' values: Max, Min, Mean
        for pm in re.finditer(r'\[(\d{3})\][^\d\n]*\n?\s*([\d.]+)\s*mV.*?([\d.]+)\s*mV.*?([\d.]+)\s*mV',
                              m.group(1), re.S):
            rep.lma[pm.group(1)] = {'max': float(pm.group(2)), 'min': float(pm.group(3)),
                                    'mean': float(pm.group(4))}
    if not rep.lma:                          # one block per position: 'Maximum = x mV ... Average = x mV'
        for bm in re.finditer(r'CA131\.\[(\d{3})\](.*?)(?=\nCA\w{3,4}\.\[|\Z)', results, re.S):
            d = {}
            for key, lab in (('max', 'Maximum'), ('min', 'Minimum'), ('mean', 'Average')):
                vm = re.search(lab + r'\s*=\s*([\d.]+)\s*mV', bm.group(2))
                if vm:
                    d[key] = float(vm.group(1))
            if 'min' in d:
                rep.lma[bm.group(1)] = d
    if not rep.lma and det_lma:              # no position in Results: values read in the Details
        rep.lma = det_lma

    # ---- FDT CA144: a run starts at 'ACTIVATION'. I-BLOCK_n / SWTXn_n are stored under their base name.
    run = None
    for mf in FDT_KEO_RE.finditer(results):
        key, val = mf.group(1), float(mf.group(2))
        if key == 'ACTIVATION' or run is None:
            run = {}
            rep.fdt.append(run)
        base = key.split('_')[0]
        if key in ('ATQA', 'ACTIVATION') or (base in ('I-BLOCK', 'SWTX1', 'SWTX2') and '_' in key):
            run.setdefault(base, []).append(val)
        rep.fdt_raw.setdefault(key, []).append(val)
    rep.fdt = [r for r in rep.fdt if r]

    # ---- failure messages ('RESULT - Test CA131 : FAIL -> ...'), once per message type
    seen = set()
    for mf in re.finditer(r'RESULT - Test ([^\s:]+)\s*:\s*FAIL\s*->\s*([^\n]+)', text):
        key = (mf.group(1), re.sub(r'[\d.]+', '#', mf.group(2)))
        if key not in seen:
            seen.add(key)
            rep.fails.append((mf.group(1), None, mf.group(2).strip()))

    # ---- CAB111 values: z = 0/1/2 -> position '000'/'100'/'200'; the first value found wins
    for key, rx in (('picc', r'ΔVSENSE, PICC, z=(\d)\s*:\s*(-?[\d.]+)\s*mV'),
                    ('picc2', r'Delta_VSense_EMV_TEST_PICC_2_\((\d)rf\)\s*:\s*(-?[\d.]+)\s*mV'),
                    ('r', r'ΔVSENSE, R, z=(\d)\s*:\s*(-?[\d.]+)')):
        for m in re.finditer(rx, text):
            rep.cab.setdefault(m.group(1) + '00', {}).setdefault(key, float(m.group(2)))
    for d in rep.cab.values():               # R recomputed (the PDF rounds it to 3 decimals)
        if d.get('picc') is not None and d.get('picc2'):
            d['r'] = d['picc'] / d['picc2']

    m = re.search(r'DUT Identification\s+(.+)', text)
    if m:
        rep.info['dut'] = m.group(1).strip()
    rep.info['tests'] = len(rep.verdicts)
    return rep


# =========================================================================== FIME exported as PDF
def parse_fime_text(path, text):
    """Approximate reading of a FIME report exported as PDF: verdicts and FDT only (all FDT in one run)."""
    rep = Report(path, 'FIME')
    for m in re.finditer(r'\b(CAB?\d{3})\.(\d{3})\b.*?\b(PASSED|FAILED|INCONCLUSIVE|NOT APPLICABLE)\b', text, re.S):
        if len(m.group(0)) < 400:            # too long = verdict of another test
            rep.verdicts.setdefault((m.group(1), m.group(2)), norm_verdict(m.group(3)))
    for m in re.finditer(r'FDTA,PICC,(ATQA|ACTIVATION|I-Block|SWTX1|SWTX2)\s*=\s*([\d.,]+)\s*1/fc', text):
        if not rep.fdt:
            rep.fdt.append({})
        rep.fdt[0].setdefault(m.group(1).upper(), []).append(_num(m.group(2)))
    return rep


# =========================================================================== entry point
def parse_report(path):
    """Pick the right parser from the file extension (and the PDF content)."""
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.txt'):
        return parse_combination(path)
    if ext == '.docx':
        return parse_fime_docx(path)
    if ext == '.pdf':
        text = pdf_text(path)
        if 'EMVCo PICC Level 1 Analogue Campaign' in text or 'Report Maker' in text:
            return parse_keolabs_pdf(path, text)
        return parse_fime_text(path, text)
    raise ValueError('Unsupported format: ' + ext + ' (expected FIME .docx or Keolabs .pdf)')


def fdt_margin(value):
    """FDT margin vs the closest nominal FDT (n*128 + 20 or n*128 + 84, in 1/fc).
    Returns (n, last_bit, margin) with last_bit = 0 (offset 20) or 1 (offset 84)."""
    best = None
    for last_bit, off in ((0, 20), (1, 84)):
        n = round((value - off) / 128)
        marg = value - (n * 128 + off)
        if best is None or abs(marg) < abs(best[2]):
            best = (n, last_bit, marg)
    return best
