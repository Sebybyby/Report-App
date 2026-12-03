"""Lecture des rapports de TESTS COMBINATION (banc interne) et calcul des scores.

Un rapport = UN sample dans UNE condition (ex. 'Fnom', 'Fmin Qmin'), fourni en deux formats :
  - .xlsx (feuille 'Combi') : une ligne par position (code A00..E2b, z, r, phi, poids k, PASS=1 / FAIL=0) ;
  - .txt  (journal du banc)  : "... coordonne z : 10, coordonnee r : 15, coordonnee phi : 30 : PASS".
Le .xlsx est lu en priorite (sans librairie externe : un .xlsx est un zip de fichiers XML) ; le .txt sert de
secours. Les formules du classeur ne sont pas calculees (fichier genere par le banc), les scores sont donc
recalcules ici avec les MEMES regles que le classeur :

  score (%)       = somme(k x verdict) / somme(k) x 100        k = 4 (r <= 15 mm), 2 (r = 25 mm)
  score global    = toutes les positions
  score 'up to 2cm' = hauteurs 0, 1 et 2 cm
  score par hauteur : 0 cm (groupe A) ... 4 cm (groupe E)
  criteres 'Card' par hauteur : >= 90 / 80 / 70 / 60 / 50 %  (0 / 1 / 2 / 3 / 4 cm)
  critere global du rapport type : score global >= 90 %

Retests : le journal .txt contient le passage automatique puis, apres '-------- Mode : Manuel --------', les
positions retestees a la main. Le .xlsx donne le verdict FINAL (apres retest). Le .txt permet de compter les
positions retestees et de calculer le score du PREMIER passage (avant retest).
"""
import os
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

# Espace de noms XML du format SpreadsheetML (.xlsx) : prefixe devant chaque nom de balise lu.
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
# Seuil minimum (%) par hauteur (cm) selon la colonne 'Card' du classeur.
CARD_CRITERIA = {0: 90, 1: 80, 2: 70, 3: 60, 4: 50}
# Seuil minimum (%) du score global.
GLOBAL_CRITERIA = 90
# Lettre de groupe par hauteur : index 0 = 0 cm ('A') ... index 4 = 4 cm ('E').
GROUPS = 'ABCDE'
# Ligne d'un journal .txt : "coordonnee z : X, coordonnee r : Y, coordonnee phi : Z : PASS|FAIL".
# Tolerant aux variantes d'accents / casse ('coordonn\w*') et au texte intermediaire (.*?).
TXT_RE = re.compile(r'coordonn\w*\s*z\s*:\s*([\d.]+).*?coordonn\w*\s*r\s*:\s*([\d.]+).*?'
                    r'coordonn\w*\s*phi\s*:\s*([\d.]+)\s*:\s*(PASS|FAIL)', re.I)
# Numero de sample dans un nom de fichier ou de feuille : '_S2_', '-Sample3 ', etc.
SAMPLE_TOKEN_RE = re.compile(r'(?:^|[_\-\s])(?:S|Sample)\s*(\d+)(?=[_\-\s.]|$)', re.I)


@dataclass
class CombiReport:
    """Un rapport Combination (un sample, une condition).

    Attributs :
        path        : chemin du fichier lu (.xlsx de preference)
        bench       : toujours 'Combi' (banc interne, distinct de FIME / Keolabs)
        condition   : condition deduite du nom de fichier (ex. 'Fnom Qmin')
        reader      : valeur de la cellule K3 du classeur (nom de l'operateur / lecteur)
        sheet       : nom de la feuille lue
        points      : liste de dict {code, z (mm), r (mm), phi (deg), k (poids), ok (bool)}
        retested    : positions (z, r, phi) passees en retest manuel (apparaissent 2 fois dans le .txt)
        first_score : score (%) du premier passage, avant retest (calcule depuis le .txt seulement)

    Les proprietes (score, score_2cm, per_height, height_ok, passed, dead_heights) sont calculees
    a la volee a partir de points.
    """
    path: str
    bench: str = 'Combi'
    condition: str = ''
    reader: str = ''
    sheet: str = ''                                  # nom de la feuille lue (ex. 'Combi', 'WPVC_Fmax_Qnom_Combi')
    points: list = field(default_factory=list)
    retested: list = field(default_factory=list)     # positions (z, r, phi) retestees manuellement
    first_score: float = None                        # score du premier passage (avant retest), si .txt dispo

    @property
    def name(self):
        """Nom du fichier."""
        return os.path.basename(self.path)

    # ----------------------------------------------------------------- scores (memes regles que le classeur)
    def _score(self, pts):
        """Score (%) d'une liste de positions : somme(k x verdict) / somme(k) x 100 (None si vide).

        ok vaut True/False ; le booleen est traite comme 1/0 dans la somme ponderee.
        Le poids k depend du rayon (voir _weight) : les positions r=25 mm pesent moitie moins.
        """
        k = sum(p['k'] for p in pts)
        return 100.0 * sum(p['k'] for p in pts if p['ok']) / k if k else None

    @property
    def score(self):
        """Score global (%) sur toutes les positions."""
        return self._score(self.points)

    @property
    def score_2cm(self):
        """Score (%) des hauteurs 0 a 2 cm."""
        return self._score([p for p in self.points if p['z'] <= 20])

    @property
    def per_height(self):
        """{hauteur cm: score %} pour chaque hauteur testee.

        La hauteur est z (mm) / 10 arrondi : z = 0, 10, 20, 30, 40 mm -> 0 a 4 cm.
        """
        out = {}
        for h in sorted({int(round(p['z'] / 10)) for p in self.points}):
            out[h] = self._score([p for p in self.points if int(round(p['z'] / 10)) == h])
        return out

    @property
    def height_ok(self):
        """{hauteur cm: True/False} selon les criteres 'Card' du classeur."""
        return {h: s >= CARD_CRITERIA.get(h, 0) for h, s in self.per_height.items()}

    @property
    def passed(self):
        """Verdict global : score >= 90 % (critere du rapport type)."""
        return self.score is not None and self.score >= GLOBAL_CRITERIA

    @property
    def sample_mismatch(self):
        """Numero de sample cite dans le nom de la FEUILLE s'il differe de celui du FICHIER (ex. fichier
        '..._S2_...' mais feuille '..._Sample3_Combi' : donnees probablement copiees d'un autre sample)."""
        fm = list(SAMPLE_TOKEN_RE.finditer(os.path.splitext(self.name)[0]))
        sm = re.search(r'sample\s*(\d+)', self.sheet or '', re.I)
        if fm and sm and int(fm[-1].group(1)) != int(sm.group(1)):
            return int(sm.group(1))
        return None

    @property
    def dead_heights(self):
        """Hauteurs (cm) ou TOUTES les positions echouent (ex. 'All positions fail at 4cm')."""
        return [h for h in self.per_height
                if all(not p['ok'] for p in self.points if int(round(p['z'] / 10)) == h)]


def is_combination_file(path):
    """True si le fichier ressemble a un rapport Combination (.xlsx avec feuille 'Combi' ou .txt du banc).

    Detection par contenu, pas par nom. Pour un .txt, on ne lit que les 4000 premiers caracteres
    (ligne de coordonnees ou mot 'LANE' en-tete du journal). Toute erreur d'E/S ou de zip = False.
    """
    low = path.lower()
    try:
        if low.endswith('.xlsx'):
            with zipfile.ZipFile(path) as z:
                return _combi_sheet(z) is not None
        if low.endswith('.txt'):
            # latin-1 : le journal du banc n'est pas en UTF-8 ; errors='ignore' evite le plantage.
            with open(path, encoding='latin-1', errors='ignore') as f:
                head = f.read(4000)
            return bool(TXT_RE.search(head)) or 'LANE' in head
    except (OSError, KeyError, zipfile.BadZipFile):
        return False
    return False


def condition_of(path):
    """Condition de test d'apres le nom du fichier : '..._S1_Fnom_Qmin' -> 'Fnom Qmin'.

    Prend le texte qui suit le DERNIER jeton 'S<n>' / 'Sample<n>' du nom, puis remplace les
    '_' par des espaces. Sans jeton sample, le nom complet sans extension est renvoye.
    """
    stem = os.path.splitext(os.path.basename(path))[0]
    m = None
    for m in SAMPLE_TOKEN_RE.finditer(stem):
        pass   # on garde le dernier match (le 'm' de la derniere iteration)
    rest = stem[m.end():] if m else stem
    return ' '.join(t for t in re.split(r'[_\s]+', rest) if t) or stem


def _weight(r_mm):
    """Poids k d'une position selon le rayon r (mm) : 2 pour r >= 20 mm, 4 sinon.

    Regle du classeur du banc : les positions du bord (r = 25 mm) comptent deux fois moins.
    """
    return 2 if r_mm >= 20 else 4


def _code(z_mm, r_mm, phi):
    """Code de position facon classeur (ex. 'B11') quand il faut le reconstruire depuis le .txt.

    Format : lettre de groupe (hauteur, A..E) + chiffre d'anneau + caractere d'angle.
    Anneau : 0 si r = 0 ; 7 si r < 10 mm ; 1 si r < 20 mm ; 2 sinon.
    Angle : indice 0..11 (phi / 30 deg) code en '0'..'9','a','b' ; position centrale -> '0'.
    Le code n'est qu'un libelle : il sert a l'affichage, pas au calcul du score.
    """
    g = GROUPS[min(int(round(z_mm / 10)), 4)]
    ring = 0 if r_mm == 0 else (7 if r_mm < 10 else (1 if r_mm < 20 else 2))
    return '%s%d%s' % (g, ring, '0123456789ab'[int(round(phi / 30)) % 12] if r_mm else '0')


def _combi_sheet(z):
    """(nom, chemin XML) de la feuille Combination d'un classeur ouvert : premiere feuille dont le nom contient
    'Combi' ('Combi', 'WPVC_Fmax_Qnom_Combi'...). None si aucune.

    Un .xlsx est un zip : workbook.xml liste les feuilles (nom + r:id) et workbook.xml.rels
    fait le lien r:id -> fichier XML de la feuille (parfois chemin relatif, parfois absolu '/xl/...').
    """
    # Attribut r:id de la balise <sheet>, qui vit dans l'espace de noms 'relationships'.
    rid_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    target = {r.get('Id'): r.get('Target') for r in rels}
    for sh in wb.iter(NS + 'sheet'):
        if 'combi' in (sh.get('name') or '').lower():
            t = target.get(sh.get(rid_ns), '').lstrip('/')
            return sh.get('name'), (t if t.startswith('xl/') else 'xl/' + t)
    return None


def _read_xlsx(path):
    """Lit la feuille Combination : retourne (lignes {ligne: {colonne: valeur}}, lecteur, nom de la feuille).

    Format SpreadsheetML : une cellule <c r="B12" t="..."> contient <v> (valeur) ou <is> (texte
    inline). t="s" = index dans sharedStrings.xml (texte partage) ; t="inlineStr" = texte direct ;
    sans t = nombre (ou formule dont la valeur en cache est dans <v>). Les formules NE sont PAS
    recalculees : on lit la valeur deja enregistree par le banc.
    """
    with zipfile.ZipFile(path) as z:
        # Table des textes partages, indexee par position (utilisee quand t="s").
        shared = []
        if 'xl/sharedStrings.xml' in z.namelist():
            for si in ET.fromstring(z.read('xl/sharedStrings.xml')).iter(NS + 'si'):
                shared.append(''.join(t.text or '' for t in si.iter(NS + 't')))
        sheet_name, sheet_xml = _combi_sheet(z)
        root = ET.fromstring(z.read(sheet_xml))
    rows = {}
    for c in root.iter(NS + 'c'):
        ref = c.get('r')                                    # adresse Excel, ex. 'G12'
        # Decoupe 'G12' -> colonne 'G', ligne 12. Une cellule sans 'r' ferait planter re.match.
        col, row = re.match(r'([A-Z]+)(\d+)', ref).groups()
        v = c.find(NS + 'v')
        is_ = c.find(NS + 'is')
        if c.get('t') == 's' and v is not None:
            val = shared[int(v.text)]
        elif c.get('t') == 'inlineStr' and is_ is not None:
            val = ''.join(t.text or '' for t in is_.iter(NS + 't'))
        elif v is not None:
            try:
                val = float(v.text)
            except (TypeError, ValueError):
                val = v.text
        else:
            continue
        rows.setdefault(int(row), {})[col] = val
    reader = str(rows.get(3, {}).get('K', '') or '')
    return rows, reader, sheet_name


def _read_txt(path):
    """Journal .txt -> liste ordonnee de (z, r, phi, ok) : passage automatique puis retests manuels."""
    with open(path, encoding='latin-1', errors='ignore') as f:
        return [(float(m.group(1)), float(m.group(2)), float(m.group(3)), m.group(4).upper() == 'PASS')
                for m in TXT_RE.finditer(f.read())]


def parse_combination(path):
    """Lit un rapport Combination (.xlsx de preference, sinon .txt) -> CombiReport.

    Logique :
      - si on recoit un .txt et qu'un .xlsx de meme nom existe, on lit le .xlsx (verdict final) ;
      - le .txt homonyme, s'il existe, sert toujours au calcul des retests et du premier passage ;
      - lecture .xlsx : lignes >= 6, code de position [A-E]xx, colonne G = verdict (1 = PASS) ;
        colonnes utilisees : A code, B z (mm), D r (mm), E phi (deg), F poids k, G verdict ;
      - lecture .txt seul : on garde le DERNIER verdict de chaque position (apres retest manuel).
    """
    rep = CombiReport(path, condition=condition_of(path))
    stem = os.path.splitext(path)[0]
    xlsx, txt = stem + '.xlsx', stem + '.txt'
    if path.lower().endswith('.txt') and os.path.isfile(xlsx):
        path = xlsx                                         # meme test : le .xlsx est plus complet
    log = _read_txt(txt) if os.path.isfile(txt) else []
    if path.lower().endswith('.xlsx'):
        rows, rep.reader, rep.sheet = _read_xlsx(path)
        for r in sorted(rows):
            d = rows[r]
            code = str(d.get('A', '')).strip()
            # Lignes d'en-tete (< 6) et lignes sans code de position valide sont ignorees.
            # Le verdict 'G' est un nombre : >= 0.5 => PASS (1), sinon FAIL (0).
            if r < 6 or not re.fullmatch(r'[A-E]\w{2}', code) or 'G' not in d:
                continue
            rep.points.append(dict(code=code, z=float(d.get('B', 0) or 0), r=float(d.get('D', 0) or 0),
                                   phi=float(d.get('E', 0) or 0), k=float(d.get('F', 0) or 0),
                                   ok=float(d['G']) >= 0.5))
    else:
        last = {}                                           # dernier resultat de chaque position (retests)
        for z, r, phi, ok in log:
            last[(z, r, phi)] = ok                          # un retest ecrase le premier passage
        for (z, r, phi), ok in last.items():
            rep.points.append(dict(code=_code(z, r, phi), z=z, r=r, phi=phi, k=_weight(r), ok=ok))
    # Retests et score du premier passage, d'apres le journal (le .txt garde les deux passages).
    # 'retested' = positions apparaissant plus d'une fois ; first_score = score sans les retests.
    if log:
        first, count = {}, {}
        for z, r, phi, ok in log:
            first.setdefault((z, r, phi), ok)
            count[(z, r, phi)] = count.get((z, r, phi), 0) + 1
        rep.retested = [k for k, n in count.items() if n > 1]
        k_tot = sum(_weight(r) for (z, r, phi) in first)
        rep.first_score = 100.0 * sum(_weight(r) for (z, r, phi), ok in first.items() if ok) / k_tot if k_tot else None
    return rep
