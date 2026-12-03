"""Parseurs des rapports EMVCo PICC analogiques.

- FIME   : rapport Word (.docx) "EMVCo Contactless PICC analog tests - Validation Report"
- Keolabs: rapport PDF "EMVCo PICC Level 1 Analogue Campaign" (extraction via pdftotext)

Chaque parseur renvoie un objet Report :
    verdicts : {(test, pos): verdict}   test ex 'CA131', pos ex '013', verdict PASS/FAIL/INC/ENV/NA
    lma      : {pos: {'min':..,'max':..,'mean':..}}   (CA131, en mV)
    fdt      : liste d'executions CA144, chacune {cmd: [valeurs en 1/fc]}
    cab      : {pos: {'picc':.., 'picc2':.., 'r':..}}   (CAB111, mV ; pos '000' / '100' / '200')

Le fichier ne fait aucun calcul de correlation : il extrait seulement les donnees brutes
de chaque rapport. La fonction parse_report choisit le parseur selon l'extension et,
pour les PDF, selon le texte extrait (Keolabs ou FIME exporte en PDF).
"""
import os
import re
import shutil
import subprocess
import zipfile
import xml.etree.ElementTree as ET  # lecture du XML interne du .docx (word/document.xml)
from dataclasses import dataclass, field

# Espace de noms XML de WordprocessingML : toutes les balises Word sont prefixees par ce namespace
# dans ElementTree ('{ns}p', '{ns}tbl', '{ns}t'...).
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

# Commandes NFC/ISO14443 dont on releve les FDT (CA144) : ATQA, ACTIVATION, I-BLOCK, S(WTX)1 et S(WTX)2.
FDT_CMDS = ['ATQA', 'ACTIVATION', 'I-BLOCK', 'SWTX1', 'SWTX2']


@dataclass
class Report:
    """Contenu utile d'UN rapport (un run) : verdicts, LMA, FDT, CAB111, echecs (voir en-tete du module).

    Attributs :
        path      : chemin complet du fichier source.
        bench     : banc d'origine, 'FIME' ou 'Keolabs'.
        verdicts  : {(test, pos): verdict normalise} ; test ex 'CA131', pos ex '013'.
        lma       : {pos: {'min', 'max', 'mean', 'lim'}} en mV (CA131).
        fdt       : une entree par execution CA144, chacune {cmd: [valeurs /fc]}.
        cab       : {pos: {'picc', 'picc2', 'r'}} en mV (CAB111).
        fails     : [(test, position, message)] lignes en echec pour le rapport d'evaluation.
        fdt_raw   : {cle: [valeurs /fc]} toutes les valeurs FDTA,PICC brutes.
        info      : metadonnees diverses (nombre de tests, identification du DUT...).
    """
    path: str
    bench: str                      # 'FIME' ou 'Keolabs'
    verdicts: dict = field(default_factory=dict)
    lma: dict = field(default_factory=dict)
    fdt: list = field(default_factory=list)
    cab: dict = field(default_factory=dict)
    fails: list = field(default_factory=list)      # [(test, position, message)] lignes en echec
    fdt_raw: dict = field(default_factory=dict)    # {'ATQA_AC': [1171.9, ...], ...} valeurs FDT brutes (/fc)
    info: dict = field(default_factory=dict)

    @property
    def name(self):
        """Nom du fichier du rapport (sans le dossier), utilise dans les libelles de l'IHM."""
        return os.path.basename(self.path)


def norm_verdict(v):
    """Normalise un verdict brut en code court.

    Parametre :
        v : texte du verdict tel qu'il apparait dans le rapport ('PASSED', 'Inconclusive',
            'NOT_TERMINATED', 'Not applicable', 'Unexecuted'...), ou None.
    Retour :
        'PASS', 'FAIL', 'INC' (inconclusif / non termine), 'ENV', 'NA', None si le test
        n'a pas ete execute, ou le texte nettoye en majuscules si le format est inconnu.
    Piege : 'NOT APPLICABLE' ne commence pas par 'NA' ; c'est pourquoi le test
    'NOT APPLICABLE' est explicite. Les verdicts 'NOT_TERMINATED' sont classes INC.
    """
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
    """Convertit un nombre formate en float.

    Gere le separateur de milliers anglais ('1,167.507' -> 1167.507), l'espace fine insecable
    (U+202F) et l'espace insecable (U+00A0) utilises par les exports. Attention : la virgule
    est supprimee sans distinction, donc une virgule decimale a la francaise ('12,5') serait
    lue comme 125.
    """
    return float(s.replace(',', '').replace('\u202f', '').replace('\xa0', ''))


# --------------------------------------------------------------------------- FIME
def _docx_tables(path):
    """Lit le document Word et le decoupe en blocs ordonnes.

    Parametre :
        path : chemin du fichier .docx (une archive ZIP).
    Retour :
        liste de tuples dans l'ordre du document : ('p', texte) pour un paragraphe non vide,
        ('t', lignes) pour un tableau, ou lignes = liste de listes de cellules (texte stripe).

    Format : un .docx est une archive ZIP ; le contenu est dans 'word/document.xml'. Le corps
    (<w:body>) contient des <w:p> (paragraphes) et des <w:tbl> (tableaux) ; chaque tableau a des
    <w:tr> (lignes) qui contiennent des <w:tc> (cellules). Le texte visible est dans les
    <w:t>, eventuellement fragmentes en plusieurs runs : on concatene donc tous les <w:t>.
    """
    z = zipfile.ZipFile(path)
    root = ET.fromstring(z.read('word/document.xml'))
    body = root.find(W + 'body')

    def txt(e):
        """Texte complet d'un element Word (concatenation des <w:t>)."""
        return ''.join(t.text or '' for t in e.iter(W + 't'))

    out = []  # liste de (type, contenu) dans l'ordre : ('p', str) / ('t', rows)
    for el in body:
        if el.tag == W + 'p':
            t = txt(el).strip()
            if t:
                out.append(('p', t))
        elif el.tag == W + 'tbl':
            rows = []
            # el.iter() parcourt aussi les lignes des tableaux imbriques : celles-ci peuvent
            # donc apparaitre deux fois (piege, non corrige).
            for tr in el.iter(W + 'tr'):
                rows.append([txt(tc).strip() for tc in tr.findall(W + 'tc')])
            out.append(('t', rows))
    return out


def parse_fime_docx(path):
    """Lit un rapport FIME (.docx) et renvoie un Report.

    Parametre :
        path : chemin du fichier .docx FIME.
    Retour :
        Report (bench='FIME') avec verdicts, lma, fdt, cab, fails, fdt_raw remplis.

    Structure attendue : un tableau de resultats global dont l'en-tete contient '| n | Name |
    ... | Result' (lignes 'CA131.013' ou 'CAB111.000' -> verdict), suivi de tableaux de details
    par test, identifies par une ligne 'Test Code | CAXXX' qui precede le tableau (en-tete
    commencant par 'ZRF' et contenant 'Comment').
    """
    rep = Report(path, 'FIME')
    blocks = _docx_tables(path)
    # Le test courant est donne par le paragraphe/tableau 'Test Code' qui precede les
    # tableaux de details : il sert a savoir a quel test appartiennent les lignes suivantes.
    current_test = None
    for kind, content in blocks:
        if kind != 't':
            continue
        rows = content
        if not rows:
            continue
        hdr = [c.lower() for c in rows[0]]   # en-tete du tableau, en minuscules
        # Tableau de resultats global : | n | Name | Description | Result
        # Colonne 1 = 'CA131.013' ou 'CAB111.000' ; la derniere colonne = verdict.
        if len(hdr) >= 4 and hdr[1] == 'name' and hdr[-1] == 'result':
            for r in rows[1:]:
                m = re.match(r'^(CAB?\d{3})\.(\d{3})$', r[1].strip())
                if m:
                    v = norm_verdict(r[-1])
                    if v:
                        rep.verdicts[(m.group(1), m.group(2))] = v
            continue
        # Info generale d'un test : | Test Code | CA131  (mise a jour du test courant)
        for r in rows:
            if len(r) >= 2 and r[0].lower() == 'test code':
                current_test = r[1].strip()
        # Tableau de details : en-tete 'ZRF ... Comment'. Une ligne de position a le numero
        # a 3 chiffres seul dans la premiere colonne ; les lignes suivantes (sans numero)
        # appartiennent a la meme position. Colonne 5 = statut, 3/4 = message d'echec.
        if hdr and hdr[0] == 'zrf' and 'comment' in hdr:
            pos = None
            for r in rows[1:]:
                if re.fullmatch(r'\d{3}', r[0].strip()):
                    pos = r[0].strip()
                if len(r) >= 6 and r[5].strip().upper().startswith('FAIL'):
                    # message = 'colonne 3 -> colonne 4' si la colonne 3 n'est pas vide/'-'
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
    """Remplit rep.lma (CA131) a partir d'un tableau de details FIME.

    Parametres :
        rep  : Report en cours de remplissage (modifie en place).
        rows : lignes du tableau (la premiere ligne est l'en-tete, ignoree).
    Format : la derniere colonne contient 'Minimum: x mV', 'Maximum: x mV', 'Average: x mV' ;
    la colonne 3 peut contenir 'Minimum limit: x mV' (limite LMA, stockee dans 'lim').

    Une position peut avoir plusieurs tentatives (Attempt 1 INCONCLUSIVE, Attempt 2 PASS...) :
    la derniere tentative avec des mesures est retenue (chaque tentative ecrase la precedente).
    """
    cur = None   # position courante (ligne de position, sans numero sur les lignes suivantes)
    for r in rows[1:]:
        pos = r[0].strip()
        if re.fullmatch(r'\d{3}', pos):
            cur = pos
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


# Motifs des mesures CAB111 dans la colonne 5 du rapport FIME. 'PICC2' est teste avant 'PICC'
# par precaution (l'egalite '\s*=' qui suit 'PICC' empeche deja un faux positif). Le 'Δ' est le
# caractere grec delta ; l'ancre '$' impose que la mesure termine la cellule.
CAB_FIME_RE = [('picc2', re.compile(r'ΔVSense,PICC2\s*=\s*(-?[\d.,]+)\s*mV\s*$', re.I)),
               ('picc', re.compile(r'ΔVSense,PICC\s*=\s*(-?[\d.,]+)\s*mV\s*$', re.I)),
               ('r', re.compile(r'ΔVSense,R\s*=\s*(-?[\d.,]+)\s*$', re.I))]


def _fime_cab(rep, rows):
    """Remplit rep.cab (CAB111) a partir d'un tableau de details FIME.

    Parametres :
        rep  : Report en cours de remplissage (modifie en place).
        rows : lignes du tableau (en-tete ignoree).
    Format : la colonne 3 non vide ouvre une nouvelle tentative ; la colonne 5 contient les
    mesures 'ΔVSense,PICC = x mV', 'ΔVSense,PICC2 = x mV', 'ΔVSense,R = x'.
    Plusieurs tentatives possibles : la derniere tentative contenant des mesures est retenue.
    """
    cur, att = None, None   # position courante ; dictionnaire de la tentative courante
    for r in rows[1:]:
        pos = r[0].strip()
        if re.fullmatch(r'\d{3}', pos):
            cur = pos
        if len(r) > 2 and r[2].strip():          # nouvelle tentative (remise a zero des mesures)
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
    """Remplit rep.fdt et rep.fdt_raw (CA144) a partir d'un tableau de details FIME.

    Parametres :
        rep  : Report en cours de remplissage (modifie en place).
        rows : lignes du tableau (en-tete ignoree).
    Format : colonne 4 = critere ('FDTA,PICC,ATQA' ou 'FDTA,PICC,I-Block_1...'),
    colonne 5 = resultat contenant 'FDTA,PICC,XXX = 1171.9 1/fc'.
    Une seule execution (un dictionnaire) est ajoutee a rep.fdt par tableau.
    """
    run = {}   # {commande : [valeurs]} pour CE tableau (une execution CA144)
    for r in rows[1:]:
        if len(r) < 5:
            continue
        crit, res = r[3], r[4]
        m = re.match(r'FDTA,PICC,([A-Za-z0-9\-]+)', crit)
        if not m:
            continue
        cmd = m.group(1).upper()
        if cmd not in FDT_CMDS:   # on ne garde que les commandes du resume (pas les I-BLOCK_n...)
            continue
        mv = re.search(r'FDTA,PICC,[A-Za-z0-9\-]+\s*=\s*([\d.,]+)\s*1/fc', res)
        if mv:
            run.setdefault(cmd, []).append(_num(mv.group(1)))
        # Toutes les valeurs brutes de la cellule (ex. 'FDTA,PICC,ATQA_AC = ...' ou I-Block_1)
        # vont dans fdt_raw, cle en majuscules.
        for k, v in re.findall(r'FDTA,PICC,([A-Za-z0-9_\-]+)\s*=\s*([\d.,]+)\s*1/fc', res):
            rep.fdt_raw.setdefault(k.upper(), []).append(_num(v))
    if run:
        rep.fdt.append(run)


# --------------------------------------------------------------------------- Keolabs
def find_pdftotext():
    """Localise l'executable pdftotext (poppler) necessaire a la lecture des PDF Keolabs.

    Retour :
        chemin du premier pdftotext.exe trouve.
    Exception :
        RuntimeError si aucun executable n'est trouve.
    Ordre de recherche : app/bin (version portable, livree avec l'appli), PATH, puis les
    emplacements usuels de Git for Windows (qui embarque pdftotext).
    """
    cands = [os.path.join(os.path.dirname(os.path.abspath(__file__)), 'bin', 'pdftotext.exe'),  # version portable
             shutil.which('pdftotext'),
             os.path.expandvars(r'%LOCALAPPDATA%\Programs\Git\mingw64\bin\pdftotext.exe'),
             r'C:\Program Files\Git\mingw64\bin\pdftotext.exe',
             r'C:\Program Files (x86)\Git\mingw64\bin\pdftotext.exe']
    for c in cands:
        if c and os.path.isfile(c):
            return c
    raise RuntimeError("pdftotext introuvable (installer Git for Windows ou copier "
                       "pdftotext.exe dans le dossier 'bin' de l'appli).")


def pdf_text(path):
    """Extrait le texte brut d'un PDF avec pdftotext.

    Parametre :
        path : chemin du fichier .pdf.
    Retour :
        texte complet en str (UTF-8, erreurs de decodage ignorees).
    Exception :
        RuntimeError si pdftotext est introuvable ou echoue.
    Option '-raw' : conserve l'ordre du flux de texte du PDF (une ligne du rapport = une ligne
    de sortie), ce que les expressions regulieres Keolabs attendent. '-' envoie la sortie sur stdout.
    """
    exe = find_pdftotext()
    flags = 0x08000000 if os.name == 'nt' else 0  # CREATE_NO_WINDOW : pas de fenetre console sous Windows
    out = subprocess.run([exe, '-raw', '-enc', 'UTF-8', path, '-'],
                         capture_output=True, creationflags=flags)
    if out.returncode != 0:
        raise RuntimeError('pdftotext a echoue : ' + out.stderr.decode(errors='ignore'))
    return out.stdout.decode('utf-8', errors='ignore')


# Expressions reguliers du format Keolabs (texte produit par pdftotext -raw).
TEST_HDR = re.compile(r'^(CAB111|CA1\d{2})(\s|$)')            # titre de test : "CA131" ou "CAB111" en debut de ligne
POS_RE = re.compile(r'position = \[(\d{3})\]')                 # ancien format : "Parameters : position = [013]"
VERD_RE = re.compile(r'^(PASS|FAIL|INC|ENV|NA)\b')             # verdict en debut de ligne
BREADCRUMB_RE = re.compile(r'→\s*(\d{3})\s*→')                       # "Type A Tests → 010 → ..."  (fil d'Ariane)
INLINE_VERD_RE = re.compile(r'\s(PASS|FAIL|INC|ENV|NA)\s+—'            # "... Position (z,0,0) PASS — — —"
                            r'|^(?:CAB111|CA1\d{2})\s+(PASS|FAIL|INC|ENV|NA)\b')   # "CA134 PASS PICCAnswer..."
RESULT_HDR_RE = re.compile(r'^(CAB111|CA1\d{2})\.\[(\d{3})\]')         # section Results : "CA131.[013]"


def parse_keolabs_pdf(path, text=None):
    """Lit un rapport Keolabs (.pdf) et renvoie un Report (bench='Keolabs').

    Parametres :
        path : chemin du PDF (utilise seulement pour Report.path).
        text : texte deja extrait par pdf_text ; si None, le PDF est relu.
    Retour :
        Report avec verdicts, lma, fdt, fdt_raw, cab, fails, info['dut'].

    Plusieurs mises en forme existent selon la version du logiciel Keolabs ; toutes sont gerees :
      - verdicts : section Details (position par fil d'Ariane '-> 010 ->' ou
        'position = [010]'), complete par la section Results ('CA131.[013] ... PASS') ;
      - LMA : tableau, blocs par position ou valeurs des Details ;
      - FDT : 'FDTA,PICC,XXX : valeur /fc' (valeur eventuellement a la ligne) ;
      - CAB111, messages d'echec du journal ('Test X : FAIL -> ...').

    Structure du PDF : le rapport contient une section 'Results' (synthese par test/position)
    puis une section 'Details' (un bloc par test), repetee ; 'Back to general results' marque
    la fin de la section Details. Les sections sont reperees par des lignes ne contenant que
    le mot-cle.
    """
    rep = Report(path, 'Keolabs')
    text = text if text is not None else pdf_text(path)
    lines = [l.rstrip() for l in text.splitlines()]

    # ---- sections
    # 'Details' est suppose apparaitre deux fois dans le PDF (hypothese de mise en page a verifier
    # sur un rapport reel) : res_end = le 2e 'Details' (ou le 1er s'il n'y en a qu'un), et la
    # partie Results s'arrete juste avant. Ce decoupage est heuristique.
    det_idx = [i for i, l in enumerate(lines) if l.strip() == 'Details']
    res_start = next((i for i, l in enumerate(lines) if l.strip() == 'Results'), 0)
    res_end = det_idx[1] if len(det_idx) > 1 else (det_idx[0] if det_idx else len(lines))
    results = '\n'.join(lines[res_start:res_end])
    det_start = res_end
    det_end = next((i for i in range(det_start, len(lines))
                    if lines[i].strip() == 'Back to general results'), len(lines))

    # ---- verdicts par position (section Details)
    # La position d'un test est donnee, selon la version du rapport :
    #   - par le fil d'Ariane de la section : "Type A Tests -> 010 -> Signal interface PCD to PICC tests"
    #   - et/ou par "Parameters : position = [010]" sous le titre du test.
    # Choix du verdict :
    #   - position venant de "position = [xxx]" (ancien format, plusieurs positions par test) : DERNIER verdict
    #     lu pour cette position (les tentatives INC precedent le verdict final) ;
    #   - position venant du fil d'Ariane (une section par position) : verdict GLOBAL du test, c.-a-d. le
    #     premier verdict apres le titre ("PASS — — — —"), eventuellement sur la ligne du titre.
    # Variables d'etat de la boucle :
    #   test      : test courant (CAx..), None tant qu'aucun titre de test n'a ete vu ;
    #   pos       : position courante ; ctx = position issue du fil d'Ariane (format 2) ;
    #   got       : True des qu'un verdict a ete enregistre pour (test, pos) ;
    #   last_wins : True si la position vient de 'position = [xxx]' (on garde le DERNIER verdict) ;
    #   lma_vals  : valeurs Max/Min/Mean collectees dans les details de CA131.
    test, pos, ctx, got, last_wins = None, None, None, True, False
    det_lma, lma_vals = {}, []
    for l in lines[det_start:det_end]:
        s = l.strip()
        mb = BREADCRUMB_RE.search(s)
        if mb:                      # nouvelle section de position (fil d'Ariane) : le test est reinitialise
            ctx = mb.group(1)
            test = None
            continue
        m = TEST_HDR.match(s)
        if m:                       # titre d'un test : on repart de zero pour ce test
            test, pos, got, lma_vals, last_wins = m.group(1), ctx, False, [], False
            # verdict eventuellement sur la meme ligne que le titre ("CA134 PASS PICCAnswer...")
            mi = INLINE_VERD_RE.search(s)
            if mi and pos:
                rep.verdicts[(test, pos)] = norm_verdict(mi.group(1) or mi.group(2))
                got = True
            continue
        if not test:
            continue
        mp = POS_RE.search(s)
        if mp:                      # ancien format : position donnee par 'position = [xxx]'
            pos, got, lma_vals, last_wins = mp.group(1), False, [], True
            continue
        if test == 'CA131' and pos and len(lma_vals) < 3:      # Max, Min, Mean (en mV) dans les details
            lma_vals += [float(x) for x in re.findall(r'([\d.]+)\s*mV', s)]
            if len(lma_vals) >= 3:
                det_lma[pos] = {'max': lma_vals[0], 'min': lma_vals[1], 'mean': lma_vals[2]}
        # Verdict en debut de ligne. Si last_wins : chaque verdict ecrase le precedent (les
        # tentatives INC viennent avant le verdict final). Sinon : seul le PREMIER verdict compte.
        mv = VERD_RE.match(s)
        if mv and pos and (last_wins or not got):
            rep.verdicts[(test, pos)] = norm_verdict(mv.group(1))
            got = True
    # secours : verdicts de la section Results ("CA131.[013] ... PASS") pour les positions dont le verdict
    # n'apparait pas dans les Details (saut de page dans le PDF)
    # Secours : la section Results donne "CA131.[013]" puis, quelques lignes plus loin, le verdict.
    # setdefault : on ne remplace pas un verdict deja lu dans Details.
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
    # CAB111 Keolabs : un seul script couvrant z = 0, 1, 2. On le recopie sur les trois
    # positions 000 / 100 / 200 ; FAIL si l'une des lectures est en echec.
    cab = [v for (t, p), v in rep.verdicts.items() if t == 'CAB111']
    if cab:
        v = 'FAIL' if 'FAIL' in cab else cab[-1]
        for k in [k for k in rep.verdicts if k[0] == 'CAB111']:
            del rep.verdicts[k]
        for p in ('000', '100', '200'):
            rep.verdicts[('CAB111', p)] = v

    # ---- LMA CA131 (section Results)
    # Bloc = texte entre 'CA131.[xxx]' et le prochain en-tete CA132..CA134 / CA14x ou la fin.
    # Dans ce bloc, chaque '[pos]' suivi de trois 'mV' donne Max, Min, Mean dans cet ordre.
    m = re.search(r'CA131\.\[\d{3}\](.*?)(?=\nCA13[2-4]\.\[|\nCA14\d\.\[|\Z)', results, re.S)
    if m:
        blk = m.group(1)
        for pm in re.finditer(r'\[(\d{3})\][^\d\n]*\n?\s*([\d.]+)\s*mV.*?([\d.]+)\s*mV.*?([\d.]+)\s*mV',
                              blk, re.S):
            rep.lma[pm.group(1)] = {'max': float(pm.group(2)), 'min': float(pm.group(3)),
                                    'mean': float(pm.group(4))}
    if not rep.lma:
        # autre format Keolabs : un bloc par position (libelles explicites Maximum/Minimum/Average)
        #   CA131.[010] ... Vpp : Maximum = 29.077 mV - Pass  Minimum = 28.74 mV - Pass  Average = 28.91 mV
        for bm in re.finditer(r'CA131\.\[(\d{3})\](.*?)(?=\nCA\w{3,4}\.\[|\Z)', results, re.S):
            d = {}
            for key, lab in (('max', 'Maximum'), ('min', 'Minimum'), ('mean', 'Average')):
                vm = re.search(lab + r'\s*=\s*([\d.]+)\s*mV', bm.group(2))
                if vm:
                    d[key] = float(vm.group(1))
            if 'min' in d:
                rep.lma[bm.group(1)] = d
    if not rep.lma and det_lma:
        # format "Positions" : Results sans position (CA131.NoneNoneNone) -> valeurs lues dans les Details
        rep.lma = det_lma

    # ---- FDT CA144 (section Results, une execution par bloc ATQA..SWTX)
    # la valeur peut etre sur la meme ligne que la cle ou sur la ligne suivante, '/fc' aussi
    # (le \s* de la regex accepte les sauts de ligne). Une execution commence par la cle
    # 'ACTIVATION' : on ouvre alors un nouveau dictionnaire 'run'. Les cles I-BLOCK_n / SWTX1_n
    # sont rangees sous leur base (I-BLOCK, SWTX1, SWTX2) ; ATQA_AC n'est PAS rangee ici
    # (elle n'est que dans fdt_raw). Les blocs vides sont retires en fin de boucle.
    run = None
    for mf in re.finditer(r'FDTA,PICC,([A-Z0-9_\-]+)\s*:\s*([\d.]+)\s*/fc', results):
        key, val = mf.group(1), float(mf.group(2))
        if key == 'ACTIVATION':           # debut d'une nouvelle execution
            run = {}
            rep.fdt.append(run)
        if run is None:                   # premiere valeur sans ACTIVATION : on ouvre quand meme un bloc
            run = {}
            rep.fdt.append(run)
        base = key.split('_')[0]
        if key in ('ATQA', 'ACTIVATION') or (base in ('I-BLOCK', 'SWTX1', 'SWTX2') and '_' in key):
            run.setdefault(base, []).append(val)
    rep.fdt = [r for r in rep.fdt if r]
    # fdt_raw : toutes les cles telles quelles (ici sans passage en majuscules, contrairement
    # a _fime_fdt : piege pour la comparaison des cles entre FIME et Keolabs).
    for mf in re.finditer(r'FDTA,PICC,([A-Z0-9_\-]+)\s*:\s*([\d.]+)\s*/fc', results):
        rep.fdt_raw.setdefault(mf.group(1), []).append(float(mf.group(2)))
    # Messages d'echec du journal ("RESULT - Test CA131 : FAIL -> message"). Les chiffres sont
    # remplaces par '#' pour ne garder qu'une occurrence par type de message.
    seen = set()
    for mf in re.finditer(r'RESULT - Test ([^\s:]+)\s*:\s*FAIL\s*->\s*([^\n]+)', text):
        key = (mf.group(1), re.sub(r'[\d.]+', '#', mf.group(2)))   # une seule fois par type de message
        if key not in seen:
            seen.add(key)
            rep.fails.append((mf.group(1), None, mf.group(2).strip()))

    # ---- CAB111 (un seul script couvrant z = 0, 1, 2)
    # z = 0/1/2 cm devient la position '000'/'100'/'200' (chiffre + '00').
    # 'picc' = ΔVSense PICC mesure sur la carte ; 'picc2' = reference TEST PICC 2 ;
    # le setdefault garde la PREMIERE valeur trouvee pour chaque cle.
    for key, rx in (('picc', r'ΔVSENSE, PICC, z=(\d)\s*:\s*(-?[\d.]+)\s*mV'),
                    ('picc2', r'Delta_VSense_EMV_TEST_PICC_2_\((\d)rf\)\s*:\s*(-?[\d.]+)\s*mV'),
                    ('r', r'ΔVSENSE, R, z=(\d)\s*:\s*(-?[\d.]+)')):
        for m in re.finditer(rx, text):
            rep.cab.setdefault(m.group(1) + '00', {}).setdefault(key, float(m.group(2)))
    # R recalcule comme picc / picc2 (le PDF l'arrondit a 3 decimales, pas assez precis).
    # Le test 'd.get('picc2')' est vrai seulement si picc2 est non nul (evite la division par 0).
    for d in rep.cab.values():
        if d.get('picc') is not None and d.get('picc2'):
            d['r'] = d['picc'] / d['picc2']
    # Identification du DUT (carte testee) : le reste de la ligne apres 'DUT Identification'.
    m = re.search(r'DUT Identification\s+(.+)', text)
    if m:
        rep.info['dut'] = m.group(1).strip()
    rep.info['tests'] = len(rep.verdicts)
    return rep


# --------------------------------------------------------------------------- FIME en PDF (best effort)
def parse_fime_text(path, text):
    """Lecture approximative d'un rapport FIME exporte en PDF (verdicts + FDT).

    Parametres :
        path : chemin du PDF (pour Report.path).
        text : texte brut extrait du PDF.
    Retour :
        Report (bench='FIME') avec verdicts et fdt seulement (pas de LMA, CAB, fails).
    Best effort : la correspondance 'CAx.yyy ... PASSED' est large (jusqu'a 400 caracteres
    entre les deux). Les verdicts sont ajoutes avec setdefault : le PREMIER verdict rencontre
    pour une cle l'emporte.
    """
    rep = Report(path, 'FIME')
    for m in re.finditer(r'\b(CAB?\d{3})\.(\d{3})\b.*?\b(PASSED|FAILED|INCONCLUSIVE|NOT APPLICABLE)\b',
                         text, re.S):
        if len(m.group(0)) < 400:     # rejette les correspondances trop longues (verdict d'un autre test)
            rep.verdicts.setdefault((m.group(1), m.group(2)), norm_verdict(m.group(3)))
    # FDT : toutes les valeurs sont rangees dans UN SEUL dictionnaire (rep.fdt[0]) ; on ne
    # distingue donc pas les executions successives comme le fait le parseur Keolabs.
    for m in re.finditer(r'FDTA,PICC,(ATQA|ACTIVATION|I-Block|SWTX1|SWTX2)\s*=\s*([\d.,]+)\s*1/fc', text):
        if not rep.fdt:
            rep.fdt.append({})
        rep.fdt[0].setdefault(m.group(1).upper(), []).append(_num(m.group(2)))
    return rep


# --------------------------------------------------------------------------- dispatch
def parse_report(path):
    """Point d'entree : choisit le bon parseur selon l'extension / le contenu du fichier.

    Parametre :
        path : chemin du rapport.
    Retour :
        Report du parseur adapte.
    Exception :
        ValueError si l'extension n'est pas supportee.

    Regles :
      - .xlsx / .txt : rapport Combination du banc interne (import differe de combination.py) ;
      - .docx : FIME Word ;
      - .pdf : Keolabs si le texte contient 'EMVCo PICC Level 1 Analogue Campaign' ou
        'Report Maker', sinon FIME exporte en PDF (lecture approximative).
    """
    ext = os.path.splitext(path)[1].lower()
    if ext in ('.xlsx', '.txt'):                         # rapport de tests Combination (banc interne)
        from combination import parse_combination        # import tardif : evite un import circulaire
        return parse_combination(path)
    if ext == '.docx':
        return parse_fime_docx(path)
    if ext == '.pdf':
        text = pdf_text(path)                            # le PDF est extrait une seule fois ici
        if 'EMVCo PICC Level 1 Analogue Campaign' in text or 'Report Maker' in text:
            return parse_keolabs_pdf(path, text)
        return parse_fime_text(path, text)
    raise ValueError('Format non supporte : ' + ext + ' (attendu .docx FIME ou .pdf Keolabs)')


# --------------------------------------------------------------------------- FDT utils
def fdt_margin(value):
    """Calcule la marge d'une mesure FDT par rapport a la FDT nominale.

    Parametre :
        value : FDT mesuree, en 1/fc.
    Retour :
        tuple (n, last_bit, marge) : n = index de la FDT nominale la plus proche,
        last_bit = 0 (offset 20) ou 1 (offset 84), marge = value - nominale (en 1/fc).

    Principe : la FDT nominale vaut n*128 + offset ; on teste les deux offsets et on garde
    celui qui donne la plus petite marge absolue.
    """
    best = None
    for last_bit, off in ((0, 20), (1, 84)):
        n = round((value - off) / 128)
        marg = value - (n * 128 + off)
        if best is None or abs(marg) < abs(best[2]):
            best = (n, last_bit, marg)
    return best


# Tolerance haute de FDT (en 1/fc) utilisee par le fichier de correlation : FDTmax = FDTmin + 0.4 us
# soit 5.424 /fc. ATTENTION : LISEZMOI.txt indique la plage [-1 ; +6.424] /fc, soit une valeur de
# 6.424 et non 5.424 ; a verifier (incoherence probable entre documentation et code).
FDT_TOL_MAX = 5.424
