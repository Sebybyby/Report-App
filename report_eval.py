"""Rapport 'Evaluation produit EMVCo' (sans correlation FIME / Keolabs), au format du rapport type Thales :
titre, synthese, conclusion, vue 3D des positions EMVCo (Pass / Fail / No test) par sample avec la FDT
ATQA_AC, explication CA144 / CA131, courbes LMA min / max / moyenne, contact.

La vue 3D reprend la geometrie et la projection du classeur 'EMVCO view antenna extrem positions.xlsm'
(positions z r phi -> x, y, z ; rotation 124 / 180 / 70 degres), dessinee directement avec matplotlib.

Rôle du fichier : transformer les résultats d'un ou plusieurs rapports (objets Report de parsers.py)
en un rapport .pptx d'évaluation produit, sans comparaison FIME / Keolabs. Organisation :
  - evaluate()            : calcule, pour un sample, verdicts agrégés, positions, FDT, LMA, combinaisons ;
  - chart_positions()     : vue 3D de repli (matplotlib) des positions EMVCo ;
  - chart_test_grid(), chart_lma(), chart_apdu() : graphes de la matrice test x position, LMA, CA144 ;
  - build_eval_report()   : point d'entrée, assemble toutes les slides ;
  - _conclusion()         : texte de conclusion généré automatiquement.
Les fonctions préfixées par '#' en fin de fichier (_slide_ca144, _slide_ca131) sont désactivées.
"""
import datetime
import math
import os
import tempfile

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt                       # noqa: E402
# matplotlib.ticker et matplotlib.patches sont utilises via le chemin complet (matplotlib.patches.Rectangle...),
# d'ou les imports explicites marques noqa F401 (le linter ne voit pas l'usage).
import matplotlib.ticker                              # noqa: E402,F401
import matplotlib.patches                             # noqa: E402,F401
from matplotlib.lines import Line2D                   # noqa: E402

from analysis import EXCLUDED_TESTS, _agg, pos_key, test_key   # noqa: E402
from parsers import FDT_TOL_MAX, fdt_margin           # noqa: E402
from pptx_writer import SH, SW, Presentation          # noqa: E402
from report import TEST_NAMES                         # noqa: E402
import report_compare as rc                           # noqa: E402
import excel_view                                     # noqa: E402
from compare import compare_samples                   # noqa: E402
from analysis import FDT_HI, FDT_LO                   # noqa: E402

# Palette du gabarit Thales (chaines sans '#', pour pptx_writer ; matplotlib recoit '#' en ajoutant le prefixe).
NAVY, NAVY2, LAV, CYAN, GREEN, RED = '242A75', '383B78', '6E6E9E', '00B0D8', '1FA83A', 'E0202A'
GREY, LIGHT, YELLOW = '7F7F8C', 'F2F2F2', 'FFFF00'
# Conversion 1/fc -> microsecondes : 1 periode de porteuse a 13,56 MHz = 1/13,56 us (~73,8 ns).
# Utilise pour afficher la FDT en us dans le tableau de la slide par sample : valeur_fc / 13,56.
FC_MHZ = 13.56                      # 1/fc -> us : valeur / 13.56
# Libelles courts des tests, utilises dans les titres et 'Fail CA144 (FDT)'. Priorite sur TEST_NAMES
# (report.py) dans test_label() / fails_short() via SHORT.get(t) ou TEST_NAMES.get(t).
SHORT = {'CA144': 'FDT', 'CA121': 'Min power level', 'CA122': 'Max power level', 'CA123': 'Nom power level',
         'CA131': 'LMA', 'CA126': 'Min t1', 'CA127': 'Max t1', 'CAB111': 'Influence on the field',
         'CA134': 'Disturbances', 'CA143': 'Bit coding'}


# =========================================================================== donnees par sample
class EvalSample:
    """Conteneur des resultats d'evaluation d'un sample (rempli par evaluate).

    Simple objet d'attributs (pas de methode). Attributs principaux, tous poses par evaluate() :
      name, desc, reports, extra (saisies utilisateur : freq, hini, combi...), benches (['FIME', 'Keolabs']),
      verdicts {(test, position): verdict agrege}, fail_tests, inc_tests, passed (True si aucun FAIL),
      positions {position: {'tests', 'fail'}}, fdt (ATQA_AC retenu ou None), fail_msgs, lma {pos: {min,max,mean}},
      lma_pos, lma_mean, lma_verdict, apdu {cle: [valeurs FDT]}, apdu_margin, apdu_fail, combis, combi_worst.
    """
    pass


def _fmt_num(v, nd=2):
    """Nombre -> texte a la francaise avec virgule (16,94).

    Utilise pour les textes en anglais du rapport aussi (choix du gabarit d'origine : virgule decimale).
    Attention : report.py utilise le point (_fmt) ; ne pas comparer les chaines produites par les deux modules.
    """
    return ('%.*f' % (nd, v)).replace('.', ',')


def evaluate(name, desc, reports, extra=None, mode='worst', combis=None):
    """Calcule les resultats d'evaluation d'un sample a partir de ses rapports.

    name, desc : nom et description du sample (texte libre).
    reports : liste de Report (un ou plusieurs runs, FIME et/ou Keolabs). Chaque Report expose
              verdicts {(test, position): verdict}, fails [(test, pos, message)], lma {pos: {max,min,mean}},
              fdt_raw {cle: [valeurs brutes FDT en 1/fc]}, bench.
    extra : saisies utilisateur (dict str -> str) : 'freq', 'hini', 'hini_tx', 'combi'...
            Les valeurs vides ou None sont normalisees en ''.
    mode : mode d'agregation des runs ('worst' ou autre, voir analysis._agg).
    combis : liste de CombiReport (tests Combination, banc interne), ou None.
    Retour : un EvalSample (voir sa docstring). Un sample est 'passed' s'il n'a aucun verdict FAIL ;
    les INC / ENV ne font PAS echouer le sample (ils sont seulement listes dans inc_tests).
    """
    E = EvalSample()
    E.name, E.desc, E.reports = name, desc, reports
    E.extra = {k: (v or '').strip() for k, v in (extra or {}).items()}
    E.benches = sorted({r.bench for r in reports})
    # Points retenus : ceux qui ont un verdict non vide hors tests exclus (EXCLUDED_TESTS, ex. CA151).
    # Verdict agrege sur les runs (_agg, mode 'worst' = le pire run l'emporte).
    pts = {k for r in reports for k, v in r.verdicts.items() if v and k[0] not in EXCLUDED_TESTS}
    E.verdicts = {k: _agg([r.verdicts.get(k) for r in reports], mode) for k in pts}
    E.fail_tests = sorted({t for (t, p), v in E.verdicts.items() if v == 'FAIL'}, key=test_key)
    E.inc_tests = sorted({t for (t, p), v in E.verdicts.items() if v in ('INC', 'ENV')}, key=test_key)
    E.passed = not E.fail_tests
    # resultat par position (tous tests confondus) : {position: {'tests': {...}, 'fail': {...}}}
    E.positions = {}
    for (t, p), v in E.verdicts.items():
        st = E.positions.setdefault(p, {'tests': set(), 'fail': set()})
        st['tests'].add(t)
        if v == 'FAIL':
            st['fail'].add(t)
    # FDT ATQA_AC (ou ATQA pour les rapports FIME) : une seule mesure representative est retenue pour la
    # slide par sample (exemple du rapport type). Calculs en 1/fc, la marge est fournie par parsers.fdt_margin
    # qui renvoie (n, last_bit, marge) : marge = mesure - FDT nominale (en 1/fc), voir parsers.fdt_margin.
    # Constantes : FDT_TOL_MAX = 5,424 /fc (largeur de la fenetre), tolerance +-1 /fc autour.
    E.fdt = None
    for key in ('ATQA_AC', 'ATQA'):
        vals = [v for r in reports for v in r.fdt_raw.get(key, [])]
        if vals:
            def info(v):
                """Pour une mesure v (1/fc) : (borne basse de la fenetre, borne haute, statut).
                Fenetre acceptee = [nominale ; nominale + FDT_TOL_MAX] avec nominale = v - marge.
                Statut : 'fast' (reponse trop tot, marge < -1), 'slow' (marge > FDT_TOL_MAX + 1), sinon 'ok'.
                La tolerance de +-1 /fc est donc appliquee ici, en plus de la fenetre."""
                m = fdt_margin(v)[2]
                lo = v - m
                st = 'fast' if m < -1 else ('slow' if m > FDT_TOL_MAX + 1 else 'ok')
                return lo, lo + FDT_TOL_MAX, st
            # Mesure retenue = la pire : d'abord celles hors statut 'ok' (True > False), puis celle la plus
            # eloignee du centre de la fenetre (FDT_TOL_MAX / 2).
            worst = max(vals, key=lambda v: (info(v)[2] != 'ok', abs(fdt_margin(v)[2] - FDT_TOL_MAX / 2)))
            lo, hi, st = info(worst)
            E.fdt = dict(key=key, value=worst, lo=lo, hi=hi, status=st, n=len(vals))
            break
    # messages d'echec (les plus parlants d'abord : valeurs mesurees hors limites)
    # Tri : les messages contenant 'measured value' passent en premier, puis les plus courts.
    msgs = []
    for r in reports:
        for t, p, m in r.fails:
            line = 'Test %s: FAIL -> %s' % (t, m)
            if line not in msgs:
                msgs.append(line)
    E.fail_msgs = sorted(msgs, key=lambda m: ('measured value' not in m, len(m)))
    # LMA : moyenne des runs de max / min / moyenne par position
    # Piege : les runs sont moyennes ensemble, FIME et Keolabs confondus (pas de separation par banc).
    lma = {}
    for r in reports:
        for p, d in r.lma.items():
            for k in ('max', 'min', 'mean'):
                if k in d:
                    lma.setdefault(p, {}).setdefault(k, []).append(d[k])
    E.lma = {p: {k: sum(v) / len(v) for k, v in d.items()} for p, d in lma.items()}
    E.lma_pos = sorted(E.lma, key=pos_key)
    # Moyenne generale : d.get('mean', d.get('min', 0)) prend la moyenne si elle existe, sinon le min
    # (repli silencieux, a noter si un rapport n'a pas de 'mean').
    E.lma_mean = (sum(d.get('mean', d.get('min', 0)) for d in E.lma.values()) / len(E.lma)) if E.lma else None
    # Verdict CA131 (LMA) : 'Fail' si une position est en FAIL, sinon 'Pass'. INC/ENV comptent comme Pass.
    E.lma_verdict = None
    lv = [v for (t, p), v in E.verdicts.items() if t == 'CA131']
    if lv:
        E.lma_verdict = 'Fail' if 'FAIL' in lv else 'Pass'
    # CA144 : toutes les mesures FDT (ATQA, ACTIVATION, I-BLOCK_APDUn, SWTXn_APDUn...) -> marge /fc
    # E.apdu : {cle: [valeurs brutes 1/fc]} tous runs confondus. apdu_margin : memes cles, marges.
    E.apdu = {}
    for r in reports:
        for k, vals in r.fdt_raw.items():
            E.apdu.setdefault(k, []).extend(vals)
    E.apdu_margin = {k: [fdt_margin(v)[2] for v in vals] for k, vals in E.apdu.items()}
    E.apdu_fail = []
    for k, vals in E.apdu.items():
        for v in vals:
            m = fdt_margin(v)[2]
            if m < -1 or m > FDT_TOL_MAX + 1:
                E.apdu_fail.append(dict(sample=E.name, key=k, value=v, lo=v - m, hi=v - m + FDT_TOL_MAX, margin=m,
                                        status='fast' if m < -1 else 'slow'))
    # tests Combination (banc interne) : un CombiReport par condition (Fmin, Fnom, Fmax, ... Qmin)
    # combi_worst = condition au score le plus bas (c.score en %) ; c'est elle qui alimente la colonne.
    E.combis = sorted(combis or [], key=lambda c: cond_key(c.condition))
    E.combi_worst = min(E.combis, key=lambda c: c.score) if E.combis else None
    if E.combi_worst is not None:           # colonne 'Combination tests' remplie automatiquement
        # Si toutes les conditions ont le meme score (arrondi 0,001), on affiche 'all conditions' au lieu
        # du nom d'une condition. Un seul CombiReport ne compte pas comme 'identique' (len > 1).
        same = len({round(c.score, 3) for c in E.combis}) == 1 and len(E.combis) > 1
        E.extra['combi'] = '%s%% (%s)' % (_fmt_num(E.combi_worst.score, 1),
                                           'all conditions' if same else E.combi_worst.condition)
    return E


def cond_key(c):
    """Ordre d'affichage des conditions Combination : Fmin, Fnom, Fmax, puis les memes en Qmin / Qmax.

    Cle de tri (q, f, c) : q = 0 (defaut / autres), 1 si 'qmin', 2 si 'qmax' ; f = rang de fmin/fnom/fmax
    (3 si absent). c sert de departage. Le libelle est donc cherche sans tenir compte de la casse.
    """
    low = c.lower()
    q = 1 if 'qmin' in low else (2 if 'qmax' in low else 0)
    f = next((i for i, t in enumerate(('fmin', 'fnom', 'fmax')) if t in low), 3)
    return (q, f, c)


def apdu_order(k):
    """ACTIVATION, ATQA (+ AC, AC2, SAK, SAK2), I-BLOCK APDU1..n, S(WTX)1..n.

    Cle de tri (grp, base, num, rest) : grp = groupe (0 ACTIVATION, 1 ATQA, 2 I-BLOCK, 3 SWTX, 4 autre),
    num = numero de l'APDU extrait de 'rest' (ex. 'APDU7' -> 7), -1 si 'rest' ne commence pas par APDU.
    """
    base, _, rest = k.partition('_')
    grp = {'ACTIVATION': 0, 'ATQA': 1, 'I-BLOCK': 2}.get(base, 3 if base.startswith('SWTX') else 4)
    num = int(''.join(ch for ch in rest if ch.isdigit()) or 0) if rest.startswith('APDU') else -1
    return (grp, base, num, rest)


def apdu_label(k):
    """Nom de commande lisible : 'I-BLOCK_APDU7' -> 'I-Block APDU7', 'SWTX1_APDU4' -> 'S(WTX)1 APDU4'."""
    base, _, rest = k.partition('_')
    base = {'I-BLOCK': 'I-Block', 'ACTIVATION': 'Activation'}.get(base, base)
    if base.startswith('SWTX'):
        base = 'S(WTX)' + base[4:]
    return base + (' ' + rest if rest else '')


def fails_short(E, n=3):
    """'CA144 (FDT)' si un seul test en echec, sinon 'CA121, CA122, CA123 +3'."""
    t = E.fail_tests
    if len(t) == 1:
        return '%s (%s)' % (t[0], SHORT.get(t[0], TEST_NAMES.get(t[0], '')))
    return ', '.join(t[:n]) + (' +%d' % (len(t) - n) if len(t) > n else '')


def status_label(E):
    """Bandeau de statut d'un sample : 'Full pass' ou 'Fail CA144 (FDT)'."""
    return 'Full pass' if E.passed else 'Fail ' + fails_short(E)


def test_label(t):
    """Test + nom court : 'CA121 (Min power level)'."""
    return '%s (%s)' % (t, SHORT.get(t) or TEST_NAMES.get(t, ''))


def position_verdicts(E):
    """Verdict global de chaque position testee : 'FAIL' si un test y echoue, 'PASS' si tous passent,
    sinon 'INC' (inconclusive / autre). Sert a colorer les points de la vue 3D (Excel ou Python)."""
    out = {}
    for p, st in E.positions.items():
        vs = {E.verdicts[(t, p)] for t in st['tests']}
        out[p] = 'FAIL' if st['fail'] else ('PASS' if vs == {'PASS'} else 'INC')
    return out


def title_of(E):
    """Titre d'un sample avec sa frequence si saisie : 'Kona card 5 (16,35Mhz)'."""
    f = E.extra.get('freq')
    return '%s (%sMhz)' % (E.name, f) if f else E.name


# =========================================================================== vue 3D des positions
# --- Geometrie de la vue 3D (reprise du classeur Excel 'EMVCO view antenna extrem positions') ---
# Les positions EMVCo sont notees 'z r phi' (3 chiffres) : z = hauteur au-dessus de l'antenne (0 a 4 cm),
# r = rayon (0, 1 ou 2 = 0 / 1,5 / 2,5 cm), phi = angle en quarts de tour (0, 3, 6, 9 = N, O, S, E).
# Matrice de projection : les angles A, B, C (124, 180, 70 degres) definissent deux vecteurs de
# projection _R1 et _R2 ; un point (x, y, z) normalise est projete sur le plan du dessin par
# produit scalaire (voir _proj). Formules recopiees de l'Excel, a ne pas modifier sans le classeur.
_A, _B, _C = (math.radians(d) for d in (124, 180, 70))          # angles du classeur Excel (en radians)
_R1 = (math.cos(_B) * math.cos(_C), -math.sin(_C) * math.cos(_B), math.sin(_B))     # axe horizontal du dessin
_R2 = (math.cos(_C) * math.sin(_B) * math.sin(_A) + math.sin(_C) * math.cos(_A),    # axe vertical du dessin
       -math.sin(_C) * math.sin(_B) * math.sin(_A) + math.cos(_C) * math.cos(_A),
       -math.cos(_B) * math.sin(_A))
PHI = {0: (0, 1), 3: (-1, 0), 6: (0, -1), 9: (1, 0)}           # phi -> direction (x, y), unite = rayon
RAD = {0: 0.0, 1: 1.5, 2: 2.5}                                  # r -> rayon (cm) ; r=0 = centre
# Cercles a dessiner par niveau z (cm) : z=2 et z=3 ont deux cercles (r=1 et r=2), les autres un seul.
RINGS = {0: (1.5,), 1: (1.5,), 2: (1.5, 2.5), 3: (1.5, 2.5), 4: (1.5,)}
# Positions standard dessinees meme sans donnee : '000' (centre), puis 'z1phi' (rayon 1) pour z = 0..4,
# puis 'z2phi' (rayon 2) pour z = 2 et 3. Un point sans test apparait en blanc ('No test').
STD_POS = ['000'] + ['%d1%d' % (z, f) for z in range(5) for f in (0, 3, 6, 9)] + \
          ['%d2%d' % (z, f) for z in (2, 3) for f in (0, 3, 6, 9)]


def _proj(x, y, z):
    """Projette un point 3D (x, y, z en cm) sur le plan du dessin, comme le classeur Excel.

    Retour : (u, v) coordonnees dans le plan du dessin (sans unite, echelle relative).
    Normalisation : x, y divises par 5 ; z ramene a [-0,5 ; +0,5] (z/4 - 0,5), donc le plan z=0 est
    decale vers le bas. Ces constantes (5, 4, 0,5) viennent du classeur ; ne pas les changer seul.
    """
    xn, yn, zn = x / 5.0, y / 5.0, z / 4.0 - 0.5                 # normalisation comme l'Excel
    return (xn * _R1[0] + yn * _R1[1] + zn * _R1[2], xn * _R2[0] + yn * _R2[1] + zn * _R2[2])


def _xyz(p):
    """Position EMVCo 'z r phi' -> coordonnees (x, y, z) en cm.

    Ex. '419' : z=4, r=1 (1,5 cm), phi=9 -> direction (1, 0) -> (1,5 ; 0 ; 4). Un phi absent de PHI
    (ex. 1, 2, 4...) donne (0, 0) : le point tombe au centre, sans erreur.
    """
    z, r, f = int(p[0]), int(p[1]), int(p[2])
    dx, dy = PHI.get(f, (0, 0))
    return dx * RAD.get(r, 0), dy * RAD.get(r, 0), z


def chart_positions(E, path):
    """Vue 3D des positions EMVCo autour de l'antenne du lecteur : point rouge = au moins
    un test en echec a cette position, vert = tout PASS, blanc = non teste.

    Utilisee en REPLI uniquement (si Excel est absent ou si view3d != 'excel') ; la vue par defaut est
    produite par excel_view.render. E : EvalSample (E.positions). path : PNG de sortie.
    Dessin : cercles (approximes par 120 segments) a chaque niveau z, deux axes en croix verts, un axe
    vertical du centre (z=0) vers z=4 (projete comme les autres points via _proj), puis les points.
    """
    fig, ax = plt.subplots(figsize=(6.0, 4.3), dpi=200)
    ax.set_aspect('equal')                   # sinon le dessin est deforme
    ax.axis('off')
    ring_c, spoke_c = '#1A1A1A', '#22A84A'
    for z, radii in RINGS.items():
        for R in radii:
            # Cercle parametre en 120 segments (t de 0 a 2 pi, point de fermeture inclus : range(121)).
            pts = [_proj(R * math.cos(t), R * math.sin(t), z) for t in [i * 2 * math.pi / 120 for i in range(121)]]
            ax.plot(*zip(*pts), color=ring_c, lw=0.9, zorder=1)
        R = max(radii)                       # croix verte : sur le plus grand cercle de ce niveau
        for a, b in (((-R, 0, z), (R, 0, z)), ((0, -R, z), (0, R, z))):
            ax.plot(*zip(_proj(*a), _proj(*b)), color=spoke_c, lw=1.8, zorder=2)
    ax.plot(*zip(_proj(0, 0, 0), _proj(0, 0, 4)), color=spoke_c, lw=1.8, zorder=2)   # axe vertical z=0..4
    # points : on dessine toutes les positions standard + celles presentes dans le rapport
    # (filtre isdigit + len 3 : ignore les positions non numeriques eventuelles).
    allpos = sorted(set(STD_POS) | {p for p in E.positions if p.isdigit() and len(p) == 3}, key=pos_key)
    for p in allpos:
        x, y = _proj(*_xyz(p))
        st = E.positions.get(p)
        if st is None:                       # position non testee : cercle blanc, petit
            fc, ec, s = 'white', '#333333', 26
        elif st['fail']:                     # au moins un test FAIL : rouge, plus gros
            fc, ec, s = '#E0202A', '#7A0010', 55
        else:                                # tous PASS (ou INC) : vert
            fc, ec, s = '#22B14C', '#0E6B2A', 32
        ax.scatter([x], [y], s=s, color=fc, edgecolor=ec, linewidth=0.7, zorder=4)
        ax.annotate(' '.join(p), (x, y), textcoords='offset points', xytext=(5, 2), fontsize=4.6,
                    color='#555566', zorder=5)   # libelle 'z r phi' decale de 5 points
    # lecteur, distance, legende
    rx, ry = _proj(0, -1.6, 0)               # position du texte 'READER' sous le centre
    ax.text(rx, ry - 0.03, 'READER', fontsize=12, fontweight='bold', ha='center', va='top', color='#111111',
            rotation=-8, zorder=6)
    # fleche de distance a droite du dessin, entre le niveau z=0 et z=4
    # xr = bord droit du plus grand cercle (+0,06 de marge) ; calcule sur 60 points (plus leger que 120).
    xr = max(_proj(R * math.cos(t), R * math.sin(t), z)[0] for z, radii in RINGS.items() for R in radii
             for t in [i * 2 * math.pi / 60 for i in range(60)]) + 0.06
    y0, y1 = _proj(0, 0, 0)[1], _proj(0, 0, 4)[1]
    ax.annotate('', xy=(xr, y1), xytext=(xr, y0), arrowprops=dict(arrowstyle='<->', color='#777777', lw=1.3))
    ax.text(xr + 0.025, (y0 + y1) / 2, 'Distance\nfrom 0 to 4cm', fontsize=7.5, color='#555555',
            fontweight='bold', va='center')
    fails = sorted({t for st in E.positions.values() for t in st['fail']}, key=test_key)
    leg = [Line2D([], [], ls='', marker='o', ms=6, color='#E0202A', mec='#7A0010',
                  label='Fail' + (' (%s)' % ', '.join(fails[:3]) if fails else '')),
           Line2D([], [], ls='', marker='o', ms=5, color='#22B14C', mec='#0E6B2A', label='Pass'),
           Line2D([], [], ls='', marker='o', ms=5, color='white', mec='#333333', label='No test')]
    ax.legend(handles=leg, loc='upper left', fontsize=6.5, frameon=True, edgecolor='#999999', borderpad=0.5)
    fig.tight_layout(pad=0.2)
    fig.savefig(path)
    plt.close(fig)


def chart_lma(E, path):
    """Courbes LMA Max / Min / Moyenne par position pour UN sample (comme le rapport type).

    E.lma[p] = {'max', 'min', 'mean'} (moyennes sur les runs, voir evaluate). Une cle absente donne NaN :
    matplotlib n'affiche alors pas le point (trou dans la courbe). Ordonnee commencant a 0.
    """
    fig, ax = plt.subplots(figsize=(11.2, 2.75), dpi=180)
    x = list(range(len(E.lma_pos)))        # une graduation par position, equidistantes (pas de z/r/phi)
    for key, lab, col in (('max', 'Max (mV)', '#FFC000'), ('min', 'Min (mV)', '#8E8CC2'),
                          ('mean', 'Mean (mV)', '#1A1A1A')):
        ys = [E.lma[p].get(key, float('nan')) for p in E.lma_pos]
        ax.plot(x, ys, marker='o', ms=4, lw=2.2, color=col, label=lab)
    ax.set_xticks(x)
    ax.set_xticklabels(E.lma_pos, fontsize=9)
    ax.set_ylim(bottom=0)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v, _: ('%.3f' % v).replace('.', ',')))
    ax.grid(axis='x', visible=False)
    for s in ('top', 'right', 'left'):
        ax.spines[s].set_visible(False)
    ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.14), ncol=3, fontsize=9, frameon=False)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


# =========================================================================== slides
class EvalBuilder:
    """Construction des slides au gabarit du rapport type Thales (titre, sections, pied de page).

    opts : dict des textes du rapport (title, subtitle, author, date, footer...). Attributs : prs (presentation),
    tmp (dossier temporaire des PNG, non supprime apres sauvegarde), n (compteur de slides, affiche en pastille).
    Methodes : cover() (page de titre), section() (separateur), slide() (slide standard), img() (chemin PNG).
    """
    def __init__(self, opts):
        self.o = opts
        self.prs = Presentation(opts.get('title') or 'EMVCo evaluation')
        self.tmp = tempfile.mkdtemp(prefix='eval_emvco_')
        self.n = 0

    def img(self, name):
        """Chemin d'une image temporaire de graphe."""
        return os.path.join(self.tmp, name)

    def _thales_box(self, s):
        """Encadre 'THALES' en haut a droite."""
        s.rect(SW - 2.3, 0.22, 2.3, 0.78, NAVY, [[('THALES', {'size': 20, 'bold': True, 'spc': 4})],
                                                [('Building a future we can all trust', {'size': 7})]],
               size=20, color='FFFFFF')

    def cover(self):
        """Page de titre (chevron bleu, titre, sous-titre, auteur, date)."""
        s = self.prs.add_slide()
        self.n += 1
        s.rect(0, 0, SW, SH, '1F6FB5')
        s.rect(SW * 0.38, 0, SW * 0.62, SH, '2E86C8', alpha=60)
        s.rect(-0.3, 2.2, 6.4, SH - 2.2, '2B2C6E', geom='homePlate', alpha=88)
        self._thales_box(s)
        s.text(0.15, 3.4, 5.8, 2.4, [self.o.get('title') or 'EMVCo Evaluation', self.o.get('subtitle') or ''],
               size=38, bold=True, color='FFFFFF', anchor='ctr')
        who = ' '.join(x for x in (self.o.get('author'), self.o.get('date')) if x)
        s.text(0.25, 6.3, 6.0, 0.9, [[('Thales RFID tests', {'spc': 3})], [(who, {'spc': 3})]],
               size=17, bold=True, color='FFFFFF')

    def section(self, title, sub=''):
        """Slide de section (ex. 'RF Eval', 'EMVco tests')."""
        s = self.prs.add_slide()
        self.n += 1
        s.rect(0, 0, SW, SH, LIGHT)
        s.rect(-0.3, 2.2, 7.0, SH - 2.2, NAVY2, geom='homePlate')
        s.rect(-0.3, 4.3, 4.8, SH - 4.3, '6E6E9E', geom='homePlate', alpha=70)
        self._thales_box(s)
        s.text(0.0, 3.85, 6.3, 0.9, title, size=40, bold=True, color='FFFFFF')
        if sub:
            s.text(1.15, 4.95, 5.6, 0.6, [[(sub, {'spc': 3})]], size=18, bold=True, color='FFFFFF')

    def slide(self, title, sub=None):
        """Slide standard : titre bleu, sous-titre cyan optionnel, pied de page Thales, numero.

        Coordonnees en pouces (SW x SH = taille de slide, cf. pptx_writer). Le pied de page est fixe
        (logo texte THALES, filet, footer) ; le footer vient de opts['footer'] ou d'un texte par defaut.
        Le numero est incremente a chaque slide et affiche dans la pastille bleue en bas a droite.
        """
        s = self.prs.add_slide()
        self.n += 1
        s.text(0.6, 0.0, 1.6, 0.25, '/' * 22, size=9, color='9ADCEB')    # decor : suite de '/'
        s.text(0.55, 0.22, SW - 3.0, 0.65, title, size=26, bold=True, color=NAVY, anchor='ctr')
        if sub:
            s.text(0.2, 0.8, SW - 3.0, 0.45, [[('>  ', {'color': CYAN}), (sub, {'color': CYAN})]], size=19,
                   bold=True)
        s.line(0, SH - 0.66, SW - 1.05, SH - 0.66, 'E4E4EA')
        s.text(0.25, SH - 0.62, 1.9, 0.45, [[('THALES', {'size': 15, 'bold': True, 'color': NAVY, 'spc': 2})],
                                            [('Building a future we can all trust', {'size': 5.5, 'color': CYAN})]],
               size=15)
        s.text(2.5, SH - 0.36, SW - 5.0, 0.3, self.o.get('footer') or 'THALES GROUP LIMITED DISTRIBUTION - SCOPE',
               size=8.5, color='1C8A2E', align='ctr')
        s.rect(SW - 1.05, SH - 0.82, 1.05, 0.82, NAVY, str(self.n), size=11, bold=False)
        return s


def _bullets(items, size=18, color=CYAN):
    """Liste de paragraphes '>  texte' (style du rapport type)."""
    out = []
    for it in items:
        runs = it if isinstance(it, list) else [(it, {})]
        out.append({'runs': [('>  ', {'bold': True, 'color': color})] + runs, 'space': 14})
    return out


# =========================================================================== construction
def build_eval_report(samples, out_path, opts, progress=None, results=None, mode='worst'):
    """Construit le rapport d'evaluation EMVCo (.pptx) et renvoie son chemin.

    samples : liste de EvalSample (voir evaluate).
    out_path : fichier .pptx de sortie.
    opts : textes du rapport (title, subtitle, author, date, product, chip, structure, tests, freq_target,
           bench, footer, contact_*, view3d). opts est COPIE (dict(opts)) : l'original n'est pas modifie.
           view3d = 'excel' (defaut) ou 'python' pour forcer le dessin matplotlib de chart_positions.
    progress : callable(msg) optionnel pour l'avancement de l'interface.
    results : liste de SampleResult (analysis) des memes samples ; si fournie, des slides de comparaison
              entre samples (matrice test x sample, FDT et LMA par sample) sont ajoutees. None = pas de comparaison.
    mode : mode d'agregation des verdicts (transmis a compare_samples).
    Ordre des slides : titre, section RF Eval, samples/tests, synthese, resultats par test, conclusion,
    section EMVco tests (matrice par sample, vues 3D, FDT par APDU), LMA, Combination, contact.
    """
    step = progress or (lambda m: None)
    o = dict(opts)
    o.setdefault('date', datetime.date.today().strftime('%m/%Y'))     # date du rapport au format mois/annee
    # Libelle du banc dans les tableaux : 'EMVCo (internal)' si tous les samples ont des donnees Keolabs.
    bench = o.get('bench') or ('EMVCo (internal)' if all('Keolabs' in E.benches for E in samples) else 'EMVCo')
    B = EvalBuilder(o)

    step('Page de titre...')
    B.cover()
    B.section('RF Eval', o.get('product') or '')

    # ------------------------------------------------------------ samples / tests
    # Liste a puces de la slide d'introduction : puce 'Chip / ...', 'Structure / ...', 'Tests made = ...'.
    # Le nombre de samples est insere en 2e position (index 1) s'il y a deja des infos, sinon en premier.
    info = []
    for lab, key in (('Chip', 'chip'), ('Structure', 'structure'), ('Tests made', 'tests')):
        if o.get(key):
            info.append('%s / %s' % (lab, o[key]) if lab != 'Tests made' else 'Tests made = ' + o[key])
    info.insert(1 if info else 0, '%d sample%s tested' % (len(samples), 's' if len(samples) > 1 else ''))
    conds = sorted({c.condition for E in samples for c in E.combis}, key=cond_key)
    if conds:
        info.append('Combination tests (internal lab): %s' % ', '.join(conds))
    freqs = [E.extra.get('freq') for E in samples if E.extra.get('freq')]
    if freqs:
        info.append('Frequency samples are ' + ', '.join(sorted(set(f + 'Mhz' for f in freqs))) + '.')
    paras = _bullets(info)
    if o.get('freq_target'):
        paras += [{'runs': [('>  ', {'bold': True, 'color': CYAN}),
                            ('Frequency target = %sMhz' % o['freq_target'], {'hl': YELLOW, 'color': CYAN})],
                   'space': 14}]
    s = B.slide('Samples type tested + types of tests')
    s.text(0.6, 1.1, SW - 1.2, 5.3, paras, size=19, bold=True, color=CYAN, autofit=True)

    # ------------------------------------------------------------ synthese
    # Tableau de synthese. Colonnes optionnelles (freq, hini, hini_tx, combi) : retirees si aucun sample
    # ne les renseigne. La colonne 'combi' est verte si le score >= 90 % (critere EMVCo), rouge sinon.
    step('Synthèse...')
    cols = [('freq', 'Frequency', '(unloaded / MHZ)'), ('hini', 'Hini', '(A/m)'),
            ('hini_tx', 'Hini Transaction', '(A/m)'), ('combi', 'Combination tests', '(Global Readers score ≥ 90%)')]
    cols = [c for c in cols if any(E.extra.get(c[0]) for E in samples)]
    # colonnes : Sample | mesures saisies (optionnelles) | nombre de tests PASS / executes | verdict EMVCo
    head = ['Sample'] + ['%s %s' % (c[1], c[2]) for c in cols] + ['Tests (PASS / executed)', bench]
    rows, fills, colors = [head], {}, {}
    for i, E in enumerate(samples, 1):
        r = [E.name + (' (%s)' % E.desc if E.desc else '')]
        for j, (k, _, _) in enumerate(cols, 1):      # j = colonne dans le tableau (0 = Sample)
            v = E.extra.get(k)
            if k == 'combi':
                # Texte du type '95,3% (all conditions)' : le premier token numerique est compare a 90.
                r.append(v or 'Not tested')
                try:
                    ok = float(v.replace('%', '').replace(',', '.').split()[0]) >= 90
                    colors[(i, j)] = GREEN if ok else RED
                except (ValueError, AttributeError, IndexError):
                    colors[(i, j)] = GREY        # texte non lisible (ex. 'Not tested') : gris
            else:
                r.append(v or '-')
                colors[(i, j)] = GREEN if v else GREY   # saisie presente = vert, absente = gris
        # Avant-derniere colonne : 'k / n' PASS sur points testes ; derniere : verdict global du sample.
        npass = sum(v == 'PASS' for v in E.verdicts.values())
        r.append('%d / %d' % (npass, len(E.verdicts)))
        colors[(i, len(r) - 1)] = GREEN if npass == len(E.verdicts) else RED
        r.append('PASS' if E.passed else 'Fail ' + fails_short(E))
        colors[(i, len(r) - 1)] = GREEN if E.passed else RED
        rows.append(r)
    s = B.slide('Results: EMVco', 'Summary')
    # Largeur : 1re colonne fixe (3,2 pouces), les autres se partagent le reste de la largeur.
    w0 = 3.2
    cw = [w0] + [(SW - 1.2 - w0) / (len(head) - 1)] * (len(head) - 1)
    rh = min(0.5, 5.2 / len(rows))
    s.table(0.6, 1.35, cw, rows, row_h=rh, size=14 if len(rows) < 10 else 12, header_fill='7D7BAE',
            cell_colors=colors, cell_fills=fills, align=['ctr'] * len(head))

    # ------------------------------------------------------------ resultats par test (matrice test x sample)
    # Comparaison entre samples (optionnelle) : necessite results (SampleResult). C.tests = liste des tests.
    C = compare_samples(results, mode) if results else None
    if C is not None and C.tests:
        step('Résultats par test...')
        rc.chart_verdicts(C, B.img('verdicts.png'), lang='en')
        s = B.slide('Results: EMVco', 'Per test (PASS / positions tested)')
        s.image(B.img('verdicts.png'), 0.45, 1.3, w=9.1, h=5.4)
        _key_box(s, _verdict_points_en(samples), y=1.4, h=5.2)

    # ------------------------------------------------------------ conclusion (auto)
    # Slide sans titre (slide('')) : le titre est dessine a la main en grand, centre. Texte = _conclusion().
    s = B.slide('')
    s.text(0.5, 0.55, SW - 1.0, 0.8, [[('CONCLUSION', {'spc': 6})]], size=30, bold=True, color=CYAN, align='ctr')
    s.text(SW / 2 - 1.2, 1.5, 2.4, 0.3, '/' * 28, size=9, color='B8B8C8', align='ctr')
    s.text(0.25, 1.85, SW - 0.5, 4.6, _conclusion(samples, bench), size=19, color=NAVY, autofit=True)

    # ------------------------------------------------------------ resultats par position
    # Une slide 'matrice test x position' par sample (PNG de chart_test_grid), sauf sample sans verdict.
    B.section('EMVco tests')
    step('Tableaux test x position...')
    for i, E in enumerate(samples):
        if not E.verdicts:
            continue
        chart_test_grid(E, B.img('grid_%d.png' % i))     # i = index du sample : nom de fichier unique
        n = len(E.verdicts)
        npass = sum(v == 'PASS' for v in E.verdicts.values())
        nfail = sum(v == 'FAIL' for v in E.verdicts.values())
        s = B.slide('EMVco Results – all tests per position', '%s – %d tests: %d PASS%s' % (
            title_of(E), n, npass, (', %d FAIL' % nfail) if nfail else '') + (
            ', %d other' % (n - npass - nfail) if n - npass - nfail else ''))
        s.image(B.img('grid_%d.png' % i), 0.35, 1.35, w=SW - 0.7, h=5.3)
    # Vue 3D : par defaut generee PAR EXCEL avec le classeur 'EMVCO view antenna extrem positions.xlsm'
    # (un seul lancement d'Excel pour tous les samples). Si Excel est absent ou en erreur, ou si l'option
    # 'view3d' vaut 'python', la vue est dessinee par chart_positions (matplotlib).
    xl_done = set()
    if o.get('view3d', 'excel') == 'excel':
        step('Vues 3D des positions (Excel)...')
        xl_done = excel_view.render([(B.img('xl_%d.png' % i), position_verdicts(E)) for i, E in enumerate(samples)])
    # Deux samples par slide (colonnes gauche x=0,35 et droite x=6,75). Pour chaque sample : titre, bandeau
    # de statut (jaune = Full pass, rouge = Fail), image 3D, tableau FDT ATQA (valeur / bornes en us),
    # et en bas au plus 2 messages d'echec.
    step('Vues des positions...')
    for k in range(0, len(samples), 2):
        pair = samples[k:k + 2]
        s = B.slide('EMVco Results')
        msgs = []
        for j, E in enumerate(pair):
            x0 = 0.35 + j * 6.4                  # abscisse de la colonne (j = 0 ou 1)
            img = B.img('xl_%d.png' % (k + j))   # image Excel attendue (index global du sample)
            if img not in xl_done:                                   # repli : vue dessinee en Python
                img = B.img('pos_%d.png' % (k + j))
                chart_positions(E, img)
            s.text(x0 + 0.6, 0.85, 5.8, 0.5, title_of(E), size=22, bold=True, color=CYAN)
            lab = status_label(E)
            s.rect(x0 + 1.1, 1.38, min(5.0, 0.3 + 0.13 * len(lab)), 0.34, YELLOW if E.passed else 'FF0000', lab,
                   size=12, color='000000' if E.passed else '1A1A1A')
            s.image(img, x0, 1.75, w=6.1, h=3.5)
            if E.fdt:
                f = E.fdt
                us = lambda v: _fmt_num(v / FC_MHZ)          # noqa: E731
                ok = f['status'] == 'ok'
                com = 'Pass / Chip speed' if ok else ('Fail / Chip is a bit too fast' if f['status'] == 'fast'
                                                      else 'Fail / Chip is a bit too slow')
                s.table(x0 + 0.1, 5.3, [1.55, 1.3, 1.3, 1.7],
                        [['FDTA,%s Value (µs)' % f['key'], 'FDTmin', 'FDT max', 'comments'],
                         [us(f['value']), us(f['lo']), us(f['hi']), com]],
                        row_h=0.36, size=11, header_fill='7D7BAE', align=['ctr'] * 4,
                        cell_colors={(1, 0): GREEN if ok else RED})
            if E.fail_msgs and not E.passed:
                msgs.append('%s  %s' % (E.name, E.fail_msgs[0]))
        if msgs:
            s.text(0.4, 6.13, SW - 1.6, 0.55, msgs[:2], size=10.5, bold=True, color=CYAN, autofit=True)

    # ------------------------------------------------------------ CA144 : explication + FDT par commande / APDU
    # (C = comparaison entre samples, calculee plus haut pour la matrice des tests)
    # ATTENTION : 'fails', 'example' sont calcules ici mais NE SONT PLUS UTILISES (les blocs d'explication
    # CA144 qui s'en servaient sont commentes en fin de fichier). Code mort a retirer ou a reactiver.
    fails = [f for E in samples for f in E.apdu_fail]
    example = None
    for E in samples:          # exemple prioritaire : ATQA_AC (comme le rapport type), sinon la pire APDU
        if E.fdt and E.fdt['status'] != 'ok':
            example = dict(E.fdt, sample=E.name)
            break
    if example is None and fails:
        example = max(fails, key=lambda f: abs(f['margin'] - FDT_TOL_MAX / 2))

    if C is not None and C.fdt:
        step('FDT par commande...')
        rc.chart_fdt(C, B.img('cmp_fdt.png'), lang='en')
        s = B.slide('CA144 – FDT margin per command and per sample')
        s.image(B.img('cmp_fdt.png'), 0.45, 1.15, w=9.1, h=5.5)
        _key_box(s, _fdt_points_en(C))
    if any(E.apdu for E in samples):
        step('FDT par APDU...')
        _slides_apdu(B, samples)

    # ------------------------------------------------------------ LMA
    # Deux samples par slide, empiles verticalement (pas de 2,95 pouces). Fleche + verdict CA131 a droite.
    lma = [E for E in samples if E.lma]
    if lma:
        step('LMA...')
        _slide_ca131(B)                # slide d'explication CA131 (avant les graphes LMA)
        for k in range(0, len(lma), 2):
            s = B.slide('CA131 LMA comparison')
            for j, E in enumerate(lma[k:k + 2]):
                y = 0.95 + j * 2.95             # ordonnee du bloc (j = 0 haut, j = 1 bas)
                chart_lma(E, B.img('lma_%d.png' % (k + j)))
                s.image(B.img('lma_%d.png' % (k + j)), 0.9, y + 0.3, w=11.0, h=2.7)
                s.text(5.3, y - 0.02, 4.0, 0.42, title_of(E), size=16, color='7F7FA0', align='r', anchor='ctr')
                s.rect(9.35, y + 0.05, 1.5, 0.32, '6E6E9E', geom='leftArrow', alpha=75)
                s.text(11.0, y - 0.02, 2.2, 0.42, E.lma_verdict or '-', size=17, color='1A1A1A', anchor='ctr')
    if C is not None and C.lma:
        rc.chart_lma(C, B.img('cmp_lma.png'), lang='en')
        s = B.slide('CA131 – LMA: Vpp min per position and per sample')
        s.image(B.img('cmp_lma.png'), 0.45, 1.15, w=9.1, h=5.5)
        _key_box(s, _lma_points_en(C))

    # ------------------------------------------------------------ tests Combination
    if any(E.combis for E in samples):
        step('Tests Combination...')
        from report_combination import slides_combination      # import tardif (evite l'import circulaire)
        slides_combination(B, [E for E in samples if E.combis], o)

    # ------------------------------------------------------------ contact
    # Lignes de contact : nom (contact_name, sinon author), service, telephone, mail ; ignores si vides.
    s = B.slide('')
    s.text(0.6, 1.0, 6, 0.9, 'Contact', size=36, bold=True, color=NAVY)
    lines = [x for x in (o.get('contact_name') or o.get('author'), o.get('contact_service'),
                         o.get('contact_phone'), o.get('contact_mail')) if x]
    s.text(0.6, 2.2, 8, 3, lines or ['-'], size=20, color=NAVY)

    step('Écriture du PowerPoint...')
    B.prs.save(out_path)
    return out_path


def _names(lst):
    """Liste de noms -> 'A, B and C' ('A and B' pour deux, '' pour une liste vide, 'A' pour un seul)."""
    return ', '.join(lst[:-1]) + ' and ' + lst[-1] if len(lst) > 1 else (lst[0] if lst else '')


def _conclusion(samples, bench):
    """Texte de la conclusion genere automatiquement a partir des resultats des samples.

    Retour : liste de paragraphes (dict 'runs'/'space' pour pptx_writer). Contenu, dans l'ordre :
      1. samples conformes (sans FAIL), 2. samples en echec groupes par liste de tests en echec,
      3. retests Combination, 4. echecs Combination (score < 90 %) et mismatch de nom de feuille Excel,
      5. score Combination global, 6. sens du decalage FDT (trop rapide / trop lent),
      7. comparaison de frequence entre samples conformes et en echec, 8. LMA la plus haute / basse.
    Textes en anglais (langue du rapport). Liste vide -> 'No result.'.
    """
    ok = [E for E in samples if E.passed]
    ko = [E for E in samples if not E.passed]
    paras = []

    def fr(E):
        """' (16,94Mhz)' si la frequence du sample est saisie, sinon ''."""
        return ' (%sMhz)' % E.extra['freq'] if E.extra.get('freq') else ''

    if ok:
        word = '' if all('sample' in E.name.lower() for E in ok) else ('Samples ' if len(ok) > 1 else 'Sample ')
        txt = '%s%s compliant with %s analog tests' % (word,
                                                     _names([E.name + fr(E) for E in ok]) + (' are' if len(ok) > 1 else ' is'), bench)
        paras.append({'runs': [(txt + '.', {'hl': YELLOW})], 'space': 12})
    # echecs regroupes : un paragraphe par groupe de samples ayant les memes tests en echec
    groups = {}
    for E in ko:
        groups.setdefault(tuple(E.fail_tests), []).append(E.name + fr(E))
    for tests, names in groups.items():
        paras.append({'runs': [('%s fail%s %s.' % (_names(names), '' if len(names) > 1 else 's',
                                                   _names([test_label(t) for t in tests])), {})], 'space': 12})
    retests = ['%s %s (%d positions, first pass %s%%)' % (E.name, c.condition, len(c.retested),
                                                            _fmt_num(c.first_score, 1))
               for E in samples for c in E.combis if c.retested and c.first_score is not None and c.first_score < 90]
    if retests:
        paras.append({'runs': [('Combination: manual retests were needed to pass on %s.' % _names(retests), {})],
                      'space': 12})
    # tests Combination en echec (score global < 90 %) : condition, hauteurs sous le critere
    for E in samples:
        for c in E.combis:
            if not c.passed:
                low = ['%d cm at %.0f%%' % (h, v) for h, v in c.per_height.items() if not c.height_ok[h]]
                paras.append({'runs': [('%s fails the combination test on %s (%s%%%s).' % (
                    E.name, c.condition, _fmt_num(c.score, 1), ', ' + ', '.join(low) if low else ''),
                    {'color': RED})], 'space': 12})
            if c.sample_mismatch:
                paras.append({'runs': [('Check %s %s: the Excel sheet name refers to Sample %d.'
                                        % (E.name, c.condition, c.sample_mismatch), {'italic': True})],
                              'space': 12})
    combi = [E for E in samples if E.extra.get('combi')]
    if combi:
        paras.append({'runs': [('Combination tests (target ≥ 90%%): %s.' % ', '.join(
            '%s %s' % (E.name, E.extra['combi']) for E in combi), {})], 'space': 12})
    fast = [E for E in samples if E.fdt and E.fdt['status'] == 'fast']
    slow = [E for E in samples if E.fdt and E.fdt['status'] == 'slow']
    if fast:
        paras.append({'runs': [('The CA144 fails (Type A frame delay time) mean the samples answer too early '
                                '(FDT below the minimum): the chip response is a bit too fast.', {})], 'space': 12})
    if slow:
        paras.append({'runs': [('FDT above the maximum on %s: the chip response is a bit too slow.'
                                % _names([E.name for E in slow]), {})], 'space': 12})
    # Frequence saisie (texte '16,35' ou '16.35') convertie en float. Si la saisie n'est pas numerique,
    # float() leve ValueError : tout le bloc est alors ignore (try/except ci-dessous).
    fq = lambda E: float(E.extra['freq'].replace(',', '.'))      # noqa: E731
    try:
        fok = [fq(E) for E in ok if E.extra.get('freq')]
        fko = [fq(E) for E in ko if E.extra.get('freq')]
        if fok and fko:
            # Phrase seulement si les plages ne se chevauchent pas : 'lower' = tous les echecs sous tous les
            # passes ; 'higher' = inverse ; None = chevauchement, pas de phrase.
            rel = 'lower' if max(fko) < min(fok) else ('higher' if min(fko) > max(fok) else None)
            if rel:
                rng = lambda v: (_fmt_num(min(v)) if min(v) == max(v)                       # noqa: E731
                                 else '%s to %s' % (_fmt_num(min(v)), _fmt_num(max(v)))) + 'Mhz'
                paras.append({'runs': [('Failing samples have a %s frequency (%s) than passing samples (%s).'
                                        % (rel, rng(fko), rng(fok)), {})], 'space': 12})
    except ValueError:
        pass
    lm = sorted([E for E in samples if E.lma_mean is not None], key=lambda E: E.lma_mean)
    if len(lm) > 1:
        paras.append({'runs': [('Highest LMA: %s (mean %s mV); lowest LMA: %s (mean %s mV).'
                                % (lm[-1].name + fr(lm[-1]), _fmt_num(lm[-1].lma_mean, 1), lm[0].name + fr(lm[0]),
                                   _fmt_num(lm[0].lma_mean, 1)), {})], 'space': 12})
    if not paras:
        # Piege : ici on ajoute une CHAINE brute, alors que les autres elements sont des dict
        # {'runs': ..., 'space': ...}. Verifier que pptx_writer.text accepte les deux formes.
        paras.append('No result.')
    return paras


def _slide_ca131(B):
    """Slide d'explication EMVCo CA131 (LMA), meme style que les autres slides EMVCo (deux colonnes).

    B   : Builder de slides.
    lma : liste des samples ayant des mesures LMA (E.lma non vide).
    Gauche : ce que le test verifie et le principe de mesure. Droite : comment lire les resultats
    et ce que dit ce rapport (sample au LMA moyen le plus eleve).
    """
    s = B.prs.add_slide()
    s.rect(0, 0, SW, SH, '1F6FB5')
    s.rect(SW * 0.38, 0, SW * 0.62, SH, '2E86C8', alpha=60)
    s.rect(-0.3, 2.2, 6.4, SH - 2.2, '2B2C6E', geom='homePlate', alpha=88)
    s.text(0.6, 0.2, SW - 1.2, 0.8, 'EMVCo CA131: load modulation amplitude', size=26, bold=True, color=CYAN, anchor='ctr')


    
    
    
        




# Blocs desactives (commentes) : anciennes slides d'explication CA144 / CA131, conservees comme reference
# textuelle. Ils ne sont pas appeles par build_eval_report. Le texte anglais des slides est a reprendre tel quel.
# def _slide_ca144(B, f):
#     """f : exemple en echec {sample, key, value, lo, hi, status} (ou None)."""
#     s = B.slide('EMVCo CA144: Type A frame delay time')
#     left = [('What the test checks', ['The card’s response timing during Type A initialization and anticollision.',
#                                       'Frame delay time (FDT) is the interval between the reader’s transmission '
#                                       'and the start of the card’s response.']),
#             ('Measurement principle', ['1. The test reader sends a command.', '2. The bench measures the card’s FDT.',
#                                        '3. The result must fall within the specified timing window, including '
#                                        'tolerance.'])]
#     _two_cols(s, left, [])
#     if f is not None:
#         early = f['status'] == 'fast'
#         paras = [{'runs': [('Example from this report', {'bold': True, 'color': CYAN, 'size': 17})], 'space': 4},
#                  {'runs': [('%s – FDTA,PICC,%s' % (f['sample'], f['key']), {'bold': True})], 'space': 12},
#                  {'runs': [('Measured FDT        ', {}), ('%.3f /fc' % f['value'], {'bold': True, 'color': RED,
#                                                                                     'size': 20})], 'space': 12},
#                  {'runs': [('Required interval    ', {}), ('%g–%g /fc' % (round(f['lo'], 3), round(f['hi'], 3)),
#                                                           {'bold': True})], 'space': 12},
#                  {'runs': [('Reported tolerance  ', {}), ('±1 /fc', {'bold': True})], 'space': 12},
#                  {'runs': [('FAIL: the response starts too %s' % ('early' if early else 'late'),
#                             {'bold': True, 'color': RED, 'size': 19})], 'space': 16},
#                  {'runs': [('The measured FDT remains %s the %s limit even with the reported tolerance.'
#                             % ('below' if early else 'above', 'lower' if early else 'upper'), {'hl': YELLOW})],
#                   'space': 2}]
#         s.text(6.75, 1.0, 6.0, 5.1, paras, size=16, color=NAVY, autofit=True)
#     s.text(0.6, SH - 1.0, SW - 1.6, 0.3, '1/fc = one carrier period (1/13.56 MHz). FDT limits: n·128+20 or '
#            'n·128+84 /fc, window +5.424 /fc, tolerance ±1 /fc.', size=9, color=NAVY)


# def _slide_ca131(B, lma):
#     """Slide d'explication CA131 (LMA) avec la phrase de synthese surlignee."""
#     s = B.slide('EMVCo CA131: load modulation amplitude')
#     hi = max(lma, key=lambda E: E.lma_mean)
#     left = [('What the test checks', ['Load modulation amplitude (LMA) describes the strength of the card’s reply '
#                                       'as detected by the test reader.',
#                                       'The card changes its electrical load to send data back to the reader.']),
#             ('Measurement principle', ['The test bench powers the card and triggers a reply under prescribed '
#                                        'conditions.', 'It measures LMA at the required positions and compares the '
#                                        'results with the applicable limits.'])]
#     right = [('How to read the results', ['Check the measured amplitude against the limit for each test condition.',
#                                           'A low LMA can make the card’s reply harder for a reader to detect. LMA alone '
#                                           'does not establish overall EMVCo compliance.']),
#              ('In this report', ['The next slide%s plot minimum, maximum and mean LMA in mV for %s.'
#                                  % ('s' if len(lma) > 2 else '', _names([E.name for E in lma]))]
#               + ([[('%s has the highest LMA (mean %s mV).' % (title_of(hi), _fmt_num(hi.lma_mean, 1)),
#                     {'hl': YELLOW})]] if len(lma) > 1 else []))]
#     _two_cols(s, left, right)


# =========================================================================== CA144 : toutes les APDU
def chart_apdu(samples, keys, path):
    """CA144 : marge FDT de chaque commande / APDU, un point par mesure et par sample,
    valeurs hors plage entourees en rouge.

    keys : cles APDU ordonnees (voir apdu_order) ; un groupe de colonnes par cle, une colonne decalee par
    sample : decalage (i - (n-1)/2) * 0,72/n pour que les samples ne se superposent pas.
    Par cle : points fins = mesures individuelles (transparence), trait vertical = min..max, gros point
    blanc bordé = moyenne. Cercle rouge = mesure hors [FDT_LO ; FDT_HI].
    """
    n = len(samples)
    fig, ax = plt.subplots(figsize=(12.6, 4.9), dpi=180)
    ax.axhspan(FDT_LO, FDT_HI, color='#E8F6F2', zorder=0)
    ax.axhline(0, color='#888899', lw=0.8, ls='--')
    allv = []
    for i, E in enumerate(samples):
        col = rc.scol(i)
        for xi, k in enumerate(keys):
            ms = E.apdu_margin.get(k)
            if not ms:
                continue
            x = xi + (i - (n - 1) / 2) * (0.72 / max(n, 1))
            allv += ms
            ax.scatter([x] * len(ms), ms, s=14, color=col, alpha=0.35, lw=0, zorder=2)
            if len(ms) > 1:
                ax.vlines(x, min(ms), max(ms), color=col, lw=1.4, zorder=3)
            ax.scatter([x], [sum(ms) / len(ms)], s=42, color=col, edgecolor='white', lw=0.8, zorder=4)
            bad = [m for m in ms if m < FDT_LO or m > FDT_HI]
            if bad:
                ax.scatter([x] * len(bad), bad, s=120, facecolor='none', edgecolor='#E0202A', lw=1.8, zorder=5)
    ax.set_xticks(range(len(keys)))
    ax.set_xticklabels([apdu_label(k) for k in keys], rotation=55, ha='right', fontsize=8.5)
    ax.set_xlim(-0.6, len(keys) - 0.4)
    ax.set_ylim(min([FDT_LO - 0.6] + [v - 0.4 for v in allv]), max([FDT_HI + 0.6] + [v + 0.4 for v in allv]))
    ax.set_ylabel('FDT − nominal FDT (1/fc)')
    ax.grid(axis='x', visible=False)
    leg = [Line2D([], [], color=rc.scol(i), lw=3, marker='o', ms=7, mec='white', label=E.name)
           for i, E in enumerate(samples)]
    leg += [Line2D([], [], ls='', marker='o', ms=10, mfc='none', mec='#E0202A', mew=1.8, label='Out of range'),
            matplotlib.patches.Patch(color='#E8F6F2', label='Accepted range [%g ; +%g]' % (FDT_LO, FDT_HI))]
    fig.legend(handles=leg, loc='lower center', ncol=min(len(leg), 6), fontsize=9.5, frameon=False)
    fig.tight_layout(rect=(0, 0.08, 1, 1))
    fig.savefig(path)
    plt.close(fig)


def _slides_apdu(B, samples):
    """Slides CA144 'toutes les APDU' : graphe + encadre, puis tableau(x) des marges.

    Cles = union des APDU de tous les samples, triees par apdu_order. Le tableau est pagine (14 lignes).
    Colonnes : commande, marge nominale (deduite de la 1re valeur : v - marge), puis une colonne par sample
    (une valeur, ou 'min … max (n)' si plusieurs mesures). Cellule rouge si une mesure est hors plage.
    """
    keys = sorted({k for E in samples for k in E.apdu}, key=apdu_order)
    chart_apdu(samples, keys, B.img('apdu.png'))
    s = B.slide('CA144 – FDT per APDU (all commands tested)')
    s.image(B.img('apdu.png'), 0.4, 1.1, w=9.2, h=5.6)
    pts = []
    for E in samples:
        ms = [m for v in E.apdu_margin.values() for m in v]
        if ms:
            pts.append(_kp(E.name + ': ', 'margins from %+.2f to %+.2f /fc over %d commands.'
                           % (min(ms), max(ms), len(E.apdu))))
    fails = [f for E in samples for f in E.apdu_fail]
    if fails:
        for f in fails[:4]:
            pts.append(_kp('Out of range: ', '%s %s = %.3f /fc (%+.2f) – response too %s.' % (
                f['sample'], apdu_label(f['key']), f['value'], f['margin'],
                'early' if f['status'] == 'fast' else 'late'), RED))
    else:
        pts.append(_kp('', 'All APDUs are within the accepted range.', GREEN))
    _key_box(s, pts)

    # tableau : marge par APDU et par sample
    per = 14
    for k0 in range(0, len(keys), per):
        chunk = keys[k0:k0 + per]
        rows = [['FDTA,PICC command', 'Nominal (/fc)'] + [E.name for E in samples]]
        fills, colors = {}, {}
        for i, k in enumerate(chunk, 1):
            nom = next((v - fdt_margin(v)[2] for E in samples for v in E.apdu.get(k, [])), None)
            r = [apdu_label(k), '%g' % nom if nom is not None else '-']
            for j, E in enumerate(samples):
                ms = E.apdu_margin.get(k)
                if not ms:
                    r.append('-')
                    continue
                r.append('%+.2f' % ms[0] if len(ms) == 1 else '%+.2f … %+.2f (%d)' % (min(ms), max(ms), len(ms)))
                if any(m < FDT_LO or m > FDT_HI for m in ms):
                    fills[(i, 2 + j)] = 'FBD5D9'
                    colors[(i, 2 + j)] = 'A01020'
            rows.append(r)
        s = B.slide('CA144 – FDT margin per APDU (/fc)' + (' (%d)' % (k0 // per + 1) if len(keys) > per else ''))
        cw = [2.6, 1.5] + [min(2.6, (SW - 1.2 - 4.1) / max(len(samples), 1))] * len(samples)
        s.table(0.6, 1.25, cw, rows, row_h=min(0.34, 5.2 / len(rows)), size=11, header_fill='7D7BAE',
                cell_fills=fills, cell_colors=colors, align=['l', 'ctr'] + ['ctr'] * len(samples))
        s.text(0.6, SH - 1.05, SW - 1.8, 0.35, 'Margin = measured FDT − nominal FDT (n·128+20 or n·128+84 /fc). '
               'Accepted range [%g ; +%g] /fc (window +5.424 /fc, tolerance ±1 /fc). Red = out of range.'
               % (FDT_LO, FDT_HI), size=9.5, color=GREY)


# =========================================================================== encadre "Key points"
def _kp(head, txt, color=None):
    """Paragraphe a puce de l'encadre 'Key points' (debut en gras, couleur optionnelle).

    head : fragment en gras (peut etre '' ) ; txt : texte normal ; color : couleur du texte (hex sans '#').
    Retour : dict {'runs', 'bullet', 'space'} attendu par pptx_writer.text.
    """
    runs = ([(head, {'bold': True})] if head else []) + [(txt, {'color': color} if color else {})]
    return {'runs': runs, 'bullet': True, 'space': 6}


def _key_box(s, paras, x=9.75, y=1.25, w=3.15, h=5.4):
    """Encadre 'Key points' a droite d'une slide.

    Bandeau NAVY de 0,45 pouce titre 'Key points', puis zone de texte (fond gris clair, marge 0,12) sous le
    bandeau, avec retrecissement automatique (autofit). paras vide -> un tiret.
    """
    s.rect(x, y, w, 0.45, NAVY, 'Key points', size=13)
    s.text(x, y + 0.55, w, h - 0.55, paras or [_kp('', '-')], size=11, color=NAVY, autofit=True, fill='F4F5FA',
           inset=0.12)


def _fdt_points_en(C):
    """Texte 'Key points' des marges FDT par commande entre samples.

    C.fdt[(indice_sample, banc)] = {commande: [marges]} ; on calcule par banc l'intervalle [min ; max] de
    toutes les marges de chaque sample, et la liste des samples dont une marge sort de [FDT_LO ; FDT_HI].
    """
    out = []
    for b in C.benches:
        rng = []
        for i, S in enumerate(C.samples):
            vals = [m for ms in C.fdt.get((i, b), {}).values() for m in ms]
            if vals:
                rng.append((S.name, min(vals), max(vals), all(FDT_LO <= v <= FDT_HI for v in vals)))
        if rng:
            out.append(_kp(b + ': ', ', '.join('%s [%+.2f ; %+.2f]' % r[:3] for r in rng) + ' /fc.'))
            bad = [r[0] for r in rng if not r[3]]
            out.append(_kp('', ('Out of range: ' + ', '.join(bad)) if bad else 'All samples within the accepted '
                           'range.', RED if bad else GREEN))
    out.append(_kp('', 'ATQA, Activation, I-Block, S(WTX)1, S(WTX)2 : one point per measure, big dot = mean.'))
    return out


def _lma_points_en(C):
    """Texte 'Key points' de la LMA entre samples, un bloc par banc.

    C.lma[(indice_sample, banc)] = {position: tuple} ; d'apres l'usage, tuple[0] = moyenne Vpp min de la
    position, tuple[1] = Vpp min (mV) a cette position. sm = liste (moyenne, nom, position la plus basse,
    Vpp min) trie par moyenne croissante ; l'ecart max est le ratio plus haut / plus bas.
    C.lma_lim[position] = limite min (mV) ; elle est affichee entre parentheses quand elle existe.
    """
    out = []
    for b in C.benches:
        sm = []
        for i, S in enumerate(C.samples):
            d = C.lma.get((i, b))
            if d:
                p = min(d, key=lambda q: d[q][1])      # position ou la Vpp min est la plus faible
                sm.append((sum(st[0] for st in d.values()) / len(d), S.name, p, d[p][1]))
        if not sm:
            continue
        sm.sort()
        out.append(_kp(b + ': ', 'mean Vpp min ' + ', '.join('%s %.1f mV' % (n, a) for a, n, _, _ in sm) + '.'))
        if len(sm) > 1 and sm[0][0]:
            out.append(_kp('', 'Max gap: ×%.1f (%s / %s).' % (sm[-1][0] / sm[0][0], sm[-1][1], sm[0][1])))
        w = min(sm, key=lambda x: x[3])
        lim = C.lma_lim.get(w[2])
        out.append(_kp('Lowest value: ', '%s at %s, %.1f mV%s.' % (w[1], ' '.join(w[2]), w[3],
                                                                  ' (limit %.1f mV)' % lim if lim else '')))
    return out


# =========================================================================== matrice "test x position" (1 sample)
# Couleurs des cases : vert = PASS, rouge = FAIL, orange = INC / ENV / NA, gris clair = position non testee.
GRID_COLORS = {'PASS': ('#D3EFE1', '#0F6E44'), 'FAIL': ('#F8CBD0', '#A8172A')}
GRID_OTHER = ('#FCE6BF', '#8F5600')


def chart_test_grid(E, path):
    """Dessine, pour UN sample, tous les points testes : une ligne par test (CA112, CA121...), une colonne
    par position EMVCo (000, 010, ... 419). Chaque case porte le verdict lu dans le rapport.
    C'est le detail complet des 'N tests executes' annonces par le rapport Keolabs / FIME."""
    tests = sorted({t for t, p in E.verdicts}, key=test_key)
    positions = sorted({p for t, p in E.verdicts}, key=pos_key)
    nr, nc = len(tests), len(positions)
    fig, ax = plt.subplots(figsize=(13.0, 0.75 + 0.33 * nr), dpi=190)
    for r, t in enumerate(tests):
        for c, p in enumerate(positions):
            v = E.verdicts.get((t, p))
            if v is None:                                   # position non testee pour ce test
                ax.add_patch(matplotlib.patches.Rectangle((c + 0.05, r + 0.08), 0.9, 0.84, color='#F2F2F6', lw=0))
                continue
            bg, fg = GRID_COLORS.get(v, GRID_OTHER)
            ax.add_patch(matplotlib.patches.Rectangle((c + 0.05, r + 0.08), 0.9, 0.84, color=bg, lw=0))
            ax.text(c + 0.5, r + 0.52, 'P' if v == 'PASS' else v[:4], ha='center', va='center', fontsize=6.5,
                    color=fg, fontweight='normal' if v == 'PASS' else 'bold')
    ax.set_xlim(0, nc)
    ax.set_ylim(nr, 0)
    ax.set_yticks([r + 0.5 for r in range(nr)])
    ax.set_yticklabels(['%s  %s' % (t, TEST_NAMES.get(t, '')) for t in tests], fontsize=8)
    ax.set_xticks([c + 0.5 for c in range(nc)])
    ax.set_xticklabels([' '.join(p) for p in positions], fontsize=7.5, rotation=90)
    ax.xaxis.tick_top()
    ax.tick_params(length=0)
    ax.grid(False)
    for sp in ax.spines.values():
        sp.set_visible(False)
    # separateurs verticaux entre hauteurs z (0, 1, 2, 3, 4 cm) pour lire plus facilement
    for c in range(1, nc):
        if positions[c][0] != positions[c - 1][0]:
            ax.axvline(c, color='#7D7BAE', lw=1.2)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


def _verdict_points_en(samples):
    """Encadre 'Key points' de la matrice test x sample : nombre de points testes et echecs par sample."""
    out = []
    for E in samples:
        n = len(E.verdicts)
        npass = sum(v == 'PASS' for v in E.verdicts.values())
        if E.fail_tests:
            out.append(_kp(E.name + ': ', '%d/%d PASS – FAIL on %s.' % (npass, n, ', '.join(E.fail_tests)), RED))
        else:
            out.append(_kp(E.name + ': ', '%d/%d PASS.' % (npass, n), GREEN if npass == n else None))
    out.append(_kp('', 'Each cell = PASS / positions tested for that test (all runs of the sample, worst case).'))
    return out
