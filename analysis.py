"""Calculs de correlation FIME / Keolabs : verdicts, LMA (CA131), FDT (CA144).

Role du fichier :
    Coeur metier de la comparaison entre le banc FIME (rapports .docx) et le banc
    Keolabs (rapports .pdf) pour UN sample. Ce module ne lit aucun fichier : il
    recoit des objets "rapport" deja parses (voir parsers.py) et produit un
    SampleResult qui alimente report.py, compare.py et l'interface.

Donnees d'entree attendues (par rapport, attributs utilises) :
    .bench     : 'FIME' ou 'Keolabs'
    .verdicts  : dict {(test, position): verdict} ; verdict = 'PASS', 'FAIL', 'INC', 'ENV', 'NA' ou None
    .lma       : dict {position: {'min': Vpp min, 'lim': limite min, ...}} (CA131)
    .fdt       : liste de runs ; chaque run = dict {commande FDT: [valeurs brutes]} (CA144)

Notions metier :
    - Position EMVCo = 3 chiffres 'zrp' (z = hauteur 0/1/2, r et phi = position sur la carte).
    - Point compare = couple (test, position) present dans les rapports des DEUX bancs.
    - CA151 (pre-verification) est exclu : il n'a pas de verdict de conformite.
    - LMA (CA131) = Lowest Modulation Amplitude, mesure en Vpp ; on compare le minimum
      mesure par position entre les deux bancs.
    - FDT (CA144) = Frame Delay Time, exprime en marge par rapport a la FDT nominale
      n*128+(20|84) (en /fc) ; la marge doit rester dans [FDT_LO ; FDT_HI].

Fonctions publiques : analyse_sample (point d'entree), sample_status (couleur de pastille).
Fonctions utilitaires : pos_key, pos_label, test_key (tri), _agg (agregation des runs).
"""
from collections import OrderedDict
from statistics import mean, median

from parsers import FDT_CMDS, fdt_margin

# Tests exclus de la comparaison (CA151 = pre-verification, pas de verdict de conformite).
EXCLUDED_TESTS = {'CA151'}
# Bornes de marge FDT acceptees, en /fc, relatives a la FDT nominale (criteres des rapports FIME).
FDT_LO, FDT_HI = -1.0, 6.424
# Libelles lisibles des commandes FDT (cles = noms internes issus de parsers.FDT_CMDS).
FDT_LABELS = {'ATQA': 'ATQA', 'ACTIVATION': 'Activation', 'I-BLOCK': 'I-Block', 'SWTX1': 'S(WTX)1',
              'SWTX2': 'S(WTX)2'}
# Modes d'agregation des verdicts multi-runs, affichables dans l'interface (ordre conserve).
VERDICT_MODES = OrderedDict([
    ('worst', 'Pire cas (un FAIL sur un run = FAIL)'),
    ('first', 'Run 1 FIME vs Run 1 Keolabs'),
    ('majority', 'Verdict majoritaire des runs'),
])


def pos_key(p):
    """Cle de tri d'une position EMVCo '013' -> (0, 1, 3) : z, puis r, puis phi."""
    return (int(p[0]), int(p[1]), int(p[2]))


def pos_label(p):
    """Position '013' -> texte '(0,1,3)' pour l'affichage."""
    return '(%s,%s,%s)' % (p[0], p[1], p[2])


def test_key(t):
    """Cle de tri des tests : CAB111 en premier, puis CA112, CA113... par ordre alphabetique."""
    return (0 if t.startswith('CAB') else 1, t)


def _agg(verdicts, mode):
    """Combine les verdicts de plusieurs runs d'un meme banc en UN verdict selon le mode :
    'worst' (un FAIL/INC suffit), 'first' (1er run), 'majority' (PASS si majorite de PASS).
    """
    vs = [v for v in verdicts if v]
    if not vs:
        return None
    if mode == 'first':
        return vs[0]
    if mode == 'majority':
        n_pass = vs.count('PASS')
        if n_pass * 2 > len(vs):
            return 'PASS'
        mode = 'worst'   # pas de majorite PASS -> verdict le plus defavorable
    # worst
    for v in ('FAIL', 'INC', 'ENV', 'NA'):
        if v in vs:
            return v
    return vs[0]


class SampleResult:
    """Conteneur sans methode : tous les attributs sont ajoutes dynamiquement par analyse_sample.

    Attributs principaux (renseignes par analyse_sample) :
        name, desc            : nom et description du sample
        fime, keo             : listes des rapports FIME / Keolabs
        fime_labels, keo_labels : libelles 'FIME R1', 'Keolabs R2'...
        common, only_fime, only_keo : listes de points (test, position)
        rows                  : une ligne par point commun (test, pos, verdicts FIME, verdicts Keolabs, agreges, identique?)
        n_common, n_same, diffs : compte des points communs, identiques, et liste des ecarts
        per_test              : OrderedDict test -> [nb points, nb identiques]
        intra                 : non-repetabilite (un banc donne des verdicts differents entre ses runs)
        lma_runs, lma_lim, lma_pos, lma_stats, lma_worst, lma_min_margin, lma_outliers : voir analyse_sample
        fdt_runs, fdt_stats, fdt_max_delta, fdt_all_ok, fdt_min_margin, fdt_max_margin : voir analyse_sample
    """
    pass


def analyse_sample(name, desc, reports, mode='worst'):
    """Analyse un sample (correlation FIME / Keolabs) a partir de ses rapports :
    verdicts communs aux deux bancs, ecarts, LMA (CA131), FDT (CA144).
    Retourne un SampleResult utilise par report.py, compare.py et l'interface.

    Parametres :
        name    : nom du sample (str)
        desc    : description (str, ex. 'R20_0267GXLA')
        reports : iterable de rapports (FIME et/ou Keolabs, melanges), voir en-tete du module
        mode    : mode d'agregation des verdicts multi-runs, 'worst' (defaut), 'first' ou 'majority'
    Retour : SampleResult (voir la docstring de SampleResult pour les attributs).
    """
    S = SampleResult()
    S.name, S.desc = name, desc
    S.fime = [r for r in reports if r.bench == 'FIME']
    S.keo = [r for r in reports if r.bench == 'Keolabs']
    S.fime_labels = ['FIME R%d' % (i + 1) for i in range(len(S.fime))]
    S.keo_labels = ['Keolabs R%d' % (i + 1) for i in range(len(S.keo))]

    # ------------------------------------------------------------ verdicts
    def points(reps):
        """Ensemble des couples (test, position) presents dans une liste de rapports.
        CA151 est retire ici, donc il n'entre ni dans les points communs ni dans les ecarts.
        """
        pts = set()
        for r in reps:
            pts |= {k for k in r.verdicts if k[0] not in EXCLUDED_TESTS}
        return pts
    # Points communs = intersection (comparables) ; only_* = points testes sur un seul banc.
    pf, pk = points(S.fime), points(S.keo)
    S.common = sorted(pf & pk, key=lambda k: (test_key(k[0]), pos_key(k[1])))
    S.only_fime = sorted(pf - pk, key=lambda k: (test_key(k[0]), pos_key(k[1])))
    S.only_keo = sorted(pk - pf, key=lambda k: (test_key(k[0]), pos_key(k[1])))
    # Une ligne par point commun. 'same' compare les verdicts AGREGES selon le mode choisi
    # (un point peut etre identique en mode 'first' et different en mode 'worst').
    S.rows = []   # (test, pos, fime_runs, keo_runs, agg_f, agg_k, same)
    for k in S.common:
        fr = [r.verdicts.get(k) for r in S.fime]
        kr = [r.verdicts.get(k) for r in S.keo]
        af, ak = _agg(fr, mode), _agg(kr, mode)
        S.rows.append((k[0], k[1], fr, kr, af, ak, af == ak))
    S.n_common = len(S.rows)
    S.n_same = sum(1 for r in S.rows if r[6])
    S.diffs = [r for r in S.rows if not r[6]]
    # Compte par test : [nb points communs, nb points identiques] (alimente le tableau par test).
    S.per_test = OrderedDict()
    for t, p, fr, kr, af, ak, same in S.rows:
        d = S.per_test.setdefault(t, [0, 0])
        d[0] += 1
        d[1] += 1 if same else 0
    # Non-repetabilite interne : un meme banc donne des verdicts differents entre ses runs
    # (ex. ['PASS', 'FAIL']). Independant du mode d'agregation ; signale un point instable.
    S.intra = []
    for t, p, fr, kr, af, ak, same in S.rows:
        for bench, vv in (('FIME', fr), ('Keolabs', kr)):
            vs = [v for v in vv if v]
            if len(set(vs)) > 1:
                S.intra.append((bench, t, p, vv))

    # ------------------------------------------------------------ LMA (CA131)
    # Une entree par run : label -> {position: Vpp min}. Le label commence par 'FIME' ou 'Keolabs'.
    S.lma_runs = OrderedDict()     # label -> {pos: min}
    # Limite minimale Vpp par position (tiree de la premiere occurrence trouvee dans les rapports).
    S.lma_lim = {}
    for lab, r in list(zip(S.fime_labels, S.fime)) + list(zip(S.keo_labels, S.keo)):
        if r.lma:
            S.lma_runs[lab] = {p: d['min'] for p, d in r.lma.items() if 'min' in d}
            for p, d in r.lma.items():
                if 'lim' in d:
                    S.lma_lim.setdefault(p, d['lim'])
    allpos = set()
    for v in S.lma_runs.values():
        allpos |= set(v)
    S.lma_pos = sorted(allpos, key=pos_key)
    # Pour chaque position : moyenne des runs FIME et moyenne des runs Keolabs, puis
    # ecart delta = Keolabs - FIME (en Vpp) et ecart relatif en % = 100*delta/FIME.
    # Ecart relatif = |Vpp min Keolabs - Vpp min FIME| / FIME (moyenne des runs) selon la notice.
    # Attention : le signe de delta est (Keolabs - FIME), le % est signe, les stats utilisent abs().
    S.lma_stats = []  # pos, fime_mean, keo_mean, delta, delta%
    for p in S.lma_pos:
        # 'startswith' : les labels sont 'FIME R1', 'Keolabs R1'... (voir fime_labels / keo_labels)
        fv = [v[p] for l, v in S.lma_runs.items() if l.startswith('FIME') and p in v]
        kv = [v[p] for l, v in S.lma_runs.items() if l.startswith('Keolabs') and p in v]
        fm = mean(fv) if fv else None
        km = mean(kv) if kv else None
        d = (km - fm) if (fm is not None and km is not None) else None
        S.lma_stats.append((p, fm, km, d, (100 * d / fm) if d is not None and fm else None))
    # ds = positions ayant les deux bancs (delta calculable)
    ds = [s for s in S.lma_stats if s[3] is not None]
    # Synthese : ecart absolu moyen, ecart relatif moyen (%), position la plus ecartee.
    S.lma_mean_abs = mean(abs(s[3]) for s in ds) if ds else None
    S.lma_mean_rel = mean(abs(s[4]) for s in ds) if ds else None
    S.lma_worst = max(ds, key=lambda s: abs(s[3])) if ds else None
    # Marge minimale vs limite min : plus petit (Vpp mesure - limite) sur tous les runs.
    # Un resultat negatif signifie que la limite LMA est depassee.
    S.lma_min_margin = None
    for lab, v in S.lma_runs.items():
        for p, x in v.items():
            if p in S.lma_lim:
                m = x - S.lma_lim[p]
                if S.lma_min_margin is None or m < S.lma_min_margin[0]:
                    S.lma_min_margin = (m, lab, p, x, S.lma_lim[p])
    # Runs atypiques (positionnement carte probablement mauvais) : pour chaque run, ecart
    # relatif moyen a la MEDIANE des AUTRES runs ; signale si > 10 %. Requiert >= 3 runs
    # (sinon la mediane des autres n'est pas fiable) et >= 2 autres runs par position.
    S.lma_outliers = []
    if len(S.lma_runs) >= 3:
        for lab, v in S.lma_runs.items():
            devs = []
            for p, x in v.items():
                others = [w[p] for l2, w in S.lma_runs.items() if l2 != lab and p in w]
                if len(others) >= 2:
                    med = median(others)
                    if med:
                        devs.append(abs(x - med) / med)
            if devs and mean(devs) > 0.10:
                worst = max(((abs(x - median([w[p] for l2, w in S.lma_runs.items() if l2 != lab and p in w])), p)
                             for p, x in v.items()
                             if len([1 for l2, w in S.lma_runs.items() if l2 != lab and p in w]) >= 2))
                S.lma_outliers.append((lab, 100 * mean(devs), worst[1]))

    # ------------------------------------------------------------ FDT (CA144)
    # Chaque run FDT -> (label, banc, {commande: [marges en /fc]}).
    # Si un rapport contient plusieurs runs FDT, le label devient 'FIME R1.1', 'FIME R1.2'...
    S.fdt_runs = []   # (label, bench, {cmd: [marges]})
    for lab, r, bench in ([(l, r, 'FIME') for l, r in zip(S.fime_labels, S.fime)] +
                          [(l, r, 'Keolabs') for l, r in zip(S.keo_labels, S.keo)]):
        for i, run in enumerate(r.fdt):
            lab2 = lab if len(r.fdt) == 1 else '%s.%d' % (lab, i + 1)
            S.fdt_runs.append((lab2, bench, {c: [fdt_margin(x)[2] for x in run.get(c, [])] for c in FDT_CMDS}))
    # Par commande FDT (FDT_CMDS) : statistiques par banc, ecart moyen Keolabs - FIME, et
    # verdict "toutes les marges dans [FDT_LO ; FDT_HI]" (None si aucune donnee).
    S.fdt_stats = []  # cmd, f(mean,min,max,n), k(...), delta, all_in_limits
    for c in FDT_CMDS:
        res = {}
        for bench in ('FIME', 'Keolabs'):
            vals = [m for lab, b, d in S.fdt_runs if b == bench for m in d.get(c, [])]
            # Tuple (moyenne, min, max, nombre de mesures) ; None si le banc n'a pas cette commande.
            res[bench] = (mean(vals), min(vals), max(vals), len(vals)) if vals else None
        f, k = res['FIME'], res['Keolabs']
        delta = (k[0] - f[0]) if f and k else None
        allv = [m for lab, b, d in S.fdt_runs for m in d.get(c, [])]
        ok = all(FDT_LO <= m <= FDT_HI for m in allv) if allv else None
        S.fdt_stats.append((c, f, k, delta, ok))
    # Ecart maximal (valeur absolue) entre bancs, toutes commandes confondues.
    deltas = [abs(s[3]) for s in S.fdt_stats if s[3] is not None]
    S.fdt_max_delta = max(deltas) if deltas else None
    # True si aucune commande hors limites ; all([]) = True quand rien n'est mesure.
    S.fdt_all_ok = all(s[4] for s in S.fdt_stats if s[4] is not None)
    # Marges extremes (marge, label du run, commande) pour les textes de conclusion.
    margins = [(m, lab, c) for lab, b, d in S.fdt_runs for c, ms in d.items() for m in ms]
    S.fdt_min_margin = min(margins) if margins else None
    S.fdt_max_margin = max(margins) if margins else None
    return S


def sample_status(S):
    """Statut visuel d'un sample : 'ok' ou 'warn'.

    'warn' si l'une des conditions suivantes est vraie (sinon 'ok') :
      - au moins un point commun a un verdict different entre bancs ;
      - ecart LMA moyen relatif > 10 % ;
      - ecart FDT maximal entre bancs > 1 /fc ;
      - une marge FDT hors de [FDT_LO ; FDT_HI].
    Utilise pour la couleur des pastilles de l'interface.
    """
    if S.n_common and S.n_same < S.n_common:
        return 'warn'
    if S.lma_mean_rel is not None and S.lma_mean_rel > 10:
        return 'warn'
    if S.fdt_max_delta is not None and S.fdt_max_delta > 1:
        return 'warn'
    if not S.fdt_all_ok:
        return 'warn'
    return 'ok'
