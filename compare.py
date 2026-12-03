"""Comparaison ENTRE samples (meme projet, plusieurs echantillons) : verdicts, CAB111, LMA, FDT.

Role du fichier :
    Alimente la PARTIE 1 du PowerPoint (comparaison des samples entre eux). Contrairement a
    analysis.py (un sample, FIME vs Keolabs), ici on compare des samples differents sur un
    meme banc. Ne lit pas de fichiers : il travaille sur les SampleResult produits par
    analysis.analyse_sample.

Principe :
    Pour chaque banc present (FIME et/ou Keolabs), on agrege les runs de chaque sample afin de
    pouvoir superposer les samples sur un meme graphe.

Notions metier :
    - CAB111 : mesure de la carte (ecart de Vsense / PICC, "picc" et "picc2") et ratio R par
      hauteur z ; positions de reference CAB_POS (z = 0, 1, 2 cm, r = 0, phi = 0).
    - Run invalide : DeltaVsense,PICC <= 0 ou ratio R negatif -> tout le run est ecarte.
    - Run en double : valeurs CAB strictement identiques a un autre sample => probablement
      un mauvais fichier copie ; le doublon est ecarte et signale.
    - LMA et FDT : repris des SampleResult (voir analysis.py).

Structure du resultat : objet Comparison (C) dont les attributs sont decrits dans compare_samples.
"""
from collections import OrderedDict
from statistics import mean

from analysis import EXCLUDED_TESTS, _agg, pos_key, test_key

# Benchs consideres, dans l'ordre d'affichage.
BENCHES = ('FIME', 'Keolabs')
# Positions CAB111 de reference (z=0, 1, 2 cm, sur le centre de la carte).
CAB_POS = ('000', '100', '200')


class Comparison:
    """Conteneur sans methode : tous les attributs sont ajoutes dynamiquement par compare_samples.

    Attributs principaux : samples, benches, verdicts, tests, vcell, vtotal, v_discr,
    cab, cab_stats, cab_invalid, cab_dupes, lma, lma_lim, lma_pos, fdt.
    """
    pass


def _reports(S, b):
    """Rapports d'un sample pour un banc ('FIME' ou 'Keolabs'). Liste eventuellement vide."""
    return S.fime if b == 'FIME' else S.keo


def _labels(S, b):
    """Libelles des runs d'un sample pour un banc ('FIME R1', 'Keolabs R2'...)."""
    return S.fime_labels if b == 'FIME' else S.keo_labels


def _stats(vals):
    """(moyenne, min, max, nombre) d'une liste de valeurs (None ignores), ou None si vide."""
    vals = [v for v in vals if v is not None]
    return (mean(vals), min(vals), max(vals), len(vals)) if vals else None


def compare_samples(samples, mode='worst'):
    """Prepare la comparaison ENTRE samples (meme banc) a partir des SampleResult.

    Parametres :
        samples : liste de SampleResult (un par sample)
        mode    : mode d'agregation des verdicts multi-runs ('worst', 'first', 'majority')

    Retour : objet Comparison (C) contenant notamment :
      C.verdicts : (i_sample, banc) -> {(test, pos): verdict agrege}
      C.vcell   : (test, i_sample, banc) -> (n PASS, n points, pire verdict)
      C.vtotal  : (i_sample, banc) -> (n PASS, n FAIL, n points)
      C.v_discr : tests dont le verdict differe d'un sample a l'autre sur un meme banc
      C.cab     : CAB111 par sample / banc / position (runs invalides ou en double exclus)
      C.cab_stats : (i, banc, pos, cle) -> (moy, min, max, n) ; cle 'picc', 'picc2' ou 'r'
      C.cab_invalid / C.cab_dupes : runs ecartes, avec la raison (pour l'affichage)
      C.lma     : (i_sample, banc) -> {pos: (moy, min, max, n)} de Vpp min
      C.fdt     : (i_sample, banc) -> {commande: [marges]}
    Utilise par report_compare.py (partie 1) et report_eval.py.
    """
    C = Comparison()
    C.samples = samples
    C.benches = [b for b in BENCHES if any(_reports(S, b) for S in samples)]

    # ------------------------------------------------------------------ verdicts (par banc, tous points)
    # Verdicts agreges par sample et par banc (meme regle d'agregation que analysis.py).
    C.verdicts = {}                              # (i, bench) -> {(test, pos): verdict agrege}
    tests = set()
    for i, S in enumerate(samples):
        for b in C.benches:
            reps = _reports(S, b)
            if not reps:
                continue
            pts = set()
            for r in reps:
                pts |= {k for k in r.verdicts if k[0] not in EXCLUDED_TESTS}
            d = {}
            for k in pts:
                v = _agg([r.verdicts.get(k) for r in reps], mode)
                if v:
                    d[k] = v
            C.verdicts[(i, b)] = d
            tests |= {k[0] for k in d}
    C.tests = sorted(tests, key=test_key)
    # Cellule test x sample x banc : nombre de PASS, nombre de positions, et le pire verdict
    # (ordre de gravite FAIL > INC > ENV > NA > PASS ; 'PASS' si aucun autre).
    C.vcell = {}                                 # (test, i, bench) -> (n_pass, n, pire verdict)
    for (i, b), d in C.verdicts.items():
        for t in C.tests:
            vs = [v for (tt, _), v in d.items() if tt == t]
            if vs:
                worst = next((x for x in ('FAIL', 'INC', 'ENV', 'NA') if x in vs), 'PASS')
                C.vcell[(t, i, b)] = (vs.count('PASS'), len(vs), worst)
    C.vtotal = {k: (sum(v == 'PASS' for v in d.values()), sum(v == 'FAIL' for v in d.values()), len(d))
                for k, d in C.verdicts.items()}
    # Tests discriminants : le pire verdict du test differe d'un sample a l'autre sur un meme banc
    # (ce sont les tests qui "distinguent" les samples, mis en avant dans le PowerPoint).
    C.v_discr = []
    for t in C.tests:
        for b in C.benches:
            w = {i: C.vcell[(t, i, b)][2] for i in range(len(samples)) if (t, i, b) in C.vcell}
            if len(set(w.values())) > 1:
                C.v_discr.append((t, b, w))

    # ------------------------------------------------------------------ CAB111
    # Filtrage des runs CAB111 en trois etapes :
    #   1. doublon : empreinte (picc, picc2 arrondis a 3 decimales) identique a un run d'un AUTRE
    #      sample deja vu -> run ecarte (mauvais fichier) ;
    #   2. invalide : DeltaVsense,PICC <= 0 ou r < 0 -> run ecarte ;
    #   3. sinon, le run est garde pour les positions CAB_POS ayant un ratio r.
    # 'seen' accumule l'empreinte de chaque run non doublon, y compris les runs invalides a l'etape 2.
    # Les doublons ne sont pas ajoutes a 'seen' : le premier exemplaire fait foi.
    # Piege : un run invalide peut donc servir de reference de doublon pour un run suivant.
    C.cab = {}                                   # (i, bench) -> {pos: [(label, {picc, picc2, r})]}
    C.cab_invalid = []                           # (sample, label, pos, raison)
    C.cab_dupes = []                             # (sample, label, sample d'origine, label d'origine)
    seen = []
    for i, S in enumerate(samples):
        for b in C.benches:
            per = OrderedDict()
            for lab, r in zip(_labels(S, b), _reports(S, b)):
                if not r.cab:
                    continue
                fp = {p: (round(d.get('picc', 0), 3), round(d.get('picc2', 0), 3)) for p, d in r.cab.items()}
                dup = next((o for o in seen if o[0] != S.name and fp and
                            all(o[2].get(p) == v for p, v in fp.items())), None)
                if dup:
                    C.cab_dupes.append((S.name, lab, dup[0], dup[1]))
                    continue
                seen.append((S.name, lab, fp))
                # une mesure aberrante (DeltaVsense,PICC <= 0) invalide tout le run
                bad = [p for p, d in sorted(r.cab.items()) if (d.get('picc') or 0) <= 0 or (d.get('r') or 0) < 0]
                if bad:
                    C.cab_invalid.append((S.name, lab, bad, 'ΔVsense,PICC négatif'))
                    continue
                for p in CAB_POS:
                    d = r.cab.get(p)
                    if d and d.get('r') is not None:
                        per.setdefault(p, []).append((lab, d))
            if per:
                C.cab[(i, b)] = per
    C.cab_stats = {}                             # (i, bench, pos, key) -> (moy, min, max, n)
    for (i, b), per in C.cab.items():
        for p, lst in per.items():
            for key in ('picc', 'picc2', 'r'):
                st = _stats([d.get(key) for _, d in lst])
                if st:
                    C.cab_stats[(i, b, p, key)] = st

    # ------------------------------------------------------------------ LMA CA131
    # Limite LMA par position : premiere valeur trouvee tous samples confondus (identique en principe).
    # Pour chaque sample / banc, statistiques (moy, min, max, n) de Vpp min par position.
    C.lma = {}                                   # (i, bench) -> {pos: (moy, min, max, n)}
    C.lma_lim = {}
    for i, S in enumerate(samples):
        for p, v in S.lma_lim.items():
            C.lma_lim.setdefault(p, v)
        for b in C.benches:
            d = {}
            for p in S.lma_pos:
                st = _stats([v.get(p) for lab, v in S.lma_runs.items() if lab.startswith(b)])
                if st:
                    d[p] = st
            if d:
                C.lma[(i, b)] = d
    C.lma_pos = sorted({p for d in C.lma.values() for p in d}, key=pos_key)

    # ------------------------------------------------------------------ FDT CA144
    # Marges FDT regroupees par sample / banc / commande, tous runs confondus (listes de marges /fc).
    C.fdt = {}                                   # (i, bench) -> {cmd: [marges]}
    for i, S in enumerate(samples):
        for b in C.benches:
            d = {}
            for lab, bb, dd in S.fdt_runs:
                if bb == b:
                    for c, ms in dd.items():
                        d.setdefault(c, []).extend(ms)
            if any(d.values()):
                C.fdt[(i, b)] = d
    return C
