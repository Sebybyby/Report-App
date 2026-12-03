"""Calculations on the parsed reports (no file reading, no drawing).

  - analyse_sample  : ONE sample, FIME vs Keolabs correlation (verdicts, LMA CA131, FDT CA144)
  - compare_samples : several samples compared with each other, bench by bench (verdicts, CAB111, LMA, FDT)

Vocabulary:
  - position = 3 digits 'zrp' (z = height 0..4 cm, r = radius, p = phi angle)
  - point    = (test, position) pair
  - LMA (CA131) = Load Modulation Amplitude (Vpp min per position, mV)
  - FDT (CA144) = Frame Delay Time, compared as a MARGIN vs the nominal FDT n*128 + 20|84 (1/fc)
"""
from statistics import mean, median

from parsers import FDT_CMDS, fdt_margin

EXCLUDED_TESTS = {'CA151'}            # pre-verification, no compliance verdict
FDT_LO, FDT_HI = -1.0, 6.424          # accepted FDT margin range (1/fc)
BENCHES = ('FIME', 'Keolabs')
CAB_POS = ('000', '100', '200')       # CAB111 positions (z = 0, 1, 2 cm)
FDT_LABELS = {'ATQA': 'ATQA', 'ACTIVATION': 'Activation', 'I-BLOCK': 'I-Block', 'SWTX1': 'S(WTX)1',
              'SWTX2': 'S(WTX)2'}
TEST_NAMES = {
    'CAB111': 'Influence on the field', 'CA112': 'Power Off', 'CA113': 'Power On',
    'CA121': 'Min power level', 'CA122': 'Max power level', 'CA123': 'Nom power level',
    'CA124': 'Min carrier freq', 'CA125': 'Max carrier freq', 'CA126': 'Min t1', 'CA127': 'Max t1',
    'CA131': 'Load modulation (LMA)', 'CA132': 'Subcarrier freq', 'CA133': 'Subcarrier modulation',
    'CA134': 'Disturbances', 'CA143': 'Bit coding / desync', 'CA144': 'Timings (FDT)',
}
# How to combine the verdicts of several runs of the same bench: key -> (title, description)
MODES = {
    'worst': ('Worst case', 'A single FAIL / INC run is enough to downgrade the bench. '
                            'The strictest mode, recommended for a qualification.'),
    'first': ('Run 1 vs Run 1', 'Only compares the first report of each bench. Handy for a quick comparison.'),
    'majority': ('Majority verdict', 'PASS if most runs are PASS; otherwise the worst verdict is kept.'),
}


def pos_key(p):
    """Sort key of a position: '013' -> (0, 1, 3)."""
    return int(p[0]), int(p[1]), int(p[2])


def pos_label(p):
    """'013' -> '(0,1,3)'"""
    return '(%s,%s,%s)' % (p[0], p[1], p[2])


def test_key(t):
    """Sort key of a test: CAB111 first, then CA112, CA113..."""
    return 0 if t.startswith('CAB') else 1, t


def point_key(k):
    return test_key(k[0]), pos_key(k[1])


def combine_verdicts(verdicts, mode):
    """Verdicts of several runs -> one verdict ('worst', 'first' or 'majority', see MODES)."""
    vs = [v for v in verdicts if v]
    if not vs:
        return None
    if mode == 'first':
        return vs[0]
    if mode == 'majority' and vs.count('PASS') * 2 > len(vs):
        return 'PASS'
    return next((v for v in ('FAIL', 'INC', 'ENV', 'NA') if v in vs), vs[0])


def tested_points(reports):
    """All (test, position) points with a verdict in these reports (CA151 excluded)."""
    return {k for r in reports for k, v in r.verdicts.items() if v and k[0] not in EXCLUDED_TESTS}


def combined_verdicts(reports, mode):
    """{point: combined verdict} over all the runs of one bench."""
    return {k: combine_verdicts([r.verdicts.get(k) for r in reports], mode) for k in tested_points(reports)}


def _stats(vals):
    """(mean, min, max, count) of the non-None values, or None."""
    vals = [v for v in vals if v is not None]
    return (mean(vals), min(vals), max(vals), len(vals)) if vals else None


def apdu_order(k):
    """Sort key of an FDT key: ACTIVATION, ATQA (+ AC, SAK...), I-BLOCK APDU1..n, S(WTX)1..n."""
    base, _, rest = k.partition('_')
    grp = {'ACTIVATION': 0, 'ATQA': 1, 'I-BLOCK': 2}.get(base, 3 if base.startswith('SWTX') else 4)
    num = int(''.join(ch for ch in rest if ch.isdigit()) or 0) if rest.startswith('APDU') else -1
    return grp, base, num, rest


def apdu_label(k):
    """'I-BLOCK_APDU7' -> 'I-Block APDU7', 'SWTX1_APDU4' -> 'S(WTX)1 APDU4'."""
    base, _, rest = k.partition('_')
    base = {'I-BLOCK': 'I-Block', 'ACTIVATION': 'Activation'}.get(base, base)
    if base.startswith('SWTX'):
        base = 'S(WTX)' + base[4:]
    return base + (' ' + rest if rest else '')


# =========================================================================== one sample: FIME vs Keolabs
class SampleResult:
    """Result of analyse_sample (attributes are set there)."""


def analyse_sample(name, desc, reports, mode='worst'):
    """Correlation FIME / Keolabs of one sample.

    Main attributes of the result S:
      fime, keo, fime_labels, keo_labels : reports and run labels ('FIME R1', 'Keolabs R2'...)
      common, only_fime, only_keo         : points tested on both benches / on one bench only
      rows  : (test, pos, fime verdicts, keolabs verdicts, fime combined, keolabs combined, same?) per common point
      n_common, n_same, diffs, per_test {test: [n points, n same]}, intra (unstable verdicts within a bench)
      lma_runs {run label: {pos: Vpp min}}, lma_lim, lma_pos, lma_stats (pos, fime mean, keo mean, delta, delta %)
      lma_mean_abs, lma_mean_rel, lma_worst, lma_min_margin, lma_outliers
      fdt_runs (label, bench, {cmd: [margins]}), fdt_stats (cmd, fime stats, keo stats, delta, all ok?)
      fdt_max_delta, fdt_all_ok, fdt_min_margin, fdt_max_margin
    """
    S = SampleResult()
    S.name, S.desc = name, desc
    S.fime = [r for r in reports if r.bench == 'FIME']
    S.keo = [r for r in reports if r.bench == 'Keolabs']
    S.fime_labels = ['FIME R%d' % (i + 1) for i in range(len(S.fime))]
    S.keo_labels = ['Keolabs R%d' % (i + 1) for i in range(len(S.keo))]
    runs = list(zip(S.fime_labels, S.fime)) + list(zip(S.keo_labels, S.keo))

    # ---- verdicts
    def points(reps):
        return {k for r in reps for k in r.verdicts if k[0] not in EXCLUDED_TESTS}
    pf, pk = points(S.fime), points(S.keo)
    S.common = sorted(pf & pk, key=point_key)
    S.only_fime = sorted(pf - pk, key=point_key)
    S.only_keo = sorted(pk - pf, key=point_key)
    S.rows = []
    for k in S.common:
        fr = [r.verdicts.get(k) for r in S.fime]
        kr = [r.verdicts.get(k) for r in S.keo]
        af, ak = combine_verdicts(fr, mode), combine_verdicts(kr, mode)
        S.rows.append((k[0], k[1], fr, kr, af, ak, af == ak))
    S.n_common = len(S.rows)
    S.n_same = sum(1 for r in S.rows if r[6])
    S.diffs = [r for r in S.rows if not r[6]]
    S.per_test = {}
    for t, p, fr, kr, af, ak, same in S.rows:
        d = S.per_test.setdefault(t, [0, 0])
        d[0] += 1
        d[1] += 1 if same else 0
    S.intra = [(bench, t, p, vv) for t, p, fr, kr, af, ak, same in S.rows
               for bench, vv in (('FIME', fr), ('Keolabs', kr)) if len({v for v in vv if v}) > 1]

    # ---- LMA (CA131): Vpp min per run and per position
    S.lma_runs, S.lma_lim = {}, {}
    for lab, r in runs:
        if r.lma:
            S.lma_runs[lab] = {p: d['min'] for p, d in r.lma.items() if 'min' in d}
            for p, d in r.lma.items():
                if 'lim' in d:
                    S.lma_lim.setdefault(p, d['lim'])
    S.lma_pos = sorted({p for v in S.lma_runs.values() for p in v}, key=pos_key)
    S.lma_stats = []
    for p in S.lma_pos:
        fv = [v[p] for l, v in S.lma_runs.items() if l.startswith('FIME') and p in v]
        kv = [v[p] for l, v in S.lma_runs.items() if l.startswith('Keolabs') and p in v]
        fm = mean(fv) if fv else None
        km = mean(kv) if kv else None
        d = (km - fm) if (fm is not None and km is not None) else None        # delta = Keolabs - FIME
        S.lma_stats.append((p, fm, km, d, (100 * d / fm) if d is not None and fm else None))
    ds = [s for s in S.lma_stats if s[3] is not None]
    S.lma_mean_abs = mean(abs(s[3]) for s in ds) if ds else None
    S.lma_mean_rel = mean(abs(s[4]) for s in ds) if ds else None
    S.lma_worst = max(ds, key=lambda s: abs(s[3])) if ds else None
    # lowest margin vs the min limit: (margin, run, pos, value, limit); negative = limit exceeded
    S.lma_min_margin = None
    for lab, v in S.lma_runs.items():
        for p, x in v.items():
            if p in S.lma_lim and (S.lma_min_margin is None or x - S.lma_lim[p] < S.lma_min_margin[0]):
                S.lma_min_margin = (x - S.lma_lim[p], lab, p, x, S.lma_lim[p])
    # Outlier runs (card probably badly positioned): mean deviation vs the MEDIAN of the other runs > 10 %.
    # Needs >= 3 runs, and >= 2 other runs per position.
    S.lma_outliers = []
    if len(S.lma_runs) >= 3:
        for lab, v in S.lma_runs.items():
            cand = []                                                   # (abs deviation, pos, median)
            for p, x in v.items():
                others = [w[p] for l2, w in S.lma_runs.items() if l2 != lab and p in w]
                if len(others) >= 2:
                    med = median(others)
                    cand.append((abs(x - med), p, med))
            devs = [d / med for d, p, med in cand if med]
            if devs and mean(devs) > 0.10:
                worst = max((d, p) for d, p, med in cand)
                S.lma_outliers.append((lab, 100 * mean(devs), worst[1]))

    # ---- FDT (CA144): margins vs the nominal FDT
    S.fdt_runs = []
    for lab, r in runs:
        bench = r.bench
        for i, run in enumerate(r.fdt):
            lab2 = lab if len(r.fdt) == 1 else '%s.%d' % (lab, i + 1)       # 'FIME R1.2' if several runs
            S.fdt_runs.append((lab2, bench, {c: [fdt_margin(x)[2] for x in run.get(c, [])] for c in FDT_CMDS}))
    S.fdt_stats = []
    for c in FDT_CMDS:
        f, k = [_stats([m for lab, b, d in S.fdt_runs if b == bench for m in d.get(c, [])]) for bench in BENCHES]
        allv = [m for lab, b, d in S.fdt_runs for m in d.get(c, [])]
        S.fdt_stats.append((c, f, k, (k[0] - f[0]) if f and k else None,
                            all(FDT_LO <= m <= FDT_HI for m in allv) if allv else None))
    deltas = [abs(s[3]) for s in S.fdt_stats if s[3] is not None]
    S.fdt_max_delta = max(deltas) if deltas else None
    S.fdt_all_ok = all(s[4] for s in S.fdt_stats if s[4] is not None)
    margins = [(m, lab, c) for lab, b, d in S.fdt_runs for c, ms in d.items() for m in ms]
    S.fdt_min_margin = min(margins) if margins else None
    S.fdt_max_margin = max(margins) if margins else None
    return S


def sample_status(S):
    """'warn' if a verdict differs, LMA deviation > 10 %, FDT delta > 1 /fc or FDT out of range; else 'ok'."""
    if S.n_common and S.n_same < S.n_common:
        return 'warn'
    if S.lma_mean_rel is not None and S.lma_mean_rel > 10:
        return 'warn'
    if S.fdt_max_delta is not None and S.fdt_max_delta > 1:
        return 'warn'
    return 'ok' if S.fdt_all_ok else 'warn'


def single_bench(S, mode='worst'):
    """Summary of a sample tested on ONE bench only (no correlation possible)."""
    reps = S.fime or S.keo
    agg = list(combined_verdicts(reps, mode).values())
    vpp = [v for runs in S.lma_runs.values() for v in runs.values()]
    fdt = [m for _, _, d in S.fdt_runs for ms in d.values() for m in ms]
    return dict(bench='FIME' if S.fime else 'Keolabs', n=len(agg), n_pass=agg.count('PASS'),
                n_fail=agg.count('FAIL'), vpp=min(vpp) if vpp else None,
                fdt=(min(fdt), max(fdt)) if fdt else None, fdt_ok=all(FDT_LO <= m <= FDT_HI for m in fdt))


# =========================================================================== several samples
class Comparison:
    """Result of compare_samples (attributes are set there)."""


def compare_samples(samples, mode='worst'):
    """Compare samples with each other on the same bench (from the SampleResult objects).

    C.verdicts {(i, bench): {point: verdict}}, C.tests, C.vcell {(test, i, bench): (n PASS, n, worst)},
    C.vtotal {(i, bench): (n PASS, n FAIL, n)}, C.v_discr (tests whose verdict differs between samples),
    C.cab {(i, bench): {pos: [(label, values)]}}, C.cab_stats {(i, bench, pos, key): stats},
    C.cab_invalid, C.cab_dupes (excluded runs), C.lma {(i, bench): {pos: stats}}, C.lma_lim, C.lma_pos,
    C.fdt {(i, bench): {cmd: [margins]}}.   stats = (mean, min, max, n)
    """
    C = Comparison()
    C.samples = samples
    reports = lambda S, b: S.fime if b == 'FIME' else S.keo                 # noqa: E731
    labels = lambda S, b: S.fime_labels if b == 'FIME' else S.keo_labels    # noqa: E731
    C.benches = [b for b in BENCHES if any(reports(S, b) for S in samples)]

    # ---- verdicts
    C.verdicts = {}
    for i, S in enumerate(samples):
        for b in C.benches:
            reps = reports(S, b)
            if reps:
                pts = {k for r in reps for k in r.verdicts if k[0] not in EXCLUDED_TESTS}
                d = {k: combine_verdicts([r.verdicts.get(k) for r in reps], mode) for k in pts}
                C.verdicts[(i, b)] = {k: v for k, v in d.items() if v}
    C.tests = sorted({t for d in C.verdicts.values() for t, _ in d}, key=test_key)
    C.vcell = {}
    for (i, b), d in C.verdicts.items():
        for t in C.tests:
            vs = [v for (tt, _), v in d.items() if tt == t]
            if vs:
                worst = next((x for x in ('FAIL', 'INC', 'ENV', 'NA') if x in vs), 'PASS')
                C.vcell[(t, i, b)] = (vs.count('PASS'), len(vs), worst)
    C.vtotal = {k: (sum(v == 'PASS' for v in d.values()), sum(v == 'FAIL' for v in d.values()), len(d))
                for k, d in C.verdicts.items()}
    C.v_discr = []
    for t in C.tests:
        for b in C.benches:
            w = {i: C.vcell[(t, i, b)][2] for i in range(len(samples)) if (t, i, b) in C.vcell}
            if len(set(w.values())) > 1:
                C.v_discr.append((t, b, w))

    # ---- CAB111. A run is excluded when its values are identical to a run of ANOTHER sample (wrong file
    # copied, the first one wins) or when a measurement is invalid (ΔVsense,PICC <= 0 or R < 0).
    C.cab, C.cab_invalid, C.cab_dupes = {}, [], []
    seen = []                                                       # (sample, label, fingerprint)
    for i, S in enumerate(samples):
        for b in C.benches:
            per = {}
            for lab, r in zip(labels(S, b), reports(S, b)):
                if not r.cab:
                    continue
                fp = {p: (round(d.get('picc', 0), 3), round(d.get('picc2', 0), 3)) for p, d in r.cab.items()}
                dup = next((o for o in seen if o[0] != S.name and fp and
                            all(o[2].get(p) == v for p, v in fp.items())), None)
                if dup:
                    C.cab_dupes.append((S.name, lab, dup[0], dup[1]))
                    continue
                seen.append((S.name, lab, fp))
                bad = [p for p, d in sorted(r.cab.items()) if (d.get('picc') or 0) <= 0 or (d.get('r') or 0) < 0]
                if bad:
                    C.cab_invalid.append((S.name, lab, bad, 'negative ΔVsense,PICC'))
                    continue
                for p in CAB_POS:
                    d = r.cab.get(p)
                    if d and d.get('r') is not None:
                        per.setdefault(p, []).append((lab, d))
            if per:
                C.cab[(i, b)] = per
    C.cab_stats = {}
    for (i, b), per in C.cab.items():
        for p, lst in per.items():
            for key in ('picc', 'picc2', 'r'):
                st = _stats([d.get(key) for _, d in lst])
                if st:
                    C.cab_stats[(i, b, p, key)] = st

    # ---- LMA CA131: stats of Vpp min per position
    C.lma, C.lma_lim = {}, {}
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

    # ---- FDT CA144: all margins per command
    C.fdt = {}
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
