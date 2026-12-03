"""'EMVCo product evaluation' PowerPoint (Thales template), without FIME / Keolabs correlation.

Entry points:
  - evaluate(name, desc, reports, extra, mode, combis) -> EvalSample (results of ONE sample)
  - build_eval_report(samples, out_path, opts, ...)    -> writes the .pptx
Slides, in order: cover, 'RF Eval' section, samples / tests, summary, per test, conclusion,
'EMVco tests' section (test x position grid, 3D views with FDT, CA144 per command / APDU), LMA,
Combination tests (section, summary, one slide per sample, top views), contact.
Numbers use a decimal COMMA in this report (like the original Thales template).
"""
import datetime
import os
import tempfile

import charts
import excel_view
from analysis import (FDT_HI, FDT_LO, TEST_NAMES, apdu_label, apdu_order, combined_verdicts, compare_samples,
                      pos_key, test_key)
from combination import CARD_CRITERIA, GLOBAL_CRITERIA
from parsers import FDT_TOL_MAX, fdt_margin
from pptx_writer import SH, SW, Presentation

# Thales template colors
NAVY, NAVY2, CYAN, GREEN, RED = '242A75', '383B78', '00B0D8', '1FA83A', 'E0202A'
GREY, LIGHT, YELLOW, LAV = '7F7F8C', 'F2F2F2', 'FFFF00', '7D7BAE'
FC_MHZ = 13.56                   # carrier frequency: value in 1/fc / 13.56 = value in µs
SHORT = {'CA144': 'FDT', 'CA121': 'Min power level', 'CA122': 'Max power level', 'CA123': 'Nom power level',
         'CA131': 'LMA', 'CA126': 'Min t1', 'CA127': 'Max t1', 'CAB111': 'Influence on the field',
         'CA134': 'Disturbances', 'CA143': 'Bit coding'}    # short test names used in titles


def _num(v, nd=2):
    """Number -> text with a decimal comma (16,94)."""
    return ('%.*f' % (nd, v)).replace('.', ',')


def _pct(v):
    """Score -> '96,9 %' ('-' if None)."""
    return '-' if v is None else _num(v, 1) + ' %'


def _names(lst):
    """['A', 'B', 'C'] -> 'A, B and C'."""
    return ', '.join(lst[:-1]) + ' and ' + lst[-1] if len(lst) > 1 else (lst[0] if lst else '')


# =========================================================================== results of one sample
class EvalSample:
    """Results of one sample (attributes set by evaluate)."""


def evaluate(name, desc, reports, extra=None, mode='worst', combis=None):
    """Results of one sample from its reports (FIME and/or Keolabs runs) and its Combination reports.

    extra = values typed by the user ('freq', 'hini', 'hini_tx', 'combi'). A sample 'passed' if no point is FAIL
    (INC / ENV do not make it fail). Attributes: verdicts {(test, pos): verdict}, fail_tests, inc_tests, passed,
    positions {pos: {'tests', 'fail'}}, fdt (worst ATQA measurement), fail_msgs, lma {pos: {max, min, mean}},
    lma_pos, lma_mean, lma_verdict, apdu {key: [FDT values]}, apdu_margin, apdu_fail, combis, combi_worst.
    """
    E = EvalSample()
    E.name, E.desc, E.reports = name, desc, reports
    E.extra = {k: (v or '').strip() for k, v in (extra or {}).items()}
    E.benches = sorted({r.bench for r in reports})
    E.verdicts = combined_verdicts(reports, mode)
    E.fail_tests = sorted({t for (t, p), v in E.verdicts.items() if v == 'FAIL'}, key=test_key)
    E.inc_tests = sorted({t for (t, p), v in E.verdicts.items() if v in ('INC', 'ENV')}, key=test_key)
    E.passed = not E.fail_tests
    E.positions = {}
    for (t, p), v in E.verdicts.items():
        st = E.positions.setdefault(p, {'tests': set(), 'fail': set()})
        st['tests'].add(t)
        if v == 'FAIL':
            st['fail'].add(t)

    # FDT shown on the 3D view: the worst ATQA_AC (or ATQA for FIME) measurement.
    # Accepted window = [nominal ; nominal + FDT_TOL_MAX], with a ±1 /fc tolerance.
    def window(v):
        m = fdt_margin(v)[2]
        return v - m, v - m + FDT_TOL_MAX, 'fast' if m < -1 else ('slow' if m > FDT_TOL_MAX + 1 else 'ok')

    E.fdt = None
    for key in ('ATQA_AC', 'ATQA'):
        vals = [v for r in reports for v in r.fdt_raw.get(key, [])]
        if vals:
            worst = max(vals, key=lambda v: (window(v)[2] != 'ok', abs(fdt_margin(v)[2] - FDT_TOL_MAX / 2)))
            lo, hi, st = window(worst)
            E.fdt = dict(key=key, value=worst, lo=lo, hi=hi, status=st, n=len(vals))
            break

    msgs = []                    # failure messages, measured values out of limits first
    for r in reports:
        for t, p, m in r.fails:
            line = 'Test %s: FAIL -> %s' % (t, m)
            if line not in msgs:
                msgs.append(line)
    E.fail_msgs = sorted(msgs, key=lambda m: ('measured value' not in m, len(m)))

    lma = {}                     # LMA: mean of the runs (both benches together) of max / min / mean per position
    for r in reports:
        for p, d in r.lma.items():
            for k in ('max', 'min', 'mean'):
                if k in d:
                    lma.setdefault(p, {}).setdefault(k, []).append(d[k])
    E.lma = {p: {k: sum(v) / len(v) for k, v in d.items()} for p, d in lma.items()}
    E.lma_pos = sorted(E.lma, key=pos_key)
    E.lma_mean = (sum(d.get('mean', d.get('min', 0)) for d in E.lma.values()) / len(E.lma)) if E.lma else None
    lv = [v for (t, p), v in E.verdicts.items() if t == 'CA131']
    E.lma_verdict = ('Fail' if 'FAIL' in lv else 'Pass') if lv else None

    E.apdu = {}                  # CA144: every FDT measurement (ATQA, ACTIVATION, I-BLOCK_APDUn...) -> margin
    for r in reports:
        for k, vals in r.fdt_raw.items():
            E.apdu.setdefault(k, []).extend(vals)
    E.apdu_margin = {k: [fdt_margin(v)[2] for v in vals] for k, vals in E.apdu.items()}
    E.apdu_fail = []
    for k, vals in E.apdu.items():
        for v in vals:
            lo, hi, st = window(v)
            if st != 'ok':
                E.apdu_fail.append(dict(sample=E.name, key=k, value=v, lo=lo, hi=hi, margin=fdt_margin(v)[2],
                                        status=st))

    E.combis = sorted(combis or [], key=lambda c: cond_key(c.condition))
    E.combi_worst = min(E.combis, key=lambda c: c.score) if E.combis else None
    if E.combi_worst is not None:            # fills the 'Combination tests' column automatically
        E.extra['combi'] = '%s%% (%s)' % (_num(E.combi_worst.score, 1),
                                           'all conditions' if _same_scores(E) and len(E.combis) > 1
                                           else E.combi_worst.condition)
    return E


def _same_scores(E):
    return len({round(c.score, 3) for c in E.combis}) == 1


def cond_key(c):
    """Display order of the Combination conditions: Fmin, Fnom, Fmax, then the same with Qmin / Qmax."""
    low = c.lower()
    q = 1 if 'qmin' in low else (2 if 'qmax' in low else 0)
    f = next((i for i, t in enumerate(('fmin', 'fnom', 'fmax')) if t in low), 3)
    return (q, f, c)


def worst_label(E):
    """Name of the worst Combination condition ('all N conditions' if they all have the same score)."""
    if _same_scores(E):
        return 'all %d conditions' % len(E.combis) if len(E.combis) > 1 else E.combis[0].condition
    return E.combi_worst.condition


def test_label(t):
    """'CA121 (Min power level)'."""
    return '%s (%s)' % (t, SHORT.get(t) or TEST_NAMES.get(t, ''))


def fails_short(E, n=3):
    """'CA144 (FDT)' for one failing test, otherwise 'CA121, CA122, CA123 +3'."""
    t = E.fail_tests
    if len(t) == 1:
        return test_label(t[0])
    return ', '.join(t[:n]) + (' +%d' % (len(t) - n) if len(t) > n else '')


def status_label(E):
    """'Full pass' or 'Fail CA144 (FDT)'."""
    return 'Full pass' if E.passed else 'Fail ' + fails_short(E)


def position_verdicts(E):
    """Global verdict per position: FAIL if a test fails there, PASS if all pass, INC otherwise."""
    out = {}
    for p, st in E.positions.items():
        vs = {E.verdicts[(t, p)] for t in st['tests']}
        out[p] = 'FAIL' if st['fail'] else ('PASS' if vs == {'PASS'} else 'INC')
    return out


def title_of(E):
    """'Kona card 5 (16,35Mhz)' when the frequency is known."""
    f = E.extra.get('freq')
    return '%s (%sMhz)' % (E.name, f) if f else E.name


# =========================================================================== slide layout
class EvalBuilder:
    """Slides in the Thales template. opts = report texts (title, subtitle, author, date, footer...)."""

    def __init__(self, opts):
        self.o = opts
        self.prs = Presentation(opts.get('title') or 'EMVCo evaluation')
        self.tmp = tempfile.mkdtemp(prefix='eval_emvco_')
        self.n = 0

    def img(self, name):
        return os.path.join(self.tmp, name)

    def blank(self):
        self.n += 1
        return self.prs.add_slide()

    def _logo(self, s):
        s.rect(SW - 2.3, 0.22, 2.3, 0.78, NAVY, [[('THALES', {'size': 20, 'bold': True, 'spc': 4})],
                                                [('Building a future we can all trust', {'size': 7})]],
               size=20, color='FFFFFF')

    def _blue_background(self, s):
        s.rect(0, 0, SW, SH, '1F6FB5')
        s.rect(SW * 0.38, 0, SW * 0.62, SH, '2E86C8', alpha=60)
        s.rect(-0.3, 2.2, 6.4, SH - 2.2, '2B2C6E', geom='homePlate', alpha=88)

    def cover(self):
        s = self.blank()
        self._blue_background(s)
        self._logo(s)
        s.text(0.15, 3.4, 5.8, 2.4, [self.o.get('title') or 'EMVCo Evaluation', self.o.get('subtitle') or ''],
               size=38, bold=True, color='FFFFFF', anchor='ctr')
        who = ' '.join(x for x in (self.o.get('author'), self.o.get('date')) if x)
        s.text(0.25, 6.3, 6.0, 0.9, [[('Thales RFID tests', {'spc': 3})], [(who, {'spc': 3})]],
               size=17, bold=True, color='FFFFFF')

    def section(self, title, sub=''):
        s = self.blank()
        s.rect(0, 0, SW, SH, LIGHT)
        s.rect(-0.3, 2.2, 7.0, SH - 2.2, NAVY2, geom='homePlate')
        s.rect(-0.3, 4.3, 4.8, SH - 4.3, '6E6E9E', geom='homePlate', alpha=70)
        self._logo(s)
        s.text(0.0, 3.85, 6.3, 0.9, title, size=40, bold=True, color='FFFFFF')
        if sub:
            s.text(1.15, 4.95, 5.6, 0.6, [[(sub, {'spc': 3})]], size=18, bold=True, color='FFFFFF')

    def slide(self, title, sub=None):
        """Standard slide: blue title, optional cyan subtitle, Thales footer, page number."""
        s = self.blank()
        s.text(0.6, 0.0, 1.6, 0.25, '/' * 22, size=9, color='9ADCEB')
        s.text(0.55, 0.22, SW - 3.0, 0.65, title, size=26, bold=True, color=NAVY, anchor='ctr')
        if sub:
            s.text(0.2, 0.8, SW - 3.0, 0.45, [[('>  ', {'color': CYAN}), (sub, {'color': CYAN})]], size=19, bold=True)
        s.line(0, SH - 0.66, SW - 1.05, SH - 0.66, 'E4E4EA')
        s.text(0.25, SH - 0.62, 1.9, 0.45, [[('THALES', {'size': 15, 'bold': True, 'color': NAVY, 'spc': 2})],
                                            [('Building a future we can all trust', {'size': 5.5, 'color': CYAN})]],
               size=15)
        s.text(2.5, SH - 0.36, SW - 5.0, 0.3, self.o.get('footer') or 'THALES GROUP LIMITED DISTRIBUTION - SCOPE',
               size=8.5, color='1C8A2E', align='ctr')
        s.rect(SW - 1.05, SH - 0.82, 1.05, 0.82, NAVY, str(self.n), size=11, bold=False)
        return s

    def chart_slide(self, title, image, key_points, sub=None, x=0.45, y=1.15, w=9.1, h=5.5, box_y=1.25, box_h=5.4):
        """Slide with a chart on the left and a 'Key points' box on the right."""
        s = self.slide(title, sub)
        s.image(image, x, y, w=w, h=h)
        s.rect(9.75, box_y, 3.15, 0.45, NAVY, 'Key points', size=13)
        s.text(9.75, box_y + 0.55, 3.15, box_h - 0.55, key_points or [kp('', '-')], size=11, color=NAVY, autofit=True,
               fill='F4F5FA', inset=0.12)
        return s


def kp(head, txt, color=None):
    """Bullet of a 'Key points' box: bold start + text (optional color)."""
    runs = ([(head, {'bold': True})] if head else []) + [(txt, {'color': color} if color else {})]
    return {'runs': runs, 'bullet': True, 'space': 6}


def para(txt, **style):
    """Paragraph of the conclusion."""
    return {'runs': [(txt, style)], 'space': 12}


# =========================================================================== entry point
def build_eval_report(samples, out_path, opts, progress=None, results=None, mode='worst'):
    """Build the evaluation .pptx and return its path.

    samples : list of EvalSample. opts: report texts (title, subtitle, author, date, product, chip, structure,
    tests, freq_target, bench, footer, contact_*, view3d = 'excel' (default) or 'python').
    results : SampleResult list of the same samples; if given, slides comparing the samples are added.
    """
    step = progress or (lambda m: None)
    o = dict(opts)
    o.setdefault('date', datetime.date.today().strftime('%m/%Y'))
    bench = o.get('bench') or ('EMVCo (internal)' if all('Keolabs' in E.benches for E in samples) else 'EMVCo')
    C = compare_samples(results, mode) if results else None
    B = EvalBuilder(o)

    step('Title page...')
    B.cover()
    B.section('RF Eval', o.get('product') or '')
    _intro_slide(B, samples, o)
    step('Summary...')
    _summary_slide(B, samples, bench)
    if C is not None and C.tests:
        step('Results per test...')
        charts.sample_verdicts(C, B.img('verdicts.png'))
        B.chart_slide('Results: EMVco', B.img('verdicts.png'), _verdict_points(samples),
                      sub='Per test (PASS / positions tested)', y=1.3, h=5.4, box_y=1.4, box_h=5.2)
    _conclusion_slide(B, samples, bench)

    B.section('EMVco tests')
    step('Test x position tables...')
    _grid_slides(B, samples)
    _position_slides(B, samples, o.get('view3d', 'excel') == 'excel', step)
    if C is not None and C.fdt:
        step('FDT per command...')
        charts.sample_fdt(C, B.img('cmp_fdt.png'))
        B.chart_slide('CA144 – FDT margin per command and per sample', B.img('cmp_fdt.png'), _fdt_points(C))
    if any(E.apdu for E in samples):
        step('FDT per APDU...')
        _apdu_slides(B, samples)
    if any(E.lma for E in samples):
        step('LMA...')
        _lma_slides(B, [E for E in samples if E.lma])
    if C is not None and C.lma:
        charts.sample_lma(C, B.img('cmp_lma.png'))
        B.chart_slide('CA131 – LMA: Vpp min per position and per sample', B.img('cmp_lma.png'), _lma_points(C))
    if any(E.combis for E in samples):
        step('Combination tests...')
        _combination_slides(B, [E for E in samples if E.combis], o)

    s = B.slide('')
    s.text(0.6, 1.0, 6, 0.9, 'Contact', size=36, bold=True, color=NAVY)
    lines = [x for x in (o.get('contact_name') or o.get('author'), o.get('contact_service'),
                         o.get('contact_phone'), o.get('contact_mail')) if x]
    s.text(0.6, 2.2, 8, 3, lines or ['-'], size=20, color=NAVY)

    step('Writing the PowerPoint...')
    B.prs.save(out_path)
    return out_path


# =========================================================================== 'RF Eval' part
def _intro_slide(B, samples, o):
    """Bullets: chip, number of samples, structure, tests, Combination conditions, frequencies, target."""
    info = []
    for lab, key in (('Chip', 'chip'), ('Structure', 'structure')):
        if o.get(key):
            info.append('%s / %s' % (lab, o[key]))
    if o.get('tests'):
        info.append('Tests made = ' + o['tests'])
    info.insert(1 if info else 0, '%d sample%s tested' % (len(samples), 's' if len(samples) > 1 else ''))
    conds = sorted({c.condition for E in samples for c in E.combis}, key=cond_key)
    if conds:
        info.append('Combination tests (internal lab): %s' % ', '.join(conds))
    freqs = [E.extra.get('freq') for E in samples if E.extra.get('freq')]
    if freqs:
        info.append('Frequency samples are ' + ', '.join(sorted(set(f + 'Mhz' for f in freqs))) + '.')
    arrow = ('>  ', {'bold': True, 'color': CYAN})
    paras = [{'runs': [arrow, (txt, {})], 'space': 14} for txt in info]
    if o.get('freq_target'):
        paras.append({'runs': [arrow, ('Frequency target = %sMhz' % o['freq_target'], {'hl': YELLOW, 'color': CYAN})],
                      'space': 14})
    s = B.slide('Samples type tested + types of tests')
    s.text(0.6, 1.1, SW - 1.2, 5.3, paras, size=19, bold=True, color=CYAN, autofit=True)


def _summary_slide(B, samples, bench):
    """Table: sample | typed values (columns hidden if empty) | PASS / executed | verdict."""
    cols = [('freq', 'Frequency', '(unloaded / MHZ)'), ('hini', 'Hini', '(A/m)'),
            ('hini_tx', 'Hini Transaction', '(A/m)'), ('combi', 'Combination tests', '(Global Readers score ≥ 90%)')]
    cols = [c for c in cols if any(E.extra.get(c[0]) for E in samples)]
    head = ['Sample'] + ['%s %s' % (c[1], c[2]) for c in cols] + ['Tests (PASS / executed)', bench]
    rows, colors = [head], {}
    for i, E in enumerate(samples, 1):
        r = [E.name + (' (%s)' % E.desc if E.desc else '')]
        for j, (k, _, _) in enumerate(cols, 1):
            v = E.extra.get(k)
            if k == 'combi':             # '95,3% (all conditions)': green if the number is >= 90
                r.append(v or 'Not tested')
                try:
                    colors[(i, j)] = GREEN if float(v.replace('%', '').replace(',', '.').split()[0]) >= 90 else RED
                except (ValueError, AttributeError, IndexError):
                    colors[(i, j)] = GREY
            else:
                r.append(v or '-')
                colors[(i, j)] = GREEN if v else GREY
        npass = sum(v == 'PASS' for v in E.verdicts.values())
        r.append('%d / %d' % (npass, len(E.verdicts)))
        colors[(i, len(r) - 1)] = GREEN if npass == len(E.verdicts) else RED
        r.append('PASS' if E.passed else 'Fail ' + fails_short(E))
        colors[(i, len(r) - 1)] = GREEN if E.passed else RED
        rows.append(r)
    s = B.slide('Results: EMVco', 'Summary')
    w0 = 3.2
    cw = [w0] + [(SW - 1.2 - w0) / (len(head) - 1)] * (len(head) - 1)
    s.table(0.6, 1.35, cw, rows, row_h=min(0.5, 5.2 / len(rows)), size=14 if len(rows) < 10 else 12,
            header_fill=LAV, cell_colors=colors, align=['ctr'] * len(head))


def _verdict_points(samples):
    out = []
    for E in samples:
        n = len(E.verdicts)
        npass = sum(v == 'PASS' for v in E.verdicts.values())
        if E.fail_tests:
            out.append(kp(E.name + ': ', '%d/%d PASS – FAIL on %s.' % (npass, n, ', '.join(E.fail_tests)), RED))
        else:
            out.append(kp(E.name + ': ', '%d/%d PASS.' % (npass, n), GREEN if npass == n else None))
    out.append(kp('', 'Each cell = PASS / positions tested for that test (all runs of the sample, worst case).'))
    return out


def _conclusion_slide(B, samples, bench):
    """Automatic conclusion: compliant samples, failing samples grouped by tests, Combination retests and fails,
    FDT too fast / too slow, frequency of failing vs passing samples, highest / lowest LMA."""
    ok = [E for E in samples if E.passed]
    ko = [E for E in samples if not E.passed]

    def fr(E):
        return ' (%sMhz)' % E.extra['freq'] if E.extra.get('freq') else ''

    paras = []
    if ok:
        word = '' if all('sample' in E.name.lower() for E in ok) else ('Samples ' if len(ok) > 1 else 'Sample ')
        paras.append(para('%s%s%s compliant with %s analog tests.' % (
            word, _names([E.name + fr(E) for E in ok]), ' are' if len(ok) > 1 else ' is', bench), hl=YELLOW))
    groups = {}
    for E in ko:
        groups.setdefault(tuple(E.fail_tests), []).append(E.name + fr(E))
    for tests, names in groups.items():
        paras.append(para('%s fail%s %s.' % (_names(names), '' if len(names) > 1 else 's',
                                             _names([test_label(t) for t in tests]))))
    retests = ['%s %s (%d positions, first pass %s%%)' % (E.name, c.condition, len(c.retested), _num(c.first_score, 1))
               for E in samples for c in E.combis if c.retested and c.first_score is not None and c.first_score < 90]
    if retests:
        paras.append(para('Combination: manual retests were needed to pass on %s.' % _names(retests)))
    for E in samples:
        for c in E.combis:
            if not c.passed:
                low = ['%d cm at %.0f%%' % (h, v) for h, v in c.per_height.items() if not c.height_ok[h]]
                paras.append(para('%s fails the combination test on %s (%s%%%s).' % (
                    E.name, c.condition, _num(c.score, 1), ', ' + ', '.join(low) if low else ''), color=RED))
            if c.sample_mismatch:
                paras.append(para('Check %s %s: the Excel sheet name refers to Sample %d.'
                                  % (E.name, c.condition, c.sample_mismatch), italic=True))
    combi = [E for E in samples if E.extra.get('combi')]
    if combi:
        paras.append(para('Combination tests (target ≥ 90%%): %s.' % ', '.join(
            '%s %s' % (E.name, E.extra['combi']) for E in combi)))
    if any(E.fdt and E.fdt['status'] == 'fast' for E in samples):
        paras.append(para('The CA144 fails (Type A frame delay time) mean the samples answer too early '
                          '(FDT below the minimum): the chip response is a bit too fast.'))
    slow = [E.name for E in samples if E.fdt and E.fdt['status'] == 'slow']
    if slow:
        paras.append(para('FDT above the maximum on %s: the chip response is a bit too slow.' % _names(slow)))
    try:
        fok = [float(E.extra['freq'].replace(',', '.')) for E in ok if E.extra.get('freq')]
        fko = [float(E.extra['freq'].replace(',', '.')) for E in ko if E.extra.get('freq')]
        rel = None
        if fok and fko:
            rel = 'lower' if max(fko) < min(fok) else ('higher' if min(fko) > max(fok) else None)
        if rel:
            def rng(v):
                return (_num(min(v)) if min(v) == max(v) else '%s to %s' % (_num(min(v)), _num(max(v)))) + 'Mhz'
            paras.append(para('Failing samples have a %s frequency (%s) than passing samples (%s).'
                              % (rel, rng(fko), rng(fok))))
    except ValueError:
        pass
    lm = sorted([E for E in samples if E.lma_mean is not None], key=lambda E: E.lma_mean)
    if len(lm) > 1:
        paras.append(para('Highest LMA: %s (mean %s mV); lowest LMA: %s (mean %s mV).' % (
            lm[-1].name + fr(lm[-1]), _num(lm[-1].lma_mean, 1), lm[0].name + fr(lm[0]), _num(lm[0].lma_mean, 1))))

    s = B.slide('')
    s.text(0.5, 0.55, SW - 1.0, 0.8, [[('CONCLUSION', {'spc': 6})]], size=30, bold=True, color=CYAN, align='ctr')
    s.text(SW / 2 - 1.2, 1.5, 2.4, 0.3, '/' * 28, size=9, color='B8B8C8', align='ctr')
    s.text(0.25, 1.85, SW - 0.5, 4.6, paras or ['No result.'], size=19, color=NAVY, autofit=True)


# =========================================================================== 'EMVco tests' part
def _grid_slides(B, samples):
    """One 'test x position' grid per sample."""
    for i, E in enumerate(samples):
        if not E.verdicts:
            continue
        charts.test_grid(E, B.img('grid_%d.png' % i))
        n = len(E.verdicts)
        npass = sum(v == 'PASS' for v in E.verdicts.values())
        nfail = sum(v == 'FAIL' for v in E.verdicts.values())
        sub = '%s – %d tests: %d PASS' % (title_of(E), n, npass) + (', %d FAIL' % nfail if nfail else '') + \
              (', %d other' % (n - npass - nfail) if n - npass - nfail else '')
        s = B.slide('EMVco Results – all tests per position', sub)
        s.image(B.img('grid_%d.png' % i), 0.35, 1.35, w=SW - 0.7, h=5.3)


def _position_slides(B, samples, use_excel, step):
    """Two samples per slide: title, status badge, 3D view (Excel, or matplotlib as fallback), FDT ATQA table
    (values in µs) and at most 2 failure messages at the bottom."""
    xl_done = set()
    if use_excel:
        step('3D position views (Excel)...')
        xl_done = excel_view.render([(B.img('xl_%d.png' % i), position_verdicts(E)) for i, E in enumerate(samples)])
    step('Position views...')
    for k in range(0, len(samples), 2):
        s = B.slide('EMVco Results')
        msgs = []
        for j, E in enumerate(samples[k:k + 2]):
            x0 = 0.35 + j * 6.4
            img = B.img('xl_%d.png' % (k + j))
            if img not in xl_done:
                img = B.img('pos_%d.png' % (k + j))
                charts.positions_3d(E, img)
            s.text(x0 + 0.6, 0.85, 5.8, 0.5, title_of(E), size=22, bold=True, color=CYAN)
            lab = status_label(E)
            s.rect(x0 + 1.1, 1.38, min(5.0, 0.3 + 0.13 * len(lab)), 0.34, YELLOW if E.passed else 'FF0000', lab,
                   size=12, color='000000' if E.passed else '1A1A1A')
            s.image(img, x0, 1.75, w=6.1, h=3.5)
            if E.fdt:
                f = E.fdt
                ok = f['status'] == 'ok'
                com = 'Pass / Chip speed' if ok else ('Fail / Chip is a bit too fast' if f['status'] == 'fast'
                                                      else 'Fail / Chip is a bit too slow')
                s.table(x0 + 0.1, 5.3, [1.55, 1.3, 1.3, 1.7],
                        [['FDTA,%s Value (µs)' % f['key'], 'FDTmin', 'FDT max', 'comments'],
                         [_num(f['value'] / FC_MHZ), _num(f['lo'] / FC_MHZ), _num(f['hi'] / FC_MHZ), com]],
                        row_h=0.36, size=11, header_fill=LAV, align=['ctr'] * 4,
                        cell_colors={(1, 0): GREEN if ok else RED})
            if E.fail_msgs and not E.passed:
                msgs.append('%s  %s' % (E.name, E.fail_msgs[0]))
        if msgs:
            s.text(0.4, 6.13, SW - 1.6, 0.55, msgs[:2], size=10.5, bold=True, color=CYAN, autofit=True)


def _fdt_points(C):
    out = []
    for b in C.benches:
        rng = []
        for i, S in enumerate(C.samples):
            vals = [m for ms in C.fdt.get((i, b), {}).values() for m in ms]
            if vals:
                rng.append((S.name, min(vals), max(vals), all(FDT_LO <= v <= FDT_HI for v in vals)))
        if rng:
            out.append(kp(b + ': ', ', '.join('%s [%+.2f ; %+.2f]' % r[:3] for r in rng) + ' /fc.'))
            bad = [r[0] for r in rng if not r[3]]
            out.append(kp('', ('Out of range: ' + ', '.join(bad)) if bad else 'All samples within the accepted range.',
                          RED if bad else GREEN))
    out.append(kp('', 'ATQA, Activation, I-Block, S(WTX)1, S(WTX)2 : one point per measure, big dot = mean.'))
    return out


def _apdu_slides(B, samples):
    """CA144 for every command / APDU: chart + key points, then tables of the margins (14 rows per slide)."""
    keys = sorted({k for E in samples for k in E.apdu}, key=apdu_order)
    charts.apdu(samples, keys, B.img('apdu.png'))
    pts = []
    for E in samples:
        ms = [m for v in E.apdu_margin.values() for m in v]
        if ms:
            pts.append(kp(E.name + ': ', 'margins from %+.2f to %+.2f /fc over %d commands.'
                          % (min(ms), max(ms), len(E.apdu))))
    fails = [f for E in samples for f in E.apdu_fail]
    for f in fails[:4]:
        pts.append(kp('Out of range: ', '%s %s = %.3f /fc (%+.2f) – response too %s.' % (
            f['sample'], apdu_label(f['key']), f['value'], f['margin'], 'early' if f['status'] == 'fast' else 'late'),
            RED))
    if not fails:
        pts.append(kp('', 'All APDUs are within the accepted range.', GREEN))
    B.chart_slide('CA144 – FDT per APDU (all commands tested)', B.img('apdu.png'), pts, x=0.4, y=1.1, w=9.2, h=5.6)

    per = 14
    for k0 in range(0, len(keys), per):
        rows = [['FDTA,PICC command', 'Nominal (/fc)'] + [E.name for E in samples]]
        fills, colors = {}, {}
        for i, k in enumerate(keys[k0:k0 + per], 1):
            nom = next((v - fdt_margin(v)[2] for E in samples for v in E.apdu.get(k, [])), None)
            r = [apdu_label(k), '%g' % nom if nom is not None else '-']
            for j, E in enumerate(samples):
                ms = E.apdu_margin.get(k)
                if not ms:
                    r.append('-')
                    continue
                r.append('%+.2f' % ms[0] if len(ms) == 1 else '%+.2f … %+.2f (%d)' % (min(ms), max(ms), len(ms)))
                if any(m < FDT_LO or m > FDT_HI for m in ms):
                    fills[(i, 2 + j)], colors[(i, 2 + j)] = 'FBD5D9', 'A01020'
            rows.append(r)
        s = B.slide('CA144 – FDT margin per APDU (/fc)' + (' (%d)' % (k0 // per + 1) if len(keys) > per else ''))
        cw = [2.6, 1.5] + [min(2.6, (SW - 1.2 - 4.1) / max(len(samples), 1))] * len(samples)
        s.table(0.6, 1.25, cw, rows, row_h=min(0.34, 5.2 / len(rows)), size=11, header_fill=LAV,
                cell_fills=fills, cell_colors=colors, align=['l', 'ctr'] + ['ctr'] * len(samples))
        s.text(0.6, SH - 1.05, SW - 1.8, 0.35, 'Margin = measured FDT − nominal FDT (n·128+20 or n·128+84 /fc). '
               'Accepted range [%g ; +%g] /fc (window +5.424 /fc, tolerance ±1 /fc). Red = out of range.'
               % (FDT_LO, FDT_HI), size=9.5, color=GREY)


def _lma_slides(B, samples):
    """CA131 title slide, then 2 samples per slide (Max / Min / Mean curves + CA131 verdict)."""
    s = B.prs.add_slide()                 # title slide (not numbered)
    B._blue_background(s)
    s.text(0.6, 0.2, SW - 1.2, 0.8, 'EMVCo CA131: load modulation amplitude', size=26, bold=True, color=CYAN,
           anchor='ctr')
    for k in range(0, len(samples), 2):
        s = B.slide('CA131 LMA comparison')
        for j, E in enumerate(samples[k:k + 2]):
            y = 0.95 + j * 2.95
            charts.eval_lma(E, B.img('lma_%d.png' % (k + j)))
            s.image(B.img('lma_%d.png' % (k + j)), 0.9, y + 0.3, w=11.0, h=2.7)
            s.text(5.3, y - 0.02, 4.0, 0.42, title_of(E), size=16, color='7F7FA0', align='r', anchor='ctr')
            s.rect(9.35, y + 0.05, 1.5, 0.32, '6E6E9E', geom='leftArrow', alpha=75)
            s.text(11.0, y - 0.02, 2.2, 0.42, E.lma_verdict or '-', size=17, color='1A1A1A', anchor='ctr')


def _lma_points(C):
    out = []
    for b in C.benches:
        sm = []                  # (mean Vpp min, sample name, position of the lowest Vpp, lowest Vpp)
        for i, S in enumerate(C.samples):
            d = C.lma.get((i, b))
            if d:
                p = min(d, key=lambda q: d[q][1])
                sm.append((sum(st[0] for st in d.values()) / len(d), S.name, p, d[p][1]))
        if not sm:
            continue
        sm.sort()
        out.append(kp(b + ': ', 'mean Vpp min ' + ', '.join('%s %.1f mV' % (n, a) for a, n, _, _ in sm) + '.'))
        if len(sm) > 1 and sm[0][0]:
            out.append(kp('', 'Max gap: ×%.1f (%s / %s).' % (sm[-1][0] / sm[0][0], sm[-1][1], sm[0][1])))
        w = min(sm, key=lambda x: x[3])
        lim = C.lma_lim.get(w[2])
        out.append(kp('Lowest value: ', '%s at %s, %.1f mV%s.' % (w[1], ' '.join(w[2]), w[3],
                                                                 ' (limit %.1f mV)' % lim if lim else '')))
    return out


# =========================================================================== Combination tests
def _combination_slides(B, samples, o):
    """Section, summary (sample x condition), one table per sample, top views per height (2 samples per slide)."""
    conds = sorted({c.condition for E in samples for c in E.combis}, key=cond_key)
    B.section('Combination tests', o.get('product') or '')
    _combi_summary(B, samples, conds)
    for E in samples:
        _combi_table(B, E)
    _combi_views(B, samples)


def _combi_summary(B, samples, conds):
    """Global score per sample and condition ('*' = manual retest), worst case and verdict, + bar chart."""
    rows = [['Sample'] + conds + ['Worst', 'Verdict (≥ %d %%)' % GLOBAL_CRITERIA]]
    colors, notes = {}, []
    for i, E in enumerate(samples, 1):
        by = {c.condition: c for c in E.combis}
        r = [E.name]
        for j, cnd in enumerate(conds, 1):
            c = by.get(cnd)
            r.append('-' if c is None else _pct(c.score) + ('*' if c.retested else ''))
            if c is None:
                continue
            colors[(i, j)] = GREEN if c.passed else RED
            if c.retested:
                notes.append('%s %s: %d position(s) retested manually (first pass %s)'
                             % (E.name, cnd, len(c.retested), _pct(c.first_score)))
            if c.sample_mismatch:
                notes.append('%s %s: Excel sheet name refers to Sample %d – check the file'
                             % (E.name, cnd, c.sample_mismatch))
        w = E.combi_worst
        r += ['%s (%s)' % (_pct(w.score), worst_label(E)), 'PASS' if w.passed else 'FAIL']
        colors[(i, len(r) - 2)] = colors[(i, len(r) - 1)] = GREEN if w.passed else RED
        rows.append(r)
    s = B.slide('Results: Combination', 'Global score per condition (internal lab)')
    cw = [2.0] + [min(1.45, (SW - 1.2 - 2.0 - 3.6) / max(len(conds), 1))] * len(conds) + [2.2, 1.4]
    rh = min(0.42, 2.4 / len(rows))
    s.table(0.6, 1.3, cw, rows, row_h=rh, size=11, header_fill=LAV, cell_colors=colors, align=['ctr'] * len(rows[0]))
    y = 1.3 + rh * len(rows) + 0.15
    charts.combi_scores(samples, conds, B.img('combi_scores.png'))
    s.image(B.img('combi_scores.png'), 0.6, y, w=SW - 1.2, h=SH - 0.95 - y - (0.5 if notes else 0.1))
    if notes:
        s.text(0.6, SH - 1.3, SW - 1.8, 0.5, ['* ' + '   ·   '.join(notes[:5])], size=9, color=GREY, autofit=True)


def _combi_table(B, E):
    """Table height x condition (score vs 'Card' criteria), global score, verdict, 1st pass and retests."""
    cs = E.combis
    head = ['Height', 'Criteria (Card)'] + [c.condition for c in cs]
    rows, colors, fills = [head], {}, {}
    for h in sorted({h for c in cs for h in c.per_height}):
        r = ['%d cm' % h, '≥ %d %%' % CARD_CRITERIA.get(h, 0)]
        for j, c in enumerate(cs, 2):
            v = c.per_height.get(h)
            r.append(_pct(v))
            if v is not None:
                colors[(len(rows), j)] = GREEN if v >= CARD_CRITERIA.get(h, 0) else RED
        rows.append(r)
    i = len(rows)                         # 'Global score' row, the next one is 'Verdict'
    rows.append(['Global score', '≥ %d %%' % GLOBAL_CRITERIA] + [_pct(c.score) for c in cs])
    rows.append(['Verdict', ''] + ['PASS' if c.passed else 'FAIL' for c in cs])
    for j, c in enumerate(cs, 2):
        colors[(i, j)] = colors[(i + 1, j)] = GREEN if c.passed else RED
        fills[(i + 1, j)] = 'E2F5EC' if c.passed else 'FBD5D9'
    if any(c.retested for c in cs):
        rows.append(['1st pass (before retest)', ''] + [_pct(c.first_score) for c in cs])
        rows.append(['Manual retests', ''] + [str(len(c.retested)) for c in cs])
    s = B.slide('Combination test Results (internal lab)', title_of(E))
    cw = [2.5, 1.6] + [min(1.6, (SW - 1.2 - 4.1) / max(len(cs), 1))] * len(cs)
    s.table(0.6, 1.35, cw, rows, row_h=min(0.4, 5.0 / len(rows)), size=12, header_fill='1F5C66',
            cell_colors=colors, cell_fills=fills, align=['l', 'ctr'] + ['ctr'] * len(cs),
            bold_cells={(r, k) for r in (i, i + 1) for k in range(len(head))})
    txt = []
    dead = sorted({h for c in cs for h in c.dead_heights})
    if dead:
        txt.append('All positions fail at %s on at least one condition.' % ', '.join('%d cm' % h for h in dead))
    for c in cs:
        if c.sample_mismatch:
            txt.append('%s: the Excel sheet name refers to Sample %d – check the file.' % (c.condition, c.sample_mismatch))
    if txt:
        s.text(0.6, SH - 1.3, SW - 1.8, 0.5, txt, size=11, bold=True, color=RED, autofit=True)


def _combi_views(B, samples):
    """Top views per height of the worst condition, 2 samples per slide, with the 'Global Score' badge."""
    for k in range(0, len(samples), 2):
        s = B.slide('Combination test Results (internal lab)')
        for j, E in enumerate(samples[k:k + 2]):
            y0 = 0.85 + j * 2.95
            c = E.combi_worst
            charts.combi_heights(c, B.img('combi_h_%d.png' % (k + j)))
            s.text(0.6, y0, 4.6, 0.45, title_of(E), size=20, bold=True, color=CYAN)
            badge = 'Global Score %s (%s)' % (_pct(c.score).replace(' ', ''), worst_label(E))
            s.rect(5.0, y0 + 0.04, 0.3 + 0.115 * len(badge), 0.36, YELLOW,
                   [[(badge, {'color': CYAN if c.passed else RED})]], size=13)
            if c.dead_heights:
                s.rect(9.3, y0 + 0.04, 3.4, 0.36, 'FFFFFF',
                       [[('All positions fail at ' + ', '.join('%d cm' % h for h in c.dead_heights),
                          {'color': RED, 'bold': True})]], size=12, line=RED)
            elif c.retested:
                s.text(9.3, y0 + 0.04, 3.6, 0.36, '%d manual retest(s) – 1st pass %s'
                       % (len(c.retested), _pct(c.first_score)), size=11, color='C77700', bold=True, anchor='ctr')
            s.image(B.img('combi_h_%d.png' % (k + j)), 0.5, y0 + 0.45, w=SW - 1.0, h=2.45)
