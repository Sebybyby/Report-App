"""'Correlation' PowerPoint: sample comparison (part 1) + FIME / Keolabs correlation (part 2).

Entry point: build_report(samples, out_path, ...), samples = list of analysis.SampleResult.
Slides, in order:
  title, key facts, samples overview,
  PART 1 (if >= 2 samples): summary table, PASS/FAIL, CAB111 R, CAB111 card/reference, LMA, FDT
  PART 2 (samples tested on both benches): verdicts, per test, differences, LMA, FDT, points on one bench
  conclusion, appendix (list of the report files).
Charts are drawn by charts.py (PNG) and inserted with pptx_writer.
"""
import datetime
import math
import os
import tempfile

import charts
from analysis import (FDT_HI, FDT_LABELS, FDT_LO, MODES, TEST_NAMES, compare_samples, pos_label,
                      sample_status, single_bench, test_key)
from pptx_writer import SH, SW, Presentation

# Colors: NAVY = titles, TEAL = OK, ORANGE = to check, RED = difference, GREY = secondary text
NAVY, TEAL, CYAN, ORANGE, RED, GREY = '242A75', '00A88F', '12B5D6', 'FFA300', 'E63946', '6B6B7B'
BAD_FILL, BAD_TEXT, WARN_FILL = 'FBD5D9', 'A01020', 'FFE8B8'     # red cell / its text / yellow cell
SQUARES = ('12B5D6', '7FD3E6', 'B4B2D8', 'D6D5EA')               # small decoration squares


def _fmt(x, nd=2, unit=''):
    """Number -> text with nd decimals ('-' if None). _fmt(16.94, 1, ' %') -> '16.9 %'."""
    return '-' if x is None else ('%.' + str(nd) + 'f') % x + unit


def _sfmt(x, nd=2, unit=''):
    """Same as _fmt with a sign (+0.12 / -0.30)."""
    return '-' if x is None else ('%+.' + str(nd) + 'f') % x + unit


def bullet(text, bold_start=None, **style):
    """Bullet paragraph. bold_start = bold text before 'text'; style = options of the text (italic, color...)."""
    runs = ([(bold_start, {'bold': True})] if bold_start else []) + [(text, style)]
    return {'runs': runs, 'bullet': True, 'space': 6}


def mark_bad(fills, colors, cell):
    """Paint a table cell red."""
    fills[cell], colors[cell] = BAD_FILL, BAD_TEXT


def pages(rows, per):
    """Split table rows (row 0 = header) into pages of 'per' rows: yields (page index, first row, page rows)."""
    for k in range(1, len(rows), per):
        yield (k - 1) // per, k, [rows[0]] + rows[k:k + per]


def page_cells(cells, first, per):
    """Keep the {(row, col): value} entries of one page and renumber their rows (header stays row 0)."""
    return {(r - first + 1, c): v for (r, c), v in cells.items() if first <= r < first + per}


class Builder:
    """Common layout of the slides (title, footer, page number). Chart images go to a temp folder."""

    def __init__(self, title, subtitle, footer):
        self.prs = Presentation(title)
        self.title, self.subtitle, self.footer = title, subtitle, footer
        self.tmp = tempfile.mkdtemp(prefix='corr_emvco_')
        self.n = 0

    def img(self, name):
        """Path of a temporary chart image."""
        return os.path.join(self.tmp, name)

    def blank(self):
        """New slide without the layout (title / divider slides)."""
        self.n += 1
        return self.prs.add_slide()

    def slide(self, title):
        """New slide with title, footer and page number."""
        s = self.blank()
        for k, c in enumerate(SQUARES):
            s.rect(0.55 + 0.16 * k, 0.12, 0.1, 0.06, c)
        s.text(0.55, 0.3, SW - 1.1, 0.75, title, size=26, bold=True, color=NAVY, anchor='ctr')
        s.line(0, SH - 0.62, SW, SH - 0.62, 'E0E0E8')
        s.text(0.4, SH - 0.55, 3.5, 0.45, 'FIME / Keolabs correlation', size=10, bold=True, color=NAVY, anchor='ctr')
        if self.footer:
            s.text(3.9, SH - 0.55, SW - 5.4, 0.45, self.footer, size=9, color=GREY, align='ctr', anchor='ctr')
        s.rect(SW - 1.1, SH - 0.62, 1.1, 0.62, NAVY, str(self.n), size=12, bold=False)
        return s

    def chart_slide(self, title, draw, data, name, key_points):
        """Slide with a chart on the left and a 'Key points' box on the right."""
        draw(data, self.img(name))
        s = self.slide(title)
        s.image(self.img(name), 0.45, 1.15, w=9.1, h=5.65)
        x, y, w, h = 9.75, 1.25, 3.15, 5.45
        s.rect(x, y, w, 0.45, NAVY, 'Key points', size=13)
        s.text(x, y + 0.55, w, h - 0.55, key_points or [bullet('—')], size=11, autofit=True, fill='F4F5FA', inset=0.12)
        return s

    def divider(self, num, title, sub):
        """'PART n' separator slide (full navy background)."""
        s = self.blank()
        s.rect(0, 0, SW, SH, NAVY)
        s.text(0.8, 2.3, 3, 1.0, 'PART %d' % num, size=16, bold=True, color='12B5D6')
        s.text(0.8, 2.9, SW - 1.6, 1.2, title, size=36, bold=True, color='FFFFFF')
        s.text(0.8, 4.1, SW - 1.6, 1.2, sub, size=15, color='D6D5EA')


# =========================================================================== entry point
def build_report(samples, out_path, title='FIME / Keolabs correlation', subtitle='', footer='',
                 mode='worst', progress=None, parts=('compare', 'correlation')):
    """Build the .pptx and return its path.

    mode     : how the runs of one bench are combined (see analysis.MODES).
    progress : optional callable(msg) to show the progress in the UI.
    parts    : remove 'compare' or 'correlation' to skip that part.
    """
    step = progress or (lambda msg: None)
    B = Builder(title, subtitle, footer)
    paired = [x for x in samples if x.fime and x.keo]          # samples tested on both benches
    do_corr = 'correlation' in parts and bool(paired)
    C = compare_samples(samples, mode) if 'compare' in parts and len(samples) >= 2 else None

    _title_slide(B, samples)
    step('Summary...')
    diff_tests = _key_facts_slide(B, samples, paired, C, do_corr, mode)
    _overview_slide(B, samples, paired, mode)
    if C is not None:
        _comparison_slides(B, C, step)
    if do_corr:
        if C is not None:
            B.divider(2, 'FIME / Keolabs correlation', 'For each sample: do both benches give the same results? '
                                                      'Verdicts, LMA (CA131), FDT (CA144).')
        _correlation_slides(B, paired, diff_tests, step)
    _conclusion_slide(B, samples, paired, mode)
    _appendix_slides(B, samples)
    step('Writing the PowerPoint...')
    B.prs.save(out_path)
    return out_path


# =========================================================================== first slides
def _title_slide(B, samples):
    s = B.blank()
    s.rect(0, 0, SW, SH, NAVY)
    for k, c in enumerate(SQUARES):
        s.rect(0.8 + 0.3 * k, 1.6, 0.2, 0.12, c)
    s.text(0.8, 2.0, SW - 1.6, 1.4, B.title, size=40, bold=True, color='FFFFFF', anchor='b')
    n = len(samples)
    sub = B.subtitle or 'EMVCo PICC analog Type A campaign – %d sample%s' % (n, 's' if n > 1 else '')
    s.text(0.8, 3.5, SW - 1.6, 1.0, [sub, datetime.date.today().strftime('%d/%m/%Y')], size=18, color='D6D5EA')
    s.text(0.8, SH - 1.0, SW - 1.6, 0.5, ' | '.join('%s: %s' % (x.name, x.desc) if x.desc else x.name
                                                   for x in samples), size=11, color='B4B2D8')


def _key_facts_slide(B, samples, paired, C, do_corr, mode):
    """'Key facts in 30 seconds': colored label (TEAL = OK, ORANGE = to check) + text. Returns the tests with differences."""
    tot_c = sum(x.n_common for x in paired)
    tot_s = sum(x.n_same for x in paired)
    diff_tests = sorted({d[0] for x in paired for d in x.diffs}, key=test_key)
    v_txt = '%s.' % ', '.join('%s: %d/%d identical' % (x.name, x.n_same, x.n_common) for x in paired)
    v_txt += (' Differences on: %s.' % ', '.join(diff_tests)) if diff_tests else ' No verdict difference.'

    lm = [x for x in samples if x.lma_mean_rel is not None]
    if lm:
        l_txt = 'Mean Keolabs vs FIME deviation on Vpp min: ' + ', '.join(
            '%s %s' % (x.name, _fmt(x.lma_mean_rel, 1, ' %')) for x in lm) + '.'
        outl = ['%s (%s)' % (o[0], x.name) for x in lm for o in x.lma_outliers]
        if outl:
            l_txt += ' Atypical run(s): %s – check the card positioning.' % ', '.join(outl)
    else:
        l_txt = 'No usable CA131 data on both benches.'
    lma_ok = all((x.lma_mean_rel or 0) <= 10 and not x.lma_outliers for x in lm)

    fd = [x for x in samples if x.fdt_max_delta is not None]
    if fd:
        mx = max(x.fdt_max_delta for x in fd)
        allok = all(x.fdt_all_ok for x in fd)
        f_txt = ('Same FDT on both benches, within %s /fc (max deviation of the means). ' % _fmt(mx, 2)
                 + ('All measurements are within the accepted range.' if allok
                    else 'WARNING: at least one measurement out of range.'))
        fdt_ok = allok and mx <= 1
    else:
        f_txt, fdt_ok = 'No usable CA144 data on both benches.', False

    items = []
    if C is not None:
        bits = []
        for b in C.benches:
            fails = sorted({C.samples[i].name for (t, i, bb), c in C.vcell.items() if bb == b and c[2] == 'FAIL'})
            bits.append('%s: %s' % (b, ('FAIL on ' + ', '.join(fails)) if fails else 'all PASS'))
        r0 = []
        for i, S in enumerate(C.samples):
            b = 'FIME' if (i, 'FIME', '000', 'r') in C.cab_stats else 'Keolabs'
            if (i, b, '000', 'r') in C.cab_stats:
                r0.append('%s R=%.2f' % (S.name, C.cab_stats[(i, b, '000', 'r')][0]))
        c_txt = '. '.join(bits) + '.' + ((' CAB111 (z=0): ' + ', '.join(r0) + '.') if r0 else '')
        anyfail = any(c[2] == 'FAIL' for c in C.vcell.values())
        items.append(('Between samples', c_txt, ORANGE if anyfail else TEAL))
    items += [('Verdicts', v_txt, TEAL if tot_s == tot_c or not do_corr else ORANGE),
              ('LMA (CA131)', l_txt, TEAL if lma_ok else ORANGE),
              ('Timings (CA144)', f_txt, TEAL if fdt_ok else ORANGE)]

    warn = [x.name for x in paired if sample_status(x) == 'warn']
    warn += [x.name for x in samples if x not in paired and single_bench(x, mode)['n_fail']]
    if warn:
        a_txt = 'To check: ' + ', '.join(warn) + '.'
    elif do_corr:
        a_txt = 'Nothing to report: the benches are correlated on all compared samples.'
    else:
        a_txt = 'No FAIL on the tested samples.'
    if len(paired) < len(samples):
        a_txt += ' Tested on one bench only, no FIME / Keolabs correlation: %s.' % ', '.join(
            x.name for x in samples if x not in paired)
    items.append(('Points of attention', a_txt, ORANGE if warn else TEAL))
    if not do_corr:                         # without correlation: first block + points of attention only
        items = items[:1] + items[-1:]

    s = B.slide('Key facts in 30 seconds')
    y = 1.3
    hh, gap = (0.85, 1.03) if len(items) > 4 else (0.95, 1.2)
    for lab, txt, col in items:
        s.rect(0.6, y, 2.8, hh, col, lab, size=15)
        s.text(3.65, y, SW - 4.3, hh, txt, size=12 if len(items) > 4 else 13, anchor='ctr', autofit=True)
        y += gap
    return diff_tests


def _overview_slide(B, samples, paired, mode):
    """One row per sample. A sample tested on one bench shows '<bench> only' and PASS / FAIL."""
    rows = [['Sample', 'Description', 'FIME runs', 'Keolabs runs', 'Identical verdicts', 'Mean LMA dev.',
             'Max FDT dev.', 'Status']]
    fills, colors = {}, {}
    for i, x in enumerate(samples, 1):
        if x in paired:
            ok = sample_status(x) == 'ok'
            rows.append([x.name, x.desc or '-', str(len(x.fime)), str(len(x.keo)),
                         '%d / %d' % (x.n_same, x.n_common), _fmt(x.lma_mean_rel, 1, ' %'),
                         _fmt(x.fdt_max_delta, 2, ' /fc'), 'OK' if ok else 'To check'])
        else:
            sb = single_bench(x, mode)
            ok = not sb['n_fail']
            rows.append([x.name, x.desc or '-', str(len(x.fime)), str(len(x.keo)),
                         '%s only' % sb['bench'], '-', '-', 'PASS' if ok else 'FAIL'])
        fills[(i, 7)], colors[(i, 7)] = (TEAL if ok else ORANGE), 'FFFFFF'
    s = B.slide('Samples overview')
    s.table(0.6, 1.4, [1.4, 3.0, 1.05, 1.25, 1.75, 1.45, 1.4, 1.15], rows, row_h=0.45, size=12,
            cell_fills=fills, cell_colors=colors)
    s.text(0.6, 1.5 + 0.45 * len(rows) + 0.2, SW - 1.2, 0.9,
           ['Verdict comparison mode: ' + MODES[mode][0] + '. The CA151 points (pre-verification) are not compared.',
            'LMA deviation = mean over the positions of |Keolabs Vpp min − FIME Vpp min| / FIME (mean of the runs).'],
           size=10, color=GREY)


# =========================================================================== part 1: sample comparison
def _comparison_slides(B, C, step):
    B.divider(1, 'Sample comparison', ' · '.join(S.name + (' (%s)' % S.desc if S.desc else '') for S in C.samples))
    _summary_slide(B, C)
    step('Comparison: verdicts...')
    if C.tests:
        B.chart_slide('PASS / FAIL: sample comparison by test', charts.sample_verdicts, C, 'cmp_verdicts.png',
                      _verdict_points(C))
    if C.cab:
        step('Comparison: CAB111...')
        pts = _cab_points(C)
        for name, lab, bad, why in C.cab_invalid:
            pts.append(bullet('%s %s excluded: %s at %s (invalid measurement)'
                              % (name, lab, why, ', '.join(map(pos_label, bad))), italic=True, color='9A5B00'))
        for name, lab, src, srclab in C.cab_dupes:
            pts.append(bullet('%s %s excluded: values identical to %s %s (wrong file?)' % (name, lab, src, srclab),
                              italic=True, color='9A5B00'))
        B.chart_slide('CAB111 – R ratio per sample (influence on the field)', charts.cab_r, C, 'cmp_cab_r.png', pts)
        B.chart_slide('CAB111 – card measurement and reference per sample', charts.cab_dv, C, 'cmp_cab_dv.png',
                      _cab_dv_points(C) + [bullet('R = card / reference: an unstable reference biases R, even if the '
                                                  'card measurement is good. ', italic=True, color=GREY)])
    if C.lma:
        step('Comparison: LMA...')
        B.chart_slide('CA131 – LMA: Vpp min per position and per sample', charts.sample_lma, C, 'cmp_lma.png',
                      lma_points(C))
    if C.fdt:
        step('Comparison: FDT...')
        B.chart_slide('CA144 – FDT margins per command and per sample', charts.sample_fdt, C, 'cmp_fdt.png',
                      fdt_points(C))


def _summary_slide(B, C):
    """Table indicator x sample. Red cells: FAIL, R > 1, Vpp below the limit, FDT out of range."""
    n = len(C.samples)
    rows = [['Indicator'] + [S.name for S in C.samples]]
    fills, colors = {}, {}

    def add(label, vals, bad=()):
        for j, flag in enumerate(bad):
            if flag:
                mark_bad(fills, colors, (len(rows), j + 1))
        rows.append([label] + vals)

    add('Description', [S.desc or '-' for S in C.samples])
    for b in C.benches:
        tot = [C.vtotal.get((i, b)) for i in range(n)]
        add('Verdicts %s' % b, ['-' if not t else '%d/%d PASS%s' % (t[0], t[2], (' · %d FAIL' % t[1]) if t[1] else '')
                                for t in tot], [bool(t and t[1]) for t in tot])
    for b in C.benches:
        st = [C.cab_stats.get((i, b, '000', 'r')) for i in range(n)]
        if any(st):
            add('CAB111 R z=0 %s mean (max)' % b, ['%s (%s)' % (_fmt(x[0]), _fmt(x[2])) if x else '-' for x in st],
                [bool(x and x[2] > 1) for x in st])
    for b in C.benches:
        ds = [C.lma.get((i, b)) for i in range(n)]
        if any(ds):
            vals, bad = [], []
            for d in ds:
                p = min(d, key=lambda q: d[q][1]) if d else None
                vals.append('%.1f mV %s' % (d[p][1], pos_label(p)) if d else '-')
                bad.append(bool(d) and C.lma_lim.get(p) is not None and d[p][1] < C.lma_lim[p])
            add('CA131 Vpp min lowest %s' % b, vals, bad)
    for b in C.benches:
        ds = [[m for ms in C.fdt.get((i, b), {}).values() for m in ms] for i in range(n)]
        if any(ds):
            add('CA144 FDT margin %s' % b, ['[%+.2f ; %+.2f]' % (min(v), max(v)) if v else '-' for v in ds],
                [bool(v) and not all(FDT_LO <= m <= FDT_HI for m in v) for v in ds])

    s = B.slide('Sample comparison: summary')
    cw0 = 2.9
    cw = [cw0] + [min(3.2, (SW - 1.2 - cw0) / max(n, 1))] * n
    rh = min(0.44, 5.0 / len(rows))
    s.table(0.6, 1.3, cw, rows, row_h=rh, size=11 if n <= 4 else 9, cell_fills=fills, cell_colors=colors,
            bold_cells={(r, 0) for r in range(len(rows))})
    for j in range(n):                       # color of the sample above its column
        s.rect(0.6 + cw0 + sum(cw[1:1 + j]), 1.16, cw[1 + j], 0.1, charts.scol(j).lstrip('#'))
    s.text(0.6, 1.4 + rh * len(rows) + 0.2, SW - 1.2, 0.6,
           'Red cells: FAIL, R > 1, Vpp below the limit or FDT out of range. '
           'Values = mean of the runs of each bench.', size=10, color=GREY)


def _verdict_points(C):
    """Per bench: samples with a FAIL and on which tests; then the tests that distinguish the samples."""
    out = []
    for b in C.benches:
        fails = {}
        for (t, i, bb), (_, _, worst) in C.vcell.items():
            if bb == b and worst == 'FAIL':
                fails.setdefault(C.samples[i].name, []).append(t)
        txt = ' ; '.join('%s FAIL on %s' % (k, ', '.join(sorted(v))) for k, v in fails.items())
        out.append(bullet(txt or 'no FAIL, all samples pass.', b + ': '))
    disc = sorted({t for t, _, _ in C.v_discr}, key=lambda t: (not t.startswith('CAB'), t))
    out.append(bullet(', '.join(disc) + '.', 'Tests that distinguish the samples: ') if disc
               else bullet('The samples have exactly the same verdict profile.'))
    return out


def _cab_points(C):
    """Per bench: range of the mean R at z = 0, samples with a mean > 1, runs with R > 1."""
    out = []
    for b in C.benches:
        r0 = [(C.cab_stats[(i, b, '000', 'r')][0], i) for i in range(len(C.samples)) if (i, b, '000', 'r') in C.cab_stats]
        if not r0:
            continue
        hi, lo = max(r0), min(r0)
        txt = 'R at z = 0 from %.2f (%s) to %.2f (%s).' % (lo[0], C.samples[lo[1]].name, hi[0], C.samples[hi[1]].name)
        fail = [C.samples[i].name for v, i in r0 if v > 1]
        if fail:
            txt += ' Mean > 1: %s.' % ', '.join(fail)
        runs = ['%s %s (%.2f)' % (C.samples[i].name, lab, d['r']) for (i, bb), per in sorted(C.cab.items())
                if bb == b for lab, d in per.get('000', []) if d['r'] > 1]
        if runs:
            txt += ' Runs with R > 1: %s.' % ', '.join(runs)
        out.append(bullet(txt, b + ': '))
    return out


def _cab_dv_points(C):
    """Card value per sample at z = 0, and the reference range (unstable if max > 1.3 x min)."""
    out = []
    for b in C.benches:
        p0 = [(C.cab_stats[(i, b, '000', 'picc')][0], C.samples[i].name) for i in range(len(C.samples))
              if (i, b, '000', 'picc') in C.cab_stats]
        ref = [v for (i, bb, p, k), st in C.cab_stats.items() if bb == b and p == '000' and k == 'picc2'
               for v in (st[1], st[2])]
        if p0:
            out.append(bullet(', '.join('%s %.0f mV' % (n, v) for v, n in p0) + '.', 'Card (%s, z = 0): ' % b))
        if ref:
            out.append(bullet('from %.0f to %.0f mV%s.' % (min(ref), max(ref), ' – unstable, the R ratio depends on it '
                              'directly' if max(ref) > 1.3 * min(ref) else ' – stable'), 'Reference (%s, z = 0): ' % b))
    return out


def lma_points(C):
    """Per bench: mean Vpp min of each sample, max deviation, then the lowest margin vs the limit."""
    out = []
    for b in C.benches:
        sm = []                      # (mean Vpp min, sample name, position of the lowest Vpp, lowest Vpp)
        for i, S in enumerate(C.samples):
            d = C.lma.get((i, b))
            if d:
                p_min = min(d, key=lambda p: d[p][1])
                sm.append((sum(st[0] for st in d.values()) / len(d), S.name, p_min, d[p_min][1]))
        if not sm:
            continue
        sm.sort()
        txt = 'Mean Vpp min: ' + ', '.join('%s %.1f mV' % (n, a) for a, n, _, _ in sm) + '.'
        if len(sm) > 1 and sm[0][0]:
            txt += ' Max deviation: ×%.1f (%s / %s).' % (sm[-1][0] / sm[0][0], sm[-1][1], sm[0][1])
        out.append(bullet(txt, b + ': '))
        worst = min(sm, key=lambda x: x[3] - C.lma_lim.get(x[2], 0))
        if worst[2] in C.lma_lim:
            out.append(bullet('Lowest margin (%s): %s at %s, %.1f mV for %.1f mV min.' % (
                b, worst[1], pos_label(worst[2]), worst[3], C.lma_lim[worst[2]])))
        else:
            out.append(bullet('Lowest value (%s): %s at %s, %.1f mV (no limit in the Keolabs reports).' % (
                b, worst[1], pos_label(worst[2]), worst[3])))
    return out


def fdt_points(C):
    """Per bench: [min ; max] margin of each sample, then the samples out of the accepted range."""
    out = []
    for b in C.benches:
        rng = []
        for i, S in enumerate(C.samples):
            vals = [m for ms in C.fdt.get((i, b), {}).values() for m in ms]
            if vals:
                rng.append((S.name, min(vals), max(vals), all(FDT_LO <= v <= FDT_HI for v in vals)))
        if not rng:
            continue
        out.append(bullet(', '.join('%s [%+.2f ; %+.2f]' % (n, a, z) for n, a, z, _ in rng) + ' /fc.', b + ': '))
        bad = [n for n, _, _, ok in rng if not ok]
        out.append(bullet('Out of range: ' + ', '.join(bad) if bad else 'All samples within the accepted range.',
                          color=BAD_TEXT if bad else '0F6E44'))
    return out


# =========================================================================== part 2: FIME / Keolabs correlation
def _correlation_slides(B, samples, diff_tests, step):
    tot_c = sum(x.n_common for x in samples)
    tot_s = sum(x.n_same for x in samples)

    # ---- verdicts: chart + list of the differences (6 max per sample)
    step('Verdicts chart...')
    charts.bench_verdicts(samples, B.img('verdicts.png'))
    s = B.slide('Verdicts: ' + ('both benches give the same results' if tot_s == tot_c
                                else '%d/%d identical points' % (tot_s, tot_c)))
    s.image(B.img('verdicts.png'), 0.5, 1.3, w=8.8, h=5.4)
    paras = [[('Points with a difference:', {'bold': True, 'size': 15})]]
    if not diff_tests:
        paras.append({'runs': [('None.', {})], 'space': 6})
    for x in samples:
        for t, p, fr, kr, af, ak, same in x.diffs[:6]:
            paras.append({'runs': [('%s – %s %s: ' % (x.name, t, pos_label(p)), {'bold': True}),
                                   ('FIME %s / Keolabs %s' % (af, ak), {})], 'bullet': True, 'space': 4})
        if len(x.diffs) > 6:
            paras.append({'runs': [('%s: +%d more (see details)' % (x.name, len(x.diffs) - 6), {'italic': True})],
                          'bullet': True, 'space': 4})
    s.text(9.4, 1.5, 3.6, 5.2, paras, size=12, autofit=True)

    # ---- verdicts per test (identical / compared points); red if not all identical
    tests = sorted({t for x in samples for t in x.per_test}, key=test_key)
    rows = [['Test', 'Description'] + [x.name for x in samples]]
    fills, colors = {}, {}
    for i, t in enumerate(tests, 1):
        r = [t, TEST_NAMES.get(t, '')]
        for j, x in enumerate(samples):
            if t in x.per_test:
                n, ok = x.per_test[t]
                r.append('%d / %d' % (ok, n))
                if ok < n:
                    mark_bad(fills, colors, (i, 2 + j))
            else:
                r.append('-')
        rows.append(r)
    rows.append(['Total', ''] + ['%d / %d' % (x.n_same, x.n_common) for x in samples])
    s = B.slide('Identical verdicts per test (identical points / compared points)')
    cw = [1.2, 2.9] + [min(1.9, (SW - 1.2 - 4.1) / max(len(samples), 1))] * len(samples)
    rh = min(0.3, 5.5 / len(rows))
    s.table(0.6, 1.3, cw, rows, row_h=rh, size=10 if rh >= 0.28 else 9, cell_fills=fills, cell_colors=colors,
            bold_cells={(len(rows) - 1, c) for c in range(len(rows[0]))})

    # ---- detail of the differences (14 rows per slide); kept verdicts other than PASS in red
    rows = [['Sample', 'Test', 'Position', 'FIME (per run)', 'Keolabs (per run)', 'FIME kept', 'Keolabs kept']]
    for x in samples:
        for t, p, fr, kr, af, ak, same in x.diffs:
            rows.append([x.name, t, pos_label(p), ' / '.join(v or '-' for v in fr), ' / '.join(v or '-' for v in kr),
                         af or '-', ak or '-'])
    per = 14
    n_pages = math.ceil((len(rows) - 1) / per)
    for k, _, chunk in pages(rows, per):
        fills, colors = {}, {}
        for i, r in enumerate(chunk[1:], 1):
            for c in (5, 6):
                if r[c] != 'PASS':
                    mark_bad(fills, colors, (i, c))
        s = B.slide('Detail of the verdict differences' + (' (%d/%d)' % (k + 1, n_pages) if n_pages > 1 else ''))
        s.table(0.6, 1.3, [1.4, 1.1, 1.2, 2.6, 2.6, 1.6, 1.6], chunk, row_h=0.34, size=10,
                cell_fills=fills, cell_colors=colors)

    if any(x.lma_runs for x in samples):
        step('LMA charts...')
        _lma_slides(B, samples)
    if any(x.fdt_runs for x in samples):
        step('FDT charts...')
        _fdt_slides(B, samples)

    # ---- points tested on one bench only
    paras = []
    for x in samples:
        for bench, keys in (('FIME', x.only_fime), ('Keolabs', x.only_keo)):
            if keys:
                paras.append({'runs': [('%s – %s only: ' % (x.name, bench), {'bold': True}),
                                       (', '.join('%s.%s' % k for k in keys), {})], 'bullet': True, 'space': 6})
    if paras:
        s = B.slide('Points tested on one bench only (not compared)')
        s.text(0.6, 1.3, SW - 1.2, 5.4, paras, size=12, autofit=True)


def _lma_slides(B, samples):
    """CA131: overview chart, Keolabs - FIME deviation chart, then one table per sample."""
    charts.bench_lma(samples, B.img('lma.png'))
    s = B.slide('CA131 – load modulation (LMA): overview')
    s.image(B.img('lma.png'), 0.5, 1.15, w=SW - 1.0, h=SH - 1.95)

    charts.lma_delta(samples, B.img('lma_delta.png'))
    s = B.slide('CA131 – Keolabs / FIME deviation per position')
    s.image(B.img('lma_delta.png'), 0.5, 1.2, w=SW - 1.0, h=3.9)
    paras = []
    for x in samples:
        if x.lma_worst:
            w = x.lma_worst
            txt = 'mean deviation %s (%s), max %s at %s' % (_fmt(x.lma_mean_rel, 1, ' %'), _fmt(x.lma_mean_abs, 2, ' mV'),
                                                            _sfmt(w[4], 1, ' %'), pos_label(w[0]))
            if x.lma_min_margin:
                mm = x.lma_min_margin
                txt += ' – lowest margin vs limit: %s (%s, %s)' % (_fmt(mm[0], 2, ' mV'), mm[1], pos_label(mm[2]))
            if x.lma_outliers:
                txt += ' – atypical run: ' + ', '.join('%s (%.0f %% deviation)' % (o[0], o[1]) for o in x.lma_outliers)
            paras.append({'runs': [(x.name + ': ', {'bold': True}), (txt, {})], 'bullet': True, 'space': 4})
    s.text(0.6, 5.2, SW - 1.2, 1.6, paras, size=12, autofit=True)

    # One table per sample: position x run. Yellow = deviation > 10 %, red = Vpp below the limit.
    for x in samples:
        if not x.lma_runs:
            continue
        labs = list(x.lma_runs)
        rows = [['Position', 'Limit'] + labs + ['FIME mean', 'Keolabs mean', 'Δ (%)']]
        fills, colors = {}, {}
        stats = {st[0]: st for st in x.lma_stats}
        for i, p in enumerate(x.lma_pos, 1):
            st = stats[p]
            rows.append([pos_label(p), _fmt(x.lma_lim.get(p), 1)] + [_fmt(x.lma_runs[l].get(p), 2) for l in labs]
                        + [_fmt(st[1], 2), _fmt(st[2], 2), _sfmt(st[4], 1)])
            if st[4] is not None and abs(st[4]) > 10:
                fills[(i, len(rows[i]) - 1)] = WARN_FILL
            for j, l in enumerate(labs):
                v = x.lma_runs[l].get(p)
                if v is not None and p in x.lma_lim and v < x.lma_lim[p]:
                    mark_bad(fills, colors, (i, 2 + j))
        s = B.slide('CA131 – %s: Vpp min per position (mV)' % x.name)
        cw = [1.2, 0.9] + [min(1.25, (SW - 1.2 - 2.1 - 3.6) / max(len(labs), 1))] * len(labs) + [1.2, 1.3, 1.1]
        s.table(0.6, 1.25, cw, rows, row_h=min(0.3, 5.6 / len(rows)), size=9 if len(rows[0]) > 9 else 10,
                cell_fills=fills, cell_colors=colors)


def _fdt_slides(B, samples):
    """CA144: margins chart, then a table (sample, command) paginated by 16 rows.
    FDT margin = measured FDT - nominal FDT (1/fc); the accepted range is [FDT_LO ; FDT_HI]."""
    charts.bench_fdt(samples, B.img('fdt.png'))
    s = B.slide('CA144 – FDT timings: margin vs the nominal FDT')
    s.image(B.img('fdt.png'), 0.5, 1.15, w=SW - 1.0, h=SH - 2.35)
    s.text(0.6, SH - 1.2, SW - 1.2, 0.55,
           'Nominal FDT = n×128 + 84 (last bit 1) or n×128 + 20 (last bit 0), in 1/fc; n is deduced from the '
           'measurement. So margins are compared: n changes from one run to another (SWTX, I-Block).',
           size=10, color=GREY)

    def stat(v):
        return '%s (%s…%s)' % (_sfmt(v[0]), _sfmt(v[1]), _sfmt(v[2])) if v else '-'

    rows = [['Sample', 'Command', 'FIME mean (min…max)', 'n FIME', 'Keolabs mean (min…max)', 'n Keolabs',
             'Mean Δ (/fc)', 'In range']]
    fills, colors = {}, {}
    for x in samples:
        for c, f, k, d, ok in x.fdt_stats:          # f / k = (mean, min, max, n) or None
            if not f and not k:
                continue
            i = len(rows)
            rows.append([x.name, FDT_LABELS[c], stat(f), str(f[3]) if f else '0', stat(k), str(k[3]) if k else '0',
                         _sfmt(d), 'Yes' if ok else 'NO'])
            if d is not None and abs(d) > 1:
                fills[(i, 6)] = WARN_FILL
            if not ok:
                mark_bad(fills, colors, (i, 7))
    per = 16
    multi = len(rows) - 1 > per
    for k, first, chunk in pages(rows, per):
        s = B.slide('CA144 – summary of the FDT margins (1/fc)' + (' (%d)' % (k + 1) if multi else ''))
        s.table(0.6, 1.25, [1.4, 1.4, 2.4, 0.9, 2.4, 1.1, 1.3, 1.2], chunk, row_h=min(0.32, 5.6 / len(chunk)),
                size=10, cell_fills=page_cells(fills, first, per), cell_colors=page_cells(colors, first, per))


# =========================================================================== last slides
def _conclusion_slide(B, samples, paired, mode):
    """One line per sample: '→ correlated' / '→ compliant' (TEAL) or '→ to analyse' (orange)."""
    paras = []
    for x in samples:
        if x in paired:
            bits = ['verdicts %d/%d identical' % (x.n_same, x.n_common)]
            if x.lma_mean_rel is not None:
                bits.append('LMA mean deviation %s' % _fmt(x.lma_mean_rel, 1, ' %'))
            if x.fdt_max_delta is not None:
                bits.append('FDT max Δ %s /fc%s' % (_fmt(x.fdt_max_delta, 2), '' if x.fdt_all_ok else ' (out of range!)'))
            ok = sample_status(x) == 'ok'
            verdict = '→ correlated' if ok else '→ to analyse'
        else:
            sb = single_bench(x, mode)
            bits = ['%s only' % sb['bench'], '%d/%d points PASS' % (sb['n_pass'], sb['n'])]
            if sb['n_fail']:
                bits.append('%d FAIL' % sb['n_fail'])
            if sb['vpp'] is not None:
                bits.append('LMA Vpp min %s' % _fmt(sb['vpp'], 1, ' mV'))
            if sb['fdt']:
                bits.append('FDT margin [%+.2f ; %+.2f] /fc%s' % (sb['fdt'][0], sb['fdt'][1],
                                                                 '' if sb['fdt_ok'] else ' (out of range!)'))
            ok = not sb['n_fail'] and sb['fdt_ok']
            verdict = '→ compliant' if ok else '→ to analyse'
        paras.append({'runs': [(x.name + ': ', {'bold': True}), (', '.join(bits) + '. ', {}),
                               (verdict, {'bold': True, 'color': TEAL if ok else 'C77700'})],
                      'bullet': True, 'space': 10})
    intra = [(x.name, b, t, p, vv) for x in samples for (b, t, p, vv) in x.intra]
    if intra:
        paras.append({'runs': [('Non-repeatability within a bench: ', {'bold': True}),
                               (', '.join('%s %s %s.%s (%s)' % (n, b, t, p, '/'.join(v or '-' for v in vv))
                                          for n, b, t, p, vv in intra[:8]) + ('…' if len(intra) > 8 else ''), {})],
                      'bullet': True, 'space': 14})
    s = B.slide('Conclusion')
    s.text(0.6, 1.4, SW - 1.2, 5.2, paras, size=15, autofit=True)


def _appendix_slides(B, samples):
    """One row per report file: run, bench, file name, number of verdicts / LMA / FDT values read."""
    rows = [['Sample', 'Run', 'Bench', 'File', 'Points', 'LMA', 'FDT']]
    for x in samples:
        for lab, r in list(zip(x.fime_labels, x.fime)) + list(zip(x.keo_labels, x.keo)):
            nm = r.name if len(r.name) < 70 else r.name[:67] + '...'
            rows.append([x.name, lab, r.bench, nm, str(len(r.verdicts)), str(len(r.lma)), str(len(r.fdt))])
    for _, _, chunk in pages(rows, 16):
        s = B.slide('Appendix – analysed reports')
        s.table(0.6, 1.25, [1.3, 1.3, 1.1, 6.3, 0.8, 0.7, 0.7], chunk, row_h=min(0.3, 5.6 / len(chunk)), size=9,
                align=['l', 'l', 'l', 'l', 'ctr', 'ctr', 'ctr'])
