"""All the matplotlib charts of the PowerPoints. Each function draws one PNG file at 'path'.

  - FIME vs Keolabs, per sample   : bench_verdicts, bench_lma, lma_delta, bench_fdt
  - samples compared (Comparison) : sample_verdicts, cab_r, cab_dv, sample_lma, sample_fdt
  - evaluation report             : positions_3d, eval_lma, test_grid, apdu
  - Combination tests             : combi_scores, combi_heights
"""
import math

import matplotlib
matplotlib.use('Agg')                                   # draw to files, no window
import matplotlib.pyplot as plt                         # noqa: E402
from matplotlib.lines import Line2D                     # noqa: E402
from matplotlib.patches import Patch, Rectangle         # noqa: E402
from matplotlib.ticker import FuncFormatter             # noqa: E402

from analysis import (CAB_POS, FDT_CMDS, FDT_HI, FDT_LABELS, FDT_LO, TEST_NAMES, apdu_label,  # noqa: E402
                      pos_key, pos_label, test_key)
from combination import CARD_CRITERIA, GLOBAL_CRITERIA  # noqa: E402

plt.rcParams.update({
    'font.family': ['Century Gothic', 'Calibri', 'DejaVu Sans'],
    'font.size': 11, 'axes.edgecolor': '#B8B8C8', 'axes.linewidth': 0.8,
    'axes.spines.top': False, 'axes.spines.right': False,
    'axes.grid': True, 'grid.color': '#E6E6EE', 'grid.linewidth': 0.8,
    'xtick.color': '#444455', 'ytick.color': '#444455', 'axes.labelcolor': '#333344',
    'legend.frameon': False,
})

FIME_COLS = ['#242A75', '#7B78B0', '#B4B2D8', '#4B4F9A', '#9C9AC6']     # one shade per FIME run
KEO_COLS = ['#0E9FC0', '#7FD3E6', '#0B6E85', '#45C1DD', '#A9E3F0']      # one shade per Keolabs run
SAMPLE_COLS = ['#3B45C4', '#0B8FAA', '#16935F', '#C27A0E', '#9B3FB8', '#D0404E', '#4A6FA5', '#6F8A10']
BENCH_STYLE = {'FIME': dict(ls='-', marker='o'), 'Keolabs': dict(ls='--', marker='D')}
Z_LABELS = ['z = 0 cm', 'z = 1 cm', 'z = 2 cm']
NAN = float('nan')


def scol(i):
    """Color of sample number i (same colors as the badges of the app)."""
    return SAMPLE_COLS[i % len(SAMPLE_COLS)]


def _run_color(lab):
    """'FIME R2' -> shade of blue, 'Keolabs R1.2' -> shade of cyan."""
    i = int(lab.split('R')[-1].split('.')[0]) - 1
    return (FIME_COLS if lab.startswith('FIME') else KEO_COLS)[i % 5]


def _grid(n):
    """(columns, rows) of a grid of n sub-charts: 1, 2 (up to 4) or 3 columns."""
    cols = 1 if n == 1 else (2 if n <= 4 else 3)
    return cols, math.ceil(n / cols)


def _short_pos(p):
    return '%s.%s.%s' % (p[0], p[1], p[2])


def _nan(v):
    return NAN if v is None else v


def _save(fig, path, **layout):
    fig.tight_layout(**layout)
    fig.savefig(path)
    plt.close(fig)


def _hide_empty(axes, n, rows, cols):
    for j in range(n, rows * cols):
        axes[j // cols][j % cols].axis('off')


def _sample_legend(C, extra=()):
    """One colored line per sample (+ extra entries) for fig.legend."""
    return [Line2D([], [], color=scol(i), lw=3, marker='o', ms=7, mec='white',
                   label=S.name + ('  (%s)' % S.desc if S.desc else '')) for i, S in enumerate(C.samples)] + list(extra)


def _finish(fig, path, handles, ncol=None, bottom=0.13):
    fig.legend(handles=handles, loc='lower center', ncol=ncol or min(len(handles), 4), fontsize=10)
    _save(fig, path, rect=(0, bottom, 1, 1))


# =========================================================================== FIME vs Keolabs (per sample)
def bench_verdicts(samples, path):
    """Horizontal bars: points with the same verdict (green) / a different verdict (red) per sample."""
    n = len(samples)
    fig, ax = plt.subplots(figsize=(9.5, 0.9 + 0.75 * n), dpi=200)
    names = [s.name for s in samples][::-1]                       # first sample at the top
    same = [s.n_same for s in samples][::-1]
    diff = [s.n_common - s.n_same for s in samples][::-1]
    y = range(n)
    ax.barh(y, same, color='#00A88F', height=0.55, label='Same verdict on both benches')
    ax.barh(y, diff, left=same, color='#E63946', height=0.55, label='Different verdicts',
            edgecolor='white', linewidth=1.5)
    mx = max([s.n_common for s in samples] + [1])
    for yi, s_, d_ in zip(y, same, diff):
        txt = '%d/%d identical' % (s_, s_ + d_) + ('  –  %d difference%s' % (d_, 's' if d_ > 1 else '') if d_ else '')
        ax.text(s_ + d_ + mx * 0.01, yi, txt, va='center', fontsize=11, color='#222233')
    ax.set_yticks(list(y))
    ax.set_yticklabels(names, fontsize=12)
    ax.set_xlim(0, mx * 1.45)
    ax.set_xlabel('Compared test points (test × position)')
    ax.grid(axis='y', visible=False)
    ax.legend(loc='upper center', bbox_to_anchor=(0.4, -0.22 - 0.05 / n), ncol=2, fontsize=11)
    _save(fig, path)


def bench_lma(samples, path):
    """Vpp min per position, one sub-chart per sample, every run of both benches."""
    ss = [s for s in samples if s.lma_runs]
    cols, rows = _grid(len(ss))
    fig, axes = plt.subplots(rows, cols, figsize=(6.2 * cols, 3.1 * rows + 0.9), dpi=170, squeeze=False,
                             sharey=True)
    ymax = max(v for s in ss for r in s.lma_runs.values() for v in r.values()) * 1.12
    handles = {}
    for i, s in enumerate(ss):
        ax = axes[i // cols][i % cols]
        x = list(range(len(s.lma_pos)))
        if s.lma_lim:
            h, = ax.step(x, [s.lma_lim.get(p) for p in s.lma_pos], where='mid', color='#C04050', lw=1.2, ls='--')
            handles['Min limit (FIME)'] = h
        for lab, v in s.lma_runs.items():
            h, = ax.plot(x, [v.get(p) for p in s.lma_pos], marker='o' if lab.startswith('FIME') else 'D', ms=4.5,
                         lw=1.8, color=_run_color(lab), markeredgecolor='white', markeredgewidth=0.6)
            handles.setdefault(lab, h)
        ax.set_title(s.name, loc='left', fontsize=12, fontweight='bold', color='#222233')
        ax.set_xticks(x)
        ax.set_xticklabels([pos_label(p).strip('()').replace(',', '.') for p in s.lma_pos], rotation=90, fontsize=8)
        ax.set_ylim(0, ymax)
        if i % cols == 0:
            ax.set_ylabel('Vpp min (mV)')
    _hide_empty(axes, len(ss), rows, cols)
    order = sorted(handles, key=lambda l: (l.startswith('Min limit'), not l.startswith('FIME'), l))
    fig.legend([handles[k] for k in order], order, loc='lower center', ncol=min(len(order), 7), fontsize=10)
    fig.supxlabel('Position (z, r, φ)', y=0.065, fontsize=10)
    _save(fig, path, rect=(0, 0.08, 1, 1))


def lma_delta(samples, path):
    """LMA deviation Keolabs - FIME (%) per position, one color per sample, ±10 % tolerance lines."""
    ss = [s for s in samples if any(st[3] is not None for st in s.lma_stats)]
    fig, ax = plt.subplots(figsize=(11, 3.9), dpi=180)
    cat = ['#242A75', '#0E9FC0', '#00A88F', '#FFA300', '#9C5BB5', '#6B6B7B']
    allpos = sorted({p for s in ss for p in s.lma_pos}, key=pos_key)
    x = {p: i for i, p in enumerate(allpos)}
    w = 0.8 / max(len(ss), 1)
    for i, s in enumerate(ss):
        st = [st for st in s.lma_stats if st[4] is not None]
        ax.bar([x[t[0]] - 0.4 + w * (i + 0.5) for t in st], [t[4] for t in st], width=w * 0.92,
               color=cat[i % len(cat)], label=s.name)
    ax.axhline(0, color='#555566', lw=0.8)
    for lvl in (-10, 10):
        ax.axhline(lvl, color='#C04050', lw=0.8, ls=':')
    ax.set_xticks(range(len(allpos)))
    ax.set_xticklabels([_short_pos(p) for p in allpos], fontsize=9)
    ax.set_ylabel('Δ Keolabs − FIME (%)')
    ax.set_xlabel('Position (z, r, φ)')
    ax.grid(axis='x', visible=False)
    ax.legend(ncol=len(ss), loc='upper center', bbox_to_anchor=(0.5, 1.13), fontsize=10)
    _save(fig, path)


def bench_fdt(samples, path):
    """FDT margins per command, one sub-chart per sample, FIME vs Keolabs. Green band = accepted range."""
    ss = [s for s in samples if s.fdt_runs]
    cols, rows = _grid(len(ss))
    fig, axes = plt.subplots(rows, cols, figsize=(6.2 * cols, 3.0 * rows + 0.7), dpi=170, squeeze=False,
                             sharey=True)
    for i, s in enumerate(ss):
        ax = axes[i // cols][i % cols]
        ax.axhspan(FDT_LO, FDT_HI, color='#E8F6F2', zorder=0)
        ax.axhline(0, color='#888899', lw=0.8, ls='--')
        for ci, c in enumerate(FDT_CMDS):
            for bench, off, mk, col in (('FIME', -0.17, 'o', '#242A75'), ('Keolabs', 0.17, 'D', '#0E9FC0')):
                vals = [m for lab, b, d in s.fdt_runs if b == bench for m in d.get(c, [])]
                if vals:
                    n = len(vals)
                    xs = [ci + off + (k - (n - 1) / 2) * min(0.2 / max(n, 1), 0.03) for k in range(n)]   # jitter
                    ax.scatter(xs, vals, s=22, marker=mk, color=col, alpha=0.85, edgecolor='white', linewidth=0.5,
                               zorder=3)
        ax.set_xticks(range(len(FDT_CMDS)))
        ax.set_xticklabels([FDT_LABELS[c] for c in FDT_CMDS], fontsize=9)
        ax.set_xlim(-0.6, len(FDT_CMDS) - 0.4)
        ax.set_ylim(FDT_LO - 0.6, FDT_HI + 0.6)
        ax.set_title(s.name, loc='left', fontsize=12, fontweight='bold', color='#222233')
        ax.grid(axis='x', visible=False)
        if i % cols == 0:
            ax.set_ylabel('FDT − nominal FDT (1/fc)')
    _hide_empty(axes, len(ss), rows, cols)
    leg = [Line2D([], [], marker='o', ls='', color='#242A75', label='FIME (all measurements)'),
           Line2D([], [], marker='D', ls='', color='#0E9FC0', label='Keolabs (all measurements)'),
           plt.Rectangle((0, 0), 1, 1, color='#E8F6F2', label='Accepted range [%g ; +%g] /fc' % (FDT_LO, FDT_HI))]
    fig.legend(handles=leg, loc='lower center', ncol=3, fontsize=10)
    _save(fig, path, rect=(0, 0.07, 1, 1))


# =========================================================================== samples compared (Comparison C)
def sample_verdicts(C, path):
    """PASS/FAIL matrix: one row per test, one column per sample x bench, cell = PASS/points."""
    cols = [(i, b) for i in range(len(C.samples)) for b in C.benches if (i, b) in C.verdicts]
    nr, nc = len(C.tests), len(cols)
    fig, ax = plt.subplots(figsize=(2.9 + 1.05 * nc, 1.5 + 0.33 * nr), dpi=200)
    for r, t in enumerate(C.tests):
        for c, (i, b) in enumerate(cols):
            cell = C.vcell.get((t, i, b))
            if cell is None:
                bg, fg, txt = '#F2F2F6', '#A0A0B0', '–'
            else:
                npass, n, worst = cell
                bg = {'PASS': '#D3EFE1', 'FAIL': '#F8CBD0'}.get(worst, '#FCE6BF')
                fg = {'PASS': '#0F6E44', 'FAIL': '#A8172A'}.get(worst, '#8F5600')
                txt = '%d/%d' % (npass, n) if worst == 'PASS' else '%s %d/%d' % (worst, n - npass, n)
            ax.add_patch(Rectangle((c + 0.04, r + 0.06), 0.92, 0.88, color=bg, lw=0))
            ax.text(c + 0.5, r + 0.5, txt, ha='center', va='center', fontsize=8.5, color=fg,
                    fontweight='bold' if cell and cell[2] != 'PASS' else 'normal')
    ax.set_xlim(0, nc)
    ax.set_ylim(nr, -0.05)
    ax.set_yticks([r + 0.5 for r in range(nr)])
    ax.set_yticklabels(['%s  %s' % (t, TEST_NAMES.get(t, '')) for t in C.tests], fontsize=9)
    ax.set_xticks([c + 0.5 for c in range(nc)])
    ax.set_xticklabels([b for _, b in cols], fontsize=9)
    ax.xaxis.tick_top()
    ax.tick_params(length=0)
    ax.grid(False)
    for s in ax.spines.values():
        s.set_visible(False)
    for i, S in enumerate(C.samples):                     # colored band + sample name above its columns
        cs = [c for c, (ii, _) in enumerate(cols) if ii == i]
        if not cs:
            continue
        ax.add_patch(Rectangle((cs[0] + 0.04, -0.95), len(cs) - 0.08, 0.32, color=scol(i), clip_on=False, lw=0))
        ax.text(cs[0] + len(cs) / 2, -1.05, S.name, ha='center', va='bottom', fontsize=10.5, fontweight='bold',
                color=scol(i), clip_on=False)
        if cs[0] > 0:
            ax.axvline(cs[0], color='white', lw=4)
    leg = [Patch(color='#D3EFE1', label='All PASS (PASS/points)'), Patch(color='#F8CBD0', label='At least one FAIL'),
           Patch(color='#FCE6BF', label='INC / other'), Patch(color='#F2F2F6', label='Not tested')]
    fig.legend(handles=leg, loc='lower center', ncol=4, fontsize=9)
    _save(fig, path, rect=(0, 0.04 + 0.25 / max(nr, 1), 1, 0.97))


def cab_r(C, path):
    """CAB111: R ratio per height z, one line per sample (mean of the runs), FAIL zone above R = 1."""
    benches = [b for b in C.benches if any(k[1] == b for k in C.cab)]
    fig, axes = plt.subplots(1, len(benches), figsize=(5.3 * len(benches) + 0.8, 4.9), dpi=180, squeeze=False,
                             sharey=True)
    ymax = max([d['r'] for per in C.cab.values() for lst in per.values() for _, d in lst] + [1.0]) * 1.15
    n = len(C.samples)
    for ax, b in zip(axes[0], benches):
        ax.axhspan(1, ymax, color='#FDECEE', zorder=0)
        ax.axhline(1, color='#C04050', lw=1.4, ls='--', zorder=1)
        ax.text(2.42, 1.0, 'R = 1', color='#C04050', fontsize=9, va='bottom', ha='right')
        for i, S in enumerate(C.samples):
            per = C.cab.get((i, b))
            if not per:
                continue
            off = (i - (n - 1) / 2) * 0.07
            xs, ys = [], []
            for k, p in enumerate(CAB_POS):
                st = C.cab_stats.get((i, b, p, 'r'))
                if st:
                    xs.append(k + off)
                    ys.append(st[0])
                    ax.scatter([k + off] * len(per[p]), [d['r'] for _, d in per[p]], s=16, color=scol(i), alpha=0.35,
                               lw=0, zorder=2)
            ax.plot(xs, ys, color=scol(i), lw=2.4, marker='o', ms=8, mec='white', mew=1.2, zorder=3)
            for x, y in zip(xs, ys):
                ax.annotate('%.2f' % y, (x, y), textcoords='offset points', xytext=(0, 9), fontsize=8.5,
                            ha='center', color=scol(i), fontweight='bold',
                            bbox=dict(boxstyle='round,pad=0.15', fc='white', ec='none', alpha=0.85), zorder=5)
        ax.set_xticks(range(3))
        ax.set_xticklabels(Z_LABELS)
        ax.set_xlim(-0.4, 2.5)
        ax.set_ylim(0, ymax)
        ax.set_title('Bench ' + b, loc='left', fontsize=13, fontweight='bold', color='#222233')
        ax.grid(axis='x', visible=False)
    axes[0][0].set_ylabel('Ratio R = ΔVsense,PICC / ΔVsense,PICC2')
    extra = [Line2D([], [], ls='', marker='o', color='#888899', alpha=0.4, label='Individual runs'),
             Patch(color='#FDECEE', label='FAIL zone (R > 1)')]
    _finish(fig, path, _sample_legend(C, extra), ncol=3, bottom=0.16)


def cab_dv(C, path):
    """CAB111: ΔVsense of the card (PICC) and of the reference (PICC2), bars = min..max of the runs."""
    fig, axes = plt.subplots(1, 2, figsize=(12.4, 4.9), dpi=180, squeeze=False)
    for ax, key, title in ((axes[0][0], 'picc', 'Card measurement: ΔVsense,PICC'),
                           (axes[0][1], 'picc2', 'TEST PICC 2 reference: ΔVsense,PICC2')):
        for i, S in enumerate(C.samples):
            for b in C.benches:
                st = [(k, C.cab_stats[(i, b, p, key)]) for k, p in enumerate(CAB_POS) if (i, b, p, key) in C.cab_stats]
                if st:
                    ax.errorbar([k for k, _ in st], [s[0] for _, s in st],
                                yerr=[[s[0] - s[1] for _, s in st], [s[2] - s[0] for _, s in st]], color=scol(i), lw=2,
                                ms=7, mec='white', capsize=3, elinewidth=1, alpha=0.95, **BENCH_STYLE[b])
        ax.set_xticks(range(3))
        ax.set_xticklabels(Z_LABELS)
        ax.set_title(title, loc='left', fontsize=12.5, fontweight='bold', color='#222233')
        ax.set_ylabel('mV')
        ax.set_ylim(bottom=0)
        ax.grid(axis='x', visible=False)
    extra = [Line2D([], [], color='#555566', label='%s  (%s)' % (b, 'solid line' if b == 'FIME' else 'dashed'),
                    **BENCH_STYLE[b]) for b in C.benches]
    extra.append(Line2D([], [], color='#555566', marker='|', ls='', ms=10, label='Bar = min…max of runs'))
    _finish(fig, path, _sample_legend(C, extra), ncol=3, bottom=0.17)


def sample_lma(C, path):
    """CA131: Vpp min per position, one line per sample (+ min..max band of the runs), one row per bench."""
    benches = [b for b in C.benches if any(k[1] == b for k in C.lma)]
    fig, axes = plt.subplots(len(benches), 1, figsize=(12.4, 2.9 * len(benches) + 1.1), dpi=180, squeeze=False,
                             sharex=True)
    pos = C.lma_pos
    x = list(range(len(pos)))
    top = max(st[2] for d in C.lma.values() for st in d.values()) * 1.12
    for ax, b in zip(axes[:, 0], benches):
        if C.lma_lim:
            ax.step(x, [C.lma_lim.get(p) for p in pos], where='mid', color='#C04050', lw=1.3, ls='--')
        for i, S in enumerate(C.samples):
            d = C.lma.get((i, b))
            if not d:
                continue
            col = [[_nan(d[p][k] if p in d else None) for p in pos] for k in range(3)]   # mean, min, max
            ax.fill_between(x, col[1], col[2], color=scol(i), alpha=0.13, lw=0)
            ax.plot(x, col[0], color=scol(i), lw=2.2, marker='o', ms=4.5, mec='white', mew=0.6)
        ax.set_ylim(0, top)
        ax.set_ylabel('Vpp min (mV)')
        ax.set_title('Bench ' + b, loc='left', fontsize=12.5, fontweight='bold', color='#222233')
    axes[-1][0].set_xticks(x)
    axes[-1][0].set_xticklabels([_short_pos(p) for p in pos], rotation=90, fontsize=8)
    axes[-1][0].set_xlabel('Position (z, r, φ)')
    extra = ([Line2D([], [], color='#C04050', ls='--', label='Min limit (FIME report)')] if C.lma_lim else []) + \
        [Patch(color='#888899', alpha=0.25, label='min…max of runs')]
    _finish(fig, path, _sample_legend(C, extra), ncol=3, bottom=0.1 + 0.05 / len(benches))


def sample_fdt(C, path):
    """CA144: FDT margins per command, one group of points per sample (points = runs, line = min..max)."""
    benches = [b for b in C.benches if any(k[1] == b for k in C.fdt)]
    fig, axes = plt.subplots(1, len(benches), figsize=(6.1 * len(benches) + 0.4, 4.8), dpi=180, squeeze=False,
                             sharey=True)
    n = len(C.samples)
    for ax, b in zip(axes[0], benches):
        ax.axhspan(FDT_LO, FDT_HI, color='#E8F6F2', zorder=0)
        ax.axhline(0, color='#888899', lw=0.8, ls='--')
        for ci, c in enumerate(FDT_CMDS):
            for i, S in enumerate(C.samples):
                vals = C.fdt.get((i, b), {}).get(c, [])
                if vals:
                    x = ci + (i - (n - 1) / 2) * (0.7 / max(n, 1))
                    ax.scatter([x] * len(vals), vals, s=12, color=scol(i), alpha=0.3, lw=0, zorder=2)
                    ax.vlines(x, min(vals), max(vals), color=scol(i), lw=1.6, zorder=3)
                    ax.scatter([x], [sum(vals) / len(vals)], s=60, color=scol(i), edgecolor='white', lw=1, zorder=4)
        ax.set_xticks(range(len(FDT_CMDS)))
        ax.set_xticklabels([FDT_LABELS[c] for c in FDT_CMDS], fontsize=9.5)
        ax.set_xlim(-0.6, len(FDT_CMDS) - 0.4)
        allv = [m for (ii, bb), d in C.fdt.items() if bb == b for ms in d.values() for m in ms]
        ax.set_ylim(min([FDT_LO - 0.6] + [v - 0.4 for v in allv]), max([FDT_HI + 0.6] + [v + 0.4 for v in allv]))
        ax.set_title('Bench ' + b, loc='left', fontsize=12.5, fontweight='bold', color='#222233')
        ax.grid(axis='x', visible=False)
    axes[0][0].set_ylabel('FDT − nominal FDT (1/fc)')
    extra = [Line2D([], [], ls='', marker='o', ms=8, color='#555566', label='Mean (line = min…max)'),
             Patch(color='#E8F6F2', label='Accepted range [%g ; +%g]' % (FDT_LO, FDT_HI))]
    _finish(fig, path, _sample_legend(C, extra), ncol=3, bottom=0.16)


# =========================================================================== evaluation report
# 3D view geometry, copied from the Excel workbook 'EMVCO view antenna extrem positions.xlsm':
# position 'z r phi' -> (x, y, z) in cm, then projected on the drawing plane (angles 124 / 180 / 70 deg).
_A, _B, _C = (math.radians(d) for d in (124, 180, 70))
_R1 = (math.cos(_B) * math.cos(_C), -math.sin(_C) * math.cos(_B), math.sin(_B))
_R2 = (math.cos(_C) * math.sin(_B) * math.sin(_A) + math.sin(_C) * math.cos(_A),
       -math.sin(_C) * math.sin(_B) * math.sin(_A) + math.cos(_C) * math.cos(_A),
       -math.cos(_B) * math.sin(_A))
PHI = {0: (0, 1), 3: (-1, 0), 6: (0, -1), 9: (1, 0)}       # phi -> direction (x, y)
RAD = {0: 0.0, 1: 1.5, 2: 2.5}                             # r -> radius (cm)
RINGS = {0: (1.5,), 1: (1.5,), 2: (1.5, 2.5), 3: (1.5, 2.5), 4: (1.5,)}   # circles drawn per height
STD_POS = ['000'] + ['%d1%d' % (z, f) for z in range(5) for f in (0, 3, 6, 9)] + \
          ['%d2%d' % (z, f) for z in (2, 3) for f in (0, 3, 6, 9)]       # always drawn (white if not tested)


def _proj(x, y, z):
    """3D point (cm) -> 2D drawing coordinates, like the Excel workbook."""
    xn, yn, zn = x / 5.0, y / 5.0, z / 4.0 - 0.5
    return xn * _R1[0] + yn * _R1[1] + zn * _R1[2], xn * _R2[0] + yn * _R2[1] + zn * _R2[2]


def _xyz(p):
    """'419' -> (1.5, 0, 4): z=4, r=1 (1.5 cm), phi=9 (direction (1, 0))."""
    z, r, f = int(p[0]), int(p[1]), int(p[2])
    dx, dy = PHI.get(f, (0, 0))
    return dx * RAD.get(r, 0), dy * RAD.get(r, 0), z


def positions_3d(E, path):
    """3D view of the EMVCo positions (fallback when Excel is not used): red = a test fails at this
    position, green = all PASS, white = not tested."""
    fig, ax = plt.subplots(figsize=(6.0, 4.3), dpi=200)
    ax.set_aspect('equal')
    ax.axis('off')
    ring_c, spoke_c = '#1A1A1A', '#22A84A'
    for z, radii in RINGS.items():
        for R in radii:
            pts = [_proj(R * math.cos(t), R * math.sin(t), z) for t in [i * 2 * math.pi / 120 for i in range(121)]]
            ax.plot(*zip(*pts), color=ring_c, lw=0.9, zorder=1)
        R = max(radii)
        for a, b in (((-R, 0, z), (R, 0, z)), ((0, -R, z), (0, R, z))):
            ax.plot(*zip(_proj(*a), _proj(*b)), color=spoke_c, lw=1.8, zorder=2)
    ax.plot(*zip(_proj(0, 0, 0), _proj(0, 0, 4)), color=spoke_c, lw=1.8, zorder=2)
    for p in sorted(set(STD_POS) | {p for p in E.positions if p.isdigit() and len(p) == 3}, key=pos_key):
        x, y = _proj(*_xyz(p))
        st = E.positions.get(p)
        if st is None:
            fc, ec, s = 'white', '#333333', 26
        elif st['fail']:
            fc, ec, s = '#E0202A', '#7A0010', 55
        else:
            fc, ec, s = '#22B14C', '#0E6B2A', 32
        ax.scatter([x], [y], s=s, color=fc, edgecolor=ec, linewidth=0.7, zorder=4)
        ax.annotate(' '.join(p), (x, y), textcoords='offset points', xytext=(5, 2), fontsize=4.6, color='#555566',
                    zorder=5)
    rx, ry = _proj(0, -1.6, 0)
    ax.text(rx, ry - 0.03, 'READER', fontsize=12, fontweight='bold', ha='center', va='top', color='#111111',
            rotation=-8, zorder=6)
    xr = max(_proj(R * math.cos(t), R * math.sin(t), z)[0] for z, radii in RINGS.items() for R in radii
             for t in [i * 2 * math.pi / 60 for i in range(60)]) + 0.06
    y0, y1 = _proj(0, 0, 0)[1], _proj(0, 0, 4)[1]
    ax.annotate('', xy=(xr, y1), xytext=(xr, y0), arrowprops=dict(arrowstyle='<->', color='#777777', lw=1.3))
    ax.text(xr + 0.025, (y0 + y1) / 2, 'Distance\nfrom 0 to 4cm', fontsize=7.5, color='#555555', fontweight='bold',
            va='center')
    fails = sorted({t for st in E.positions.values() for t in st['fail']}, key=test_key)
    leg = [Line2D([], [], ls='', marker='o', ms=6, color='#E0202A', mec='#7A0010',
                  label='Fail' + (' (%s)' % ', '.join(fails[:3]) if fails else '')),
           Line2D([], [], ls='', marker='o', ms=5, color='#22B14C', mec='#0E6B2A', label='Pass'),
           Line2D([], [], ls='', marker='o', ms=5, color='white', mec='#333333', label='No test')]
    ax.legend(handles=leg, loc='upper left', fontsize=6.5, frameon=True, edgecolor='#999999', borderpad=0.5)
    _save(fig, path, pad=0.2)


def eval_lma(E, path):
    """LMA Max / Min / Mean per position for ONE sample."""
    fig, ax = plt.subplots(figsize=(11.2, 2.75), dpi=180)
    x = list(range(len(E.lma_pos)))
    for key, lab, col in (('max', 'Max (mV)', '#FFC000'), ('min', 'Min (mV)', '#8E8CC2'),
                          ('mean', 'Mean (mV)', '#1A1A1A')):
        ax.plot(x, [E.lma[p].get(key, NAN) for p in E.lma_pos], marker='o', ms=4, lw=2.2, color=col, label=lab)
    ax.set_xticks(x)
    ax.set_xticklabels(E.lma_pos, fontsize=9)
    ax.set_ylim(bottom=0)
    ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: ('%.3f' % v).replace('.', ',')))
    ax.grid(axis='x', visible=False)
    for s in ('top', 'right', 'left'):
        ax.spines[s].set_visible(False)
    ax.legend(loc='upper center', bbox_to_anchor=(0.5, -0.14), ncol=3, fontsize=9, frameon=False)
    _save(fig, path)


def test_grid(E, path):
    """Every tested point of ONE sample: one row per test, one column per position, cell = verdict."""
    tests = sorted({t for t, p in E.verdicts}, key=test_key)
    positions = sorted({p for t, p in E.verdicts}, key=pos_key)
    nr, nc = len(tests), len(positions)
    fig, ax = plt.subplots(figsize=(13.0, 0.75 + 0.33 * nr), dpi=190)
    colors = {'PASS': ('#D3EFE1', '#0F6E44'), 'FAIL': ('#F8CBD0', '#A8172A')}
    for r, t in enumerate(tests):
        for c, p in enumerate(positions):
            v = E.verdicts.get((t, p))
            bg, fg = ('#F2F2F6', None) if v is None else colors.get(v, ('#FCE6BF', '#8F5600'))
            ax.add_patch(Rectangle((c + 0.05, r + 0.08), 0.9, 0.84, color=bg, lw=0))
            if v is not None:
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
    for c in range(1, nc):                                  # separators between heights
        if positions[c][0] != positions[c - 1][0]:
            ax.axvline(c, color='#7D7BAE', lw=1.2)
    _save(fig, path)


def apdu(samples, keys, path):
    """CA144: FDT margin of every command / APDU, one column per sample, out-of-range values circled in red."""
    n = len(samples)
    fig, ax = plt.subplots(figsize=(12.6, 4.9), dpi=180)
    ax.axhspan(FDT_LO, FDT_HI, color='#E8F6F2', zorder=0)
    ax.axhline(0, color='#888899', lw=0.8, ls='--')
    allv = []
    for i, E in enumerate(samples):
        col = scol(i)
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
    leg = [Line2D([], [], color=scol(i), lw=3, marker='o', ms=7, mec='white', label=E.name)
           for i, E in enumerate(samples)]
    leg += [Line2D([], [], ls='', marker='o', ms=10, mfc='none', mec='#E0202A', mew=1.8, label='Out of range'),
            Patch(color='#E8F6F2', label='Accepted range [%g ; +%g]' % (FDT_LO, FDT_HI))]
    fig.legend(handles=leg, loc='lower center', ncol=min(len(leg), 6), fontsize=9.5, frameon=False)
    _save(fig, path, rect=(0, 0.08, 1, 1))


# =========================================================================== Combination tests
def combi_scores(samples, conds, path):
    """Global score of each sample for each condition, with the 90 % criteria line."""
    n = len(samples)
    fig, ax = plt.subplots(figsize=(12.0, 3.3), dpi=180)
    w = 0.8 / max(n, 1)
    for i, E in enumerate(samples):
        by = {c.condition: c for c in E.combis}
        xs = [k - 0.4 + w * (i + 0.5) for k, cnd in enumerate(conds) if cnd in by]
        ys = [by[cnd].score for cnd in conds if cnd in by]
        bars = ax.bar(xs, ys, width=w * 0.9, color=scol(i), label=E.name)
        for b, y in zip(bars, ys):
            ax.text(b.get_x() + b.get_width() / 2, y + 1, '%.0f' % y, ha='center', va='bottom', fontsize=8,
                    color='#A01020' if y < GLOBAL_CRITERIA else '#333344')
    ax.axhline(GLOBAL_CRITERIA, color='#C04050', lw=1.3, ls='--')
    ax.text(len(conds) - 0.45, GLOBAL_CRITERIA + 1, '≥ %d %%' % GLOBAL_CRITERIA, color='#C04050', fontsize=9,
            ha='right')
    ax.set_xticks(range(len(conds)))
    ax.set_xticklabels(conds, fontsize=10)
    ax.set_ylim(0, 112)
    ax.set_ylabel('Global score (%)')
    ax.grid(axis='x', visible=False)
    ax.legend(loc='lower right', ncol=n, fontsize=9, frameon=True)
    _save(fig, path)


def combi_heights(c, path):
    """Top view of the positions of one Combination test, one panel per height (0 to 4 cm):
    green = PASS, red = FAIL, orange circle = manually retested. Title in red if below the 'Card' criteria."""
    heights = sorted({int(round(p['z'] / 10)) for p in c.points}) or [0]
    fig, axes = plt.subplots(1, len(heights), figsize=(2.55 * len(heights), 2.75), dpi=190, squeeze=False)
    retested = {(round(z), round(r), round(phi)) for z, r, phi in c.retested}
    scores = c.per_height
    for ax, h in zip(axes[0], heights):
        ax.set_aspect('equal')
        ax.axis('off')
        for R in (7.5, 15, 25):
            t = [i * 2 * math.pi / 90 for i in range(91)]
            ax.plot([R * math.cos(a) for a in t], [R * math.sin(a) for a in t], color='#C8C8D4', lw=0.8)
        ax.plot([-28, 28], [0, 0], color='#E2E2EA', lw=0.6)
        ax.plot([0, 0], [-28, 28], color='#E2E2EA', lw=0.6)
        for p in c.points:
            if int(round(p['z'] / 10)) != h:
                continue
            a = math.radians(p['phi'])
            x, y = p['r'] * math.cos(a), p['r'] * math.sin(a)
            fc, ec = ('#22B14C', '#0E6B2A') if p['ok'] else ('#E0202A', '#7A0010')
            ax.scatter([x], [y], s=55 if p['ok'] else 75, color=fc, edgecolor=ec, linewidth=0.7, zorder=3)
            if (round(p['z']), round(p['r']), round(p['phi'])) in retested:
                ax.scatter([x], [y], s=170, facecolor='none', edgecolor='#F08C00', linewidth=1.4, zorder=4)
        sc = scores.get(h)
        ok = sc is not None and sc >= CARD_CRITERIA.get(h, 0)
        ax.set_title('%d cm  –  %s' % (h, '-' if sc is None else '%.0f %%' % sc), fontsize=11, fontweight='bold',
                     color='#0F6E44' if ok else '#A01020')
        ax.set_xlim(-30, 30)
        ax.set_ylim(-30, 30)
    leg = [Line2D([], [], ls='', marker='o', ms=7, color='#22B14C', mec='#0E6B2A', label='Pass'),
           Line2D([], [], ls='', marker='o', ms=7, color='#E0202A', mec='#7A0010', label='Fail')]
    if c.retested:
        leg.append(Line2D([], [], ls='', marker='o', ms=10, mfc='none', mec='#F08C00', mew=1.4,
                          label='Manual retest (failed on 1st pass)'))
    fig.legend(handles=leg, loc='lower center', ncol=len(leg), fontsize=9, frameon=False)
    _save(fig, path, rect=(0, 0.1, 1, 0.94))
