"""Partie 'Combination tests' du rapport d'evaluation (mise en page du rapport type Kona).

Donnees : combination.CombiReport (un par sample et par condition : Fmin, Fnom, Fmax, Fmin Qmin...), attaches a
chaque EvalSample par report_eval.evaluate (attribut E.combis, E.combi_worst = condition la plus defavorable).

Slides produites (appelees par report_eval.build_eval_report, juste avant la slide Contact) :
  1. section 'Combination tests'
  2. 'Results: Combination' : tableau sample x condition (score global) + histogramme, critere >= 90 %
  3. une slide par sample : tableau hauteur x condition (criteres 'Card' du classeur), score global, verdict,
     score du 1er passage et nombre de retests manuels
  4. vues de dessus des positions par hauteur (condition la plus defavorable), 2 samples par slide,
     bandeau 'Global Score', encadre 'All positions fail at X cm' si une hauteur echoue entierement
"""
import math

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt                       # noqa: E402
from matplotlib.lines import Line2D                   # noqa: E402

import report_compare as rc                           # noqa: E402
from combination import CARD_CRITERIA, GLOBAL_CRITERIA  # noqa: E402
from pptx_writer import SH, SW                        # noqa: E402
from report_eval import (CYAN, GREEN, GREY, RED, YELLOW, _fmt_num, _proj, cond_key,  # noqa: E402
                         title_of)


def worst_label(E):
    """Libelle de la condition la plus defavorable d'un sample (texte affiche a cote du score).

    Si toutes les conditions ont le meme score (arrondi a 3 decimales), renvoie
    'all N conditions' (ou le nom de l'unique condition si N = 1). Sinon, le nom de la
    condition retenue par report_eval (E.combi_worst).
    Piege : round(None) leve une TypeError si un rapport n'a aucun point (score None).
    """
    if len({round(c.score, 3) for c in E.combis}) == 1:
        return 'all %d conditions' % len(E.combis) if len(E.combis) > 1 else E.combis[0].condition
    return E.combi_worst.condition


def _pct(v):
    """Score -> texte '96,9 %' ('-' si absent). Virgule decimale via _fmt_num."""
    return '-' if v is None else _fmt_num(v, 1) + ' %'


# =========================================================================== graphes
def chart_combi_scores(samples, conds, path):
    """Histogramme : score global de chaque sample pour chaque condition, ligne du critere 90 %.

    Parametres : samples (liste d'EvalSample avec .combis), conds (conditions en abscisse, ordre
    d'affichage), path (fichier PNG de sortie). Les barres d'un meme groupe sont decalees de
    'w' pour que chaque sample ait sa propre barre ; le groupe est centre sur k.
    """
    n = len(samples)
    fig, ax = plt.subplots(figsize=(12.0, 3.3), dpi=180)
    w = 0.8 / max(n, 1)
    for i, E in enumerate(samples):
        by = {c.condition: c for c in E.combis}
        # Position x de la barre : centre du groupe k (-0.4 .. +0.4) + decalage du sample i.
        xs = [k - 0.4 + w * (i + 0.5) for k, cnd in enumerate(conds) if cnd in by]
        ys = [by[cnd].score for cnd in conds if cnd in by]
        bars = ax.bar(xs, ys, width=w * 0.9, color=rc.scol(i), label=E.name)
        for b, y in zip(bars, ys):                    # valeur au-dessus de chaque barre (rouge si < 90 %)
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
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


def chart_combi_heights(c, path):
    """Vue de dessus des positions d'un test Combination, UN panneau par hauteur (0 a 4 cm), comme les graphiques
    'Group A..E' du classeur du banc : anneaux r = 7,5 / 15 / 25 mm, point vert = PASS, rouge = FAIL (verdict
    final), cercle orange = position retestee manuellement. Le titre de chaque panneau donne le score de la
    hauteur, en rouge s'il est sous le critere 'Card' du classeur.

    Parametres : c (CombiReport), path (PNG de sortie). Geometrie : r (mm) et phi (deg) -> x = r cos phi,
    y = r sin phi ; axes fixes +/-30 mm.
    """
    heights = sorted({int(round(p['z'] / 10)) for p in c.points}) or [0]
    fig, axes = plt.subplots(1, len(heights), figsize=(2.55 * len(heights), 2.75), dpi=190, squeeze=False)
    # Positions retestees, arrondies a l'entier pour correspondre aux points (flottants du .txt).
    retested = {(round(z), round(r), round(phi)) for z, r, phi in c.retested}
    scores = c.per_height
    for ax, h in zip(axes[0], heights):
        pts = [p for p in c.points if int(round(p['z'] / 10)) == h]
        ax.set_aspect('equal')
        ax.axis('off')
        for R in (7.5, 15, 25):                         # anneaux de reference (mm)
            t = [i * 2 * math.pi / 90 for i in range(91)]   # 91 points = cercle ferme
            ax.plot([R * math.cos(a) for a in t], [R * math.sin(a) for a in t], color='#C8C8D4', lw=0.8)
        ax.plot([-28, 28], [0, 0], color='#E2E2EA', lw=0.6)   # axes de reference
        ax.plot([0, 0], [-28, 28], color='#E2E2EA', lw=0.6)
        for p in pts:
            a = math.radians(p['phi'])
            x, y = p['r'] * math.cos(a), p['r'] * math.sin(a)
            fc, ec = ('#22B14C', '#0E6B2A') if p['ok'] else ('#E0202A', '#7A0010')
            ax.scatter([x], [y], s=55 if p['ok'] else 75, color=fc, edgecolor=ec, linewidth=0.7, zorder=3)
            # Anneau orange par-dessus le point : position passee en retest manuel (verdict final affiche).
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
    fig.tight_layout(rect=(0, 0.1, 1, 0.94))         # marge haute : titres des panneaux non rognes
    fig.savefig(path)
    plt.close(fig)


# =========================================================================== slides
def slides_combination(B, samples, o):
    """Ajoute la partie 'Combination tests' au Builder B (EvalBuilder) pour les samples ayant des tests.

    Ordre des slides : section, resume (sample x condition), une slide par sample, vues de dessus.
    Les conditions affichees sont l'union des conditions de tous les samples, triees par cond_key.
    """
    conds = sorted({c.condition for E in samples for c in E.combis}, key=cond_key)
    B.section('Combination tests', o.get('product') or '')
    _summary(B, samples, conds)
    for E in samples:
        _sample_table(B, E)
    _views(B, samples)


def _summary(B, samples, conds):
    """Slide 'Results: Combination' : score global sample x condition (+ pire cas, verdict) et histogramme.

    Conventions : '*' a cote d'un score = retest manuel present ; '-' = condition non testee pour ce sample.
    La colonne 'Worst' reprend E.combi_worst ; le verdict final de la ligne est PASS si ce pire cas >= 90 %.
    """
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
    s.table(0.6, 1.3, cw, rows, row_h=rh, size=11, header_fill='7D7BAE', cell_colors=colors,
            align=['ctr'] * len(rows[0]))
    y = 1.3 + rh * len(rows) + 0.15
    chart_combi_scores(samples, conds, B.img('combi_scores.png'))
    s.image(B.img('combi_scores.png'), 0.6, y, w=SW - 1.2, h=SH - 0.95 - y - (0.5 if notes else 0.1))
    if notes:                                         # renvois '*' : retests manuels / fichiers incoherents
        s.text(0.6, SH - 1.3, SW - 1.8, 0.5, ['* ' + '   ·   '.join(notes[:5])], size=9, color=GREY, autofit=True)


def _sample_table(B, E):
    """Slide d'un sample : tableau hauteur x condition (facon 'Summary Test Results' du rapport FIME).

    Lignes : une par hauteur (score vs critere Card), puis 'Global score' et 'Verdict' (en gras),
    puis, seulement si un retest existe, '1st pass' (score avant retest) et nombre de retests.
    """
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
    i = len(rows)                                     # index de la ligne 'Global score' (la suivante = 'Verdict')
    rows.append(['Global score', '≥ %d %%' % GLOBAL_CRITERIA] + [_pct(c.score) for c in cs])
    rows.append(['Verdict', ''] + ['PASS' if c.passed else 'FAIL' for c in cs])
    for j, c in enumerate(cs, 2):
        colors[(i, j)] = colors[(i + 1, j)] = GREEN if c.passed else RED
        fills[(i + 1, j)] = 'E2F5EC' if c.passed else 'FBD5D9'
    if any(c.retested for c in cs):                   # informations du journal .txt
        rows.append(['1st pass (before retest)', ''] + [_pct(c.first_score) for c in cs])
        rows.append(['Manual retests', ''] + [str(len(c.retested)) for c in cs])
    s = B.slide('Combination test Results (internal lab)', title_of(E))
    cw = [2.5, 1.6] + [min(1.6, (SW - 1.2 - 4.1) / max(len(cs), 1))] * len(cs)
    s.table(0.6, 1.35, cw, rows, row_h=min(0.4, 5.0 / len(rows)), size=12, header_fill='1F5C66',
            cell_colors=colors, cell_fills=fills, align=['l', 'ctr'] + ['ctr'] * len(cs),
            bold_cells={(i, k) for k in range(len(head))} | {(i + 1, k) for k in range(len(head))})
    txt = []
    dead = sorted({h for c in cs for h in c.dead_heights})
    if dead:
        txt.append('All positions fail at %s on at least one condition.' % ', '.join('%d cm' % h for h in dead))
    for c in cs:
        if c.sample_mismatch:
            txt.append('%s: the Excel sheet name refers to Sample %d – check the file.'
                       % (c.condition, c.sample_mismatch))
    if txt:
        s.text(0.6, SH - 1.3, SW - 1.8, 0.5, txt, size=11, bold=True, color=RED, autofit=True)


def _views(B, samples):
    """Vues de dessus par hauteur de la condition la plus defavorable de chaque sample, 2 samples par slide,
    avec le bandeau 'Global Score' et l'encadre 'All positions fail at X cm' du rapport type."""
    for k in range(0, len(samples), 2):
        s = B.slide('Combination test Results (internal lab)')
        for j, E in enumerate(samples[k:k + 2]):
            y0 = 0.85 + j * 2.95
            c = E.combi_worst
            chart_combi_heights(c, B.img('combi_h_%d.png' % (k + j)))
            s.text(0.6, y0, 4.6, 0.45, title_of(E), size=20, bold=True, color=CYAN)
            badge = 'Global Score %s (%s)' % (_pct(c.score).replace(' ', ''), worst_label(E))
            s.rect(5.0, y0 + 0.04, 0.3 + 0.115 * len(badge), 0.36, YELLOW,
                   [[(badge, {'color': CYAN if c.passed else RED})]], size=13)
            if c.dead_heights:                        # encadre rouge du rapport type
                s.rect(9.3, y0 + 0.04, 3.4, 0.36, 'FFFFFF',
                       [[('All positions fail at ' + ', '.join('%d cm' % h for h in c.dead_heights),
                          {'color': RED, 'bold': True})]], size=12, line=RED)
            elif c.retested:
                s.text(9.3, y0 + 0.04, 3.6, 0.36, '%d manual retest(s) – 1st pass %s'
                       % (len(c.retested), _pct(c.first_score)), size=11, color='C77700', bold=True, anchor='ctr')
            s.image(B.img('combi_h_%d.png' % (k + j)), 0.5, y0 + 0.45, w=SW - 1.0, h=2.45)
