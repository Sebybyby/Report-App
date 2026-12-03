"""Construction du PowerPoint de correlation FIME / Keolabs (graphes matplotlib + slides OOXML).

Rôle du fichier : à partir de la liste des samples analysés (objets issus de analysis.py), produit le
rapport .pptx de corrélation. Deux parties possibles :
  - 'compare'     : comparaison entre samples (délégée à report_compare.add_comparison) ;
  - 'correlation' : pour les samples testés sur les DEUX bancs (FIME et Keolabs), écarts de verdicts,
                    LMA (CA131) et FDT (CA144).
Les graphes sont dessinés en PNG temporaires (matplotlib, backend 'Agg' = sans fenêtre) puis insérés
dans les slides via pptx_writer (mini-générateur OOXML maison, coordonnées en pouces).

Fonctions principales : build_report (point d'entrée), chart_verdicts / chart_lma / chart_lma_delta /
chart_fdt (graphes), single_bench (résumé d'un sample testé sur un seul banc), _correlation_slides et
_final_slides (contenu des slides), Builder (gabarit commun des slides).
"""
import datetime
import math
import os
import tempfile

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt                     # noqa: E402
from matplotlib.lines import Line2D                 # noqa: E402

from analysis import (EXCLUDED_TESTS, FDT_CMDS, FDT_HI, FDT_LABELS, FDT_LO, VERDICT_MODES, _agg,  # noqa: E402
                      pos_label, sample_status, test_key)
from pptx_writer import SH, SW, Presentation       # noqa: E402

# Palette du rapport (couleurs sans '#' pour pptx_writer, avec '#' pour matplotlib).
# NAVY = titres, TEAL = OK / vert, ORANGE = attention, RED = écart, GREY = texte secondaire.
NAVY, TEAL, CYAN, ORANGE, RED, GREY = '242A75', '00A88F', '12B5D6', 'FFA300', 'E63946', '6B6B7B'
# Nuances par run : FIME = bleus/violets, Keolabs = cyans. Indexées par le numéro de run (modulo 5).
FIME_COLS = ['#242A75', '#7B78B0', '#B4B2D8', '#4B4F9A', '#9C9AC6']
KEO_COLS = ['#0E9FC0', '#7FD3E6', '#0B6E85', '#45C1DD', '#A9E3F0']
# Nom lisible des tests EMVCo (libellés anglais, comme dans le rapport type). Un test absent de ce
# dictionnaire est affiché sans nom (voir l'usage TEST_NAMES.get(t, '')).
TEST_NAMES = {
    'CAB111': 'Influence on the field', 'CA112': 'Power Off', 'CA113': 'Power On',
    'CA121': 'Min power level', 'CA122': 'Max power level', 'CA123': 'Nom power level',
    'CA124': 'Min carrier freq', 'CA125': 'Max carrier freq', 'CA126': 'Min t1', 'CA127': 'Max t1',
    'CA131': 'Load modulation (LMA)', 'CA132': 'Subcarrier freq', 'CA133': 'Subcarrier modulation',
    'CA134': 'Disturbances', 'CA143': 'Bit coding / desync', 'CA144': 'Timings (FDT)',
}

# Style global matplotlib appliqué à tous les graphes du module (import = effet de bord).
# Century Gothic est la police du gabarit ; si absente, matplotlib retombe sur Calibri puis DejaVu Sans.
plt.rcParams.update({
    'font.family': ['Century Gothic', 'Calibri', 'DejaVu Sans'],
    'font.size': 11, 'axes.edgecolor': '#B8B8C8', 'axes.linewidth': 0.8,
    'axes.spines.top': False, 'axes.spines.right': False,
    'axes.grid': True, 'grid.color': '#E6E6EE', 'grid.linewidth': 0.8,
    'xtick.color': '#444455', 'ytick.color': '#444455', 'axes.labelcolor': '#333344',
    'legend.frameon': False,
})


def _fmt(x, nd=2, unit=''):
    """Nombre -> texte avec nd decimales et unite ('-' si None).

    Ex. : _fmt(16.94, 1, ' %') -> '16.9 %'. Le séparateur décimal est le POINT ici ; report_eval.py
    utilise une virgule (_fmt_num). Ne pas mélanger les deux dans un même texte.
    """
    if x is None:
        return '-'
    return ('%.' + str(nd) + 'f') % x + unit


def _sfmt(x, nd=2, unit=''):
    """Comme _fmt mais avec signe (+0.12 / -0.30)."""
    if x is None:
        return '-'
    return ('%+.' + str(nd) + 'f') % x + unit


def _run_color(lab):
    """Couleur d'un run ('FIME R2' -> nuance de bleu, 'Keolabs R1' -> nuance de cyan)."""
    # Le numéro de run est extrait après le dernier 'R' : 'FIME R2.1' -> '2' (le '.1' est ignoré).
    # Ce qui suit 'R' doit donc commencer par des chiffres, sinon int() lève une ValueError.
    i = int(lab.split('R')[-1].split('.')[0]) - 1
    return (FIME_COLS if lab.startswith('FIME') else KEO_COLS)[i % 5]


def _grid(n):
    """(colonnes, lignes) d'une grille de sous-graphes pour n samples.

    Règle : 1 colonne pour 1 sample, 2 colonnes jusqu'à 4 samples, sinon 3 colonnes.
    """
    cols = 1 if n == 1 else (2 if n <= 4 else 3)
    return cols, math.ceil(n / cols)


# =========================================================================== graphes
def chart_verdicts(samples, path):
    """Graphe en barres horizontales : points identiques / différents entre FIME et Keolabs par sample.

    Barre verte = nombre de points où les deux bancs donnent le même verdict (n_same) ; barre rouge
    empilée à sa suite = écarts (n_common - n_same). Les listes sont inversées ([::-1]) pour que le
    premier sample soit affiché en haut (matplotlib place y=0 en bas).
    """
    n = len(samples)
    fig, ax = plt.subplots(figsize=(9.5, 0.9 + 0.75 * n), dpi=200)   # hauteur proportionnelle au nb de samples
    names = [s.name for s in samples][::-1]
    same = [s.n_same for s in samples][::-1]
    diff = [s.n_common - s.n_same for s in samples][::-1]
    y = range(n)
    ax.barh(y, same, color='#00A88F', height=0.55, label='Même verdict sur les deux bancs')
    ax.barh(y, diff, left=same, color='#E63946', height=0.55, label='Verdicts différents',
            edgecolor='white', linewidth=1.5)
    mx = max([s.n_common for s in samples] + [1])          # échelle x commune (+1 évite un axe vide)
    for yi, s_, d_ in zip(y, same, diff):
        # Libellé à droite de chaque barre : 'k/n identiques' + nombre d'écarts si > 0.
        # mx * 0.01 = petit décalage pour ne pas coller à la barre.
        txt = '%d/%d identiques' % (s_, s_ + d_) + ('  –  %d écart%s' % (d_, 's' if d_ > 1 else '') if d_ else '')
        ax.text(s_ + d_ + mx * 0.01, yi, txt, va='center', fontsize=11, color='#222233')
    ax.set_yticks(list(y))
    ax.set_yticklabels(names, fontsize=12)
    ax.set_xlim(0, mx * 1.45)
    ax.set_xlabel('Points de test comparés (test × position)')
    ax.grid(axis='y', visible=False)
    ax.legend(loc='upper center', bbox_to_anchor=(0.4, -0.22 - 0.05 / n), ncol=2, fontsize=11)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


def chart_lma(samples, path):
    """Graphes Vpp min par position, un sous-graphe par sample, tous les runs des deux bancs.

    Axe X = positions (index 0..n dans s.lma_pos) ; axe Y = Vpp min en mV, échelle commune à tous les
    sous-graphes (sharey) et majorée de 12 % pour laisser de la place au-dessus du max.
    Les valeurs manquantes (position absente d'un run) sont passées à matplotlib sous forme None :
    la courbe a alors un trou, ce qui est voulu.
    """
    ss = [s for s in samples if s.lma_runs]
    cols, rows = _grid(len(ss))
    fig, axes = plt.subplots(rows, cols, figsize=(6.2 * cols, 3.1 * rows + 0.9), dpi=170, squeeze=False,
                             sharey=True)
    ymax = max(v for s in ss for r in s.lma_runs.values() for v in r.values()) * 1.12
    handles = {}   # une entrée de légende par libellé ('Limite min (FIME)', 'FIME R1', 'Keolabs R1'...)
    for i, s in enumerate(ss):
        ax = axes[i // cols][i % cols]
        x = list(range(len(s.lma_pos)))
        if s.lma_lim:
            # Limite minimale LMA (pointillés) : la courbe 'step' évite de relier des positions
            # qui n'ont pas de limite commune. where='mid' centre chaque palier sur sa position.
            lim = [s.lma_lim.get(p) for p in s.lma_pos]
            h, = ax.step(x, lim, where='mid', color='#C04050', lw=1.2, ls='--')
            handles['Limite min (FIME)'] = h
        for lab, v in s.lma_runs.items():
            ys = [v.get(p) for p in s.lma_pos]
            # Marqueur selon le banc : rond = FIME, losange = Keolabs (lisible même en noir et blanc).
            mk = 'o' if lab.startswith('FIME') else 'D'
            h, = ax.plot(x, ys, marker=mk, ms=4.5, lw=1.8, color=_run_color(lab),
                         markeredgecolor='white', markeredgewidth=0.6)
            handles.setdefault(lab, h)     # on ne garde que le premier artiste de chaque run pour la légende
        ax.set_title(s.name, loc='left', fontsize=12, fontweight='bold', color='#222233')
        ax.set_xticks(x)
        ax.set_xticklabels([pos_label(p).strip('()').replace(',', '.') for p in s.lma_pos], rotation=90,
                           fontsize=8)
        ax.set_ylim(0, ymax)
        if i % cols == 0:
            ax.set_ylabel('Vpp min (mV)')
    for j in range(len(ss), rows * cols):      # cases vides de la grille : masquées
        axes[j // cols][j % cols].axis('off')
    # Ordre de la légende : runs FIME d'abord, puis Keolabs, la limite en dernier.
    order = sorted(handles, key=lambda l: (l.startswith('Limite'), not l.startswith('FIME'), l))
    fig.legend([handles[k] for k in order], order, loc='lower center', ncol=min(len(order), 7), fontsize=10)
    fig.supxlabel('Position (z, r, φ)', y=0.065, fontsize=10)
    fig.tight_layout(rect=(0, 0.08, 1, 1))
    fig.savefig(path)
    plt.close(fig)


def chart_lma_delta(samples, path):
    """Ecart LMA Keolabs - FIME (%) par position, une couleur par sample.

    Tuples de s.lma_stats (structure déduite de l'usage, non documentée dans analysis.py) :
    st[0] = position, st[1] = moyenne FIME, st[2] = moyenne Keolabs, st[3] = indicateur de présence
    (None si pas de donnée), st[4] = écart relatif en % (Keolabs - FIME) / FIME.
    Seuils dessinés : ±10 % (traits pointillés rouges) = limite de tolérance de la comparaison.
    """
    ss = [s for s in samples if any(st[3] is not None for st in s.lma_stats)]
    fig, ax = plt.subplots(figsize=(11, 3.9), dpi=180)
    cat = ['#242A75', '#0E9FC0', '#00A88F', '#FFA300', '#9C5BB5', '#6B6B7B']
    # Positions triées par (z, r, phi) numériques : tri lexical incorrect sinon ('10x' < '2xx').
    allpos = sorted({p for s in ss for p in s.lma_pos}, key=lambda p: (int(p[0]), int(p[1]), int(p[2])))
    x = {p: i for i, p in enumerate(allpos)}
    # Groupement des barres : chaque position occupe 0.8 unité, découpée en une tranche par sample
    # (décalée de -0.4 pour centrer le groupe sur la graduation).
    w = 0.8 / max(len(ss), 1)
    for i, s in enumerate(ss):
        xs = [x[st[0]] - 0.4 + w * (i + 0.5) for st in s.lma_stats if st[4] is not None]
        ys = [st[4] for st in s.lma_stats if st[4] is not None]
        ax.bar(xs, ys, width=w * 0.92, color=cat[i % len(cat)], label=s.name)
    ax.axhline(0, color='#555566', lw=0.8)
    for lvl in (-10, 10):          # bornes de tolérance ±10 %
        ax.axhline(lvl, color='#C04050', lw=0.8, ls=':')
    ax.set_xticks(range(len(allpos)))
    ax.set_xticklabels([p[0] + '.' + p[1] + '.' + p[2] for p in allpos], fontsize=9)
    ax.set_ylabel('Δ Keolabs − FIME (%)')
    ax.set_xlabel('Position (z, r, φ)')
    ax.grid(axis='x', visible=False)
    ax.legend(ncol=len(ss), loc='upper center', bbox_to_anchor=(0.5, 1.13), fontsize=10)
    fig.tight_layout()
    fig.savefig(path)
    plt.close(fig)


def chart_fdt(samples, path):
    """Marges FDT par commande, un sous-graphe par sample, FIME vs Keolabs.

    Ordonnée = marge FDT en 1/fc (FDT mesurée - FDT nominale, voir parsers.fdt_margin). La bande verte
    (axhspan) est la plage acceptée [FDT_LO ; FDT_HI] ; la ligne pointillée est la marge nulle.
    s.fdt_runs : liste de (label_run, banc, {commande: [marges]}) ; chaque point = une mesure.
    """
    ss = [s for s in samples if s.fdt_runs]
    cols, rows = _grid(len(ss))
    fig, axes = plt.subplots(rows, cols, figsize=(6.2 * cols, 3.0 * rows + 0.7), dpi=170, squeeze=False,
                             sharey=True)
    for i, s in enumerate(ss):
        ax = axes[i // cols][i % cols]
        ax.axhspan(FDT_LO, FDT_HI, color='#E8F6F2', zorder=0)
        ax.axhline(0, color='#888899', lw=0.8, ls='--')
        for ci, c in enumerate(FDT_CMDS):
            # FIME et Keolabs sont décalés de part et d'autre de la graduation (-0.17 / +0.17) pour
            # ne pas se superposer. Les mesures d'une même commande sont aussi étalées horizontalement
            # (jitter) : écart = min(0.2/n, 0.03), centré sur 0 (k - (n-1)/2).
            for bench, off, mk, col in (('FIME', -0.17, 'o', '#242A75'), ('Keolabs', 0.17, 'D', '#0E9FC0')):
                vals = [m for lab, b, d in s.fdt_runs if b == bench for m in d.get(c, [])]
                if not vals:
                    continue
                n = len(vals)
                xs = [ci + off + (k - (n - 1) / 2) * min(0.2 / max(n, 1), 0.03) for k in range(n)]
                ax.scatter(xs, vals, s=22, marker=mk, color=col, alpha=0.85, edgecolor='white', linewidth=0.5,
                           zorder=3)
        ax.set_xticks(range(len(FDT_CMDS)))
        ax.set_xticklabels([FDT_LABELS[c] for c in FDT_CMDS], fontsize=9)
        ax.set_xlim(-0.6, len(FDT_CMDS) - 0.4)
        ax.set_ylim(FDT_LO - 0.6, FDT_HI + 0.6)
        ax.set_title(s.name, loc='left', fontsize=12, fontweight='bold', color='#222233')
        ax.grid(axis='x', visible=False)
        if i % cols == 0:
            ax.set_ylabel('FDT − FDTnominale (1/fc)')
    for j in range(len(ss), rows * cols):
        axes[j // cols][j % cols].axis('off')
    leg = [Line2D([], [], marker='o', ls='', color='#242A75', label='FIME (toutes mesures)'),
           Line2D([], [], marker='D', ls='', color='#0E9FC0', label='Keolabs (toutes mesures)'),
           plt.Rectangle((0, 0), 1, 1, color='#E8F6F2', label='Plage acceptée [%g ; +%g] /fc' % (FDT_LO, FDT_HI))]
    fig.legend(handles=leg, loc='lower center', ncol=3, fontsize=10)
    fig.tight_layout(rect=(0, 0.07, 1, 1))
    fig.savefig(path)
    plt.close(fig)


def single_bench(x, mode='worst'):
    """Resume d'un sample teste sur un seul banc (pas de correlation possible).

    x : objet sample ; mode : mode d'agregation des runs ('worst' ou autre, voir analysis._agg).
    Retour : dict avec bench ('FIME' ou 'Keolabs'), n (points agreges), n_pass, n_fail, vpp (Vpp min LMA
    la plus basse, ou None), fdt (couple (min, max) des marges, ou None), fdt_ok (True si toutes les
    marges sont dans [FDT_LO ; FDT_HI]).
    Pieges : fdt_ok vaut True si la liste est vide (all() sur liste vide) ; tester fdt is None en amont.
    Si le sample a des runs FIME, le banc est FIME ; sinon Keolabs (reps = x.fime or x.keo).
    """
    reps = x.fime or x.keo
    pts = {k for r in reps for k, v in r.verdicts.items() if k[0] not in EXCLUDED_TESTS and v}
    agg = [_agg([r.verdicts.get(k) for r in reps], mode) for k in pts]
    vpp = [v for runs in x.lma_runs.values() for v in runs.values()]
    fdt = [m for _, _, d in x.fdt_runs for ms in d.values() for m in ms]
    return dict(bench='FIME' if x.fime else 'Keolabs', n=len(agg), n_pass=agg.count('PASS'),
                n_fail=agg.count('FAIL'), vpp=min(vpp) if vpp else None,
                fdt=(min(fdt), max(fdt)) if fdt else None, fdt_ok=all(FDT_LO <= m <= FDT_HI for m in fdt))


# =========================================================================== slides
class Builder:
    """Aide a la construction des slides du rapport de correlation (titre, pied de page, numero).

    Attributs : prs (présentation pptx_writer), n (compteur de slides, affiché en pastille bleue),
    tmp (dossier temporaire où sont écrits les PNG des graphes). Le dossier tmp n'est PAS supprimé
    après la sauvegarde : les PNG restent sur le disque (fuite à nettoyer si nécessaire).
    """
    def __init__(self, title, subtitle, footer):
        # Ordre d'appel important : Presentation() est créée avant tout ajout de slide.
        self.prs = Presentation(title)
        self.title, self.subtitle, self.footer = title, subtitle, footer
        self.tmp = tempfile.mkdtemp(prefix='corr_emvco_')
        self.n = 0

    def img(self, name):
        """Chemin d'une image temporaire de graphe."""
        return os.path.join(self.tmp, name)

    def slide(self, title):
        """Nouvelle slide au gabarit du rapport de correlation, avec titre.

        Gabarit : 4 petits carrés dégradés en haut à gauche, titre (26 pt) dans une zone de 0,75 pouce,
        filet gris, pied de page (libellé fixe à gauche, footer centré, pastille avec le numéro à droite).
        Coordonnées en pouces ; SW / SH = largeur / hauteur de la slide (pptx_writer).
        Retourne l'objet slide pour y ajouter le contenu.
        """
        s = self.prs.add_slide()
        self.n += 1                # numéro affiché dans la pastille : incrémenté à chaque slide
        for k, c in enumerate(('12B5D6', '7FD3E6', 'B4B2D8', 'D6D5EA')):
            s.rect(0.55 + 0.16 * k, 0.12, 0.1, 0.06, c)
        s.text(0.55, 0.3, SW - 1.1, 0.75, title, size=26, bold=True, color=NAVY, anchor='ctr')
        s.line(0, SH - 0.62, SW, SH - 0.62, 'E0E0E8')
        s.text(0.4, SH - 0.55, 3.5, 0.45, 'Corrélation FIME / Keolabs', size=10, bold=True, color=NAVY,
               anchor='ctr')
        if self.footer:
            s.text(3.9, SH - 0.55, SW - 5.4, 0.45, self.footer, size=9, color=GREY, align='ctr', anchor='ctr')
        s.rect(SW - 1.1, SH - 0.62, 1.1, 0.62, NAVY, str(self.n), size=12, bold=False)
        return s

    def save(self, path):
        """Ecrit le PowerPoint."""
        self.prs.save(path)


def build_report(samples, out_path, title='Corrélation FIME / Keolabs', subtitle='', footer='',
                 mode='worst', progress=None, parts=('compare', 'correlation')):
    """Construit le rapport de correlation (.pptx) et renvoie son chemin.

    samples   : liste d'objets sample (analysis.py) ; chacun a .fime / .keo (runs par banc), .name, .desc,
                .n_same / .n_common, .diffs, .lma_*, .fdt_*, .per_test, .only_fime / .only_keo, .intra.
    out_path  : fichier .pptx de sortie.
    title, subtitle, footer : textes du titre, du sous-titre (défaut : nombre de samples) et du pied.
    mode      : mode d'agrégation des verdicts entre runs (transmis à compare_samples / _agg).
    progress  : callable(msg) optionnel pour afficher l'avancement dans l'interface.
    parts     : ('compare', 'correlation') par défaut ; retirer une partie la désactive.
    La partie 'compare' n'a lieu qu'avec au moins 2 samples ; la partie 'correlation' ne concerne que les
    samples présents sur les DEUX bancs (paired). Les autres samples sont résumés via single_bench.
    """
    from compare import compare_samples          # import tardif (report_compare importe report)
    from report_compare import add_comparison, divider

    def step(msg):
        """Transmet un message de progression a l'interface."""
        if progress:
            progress(msg)

    B = Builder(title, subtitle, footer)
    do_cmp = 'compare' in parts and len(samples) >= 2
    paired = [x for x in samples if x.fime and x.keo]     # samples testes sur les deux bancs
    do_corr = 'correlation' in parts and bool(paired)
    C = compare_samples(samples, mode) if do_cmp else None   # None si pas de comparaison demandee
    date = datetime.date.today().strftime('%d/%m/%Y')

    # ---------------------------------------------------------------- 1. titre
    # Slide de titre : fond plein NAVY, et non le gabarit Builder.slide (pas de pied de page).
    s = B.prs.add_slide()
    B.n += 1
    s.rect(0, 0, SW, SH, NAVY)
    for k, c in enumerate(('12B5D6', '7FD3E6', 'B4B2D8', 'D6D5EA')):
        s.rect(0.8 + 0.3 * k, 1.6, 0.2, 0.12, c)
    s.text(0.8, 2.0, SW - 1.6, 1.4, title, size=40, bold=True, color='FFFFFF', anchor='b')
    sub = subtitle or ('Campagne EMVCo PICC analogique Type A – %d sample%s' % (len(samples),
                                                                               's' if len(samples) > 1 else ''))
    s.text(0.8, 3.5, SW - 1.6, 1.0, [sub, date], size=18, color='D6D5EA')
    s.text(0.8, SH - 1.0, SW - 1.6, 0.5, ' | '.join('%s : %s' % (x.name, x.desc) if x.desc else x.name
                                                   for x in samples), size=11, color='B4B2D8')

    # ---------------------------------------------------------------- 2. essentiel
    # Synthèse en 3 blocs colorés (verdicts, LMA, timings) + entre samples + points d'attention.
    # Couleur d'un bloc : TEAL = OK, ORANGE = à regarder ; les seuils sont codés en dur ci-dessous.
    step('Synthèse...')
    s = B.slide("L'essentiel en 30 secondes")
    tot_c = sum(x.n_common for x in paired)     # total des points comparés (tous samples corrélés)
    tot_s = sum(x.n_same for x in paired)       # total des points à verdict identique
    v_txt = '%s.' % ', '.join('%s : %d/%d identiques' % (x.name, x.n_same, x.n_common) for x in paired)
    diff_tests = sorted({d[0] for x in paired for d in x.diffs}, key=test_key)   # d = (test, pos, ...)
    if diff_tests:
        v_txt += ' Écarts sur : %s.' % ', '.join(diff_tests)
    else:
        v_txt += ' Aucun écart de verdict.'
    # LMA : seuls les samples ayant une moyenne d'écart relatif sont pris en compte.
    lm = [x for x in samples if x.lma_mean_rel is not None]
    if lm:
        l_txt = 'Écart moyen Keolabs vs FIME sur Vpp min : ' + ', '.join(
            '%s %s' % (x.name, _fmt(x.lma_mean_rel, 1, ' %')) for x in lm) + '.'
        # o[0] = nom/identifiant de la position ou du run atypique (format défini dans analysis.py).
        outl = ['%s (%s)' % (o[0], x.name) for x in lm for o in x.lma_outliers]
        if outl:
            l_txt += ' Run(s) atypique(s) : %s – vérifier le positionnement de la carte.' % ', '.join(outl)
    else:
        l_txt = 'Pas de données CA131 exploitables sur les deux bancs.'
    # FDT : fd = samples ayant une marge calculée. mx (écart max des moyennes) n'est défini que si fd
    # est non vide ; il est réutilisé plus bas dans la couleur du bloc, protégé par 'fd and ...'.
    fd = [x for x in samples if x.fdt_max_delta is not None]
    if fd:
        mx = max(x.fdt_max_delta for x in fd)
        allok = all(x.fdt_all_ok for x in fd)
        f_txt = ('Même FDT sur les deux bancs, à moins de %s /fc près (écart max des moyennes). ' % _fmt(mx, 2)
                 + ('Toutes les mesures sont dans la plage acceptée.' if allok
                    else 'ATTENTION : au moins une mesure hors plage.'))
    else:
        f_txt = 'Pas de données CA144 exploitables sur les deux bancs.'
    # Bloc 'Entre samples' (si comparaison) : pour chaque banc, liste des samples en FAIL ; puis CAB111 en z=0
    # (c[2] = verdict agrégé de la cellule vcell). cab_stats[(i, banc, '000', 'r')][0] = valeur R (corrélation).
    items = []
    if C is not None:
        bits = []
        for b in C.benches:
            fails = sorted({C.samples[i].name for (t, i, bb), c in C.vcell.items() if bb == b and c[2] == 'FAIL'})
            bits.append('%s : %s' % (b, ('FAIL sur ' + ', '.join(fails)) if fails else 'tous PASS'))
        # Choix du banc pour la clé de cab_stats : FIME si la clé (i, 'FIME', '000', 'r') existe, sinon Keolabs.
        # Hypothèse : cab_stats n'utilise que les libellés 'FIME' et 'Keolabs' (cohérent avec C.benches).
        # La condition 'any(...)' ne garde que les samples ayant une entrée CAB111 z=0.
        r0 = ['%s R=%.2f' % (C.samples[i].name, C.cab_stats[(i, 'FIME' if (i, 'FIME', '000', 'r') in C.cab_stats
                                                                  else 'Keolabs', '000', 'r')][0])
              for i in range(len(C.samples)) if any((i, b, '000', 'r') in C.cab_stats for b in C.benches)]
        c_txt = '. '.join(bits) + '.' + ((' CAB111 (z=0) : ' + ', '.join(r0) + '.') if r0 else '')
        anyfail = any(c[2] == 'FAIL' for c in C.vcell.values())
        items.append(('Entre samples', c_txt, ORANGE if anyfail else TEAL))
    if not do_corr:
        # Sans corrélation, les compteurs de points identiques ne sont pas pertinents : on les annule
        # pour que le bloc 'Verdicts' ne soit pas coloré à tort.
        tot_s = tot_c = 0
    items += [('Verdicts', v_txt, TEAL if tot_s == tot_c else ORANGE),
             # LMA OK si écart moyen <= 10 % et aucun run atypique (all() vrai si aucun sample : TEAL).
             ('LMA (CA131)', l_txt, TEAL if all((x.lma_mean_rel or 0) <= 10 and not x.lma_outliers for x in lm)
              else ORANGE),
             # Timings OK si toutes les mesures sont dans la plage et écart max des moyennes <= 1 /fc.
             ('Timings (CA144)', f_txt, TEAL if fd and all(x.fdt_all_ok for x in fd) and mx <= 1 else ORANGE)]
    # Points d'attention : samples corrélés avec statut 'warn' + samples mono-banc avec au moins un FAIL.
    warn = [x.name for x in paired if sample_status(x) == 'warn']
    warn += [x.name for x in samples if x not in paired and single_bench(x, mode)['n_fail']]
    if warn:
        a_txt = 'À regarder : ' + ', '.join(warn) + '.'
    elif do_corr:
        a_txt = 'Aucun point d\'attention : les bancs sont corrélés sur tous les samples comparés.'
    else:
        a_txt = 'Aucun FAIL sur les samples testés.'
    if len(paired) < len(samples):
        a_txt += ' Testé(s) sur un seul banc, sans corrélation FIME / Keolabs : %s.' % ', '.join(
            x.name for x in samples if x not in paired)
    items.append(('Points d\'attention', a_txt, ORANGE if warn else TEAL))
    if not do_corr:
        items = items[:1] + items[-1:]
    # Mise en page : étiquette colorée à gauche (2,8 pouces), texte à droite. Pas de 4 blocs ou moins :
    # hauteur et pas vertical plus grands ; au-delà, blocs plus serrés et police réduite (12 pt).
    y = 1.3
    hh, gap = (0.85, 1.03) if len(items) > 4 else (0.95, 1.2)
    for lab, txt, col in items:
        s.rect(0.6, y, 2.8, hh, col, lab, size=15)
        s.text(3.65, y, SW - 4.3, hh, txt, size=12 if len(items) > 4 else 13, anchor='ctr', autofit=True)
        y += gap

    # ---------------------------------------------------------------- 3. vue samples
    # Tableau récapitulatif : une ligne par sample. Pour un sample mono-banc, les colonnes de
    # corrélation sont remplacées par '<banc> seul' et le statut est PASS/FAIL (pas de 'OK' de corrélation).
    # fills / colors indexés (ligne, colonne) : la colonne 7 (Statut) est colorée dans la boucle.
    rows = [['Sample', 'Description', 'Runs FIME', 'Runs Keolabs', 'Verdicts identiques', 'Écart LMA moy.',
             'Écart FDT max', 'Statut']]
    fills, colors = {}, {}
    for i, x in enumerate(samples, 1):     # i = numéro de ligne dans le tableau (l'en-tête est la ligne 0)
        if x in paired:
            ok = sample_status(x) == 'ok'
            rows.append([x.name, x.desc or '-', str(len(x.fime)), str(len(x.keo)),
                         '%d / %d' % (x.n_same, x.n_common), _fmt(x.lma_mean_rel, 1, ' %'),
                         _fmt(x.fdt_max_delta, 2, ' /fc'), 'OK' if ok else 'À vérifier'])
        else:
            sb = single_bench(x, mode)
            ok = not sb['n_fail']
            rows.append([x.name, x.desc or '-', str(len(x.fime)), str(len(x.keo)),
                         '%s seul' % sb['bench'], '-', '-', 'PASS' if ok else 'FAIL'])
        fills[(i, 7)] = TEAL if ok else ORANGE
        colors[(i, 7)] = 'FFFFFF'
    s = B.slide('Vue d\'ensemble des samples')
    s.table(0.6, 1.4, [1.4, 3.0, 1.05, 1.25, 1.75, 1.45, 1.4, 1.15], rows, row_h=0.45, size=12,
            cell_fills=fills, cell_colors=colors)
    s.text(0.6, 1.5 + 0.45 * len(rows) + 0.2, SW - 1.2, 0.9,
           ['Mode de comparaison des verdicts : ' + VERDICT_MODES[mode] + '. Les points CA151 '
            '(pré-vérification) ne sont pas comparés.',
            'Écart LMA = moyenne sur les positions de |Vpp min Keolabs − Vpp min FIME| / FIME (moyenne des runs).'],
           size=10, color=GREY)

    # ---------------------------------------------------------------- partie 1 : comparaison des samples
    # Slides de comparaison entre samples : code dans report_compare.py (C = résultat de compare_samples).
    if C is not None:
        add_comparison(B, C, step)

    # ---------------------------------------------------------------- partie 2 : correlation FIME / Keolabs
    # Séparateur (divider) seulement si la partie 1 existe, pour numéroter les parties 1 puis 2.
    # _correlation_slides reçoit les samples appariés et les totaux calculés plus haut.
    if do_corr:
        if C is not None:
            divider(B, 2, 'Corrélation FIME / Keolabs', 'Pour chaque sample : les deux bancs donnent-ils les mêmes '
                                                        'résultats ? Verdicts, LMA (CA131), FDT (CA144).')
        _correlation_slides(B, paired, tot_s, tot_c, diff_tests, step)

    _final_slides(B, samples, paired, mode)
    step('Écriture du PowerPoint...')
    B.save(out_path)
    return out_path


def _correlation_slides(B, samples, tot_s, tot_c, diff_tests, step):
    """Partie 2 : slides de correlation FIME / Keolabs (verdicts, ecarts, LMA, FDT).

    samples : samples appariés (présents sur les deux bancs) ; tot_s / tot_c : points identiques / comparés
    au total ; diff_tests : tests ayant au moins un écart. Ajoute, dans l'ordre : verdicts (graphe +
    liste d'écarts), verdicts par test (tableau), détail des écarts (paginé 14 par slide), LMA
    (vue d'ensemble, écart par position, tableau par sample), FDT (graphe, tableau), points non comparables.
    """
    # ---------------------------------------------------------------- 4. verdicts
    step('Graphe verdicts...')
    chart_verdicts(samples, B.img('verdicts.png'))
    s = B.slide('Verdicts : ' + ('les deux bancs donnent les mêmes résultats' if tot_s == tot_c
                                  else '%d/%d points identiques' % (tot_s, tot_c)))
    s.image(B.img('verdicts.png'), 0.5, 1.3, w=8.8, h=5.4)
    # Colonne de droite : 6 écarts max par sample, puis un compteur. x.diffs = tuples
    # (test, position, verdicts FIME par run, verdicts Keolabs par run, verdict FIME retenu,
    #  verdict Keolabs retenu, identique ?) ; ici seuls t, p, af, ak sont utilisés.
    paras = [[('Points qui apportent un écart :', {'bold': True, 'size': 15})]]
    if not diff_tests:
        paras.append({'runs': [('Aucun.', {})], 'space': 6})
    for x in samples:
        for t, p, fr, kr, af, ak, same in x.diffs[:6]:
            paras.append({'runs': [('%s – %s %s : ' % (x.name, t, pos_label(p)), {'bold': True}),
                                   ('FIME %s / Keolabs %s' % (af, ak), {})], 'bullet': True, 'space': 4})
        if len(x.diffs) > 6:
            paras.append({'runs': [('%s : +%d autres (voir détail)' % (x.name, len(x.diffs) - 6), {'italic': True})],
                          'bullet': True, 'space': 4})
    s.text(9.4, 1.5, 3.6, 5.2, paras, size=12, autofit=True)

    # ---------------------------------------------------------------- 5. verdicts par test
    # x.per_test[t] = (n points comparés, n points identiques) pour ce test. Cellule rouge si ok < n.
    tests = sorted({t for x in samples for t in x.per_test}, key=test_key)
    rows = [['Test', 'Description'] + [x.name for x in samples]]
    fills, colors = {}, {}
    for i, t in enumerate(tests, 1):
        r = [t, TEST_NAMES.get(t, '')]
        for j, x in enumerate(samples):
            if t in x.per_test:
                n, ok = x.per_test[t]
                # Couleur des cellules : fills[(ligne, colonne)] ; colonne = 2 + j (après Test, Description).
                r.append('%d / %d' % (ok, n))
                if ok < n:
                    fills[(i, 2 + j)] = 'FBD5D9'
                    colors[(i, 2 + j)] = 'A01020'
            else:
                r.append('-')
        rows.append(r)
    rows.append(['Total', ''] + ['%d / %d' % (x.n_same, x.n_common) for x in samples])
    bold = {(len(rows) - 1, c) for c in range(len(rows[0]))}
    s = B.slide('Verdicts identiques par test (points identiques / points comparés)')
    # Largeurs de colonnes en pouces : les colonnes samples se partagent l'espace restant (plafonné à 1,9).
    # Hauteur de ligne réduite (taille 9) si le tableau est long, pour tenir sur la slide.
    cw = [1.2, 2.9] + [min(1.9, (SW - 1.2 - 4.1) / max(len(samples), 1))] * len(samples)
    rh = min(0.3, 5.5 / len(rows))
    s.table(0.6, 1.3, cw, rows, row_h=rh, size=10 if rh >= 0.28 else 9, cell_fills=fills, cell_colors=colors,
            bold_cells=bold)

    # ---------------------------------------------------------------- 6. detail ecarts
    # Une ligne par écart. Colonnes 5 et 6 = verdicts retenus ; coloration si différent de 'PASS'
    # (y compris 'FAIL', 'INC', etc. : le test est ici 'PASS' ou non, pas 'identique').
    det = []
    for x in samples:
        for t, p, fr, kr, af, ak, same in x.diffs:
            det.append([x.name, t, pos_label(p), ' / '.join(v or '-' for v in fr), ' / '.join(v or '-' for v in kr),
                        af or '-', ak or '-'])
    if det:
        per = 14     # lignes par slide ; le titre reçoit '(k/N)' si la liste dépasse une page
        for k in range(0, len(det), per):
            chunk = det[k:k + per]
            rows = [['Sample', 'Test', 'Position', 'FIME (par run)', 'Keolabs (par run)', 'FIME retenu',
                     'Keolabs retenu']] + chunk
            fills, colors = {}, {}
            for i, r in enumerate(rows[1:], 1):
                for c in (5, 6):
                    if r[c] != 'PASS':
                        fills[(i, c)] = 'FBD5D9'
                        colors[(i, c)] = 'A01020'
            s = B.slide('Détail des écarts de verdict' + (' (%d/%d)' % (k // per + 1, math.ceil(len(det) / per))
                                                          if len(det) > per else ''))
            s.table(0.6, 1.3, [1.4, 1.1, 1.2, 2.6, 2.6, 1.6, 1.6], rows, row_h=0.34, size=10,
                    cell_fills=fills, cell_colors=colors)

    # ---------------------------------------------------------------- 7. LMA
    # Trois parties : graphe Vpp min par position (tous runs), graphe d'écart Keolabs-FIME (%), puis
    # un tableau par sample (position x run) avec les moyennes et l'écart Δ (%).
    # Un tableau colore en jaune les écarts > 10 % et en rouge les Vpp sous la limite.
    if any(x.lma_runs for x in samples):
        step('Graphes LMA...')
        chart_lma(samples, B.img('lma.png'))
        s = B.slide('CA131 – modulation de charge (LMA) : vue d\'ensemble')
        s.image(B.img('lma.png'), 0.5, 1.15, w=SW - 1.0, h=SH - 1.95)

        chart_lma_delta(samples, B.img('lma_delta.png'))
        s = B.slide('CA131 – écart Keolabs / FIME par position')
        s.image(B.img('lma_delta.png'), 0.5, 1.2, w=SW - 1.0, h=3.9)
        paras = []
        # Texte de synthèse LMA par sample. Tuples de lma_worst : w[0] = position, w[4] = écart % signé.
        # lma_min_margin : (marge mV, run, position) ; lma_outliers : (run, écart %).
        for x in samples:
            if x.lma_worst:
                w = x.lma_worst
                txt = ('écart moyen %s (%s), max %s à %s' % (_fmt(x.lma_mean_rel, 1, ' %'), _fmt(x.lma_mean_abs, 2, ' mV'),
                                                             _sfmt(w[4], 1, ' %'), pos_label(w[0])))
                if x.lma_min_margin:
                    mm = x.lma_min_margin
                    txt += ' – marge mini vs limite : %s (%s, %s)' % (_fmt(mm[0], 2, ' mV'), mm[1], pos_label(mm[2]))
                if x.lma_outliers:
                    txt += ' – run atypique : ' + ', '.join('%s (%.0f %% d\'écart)' % (o[0], o[1])
                                                            for o in x.lma_outliers)
                paras.append({'runs': [(x.name + ' : ', {'bold': True}), (txt, {})], 'bullet': True, 'space': 4})
        s.text(0.6, 5.2, SW - 1.2, 1.6, paras, size=12, autofit=True)

        for x in samples:
            if not x.lma_runs:
                continue
            labs = list(x.lma_runs)          # colonnes = runs (FIME R1, Keolabs R1...) dans l'ordre d'analyse
            rows = [['Position', 'Limite'] + labs + ['Moy. FIME', 'Moy. Keolabs', 'Δ (%)']]
            fills, colors = {}, {}
            stats = {st[0]: st for st in x.lma_stats}   # accès par position aux tuples de lma_stats
            # Tuples lma_stats : st[1] moyenne FIME, st[2] moyenne Keolabs, st[4] écart relatif %.
            for i, p in enumerate(x.lma_pos, 1):
                st = stats[p]
                r = [pos_label(p), _fmt(x.lma_lim.get(p), 1)] + [_fmt(x.lma_runs[l].get(p), 2) for l in labs] + \
                    [_fmt(st[1], 2), _fmt(st[2], 2), _sfmt(st[4], 1)]
                rows.append(r)
                if st[4] is not None and abs(st[4]) > 10:
                    fills[(i, len(r) - 1)] = 'FFE8B8'
                for j, l in enumerate(labs):
                    v = x.lma_runs[l].get(p)
                    if v is not None and p in x.lma_lim and v < x.lma_lim[p]:
                        fills[(i, 2 + j)] = 'FBD5D9'
                        colors[(i, 2 + j)] = 'A01020'
            s = B.slide('CA131 – %s : Vpp min par position (mV)' % x.name)
            ncol = len(rows[0])
            cw = [1.2, 0.9] + [min(1.25, (SW - 1.2 - 2.1 - 3.6) / max(len(labs), 1))] * len(labs) + [1.2, 1.3, 1.1]
            rh = min(0.3, 5.6 / len(rows))
            s.table(0.6, 1.25, cw, rows, row_h=rh, size=9 if ncol > 9 else 10, cell_fills=fills, cell_colors=colors)

    # ---------------------------------------------------------------- 8. FDT (CA144)
    # FDT = Frame Delay Time, délai entre la fin de la requête du lecteur et le début de la réponse de la
    # carte, mesuré en 1/fc (1 période de porteuse à 13,56 MHz, soit ~73,8 ns). La FDT nominale dépend
    # de n (nombre de trames précédentes) et du dernier bit de la trame ; on compare donc des MARGES
    # (mesure - nominale), pas des valeurs absolues. Tolérance / plage acceptée : FDT_LO .. FDT_HI.
    if any(x.fdt_runs for x in samples):
        step('Graphes FDT...')
        chart_fdt(samples, B.img('fdt.png'))
        s = B.slide('CA144 – timings FDT : marge par rapport à la FDT nominale')
        s.image(B.img('fdt.png'), 0.5, 1.15, w=SW - 1.0, h=SH - 2.35)
        s.text(0.6, SH - 1.2, SW - 1.2, 0.55,
               'FDT nominale = n×128 + 84 (dernier bit 1) ou n×128 + 20 (dernier bit 0), en 1/fc ; n déduit de la '
               'mesure. On compare donc des marges : n varie d\'un run à l\'autre (SWTX, I-Block).',
               size=10, color=GREY)

        # Tableau : une ligne par (sample, commande) ; x.fdt_stats = tuples (commande, stats FIME, stats
        # Keolabs, Δ moyen, ok). stats = (moyenne, min, max, n) ou None. Ligne ignorée si aucun banc.
        rows = [['Sample', 'Commande', 'FIME moy. (min…max)', 'n FIME', 'Keolabs moy. (min…max)', 'n Keolabs',
                 'Δ moy. (/fc)', 'Dans la plage']]
        fills, colors = {}, {}
        for x in samples:
            for c, f, k, d, ok in x.fdt_stats:
                if not f and not k:
                    continue
                i = len(rows)          # indice de la nouvelle ligne (rows déjà rempli, en-tête compris)
                rows.append([x.name, FDT_LABELS[c],
                             '%s (%s…%s)' % (_sfmt(f[0]), _sfmt(f[1]), _sfmt(f[2])) if f else '-',
                             str(f[3]) if f else '0',
                             '%s (%s…%s)' % (_sfmt(k[0]), _sfmt(k[1]), _sfmt(k[2])) if k else '-',
                             str(k[3]) if k else '0', _sfmt(d), 'Oui' if ok else 'NON'])
                if d is not None and abs(d) > 1:
                    fills[(i, 6)] = 'FFE8B8'
                if not ok:
                    fills[(i, 7)] = 'FBD5D9'
                    colors[(i, 7)] = 'A01020'
        # Pagination de 16 lignes. fills/colors sont indexés par la ligne de 'rows' (en-tête = 0) ; pour
        # chaque page on renumérote : la ligne r de rows devient r - k dans chunk (r - k = 1 pour la
        # première ligne de données de la page, puisque chunk garde l'en-tête en 0).
        per = 16
        body = rows[1:]
        for k in range(0, len(body), per):
            chunk = [rows[0]] + body[k:k + per]
            f2 = {(r - k, c): v for (r, c), v in fills.items() if k < r <= k + per}
            c2 = {(r - k, c): v for (r, c), v in colors.items() if k < r <= k + per}
            s = B.slide('CA144 – synthèse des marges FDT (1/fc)' + (' (%d)' % (k // per + 1) if len(body) > per else ''))
            s.table(0.6, 1.25, [1.4, 1.4, 2.4, 0.9, 2.4, 1.1, 1.3, 1.2], chunk, row_h=min(0.32, 5.6 / len(chunk)),
                    size=10, cell_fills=f2, cell_colors=c2)

    # ---------------------------------------------------------------- 9. points non comparables
    # only_fime / only_keo : clés (test, position) testées sur un seul banc, donc non comparables.
    only = []
    for x in samples:
        if x.only_fime:
            only.append((x.name, 'FIME seul', ', '.join('%s.%s' % k for k in x.only_fime)))
        if x.only_keo:
            only.append((x.name, 'Keolabs seul', ', '.join('%s.%s' % k for k in x.only_keo)))
    if only:
        s = B.slide('Points testés sur un seul banc (non comparés)')
        paras = []
        for name, b, txt in only:
            paras.append({'runs': [('%s – %s : ' % (name, b), {'bold': True}), (txt, {})], 'bullet': True,
                          'space': 6})
        s.text(0.6, 1.3, SW - 1.2, 5.4, paras, size=12, autofit=True)


def _final_slides(B, samples, paired, mode):
    """Slides finales : conclusion par sample et annexe des fichiers analyses.

    Appelée en fin de build_report. 'paired' = samples présents sur les deux bancs ; les autres sont
    décrits via single_bench. La conclusion utilise sample_status (ok / warn) pour choisir
    '-> corrélé' ou '-> à analyser' (couleur TEAL ou orange).
    """
    # ---------------------------------------------------------------- 10. conclusion
    s = B.slide('Conclusion')
    paras = []
    for x in samples:
        if x not in paired:
            sb = single_bench(x, mode)
            bits = ['%s seul' % sb['bench'], '%d/%d points PASS' % (sb['n_pass'], sb['n'])]
            if sb['n_fail']:
                bits.append('%d FAIL' % sb['n_fail'])
            if sb['vpp'] is not None:
                bits.append('Vpp min LMA %s' % _fmt(sb['vpp'], 1, ' mV'))
            if sb['fdt']:
                bits.append('marge FDT [%+.2f ; %+.2f] /fc%s' % (sb['fdt'][0], sb['fdt'][1],
                                                                 '' if sb['fdt_ok'] else ' (hors plage !)'))
            ok = not sb['n_fail'] and sb['fdt_ok']
            paras.append({'runs': [(x.name + ' : ', {'bold': True}), (', '.join(bits) + '. ', {}),
                                   ('→ conforme' if ok else '→ à analyser',
                                    {'bold': True, 'color': TEAL if ok else 'C77700'})],
                          'bullet': True, 'space': 10})
            continue
        bits = ['verdicts %d/%d identiques' % (x.n_same, x.n_common)]
        if x.lma_mean_rel is not None:
            bits.append('LMA écart moyen %s' % _fmt(x.lma_mean_rel, 1, ' %'))
        if x.fdt_max_delta is not None:
            bits.append('FDT Δ max %s /fc%s' % (_fmt(x.fdt_max_delta, 2), '' if x.fdt_all_ok else ' (hors plage !)'))
        st = sample_status(x)
        paras.append({'runs': [(x.name + ' : ', {'bold': True}), (', '.join(bits) + '. ', {}),
                               ('→ corrélé' if st == 'ok' else '→ à analyser',
                                {'bold': True, 'color': TEAL if st == 'ok' else 'C77700'})],
                      'bullet': True, 'space': 10})
    intra = [(x.name, b, t, p, vv) for x in samples for (b, t, p, vv) in x.intra]
    if intra:
        paras.append({'runs': [('Non-répétabilité intra-banc : ', {'bold': True}),
                               (', '.join('%s %s %s.%s (%s)' % (n, b, t, p, '/'.join(v or '-' for v in vv))
                                          for n, b, t, p, vv in intra[:8]) + ('…' if len(intra) > 8 else ''), {})],
                      'bullet': True, 'space': 14})
    s.text(0.6, 1.4, SW - 1.2, 5.2, paras, size=15, autofit=True)

    # ---------------------------------------------------------------- 11. annexe fichiers
    # Une ligne par fichier de rapport (run) : libellé de run, banc, nom de fichier tronqué à 70 car.,
    # nombre de points de verdict / mesures LMA / mesures FDT extraits du fichier.
    rows = [['Sample', 'Run', 'Banc', 'Fichier', 'Points', 'LMA', 'FDT']]
    for x in samples:
        for lab, r in list(zip(x.fime_labels, x.fime)) + list(zip(x.keo_labels, x.keo)):
            nm = r.name if len(r.name) < 70 else r.name[:67] + '...'
            rows.append([x.name, lab, r.bench, nm, str(len(r.verdicts)), str(len(r.lma)), str(len(r.fdt))])
    per = 16
    for k in range(1, len(rows), per):
        s = B.slide('Annexe – rapports analysés')
        chunk = [rows[0]] + rows[k:k + per]
        s.table(0.6, 1.25, [1.3, 1.3, 1.1, 6.3, 0.8, 0.7, 0.7], chunk, row_h=min(0.3, 5.6 / len(chunk)), size=9,
                align=['l', 'l', 'l', 'l', 'ctr', 'ctr', 'ctr'])
