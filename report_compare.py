"""Partie 'Comparaison des samples' du PowerPoint : graphes superposant les samples
(PASS/FAIL, CAB111, LMA CA131, FDT CA144) + synthese, avec un encadre 'A retenir' auto-genere.

Role dans la chaine : ce module ne lit aucun rapport. Il recoit un objet C (calculs de
compare.py : samples, verdicts, cab, lma, fdt, ... ) et un Builder B (pptx_writer / report.py)
et produit, pour la PARTIE 1 du PowerPoint :
  - une slide de separation, une slide de synthese (tableau indicateur x sample) ;
  - pour chaque indicateur, une slide avec une image matplotlib (PNG) et un encadre 'A retenir'
    genere a partir des donnees (fonctions _*_points).
Point d'entree : add_comparison(B, C, step).
Les graphes sont enregistres en PNG puis inseres dans le .pptx (pas de graphique natif).
"""
import matplotlib.pyplot as plt
from matplotlib.lines import Line2D
from matplotlib.patches import Patch, Rectangle

from analysis import FDT_HI, FDT_LO, FDT_LABELS, pos_label
from compare import CAB_POS
from parsers import FDT_CMDS
from pptx_writer import SH, SW
from report import GREY, NAVY, ORANGE, TEAL, TEST_NAMES, _fmt

# Memes couleurs que les pastilles de l'interface (un couleur par sample, cyclique).
SAMPLE_COLS = ['#3B45C4', '#0B8FAA', '#16935F', '#C27A0E', '#9B3FB8', '#D0404E', '#4A6FA5', '#6F8A10']
# Style par banc : FIME = trait plein / rond, Keolabs = pointille / losange (distingue les bancs
# sur un meme graphe, la couleur identifiant deja le sample).
BENCH_STYLE = {'FIME': dict(ls='-', marker='o'), 'Keolabs': dict(ls='--', marker='D')}
Z_LABELS = ['z = 0 cm', 'z = 1 cm', 'z = 2 cm']   # libelles des 3 hauteurs CAB111


def scol(i):
    """Couleur du sample d'index i.

    Parametre : i, index du sample (0 = premier sample).
    Retour : code couleur hexadecimal '#RRGGBB'. Revient au debut apres 8 samples.
    """
    return SAMPLE_COLS[i % len(SAMPLE_COLS)]


def _short_pos(p):
    """Convertit une position '013' en libelle d'axe '0.1.3'.

    Parametre : p, position sur 3 chiffres (z, r, phi).
    Retour : str.
    """
    return '%s.%s.%s' % (p[0], p[1], p[2])


# Libelles des graphes selon la langue : 'fr' = rapport de correlation, 'en' = rapport
# d'evaluation produit (report_eval). Les cles sont les memes dans les deux langues.
TXT = {
    'fr': {'bench': 'Bench ', 'lim': 'Min limit (FIME report)', 'band': 'min…max of runs', 'pos': 'Position (z, r, φ)',
           'vpp': 'Vpp min (mV)', 'fdt': 'FDT − nominal FDT (1/fc)', 'mean': 'Mean (line = min…max)',
           'range': 'Accepted range [%g ; +%g]', 'allpass': 'All PASS (PASS/points)', 'onefail': 'At least one FAIL',
           'inc': 'INC / other', 'nt': 'Not tested'},
    'en': {'bench': 'Bench ', 'lim': 'Min limit (FIME report)', 'band': 'min…max of runs', 'pos': 'Position (z, r, φ)',
           'vpp': 'Vpp min (mV)', 'fdt': 'FDT − nominal FDT (1/fc)', 'mean': 'Mean (line = min…max)',
           'range': 'Accepted range [%g ; +%g]', 'allpass': 'All PASS (PASS/points)', 'onefail': 'At least one FAIL',
           'inc': 'INC / other', 'nt': 'Not tested'},
}


def _sample_legend(C, extra=()):
    """Construit les entrees de legende 'un trait de couleur par sample'.

    Parametres :
        C     : objet de comparaison (C.samples : liste de samples avec .name et .desc).
        extra : entrees supplementaires (Line2D / Patch) ajoutees a la fin.
    Retour : liste de Line2D pour fig.legend.
    """
    h = [Line2D([], [], color=scol(i), lw=3, marker='o', ms=7, mec='white', label=S.name + (
        '  (%s)' % S.desc if S.desc else '')) for i, S in enumerate(C.samples)]
    return h + list(extra)


def _finish(fig, path, handles, ncol=None, bottom=0.13):
    """Ajoute la legende en bas, ajuste la mise en page, enregistre le PNG et ferme la figure.

    Parametres :
        fig     : figure matplotlib.
        path    : fichier PNG de sortie.
        handles : entrees de legende.
        ncol    : nombre de colonnes de la legende (defaut : min(len, 4)).
        bottom  : fraction de la figure reservee a la legende (rect de tight_layout).
    """
    fig.legend(handles=handles, loc='lower center', ncol=ncol or min(len(handles), 4), fontsize=10)
    fig.tight_layout(rect=(0, bottom, 1, 1))
    fig.savefig(path)
    plt.close(fig)


# =========================================================================== graphes
def chart_verdicts(C, path, lang='fr'):
    """Matrice PASS/FAIL : une ligne par test, une colonne par sample x banc, case = PASS/points.

    Parametres :
        C    : objet de comparaison (C.vcell[(test, i, bench)] = (npass, n, pire verdict)).
        path : PNG de sortie.
        lang : 'fr' ou 'en' (libelles de legende).
    Cases : 'npass/n' si tous PASS, sinon 'FAIL k/n' ou 'INC k/n' (k = nb de points non PASS).
    Case grise avec '–' = point absent des rapports de ce banc.
    """
    L = TXT[lang]
    # Une colonne par couple (sample, banc) qui a au moins un verdict.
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
                # couleur selon le pire verdict : vert PASS, rouge FAIL, orange sinon (INC/ENV/NA...)
                bg = {'PASS': '#D3EFE1', 'FAIL': '#F8CBD0'}.get(worst, '#FCE6BF')
                fg = {'PASS': '#0F6E44', 'FAIL': '#A8172A'}.get(worst, '#8F5600')
                txt = '%d/%d' % (npass, n) if worst == 'PASS' else '%s %d/%d' % (worst, n - npass, n)
            # Rectangle legerement reduit (0.92 x 0.88) pour laisser un liseré blanc entre cases.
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
    # Bandeau de couleur + nom du sample au-dessus de ses colonnes. Les coordonnees y sont
    # negatives car l'axe Y est inverse (ylim = nr..-0.05) : y < 0 = au-dessus de la 1re ligne.
    # Le trait blanc vertical separe les groupes de samples (cs[0] > 0 = pas le premier).
    for i, S in enumerate(C.samples):
        cs = [c for c, (ii, _) in enumerate(cols) if ii == i]
        if not cs:
            continue
        ax.add_patch(Rectangle((cs[0] + 0.04, -0.95), len(cs) - 0.08, 0.32, color=scol(i), clip_on=False, lw=0))
        ax.text(cs[0] + len(cs) / 2, -1.05, S.name, ha='center', va='bottom', fontsize=10.5, fontweight='bold',
                color=scol(i), clip_on=False)
        if cs[0] > 0:
            ax.axvline(cs[0], color='white', lw=4)
    leg = [Patch(color='#D3EFE1', label=L['allpass']), Patch(color='#F8CBD0', label=L['onefail']),
           Patch(color='#FCE6BF', label=L['inc']), Patch(color='#F2F2F6', label=L['nt'])]
    fig.legend(handles=leg, loc='lower center', ncol=4, fontsize=9)
    fig.tight_layout(rect=(0, 0.04 + 0.25 / max(nr, 1), 1, 0.97))
    fig.savefig(path)
    plt.close(fig)


def chart_cab_r(C, path):
    """CAB111 : ratio R par hauteur z, une courbe par sample, zone FAIL au-dessus de R = 1.

    Parametres :
        C    : objet de comparaison (C.cab[(i, bench)][pos] = [(label, {'picc','picc2','r'})],
               C.cab_stats[(i, bench, pos, 'r')] = (moyenne, min, max)).
        path : PNG de sortie.
    Une colonne (sous-graphe) par banc. Chaque point est la moyenne des runs (trait epais) ;
    les petits points transparents sont les runs individuels. Le decalage horizontal 'off'
    evite que les samples se superposent exactement.
    """
    benches = [b for b in C.benches if any(k[1] == b for k in C.cab)]
    fig, axes = plt.subplots(1, len(benches), figsize=(5.3 * len(benches) + 0.8, 4.9), dpi=180, squeeze=False,
                             sharey=True)
    allr = [d['r'] for per in C.cab.values() for lst in per.values() for _, d in lst]
    ymax = max(allr + [1.0]) * 1.15   # marge de 15 % au-dessus de la plus grande valeur
    for ax, b in zip(axes[0], benches):
        ax.axhspan(1, ymax, color='#FDECEE', zorder=0)       # zone FAIL : R > 1
        ax.axhline(1, color='#C04050', lw=1.4, ls='--', zorder=1)
        ax.text(2.42, 1.0, 'R = 1', color='#C04050', fontsize=9, va='bottom', ha='right')
        n = len(C.samples)
        for i, S in enumerate(C.samples):
            per = C.cab.get((i, b))
            if not per:
                continue
            off = (i - (n - 1) / 2) * 0.07   # decalage horizontal du sample i, centre sur 0
            xs, ys = [], []
            for k, p in enumerate(CAB_POS):   # k = 0, 1, 2 -> z = 0, 1, 2 cm
                st = C.cab_stats.get((i, b, p, 'r'))
                if not st:
                    continue
                xs.append(k + off)
                ys.append(st[0])             # moyenne des runs (le point principal)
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


def chart_cab_dv(C, path):
    """CAB111 : DeltaVsense de la carte (PICC) et de la reference (PICC2) par sample.

    Parametres :
        C    : objet de comparaison (C.cab_stats[(i, bench, pos, 'picc'|'picc2')] = (moy, min, max)).
        path : PNG de sortie.
    Deux graphes cote a cote (gauche : picc, droite : picc2). Barres d'erreur = min..max des runs.
    Les bancs sont distingues par le style de trait (BENCH_STYLE).
    """
    fig, axes = plt.subplots(1, 2, figsize=(12.4, 4.9), dpi=180, squeeze=False)
    for ax, key, title in ((axes[0][0], 'picc', 'Card measurement: ΔVsense,PICC'),
                           (axes[0][1], 'picc2', 'TEST PICC 2 reference: ΔVsense,PICC2')):
        for i, S in enumerate(C.samples):
            for b in C.benches:
                xs, ys, lo, hi = [], [], [], []
                for k, p in enumerate(CAB_POS):
                    st = C.cab_stats.get((i, b, p, key))
                    if st:
                        xs.append(k)
                        ys.append(st[0])
                        lo.append(st[0] - st[1])
                        hi.append(st[2] - st[0])
                if xs:
                    ax.errorbar(xs, ys, yerr=[lo, hi], color=scol(i), lw=2, ms=7, mec='white', capsize=3,
                                elinewidth=1, alpha=0.95, **BENCH_STYLE[b])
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


def chart_lma(C, path, lang='fr'):
    """CA131 : Vpp min par position, une courbe par sample (+ bande min..max des runs).

    Parametres :
        C    : objet de comparaison (C.lma[(i, bench)][pos] = (moy, min, max) en mV ;
               C.lma_pos : liste ordonnee des positions ; C.lma_lim : {pos: limite mV} ou vide).
        path : PNG de sortie.
        lang : 'fr' ou 'en'.
    Un sous-graphe par banc (lignes). L'axe X = positions (index), la courbe = moyenne,
    la bande translucide = min..max des runs. La limite FIME (trait rouge en escalier) n'est
    tracee que si elle existe dans les rapports.
    """
    L = TXT[lang]
    benches = [b for b in C.benches if any(k[1] == b for k in C.lma)]
    fig, axes = plt.subplots(len(benches), 1, figsize=(12.4, 2.9 * len(benches) + 1.1), dpi=180, squeeze=False,
                             sharex=True)
    pos = C.lma_pos
    x = list(range(len(pos)))   # abscisses = index de position (espacement regulier)
    top = max(st[2] for d in C.lma.values() for st in d.values()) * 1.12
    for ax, b in zip(axes[:, 0], benches):
        if C.lma_lim:
            ax.step(x, [C.lma_lim.get(p) for p in pos], where='mid', color='#C04050', lw=1.3, ls='--')
        for i, S in enumerate(C.samples):
            d = C.lma.get((i, b))
            if not d:
                continue
            # Positions absentes d'un banc -> None, remplace par NaN pour que matplotlib
            # coupe la courbe au lieu de la relier a zero.
            ys = [d[p][0] if p in d else None for p in pos]
            lo = [d[p][1] if p in d else None for p in pos]
            hi = [d[p][2] if p in d else None for p in pos]
            ax.fill_between(x, [v if v is not None else float('nan') for v in lo],
                            [v if v is not None else float('nan') for v in hi], color=scol(i), alpha=0.13, lw=0)
            ax.plot(x, [v if v is not None else float('nan') for v in ys], color=scol(i), lw=2.2, marker='o', ms=4.5,
                    mec='white', mew=0.6)
        ax.set_ylim(0, top)
        ax.set_ylabel(L['vpp'])
        ax.set_title(L['bench'] + b, loc='left', fontsize=12.5, fontweight='bold', color='#222233')
    axes[-1][0].set_xticks(x)
    axes[-1][0].set_xticklabels([_short_pos(p) for p in pos], rotation=90, fontsize=8)
    axes[-1][0].set_xlabel(L['pos'])
    extra = ([Line2D([], [], color='#C04050', ls='--', label=L['lim'])] if C.lma_lim else []) + \
        [Patch(color='#888899', alpha=0.25, label=L['band'])]
    _finish(fig, path, _sample_legend(C, extra), ncol=3, bottom=0.1 + 0.05 / len(benches))


def chart_fdt(C, path, lang='fr'):
    """CA144 : marges FDT par commande, un groupe de points par sample.

    Parametres :
        C    : objet de comparaison (C.fdt[(i, bench)] = {cmd: [marges en 1/fc]}).
        path : PNG de sortie.
        lang : 'fr' ou 'en'.
    Axe Y = marge (FDT mesuree - FDT nominale) en 1/fc ; la bande verte = plage acceptee
    [FDT_LO ; FDT_HI] (analysis.py). Par commande (axe X), chaque sample a un petit decalage
    horizontal : points = runs, trait = min..max, gros point = moyenne.
    """
    L = TXT[lang]
    benches = [b for b in C.benches if any(k[1] == b for k in C.fdt)]
    fig, axes = plt.subplots(1, len(benches), figsize=(6.1 * len(benches) + 0.4, 4.8), dpi=180, squeeze=False,
                             sharey=True)
    n = len(C.samples)
    for ax, b in zip(axes[0], benches):
        ax.axhspan(FDT_LO, FDT_HI, color='#E8F6F2', zorder=0)
        ax.axhline(0, color='#888899', lw=0.8, ls='--')   # marge nulle = FDT nominale
        for ci, c in enumerate(FDT_CMDS):
            for i, S in enumerate(C.samples):
                vals = C.fdt.get((i, b), {}).get(c, [])
                if not vals:
                    continue
                x = ci + (i - (n - 1) / 2) * (0.7 / max(n, 1))   # decalage par sample dans la commande
                ax.scatter([x] * len(vals), vals, s=12, color=scol(i), alpha=0.3, lw=0, zorder=2)
                ax.vlines(x, min(vals), max(vals), color=scol(i), lw=1.6, zorder=3)
                ax.scatter([x], [sum(vals) / len(vals)], s=60, color=scol(i), edgecolor='white', lw=1, zorder=4)
        ax.set_xticks(range(len(FDT_CMDS)))
        ax.set_xticklabels([FDT_LABELS[c] for c in FDT_CMDS], fontsize=9.5)
        ax.set_xlim(-0.6, len(FDT_CMDS) - 0.4)
        allv = [m for (ii, bb), d in C.fdt.items() if bb == b for ms in d.values() for m in ms]
        ax.set_ylim(min([FDT_LO - 0.6] + [v - 0.4 for v in allv]), max([FDT_HI + 0.6] + [v + 0.4 for v in allv]))
        ax.set_title(L['bench'] + b, loc='left', fontsize=12.5, fontweight='bold', color='#222233')
        ax.grid(axis='x', visible=False)
    axes[0][0].set_ylabel(L['fdt'])
    extra = [Line2D([], [], ls='', marker='o', ms=8, color='#555566', label=L['mean']),
             Patch(color='#E8F6F2', label=L['range'] % (FDT_LO, FDT_HI))]
    _finish(fig, path, _sample_legend(C, extra), ncol=3, bottom=0.16)


# =========================================================================== texte "A retenir"
# Les paragraphes 'A retenir' sont des dictionnaires lus par pptx_writer : {'runs': [(texte,
# options)], 'bullet': bool, 'space': espacement}. Les options (bold, italic, color...) sont
# passees telles quelles au moteur d'ecriture.
def _b(name, txt):
    """Paragraphe a puce dont le debut ('name') est en gras, suivi du texte normal.

    Parametres : name = libelle en gras (ex. 'FIME : '), txt = suite du texte.
    Retour : dictionnaire de paragraphe (voir commentaire ci-dessus).
    """
    return {'runs': [(name, {'bold': True}), (txt, {})], 'bullet': True, 'space': 6}


def _p(txt, **kw):
    """Paragraphe a puce simple.

    Parametres : txt = texte ; **kw = options de style transmises a pptx_writer
    (ex. italic=True, color='A01020').
    Retour : dictionnaire de paragraphe.
    """
    return {'runs': [(txt, kw)], 'bullet': True, 'space': 6}


def _keep_box(s, paras, x=9.75, y=1.25, w=3.15, h=5.45):
    """Dessine l'encadre 'A retenir' a droite d'une slide.

    Parametres :
        s     : slide (objet expose par pptx_writer, methodes rect / text).
        paras : liste de paragraphes (_b / _p) ; liste vide -> un tiret.
        x, y, w, h : position et dimensions en pouces (la slide fait SW x SH).
    Le bandeau titre est un rectangle NAVY ; le texte est en autofit (retrecit si trop long).
    """
    s.rect(x, y, w, 0.45, NAVY, 'Key points', size=13)
    s.text(x, y + 0.55, w, h - 0.55, paras or [_p('—')], size=11, autofit=True, fill='F4F5FA', inset=0.12)


def _verdict_points(C):
    """Texte 'A retenir' de la matrice PASS/FAIL.

    Parametre : C (objet de comparaison).
    Retour : liste de paragraphes. Par banc : les samples ayant au moins un FAIL et les tests
    concernes ; puis les tests qui distinguent les samples (C.v_discr).
    """
    out = []
    for b in C.benches:
        fails = {}   # {nom du sample : [tests en FAIL sur ce banc]}
        for (t, i, bb), (_, _, worst) in C.vcell.items():
            if bb == b and worst == 'FAIL':
                fails.setdefault(C.samples[i].name, []).append(t)
        if fails:
            out.append(_b(b + ': ', ' ; '.join('%s FAIL on %s' % (k, ', '.join(sorted(v))) for k, v in fails.items())))
        else:
            out.append(_b(b + ': ', 'no FAIL, all samples pass.'))
    disc = sorted({t for t, _, _ in C.v_discr}, key=lambda t: (not t.startswith('CAB'), t))
    if disc:
        out.append(_b('Tests that distinguish the samples: ', ', '.join(disc) + '.'))
    else:
        out.append(_p('The samples have exactly the same verdict profile.'))
    return out


def _cab_points(C):
    """Texte 'A retenir' du ratio R CAB111 (position z = 0 uniquement).

    Parametre : C (objet de comparaison).
    Retour : liste de paragraphes : plage de R moyen a z = 0 (min..max entre samples),
    samples dont la moyenne depasse 1 (FAIL), et runs individuels avec R > 1.
    """
    out = []
    for b in C.benches:
        # Liste de (R moyen, indice du sample) a z = 0 pour ce banc.
        r0 = [(C.cab_stats[(i, b, '000', 'r')][0], i) for i in range(len(C.samples)) if (i, b, '000', 'r') in C.cab_stats]
        if not r0:
            continue
        hi, lo = max(r0), min(r0)
        fail = [C.samples[i].name for v, i in r0 if v > 1]
        txt = 'R at z = 0 from %.2f (%s) to %.2f (%s).' % (lo[0], C.samples[lo[1]].name, hi[0], C.samples[hi[1]].name)
        if fail:
            txt += ' Mean > 1: %s.' % ', '.join(fail)
        runs = ['%s %s (%.2f)' % (C.samples[i].name, lab, d['r']) for (i, bb), per in sorted(C.cab.items())
                if bb == b for lab, d in per.get('000', []) if d['r'] > 1]
        if runs:
            txt += ' Runs with R > 1: %s.' % ', '.join(runs)
        out.append(_b(b + ': ', txt))
    return out


def _cab_dv_points(C):
    """Texte 'A retenir' carte / reference CAB111 (position z = 0).

    Parametre : C (objet de comparaison).
    Retour : liste de paragraphes. La reference (PICC2) est jugee 'instable' si son max
    depasse 1,3 fois son min : dans ce cas le ratio R en depend directement.
    """
    out = []
    for b in C.benches:
        p0 = [(C.cab_stats[(i, b, '000', 'picc')][0], C.samples[i].name) for i in range(len(C.samples))
              if (i, b, '000', 'picc') in C.cab_stats]
        ref = [v for (i, bb, p, k), st in C.cab_stats.items() if bb == b and p == '000' and k == 'picc2'
               for v in (st[1], st[2])]
        if p0:
            out.append(_b('Card (%s, z = 0): ' % b, ', '.join('%s %.0f mV' % (n, v) for v, n in p0) + '.'))
        if ref:
            out.append(_b('Reference (%s, z = 0): ' % b, 'from %.0f to %.0f mV%s.' % (
                min(ref), max(ref), ' – unstable, the R ratio depends on it directly' if max(ref) > 1.3 * min(ref)
                else ' – stable')))
    return out


def _lma_points(C):
    """Texte 'A retenir' de la LMA entre samples.

    Parametre : C (objet de comparaison ; C.lma, C.lma_lim).
    Retour : liste de paragraphes par banc : Vpp min moyen de chaque sample (tri croissant),
    ecart max (rapport des moyennes), puis le sample / la position de plus faible marge.
    sm = liste de tuples (moyenne des Vpp min, nom du sample, position du Vpp min, Vpp min).
    """
    out = []
    for b in C.benches:
        sm = []
        for i, S in enumerate(C.samples):
            d = C.lma.get((i, b))
            if d:
                avg = sum(st[0] for st in d.values()) / len(d)   # moyenne des 'moyennes' par position
                p_min = min(d, key=lambda p: d[p][1])            # position ou le Vpp min est le plus bas
                sm.append((avg, S.name, p_min, d[p_min][1]))
        if not sm:
            continue
        sm.sort()   # tri croissant sur la moyenne : sm[0] = plus faible, sm[-1] = plus fort
        txt = 'Mean Vpp min: ' + ', '.join('%s %.1f mV' % (n, a) for a, n, _, _ in sm) + '.'
        if len(sm) > 1 and sm[0][0]:
            txt += ' Max deviation: ×%.1f (%s / %s).' % (sm[-1][0] / sm[0][0], sm[-1][1], sm[0][1])
        out.append(_b(b + ': ', txt))
        # Plus faible marge : min de (Vpp min - limite). Si pas de limite pour la position,
        # C.lma_lim.get(..., 0) compare la valeur brute a 0 (voir piege signale).
        worst = min(sm, key=lambda x: x[3] - C.lma_lim.get(x[2], 0))
        if worst[2] in C.lma_lim:
            out.append(_p('Lowest margin (%s): %s at %s, %.1f mV for %.1f mV min.' % (
                b, worst[1], pos_label(worst[2]), worst[3], C.lma_lim[worst[2]])))
        else:
            out.append(_p('Lowest value (%s): %s at %s, %.1f mV (no limit in the Keolabs reports).' % (
                b, worst[1], pos_label(worst[2]), worst[3])))
    return out


def _fdt_points(C):
    """Texte 'A retenir' des marges FDT entre samples.

    Parametre : C (objet de comparaison ; C.fdt).
    Retour : liste de paragraphes par banc : plage [min ; max] des marges de chaque sample
    (toutes commandes confondues), puis la liste des samples hors de [FDT_LO ; FDT_HI].
    rng = liste de tuples (nom, marge min, marge max, toutes dans la plage ?).
    """
    out = []
    for b in C.benches:
        rng = []
        for i, S in enumerate(C.samples):
            vals = [m for ms in C.fdt.get((i, b), {}).values() for m in ms]
            if vals:
                rng.append((S.name, min(vals), max(vals), all(FDT_LO <= v <= FDT_HI for v in vals)))
        if not rng:
            continue
        out.append(_b(b + ': ', ', '.join('%s [%+.2f ; %+.2f]' % (n, a, z) for n, a, z, _ in rng) + ' /fc.'))
        bad = [n for n, _, _, ok in rng if not ok]
        out.append(_p('Out of range: ' + ', '.join(bad) if bad else 'All samples within the accepted range.',
                      color='A01020' if bad else '0F6E44'))
    return out


# =========================================================================== slides
def divider(B, num, title, sub):
    """Ajoute une slide de separation 'PARTIE n' (fond bleu marine plein ecran).

    Parametres :
        B     : Builder (B.prs = presentation, B.n = compteur de slides).
        num   : numero de la partie (1 ici).
        title : titre de la partie.
        sub   : sous-titre (noms des samples).
    """
    s = B.prs.add_slide()
    B.n += 1
    s.rect(0, 0, SW, SH, NAVY)
    s.text(0.8, 2.3, 3, 1.0, 'PART %d' % num, size=16, bold=True, color='12B5D6')
    s.text(0.8, 2.9, SW - 1.6, 1.2, title, size=36, bold=True, color='FFFFFF')
    s.text(0.8, 4.1, SW - 1.6, 1.2, sub, size=15, color='D6D5EA')


def _cell(v, nd=2, unit=''):
    """Formate une valeur numerique pour une cellule du tableau (delegue a report._fmt).

    Parametres : v = valeur (ou None), nd = nombre de decimales, unit = unite suffixee.
    """
    return _fmt(v, nd, unit)


def summary_slide(B, C):
    """Ajoute la slide 'Comparaison des samples : synthese' (tableau indicateur x sample).

    Parametres :
        B : Builder (B.slide(titre) renvoie la slide, s.table(...) dessine le tableau).
        C : objet de comparaison.
    Lignes : description, verdicts par banc, CAB111 R z=0, Vpp min LMA, marge FDT.
    Les cellules 'mauvaises' (FAIL, R > 1, Vpp sous la limite, FDT hors plage) sont en rouge.
    """
    S_ = C.samples
    rows = [['Indicator'] + [S.name for S in S_]]   # ligne d'en-tete
    fills, colors = {}, {}   # {(ligne, colonne): couleur de fond / du texte} pour les cellules rouges

    def add(label, vals, bad=None):
        """Ajoute une ligne au tableau.

        Parametres : label = libelle de la 1re colonne ; vals = valeurs texte par sample ;
        bad = liste de booleens (1 par sample) : True -> cellule en rouge.
        """
        r = len(rows)
        rows.append([label] + vals)
        if bad:
            for j, flag in enumerate(bad):
                if flag:
                    fills[(r, j + 1)] = 'FBD5D9'
                    colors[(r, j + 1)] = 'A01020'

    add('Description', [S.desc or '-' for S in S_])
    for b in C.benches:
        vals, bad = [], []
        for i in range(len(S_)):
            t = C.vtotal.get((i, b))
            vals.append('-' if not t else '%d/%d PASS%s' % (t[0], t[2], (' · %d FAIL' % t[1]) if t[1] else ''))
            bad.append(bool(t and t[1]))
        add('Verdicts %s' % b, vals, bad)
    for b in C.benches:
        st = [C.cab_stats.get((i, b, '000', 'r')) for i in range(len(S_))]
        if any(st):
            add('CAB111 R z=0 %s mean (max)' % b, ['%s (%s)' % (_cell(x[0]), _cell(x[2])) if x else '-' for x in st],
                [bool(x and x[2] > 1) for x in st])
    for b in C.benches:
        ds = [C.lma.get((i, b)) for i in range(len(S_))]
        if any(ds):
            vals, bad = [], []
            for d in ds:
                if not d:
                    vals.append('-')
                    bad.append(False)
                    continue
                p = min(d, key=lambda q: d[q][1])
                lim = C.lma_lim.get(p)
                vals.append('%.1f mV %s' % (d[p][1], pos_label(p)))
                bad.append(lim is not None and d[p][1] < lim)
            add('CA131 Vpp min lowest %s' % b, vals, bad)
    for b in C.benches:
        ds = [[m for ms in C.fdt.get((i, b), {}).values() for m in ms] for i in range(len(S_))]
        if any(ds):
            add('CA144 FDT margin %s' % b, ['[%+.2f ; %+.2f]' % (min(v), max(v)) if v else '-' for v in ds],
                [bool(v) and not all(FDT_LO <= m <= FDT_HI for m in v) for v in ds])
    s = B.slide('Sample comparison: summary')
    cw0 = 2.9
    cw = [cw0] + [min(3.2, (SW - 1.2 - cw0) / max(len(S_), 1))] * len(S_)
    rh = min(0.44, 5.0 / len(rows))
    s.table(0.6, 1.3, cw, rows, row_h=rh, size=11 if len(S_) <= 4 else 9, cell_fills=fills, cell_colors=colors,
            bold_cells={(r, 0) for r in range(len(rows))})
    for j, S in enumerate(S_):   # pastille de couleur du sample au-dessus de sa colonne
        x = 0.6 + cw0 + sum(cw[1:1 + j])
        s.rect(x, 1.16, cw[1 + j], 0.1, scol(j).lstrip('#'))
    s.text(0.6, 1.4 + rh * len(rows) + 0.2, SW - 1.2, 0.6,
           'Red cells: FAIL, R > 1, Vpp below the limit or FDT out of range. '
           'Values = mean of the runs of each bench.', size=10, color=GREY)


def add_comparison(B, C, step=lambda m: None):
    """Ajoute la PARTIE 1 'Comparaison des samples' au PowerPoint (point d'entree du module).

    Parametres :
        B    : Builder de slides (B.img(nom) renvoie le chemin d'un PNG temporaire, B.slide(titre)
               cree une slide).
        C    : objet de comparaison (calcule dans compare.py).
        step : callback de progression appele avec un libelle avant chaque graphe.

    Ordre des slides : separation, synthese, verdicts, CAB111 (R puis carte/reference),
    LMA, FDT. Chaque bloc est saute si les donnees correspondantes sont absentes.
    Les runs CAB111 invalides (C.cab_invalid) et les doublons (C.cab_dupes) sont ajoutes
    en italique dans l'encadre, pour information.
    """
    divider(B, 1, 'Sample comparison',
            ' · '.join(S.name + (' (%s)' % S.desc if S.desc else '') for S in C.samples))
    summary_slide(B, C)

    step('Comparaison : verdicts...')
    if C.tests:
        chart_verdicts(C, B.img('cmp_verdicts.png'))
        s = B.slide('PASS / FAIL: sample comparison by test')
        s.image(B.img('cmp_verdicts.png'), 0.45, 1.15, w=9.1, h=5.65)
        _keep_box(s, _verdict_points(C))

    if C.cab:
        step('Comparaison : CAB111...')
        chart_cab_r(C, B.img('cmp_cab_r.png'))
        s = B.slide('CAB111 – R ratio per sample (influence on the field)')
        s.image(B.img('cmp_cab_r.png'), 0.45, 1.15, w=9.1, h=5.65)
        pts = _cab_points(C)
        for name, lab, bad, why in C.cab_invalid:
            pts.append(_p('%s %s excluded: %s at %s (invalid measurement)' % (name, lab, why, ', '.join(map(pos_label, bad))),
                          italic=True, color='9A5B00'))
        for name, lab, src, srclab in C.cab_dupes:
            pts.append(_p('%s %s excluded: values identical to %s %s (wrong file?)' % (name, lab, src, srclab),
                          italic=True, color='9A5B00'))
        _keep_box(s, pts)

        chart_cab_dv(C, B.img('cmp_cab_dv.png'))
        s = B.slide('CAB111 – card measurement and reference per sample')
        s.image(B.img('cmp_cab_dv.png'), 0.45, 1.15, w=9.1, h=5.65)
        _keep_box(s, _cab_dv_points(C) + [_p('R = card / reference: an unstable reference biases R, even if the card measurement is good. '
                                              '', italic=True, color=GREY)])

    if C.lma:
        step('Comparaison : LMA...')
        chart_lma(C, B.img('cmp_lma.png'))
        s = B.slide('CA131 – LMA: Vpp min per position and per sample')
        s.image(B.img('cmp_lma.png'), 0.45, 1.15, w=9.1, h=5.65)
        _keep_box(s, _lma_points(C))

    if C.fdt:
        step('Comparaison : FDT...')
        chart_fdt(C, B.img('cmp_fdt.png'))
        s = B.slide('CA144 – FDT margins per command and per sample')
        s.image(B.img('cmp_fdt.png'), 0.45, 1.15, w=9.1, h=5.65)
        _keep_box(s, _fdt_points(C))
