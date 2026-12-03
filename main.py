"""Correlation FIME / Keolabs - EMVCo PICC analog
IHM PyQt5 : on charge les rapports (FIME .docx / Keolabs .pdf) de chaque sample et l'appli
genere un PowerPoint de correlation (verdicts Pass/Fail par test x position, LMA CA131, FDT CA144).

Interface en 3 etapes : 1. Samples & rapports  2. Parametres  3. Generation & resultats.

Role de ce fichier (point d'entree de l'application) :
  - construit la fenetre principale (Main) : barre laterale, 3 pages, barre du bas ;
  - gere les cartes "sample" (SampleCard) avec leurs rapports, et l'import intelligent
    (group_by_sample : repartition automatique des rapports par numero de sample) ;
  - lance la generation dans un thread separe (Worker) pour ne pas figer l'interface :
    lecture des rapports (parse_report, avec cache), analyse (analyse_sample),
    puis build_report (partie correlation / comparaison) ou build_eval_report (rapport d'evaluation) ;
  - sauvegarde la session et les parametres dans QSettings (registre Windows de l'utilisateur).
Les calculs et la mise en forme PowerPoint ne sont PAS ici : ils sont dans les autres modules
(parsers, analysis, report, report_compare, report_eval, combination, excel_view, pptx_writer).
Voir LISEZMOI.txt (dossier parent) pour le contexte metier.
"""
import json
import os
import re
import sys
import traceback
from collections import OrderedDict

from PyQt5.QtCore import QSettings, Qt, QThread, QUrl, pyqtSignal
from PyQt5.QtGui import QDesktopServices, QFont, QIcon, QKeySequence
from PyQt5.QtWidgets import (QApplication, QFileDialog, QFrame, QGraphicsDropShadowEffect, QGridLayout,
                             QHBoxLayout, QLineEdit, QMainWindow, QMessageBox, QPlainTextEdit, QProgressBar,
                             QPushButton, QScrollArea, QShortcut, QStackedWidget, QVBoxLayout, QWidget)

# Dossier de ce fichier (app/). On le place en tete de sys.path pour que les modules
# voisins (parsers, analysis, report...) soient importables quel que soit le dossier de lancement.
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

# Les imports ci-dessous sont volontairement faits APRES sys.path.insert (d'ou le noqa E402).
# from analysis : seuils FDT (FDT_LO / FDT_HI, en /fc), exclusions de tests, calcul des verdicts
from analysis import EXCLUDED_TESTS, FDT_HI, FDT_LO, _agg, analyse_sample, sample_status  # noqa: E402
from parsers import parse_report                                   # noqa: E402
from combination import is_combination_file                        # noqa: E402
from report import build_report                                    # noqa: E402
from report_eval import build_eval_report, evaluate                # noqa: E402
import excel_view                                                  # noqa: E402
from ui_theme import BADGE_COLORS, GLYPHS, T, icon, set_theme, stylesheet  # noqa: E402
from ui_widgets import (Clickable, ElidedLabel, NavItem, OptionCard, Toast, Toggle, glyph, label,  # noqa: E402
                        pill, set_prop, shadow)

APP_NAME = 'RF GLOBAL REPORT'                  # titre de la fenetre et des boites de dialogue
VERSION = '2.0'                                # affichee dans la barre laterale
REPORT_EXT = ('.docx', '.pdf')                 # rapports EMVCo (FIME / Keolabs)
COMBI_EXT = ('.xlsx', '.txt')                  # rapports de tests Combination (banc interne)
# numero de sample dans un chemin : 'Sample1', 'Sample 2', ou le jeton 'S1' ('..._S1_Fnom', dossier 'S1')
# Deux groupes de capture possibles (un seul est rempli selon la forme trouvee) : voir sample_num().
# Le jeton 'S<n>' exige une non-alphanumerique avant et apres (evite de matcher 'FS12' ou 'S12A').
SAMPLE_RE = re.compile(r'sample\s*[_\- ]?\s*(\d+)|(?<![A-Za-z0-9])S(\d+)(?![A-Za-z0-9])', re.I)


def sample_num(m):
    """Numero de sample d'une correspondance SAMPLE_RE.

    Parametre : m, objet re.Match issu de SAMPLE_RE.search().
    Retour : entier (le numero de sample) ; l'un des deux groupes est forcement rempli.
    """
    return int(m.group(1) or m.group(2))
# couleurs d'icones lisibles en theme clair comme sombre
C_ACCENT, C_NEUTRAL, C_DANGER, C_WHITE = '#5B66E0', '#8A8FAE', '#E0505E', '#FFFFFF'

# Types de rapport proposes a l'etape 2 : cle interne -> (titre, description affichee sur la carte).
# La cle 'correlation' ou 'evaluation' est persistee dans QSettings ('report_type').
REPORT_TYPES = OrderedDict([
    ('correlation', ('FIME / Keolabs Correlation', 'Comparison between samples and between the two benches : '
                                                   'PASS/FAIL, CAB111, LMA, FDT.')),
    ('evaluation', ('Powerpoint Project Evaluation', 'Thales Template Report : synthesis, conclusion, '
                                                '3D View Position, FDT ATQA, LMA, contact and Combination report.')),
])
# Mesures saisies a la main sur chaque carte sample (rapport d'evaluation uniquement) :
# (cle dans le dict 'extra', libelle, infobulle). Ces valeurs ne figurent pas dans les rapports EMVCo.
# Les textes saisis (ex : "16,94") sont passes tels quels au module report_eval (virgule decimale FR).
EXTRA_FIELDS = [('freq', 'Fréq. (MHz)', 'Fréquence à vide, ex : 16,94'), ('hini', 'Hini (A/m)', 'ex : 1,1'),
                ('hini_tx', 'Hini transac.', 'Hini transaction (A/m), ex : 1,5')]
# Modes de combinaison des verdicts entre runs d'un meme banc (cle interne -> (titre, description)).
# Passes a analysis._agg via analyse_sample / evaluate ; 'worst' est le mode par defaut.
MODE_INFO = OrderedDict([
    ('worst', ('Pire cas', 'Un FAIL / INC sur un seul run suffit à déclasser le banc. '
                           'Le mode le plus strict, recommandé pour une qualification.')),
    ('first', ('Run 1 vs Run 1', 'Compare uniquement le premier rapport de chaque banc. '
                                 'Pratique pour une comparaison rapide.')),
    ('majority', ('Verdict majoritaire', 'PASS si la majorité des runs sont PASS ; '
                                         'sinon le verdict le plus défavorable est retenu.')),
])
# Les 3 etapes de la barre laterale : (titre, sous-titre). L'ordre correspond aux index de pages
# du QStackedWidget (0 = samples, 1 = parametres, 2 = generation) et aux raccourcis Ctrl+1/2/3.
PAGES = [
    ('Samples & rapports', 'Ajoutez les rapports FIME (.docx) et Keolabs (.pdf) de chaque sample — un fichier par run. '
                           'Glissez-déposez fichiers ou dossiers directement sur les cartes.'),
    ('Paramètres', 'Personnalisez la présentation du PowerPoint et la façon de comparer les verdicts.'),
    ('Génération', 'Vérifiez que tout est prêt, lancez la génération et consultez la synthèse des résultats.'),
]


def guess_bench(path):
    """Origine d'un rapport d'apres son extension : .docx = FIME, .pdf = Keolabs,
    .xlsx / .txt = test Combination ('Combi').

    Parametre : path, chemin (str) du fichier.
    Retour : 'FIME', 'Keolabs' ou 'Combi'. Toute extension non Combination et non .docx est
    consideree comme Keolabs : la fonction ne verifie pas que le fichier est bien un .pdf.
    """
    low = path.lower()
    if low.endswith(COMBI_EXT):
        return 'Combi'
    return 'FIME' if low.endswith('.docx') else 'Keolabs'


def walk_reports(paths):
    """Developpe les dossiers et ne garde que les rapports .docx / .pdf (hors fichiers temporaires Word).

    Parametre : paths, liste de chemins (fichiers et/ou dossiers, parcourus recursivement).
    Retour : liste de chemins normalises (os.path.normpath), dans l'ordre de parcours.
    Les .xlsx / .txt ne sont gardes que s'ils sont reconnus comme tests Combination.
    """
    out = []
    for p in paths:
        if os.path.isdir(p):
            for root, _, files in os.walk(p):
                out += [os.path.join(root, f) for f in sorted(files)]
        else:
            out.append(p)
    keep = []
    for p in out:
        p = os.path.normpath(p)
        low = p.lower()
        if os.path.basename(p).startswith('~$'):              # fichiers temporaires Office
            continue
        if low.endswith(REPORT_EXT):
            keep.append(p)
        elif low.endswith(COMBI_EXT):
            # test Combination : le .xlsx suffit si le .txt du meme test est aussi present (il est relu
            # automatiquement pour les retests) ; les autres .xlsx / .txt (non Combination) sont ignores
            twin = os.path.splitext(p)[0] + '.xlsx'
            if low.endswith('.txt') and os.path.isfile(twin):
                if twin not in out and os.path.normpath(twin) not in keep and is_combination_file(twin):
                    keep.append(os.path.normpath(twin))       # .txt depose seul -> on prend son .xlsx
                continue
            if is_combination_file(p):
                keep.append(p)
    return keep


def group_by_sample(roots):
    """Import intelligent : range les rapports par numero de sample detecte dans le chemin.

    Parametre : roots, liste de dossiers / fichiers deposes par l'utilisateur.
    Retour : OrderedDict { numero_sample (int) ou None : {'files': [chemins], 'desc': str} }.
    None = rapports sans numero de sample detectable (regroupes ensuite sous 'Non classés').
    La description ('desc') est deduite du PREMIER dossier parent qui contient le numero de sample,
    apres suppression du jeton (ex : 'Sample1_R20_0267GXLA' -> 'R20_0267GXLA'). Un dossier
    contenant 'report' est ignore (ex : 'FIME Report' n'est pas une description).
    """
    groups = OrderedDict()
    for root in roots:
        base = os.path.dirname(os.path.abspath(root))
        for f in walk_reports([root]):
            parts = os.path.relpath(f, base).split(os.sep)
            num = None
            for part in reversed(parts):
                m = SAMPLE_RE.search(part)
                if m:
                    num = sample_num(m)
                    break
            g = groups.setdefault(num, {'files': [], 'desc': ''})
            g['files'].append(f)
            if num is not None and not g['desc']:
                for part in parts[:-1]:
                    if SAMPLE_RE.search(part):
                        rest = SAMPLE_RE.sub('', part).strip(' _-')
                        if len(rest) >= 4 and 'report' not in rest.lower():
                            g['desc'] = rest
                        break
    return groups


def urls_to_paths(mime):
    """Chemins locaux des fichiers / dossiers deposes par glisser-deposer.

    Parametre : mime, QMimeData de l'evenement de depot.
    Retour : liste de chemins (str) ; les URL non locales (http, etc.) sont ignorees.
    """
    return [u.toLocalFile() for u in mime.urls() if u.isLocalFile()]


def scroll_wrap(inner):
    """Place un widget dans une zone defilante sans bordure (fond transparent).

    Parametre : inner, QWidget a encapsuler. Retour : le QScrollArea qui le contient.
    Le nom 'ScrollHost' est utilise par la feuille de style (ui_theme) pour rendre le fond transparent.
    """
    inner.setObjectName('ScrollHost')
    s = QScrollArea()
    s.setWidgetResizable(True)
    s.setFrameShape(QFrame.NoFrame)
    s.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    s.setWidget(inner)
    return s


def card(title=None, sub=None):
    """Cree une carte blanche arrondie (titre + sous-titre optionnels) ; retourne (carte, layout).

    Parametres : title (str, optionnel, style SectionTitle), sub (str, optionnel, style Muted).
    Retour : tuple (QFrame, QVBoxLayout) ; l'appelant ajoute son contenu dans le layout renvoye.
    """
    f = QFrame()
    f.setObjectName('Card')
    shadow(f)
    v = QVBoxLayout(f)
    v.setContentsMargins(22, 20, 22, 20)
    v.setSpacing(12)
    if title:
        v.addWidget(label(title, 'SectionTitle'))
    if sub:
        v.addWidget(label(sub, 'Muted', wrap=True))
    return f, v


def button(text, ico=None, color=C_NEUTRAL, name=None, tip=None):
    """Cree un bouton avec icone, style (objectName : Primary, Ghost, Link...) et infobulle.

    Parametres : text (libelle), ico (nom d'icone de ui_theme.icon, optionnel), color (couleur de
    l'icone), name (objectName = style QSS, optionnel), tip (infobulle, optionnel).
    Retour : QPushButton. Le curseur de survol est force en 'main' (PointingHandCursor) pour tous les boutons.
    """
    b = QPushButton(text)
    if name:
        b.setObjectName(name)
    if ico:
        b.setIcon(icon(ico, color))
    if tip:
        b.setToolTip(tip)
    b.setCursor(Qt.PointingHandCursor)
    return b


# =========================================================================== ligne de fichier
class FileRow(QFrame):
    """Ligne d'un rapport dans une carte sample : pastille FIME/KEOLABS/COMBI, nom, bouton x.

    Signal 'removed' (str) emis avec le chemin complet quand l'utilisateur clique sur la croix.
    """
    removed = pyqtSignal(str)

    def __init__(self, path):
        """Parametre : path, chemin complet du rapport (affiche en infobulle, nom court affiche)."""
        super().__init__()
        self.setObjectName('FileRow')
        b = guess_bench(path)
        h = QHBoxLayout(self)
        h.setContentsMargins(8, 5, 4, 5)
        h.setSpacing(8)
        chip = label({'FIME': 'FIME', 'Keolabs': 'KEOLABS', 'Combi': 'COMBI'}[b], 'Chip')
        chip.setProperty('bench', b)              # la propriete 'bench' colore la pastille (QSS)
        # Largeur fixe calee sur 'KEOLABS' (le libelle le plus long) pour que les pastilles soient alignees
        chip.setFixedWidth(chip.fontMetrics().horizontalAdvance('KEOLABS') + 22)
        chip.setAlignment(Qt.AlignCenter)
        h.addWidget(chip)
        name = ElidedLabel(os.path.basename(path))
        name.setToolTip(path)
        h.addWidget(name, 1)
        x = QPushButton()
        x.setObjectName('IconBtn')
        x.setIcon(icon('close', C_DANGER, 12))
        x.setToolTip('Retirer ce rapport')
        x.setCursor(Qt.PointingHandCursor)
        x.clicked.connect(lambda: self.removed.emit(path))
        h.addWidget(x)


# =========================================================================== carte d'un sample
class SampleCard(QFrame):
    """Carte d'un sample (etape 1) : nom, description, mesures optionnelles (mode evaluation),
    liste des rapports, zone de depot. Emet 'changed' a chaque modification.

    Etat : self.paths = liste ordonnee des rapports (FIME d'abord, puis par nom de fichier).
    Le statut affiche ('Vide', 'Un seul banc', 'Prêt', 'Combination') est calcule par state().
    Signaux : changed (rien en argument) ; remove_me (la carte elle-meme, pour suppression).
    """
    changed = pyqtSignal()
    remove_me = pyqtSignal(object)

    def __init__(self, page, name, desc='', paths=(), extra=None):
        """Parametres :
          page  : SamplesPage parente (acces a page.main pour toasts, dossier courant, type de rapport)
          name  : nom du sample ('Sample 1' ...), editable dans la carte
          desc  : description libre (ex : '0231GXDH - 2/3 Antenna')
          paths : rapports initiaux (fichiers ou dossiers)
          extra : dict des mesures complementaires {'freq', 'hini', 'hini_tx'} (textes)
        """
        super().__init__()
        self.page = page
        self.paths = []
        self.setObjectName('Card')
        self.setProperty('drag', False)
        self.setAcceptDrops(True)
        self.setMinimumWidth(330)
        shadow(self)
        v = QVBoxLayout(self)
        v.setContentsMargins(18, 16, 18, 16)
        v.setSpacing(10)

        head = QHBoxLayout()
        head.setSpacing(8)
        self.badge = label('', 'IndexBadge')
        self.badge.setFixedSize(28, 28)
        self.badge.setAlignment(Qt.AlignCenter)
        head.addWidget(self.badge)
        self.name = QLineEdit(name)
        self.name.setObjectName('NameEdit')
        self.name.setToolTip('Cliquer pour renommer le sample')
        self.name.textChanged.connect(self.changed)
        head.addWidget(self.name, 1)
        self.status = pill('Vide')
        head.addWidget(self.status)
        rm = QPushButton()
        rm.setObjectName('IconBtn')
        rm.setIcon(icon('delete', C_DANGER, 15))
        rm.setToolTip('Supprimer ce sample')
        rm.setCursor(Qt.PointingHandCursor)
        rm.clicked.connect(lambda: self.remove_me.emit(self))
        head.addWidget(rm)
        v.addLayout(head)

        self.desc = QLineEdit(desc)
        self.desc.setObjectName('DescEdit')
        self.desc.setPlaceholderText('Ajouter une description (ex : 0231GXDH – 2/3 Antenna)')
        self.desc.textChanged.connect(self.changed)
        v.addWidget(self.desc)

        # mesures complementaires (rapport d'evaluation uniquement) : visibilite geree par
        # on_report_type() / ci-dessous selon page.main.report_type(). Les valeurs ne sont pas
        # verifiees ici : elles sont lues telles quelles par extra_values().
        self.extra_w = QWidget()
        self.extra_w.setObjectName('ScrollHost')
        eg = QGridLayout(self.extra_w)
        eg.setContentsMargins(0, 0, 0, 0)
        eg.setHorizontalSpacing(6)
        eg.setVerticalSpacing(1)
        self.extra = {}
        for i, (k, lab, tip) in enumerate(EXTRA_FIELDS):
            e = QLineEdit((extra or {}).get(k, ''))
            e.setPlaceholderText('—')
            e.setToolTip(tip)
            e.textChanged.connect(self.changed)
            self.extra[k] = e
            eg.addWidget(label(lab.upper(), 'FieldLabel'), 0, i)
            eg.addWidget(e, 1, i)
        v.addWidget(self.extra_w)
        self.extra_w.setVisible(page.main.report_type() == 'evaluation')

        cnt = QHBoxLayout()
        cnt.setSpacing(6)
        self.c_f = label('', 'Counter')
        self.c_f.setProperty('bench', 'FIME')
        self.c_k = label('', 'Counter')
        self.c_k.setProperty('bench', 'Keolabs')
        cnt.addWidget(self.c_f)
        cnt.addWidget(self.c_k)
        # compteur des tests Combination : masque par refresh() quand il n'y en a aucun
        self.c_c = label('', 'Counter')
        self.c_c.setProperty('bench', 'Combi')
        cnt.addWidget(self.c_c)
        cnt.addStretch()
        v.addLayout(cnt)

        # zone de depot (affichee quand il n'y a aucun fichier ; masquee par refresh() sinon)
        self.drop = Clickable('DropZone')
        self.drop.setMinimumHeight(170)
        self.drop.clicked.connect(self.add_files)
        dl = QVBoxLayout(self.drop)
        dl.setSpacing(4)
        dl.addStretch()
        dl.addWidget(glyph('upload', 30, 'DropIcon'))
        t = label('Glissez-déposez vos rapports ici')
        t.setAlignment(Qt.AlignCenter)
        t.setStyleSheet('font-weight: 600;')
        dl.addWidget(t)
        t2 = label('ou cliquez pour parcourir  ·  FIME .docx  ·  Keolabs .pdf  ·  Combination .xlsx', 'Faint')
        t2.setAlignment(Qt.AlignCenter)
        dl.addWidget(t2)
        dl.addStretch()
        v.addWidget(self.drop, 1)

        # liste des fichiers : rapports dans une zone defilante (hauteur bornee 170-230 px)
        host = QWidget()
        self.list_l = QVBoxLayout(host)
        self.list_l.setContentsMargins(0, 0, 4, 0)
        self.list_l.setSpacing(4)
        self.list_s = scroll_wrap(host)
        self.list_s.setMinimumHeight(170)
        self.list_s.setMaximumHeight(230)
        v.addWidget(self.list_s, 1)

        foot = QHBoxLayout()
        foot.setSpacing(2)
        bf = button('Fichiers', 'add', C_ACCENT, 'Link', 'Ajouter des rapports (.docx / .pdf)')
        bf.clicked.connect(self.add_files)
        bd = button('Dossier', 'folder', C_ACCENT, 'Link', 'Ajouter tous les rapports d\'un dossier et sous-dossiers')
        bd.clicked.connect(self.add_dir)
        bx = button('Combination', 'add', C_ACCENT, 'Link', 'Ajouter des rapports de tests Combination '
                                                           '(.xlsx / .txt du banc interne)')
        bx.clicked.connect(self.add_combi)
        self.bc = button('Vider', 'clear', C_NEUTRAL, 'Ghost', 'Retirer tous les rapports de ce sample')
        self.bc.clicked.connect(self.clear)
        foot.addWidget(bf)
        foot.addWidget(bd)
        foot.addWidget(bx)
        foot.addStretch()
        foot.addWidget(self.bc)
        v.addLayout(foot)

        self.add_paths(paths)
        self.refresh()

    # ------------------------------------------------------------------ etat
    def set_index(self, i):
        """Numero (pastille de couleur) de la carte dans la grille.

        Parametre : i, index de la carte (0-based). Le numero affiche est i+1 ; la couleur
        cycle dans BADGE_COLORS. Ce numero est aussi celui utilise par label_text() si le nom est vide.
        """
        self.badge.setText(str(i + 1))
        self.badge.setStyleSheet('background: %s;' % BADGE_COLORS[i % len(BADGE_COLORS)])

    def extra_values(self):
        """Mesures saisies (freq, hini, hini_tx) -> dict de textes (espaces en bordure retires).

        Retour : {'freq': str, 'hini': str, 'hini_tx': str}, chaine vide si non saisi.
        """
        return {k: e.text().strip() for k, e in self.extra.items()}

    def label_text(self):
        """Nom du sample (ou 'Sample N' si le champ est vide, N = numero de la carte).

        Retour : str. C'est ce nom qui est transmis au Worker et utilise dans les slides.
        """
        return self.name.text().strip() or 'Sample %s' % self.badge.text()

    def counts(self):
        """(nombre de rapports FIME, nombre de rapports Keolabs).

        Les rapports Combination ne sont pas comptes ici (voir n_combi()).
        """
        nf = sum(1 for p in self.paths if guess_bench(p) == 'FIME')
        nk = sum(1 for p in self.paths if guess_bench(p) == 'Keolabs')
        return nf, nk

    def n_combi(self):
        """Nombre de rapports de tests Combination de la carte."""
        return sum(1 for p in self.paths if guess_bench(p) == 'Combi')

    def state(self):
        """'empty' (aucun rapport), 'combi' (uniquement des tests Combination), 'incomplete' (un seul banc
        EMVCo) ou 'ready' (deux bancs).

        Note : cette valeur brute est ensuite re-interpretee par refresh() selon le type de rapport
        ('incomplete' devient 'ready' en evaluation, 'combi' devient 'combi_ignored' en correlation).
        """
        nf, nk = self.counts()
        if not nf and not nk:
            return 'combi' if self.n_combi() else 'empty'
        return 'ready' if nf and nk else 'incomplete'

    def refresh(self):
        """Met a jour compteurs, pastille d'etat et zone de depot / liste de fichiers.

        Pas de parametre ni de retour : modifie uniquement les widgets de la carte.
        Le texte de la pastille (Vide / Prêt / ...) depend du type de rapport courant.
        """
        nf, nk = self.counts()
        self.c_f.setText('FIME · %d run%s' % (nf, 's' if nf > 1 else ''))
        self.c_k.setText('Keolabs · %d run%s' % (nk, 's' if nk > 1 else ''))
        set_prop(self.c_f, 'empty', nf == 0)
        set_prop(self.c_k, 'empty', nk == 0)
        nc = self.n_combi()
        self.c_c.setText('Combination · %d test%s' % (nc, 's' if nc > 1 else ''))
        self.c_c.setVisible(nc > 0)
        st = self.state()
        ev = self.page.main.report_type() == 'evaluation'
        if st == 'incomplete' and ev:
            st = 'ready'          # un seul banc : normal pour un rapport d'evaluation
        if st == 'combi' and not ev:
            st = 'combi_ignored'
        txt, kind, tip = {
            'empty': ('Vide', 'idle', 'Aucun rapport : ce sample sera ignoré'),
            'combi': ('Combination', 'ok', 'Tests Combination seuls : slides Combination du rapport d\'évaluation'),
            'combi_ignored': ('Combination', 'warn', 'Les tests Combination ne sont utilisés que par le rapport '
                                                     '« Évaluation produit » (Paramètres)'),
            'incomplete': ('Un seul banc', 'warn', 'Comparaison entre samples possible, mais pas de corrélation '
                                                   'FIME / Keolabs pour ce sample'),
            'ready': ('Prêt', 'ok', 'Rapports FIME et Keolabs présents'),
        }[st]
        self.status.setText(txt)
        self.status.setToolTip(tip)
        set_prop(self.status, 'kind', kind)
        self.drop.setVisible(not self.paths)
        self.list_s.setVisible(bool(self.paths))
        self.bc.setEnabled(bool(self.paths))

    def _rebuild_rows(self):
        """Reconstruit la liste visuelle des rapports (une FileRow par chemin de self.paths).

        Les anciennes lignes sont supprimees via deleteLater() (suppression differee par Qt).
        """
        while self.list_l.count():
            w = self.list_l.takeAt(0).widget()
            if w:
                w.deleteLater()
        for p in self.paths:
            r = FileRow(p)
            r.removed.connect(self.remove)
            self.list_l.addWidget(r)
        self.list_l.addStretch()

    # ------------------------------------------------------------------ fichiers
    def add_paths(self, paths):
        """Ajoute des rapports (fichiers ou dossiers, sans doublon) ; retourne le nombre ajoute.

        Parametre : paths, liste de fichiers / dossiers. Les doublons sont filtres sur le chemin
        normalise (un meme fichier depose deux fois n'est pas ajoute deux fois).
        Retour : int, nombre de nouveaux rapports (0 = rien de nouveau ; l'appelant affiche un toast).
        """
        new = [p for p in walk_reports(paths) if p not in self.paths]
        new = list(OrderedDict.fromkeys(new))
        if new:
            # tri : FIME d'abord (False < True), puis nom de fichier en minuscules
            self.paths = sorted(self.paths + new,
                                key=lambda p: (guess_bench(p) != 'FIME', os.path.basename(p).lower()))
            self._rebuild_rows()
            self.refresh()
            self.changed.emit()
        return len(new)

    def remove(self, path):
        """Retire un rapport de la carte.

        Parametre : path, chemin exact tel qu'il figure dans self.paths (signal FileRow.removed).
        """
        if path in self.paths:
            self.paths.remove(path)
            self._rebuild_rows()
            self.refresh()
            self.changed.emit()

    def clear(self):
        """Retire tous les rapports de la carte."""
        self.paths = []
        self._rebuild_rows()
        self.refresh()
        self.changed.emit()

    def add_files(self):
        """Boite de dialogue de choix de rapports (.docx / .pdf, et aussi .xlsx / .txt Combination).

        Memorise le dossier choisi (set_last_dir) pour les prochaines boites de dialogue.
        """
        main = self.page.main
        paths, _ = QFileDialog.getOpenFileNames(
            self, 'Rapports – ' + self.label_text(), main.last_dir(),
            'Rapports (*.docx *.pdf *.xlsx *.txt);;Rapport FIME (*.docx);;Rapport Keolabs (*.pdf);;'
            'Test Combination (*.xlsx *.txt)')
        if paths:
            main.set_last_dir(os.path.dirname(paths[0]))
            self._report(self.add_paths(paths))

    def add_combi(self):
        """Boite de dialogue dediee aux rapports de tests Combination (.xlsx / .txt).

        Meme logique que add_files, mais filtree sur les tests Combination (banc interne).
        """
        main = self.page.main
        paths, _ = QFileDialog.getOpenFileNames(
            self, 'Tests Combination – ' + self.label_text(), main.last_dir(),
            'Tests Combination (*.xlsx *.txt);;Tous les fichiers (*.*)')
        if paths:
            main.set_last_dir(os.path.dirname(paths[0]))
            self._report(self.add_paths(paths))

    def add_dir(self):
        """Boite de dialogue de choix d'un dossier (rapports recherches dans les sous-dossiers).

        Le dossier est passe tel quel a add_paths -> walk_reports qui le parcourt recursivement.
        """
        main = self.page.main
        d = QFileDialog.getExistingDirectory(self, 'Dossier de rapports – ' + self.label_text(), main.last_dir())
        if d:
            main.set_last_dir(d)
            self._report(self.add_paths([d]))

    def _report(self, n):
        """Notification (toast) du nombre de rapports ajoutes.

        Parametre : n, nombre de rapports effectivement ajoutes (0 = avertissement 'aucun reconnu').
        """
        if n:
            self.page.main.toast('%d rapport%s ajouté%s à « %s »' % (n, 's' * (n > 1), 's' * (n > 1),
                                                                     self.label_text()), 'ok')
        else:
            self.page.main.toast('Aucun nouveau rapport reconnu (.docx / .pdf EMVCo, .xlsx / .txt Combination)',
                                 'warn')

    # ------------------------------------------------------------------ drag & drop
    # Les 4 methodes suivantes sont des gestionnaires Qt (appeles par le framework, pas par le code).
    def dragEnterEvent(self, e):
        """Glisser-deposer : accepte les fichiers et surligne la carte."""
        if e.mimeData().hasUrls():
            e.acceptProposedAction()
            set_prop(self, 'drag', True)

    def dragMoveEvent(self, e):
        """Glisser-deposer : accepte le survol tant qu'il s'agit de fichiers."""
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        """Glisser-deposer : retire le surlignage."""
        set_prop(self, 'drag', False)

    def dropEvent(self, e):
        """Glisser-deposer : ajoute les fichiers / dossiers deposes."""
        set_prop(self, 'drag', False)
        self._report(self.add_paths(urls_to_paths(e.mimeData())))
        e.acceptProposedAction()


class DropFrame(Clickable):
    """Cadre cliquable qui accepte un depot de fichiers / dossiers.

    Signal 'dropped' (list de chemins str) emis au depot. Utilise pour le bandeau d'import
    intelligent, la carte 'Ajouter un sample' et la carte 'Ajouter' (SamplesPage).
    """
    dropped = pyqtSignal(list)

    def __init__(self, name):
        """Parametre : name, objectName (style QSS, ex : 'Banner', 'AddCard')."""
        super().__init__(name)
        self.setProperty('drag', False)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, e):
        """Glisser-deposer : accepte les fichiers et surligne le cadre."""
        if e.mimeData().hasUrls():
            e.acceptProposedAction()
            set_prop(self, 'drag', True)

    def dragLeaveEvent(self, e):
        """Glisser-deposer : retire le surlignage."""
        set_prop(self, 'drag', False)

    def dropEvent(self, e):
        """Glisser-deposer : emet 'dropped' avec la liste des chemins."""
        set_prop(self, 'drag', False)
        e.acceptProposedAction()
        self.dropped.emit(urls_to_paths(e.mimeData()))


# =========================================================================== page 1 : samples
class SamplesPage(QWidget):
    """Etape 1 : import intelligent + grille de cartes sample (nombre de colonnes adaptatif).

    Signal 'changed' emis a chaque modification des samples ou de leurs rapports.
    self.cards : liste des SampleCard dans l'ordre d'affichage.
    """
    changed = pyqtSignal()

    def __init__(self, main):
        """Parametre : main, fenetre Main (acces aux toasts, dossiers, type de rapport)."""
        super().__init__()
        self.main = main
        self.setObjectName('Page')
        self.cards = []
        self._cols = 0
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        inner = QWidget()
        v = QVBoxLayout(inner)
        v.setContentsMargins(36, 8, 36, 28)
        v.setSpacing(18)
        outer.addWidget(scroll_wrap(inner))
        self.scroll = inner

        # bandeau d'import intelligent
        ban = DropFrame('Banner')
        ban.setCursor(Qt.ArrowCursor)
        ban.dropped.connect(self.smart_import)
        shadow(ban, 20, 2)
        h = QHBoxLayout(ban)
        h.setContentsMargins(20, 16, 20, 16)
        h.setSpacing(16)
        bi = glyph('import', 20, 'BannerIcon')
        bi.setFixedSize(44, 44)
        h.addWidget(bi)
        tv = QVBoxLayout()
        tv.setSpacing(2)
        tv.addWidget(label('Import intelligent', 'SectionTitle'))
        tv.addWidget(label('Déposez ici un dossier de campagne (ex. contenant « FIME Report » et « Keolabs_Report ») : '
                           'les rapports sont automatiquement répartis par sample (Sample1, Sample2…).', 'Muted',
                           wrap=True))
        h.addLayout(tv, 1)
        bimp = button('Importer un dossier…', 'folder_open', C_ACCENT, tip='Ctrl+I')
        bimp.clicked.connect(self.import_dialog)
        h.addWidget(bimp)
        v.addWidget(ban)

        # barre d'outils
        tb = QHBoxLayout()
        self.count_lbl = label('', 'SectionTitle')
        tb.addWidget(self.count_lbl)
        tb.addStretch()
        b_add = button('Ajouter un sample', 'add', C_ACCENT, tip='Ctrl+N')
        b_add.clicked.connect(lambda: self.add_sample())
        b_clr = button('Tout effacer', 'delete', C_NEUTRAL, 'Ghost', 'Supprimer tous les samples')
        b_clr.clicked.connect(self.clear_all)
        tb.addWidget(b_add)
        tb.addWidget(b_clr)
        v.addLayout(tb)

        # grille de cartes
        self.grid_w = QWidget()
        self.grid_w.setObjectName('ScrollHost')
        self.grid = QGridLayout(self.grid_w)
        self.grid.setContentsMargins(0, 0, 0, 0)
        self.grid.setSpacing(18)
        v.addWidget(self.grid_w)
        v.addStretch()

        self.add_card = DropFrame('AddCard')
        self.add_card.setMinimumHeight(300)
        self.add_card.setMinimumWidth(330)
        self.add_card.clicked.connect(lambda: self.add_sample())
        self.add_card.dropped.connect(lambda ps: self.add_sample(paths=ps))
        al = QVBoxLayout(self.add_card)
        al.addStretch()
        al.addWidget(glyph('add', 28))
        t = label('Ajouter un sample')
        t.setAlignment(Qt.AlignCenter)
        t.setStyleSheet('font-weight: 700; font-size: 11pt;')
        al.addWidget(t)
        t2 = label('ou déposez des rapports ici', 'Faint')
        t2.setAlignment(Qt.AlignCenter)
        al.addWidget(t2)
        al.addStretch()

    # ------------------------------------------------------------------ gestion des cartes
    def add_sample(self, name=None, desc='', paths=(), quiet=False, extra=None):
        """Ajoute une carte sample (eventuellement avec rapports et mesures) et la retourne.

        Parametres : name (sinon 'Sample N' avec N = nombre de cartes + 1), desc, paths (rapports
        initiaux), quiet (True = pas de focus ni de toast, utilise a la restauration / import),
        extra (mesures). Retour : la SampleCard creee.
        """
        c = SampleCard(self, name or 'Sample %d' % (len(self.cards) + 1), desc, extra=extra)
        c.changed.connect(self._changed)
        c.remove_me.connect(self.remove_sample)
        self.cards.append(c)
        n = c.add_paths(paths) if paths else 0
        self.relayout(force=True)
        self._changed()
        if not quiet:
            c.name.setFocus()
            c.name.selectAll()
            if paths:
                self.main.toast('« %s » créé avec %d rapport%s' % (c.label_text(), n, 's' * (n > 1)), 'ok')
        return c

    def remove_sample(self, c):
        """Supprime une carte (confirmation si elle contient des rapports).

        Parametre : c, SampleCard a retirer (signal remove_me). Ne fait rien si l'utilisateur refuse.
        """
        if c.paths and QMessageBox.question(
                self, APP_NAME, 'Supprimer « %s » et ses %d rapport(s) ?' % (c.label_text(), len(c.paths)),
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        self.cards.remove(c)
        c.setParent(None)
        c.deleteLater()
        self.relayout(force=True)
        self._changed()

    def clear_all(self):
        """Supprime toutes les cartes (avec confirmation)."""
        if not self.cards:
            return
        if any(c.paths for c in self.cards) and QMessageBox.question(
                self, APP_NAME, 'Supprimer tous les samples et leurs rapports ?',
                QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        for c in self.cards:
            c.setParent(None)
            c.deleteLater()
        self.cards = []
        self.relayout(force=True)
        self._changed()

    def _changed(self):
        """Met a jour le compteur 'N samples - N rapports' et previent la fenetre (signal 'changed').

        Appele a chaque ajout / suppression de sample ou de rapport. Ne prend ni parametre ni retour.
        """
        n = len(self.cards)
        nr = sum(len(c.paths) for c in self.cards)
        self.count_lbl.setText('%d sample%s  ·  %d rapport%s' % (n, 's' * (n > 1), nr, 's' * (nr > 1)))
        self.changed.emit()

    def relayout(self, force=False):
        """Replace les cartes dans la grille selon la largeur disponible (1 a 4 colonnes).

        Parametre : force, True = reconstruit la grille meme si le nombre de colonnes n'a pas change.
        Calcul : 360 px par carte + 18 px d'espacement, 72 px de marge de chaque cote deja retirees.
        La carte 'Ajouter un sample' (add_card) est toujours la derniere case de la grille.
        """
        w = max(1, self.width() - 72)
        cols = max(1, min(4, (w + 18) // (360 + 18)))
        if cols == self._cols and not force:
            return
        self._cols = cols
        while self.grid.count():
            self.grid.takeAt(0)
        items = self.cards + [self.add_card]
        for i, c in enumerate(self.cards):
            c.set_index(i)
        for i, wdg in enumerate(items):
            self.grid.addWidget(wdg, i // cols, i % cols)
        for k in range(4):
            self.grid.setColumnStretch(k, 1 if k < cols else 0)

    def resizeEvent(self, e):
        """Redimensionnement de la fenetre : recalcule la grille."""
        super().resizeEvent(e)
        self.relayout()

    # ------------------------------------------------------------------ import intelligent
    def import_dialog(self):
        """Boite de dialogue de l'import intelligent (choix d'un dossier de campagne).

        Raccourci Ctrl+I. Memorise le dossier choisi puis appelle smart_import.
        """
        d = QFileDialog.getExistingDirectory(self, 'Dossier de campagne à importer', self.main.last_dir())
        if d:
            self.main.set_last_dir(d)
            self.smart_import([d])

    def smart_import(self, roots):
        """Import intelligent : repartit les rapports par 'SampleN' (voir group_by_sample),
        cree ou complete les cartes et remplit la description.
        """
        groups = group_by_sample(roots)
        if not groups:
            self.main.toast('Aucun rapport .docx / .pdf trouvé dans cette sélection', 'warn')
            return
        # samples encore vierges : on les remplace par le resultat de l'import
        # (sinon on fusionne : une carte existante nommee 'Sample N' recoit les nouveaux rapports)
        if all(not c.paths for c in self.cards):
            for c in self.cards:
                c.setParent(None)
                c.deleteLater()
            self.cards = []
        by_name = {c.label_text().lower().replace(' ', ''): c for c in self.cards}
        n_files, n_new = 0, 0
        for num in sorted(groups, key=lambda k: (k is None, k or 0)):
            g = groups[num]
            name = 'Sample %d' % num if num is not None else 'Non classés'
            c = by_name.get(name.lower().replace(' ', ''))
            if c is None:
                c = self.add_sample(name, quiet=True)
                n_new += 1
            n_files += c.add_paths(g['files'])
            if g['desc'] and not c.desc.text().strip():
                c.desc.setText(g['desc'])
        self.relayout(force=True)
        self._changed()
        self.main.toast('Import : %d rapport%s réparti%s sur %d sample%s%s' % (
            n_files, 's' * (n_files > 1), 's' * (n_files > 1), len(groups), 's' * (len(groups) > 1),
            ' (%d créé%s)' % (n_new, 's' * (n_new > 1)) if n_new else ''), 'ok' if n_files else 'warn')


# =========================================================================== page 2 : parametres
class SettingsPage(QWidget):
    """Etape 2 : type de rapport, textes, infos d'evaluation, contenu, mode des verdicts, sortie.

    Toutes les valeurs sont lues depuis QSettings a la construction (st.value(...)) et sauvegardees
    par Main._save(). Signal 'changed' emis a chaque modification (rafraichit la barre du bas).
    Les cartes affichees dependent du type de rapport : 'correlation' masque l'evaluation et
    inversement (voir set_type).
    """
    changed = pyqtSignal()

    def __init__(self, main):
        """Parametre : main, fenetre Main (acces aux settings et aux callbacks on_report_type)."""
        super().__init__()
        self.main = main
        self.setObjectName('Page')
        st = main.settings                    # QSettings ; st.value(cle, defaut) renvoie des str
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        inner = QWidget()
        v = QVBoxLayout(inner)
        v.setContentsMargins(36, 8, 36, 28)
        v.setSpacing(18)
        outer.addWidget(scroll_wrap(inner))

        # --- type de rapport
        c, cv = card('Type de rapport', 'Quel PowerPoint voulez-vous produire ?')
        h = QHBoxLayout()
        h.setSpacing(14)
        self.type_cards = []
        for k, (t, d) in REPORT_TYPES.items():
            o = OptionCard(k, t, d)
            o.clicked.connect(lambda k=k: self.set_type(k))
            self.type_cards.append(o)
            h.addWidget(o, 1)
        cv.addLayout(h)
        v.addWidget(c)

        # --- presentation
        c, cv = card('Présentation du rapport', 'Textes affichés sur la page de titre et en pied de page des slides.')
        g = QGridLayout()
        g.setHorizontalSpacing(18)
        g.setVerticalSpacing(6)
        self.title = QLineEdit(st.value('title', 'Corrélation FIME / Keolabs'))
        self.subtitle = QLineEdit(st.value('subtitle', ''))
        self.subtitle.setPlaceholderText('ex : Campagne EMVCo 3.2 Type A – Novembre 2026  (automatique si vide)')
        self.footer = QLineEdit(st.value('footer', ''))
        self.footer.setPlaceholderText('ex : THALES GROUP LIMITED DISTRIBUTION  (optionnel)')
        g.addWidget(label('TITRE', 'FieldLabel'), 0, 0)
        g.addWidget(label('SOUS-TITRE', 'FieldLabel'), 0, 1)
        g.addWidget(self.title, 1, 0)
        g.addWidget(self.subtitle, 1, 1)
        g.addWidget(label('PIED DE PAGE', 'FieldLabel'), 2, 0)
        g.addWidget(self.footer, 3, 0, 1, 2)
        g.setRowMinimumHeight(2, 28)
        g.setColumnStretch(0, 2)
        g.setColumnStretch(1, 3)
        cv.addLayout(g)
        v.addWidget(c)

        # --- informations du rapport d'evaluation (rapport type Thales)
        # Champs texte (cle dans self.ev, lue par eval_opts). Les cles 'eval_<cle>' sont
        # persistees dans QSettings par Main._save().
        c, cv = card('Informations du rapport d\'évaluation',
                     'Reprises sur la page de titre, la slide « Samples type » et la slide Contact. Tout est '
                     'optionnel. Les mesures par sample (fréquence, Hini) se saisissent sur les cartes '
                     'de l\'étape 1.')
        self.eval_card = c
        g = QGridLayout()
        g.setHorizontalSpacing(18)
        g.setVerticalSpacing(4)
        self.ev = {}
        fields = [('author', 'AUTEUR', 'ex : C.Colombard'), ('product', 'PRODUIT (slide « RF Eval »)',
                                                             'ex : R17 chip (Kona metal card)'),
                  ('chip', 'CHIP', 'ex : G343 chip - R17 (with job letter J3F)'),
                  ('structure', 'STRUCTURE', 'ex : Metal on front + ferrite / PVC back'),
                  ('tests', 'TESTS RÉALISÉS', 'ex : Frequency & q factor / Hini / Combination tests & EMVco'),
                  ('freq_target', 'FRÉQUENCE CIBLE (MHz)', 'ex : 17'),
                  ('bench', 'NOM DU BANC (colonne de synthèse)', 'ex : EMVco (internal)  — automatique si vide'),
                  ('contact_name', 'CONTACT – NOM', 'ex : Claude Colombard'),
                  ('contact_service', 'CONTACT – SERVICE', 'ex : IMT RF Dev'),
                  ('contact_phone', 'CONTACT – TÉLÉPHONE', 'ex : 6542'),
                  ('contact_mail', 'CONTACT – E-MAIL', 'ex : prenom.nom@thalesgroup.com')]
        for i, (k, lab, ph) in enumerate(fields):
            e = QLineEdit(st.value('eval_' + k, ''))
            e.setPlaceholderText(ph)
            self.ev[k] = e
            r, col = divmod(i, 2)
            g.addWidget(label(lab, 'FieldLabel'), r * 2, col)
            g.addWidget(e, r * 2 + 1, col)
        cv.addLayout(g)
        # schema 3D des positions : genere par Excel (classeur 'EMVCO view antenna...') ou dessine en Python.
        # Le bouton n'est actif que si Excel est installe (excel_view.excel_available) ; sinon la
        # valeur 'excel' sauvegardee est ignoree et le schema Python est utilise.
        h = QHBoxLayout()
        h.setSpacing(14)
        has_xl = excel_view.excel_available()
        self.view_excel = Toggle(has_xl and st.value('eval_view3d', 'excel') == 'excel')
        self.view_excel.setEnabled(has_xl)
        h.addWidget(self.view_excel, 0, Qt.AlignTop)
        tv = QVBoxLayout()
        tv.setSpacing(2)
        tv.addWidget(label('Schéma 3D des positions généré par Excel', 'OptionTitle'))
        tv.addWidget(label('Utilise le classeur « EMVCO view antenna extrem positions.xlsm » : les points sont '
                           'colorés selon les verdicts puis le graphique Excel est inséré dans le PowerPoint '
                           '(quelques secondes de plus).' if has_xl else
                           'Excel n\'est pas installé sur ce PC : le schéma sera dessiné par l\'application.',
                           'Muted', wrap=True))
        h.addLayout(tv, 1)
        cv.addLayout(h)
        v.addWidget(c)

        # --- contenu : cles 'compare' (partie 1) et 'correlation' (partie 2) ; stockees en 'part_<cle>'
        c, cv = card('Contenu du PowerPoint', 'Choisissez les parties à générer.')
        self.parts_card = c
        self.parts = {}                       # cle -> Toggle (coche = partie generee)
        for key, title, desc in (
                ('compare', 'Partie 1 – Comparaison des samples',
                 'Les samples superposés sur les mêmes graphes : PASS/FAIL par test, CAB111 (ratio R, carte, '
                 'référence), LMA CA131, FDT CA144 + tableau de synthèse. Nécessite au moins 2 samples.'),
                ('correlation', 'Partie 2 – Corrélation FIME / Keolabs',
                 'Pour chaque sample, comparaison des deux bancs : verdicts identiques, écarts LMA, FDT. '
                 'Nécessite les rapports des deux bancs.')):
            h = QHBoxLayout()
            h.setSpacing(14)
            t = Toggle(st.value('part_' + key, 'true') == 'true')
            t.toggled.connect(self.changed)
            self.parts[key] = t
            h.addWidget(t, 0, Qt.AlignTop)
            tv = QVBoxLayout()
            tv.setSpacing(2)
            tv.addWidget(label(title, 'OptionTitle'))
            tv.addWidget(label(desc, 'Muted', wrap=True))
            h.addLayout(tv, 1)
            cv.addLayout(h)
        v.addWidget(c)

        # --- mode de comparaison
        c, cv = card('Comparaison des verdicts',
                     'Comment combiner les verdicts lorsqu\'un banc a plusieurs runs pour un même sample ?')
        h = QHBoxLayout()
        h.setSpacing(14)
        self.options = []
        for k, (t, d) in MODE_INFO.items():
            o = OptionCard(k, t, d)
            o.clicked.connect(lambda k=k: self.set_mode(k))
            self.options.append(o)
            h.addWidget(o, 1)
        cv.addLayout(h)
        v.addWidget(c)
        self.mode = None
        self.set_mode(st.value('mode', 'worst'))

        # --- sortie
        c, cv = card('Fichier de sortie')
        cv.addWidget(label('EMPLACEMENT DU POWERPOINT', 'FieldLabel'))
        h = QHBoxLayout()
        self.out = QLineEdit(st.value('out', os.path.join(os.path.expanduser('~'), 'Desktop',
                                                          'Correlation_FIME_Keolabs.pptx')))
        h.addWidget(self.out, 1)
        b = button('Parcourir…', 'folder', C_ACCENT)
        b.clicked.connect(self.choose_out)
        h.addWidget(b)
        cv.addLayout(h)
        h = QHBoxLayout()
        h.setSpacing(10)
        self.open_after = Toggle(st.value('open_after', 'true') == 'true')
        h.addWidget(self.open_after)
        h.addWidget(label('Ouvrir automatiquement le PowerPoint à la fin de la génération'))
        h.addStretch()
        cv.addLayout(h)
        v.addWidget(c)

        # --- criteres (informatif, ne modifie aucun calcul : les seuils reels sont dans analysis.py)
        # ATTENTION : les seuils 10 % (LMA) et 1 /fc (FDT) sont ecrits en dur dans ce texte ;
        # si on les change dans analysis / report, il faut aussi mettre a jour ce libelle.
        c, cv = card('Critères d\'analyse', 'Règles appliquées lors de la comparaison (pour information).')
        crit = [
            ('check', '« Points comparés » = couples (test × position) présents dans les rapports des deux bancs.'),
            ('info', 'CA151 (pré-vérification) est exclu de la comparaison des verdicts.'),
            ('chart', 'Écart LMA (CA131) = |Vpp min Keolabs − Vpp min FIME| / FIME, moyenne des runs, par position.'
                      '  Alerte au-delà de 10 %.'),
            ('chart', 'FDT (CA144) : plage acceptée [%g ; +%g] /fc autour de la FDT nominale (n·128+84 / n·128+20).'
                      '  Alerte si l\'écart entre bancs dépasse 1 /fc.' % (FDT_LO, FDT_HI)),
            ('warn', 'Run LMA atypique : écart moyen > 10 % par rapport à la médiane des autres runs '
                     '(souvent un problème de positionnement de la carte).'),
        ]
        for gname, txt in crit:
            r = QHBoxLayout()
            r.setSpacing(10)
            gi = glyph(gname, 13, 'Muted')
            gi.setFixedWidth(18)
            r.addWidget(gi, 0, Qt.AlignTop)
            r.addWidget(label(txt, 'Muted', wrap=True), 1)
            cv.addLayout(r)
        v.addWidget(c)
        self.crit_card = c
        v.addStretch()

        for w in (self.title, self.subtitle, self.footer, self.out):
            w.textChanged.connect(self.changed)
        self.open_after.toggled.connect(self.changed)
        # set_type est appele APRES la construction des widgets (il masque / affiche des cartes).
        # self.rtype = None force le premier passage a ne pas etre court-circuite par 'if k == self.rtype'.
        self.rtype = None
        self.set_type(st.value('report_type', 'correlation'))

    def set_type(self, k):
        """Choisit le type de rapport ('correlation' ou 'evaluation') et affiche / masque
        les cartes de parametres correspondantes.
        """
        if k not in REPORT_TYPES:
            k = 'correlation'
        if k == self.rtype:
            return
        self.rtype = k
        ev = k == 'evaluation'
        for o in self.type_cards:
            o.setSelected(o.key == k)
        self.eval_card.setVisible(ev)
        self.parts_card.setVisible(not ev)
        self.crit_card.setVisible(not ev)
        # titre par defaut adapte au type de rapport
        defaults = ('Corrélation FIME / Keolabs', 'EMVCo Evaluation', '')
        if self.title.text().strip() in defaults:
            self.title.setText('EMVCo Evaluation' if ev else 'Corrélation FIME / Keolabs')
        self.main.on_report_type(k)
        self.changed.emit()

    def eval_opts(self):
        """Textes du rapport d'evaluation (titre, auteur, chip, contact...) -> dict.

        Retour : dict { cle_champ : str } ; contient aussi 'title', 'subtitle', 'footer' et
        'view3d' ('excel' ou 'python'). Les cles sont celles de la liste 'fields' de __init__.
        """
        o = {k: e.text().strip() for k, e in self.ev.items()}
        o.update(title=self.title.text().strip(), subtitle=self.subtitle.text().strip(),
                 footer=self.footer.text().strip(),
                 view3d='excel' if self.view_excel.isChecked() else 'python')
        return o

    def set_mode(self, k):
        """Choisit le mode de combinaison des verdicts ('worst', 'first', 'majority')."""
        if k not in MODE_INFO:
            k = 'worst'
        self.mode = k
        for o in self.options:
            o.setSelected(o.key == k)
        self.changed.emit()

    def choose_out(self):
        """Boite de dialogue du fichier PowerPoint de sortie (ajoute '.pptx' si absent)."""
        p, _ = QFileDialog.getSaveFileName(self, 'Enregistrer le PowerPoint', self.out.text(), 'PowerPoint (*.pptx)')
        if p:
            self.out.setText(p if p.lower().endswith('.pptx') else p + '.pptx')

    def selected_parts(self):
        """Parties du rapport de correlation cochees ('compare', 'correlation').

        Retour : tuple de cles (ordre d'insertion du dict self.parts). Vide si rien n'est coche.
        """
        return tuple(k for k, t in self.parts.items() if t.isChecked())

    def out_path(self):
        """Chemin de sortie saisi, complete par '.pptx' si besoin.

        Retour : str (chaine vide si le champ est vide : checks() le signale comme erreur).
        """
        p = self.out.text().strip()
        if p and not p.lower().endswith('.pptx'):
            p += '.pptx'
        return p


# =========================================================================== page 3 : generation
class ResultCard(QFrame):
    """Carte de synthese d'un sample (etape 3, apres generation) : metriques + points d'attention.

    Trois variantes selon les donnees du sample S (objet produit par analysis.analyse_sample) :
      - 'Combination seul' : aucun rapport EMVCo, seulement des tests Combination (S.combis) ;
      - 'FIME seul' / 'Keolabs seul' : un seul banc, pas de correlation ;
      - 'Corrélé' / 'À examiner' : les deux bancs (verdicts identiques, LMA, FDT).
    Parametres : S, resultat d'analyse du sample ; idx, index d'affichage (pastille de couleur).
    """
    def __init__(self, S, idx):
        super().__init__()
        self.setObjectName('Card')
        shadow(self)
        v = QVBoxLayout(self)
        v.setContentsMargins(20, 18, 20, 18)
        v.setSpacing(12)
        h = QHBoxLayout()
        h.setSpacing(10)
        b = label(str(idx + 1), 'IndexBadge')
        b.setFixedSize(28, 28)
        b.setAlignment(Qt.AlignCenter)
        b.setStyleSheet('background: %s;' % BADGE_COLORS[idx % len(BADGE_COLORS)])
        h.addWidget(b)
        tv = QVBoxLayout()
        tv.setSpacing(0)
        tv.addWidget(label(S.name, 'SectionTitle'))
        if S.desc:
            tv.addWidget(label(S.desc, 'Faint'))
        h.addLayout(tv, 1)
        # S.combis n'existe que si Worker.run l'a affecte ; getattr evite une erreur sinon.
        combis = getattr(S, 'combis', [])
        # Trois cas exclusifs : no_emv (Combination seul) puis single (un banc) puis le cas normal
        no_emv = not (S.fime or S.keo)    # uniquement des tests Combination
        single = not (S.fime and S.keo)   # sample teste sur un seul banc : pas de correlation
        if no_emv:
            # pire condition = score Combination le plus bas ; reussi si cette condition passe (>= 90 %)
            worst = min(combis, key=lambda c: c.score) if combis else None
            ok = worst is not None and worst.passed
            h.addWidget(pill('Combination', 'ok' if ok else 'warn'), 0, Qt.AlignTop)
        elif single:
            reps = S.fime or S.keo
            # points (test x position) du banc unique, hors tests exclus (CA151) et hors verdicts vides
            pts = {k for r in reps for k, vv in r.verdicts.items() if k[0] not in EXCLUDED_TESTS and vv}
            agg = [_agg([r.verdicts.get(k) for r in reps], 'worst') for k in pts]
            n_pass, n_fail = agg.count('PASS'), agg.count('FAIL')
            vpp = [x for runs in S.lma_runs.values() for x in runs.values()]
            # R CAB111 (z = 0) de chaque run, seulement si la mesure de carte est valide (picc > 0)
            rr = [r.cab['000']['r'] for r in reps
                  if r.cab.get('000', {}).get('r') is not None and r.cab['000'].get('picc', 0) > 0]
            ok = not n_fail and not any(x > 1 for x in rr)
            h.addWidget(pill('%s seul' % ('FIME' if S.fime else 'Keolabs'), 'ok' if ok else 'warn'), 0, Qt.AlignTop)
        else:
            ok = sample_status(S) == 'ok'     # statut global calcule par analysis.sample_status
            h.addWidget(pill('Corrélé' if ok else 'À examiner', 'ok' if ok else 'warn'), 0, Qt.AlignTop)
        v.addLayout(h)

        g = QGridLayout()
        g.setHorizontalSpacing(20)
        g.setVerticalSpacing(2)

        def metric(col, value, lab, warn):
            """Ajoute une metrique (grande valeur coloree + libelle) a la carte.

            Parametres : col (colonne de la grille), value (texte affiche, '—' = pas de donnee),
            lab (libelle, '\\n' pour deux lignes), warn (True = couleur d'alerte).
            """
            m = label(value, 'Metric')
            m.setProperty('kind', 'idle' if value == '—' else ('warn' if warn else 'ok'))
            g.addWidget(m, 0, col)
            g.addWidget(label(lab, 'MetricLabel', wrap=True), 1, col)

        if no_emv:
            pct = None
            nret = sum(len(c.retested) for c in combis)
            metric(0, '-' if worst is None else '%.1f %%' % worst.score, 'Score Combination\n(pire condition)',
                   not ok)
            metric(1, str(len(combis)), 'Conditions\ntestees', False)
            metric(2, str(nret), 'Retests\nmanuels', nret > 0)
        elif single:
            pct = None
            metric(0, '%d/%d' % (n_pass, len(agg)) if agg else '—', 'Points PASS\n%d FAIL' % n_fail, n_fail > 0)
            metric(1, '%.1f' % min(vpp) if vpp else '—', 'Vpp min mini\nmV (CA131)', False)
            metric(2, '%.2f' % (sum(rr) / len(rr)) if rr else '—', 'CAB111 R moy.\n(z = 0)', any(x > 1 for x in rr))
        else:
            # pourcentage de points (test x position) dont le verdict est identique entre les deux bancs
            pct = 100.0 * S.n_same / S.n_common if S.n_common else None
            metric(0, '—' if pct is None else '%.0f %%' % pct, 'Verdicts\nidentiques', pct is not None and pct < 100)
            metric(1, '—' if S.lma_mean_rel is None else '%.1f %%' % S.lma_mean_rel, 'Écart LMA\nmoyen (CA131)',
                   S.lma_mean_rel is not None and S.lma_mean_rel > 10)
            metric(2, '—' if S.fdt_max_delta is None else '%.2f' % S.fdt_max_delta, 'FDT Δ max\n/fc (CA144)',
                   (S.fdt_max_delta is not None and S.fdt_max_delta > 1) or not S.fdt_all_ok)
        v.addLayout(g)
        if pct is not None:
            bar = QProgressBar()
            bar.setObjectName('MiniBar')
            bar.setRange(0, max(1, S.n_common))
            bar.setValue(S.n_same)
            bar.setProperty('kind', 'ok' if S.n_same == S.n_common else 'warn')
            bh = QHBoxLayout()
            bh.setSpacing(10)
            bh.addWidget(bar, 1)
            bh.addWidget(label('%d / %d points' % (S.n_same, S.n_common), 'Faint'))
            v.addLayout(bh)

        notes = []
        if S.diffs:
            notes.append(('warn', '%d écart(s) de verdict entre bancs' % len(S.diffs)))
        if not S.fdt_all_ok and not single:
            notes.append(('warn', 'Certaines FDT sont hors de la plage acceptée'))
        for lab, dev, _ in S.lma_outliers:
            notes.append(('warn', 'Run LMA atypique : %s (%.0f %% d\'écart)' % (lab, dev)))
        # liste (libelle du run, R CAB111 z=0) pour tous les runs des deux bancs (picc > 0 seulement)
        cab = [(lab, r.cab['000']['r']) for lab, r in list(zip(S.fime_labels, S.fime)) + list(zip(S.keo_labels, S.keo))
               if r.cab.get('000', {}).get('r') is not None and r.cab['000'].get('picc', 0) > 0]
        if cab:
            notes.append(('warn' if any(v > 1 for _, v in cab) else 'check',
                          'CAB111 R (z=0) : ' + ', '.join('%s %.2f' % c for c in cab)))
        # points testes sur un seul banc (non comparables) ; signales en info
        n1 = len(S.only_fime) + len(S.only_keo)
        if n1 and not single:
            notes.append(('info', '%d point(s) testé(s) sur un seul banc' % n1))
        if no_emv:
            notes.append(('info', 'Aucun rapport EMVCo : seuls les tests Combination sont analysés'))
            for c in combis:
                if not c.passed:
                    notes.append(('warn', 'Combination %s : %.1f %% (< 90 %%)' % (c.condition, c.score)))
                if c.sample_mismatch:
                    notes.append(('warn', 'Combination %s : la feuille cite le Sample %d'
                                  % (c.condition, c.sample_mismatch)))
        elif not S.fime or not S.keo:
            notes.append(('info', 'Un seul banc (%s) : pas de corrélation' % ('Keolabs' if not S.fime else 'FIME')))
        if not [n for n in notes if n[0] != 'check']:
            notes.append(('check', 'Aucune anomalie détectée'))
        for gname, txt in notes:
            r = QHBoxLayout()
            r.setSpacing(8)
            gi = glyph(gname, 12, 'CheckIcon')
            gi.setProperty('kind', {'warn': 'warn', 'check': 'ok'}.get(gname, 'idle'))
            gi.setFixedWidth(16)
            r.addWidget(gi)
            r.addWidget(label(txt, 'Muted', wrap=True), 1)
            v.addLayout(r)
        v.addStretch()


class GeneratePage(QWidget):
    """Etape 3 : check-list, progression, cartes de resultats et journal detaille.

    Cycle d'affichage : start() (progression visible) -> progress() (mises a jour) ->
    finish() (cartes de resultats) ou fail() (message d'erreur + journal ouvert).
    """
    def __init__(self, main):
        """Parametre : main, fenetre Main (acces a generate() et aux dossiers)."""
        super().__init__()
        self.main = main
        self.setObjectName('Page')
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        inner = QWidget()
        v = QVBoxLayout(inner)
        v.setContentsMargins(36, 8, 36, 28)
        v.setSpacing(18)
        outer.addWidget(scroll_wrap(inner))

        # --- verification (contenu rempli par set_checks, a chaque refresh sur cette page)
        c, cv = card('Vérification avant génération')
        self.checks_l = QVBoxLayout()
        self.checks_l.setSpacing(8)
        cv.addLayout(self.checks_l)
        v.addWidget(c)

        # --- progression
        self.prog_card, pv = card()
        h = QHBoxLayout()
        self.prog_ico = glyph('sync', 18, 'CheckIcon')
        self.prog_ico.setFixedWidth(24)
        h.addWidget(self.prog_ico)
        self.prog_title = label('Génération en cours…', 'SectionTitle')
        h.addWidget(self.prog_title, 1)
        self.prog_pct = label('0 %', 'SectionTitle')
        h.addWidget(self.prog_pct)
        pv.addLayout(h)
        self.bar = QProgressBar()
        pv.addWidget(self.bar)
        self.prog_step = label('', 'Muted')
        pv.addWidget(self.prog_step)
        self.prog_card.hide()
        v.addWidget(self.prog_card)

        # --- resultats
        self.res_w = QWidget()
        self.res_w.setObjectName('ScrollHost')
        rv = QVBoxLayout(self.res_w)
        rv.setContentsMargins(0, 6, 0, 0)
        rv.setSpacing(14)
        h = QHBoxLayout()
        h.addWidget(label('Synthèse des résultats', 'SectionTitle'))
        h.addStretch()
        self.b_open = button('Ouvrir le PowerPoint', 'open', C_WHITE, 'Primary')
        self.b_open.clicked.connect(self.open_pptx)
        self.b_dir = button('Ouvrir le dossier', 'folder_open', C_ACCENT)
        self.b_dir.clicked.connect(self.open_dir)
        h.addWidget(self.b_dir)
        h.addWidget(self.b_open)
        rv.addLayout(h)
        self.res_grid = QGridLayout()
        self.res_grid.setSpacing(18)
        rv.addLayout(self.res_grid)
        self.res_w.hide()
        v.addWidget(self.res_w)

        # --- journal
        h = QHBoxLayout()
        self.b_log = button('Afficher le journal détaillé', 'list', C_NEUTRAL, 'Ghost')
        self.b_log.clicked.connect(lambda: self.show_log(not self.log.isVisible()))
        h.addWidget(self.b_log)
        h.addStretch()
        v.addLayout(h)
        self.log = QPlainTextEdit()
        self.log.setReadOnly(True)
        self.log.setMinimumHeight(220)
        self.log.hide()
        v.addWidget(self.log)
        v.addStretch()
        self.out_path = None      # chemin du .pptx genere (renseigne par finish())

    def show_log(self, on):
        """Affiche / masque le journal detaille.

        Parametre : on (bool). Met aussi a jour le libelle du bouton.
        """
        self.log.setVisible(on)
        self.b_log.setText('Masquer le journal détaillé' if on else 'Afficher le journal détaillé')

    def set_checks(self, checks):
        """Affiche la check-list de verification [(type 'ok'/'warn'/'danger', texte)].

        Parametre : checks, liste de tuples (type, texte) produite par Main.checks().
        Vide proprement l'ancienne liste (layouts et widgets imbriques) avant de la reconstruire.
        """
        while self.checks_l.count():
            it = self.checks_l.takeAt(0)
            if it.layout():
                while it.layout().count():
                    w = it.layout().takeAt(0).widget()
                    if w:
                        w.deleteLater()
                it.layout().deleteLater()
        for kind, txt in checks:
            r = QHBoxLayout()
            r.setSpacing(10)
            gi = glyph({'ok': 'check', 'warn': 'warn', 'danger': 'error'}[kind], 14, 'CheckIcon')
            gi.setProperty('kind', kind)
            gi.setFixedWidth(20)
            r.addWidget(gi)
            r.addWidget(label(txt, wrap=True), 1)
            self.checks_l.addLayout(r)

    def start(self):
        """Reinitialise l'affichage au lancement d'une generation (efface aussi le journal)."""
        self.prog_card.show()
        self.res_w.hide()
        self.prog_title.setText('Génération en cours…')
        self.prog_ico.setText(GLYPHS['sync'])
        set_prop(self.prog_ico, 'kind', 'idle')
        self.bar.setValue(0)
        self.prog_pct.setText('0 %')
        self.prog_step.setText('Préparation…')
        self.log.clear()

    def progress(self, i, n, msg):
        """Met a jour la barre de progression (etape i sur n, message).

        Parametres : i (etape courante), n (total d'etapes, sert de maximum), msg (texte affiche).
        Le pourcentage est arrondi a l'inferieur (100 * i // n).
        """
        self.bar.setRange(0, n)
        self.bar.setValue(i)
        self.prog_pct.setText('%d %%' % (100 * i // max(1, n)))
        self.prog_step.setText(msg)

    def finish(self, path, results):
        """Generation terminee : affiche le chemin et une carte de resultat par sample.

        Parametres : path (chemin du .pptx), results (liste des resultats d'analyse, un par sample).
        Ne traite pas le cas d'erreur (voir fail()).
        """
        self.out_path = path
        self.bar.setValue(self.bar.maximum())
        self.prog_pct.setText('100 %')
        self.prog_title.setText('PowerPoint généré avec succès')
        self.prog_step.setText(path)
        self.prog_ico.setText(GLYPHS['check'])
        set_prop(self.prog_ico, 'kind', 'ok')
        while self.res_grid.count():
            w = self.res_grid.takeAt(0).widget()
            if w:
                w.deleteLater()
        # 1 a 3 colonnes selon le nombre de samples et la largeur (400 px par carte + 18 px d'espace)
        cols = max(1, min(len(results), 3, (self.width() - 72 + 18) // (400 + 18)))
        for i, S in enumerate(results):
            self.res_grid.addWidget(ResultCard(S, i), i // cols, i % cols)
        for k in range(3):
            self.res_grid.setColumnStretch(k, 1 if k < cols else 0)
        self.res_w.show()

    def fail(self, msg):
        """Generation en erreur : affiche le message et ouvre le journal.

        Parametre : msg, texte de l'exception + traceback (separes par '\\n\\n') ; seule la
        premiere partie (le message court) est affichee dans l'interface, le reste va au journal.
        """
        self.prog_title.setText('La génération a échoué')
        self.prog_step.setText(msg.split('\n\n')[0])
        self.prog_ico.setText(GLYPHS['error'])
        set_prop(self.prog_ico, 'kind', 'danger')
        self.show_log(True)

    def open_pptx(self):
        """Ouvre le PowerPoint genere (os.startfile : association Windows .pptx)."""
        if self.out_path and os.path.isfile(self.out_path):
            os.startfile(self.out_path)

    def open_dir(self):
        """Ouvre le dossier du PowerPoint genere dans l'explorateur."""
        if self.out_path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(os.path.abspath(self.out_path))))


# =========================================================================== worker
class Worker(QThread):
    """Thread de generation (l'interface reste fluide) : lecture des rapports, analyse,
    puis construction du PowerPoint (correlation ou evaluation). Communique par signaux.

    Signaux :
      log(str)            : ligne de journal ;
      progress(int, int, str) : (etape, total, message) pour la barre de progression ;
      done(str, list)     : chemin du .pptx + liste des resultats d'analyse, en fin de succes ;
      failed(str)         : message d'erreur + traceback (separes par '\\n\\n').
    """
    log = pyqtSignal(str)
    progress = pyqtSignal(int, int, str)
    done = pyqtSignal(str, list)
    failed = pyqtSignal(str)

    def __init__(self, samples, out, opts, cache):
        """Parametres :
          samples : liste de tuples (nom, description, [chemins], dict de mesures extra)
          out     : chemin du .pptx a produire
          opts    : dict {'title', 'subtitle', 'footer', 'mode', 'parts', 'report_type', 'eval'}
          cache   : dict partage { (chemin, mtime) : resultat de parse_report } (evite de relire)
        """
        super().__init__()
        self.samples, self.out, self.opts, self.cache = samples, out, opts, cache

    def run(self):
        """Corps du thread (appele par QThread.start(), ne pas appeler directement).

        Pour chaque sample : lecture des rapports (avec cache), separation des tests Combination,
        analyse ; puis build_report (correlation) ou build_eval_report (evaluation).
        Toute exception est interceptee et transmise via le signal 'failed'.
        """
        try:
            # n_build : nombre d'etapes reservees a la construction du PowerPoint (pour la barre).
            # total = lectures + 1 analyse par sample + etapes de construction ; ce sont des
            # estimations, la barre peut sauter si build_report emet un nombre different d'etapes.
            n_build = 10
            total = sum(len(s[2]) for s in self.samples) + len(self.samples) + n_build
            i = 0
            results = []
            evals = []
            for name, desc, paths, extra in self.samples:
                reps, combis = [], []               # rapports EMVCo / rapports de tests Combination
                for p in paths:
                    self.progress.emit(i, total, 'Lecture de %s — %s' % (name, os.path.basename(p)))
                    # cle de cache incluant la date de modification : un rapport modifie est relu
                    key = (p, os.path.getmtime(p))
                    if key not in self.cache:
                        self.log.emit('Lecture  %s / %s' % (name, os.path.basename(p)))
                        self.cache[key] = parse_report(p)
                    r = self.cache[key]
                    i += 1
                    if r.bench == 'Combi':                      # test Combination : traite a part
                        self.log.emit('   → Combination %s : %d positions, score %.1f %%%s'
                                      % (r.condition, len(r.points), r.score or 0,
                                         ' (%d retest(s) manuel(s), 1er passage %.1f %%)'
                                         % (len(r.retested), r.first_score) if r.retested else ''))
                        if r.sample_mismatch:
                            self.log.emit('   ⚠ la feuille Excel « %s » cite le Sample %d : vérifier le fichier'
                                          % (r.sheet, r.sample_mismatch))
                        combis.append(r)
                        continue
                    self.log.emit('   → %s : %d points, LMA %d positions, FDT %d exécution(s)'
                                  % (r.bench, len(r.verdicts), len(r.lma), len(r.fdt)))
                    if not r.verdicts:
                        self.log.emit('   ⚠ aucun verdict trouvé dans ce fichier (format non reconnu ?)')
                    reps.append(r)
                # avertissement seulement en correlation : en evaluation un seul banc est normal
                if self.opts['report_type'] != 'evaluation' and (
                        not any(r.bench == 'FIME' for r in reps) or not any(r.bench == 'Keolabs' for r in reps)):
                    self.log.emit('   ⚠ %s : il manque un banc, la comparaison sera vide' % name)
                self.progress.emit(i, total, 'Analyse de %s…' % name)
                # analyse_sample : calcul de la correlation (verdicts, LMA, FDT) pour la partie 1 / 2
                S = analyse_sample(name, desc, reps, self.opts['mode'])
                if self.opts['report_type'] == 'evaluation':
                    # le rapport d'evaluation a son propre calcul (evaluate) a partir des memes rapports
                    evals.append(evaluate(name, desc, reps, extra, self.opts['mode'], combis=combis))
                self.log.emit('%s : %d/%d verdicts identiques, LMA écart moy. %s, FDT Δmax %s'
                              % (name, S.n_same, S.n_common,
                                 '-' if S.lma_mean_rel is None else '%.1f %%' % S.lma_mean_rel,
                                 '-' if S.fdt_max_delta is None else '%.2f /fc' % S.fdt_max_delta))
                S.combis = combis                       # tests Combination du sample (carte de resultat)
                results.append(S)
                i += 1

            # compteur dans un dict (mutable) partage avec la fonction imbriquee 'step' ;
            # evite d'avoir a declarer 'nonlocal'
            state = {'i': i}

            def step(msg):
                """Callback de progression passe aux builders : journal + barre (plafonnee a total-1)."""
                self.log.emit(msg)
                self.progress.emit(min(state['i'], total - 1), total, msg)
                state['i'] += 1

            if self.opts['report_type'] == 'evaluation':
                build_eval_report(evals, self.out, self.opts['eval'], progress=step, results=results,
                                  mode=self.opts['mode'])
                self.progress.emit(total, total, 'Terminé')
                self.done.emit(self.out, results)
                return
            build_report(results, self.out, title=self.opts['title'], subtitle=self.opts['subtitle'],
                         footer=self.opts['footer'], mode=self.opts['mode'], progress=step,
                         parts=self.opts['parts'])
            self.progress.emit(total, total, 'Terminé')
            self.done.emit(self.out, results)
        except Exception as e:  # noqa: BLE001
            # toute erreur (y compris dans les builders) est remontee a l'interface via 'failed'
            self.failed.emit('%s\n\n%s' % (e, traceback.format_exc()))


# =========================================================================== fenetre principale
class Main(QMainWindow):
    """Fenetre principale : barre laterale (3 etapes), pages, barre du bas, session, generation.

    Attributs importants :
      settings  : QSettings('Thales', 'CorrelationEMVCo') -> registre Windows (HKCU) ;
      cache     : {(chemin, mtime): rapport parse} partage avec les Worker successifs ;
      worker    : QThread de generation en cours (ou None) ;
      generated : True une fois un PowerPoint genere pendant cette session (affiche 'Terminé').
    """
    def __init__(self):
        """Construit la fenetre, les 3 pages, les raccourcis, puis restaure la session precedente."""
        super().__init__()
        self.settings = QSettings('Thales', 'CorrelationEMVCo')
        self.cache = {}
        self.worker = None
        self.generated = False
        self.setWindowTitle(APP_NAME)
        ico = os.path.join(HERE, 'icon.ico')
        if os.path.isfile(ico):
            self.setWindowIcon(QIcon(ico))
        self.resize(1360, 900)
        self.setMinimumSize(1060, 700)

        # disposition : barre laterale a gauche | contenu (titre, pages, barre du bas) a droite
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)
        root.addWidget(self._sidebar())

        content = QWidget()
        content.setObjectName('Content')
        cv = QVBoxLayout(content)
        cv.setContentsMargins(0, 0, 0, 0)
        cv.setSpacing(0)
        head = QVBoxLayout()
        head.setContentsMargins(36, 26, 36, 12)
        head.setSpacing(4)
        self.page_title = label('', 'PageTitle')
        self.page_sub = label('', 'PageSub', wrap=True)
        head.addWidget(self.page_title)
        head.addWidget(self.page_sub)
        cv.addLayout(head)

        self.p_samples = SamplesPage(self)
        self.p_settings = SettingsPage(self)
        self.p_gen = GeneratePage(self)
        self.stack = QStackedWidget()
        for p in (self.p_samples, self.p_settings, self.p_gen):
            self.stack.addWidget(p)
        cv.addWidget(self.stack, 1)
        cv.addWidget(self._bottom_bar())
        root.addWidget(content, 1)

        # notification ephemere superposee a la fenetre (widget enfant de 'central')
        self.toast_w = Toast(central)
        self.p_samples.changed.connect(self.refresh)
        self.p_settings.changed.connect(self.refresh)

        # raccourcis clavier (QShortcut attache a la fenetre) : Ctrl+Entree est un doublon volontaire
        for seq, fn in (('Ctrl+N', lambda: self.p_samples.add_sample()), ('Ctrl+I', self.p_samples.import_dialog),
                        ('Ctrl+Return', self.generate), ('Ctrl+Enter', self.generate),
                        ('Ctrl+1', lambda: self.go_page(0)), ('Ctrl+2', lambda: self.go_page(1)),
                        ('Ctrl+3', lambda: self.go_page(2)), ('F1', self.show_help)):
            QShortcut(QKeySequence(seq), self, activated=fn)

        # ordre important : la session est restauree avant d'afficher la page 1
        self._restore_session()
        self.go_page(0)

    # ------------------------------------------------------------------ construction
    def _sidebar(self):
        """Construit la barre laterale (logo, navigation, theme, aide).

        Retour : le QFrame de la barre. Les NavItem sont stockes dans self.nav (index = etape).
        """
        sb = QFrame()
        sb.setObjectName('Sidebar')
        sb.setFixedWidth(260)
        v = QVBoxLayout(sb)
        v.setContentsMargins(18, 26, 18, 18)
        v.setSpacing(6)
        h = QHBoxLayout()
        h.setSpacing(12)
        mark = glyph('chart', 20, 'BrandMark')
        mark.setFixedSize(42, 42)
        h.addWidget(mark)
        tv = QVBoxLayout()
        tv.setSpacing(0)
        tv.addWidget(label('Corrélation', 'Brand'))
        tv.addWidget(label('FIME × Keolabs  ·  EMVCo', 'BrandSub'))
        h.addLayout(tv, 1)
        v.addLayout(h)
        v.addSpacing(34)
        v.addWidget(label('   ÉTAPES', 'BrandSub'))
        v.addSpacing(4)
        self.nav = []
        for i, (t, _) in enumerate(PAGES):
            n = NavItem(i + 1, t)
            n.clicked.connect(lambda i=i: self.go_page(i))
            self.nav.append(n)
            v.addWidget(n)
        v.addStretch()
        self.b_theme = QPushButton()
        self.b_theme.setObjectName('SideBtn')
        self.b_theme.setCursor(Qt.PointingHandCursor)
        self.b_theme.clicked.connect(self.toggle_theme)
        v.addWidget(self.b_theme)
        b_help = QPushButton('  Aide && raccourcis')
        b_help.setObjectName('SideBtn')
        b_help.setIcon(icon('info', C_WHITE))
        b_help.setCursor(Qt.PointingHandCursor)
        b_help.clicked.connect(self.show_help)
        v.addWidget(b_help)
        v.addSpacing(8)
        v.addWidget(label('   Version %s' % VERSION, 'SideFoot'))
        self._theme_btn_text()
        return sb

    def _bottom_bar(self):
        """Construit la barre du bas (resume, Precedent / Suivant, Generer).

        Retour : le QFrame de la barre. Le bouton 'Suivant' a une direction de disposition inversee
        (RightToLeft) pour que son icone flèche soit placee a droite du libelle.
        """
        bar = QFrame()
        bar.setObjectName('BottomBar')
        h = QHBoxLayout(bar)
        h.setContentsMargins(36, 12, 36, 12)
        h.setSpacing(10)
        self.sum_ico = glyph('info', 15, 'CheckIcon')
        h.addWidget(self.sum_ico)
        self.summary = label('', 'Summary')
        h.addWidget(self.summary, 1)
        self.b_back = button('Précédent', 'back', C_NEUTRAL, 'Ghost')
        self.b_back.clicked.connect(lambda: self.go_page(self.stack.currentIndex() - 1))
        self.b_next = button('Suivant', 'next', C_ACCENT)
        self.b_next.setLayoutDirection(Qt.RightToLeft)
        self.b_next.clicked.connect(lambda: self.go_page(self.stack.currentIndex() + 1))
        self.b_gen = button('Générer le PowerPoint', 'play', C_WHITE, 'Primary', 'Ctrl+Entrée')
        self.b_gen.clicked.connect(self.generate)
        h.addWidget(self.b_back)
        h.addWidget(self.b_next)
        h.addWidget(self.b_gen)
        return bar

    # ------------------------------------------------------------------ navigation / etat
    def go_page(self, i):
        """Affiche l'etape i (0 = samples, 1 = parametres, 2 = generation)."""
        i = max(0, min(len(PAGES) - 1, i))
        self.stack.setCurrentIndex(i)
        for k, n in enumerate(self.nav):
            n.setActive(k == i)
        self.page_title.setText(PAGES[i][0])
        self.page_sub.setText(PAGES[i][1])
        self.b_back.setVisible(i > 0)
        self.b_next.setVisible(i < len(PAGES) - 1)
        self.refresh()

    def checks(self):
        """Verifications avant generation -> liste [(type, texte)] ; 'danger' bloque la generation.

        Types : 'ok' (vert), 'warn' (avertissement, non bloquant), 'danger' (bloquant).
        Verifie : presence de rapports, cohérence par sample, parties cochees, nombre de samples
        minimal pour la comparaison, et fichier de sortie non verrouille (PowerPoint ouvert = echec
        d'ecriture ; detecte par une ouverture en mode 'a').
        Retour : liste de tuples (type, texte) affichee dans la check-list de l'etape 3.
        """
        res = []
        cards = self.p_samples.cards
        if not any(c.paths for c in cards):
            res.append(('danger', 'Aucun rapport chargé — ajoutez des rapports dans « Samples & rapports ».'))
        ev = self.p_settings.rtype == 'evaluation'
        for c in cards:
            nf, nk = c.counts()
            st = c.state()
            if ev and st in ('combi', 'incomplete', 'ready'):
                nc = c.n_combi()
                ex = c.extra_values()
                miss = [lab for k, lab, _ in EXTRA_FIELDS if not ex.get(k)]
                res.append(('ok', '%s : %s%s' % (
                    c.label_text(),
                    ' + '.join(['%d rapport(s) %s' % (n, b) for b, n in (('FIME', nf), ('Keolabs', nk)) if n]
                               + (['%d test(s) Combination' % nc] if nc else [])) or 'aucun rapport EMVCo',
                    ('.' if not miss or nc else ' — mesures non renseignées (optionnel) : %s.' % ', '.join(miss)))))
            elif st == 'combi':
                res.append(('warn', '%s : tests Combination seuls (%d) — utilisés uniquement par le rapport '
                                    '« Évaluation produit » (Paramètres).' % (c.label_text(), c.n_combi())))
            elif st == 'empty':
                res.append(('warn', '%s : aucun rapport, ce sample sera ignoré.' % c.label_text()))
            elif st == 'incomplete':
                res.append(('warn', '%s : uniquement %s (%d run(s)) — inclus dans la comparaison des samples, '
                                    'pas de corrélation FIME / Keolabs.'
                            % (c.label_text(), 'FIME' if nf else 'Keolabs', nf or nk)))
            else:
                res.append(('ok', '%s : %d run(s) FIME, %d run(s) Keolabs.' % (c.label_text(), nf, nk)))
        parts = self.p_settings.selected_parts()
        n_files = sum(1 for c in cards if c.paths)
        if ev:
            res.append(('ok', 'Rapport d\'évaluation produit EMVCo : synthèse, conclusion, vues 3D des positions, '
                              'FDT, LMA (%d sample%s).' % (n_files, 's' * (n_files > 1))))
        elif not parts:
            res.append(('danger', 'Aucune partie sélectionnée dans « Contenu du PowerPoint » (Paramètres).'))
        elif parts == ('compare',) and n_files < 2:
            res.append(('danger', 'La comparaison des samples nécessite au moins 2 samples avec des rapports.'))
        elif 'compare' in parts and n_files < 2:
            res.append(('warn', 'Un seul sample : la partie « Comparaison des samples » sera omise.'))
        elif 'compare' in parts:
            res.append(('ok', 'Comparaison de %d samples sur les mêmes graphes (PASS/FAIL, CAB111, LMA, FDT).'
                        % n_files))
        out = self.p_settings.out_path()
        if not out:
            res.append(('danger', 'Aucun fichier de sortie défini (voir « Paramètres »).'))
        else:
            locked = False
            if os.path.exists(out):
                try:
                    open(out, 'a').close()
                except OSError:
                    locked = True
            if locked:
                res.append(('danger', 'Le fichier de sortie est ouvert dans PowerPoint, fermez-le : ' + out))
            else:
                res.append(('ok', 'Sortie : ' + out + ('  (sera remplacé)' if os.path.exists(out) else '')))
        return res

    def refresh(self):
        """Rafraichit les sous-titres de navigation, la check-list et le resume du bas.

        Appele a chaque changement (signaux 'changed' des pages, changement d'etape, fin de generation).
        La check-list n'est recalculee que sur l'etape 3 et hors generation (cout : ouverture du fichier de sortie).
        'ready' compte les samples utilisables : deux bancs, ou un seul banc / Combination en evaluation.
        """
        cards = self.p_samples.cards
        n = len(cards)
        nr = sum(len(c.paths) for c in cards)
        ev_mode = self.p_settings.rtype == 'evaluation'
        ready = sum(1 for c in cards if c.state() == 'ready' or (ev_mode and c.state() in ('incomplete', 'combi')))
        self.nav[0].sub.setText('%d sample%s · %d rapport%s' % (n, 's' * (n > 1), nr, 's' * (nr > 1)))
        self.nav[0].setDone(nr > 0)
        self.nav[1].sub.setText(REPORT_TYPES[self.p_settings.rtype][0] if self.p_settings.rtype == 'evaluation'
                                else MODE_INFO[self.p_settings.mode][0])
        self.nav[1].setDone(bool(self.p_settings.out_path()))
        busy = self.worker is not None and self.worker.isRunning()
        if self.stack.currentIndex() == 2 and not busy:
            ch = self.checks()
            self.p_gen.set_checks(ch)
        else:
            ch = None
        if busy:
            self.nav[2].sub.setText('En cours…')
        elif self.generated:
            self.nav[2].sub.setText('Terminé')
        else:
            self.nav[2].sub.setText('Prêt' if ready else 'En attente de rapports')
        self.nav[2].setDone(self.generated)

        # resume de la barre du bas
        if not nr:
            kind, txt = 'idle', 'Commencez par ajouter des rapports ou importer un dossier de campagne.'
        elif ready < sum(1 for c in cards if c.paths) and self.p_settings.rtype != 'evaluation':
            kind, txt = 'warn', ('%d sample(s) sur un seul banc : pas de corrélation FIME / Keolabs pour eux'
                                 % (sum(1 for c in cards if c.paths) - ready))
        else:
            kind, txt = 'ok', '%d sample%s prêt%s  ·  %d rapport%s' % (ready, 's' * (ready > 1), 's' * (ready > 1),
                                                                     nr, 's' * (nr > 1))
        if ch and any(k == 'danger' for k, _ in ch):
            kind, txt = 'danger', next(t for k, t in ch if k == 'danger')
        self.summary.setText(txt)
        self.sum_ico.setText(GLYPHS[{'ok': 'check', 'warn': 'warn', 'danger': 'error'}.get(kind, 'info')])
        set_prop(self.sum_ico, 'kind', kind)
        self.b_gen.setEnabled(not busy)

    def report_type(self):
        """Type de rapport courant ('correlation' ou 'evaluation').

        Utilise par les cartes sample pendant la construction (p_settings n'existe pas encore) :
        on retombe alors sur la valeur sauvegardee dans QSettings.
        """
        p = getattr(self, 'p_settings', None)
        return p.rtype if p is not None and p.rtype else self.settings.value('report_type', 'correlation')

    def on_report_type(self, k):
        """Appele quand le type de rapport change : affiche / masque les mesures des cartes.

        Parametre : k, 'correlation' ou 'evaluation' (appele par SettingsPage.set_type).
        Les cartes sont rafraichies car leur texte d'etat depend du type de rapport.
        """
        for c in getattr(getattr(self, 'p_samples', None), 'cards', []):
            c.extra_w.setVisible(k == 'evaluation')
            c.refresh()
        if hasattr(self, 'p_gen'):
            self.refresh()

    def toast(self, msg, kind='info'):
        """Affiche une notification ephemere (kind : 'info', 'ok', 'warn', 'danger').

        Parametres : msg (texte), kind (style de la notification). Disparait automatiquement (Toast).
        """
        self.toast_w.show_msg(msg, kind)

    def last_dir(self):
        """Dernier dossier utilise dans les boites de dialogue (defaut : dossier utilisateur).

        Retour : str. Persiste dans QSettings ('last_dir').
        """
        return self.settings.value('last_dir', os.path.expanduser('~'))

    def set_last_dir(self, d):
        """Memorise le dernier dossier utilise (parametre : d, chemin de dossier)."""
        self.settings.setValue('last_dir', d)

    # ------------------------------------------------------------------ theme / aide
    def _theme_btn_text(self):
        """Texte / icone du bouton de theme selon le theme courant."""
        dark = T.get('dark', False)
        self.b_theme.setText('  Thème clair' if dark else '  Thème sombre')
        self.b_theme.setIcon(icon('sun' if dark else 'moon', C_WHITE))

    def toggle_theme(self):
        """Bascule theme clair / sombre et re-applique la feuille de style.

        Les ombres (QGraphicsDropShadowEffect) gardent une couleur fixe : on la remet a jour
        ici car elle depend du theme (T['shadow'] = opacite).
        """
        set_theme(not T.get('dark', False))
        self.settings.setValue('dark', 'true' if T['dark'] else 'false')
        QApplication.instance().setStyleSheet(stylesheet())
        from PyQt5.QtGui import QColor      # import local : QColor n'est utilise que ici
        for eff in self.findChildren(QGraphicsDropShadowEffect):
            eff.setColor(QColor(10, 14, 50, T['shadow']))
        self._theme_btn_text()
        self.update()

    def show_help(self):
        """Fenetre d'aide (mode d'emploi + raccourcis clavier)."""
        QMessageBox.information(self, 'Aide – ' + APP_NAME, """
<h3>Comment ça marche ?</h3>
<ol>
<li><b>Samples &amp; rapports</b> : déposez un dossier de campagne sur le bandeau « Import intelligent »
    (répartition automatique par Sample1, Sample2…) ou glissez les rapports sur chaque carte.
    FIME = Word <i>.docx</i>, Keolabs = <i>.pdf</i>, un fichier par run.</li>
<li><b>Paramètres</b> : titre, sous-titre, pied de page, mode de comparaison des verdicts, fichier de sortie.</li>
<li><b>Génération</b> : vérifiez la check-list puis cliquez sur « Générer le PowerPoint ».
    Une synthèse par sample s'affiche à la fin.</li>
</ol>
<h3>Raccourcis</h3>
<table cellspacing="4">
<tr><td><b>Ctrl+N</b></td><td>Ajouter un sample</td></tr>
<tr><td><b>Ctrl+I</b></td><td>Importer un dossier de campagne</td></tr>
<tr><td><b>Ctrl+Entrée</b></td><td>Générer le PowerPoint</td></tr>
<tr><td><b>Ctrl+1 / 2 / 3</b></td><td>Aller à l'étape 1, 2 ou 3</td></tr>
</table>
<p>Votre session (samples et rapports) est restaurée automatiquement au prochain lancement.</p>
""")

    # ------------------------------------------------------------------ session
    def _restore_session(self):
        """Recharge la session precedente (samples, rapports, mesures) depuis QSettings.

        La session est un JSON (cle 'session') : liste de {name, desc, paths, extra}.
        Les rapports dont le fichier n'existe plus sont silencieusement ignores.
        Si aucune session n'existe, 3 samples vides sont crees.
        """
        try:
            data = json.loads(self.settings.value('session', '[]') or '[]')
        except ValueError:        # JSON corrompu : on repart d'une session vide
            data = []
        data = [d for d in data if isinstance(d, dict)]
        if data:
            for d in data:
                self.p_samples.add_sample(d.get('name'), d.get('desc', ''),
                                          [p for p in d.get('paths', []) if os.path.isfile(p)], quiet=True,
                                          extra=d.get('extra'))
        else:
            for _ in range(3):
                self.p_samples.add_sample(quiet=True)

    def _save(self):
        """Sauvegarde parametres et session (QSettings = registre Windows de l'utilisateur).

        Ecrit les textes de presentation, le mode, les parties cochees, la session (JSON), le type
        de rapport, les champs d'evaluation et le choix Excel / Python pour le schema 3D.
        Les cles sont ecrites en 'eval_<cle>' / 'part_<cle>' et relues a la construction des pages.
        """
        s, p = self.settings, self.p_settings
        for k, w in (('title', p.title), ('subtitle', p.subtitle), ('footer', p.footer), ('out', p.out)):
            s.setValue(k, w.text())
        s.setValue('mode', p.mode)
        s.setValue('open_after', 'true' if p.open_after.isChecked() else 'false')
        for k, t in p.parts.items():
            s.setValue('part_' + k, 'true' if t.isChecked() else 'false')
        s.setValue('session', json.dumps([{'name': c.name.text(), 'desc': c.desc.text(), 'paths': c.paths,
                                           'extra': c.extra_values()} for c in self.p_samples.cards]))
        s.setValue('report_type', p.rtype)
        for k, e in p.ev.items():
            s.setValue('eval_' + k, e.text())
        if p.view_excel.isEnabled():
            s.setValue('eval_view3d', 'excel' if p.view_excel.isChecked() else 'python')

    def closeEvent(self, e):
        """Fermeture : confirmation si generation en cours, puis sauvegarde de la session."""
        if self.worker is not None and self.worker.isRunning():
            if QMessageBox.question(self, APP_NAME, 'Une génération est en cours. Quitter quand même ?',
                                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                e.ignore()
                return
        self._save()
        super().closeEvent(e)

    # ------------------------------------------------------------------ generation
    def generate(self):
        """Lance la generation : verifications, sauvegarde, puis demarrage du Worker.

        Declenche par le bouton 'Générer', Ctrl+Entree. Ne fait rien si une generation tourne deja.
        Les samples sans aucun rapport sont exclus (seuls ceux avec des rapports sont passes au Worker).
        """
        if self.worker is not None and self.worker.isRunning():
            return
        self.go_page(2)
        ch = self.checks()
        self.p_gen.set_checks(ch)
        if any(k == 'danger' for k, _ in ch):
            self.toast(next(t for k, t in ch if k == 'danger'), 'danger')
            return
        # samples au format attendu par Worker : (nom, description, chemins, mesures)
        samples = [(c.label_text(), c.desc.text().strip(), list(c.paths), c.extra_values())
                   for c in self.p_samples.cards if c.paths]
        out = self.p_settings.out_path()
        os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
        self._save()
        p = self.p_settings
        # options du Worker ; 'eval' n'est utilise que pour le rapport d'evaluation
        opts = {'title': p.title.text().strip() or 'Corrélation FIME / Keolabs',
                'subtitle': p.subtitle.text().strip(), 'footer': p.footer.text().strip(), 'mode': p.mode,
                'parts': p.selected_parts(), 'report_type': p.rtype, 'eval': p.eval_opts()}
        self.generated = False
        self.p_gen.start()
        self.b_gen.setText('Génération…')
        self.worker = Worker(samples, out, opts, self.cache)
        self.worker.log.connect(self.p_gen.log.appendPlainText)
        self.worker.progress.connect(self.p_gen.progress)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_fail)
        self.worker.finished.connect(self.refresh)
        self.worker.start()
        self.refresh()

    def on_done(self, path, results):
        """Generation reussie : resultats, notification, ouverture du PowerPoint si demande.

        Parametres (signal Worker.done) : path (chemin du .pptx), results (resultats par sample).
        L'ouverture automatique ignore silencieusement une erreur OSError (fichier introuvable, etc.).
        """
        self.b_gen.setText('Générer le PowerPoint')
        self.generated = True
        self.p_gen.log.appendPlainText('✔ PowerPoint généré : ' + path)
        self.p_gen.finish(path, results)
        self.toast('PowerPoint généré : ' + os.path.basename(path), 'ok')
        if self.p_settings.open_after.isChecked():
            try:
                os.startfile(path)
            except OSError:
                pass

    def on_fail(self, msg):
        """Generation en erreur : message a l'utilisateur et journal.

        Parametre (signal Worker.failed) : msg, 'message\\n\\ntraceback'. La boite de dialogue
        n'affiche que la premiere partie ; la trace complete part dans le journal.
        """
        self.b_gen.setText('Générer le PowerPoint')
        self.p_gen.log.appendPlainText('✖ ERREUR : ' + msg)
        self.p_gen.fail(msg)
        self.toast('Erreur pendant la génération', 'danger')
        QMessageBox.critical(self, APP_NAME, 'Erreur pendant la génération :\n\n' + msg.split('\n\n')[0])


def main():
    """Point d'entree : cree l'application Qt, applique le theme et ouvre la fenetre.

    Appele par 'python main.py' (lanceur Lancer_Correlation.bat). Ne retourne pas : sys.exit
    termine le processus avec le code de retour de la boucle d'evenements Qt.
    Le theme (clair / sombre) est relu depuis QSettings avant l'affichage.
    """
    if hasattr(Qt, 'AA_EnableHighDpiScaling'):
        QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    if hasattr(Qt, 'AA_UseHighDpiPixmaps'):
        QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setFont(QFont('Segoe UI', 10))
    set_theme(QSettings('Thales', 'CorrelationEMVCo').value('dark', 'false') == 'true')
    app.setStyleSheet(stylesheet())
    w = Main()
    w.show()
    sys.exit(app.exec_())


if __name__ == '__main__':
    main()
