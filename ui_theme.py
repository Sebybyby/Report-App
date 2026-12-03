"""Theme (clair / sombre), feuille de style Qt et icones vectorielles (police Segoe Fluent / MDL2).

Role du fichier :
    Centralise l'apparence de l'application :
      - deux palettes de couleurs (LIGHT, DARK) stockees dans le dictionnaire global T ;
      - la feuille de style Qt (QSS) generee a partir d'un gabarit et de T ;
      - la fabrication des icones : des glyphes Unicode de la police Windows Segoe Fluent Icons
        (ou Segoe MDL2 Assets en repli) dessines dans un QPixmap, sans fichier image.

Utilisation : main.py / ui_widgets.py appellent set_theme(dark) puis stylesheet() ; les widgets
dessines a la main lisent les couleurs directement dans T (ex. T['ok']).

Piege : les clefs de T doivent exister dans LIGHT ET DARK, sinon le gabarit QSS echoue
(KeyError dans Template.substitute) ou un widget lit une couleur absente.
"""
from string import Template

from PyQt5.QtCore import Qt
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPixmap

# Polices d'icones essayees dans l'ordre : Segoe Fluent (Windows 11) puis MDL2 (Windows 10).
ICON_FONTS = ['Segoe Fluent Icons', 'Segoe MDL2 Assets']
# Nom logique d'icone -> code point Unicode (zone privee Segoe) ; 'icon()' accepte aussi un glyphe brut.
GLYPHS = {
    'add': '\uE710', 'delete': '\uE74D', 'close': '\uE711', 'folder': '\uE8B7', 'folder_open': '\uE838',
    'file': '\uE8E5', 'upload': '\uE898', 'doc': '\uE8A5', 'settings': '\uE713', 'play': '\uE768',
    'check': '\uE73E', 'warn': '\uE7BA', 'chart': '\uE9D2', 'sun': '\uE706', 'moon': '\uE708',
    'list': '\uE8FD', 'next': '\uE72A', 'back': '\uE72B', 'import': '\uE8B5', 'clear': '\uE894',
    'info': '\uE946', 'error': '\uEA39', 'edit': '\uE70F', 'sync': '\uE895', 'open': '\uE8A7',
}

# Palette CLAIRE. Cles : fond (bg, surface*, hover), bordures (border*), textes (text, muted, faint),
# couleur principale (primary*, accent*), bancs (fime = FIME, keo = Keolabs), statuts
# (ok = PASS / vert, warn = orange, danger = FAIL / rouge), barre laterale (side1/side2),
# shadow = intensite d'ombre (utilisee par les widgets dessines).
# Chaque couleur "xxxbg" est le fond pale associe a la couleur "xxx".
LIGHT = dict(
    bg='#F3F4F9', surface='#FFFFFF', surface2='#F6F7FC', hover='#EEF0F8', border='#E3E5F0', border2='#C9CDE0',
    text='#171A3A', muted='#6A6F8E', faint='#A0A4BD',
    primary='#2E37A4', primary_h='#3B45C4', primary_d='#B5B9DE', accent='#3B45C4', accentbg='#ECEEFC',
    fime='#3B45C4', fimebg='#ECEEFC', keo='#0B8FAA', keobg='#E1F4F8',
    ok='#16935F', okbg='#E2F5EC', warn='#B86F06', warnbg='#FCF0DB', danger='#D0404E', dangerbg='#FCE8EA',
    side1='#1A1E4F', side2='#262C7A', shadow=28,
)
# Palette SOMBRE : memes cles que LIGHT (ne pas en oublier une, voir en-tete du module).
DARK = dict(
    bg='#0F1124', surface='#181B33', surface2='#1F2340', hover='#272C50', border='#2A2F55', border2='#3D4374',
    text='#E9EBF7', muted='#9CA1C4', faint='#666B92',
    primary='#5560F0', primary_h='#6C76F6', primary_d='#343A78', accent='#7C85FF', accentbg='#252A5C',
    fime='#8F97FF', fimebg='#262B5E', keo='#3CC6E3', keobg='#123847',
    ok='#3DD497', okbg='#113A2B', warn='#F0B04A', warnbg='#3D2E10', danger='#FF6B78', dangerbg='#46202A',
    side1='#0A0C1C', side2='#151939', shadow=110,
)
# Couleurs de badges (index cyclique) pour distinguer les samples / sections dans l'interface.
BADGE_COLORS = ['#3B45C4', '#0B8FAA', '#16935F', '#C27A0E', '#9B3FB8', '#D0404E', '#4A6FA5', '#6F8A10']

# Theme courant : copie de la palette active, lue par les widgets dessines a la main.
# Modifie uniquement par set_theme() (ne pas ecrire dedans ailleurs).
T = dict(LIGHT)


def set_theme(dark):
    """Active le theme clair (dark=False) ou sombre : remplit le dictionnaire T.

    Ajoute aussi la clef T['dark'] (bool) pour les widgets qui ont un comportement specifique.
    Ne rafraichit pas l'interface : l'appelant doit ensuite reappliquer stylesheet().
    """
    T.clear()
    T.update(DARK if dark else LIGHT)
    T['dark'] = dark


def icon_font(px):
    """Police d'icones Windows (Segoe Fluent Icons / MDL2 Assets) a la taille donnee en pixels.

    setFamilies prend la liste ICON_FONTS : Qt utilise la premiere police installee.
    """
    f = QFont()
    f.setFamilies(ICON_FONTS)
    f.setPixelSize(px)
    return f


def icon(name, color, size=16):
    """QIcon dessine a partir d'un glyphe (net en haute resolution).

    name  : cle de GLYPHS, ou directement le caractere a afficher si la cle est absente.
    color : couleur du glyphe (nom Qt ou '#RRGGBB').
    size  : taille logique en pixels. Le pixmap est dessine a 3x (s = 3 * size) puis
            setDevicePixelRatio(3) : l'icone reste nette sur les ecrans haute densite.
    """
    s = size * 3
    pm = QPixmap(s, s)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.TextAntialiasing)
    p.setFont(icon_font(int(s * 0.78)))   # 0.78 : taille de police empirique pour centrer le glyphe
    p.setPen(QColor(color))
    p.drawText(pm.rect(), Qt.AlignCenter, GLYPHS.get(name, name))
    p.end()
    pm.setDevicePixelRatio(3)
    return QIcon(pm)


# Gabarit de feuille de style Qt (QSS). Les $variables ($bg, $text, $accent...) sont remplacees
# par les valeurs de T dans stylesheet(). Les blocs /* ---- */ regroupent les composants.
# Les selecteurs "#Nom" ciblent le objectName() des widgets ; "[prop=\"val\"]" ciblent une propriete
# dynamique (setProperty) : c'est ainsi que les etats (active, done, kind, drag...) changent le style.
QSS = Template("""
* { color: $text; }
#ScrollHost, #qt_scrollarea_viewport { background: transparent; }
QMainWindow, #Content, #Page, #PageInner { background: $bg; }
QToolTip { background: $surface; color: $text; border: 1px solid $border2; padding: 6px 8px; border-radius: 6px; }

/* ---------------- sidebar */
#Sidebar { background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 $side2, stop:1 $side1); }
#Sidebar QLabel { color: #FFFFFF; background: transparent; }
#Brand { font-size: 15pt; font-weight: 700; }
#Sidebar QLabel#BrandSub { color: rgba(255,255,255,0.55); font-size: 9pt; }
#Sidebar QLabel#BrandMark { background: qlineargradient(x1:0, y1:0, x2:1, y2:1, stop:0 #12B5D6, stop:1 #6C76F6);
             border-radius: 10px; font-size: 15pt; font-weight: 800; }
#NavItem { background: transparent; border-radius: 10px; }
#NavItem:hover { background: rgba(255,255,255,0.06); }
#NavItem[active="true"] { background: rgba(255,255,255,0.13); }
#Sidebar QLabel#NavNum { background: rgba(255,255,255,0.10); border-radius: 13px; color: rgba(255,255,255,0.75);
          font-weight: 700; font-size: 9pt; }
#Sidebar #NavItem[done="true"] QLabel#NavNum { background: rgba(61,212,151,0.25); color: #3DD497; }
#Sidebar #NavItem[active="true"] QLabel#NavNum { background: #12B5D6; color: #FFFFFF; }
#Sidebar QLabel#NavTitle { font-weight: 600; color: rgba(255,255,255,0.80); }
#Sidebar #NavItem[active="true"] QLabel#NavTitle { color: #FFFFFF; }
#Sidebar QLabel#NavSub { color: rgba(255,255,255,0.50); font-size: 8.5pt; }
#SideBtn { background: rgba(255,255,255,0.07); border: none; border-radius: 8px; color: rgba(255,255,255,0.85);
           padding: 8px 10px; text-align: left; font-weight: 600; }
#SideBtn:hover { background: rgba(255,255,255,0.14); }
#Sidebar QLabel#SideFoot { color: rgba(255,255,255,0.35); font-size: 8pt; }

/* ---------------- en-tete de page */
#PageTitle { font-size: 19pt; font-weight: 700; background: transparent; }
#PageSub { color: $muted; background: transparent; }
#SectionTitle { font-size: 12pt; font-weight: 700; background: transparent; }
#Muted { color: $muted; background: transparent; }
#Faint { color: $faint; background: transparent; font-size: 9pt; }
#FieldLabel { color: $muted; font-weight: 600; font-size: 9pt; background: transparent; }
QLabel { background: transparent; }

/* ---------------- cartes */
#Card { background: $surface; border: 1px solid $border; border-radius: 14px; }
#Card[drag="true"] { border: 2px solid $accent; background: $accentbg; }
#AddCard { background: transparent; border: 2px dashed $border2; border-radius: 14px; }
#AddCard:hover, #AddCard[drag="true"] { border-color: $accent; background: $accentbg; }
#AddCard QLabel { color: $muted; }
#AddCard:hover QLabel, #AddCard[drag="true"] QLabel { color: $accent; }
#Banner { background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 $accentbg, stop:1 $keobg);
          border: 1px solid $border; border-radius: 14px; }
#Banner[drag="true"] { border: 2px dashed $accent; }
#BannerIcon { background: $surface; border-radius: 22px; color: $accent; }

#IndexBadge { border-radius: 14px; color: #FFFFFF; font-weight: 700; font-size: 9.5pt; }
#DropZone { border: 2px dashed $border2; border-radius: 12px; background: $surface2; }
#DropZone:hover { border-color: $accent; background: $accentbg; }
#DropZone QLabel#DropIcon { color: $faint; }
#DropZone:hover QLabel#DropIcon { color: $accent; }
#FileRow { background: $surface2; border-radius: 8px; }
#FileRow:hover { background: $hover; }

#Chip { border-radius: 6px; padding: 1px 4px; font-weight: 700; font-size: 8pt; }
#Chip[bench="FIME"] { background: $fimebg; color: $fime; }
#Chip[bench="Keolabs"] { background: $keobg; color: $keo; }
#Chip[bench="Combi"] { background: $warnbg; color: $warn; }
#Counter { border-radius: 8px; padding: 3px 9px; font-weight: 600; font-size: 9pt; }
#Counter[bench="FIME"] { background: $fimebg; color: $fime; }
#Counter[bench="Keolabs"] { background: $keobg; color: $keo; }
#Counter[bench="Combi"] { background: $warnbg; color: $warn; }
#Counter[empty="true"] { background: $surface2; color: $faint; }

#Pill { border-radius: 10px; padding: 2px 10px; font-weight: 700; font-size: 8.5pt; }
#Pill[kind="ok"] { background: $okbg; color: $ok; }
#Pill[kind="warn"] { background: $warnbg; color: $warn; }
#Pill[kind="danger"] { background: $dangerbg; color: $danger; }
#Pill[kind="idle"] { background: $surface2; color: $muted; }

#CheckIcon[kind="ok"] { color: $ok; }
#CheckIcon[kind="warn"] { color: $warn; }
#CheckIcon[kind="danger"] { color: $danger; }

#OptionCard { background: $surface; border: 1px solid $border; border-radius: 12px; }
#OptionCard:hover { border-color: $border2; background: $surface2; }
#OptionCard[selected="true"] { border: 2px solid $accent; background: $accentbg; }
#Radio { border: 2px solid $border2; border-radius: 10px; background: $surface; }
#OptionCard[selected="true"] #Radio { border: 6px solid $accent; }
#OptionTitle { font-weight: 700; }

#Metric { font-size: 17pt; font-weight: 700; }
#Metric[kind="ok"] { color: $ok; }
#Metric[kind="warn"] { color: $warn; }
#Metric[kind="idle"] { color: $faint; }
#MetricLabel { color: $muted; font-size: 8.5pt; font-weight: 600; }

/* ---------------- champs */
QLineEdit { background: $surface; border: 1px solid $border2; border-radius: 8px; padding: 7px 10px;
            selection-background-color: $accent; selection-color: #FFFFFF; }
QLineEdit:hover { border-color: $faint; }
QLineEdit:focus { border: 2px solid $accent; padding: 6px 9px; }
#NameEdit { background: transparent; border: 1px solid transparent; font-size: 12.5pt; font-weight: 700;
            padding: 3px 6px; }
#NameEdit:hover { border-color: $border2; }
#NameEdit:focus { background: $surface; border: 2px solid $accent; padding: 2px 5px; }
#DescEdit { background: transparent; border: 1px solid transparent; color: $muted; padding: 3px 6px; }
#DescEdit:hover { border-color: $border2; }
#DescEdit:focus { background: $surface; border: 2px solid $accent; padding: 2px 5px; color: $text; }

/* ---------------- boutons */
QPushButton { background: $surface; border: 1px solid $border2; border-radius: 8px; padding: 7px 14px;
              font-weight: 600; }
QPushButton:hover { background: $hover; border-color: $faint; }
QPushButton:pressed { background: $border; }
QPushButton:disabled { color: $faint; border-color: $border; }
#Primary { background: $primary; color: #FFFFFF; border: none; padding: 10px 22px; font-size: 10.5pt; }
#Primary:hover { background: $primary_h; }
#Primary:pressed { background: $accent; }
#Primary:disabled { background: $primary_d; color: rgba(255,255,255,0.75); }
#Ghost { background: transparent; border: none; color: $muted; padding: 6px 10px; }
#Ghost:hover { background: $hover; color: $text; }
#Ghost:disabled { color: $faint; }
#Link { background: transparent; border: none; color: $accent; padding: 4px 6px; font-weight: 600; }
#Link:hover { background: $accentbg; }
#IconBtn { background: transparent; border: none; border-radius: 6px; padding: 4px; }
#IconBtn:hover { background: $dangerbg; }

/* ---------------- divers */
#BottomBar { background: $surface; border-top: 1px solid $border; }
#Summary { color: $muted; font-weight: 600; }
QProgressBar { background: $surface2; border: none; border-radius: 5px; max-height: 10px; min-height: 10px;
               text-align: center; color: transparent; }
QProgressBar::chunk { border-radius: 5px;
                      background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 $primary, stop:1 #12B5D6); }
#MiniBar { max-height: 6px; min-height: 6px; border-radius: 3px; }
#MiniBar::chunk { border-radius: 3px; background: $ok; }
#MiniBar[kind="warn"]::chunk { background: $warn; }
QPlainTextEdit { background: $surface2; border: 1px solid $border; border-radius: 10px; padding: 8px;
                 font-family: 'Cascadia Mono', Consolas; font-size: 9pt; color: $muted; }
#Toast { background: $text; border-radius: 10px; }
#Toast QLabel { color: $bg; font-weight: 600; }
#Toast[kind="ok"] { background: $ok; }
#Toast[kind="warn"] { background: $warn; }
#Toast[kind="danger"] { background: $danger; }
#Toast[kind="ok"] QLabel, #Toast[kind="warn"] QLabel, #Toast[kind="danger"] QLabel { color: #FFFFFF; }

QScrollArea { background: transparent; border: none; }
QScrollBar:vertical { background: transparent; width: 10px; margin: 2px; }
QScrollBar::handle:vertical { background: $border2; border-radius: 3px; min-height: 30px; margin: 0 2px; }
QScrollBar::handle:vertical:hover { background: $faint; }
QScrollBar:horizontal { background: transparent; height: 10px; margin: 2px; }
QScrollBar::handle:horizontal { background: $border2; border-radius: 3px; min-width: 30px; margin: 2px 0; }
QScrollBar::add-line, QScrollBar::sub-line { width: 0; height: 0; }
QScrollBar::add-page, QScrollBar::sub-page { background: transparent; }
QMessageBox { background: $surface; }
""")


def stylesheet():
    """Feuille de style Qt (QSS) du theme courant : gabarit QSS rempli avec les valeurs de T.

    Retour : str, a passer a QApplication/QWidget.setStyleSheet(). Relancer apres set_theme().
    """
    return QSS.substitute(T)
