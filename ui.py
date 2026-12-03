"""Look of the app: light / dark theme, Qt style sheet (QSS), icons and small reusable widgets.

How the style works: widgets are styled by the QSS below, selected by their objectName ('Card', 'Pill'...) and
by dynamic properties (setProperty('kind', 'ok'), 'active', 'selected', 'drag'...). Qt does not re-read the
style when a property changes: use set_prop() (or repolish()) so the display follows.
Icons are glyphs of the Windows icon fonts (Segoe Fluent Icons / MDL2 Assets), no image files.
"""
from string import Template

from PyQt5.QtCore import (QEasingCurve, QPoint, QPropertyAnimation, QRectF, QSize, Qt, QTimer, pyqtProperty,
                          pyqtSignal)
from PyQt5.QtGui import QColor, QFont, QIcon, QPainter, QPixmap
from PyQt5.QtWidgets import (QAbstractButton, QFrame, QGraphicsDropShadowEffect, QGraphicsOpacityEffect,
                             QHBoxLayout, QLabel, QSizePolicy, QVBoxLayout)

# =========================================================================== theme
ICON_FONTS = ['Segoe Fluent Icons', 'Segoe MDL2 Assets']      # first installed one is used
GLYPHS = {
    'add': '\uE710', 'delete': '\uE74D', 'close': '\uE711', 'folder': '\uE8B7', 'folder_open': '\uE838',
    'file': '\uE8E5', 'upload': '\uE898', 'doc': '\uE8A5', 'settings': '\uE713', 'play': '\uE768',
    'check': '\uE73E', 'warn': '\uE7BA', 'chart': '\uE9D2', 'sun': '\uE706', 'moon': '\uE708',
    'list': '\uE8FD', 'next': '\uE72A', 'back': '\uE72B', 'import': '\uE8B5', 'clear': '\uE894',
    'info': '\uE946', 'error': '\uEA39', 'edit': '\uE70F', 'sync': '\uE895', 'open': '\uE8A7',
}

# Colors. 'xxxbg' = pale background of color 'xxx'. fime / keo = benches, ok / warn / danger = status,
# side1 / side2 = sidebar gradient, shadow = shadow opacity. Both palettes must have the same keys.
LIGHT = dict(
    bg='#F3F4F9', surface='#FFFFFF', surface2='#F6F7FC', hover='#EEF0F8', border='#E3E5F0', border2='#C9CDE0',
    text='#171A3A', muted='#6A6F8E', faint='#A0A4BD',
    primary='#2E37A4', primary_h='#3B45C4', primary_d='#B5B9DE', accent='#3B45C4', accentbg='#ECEEFC',
    fime='#3B45C4', fimebg='#ECEEFC', keo='#0B8FAA', keobg='#E1F4F8',
    ok='#16935F', okbg='#E2F5EC', warn='#B86F06', warnbg='#FCF0DB', danger='#D0404E', dangerbg='#FCE8EA',
    side1='#1A1E4F', side2='#262C7A', shadow=28,
)
DARK = dict(
    bg='#0F1124', surface='#181B33', surface2='#1F2340', hover='#272C50', border='#2A2F55', border2='#3D4374',
    text='#E9EBF7', muted='#9CA1C4', faint='#666B92',
    primary='#5560F0', primary_h='#6C76F6', primary_d='#343A78', accent='#7C85FF', accentbg='#252A5C',
    fime='#8F97FF', fimebg='#262B5E', keo='#3CC6E3', keobg='#123847',
    ok='#3DD497', okbg='#113A2B', warn='#F0B04A', warnbg='#3D2E10', danger='#FF6B78', dangerbg='#46202A',
    side1='#0A0C1C', side2='#151939', shadow=110,
)
BADGE_COLORS = ['#3B45C4', '#0B8FAA', '#16935F', '#C27A0E', '#9B3FB8', '#D0404E', '#4A6FA5', '#6F8A10']
T = dict(LIGHT)              # current theme (changed only by set_theme)


def set_theme(dark):
    """Switch to the dark or light palette (then call stylesheet() again)."""
    T.clear()
    T.update(DARK if dark else LIGHT)
    T['dark'] = dark


def icon_font(px):
    f = QFont()
    f.setFamilies(ICON_FONTS)
    f.setPixelSize(px)
    return f


def icon(name, color, size=16):
    """QIcon drawn from a glyph (name = GLYPHS key or a raw character), drawn at 3x for sharp display."""
    s = size * 3
    pm = QPixmap(s, s)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.TextAntialiasing)
    p.setFont(icon_font(int(s * 0.78)))
    p.setPen(QColor(color))
    p.drawText(pm.rect(), Qt.AlignCenter, GLYPHS.get(name, name))
    p.end()
    pm.setDevicePixelRatio(3)
    return QIcon(pm)


# Style sheet template: $names are replaced by the colors of T. '#Name' = objectName, '[prop="val"]' = property.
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

/* ---------------- page header */
#PageTitle { font-size: 19pt; font-weight: 700; background: transparent; }
#PageSub { color: $muted; background: transparent; }
#SectionTitle { font-size: 12pt; font-weight: 700; background: transparent; }
#Muted { color: $muted; background: transparent; }
#Faint { color: $faint; background: transparent; font-size: 9pt; }
#FieldLabel { color: $muted; font-weight: 600; font-size: 9pt; background: transparent; }
QLabel { background: transparent; }

/* ---------------- cards */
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

/* ---------------- fields */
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

/* ---------------- buttons */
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

/* ---------------- misc */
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
    """Style sheet of the current theme."""
    return QSS.substitute(T)


# =========================================================================== small widgets
def repolish(w):
    """Re-apply the style to w and its QFrame / QLabel children (needed after setProperty)."""
    for x in [w] + w.findChildren(QFrame) + w.findChildren(QLabel):
        x.style().unpolish(x)
        x.style().polish(x)
    w.update()


def set_prop(w, name, value):
    """Change a style property and refresh the style (nothing if unchanged)."""
    if w.property(name) != value:
        w.setProperty(name, value)
        repolish(w)


def shadow(w, blur=28, dy=4):
    """Soft drop shadow under a widget."""
    eff = QGraphicsDropShadowEffect(w)
    eff.setBlurRadius(blur)
    eff.setOffset(0, dy)
    eff.setColor(QColor(10, 14, 50, T['shadow']))
    w.setGraphicsEffect(eff)
    return eff


def label(text='', name=None, wrap=False):
    """QLabel with an objectName (for the style) and optional word wrap."""
    l = QLabel(text)
    if name:
        l.setObjectName(name)
    l.setWordWrap(wrap)
    return l


def glyph(name, px=16, obj=None):
    """QLabel showing an icon glyph."""
    l = QLabel(GLYPHS.get(name, name))
    l.setFont(icon_font(px))
    l.setAlignment(Qt.AlignCenter)
    if obj:
        l.setObjectName(obj)
    return l


def pill(text, kind='idle'):
    """Rounded status badge (kind: 'ok', 'warn', 'danger', 'idle')."""
    l = QLabel(text)
    l.setObjectName('Pill')
    l.setProperty('kind', kind)
    return l


def hline():
    """Thin horizontal separator."""
    f = QFrame()
    f.setFixedHeight(1)
    f.setStyleSheet('background: %s;' % T['border'])
    return f


class ElidedLabel(QLabel):
    """Label that shortens its text with '...' in the middle when there is not enough room."""

    def __init__(self, text=''):
        super().__init__()
        self._full = text
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setMinimumWidth(30)
        self._refresh()

    def setFullText(self, t):
        self._full = t
        self._refresh()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self._refresh()

    def _refresh(self):
        super().setText(self.fontMetrics().elidedText(self._full, Qt.ElideMiddle, max(10, self.width())))


class Clickable(QFrame):
    """Frame that emits 'clicked' (left button released inside it)."""
    clicked = pyqtSignal()

    def __init__(self, name):
        super().__init__()
        self.setObjectName(name)
        self.setCursor(Qt.PointingHandCursor)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.LeftButton and self.rect().contains(e.pos()):
            self.clicked.emit()
        super().mouseReleaseEvent(e)


class Toggle(QAbstractButton):
    """Animated on / off switch. State = isChecked(); 'knob' (0 = off, 1 = on) is the animated position."""

    def __init__(self, checked=False):
        super().__init__()
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        self._k = 1.0 if checked else 0.0
        self.setChecked(checked)
        self._anim = QPropertyAnimation(self, b'knob', self)
        self._anim.setDuration(160)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)
        self.toggled.connect(self._go)

    def sizeHint(self):
        return QSize(44, 24)

    def _go(self, on):
        self._anim.stop()
        self._anim.setEndValue(1.0 if on else 0.0)
        self._anim.start()

    def _get(self):
        return self._k

    def _set(self, v):
        self._k = v
        self.update()

    knob = pyqtProperty(float, _get, _set)

    def paintEvent(self, _):
        """Background color goes from border2 (off) to primary (on); the white knob slides with it."""
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        a, b = QColor(T['border2']), QColor(T['primary'])
        k = self._k
        c = QColor(int(a.red() + (b.red() - a.red()) * k), int(a.green() + (b.green() - a.green()) * k),
                   int(a.blue() + (b.blue() - a.blue()) * k))
        r = QRectF(self.rect()).adjusted(1, 1, -1, -1)
        p.setPen(Qt.NoPen)
        p.setBrush(c)
        p.drawRoundedRect(r, r.height() / 2, r.height() / 2)
        d = r.height() - 6
        p.setBrush(QColor('#FFFFFF'))
        p.drawEllipse(QRectF(r.x() + 3 + (r.width() - d - 6) * k, r.y() + 3, d, d))


class OptionCard(Clickable):
    """Clickable card with a radio button, a title and a description. key = value given back to the caller."""

    def __init__(self, key, title, desc):
        super().__init__('OptionCard')
        self.key = key
        self.setProperty('selected', False)
        h = QHBoxLayout(self)
        h.setContentsMargins(16, 14, 16, 14)
        h.setSpacing(12)
        radio = QFrame()
        radio.setObjectName('Radio')
        radio.setFixedSize(20, 20)
        h.addWidget(radio, 0, Qt.AlignTop)
        v = QVBoxLayout()
        v.setSpacing(3)
        v.addWidget(label(title, 'OptionTitle'))
        v.addWidget(label(desc, 'Muted', wrap=True))
        v.addStretch()
        h.addLayout(v, 1)

    def setSelected(self, on):
        set_prop(self, 'selected', on)


class Toast(QFrame):
    """Short notification at the bottom of the window (fades in, then fades out after 'ms')."""

    def __init__(self, parent):
        super().__init__(parent)
        self.setObjectName('Toast')
        h = QHBoxLayout(self)
        h.setContentsMargins(16, 10, 18, 10)
        h.setSpacing(10)
        self.ico = glyph('info', 15)
        self.msg = QLabel()
        h.addWidget(self.ico)
        h.addWidget(self.msg)
        self.op = QGraphicsOpacityEffect(self)
        self.setGraphicsEffect(self.op)
        self.anim = QPropertyAnimation(self.op, b'opacity', self)
        self.anim.setDuration(220)
        self.timer = QTimer(self, singleShot=True, timeout=self.fade_out)
        self.hide()

    def show_msg(self, text, kind='info', ms=3200):
        """kind: 'info', 'ok', 'warn', 'danger'."""
        self.ico.setText(GLYPHS[{'ok': 'check', 'warn': 'warn', 'danger': 'error'}.get(kind, 'info')])
        self.msg.setText(text)
        self.setProperty('kind', kind)
        repolish(self)
        self.adjustSize()
        par = self.parentWidget()
        self.move(QPoint((par.width() - self.width()) // 2, par.height() - self.height() - 86))
        self.raise_()
        self.show()
        self.anim.stop()
        try:
            self.anim.finished.disconnect()
        except TypeError:
            pass
        self.anim.setStartValue(self.op.opacity() if self.isVisible() else 0.0)
        self.anim.setEndValue(1.0)
        self.anim.start()
        self.timer.start(ms)

    def fade_out(self):
        self.anim.stop()
        self.anim.setStartValue(1.0)
        self.anim.setEndValue(0.0)
        self.anim.finished.connect(self.hide)
        self.anim.start()


class NavItem(Clickable):
    """Step of the sidebar: number, title and a status line (self.sub). States: 'active', 'done'."""

    def __init__(self, num, title):
        super().__init__('NavItem')
        self.setProperty('active', False)
        self.setProperty('done', False)
        h = QHBoxLayout(self)
        h.setContentsMargins(12, 10, 12, 10)
        h.setSpacing(12)
        self.num = label(str(num), 'NavNum')
        self.num.setFixedSize(26, 26)
        self.num.setAlignment(Qt.AlignCenter)
        h.addWidget(self.num)
        v = QVBoxLayout()
        v.setSpacing(0)
        v.addWidget(label(title, 'NavTitle'))
        self.sub = label('', 'NavSub')
        v.addWidget(self.sub)
        h.addLayout(v, 1)

    def setActive(self, on):
        set_prop(self, 'active', on)

    def setDone(self, on):
        set_prop(self, 'done', on)
