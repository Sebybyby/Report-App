"""Widgets modernes reutilisables : interrupteur, pastilles, cartes, toast, etc.

Role du fichier :
    Boite a outils d'interface PyQt5 utilisee par main.py. Chaque widget est une fabrique ou une
    petite classe qui s'appuie sur ui_theme (couleurs T, glyphes GLYPHS, police d'icones).

Mecanisme de style (a connaitre avant de modifier un widget) :
    La mise en forme est surtout faite par la feuille QSS de ui_theme. Un widget est reconnu par son
    objectName() (ex. 'Pill', 'Card', 'NavItem') et son etat par une propriete dynamique
    (setProperty('kind', 'ok'), 'active', 'selected', 'done'...). Qt ne relit pas le style quand une
    propriete change : il faut appeler repolish() (ou set_prop(), qui le fait), sinon l'affichage
    reste celui de l'etat precedent.

Widgets principaux : Toggle (interrupteur anime), Toast (notification), OptionCard (carte radio),
NavItem (etape de la barre laterale), Clickable (cadre cliquable), ElidedLabel (texte tronque).
"""
from PyQt5.QtCore import (QEasingCurve, QPoint, QPropertyAnimation, QRectF, QSize, Qt, QTimer, pyqtProperty,
                          pyqtSignal)
from PyQt5.QtGui import QColor, QPainter
from PyQt5.QtWidgets import (QAbstractButton, QFrame, QGraphicsDropShadowEffect, QGraphicsOpacityEffect,
                             QHBoxLayout, QLabel, QSizePolicy, QVBoxLayout)

from ui_theme import GLYPHS, T, icon_font


def repolish(w):
    """Re-applique la feuille de style a w et a ses QFrame / QLabel enfants.

    Necessaire apres setProperty() : unpolish puis polish force Qt a relire les selecteurs
    [prop="valeur"] de la QSS. Ne couvre pas les QPushButton ni les autres types de widgets enfants.
    """
    for x in [w] + w.findChildren(QFrame) + w.findChildren(QLabel):
        x.style().unpolish(x)
        x.style().polish(x)
    w.update()


def set_prop(w, name, value):
    """Change une propriete dynamique (utilisee dans la feuille de style) et rafraichit le style.

    Ne fait rien si la valeur est deja la meme (evite un repolish inutile). Attention : la
    comparaison w.property(name) != value est faite telle quelle (bool, str...).
    """
    if w.property(name) != value:
        w.setProperty(name, value)
        repolish(w)


def shadow(w, blur=28, dy=4):
    """Ajoute une ombre portee douce a un widget.

    blur : rayon de flou ; dy : decalage vertical en pixels ; la couleur (alpha) vient de T['shadow'].
    Retourne l'effet cree (utile si l'appelant veut le modifier plus tard).
    """
    eff = QGraphicsDropShadowEffect(w)
    eff.setBlurRadius(blur)
    eff.setOffset(0, dy)
    eff.setColor(QColor(10, 14, 50, T['shadow']))
    w.setGraphicsEffect(eff)
    return eff


def label(text='', name=None, wrap=False):
    """Cree un QLabel avec objectName (pour le style) et retour a la ligne optionnel.

    name : objectName optionnel (ex. 'Muted', 'NavTitle') ciblé par la QSS. wrap : retour a la ligne auto.
    """
    l = QLabel(text)
    if name:
        l.setObjectName(name)
    l.setWordWrap(wrap)
    return l


def glyph(name, px=16, obj=None):
    """QLabel affichant une icone de la police Windows (voir GLYPHS).

    name : cle de GLYPHS (ou caractere brut) ; px : taille en pixels ; obj : objectName optionnel.
    Le texte est le glyphe Unicode : son rendu depend de la police Segoe installee sur le PC.
    """
    l = QLabel(GLYPHS.get(name, name))
    l.setFont(icon_font(px))
    l.setAlignment(Qt.AlignCenter)
    if obj:
        l.setObjectName(obj)
    return l


def pill(text, kind='idle'):
    """Pastille de statut arrondie (kind : 'ok', 'warn', 'danger', 'idle').

    Le style visuel est choisi par la QSS via la propriete 'kind' (ex. #Pill[kind="ok"]).
    """
    l = QLabel(text)
    l.setObjectName('Pill')
    l.setProperty('kind', kind)
    return l


def hline():
    """Trait horizontal fin (separateur de 1 px) colore avec la bordure du theme."""
    f = QFrame()
    f.setFixedHeight(1)
    f.setStyleSheet('background: %s;' % T['border'])
    return f


class ElidedLabel(QLabel):
    """Label qui tronque le texte avec '...' quand la place manque.

    Le texte complet est garde dans self._full ; seule l'affichage est tronque (au milieu, ElideMiddle).
    Utiliser setFullText() pour changer le texte. La largeur minimale de troncature est de 10 px.
    """

    def __init__(self, text=''):
        super().__init__()
        self._full = text
        # Ignored : le label n'impose pas sa largeur au layout (il se contente de la place disponible).
        self.setSizePolicy(QSizePolicy.Ignored, QSizePolicy.Preferred)
        self.setMinimumWidth(30)
        self._refresh()

    def setFullText(self, t):
        """Change le texte complet (tronque a l'affichage si trop long)."""
        self._full = t
        self._refresh()

    def resizeEvent(self, e):
        """Recalcule la troncature quand la largeur change."""
        super().resizeEvent(e)
        self._refresh()

    def _refresh(self):
        """Applique la troncature '...' au milieu du texte (super().setText : evite la boucle de setText)."""
        super().setText(self.fontMetrics().elidedText(self._full, Qt.ElideMiddle, max(10, self.width())))


class Clickable(QFrame):
    """Cadre cliquable (emet 'clicked') avec curseur main.

    Sert de base a OptionCard et NavItem. Le clic n'est valide que s'il est relache a l'interieur
    du cadre (glisser hors du cadre annule le clic). Le nom est donne comme objectName (style QSS).
    """
    clicked = pyqtSignal()

    def __init__(self, name):
        super().__init__()
        self.setObjectName(name)
        self.setCursor(Qt.PointingHandCursor)

    def mouseReleaseEvent(self, e):
        """Clic gauche relache dans le cadre -> signal clicked (puis traitement standard de Qt)."""
        if e.button() == Qt.LeftButton and self.rect().contains(e.pos()):
            self.clicked.emit()
        super().mouseReleaseEvent(e)


# ============================================================================ interrupteur
class Toggle(QAbstractButton):
    """Interrupteur on/off anime (remplace une case a cocher).

    Etat logique = isChecked() (QAbstractButton). La position visuelle est la propriete 'knob'
    (0.0 = off, 1.0 = on) animee par QPropertyAnimation a chaque bascule (160 ms). 'knob' doit
    etre declaree via pyqtProperty pour que QPropertyAnimation puisse la piloter.
    """
    def __init__(self, checked=False):
        super().__init__()
        self.setCheckable(True)
        self.setCursor(Qt.PointingHandCursor)
        # Position initiale sans animation (1.0 si coche d'entree).
        self._k = 1.0 if checked else 0.0
        self.setChecked(checked)
        self._anim = QPropertyAnimation(self, b'knob', self)
        self._anim.setDuration(160)
        self._anim.setEasingCurve(QEasingCurve.OutCubic)
        self.toggled.connect(self._go)

    def sizeHint(self):
        """Taille par defaut de l'interrupteur (44 x 24 px)."""
        return QSize(44, 24)

    def _go(self, on):
        """Lance l'animation du bouton vers la position on / off (appele a chaque changement d'etat)."""
        self._anim.stop()
        self._anim.setEndValue(1.0 if on else 0.0)
        self._anim.start()

    def _get(self):
        """Position du bouton (0 = off, 1 = on) pour l'animation (getter de la propriete 'knob')."""
        return self._k

    def _set(self, v):
        """Fixe la position du bouton et redessine (setter de 'knob', appele a chaque image d'animation)."""
        self._k = v
        self.update()

    knob = pyqtProperty(float, _get, _set)

    def paintEvent(self, _):
        """Dessine le fond (couleur interpolee entre border2 (off) et primary (on)) et le bouton rond.

        Le rond blanc se deplace de gauche a droite proportionnellement a _k (interpolation lineaire).
        """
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


# ============================================================================ carte d'option (radio)
class OptionCard(Clickable):
    """Carte d'option cliquable avec bouton radio (titre + description).

    key : identifiant logique renvoye a l'appelant (ex. le type de rapport choisi).
    Le 'radio' est un simple QFrame stylise : son aspect coche depend de la propriete 'selected'
    (regle QSS #OptionCard[selected="true"] #Radio). La selection est pilotee par setSelected().
    """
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
        """Selectionne / deselectionne la carte (changement de style)."""
        set_prop(self, 'selected', on)


# ============================================================================ toast (notification ephemere)
class Toast(QFrame):
    """Notification ephemere en bas de la fenetre (apparait puis s'estompe).

    Le parent doit etre la fenetre (ou le conteneur) : la position est calculee par rapport a lui.
    Fondu d'entree (220 ms) par QGraphicsOpacityEffect, puis disparition automatique via QTimer
    apres 'ms' millisecondes (fade_out).
    """
    def __init__(self, parent):
        super().__init__(parent)
        self.setObjectName('Toast')
        h = QHBoxLayout(self)
        h.setContentsMargins(16, 10, 18, 10)
        h.setSpacing(10)
        self.ico = glyph('info', 15)     # l'icone change selon le type de message (show_msg)
        self.msg = QLabel()
        h.addWidget(self.ico)
        h.addWidget(self.msg)
        self.op = QGraphicsOpacityEffect(self)   # effet d'opacite utilise par les animations de fondu
        self.setGraphicsEffect(self.op)
        self.anim = QPropertyAnimation(self.op, b'opacity', self)
        self.anim.setDuration(220)
        self.timer = QTimer(self, singleShot=True, timeout=self.fade_out)
        self.hide()

    def show_msg(self, text, kind='info', ms=3200):
        """Affiche un message (kind : 'info', 'ok', 'warn', 'danger') pendant ms millisecondes.

        Position : centre horizontal, 86 px au-dessus du bas du parent (au-dessus de la barre basse).
        Si le toast est deja visible, le fondu repart de son opacite courante.
        """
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
        # Retire un eventuel 'hide' laisse par un fade_out precedent (sinon le toast se cacherait
        # en plein affichage).
        try:
            self.anim.finished.disconnect()
        except TypeError:
            pass   # aucune connexion a retirer
        # Piege : self.isVisible() est deja True ici (show() vient d'etre appele), donc la valeur de
        # depart est toujours l'opacite courante, jamais 0.0. Le fondu d'entree ne part donc pas de 0.
        self.anim.setStartValue(self.op.opacity() if self.isVisible() else 0.0)
        self.anim.setEndValue(1.0)
        self.anim.start()
        self.timer.start(ms)

    def fade_out(self):
        """Fait disparaitre la notification en fondu (puis cache le widget via le signal finished)."""
        self.anim.stop()
        self.anim.setStartValue(1.0)
        self.anim.setEndValue(0.0)
        self.anim.finished.connect(self.hide)
        self.anim.start()


# ============================================================================ element de navigation
class NavItem(Clickable):
    """Element de navigation de la barre laterale (numero, titre, sous-titre d'etat).

    Etats visuels (proprietes dynamiques) : 'active' (etape affichee) et 'done' (etape terminee,
    numero en vert). Le sous-titre self.sub est rempli par main.py (ex. nombre de rapports).
    """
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
        """Marque l'etape comme affichee."""
        set_prop(self, 'active', on)

    def setDone(self, on):
        """Marque l'etape comme terminee (numero en vert)."""
        set_prop(self, 'done', on)
