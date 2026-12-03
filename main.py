"""RF GLOBAL REPORT – EMVCo PICC analog reports -> PowerPoint.

PyQt5 desktop app in 3 steps: 1. Samples & reports  2. Settings  3. Generate.
Load the reports of each sample (FIME .docx, Keolabs .pdf, Combination .xlsx / .txt) and the app builds a
PowerPoint: 'correlation' (report.py) or 'evaluation' (report_eval.py).

This file only holds the interface: the main window (Main), the 3 pages, the sample cards and a Worker thread
that reads the reports and builds the PowerPoint without freezing the window. Settings and the last session
are saved with QSettings.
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

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)              # so the other modules are found whatever the start folder

import excel_view                                                                  # noqa: E402
from analysis import FDT_HI, FDT_LO, analyse_sample, combined_verdicts, sample_status  # noqa: E402
from combination import is_combination_file                                        # noqa: E402
from parsers import parse_report                                                   # noqa: E402
from report import build_report                                                    # noqa: E402
from report_eval import build_eval_report, evaluate                                # noqa: E402
from ui import (BADGE_COLORS, GLYPHS, T, Clickable, ElidedLabel, NavItem, OptionCard, Toast, Toggle,  # noqa: E402
                glyph, icon, label, pill, set_prop, set_theme, shadow, stylesheet)

APP_NAME = 'RF GLOBAL REPORT'
VERSION = '2.0'
REPORT_EXT = ('.docx', '.pdf')        # EMVCo reports (FIME / Keolabs)
COMBI_EXT = ('.xlsx', '.txt')         # Combination test reports (internal bench)
# Sample number in a path: 'Sample1', 'Sample 2', or the token 'S1' ('..._S1_Fnom', folder 'S1')
SAMPLE_RE = re.compile(r'sample\s*[_\- ]?\s*(\d+)|(?<![A-Za-z0-9])S(\d+)(?![A-Za-z0-9])', re.I)
C_ACCENT, C_NEUTRAL, C_DANGER, C_WHITE = '#5B66E0', '#8A8FAE', '#E0505E', '#FFFFFF'   # icon colors

REPORT_TYPES = OrderedDict([
    ('correlation', ('FIME / Keolabs Correlation', 'Comparison between samples and between the two benches : '
                                                   'PASS/FAIL, CAB111, LMA, FDT.')),
    ('evaluation', ('Powerpoint Project Evaluation', 'Thales Template Report : synthesis, conclusion, '
                                                     '3D View Position, FDT ATQA, LMA, contact and Combination report.')),
])
# Values typed on each sample card (evaluation report only): (key, label, tooltip)
EXTRA_FIELDS = [('freq', 'Freq. (MHz)', 'Unloaded frequency, e.g. 16,94'), ('hini', 'Hini (A/m)', 'e.g. 1,1'),
                ('hini_tx', 'Hini transac.', 'Hini transaction (A/m), e.g. 1,5')]
# Sidebar steps: (title, subtitle shown on top of the page)
PAGES = [
    ('Samples & reports', 'Add the FIME (.docx) and Keolabs (.pdf) reports of each sample — one file per run. '
                          'Drag and drop files or folders directly on the cards.'),
    ('Settings', 'Customize the PowerPoint and the way the verdicts are compared.'),
    ('Generate', 'Check that everything is ready, start the generation and look at the results summary.'),
]


def sample_num(m):
    """Sample number of a SAMPLE_RE match."""
    return int(m.group(1) or m.group(2))


def guess_bench(path):
    """.docx = FIME, .xlsx / .txt = Combination ('Combi'), anything else = Keolabs."""
    low = path.lower()
    if low.endswith(COMBI_EXT):
        return 'Combi'
    return 'FIME' if low.endswith('.docx') else 'Keolabs'


def walk_reports(paths):
    """Expand folders (recursively) and keep only the reports: .docx / .pdf, and .xlsx / .txt that are
    Combination files. A Combination .txt is replaced by its .xlsx when both exist. Office temp files skipped."""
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
        if os.path.basename(p).startswith('~$'):
            continue
        if low.endswith(REPORT_EXT):
            keep.append(p)
        elif low.endswith(COMBI_EXT):
            twin = os.path.splitext(p)[0] + '.xlsx'
            if low.endswith('.txt') and os.path.isfile(twin):
                if twin not in out and os.path.normpath(twin) not in keep and is_combination_file(twin):
                    keep.append(os.path.normpath(twin))
                continue
            if is_combination_file(p):
                keep.append(p)
    return keep


def group_by_sample(roots):
    """Smart import: {sample number or None: {'files': [...], 'desc': str}} from the numbers found in the paths.

    desc = the first parent folder holding the sample number, without it ('Sample1_R20_0267GXLA' -> 'R20_0267GXLA'),
    unless it contains 'report'."""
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
    """Local paths of dropped files / folders."""
    return [u.toLocalFile() for u in mime.urls() if u.isLocalFile()]


def scroll_wrap(inner):
    """Put a widget in a borderless, transparent scroll area."""
    inner.setObjectName('ScrollHost')
    s = QScrollArea()
    s.setWidgetResizable(True)
    s.setFrameShape(QFrame.NoFrame)
    s.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
    s.setWidget(inner)
    return s


def card(title=None, sub=None):
    """Rounded white card with optional title / subtitle. Returns (card, layout)."""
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
    """Push button with icon, style (objectName: Primary, Ghost, Link...) and tooltip."""
    b = QPushButton(text)
    if name:
        b.setObjectName(name)
    if ico:
        b.setIcon(icon(ico, color))
    if tip:
        b.setToolTip(tip)
    b.setCursor(Qt.PointingHandCursor)
    return b


class DropMixin:
    """Drag & drop of files / folders on a frame: highlights it ('drag' property) and calls on_drop(paths)."""

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()
            set_prop(self, 'drag', True)

    def dragMoveEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dragLeaveEvent(self, e):
        set_prop(self, 'drag', False)

    def dropEvent(self, e):
        set_prop(self, 'drag', False)
        e.acceptProposedAction()
        self.on_drop(urls_to_paths(e.mimeData()))


class DropFrame(DropMixin, Clickable):
    """Clickable frame that accepts dropped files; emits 'dropped' (list of paths)."""
    dropped = pyqtSignal(list)

    def __init__(self, name):
        super().__init__(name)
        self.setProperty('drag', False)
        self.setAcceptDrops(True)

    def on_drop(self, paths):
        self.dropped.emit(paths)


# =========================================================================== step 1: samples
class FileRow(QFrame):
    """One report in a sample card: FIME / KEOLABS / COMBI chip, file name, remove button."""
    removed = pyqtSignal(str)

    def __init__(self, path):
        super().__init__()
        self.setObjectName('FileRow')
        b = guess_bench(path)
        h = QHBoxLayout(self)
        h.setContentsMargins(8, 5, 4, 5)
        h.setSpacing(8)
        chip = label({'FIME': 'FIME', 'Keolabs': 'KEOLABS', 'Combi': 'COMBI'}[b], 'Chip')
        chip.setProperty('bench', b)
        chip.setFixedWidth(chip.fontMetrics().horizontalAdvance('KEOLABS') + 22)
        chip.setAlignment(Qt.AlignCenter)
        h.addWidget(chip)
        name = ElidedLabel(os.path.basename(path))
        name.setToolTip(path)
        h.addWidget(name, 1)
        x = QPushButton()
        x.setObjectName('IconBtn')
        x.setIcon(icon('close', C_DANGER, 12))
        x.setToolTip('Remove this report')
        x.setCursor(Qt.PointingHandCursor)
        x.clicked.connect(lambda: self.removed.emit(path))
        h.addWidget(x)


class SampleCard(DropMixin, QFrame):
    """Card of one sample: name, description, typed values (evaluation only), reports list and drop zone.
    self.paths = its reports (FIME first, then by file name). Emits 'changed' on every change."""
    changed = pyqtSignal()
    remove_me = pyqtSignal(object)

    def __init__(self, page, name, desc='', paths=(), extra=None):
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
        self.name.setToolTip('Click to rename the sample')
        self.name.textChanged.connect(self.changed)
        head.addWidget(self.name, 1)
        self.status = pill('Empty')
        head.addWidget(self.status)
        rm = QPushButton()
        rm.setObjectName('IconBtn')
        rm.setIcon(icon('delete', C_DANGER, 15))
        rm.setToolTip('Delete this sample')
        rm.setCursor(Qt.PointingHandCursor)
        rm.clicked.connect(lambda: self.remove_me.emit(self))
        head.addWidget(rm)
        v.addLayout(head)

        self.desc = QLineEdit(desc)
        self.desc.setObjectName('DescEdit')
        self.desc.setPlaceholderText('Add a description (e.g. 0231GXDH – 2/3 Antenna)')
        self.desc.textChanged.connect(self.changed)
        v.addWidget(self.desc)

        # typed values (evaluation report only), passed as text to report_eval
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
        self.counters = {}
        for b in ('FIME', 'Keolabs', 'Combi'):
            c = label('', 'Counter')
            c.setProperty('bench', b)
            cnt.addWidget(c)
            self.counters[b] = c
        cnt.addStretch()
        v.addLayout(cnt)

        # drop zone (shown when there is no file)
        self.drop = Clickable('DropZone')
        self.drop.setMinimumHeight(170)
        self.drop.clicked.connect(self.add_files)
        dl = QVBoxLayout(self.drop)
        dl.setSpacing(4)
        dl.addStretch()
        dl.addWidget(glyph('upload', 30, 'DropIcon'))
        t = label('Drag and drop your reports here')
        t.setAlignment(Qt.AlignCenter)
        t.setStyleSheet('font-weight: 600;')
        dl.addWidget(t)
        t2 = label('or click to browse  ·  FIME .docx  ·  Keolabs .pdf  ·  Combination .xlsx', 'Faint')
        t2.setAlignment(Qt.AlignCenter)
        dl.addWidget(t2)
        dl.addStretch()
        v.addWidget(self.drop, 1)

        # list of the files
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
        for text, ico, tip, slot in (
                ('Files', 'add', 'Add reports (.docx / .pdf)', self.add_files),
                ('Folder', 'folder', 'Add all the reports of a folder and its subfolders', self.add_dir),
                ('Combination', 'add', 'Add Combination test reports (.xlsx / .txt of the internal bench)',
                 self.add_combi)):
            b = button(text, ico, C_ACCENT, 'Link', tip)
            b.clicked.connect(slot)
            foot.addWidget(b)
        foot.addStretch()
        self.bc = button('Clear', 'clear', C_NEUTRAL, 'Ghost', 'Remove all the reports of this sample')
        self.bc.clicked.connect(self.clear)
        foot.addWidget(self.bc)
        v.addLayout(foot)

        self.add_paths(paths)
        self.refresh()

    # ------------------------------------------------------------------ state
    def set_index(self, i):
        """Number and color of the badge (i = 0-based position of the card)."""
        self.badge.setText(str(i + 1))
        self.badge.setStyleSheet('background: %s;' % BADGE_COLORS[i % len(BADGE_COLORS)])

    def extra_values(self):
        return {k: e.text().strip() for k, e in self.extra.items()}

    def label_text(self):
        """Sample name ('Sample N' if empty)."""
        return self.name.text().strip() or 'Sample %s' % self.badge.text()

    def count(self, bench):
        return sum(1 for p in self.paths if guess_bench(p) == bench)

    def counts(self):
        """(number of FIME reports, number of Keolabs reports)."""
        return self.count('FIME'), self.count('Keolabs')

    def n_combi(self):
        return self.count('Combi')

    def state(self):
        """'empty', 'combi' (Combination tests only), 'incomplete' (one EMVCo bench) or 'ready' (both)."""
        nf, nk = self.counts()
        if not nf and not nk:
            return 'combi' if self.n_combi() else 'empty'
        return 'ready' if nf and nk else 'incomplete'

    def refresh(self):
        """Update the counters, the status badge and drop zone / file list."""
        nf, nk = self.counts()
        nc = self.n_combi()
        for b, n, word in (('FIME', nf, 'run'), ('Keolabs', nk, 'run'), ('Combi', nc, 'test')):
            name = 'Combination' if b == 'Combi' else b
            self.counters[b].setText('%s · %d %s%s' % (name, n, word, 's' if n > 1 else ''))
            set_prop(self.counters[b], 'empty', n == 0)
        self.counters['Combi'].setVisible(nc > 0)
        st = self.state()
        ev = self.page.main.report_type() == 'evaluation'
        if st == 'incomplete' and ev:
            st = 'ready'          # one bench is normal for an evaluation report
        if st == 'combi' and not ev:
            st = 'combi_ignored'
        txt, kind, tip = {
            'empty': ('Empty', 'idle', 'No report: this sample will be ignored'),
            'combi': ('Combination', 'ok', 'Combination tests only: Combination slides of the evaluation report'),
            'combi_ignored': ('Combination', 'warn', 'Combination tests are only used by the '
                                                     '"Project Evaluation" report (Settings)'),
            'incomplete': ('One bench', 'warn', 'Comparison between samples possible, but no FIME / Keolabs '
                                                'correlation for this sample'),
            'ready': ('Ready', 'ok', 'FIME and Keolabs reports present'),
        }[st]
        self.status.setText(txt)
        self.status.setToolTip(tip)
        set_prop(self.status, 'kind', kind)
        self.drop.setVisible(not self.paths)
        self.list_s.setVisible(bool(self.paths))
        self.bc.setEnabled(bool(self.paths))

    def _rebuild_rows(self):
        while self.list_l.count():
            w = self.list_l.takeAt(0).widget()
            if w:
                w.deleteLater()
        for p in self.paths:
            r = FileRow(p)
            r.removed.connect(self.remove)
            self.list_l.addWidget(r)
        self.list_l.addStretch()

    def _set_paths(self, paths):
        self.paths = paths
        self._rebuild_rows()
        self.refresh()
        self.changed.emit()

    # ------------------------------------------------------------------ files
    def add_paths(self, paths):
        """Add reports (files or folders, no duplicates). Returns the number added."""
        new = list(OrderedDict.fromkeys(p for p in walk_reports(paths) if p not in self.paths))
        if new:
            self._set_paths(sorted(self.paths + new,
                                   key=lambda p: (guess_bench(p) != 'FIME', os.path.basename(p).lower())))
        return len(new)

    def remove(self, path):
        if path in self.paths:
            self._set_paths([p for p in self.paths if p != path])

    def clear(self):
        self._set_paths([])

    def _pick_files(self, title, filters):
        main = self.page.main
        paths, _ = QFileDialog.getOpenFileNames(self, title + ' – ' + self.label_text(), main.last_dir(), filters)
        if paths:
            main.set_last_dir(os.path.dirname(paths[0]))
            self._report(self.add_paths(paths))

    def add_files(self):
        self._pick_files('Reports', 'Reports (*.docx *.pdf *.xlsx *.txt);;FIME report (*.docx);;'
                                    'Keolabs report (*.pdf);;Combination test (*.xlsx *.txt)')

    def add_combi(self):
        self._pick_files('Combination tests', 'Combination tests (*.xlsx *.txt);;All files (*.*)')

    def add_dir(self):
        main = self.page.main
        d = QFileDialog.getExistingDirectory(self, 'Reports folder – ' + self.label_text(), main.last_dir())
        if d:
            main.set_last_dir(d)
            self._report(self.add_paths([d]))

    def on_drop(self, paths):
        self._report(self.add_paths(paths))

    def _report(self, n):
        """Toast with the number of reports added."""
        if n:
            self.page.main.toast('%d report%s added to "%s"' % (n, 's' * (n > 1), self.label_text()), 'ok')
        else:
            self.page.main.toast('No new report recognized (.docx / .pdf EMVCo, .xlsx / .txt Combination)', 'warn')


class SamplesPage(QWidget):
    """Step 1: smart import banner + grid of sample cards (1 to 4 columns depending on the width)."""
    changed = pyqtSignal()

    def __init__(self, main):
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

        # smart import banner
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
        tv.addWidget(label('Smart import', 'SectionTitle'))
        tv.addWidget(label('Drop a campaign folder here (e.g. holding "FIME Report" and "Keolabs_Report"): '
                           'the reports are automatically sorted by sample (Sample1, Sample2…).', 'Muted', wrap=True))
        h.addLayout(tv, 1)
        bimp = button('Import a folder…', 'folder_open', C_ACCENT, tip='Ctrl+I')
        bimp.clicked.connect(self.import_dialog)
        h.addWidget(bimp)
        v.addWidget(ban)

        # toolbar
        tb = QHBoxLayout()
        self.count_lbl = label('', 'SectionTitle')
        tb.addWidget(self.count_lbl)
        tb.addStretch()
        b_add = button('Add a sample', 'add', C_ACCENT, tip='Ctrl+N')
        b_add.clicked.connect(lambda: self.add_sample())
        b_clr = button('Clear all', 'delete', C_NEUTRAL, 'Ghost', 'Delete all the samples')
        b_clr.clicked.connect(self.clear_all)
        tb.addWidget(b_add)
        tb.addWidget(b_clr)
        v.addLayout(tb)

        # cards grid
        self.grid_w = QWidget()
        self.grid_w.setObjectName('ScrollHost')
        self.grid = QGridLayout(self.grid_w)
        self.grid.setContentsMargins(0, 0, 0, 0)
        self.grid.setSpacing(18)
        v.addWidget(self.grid_w)
        v.addStretch()

        # 'Add a sample' card, always the last cell of the grid
        self.add_card = DropFrame('AddCard')
        self.add_card.setMinimumHeight(300)
        self.add_card.setMinimumWidth(330)
        self.add_card.clicked.connect(lambda: self.add_sample())
        self.add_card.dropped.connect(lambda ps: self.add_sample(paths=ps))
        al = QVBoxLayout(self.add_card)
        al.addStretch()
        al.addWidget(glyph('add', 28))
        t = label('Add a sample')
        t.setAlignment(Qt.AlignCenter)
        t.setStyleSheet('font-weight: 700; font-size: 11pt;')
        al.addWidget(t)
        t2 = label('or drop reports here', 'Faint')
        t2.setAlignment(Qt.AlignCenter)
        al.addWidget(t2)
        al.addStretch()

    # ------------------------------------------------------------------ cards
    def add_sample(self, name=None, desc='', paths=(), quiet=False, extra=None):
        """Add a sample card and return it. quiet = no focus and no toast (restore / import)."""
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
                self.main.toast('"%s" created with %d report%s' % (c.label_text(), n, 's' * (n > 1)), 'ok')
        return c

    def _delete_cards(self, cards):
        for c in cards:
            self.cards.remove(c)
            c.setParent(None)
            c.deleteLater()

    def _confirm(self, question):
        return QMessageBox.question(self, APP_NAME, question, QMessageBox.Yes | QMessageBox.No) == QMessageBox.Yes

    def remove_sample(self, c):
        """Delete one card (asks for confirmation if it has reports)."""
        if c.paths and not self._confirm('Delete "%s" and its %d report(s)?' % (c.label_text(), len(c.paths))):
            return
        self._delete_cards([c])
        self.relayout(force=True)
        self._changed()

    def clear_all(self):
        if not self.cards:
            return
        if any(c.paths for c in self.cards) and not self._confirm('Delete all the samples and their reports?'):
            return
        self._delete_cards(list(self.cards))
        self.relayout(force=True)
        self._changed()

    def _changed(self):
        """Update the 'N samples · N reports' counter and tell the window."""
        n = len(self.cards)
        nr = sum(len(c.paths) for c in self.cards)
        self.count_lbl.setText('%d sample%s  ·  %d report%s' % (n, 's' * (n > 1), nr, 's' * (nr > 1)))
        self.changed.emit()

    def relayout(self, force=False):
        """Place the cards in the grid: 360 px per card + 18 px spacing, 1 to 4 columns."""
        w = max(1, self.width() - 72)
        cols = max(1, min(4, (w + 18) // (360 + 18)))
        if cols == self._cols and not force:
            return
        self._cols = cols
        while self.grid.count():
            self.grid.takeAt(0)
        for i, c in enumerate(self.cards):
            c.set_index(i)
        for i, wdg in enumerate(self.cards + [self.add_card]):
            self.grid.addWidget(wdg, i // cols, i % cols)
        for k in range(4):
            self.grid.setColumnStretch(k, 1 if k < cols else 0)

    def resizeEvent(self, e):
        super().resizeEvent(e)
        self.relayout()

    # ------------------------------------------------------------------ smart import
    def import_dialog(self):
        d = QFileDialog.getExistingDirectory(self, 'Campaign folder to import', self.main.last_dir())
        if d:
            self.main.set_last_dir(d)
            self.smart_import([d])

    def smart_import(self, roots):
        """Sort the reports by 'SampleN' (group_by_sample), create or complete the cards, fill the description.
        If all the cards are empty they are replaced; otherwise a card named 'Sample N' gets the new reports."""
        groups = group_by_sample(roots)
        if not groups:
            self.main.toast('No .docx / .pdf report found in this selection', 'warn')
            return
        if all(not c.paths for c in self.cards):
            self._delete_cards(list(self.cards))
        by_name = {c.label_text().lower().replace(' ', ''): c for c in self.cards}
        n_files, n_new = 0, 0
        for num in sorted(groups, key=lambda k: (k is None, k or 0)):
            g = groups[num]
            name = 'Sample %d' % num if num is not None else 'Unsorted'
            c = by_name.get(name.lower().replace(' ', ''))
            if c is None:
                c = self.add_sample(name, quiet=True)
                n_new += 1
            n_files += c.add_paths(g['files'])
            if g['desc'] and not c.desc.text().strip():
                c.desc.setText(g['desc'])
        self.relayout(force=True)
        self._changed()
        self.main.toast('Import: %d report%s sorted into %d sample%s%s' % (
            n_files, 's' * (n_files > 1), len(groups), 's' * (len(groups) > 1),
            ' (%d created)' % n_new if n_new else ''), 'ok' if n_files else 'warn')


# =========================================================================== step 2: settings
def toggle_row(toggle, title, desc):
    """Layout: switch on the left, bold title + grey description on the right."""
    h = QHBoxLayout()
    h.setSpacing(14)
    h.addWidget(toggle, 0, Qt.AlignTop)
    tv = QVBoxLayout()
    tv.setSpacing(2)
    tv.addWidget(label(title, 'OptionTitle'))
    tv.addWidget(label(desc, 'Muted', wrap=True))
    h.addLayout(tv, 1)
    return h


def option_cards(options, on_click):
    """Row of OptionCards from {key: (title, description)}. Returns (layout, cards)."""
    h = QHBoxLayout()
    h.setSpacing(14)
    cards = []
    for k, (t, d) in options.items():
        o = OptionCard(k, t, d)
        o.clicked.connect(lambda k=k: on_click(k))
        cards.append(o)
        h.addWidget(o, 1)
    return h, cards


CORR_TITLE, EVAL_TITLE = 'FIME / Keolabs correlation', 'EMVCo Evaluation'
DEFAULT_TITLES = (CORR_TITLE, EVAL_TITLE, 'Corrélation FIME / Keolabs', '')   # replaced when the type changes


class SettingsPage(QWidget):
    """Step 2: report type, texts, evaluation info, content, output file.
    Values are read from QSettings here and saved by Main._save()."""
    changed = pyqtSignal()

    def __init__(self, main):
        super().__init__()
        self.main = main
        self.setObjectName('Page')
        st = main.settings
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        inner = QWidget()
        v = QVBoxLayout(inner)
        v.setContentsMargins(36, 8, 36, 28)
        v.setSpacing(18)
        outer.addWidget(scroll_wrap(inner))

        # --- report type
        c, cv = card('Report type', 'Which PowerPoint do you want to produce?')
        h, self.type_cards = option_cards(REPORT_TYPES, self.set_type)
        cv.addLayout(h)
        v.addWidget(c)

        # --- texts
        c, cv = card('Report presentation', 'Texts shown on the title page and in the footer of the slides.')
        g = QGridLayout()
        g.setHorizontalSpacing(18)
        g.setVerticalSpacing(6)
        self.title = QLineEdit(st.value('title', CORR_TITLE))
        self.subtitle = QLineEdit(st.value('subtitle', ''))
        self.subtitle.setPlaceholderText('e.g. EMVCo 3.2 Type A campaign – November 2026  (automatic if empty)')
        self.footer = QLineEdit(st.value('footer', ''))
        self.footer.setPlaceholderText('e.g. THALES GROUP LIMITED DISTRIBUTION  (optional)')
        g.addWidget(label('TITLE', 'FieldLabel'), 0, 0)
        g.addWidget(label('SUBTITLE', 'FieldLabel'), 0, 1)
        g.addWidget(self.title, 1, 0)
        g.addWidget(self.subtitle, 1, 1)
        g.addWidget(label('FOOTER', 'FieldLabel'), 2, 0)
        g.addWidget(self.footer, 3, 0, 1, 2)
        g.setRowMinimumHeight(2, 28)
        g.setColumnStretch(0, 2)
        g.setColumnStretch(1, 3)
        cv.addLayout(g)
        v.addWidget(c)

        # --- evaluation report info (saved as 'eval_<key>')
        c, cv = card('Evaluation report information',
                     'Used on the title page, the "Samples type" slide and the Contact slide. Everything is '
                     'optional. The values per sample (frequency, Hini) are typed on the cards of step 1.')
        self.eval_card = c
        g = QGridLayout()
        g.setHorizontalSpacing(18)
        g.setVerticalSpacing(4)
        self.ev = {}
        fields = [('author', 'AUTHOR', 'e.g. C.Colombard'),
                  ('product', 'PRODUCT ("RF Eval" slide)', 'e.g. R17 chip (Kona metal card)'),
                  ('chip', 'CHIP', 'e.g. G343 chip - R17 (with job letter J3F)'),
                  ('structure', 'STRUCTURE', 'e.g. Metal on front + ferrite / PVC back'),
                  ('tests', 'TESTS MADE', 'e.g. Frequency & q factor / Hini / Combination tests & EMVco'),
                  ('freq_target', 'TARGET FREQUENCY (MHz)', 'e.g. 17'),
                  ('bench', 'BENCH NAME (summary column)', 'e.g. EMVco (internal)  — automatic if empty'),
                  ('contact_name', 'CONTACT – NAME', 'e.g. Claude Colombard'),
                  ('contact_service', 'CONTACT – DEPARTMENT', 'e.g. IMT RF Dev'),
                  ('contact_phone', 'CONTACT – PHONE', 'e.g. 6542'),
                  ('contact_mail', 'CONTACT – E-MAIL', 'e.g. firstname.lastname@thalesgroup.com')]
        for i, (k, lab, ph) in enumerate(fields):
            e = QLineEdit(st.value('eval_' + k, ''))
            e.setPlaceholderText(ph)
            self.ev[k] = e
            r, col = divmod(i, 2)
            g.addWidget(label(lab, 'FieldLabel'), r * 2, col)
            g.addWidget(e, r * 2 + 1, col)
        cv.addLayout(g)
        # 3D view of the positions: drawn by Excel when installed, otherwise by the app
        has_xl = excel_view.excel_available()
        self.view_excel = Toggle(has_xl and st.value('eval_view3d', 'excel') == 'excel')
        self.view_excel.setEnabled(has_xl)
        cv.addLayout(toggle_row(
            self.view_excel, '3D position view made by Excel',
            'Uses the workbook "EMVCO view antenna extrem positions.xlsm": the points are colored by verdict, '
            'then the Excel chart is inserted in the PowerPoint (a few more seconds).' if has_xl else
            'Excel is not installed on this PC: the view will be drawn by the application.'))
        v.addWidget(c)

        # --- content of the correlation report (saved as 'part_<key>')
        c, cv = card('PowerPoint content', 'Choose the parts to generate.')
        self.parts_card = c
        self.parts = {}
        for key, title, desc in (
                ('compare', 'Part 1 – Sample comparison',
                 'The samples on the same charts: PASS/FAIL per test, CAB111 (R ratio, card, reference), '
                 'LMA CA131, FDT CA144 + summary table. Needs at least 2 samples.'),
                ('correlation', 'Part 2 – FIME / Keolabs correlation',
                 'For each sample, the two benches compared: identical verdicts, LMA deviations, FDT. '
                 'Needs the reports of both benches.')):
            t = Toggle(st.value('part_' + key, 'true') == 'true')
            t.toggled.connect(self.changed)
            self.parts[key] = t
            cv.addLayout(toggle_row(t, title, desc))
        v.addWidget(c)

        # --- output
        c, cv = card('Output file')
        cv.addWidget(label('POWERPOINT LOCATION', 'FieldLabel'))
        h = QHBoxLayout()
        self.out = QLineEdit(st.value('out', os.path.join(os.path.expanduser('~'), 'Desktop',
                                                          'Correlation_FIME_Keolabs.pptx')))
        h.addWidget(self.out, 1)
        b = button('Browse…', 'folder', C_ACCENT)
        b.clicked.connect(self.choose_out)
        h.addWidget(b)
        cv.addLayout(h)
        h = QHBoxLayout()
        h.setSpacing(10)
        self.open_after = Toggle(st.value('open_after', 'true') == 'true')
        h.addWidget(self.open_after)
        h.addWidget(label('Open the PowerPoint automatically when it is ready'))
        h.addStretch()
        cv.addLayout(h)
        v.addWidget(c)

        # --- criteria (information only: the real thresholds are in analysis.py / report.py)
        c, cv = card('Analysis criteria', 'Rules used for the comparison (for information).')
        crit = [
            ('check', '"Compared points" = (test × position) pairs present in the reports of both benches.'),
            ('info', 'CA151 (pre-verification) is excluded from the verdict comparison.'),
            ('chart', 'LMA deviation (CA131) = |Keolabs Vpp min − FIME Vpp min| / FIME, mean of the runs, per '
                      'position.  Alert above 10 %.'),
            ('chart', 'FDT (CA144): accepted range [%g ; +%g] /fc around the nominal FDT (n·128+84 / n·128+20).'
                      '  Alert if the deviation between benches is above 1 /fc.' % (FDT_LO, FDT_HI)),
            ('warn', 'Atypical LMA run: mean deviation > 10 % vs the median of the other runs '
                     '(often a card positioning problem).'),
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
        self.rtype = None
        self.set_type(st.value('report_type', 'correlation'))

    def set_type(self, k):
        """'correlation' or 'evaluation': select the card and show / hide the matching settings."""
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
        if self.title.text().strip() in DEFAULT_TITLES:
            self.title.setText(EVAL_TITLE if ev else CORR_TITLE)
        self.main.on_report_type(k)
        self.changed.emit()

    def eval_opts(self):
        """Texts of the evaluation report + title, subtitle, footer and view3d ('excel' / 'python')."""
        o = {k: e.text().strip() for k, e in self.ev.items()}
        o.update(title=self.title.text().strip(), subtitle=self.subtitle.text().strip(),
                 footer=self.footer.text().strip(), view3d='excel' if self.view_excel.isChecked() else 'python')
        return o

    def choose_out(self):
        p, _ = QFileDialog.getSaveFileName(self, 'Save the PowerPoint', self.out.text(), 'PowerPoint (*.pptx)')
        if p:
            self.out.setText(p if p.lower().endswith('.pptx') else p + '.pptx')

    def selected_parts(self):
        """Checked parts of the correlation report ('compare', 'correlation')."""
        return tuple(k for k, t in self.parts.items() if t.isChecked())

    def out_path(self):
        """Output path, with '.pptx' added if missing ('' if empty)."""
        p = self.out.text().strip()
        if p and not p.lower().endswith('.pptx'):
            p += '.pptx'
        return p


# =========================================================================== step 3: generate
def icon_line(gname, txt, kind=None, px=12, width=16, muted=True):
    """Row: small colored glyph + text. kind = 'ok' / 'warn' / 'danger' / 'idle' (glyph color)."""
    r = QHBoxLayout()
    r.setSpacing(8 if muted else 10)
    gi = glyph(gname, px, 'CheckIcon')
    gi.setProperty('kind', kind)
    gi.setFixedWidth(width)
    r.addWidget(gi)
    r.addWidget(label(txt, 'Muted' if muted else None, wrap=True), 1)
    return r


def clear_layout(lay):
    """Remove and delete everything in a layout (widgets and sub-layouts)."""
    while lay.count():
        it = lay.takeAt(0)
        if it.widget():
            it.widget().deleteLater()
        elif it.layout():
            clear_layout(it.layout())
            it.layout().deleteLater()


def cab_r0(reps):
    """CAB111 R at z = 0 of each run, only when the card measurement is valid (picc > 0)."""
    return [r.cab['000']['r'] for r in reps if r.cab.get('000', {}).get('r') is not None
            and r.cab['000'].get('picc', 0) > 0]


class ResultCard(QFrame):
    """Summary card of one sample after the generation: 3 metrics + notes. Three cases:
    Combination tests only / one bench only / both benches (correlation)."""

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
        combis = getattr(S, 'combis', [])
        no_emv = not (S.fime or S.keo)          # Combination tests only
        single = not (S.fime and S.keo)         # one bench only: no correlation
        if no_emv:
            worst = min(combis, key=lambda c: c.score) if combis else None
            ok = worst is not None and worst.passed
            status = 'Combination'
        elif single:
            reps = S.fime or S.keo
            agg = list(combined_verdicts(reps).values())
            n_pass, n_fail = agg.count('PASS'), agg.count('FAIL')
            vpp = [x for runs in S.lma_runs.values() for x in runs.values()]
            rr = cab_r0(reps)
            ok = not n_fail and not any(x > 1 for x in rr)
            status = '%s only' % ('FIME' if S.fime else 'Keolabs')
        else:
            ok = sample_status(S) == 'ok'
            status = 'Correlated' if ok else 'To check'
        h.addWidget(pill(status, 'ok' if ok else 'warn'), 0, Qt.AlignTop)
        v.addLayout(h)

        g = QGridLayout()
        g.setHorizontalSpacing(20)
        g.setVerticalSpacing(2)

        def metric(col, value, lab, warn):
            """Big colored value + label ('—' = no data)."""
            m = label(value, 'Metric')
            m.setProperty('kind', 'idle' if value == '—' else ('warn' if warn else 'ok'))
            g.addWidget(m, 0, col)
            g.addWidget(label(lab, 'MetricLabel', wrap=True), 1, col)

        pct = None
        if no_emv:
            nret = sum(len(c.retested) for c in combis)
            metric(0, '-' if worst is None else '%.1f %%' % worst.score, 'Combination score\n(worst condition)', not ok)
            metric(1, str(len(combis)), 'Conditions\ntested', False)
            metric(2, str(nret), 'Manual\nretests', nret > 0)
        elif single:
            metric(0, '%d/%d' % (n_pass, len(agg)) if agg else '—', 'PASS points\n%d FAIL' % n_fail, n_fail > 0)
            metric(1, '%.1f' % min(vpp) if vpp else '—', 'Lowest Vpp min\nmV (CA131)', False)
            metric(2, '%.2f' % (sum(rr) / len(rr)) if rr else '—', 'CAB111 mean R\n(z = 0)', any(x > 1 for x in rr))
        else:
            pct = 100.0 * S.n_same / S.n_common if S.n_common else None
            metric(0, '—' if pct is None else '%.0f %%' % pct, 'Identical\nverdicts', pct is not None and pct < 100)
            metric(1, '—' if S.lma_mean_rel is None else '%.1f %%' % S.lma_mean_rel, 'Mean LMA\ndeviation (CA131)',
                   S.lma_mean_rel is not None and S.lma_mean_rel > 10)
            metric(2, '—' if S.fdt_max_delta is None else '%.2f' % S.fdt_max_delta, 'FDT max Δ\n/fc (CA144)',
                   (S.fdt_max_delta is not None and S.fdt_max_delta > 1) or not S.fdt_all_ok)
        v.addLayout(g)
        if pct is not None:                     # bar of the identical verdicts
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

        notes = []                              # (glyph, text)
        if S.diffs:
            notes.append(('warn', '%d verdict difference(s) between benches' % len(S.diffs)))
        if not S.fdt_all_ok and not single:
            notes.append(('warn', 'Some FDT values are out of the accepted range'))
        for lab, dev, _ in S.lma_outliers:
            notes.append(('warn', 'Atypical LMA run: %s (%.0f %% deviation)' % (lab, dev)))
        runs = list(zip(S.fime_labels, S.fime)) + list(zip(S.keo_labels, S.keo))
        cab = [(lab, r.cab['000']['r']) for lab, r in runs if cab_r0([r])]
        if cab:
            notes.append(('warn' if any(x > 1 for _, x in cab) else 'check',
                          'CAB111 R (z=0): ' + ', '.join('%s %.2f' % c for c in cab)))
        n1 = len(S.only_fime) + len(S.only_keo)
        if n1 and not single:
            notes.append(('info', '%d point(s) tested on one bench only' % n1))
        if no_emv:
            notes.append(('info', 'No EMVCo report: only the Combination tests are analysed'))
            for c in combis:
                if not c.passed:
                    notes.append(('warn', 'Combination %s: %.1f %% (< 90 %%)' % (c.condition, c.score)))
                if c.sample_mismatch:
                    notes.append(('warn', 'Combination %s: the sheet refers to Sample %d'
                                  % (c.condition, c.sample_mismatch)))
        elif single:
            notes.append(('info', 'One bench only (%s): no correlation' % ('Keolabs' if not S.fime else 'FIME')))
        if not [n for n in notes if n[0] != 'check']:
            notes.append(('check', 'No anomaly found'))
        for gname, txt in notes:
            v.addLayout(icon_line(gname, txt, {'warn': 'warn', 'check': 'ok'}.get(gname, 'idle')))
        v.addStretch()


class GeneratePage(QWidget):
    """Step 3: check-list, progress, result cards and detailed log.
    start() -> progress() ... -> finish() (result cards) or fail() (error + log)."""

    def __init__(self, main):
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

        # --- check-list (filled by set_checks)
        c, cv = card('Checks before generating')
        self.checks_l = QVBoxLayout()
        self.checks_l.setSpacing(8)
        cv.addLayout(self.checks_l)
        v.addWidget(c)

        # --- progress
        self.prog_card, pv = card()
        h = QHBoxLayout()
        self.prog_ico = glyph('sync', 18, 'CheckIcon')
        self.prog_ico.setFixedWidth(24)
        h.addWidget(self.prog_ico)
        self.prog_title = label('Generating…', 'SectionTitle')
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

        # --- results
        self.res_w = QWidget()
        self.res_w.setObjectName('ScrollHost')
        rv = QVBoxLayout(self.res_w)
        rv.setContentsMargins(0, 6, 0, 0)
        rv.setSpacing(14)
        h = QHBoxLayout()
        h.addWidget(label('Results summary', 'SectionTitle'))
        h.addStretch()
        self.b_open = button('Open the PowerPoint', 'open', C_WHITE, 'Primary')
        self.b_open.clicked.connect(self.open_pptx)
        self.b_dir = button('Open the folder', 'folder_open', C_ACCENT)
        self.b_dir.clicked.connect(self.open_dir)
        h.addWidget(self.b_dir)
        h.addWidget(self.b_open)
        rv.addLayout(h)
        self.res_grid = QGridLayout()
        self.res_grid.setSpacing(18)
        rv.addLayout(self.res_grid)
        self.res_w.hide()
        v.addWidget(self.res_w)

        # --- log
        h = QHBoxLayout()
        self.b_log = button('Show the detailed log', 'list', C_NEUTRAL, 'Ghost')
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
        self.out_path = None

    def show_log(self, on):
        self.log.setVisible(on)
        self.b_log.setText('Hide the detailed log' if on else 'Show the detailed log')

    def set_checks(self, checks):
        """checks = [(kind 'ok' / 'warn' / 'danger', text)] from Main.checks()."""
        clear_layout(self.checks_l)
        for kind, txt in checks:
            self.checks_l.addLayout(icon_line({'ok': 'check', 'warn': 'warn', 'danger': 'error'}[kind], txt, kind,
                                              px=14, width=20, muted=False))

    def _status(self, title, step, gname, kind):
        self.prog_title.setText(title)
        self.prog_step.setText(step)
        self.prog_ico.setText(GLYPHS[gname])
        set_prop(self.prog_ico, 'kind', kind)

    def start(self):
        self.prog_card.show()
        self.res_w.hide()
        self._status('Generating…', 'Preparing…', 'sync', 'idle')
        self.bar.setValue(0)
        self.prog_pct.setText('0 %')
        self.log.clear()

    def progress(self, i, n, msg):
        """Step i of n."""
        self.bar.setRange(0, n)
        self.bar.setValue(i)
        self.prog_pct.setText('%d %%' % (100 * i // max(1, n)))
        self.prog_step.setText(msg)

    def finish(self, path, results):
        """Show the output path and one result card per sample (1 to 3 columns, 400 px per card)."""
        self.out_path = path
        self.bar.setValue(self.bar.maximum())
        self.prog_pct.setText('100 %')
        self._status('PowerPoint generated', path, 'check', 'ok')
        clear_layout(self.res_grid)
        cols = max(1, min(len(results), 3, (self.width() - 72 + 18) // (400 + 18)))
        for i, S in enumerate(results):
            self.res_grid.addWidget(ResultCard(S, i), i // cols, i % cols)
        for k in range(3):
            self.res_grid.setColumnStretch(k, 1 if k < cols else 0)
        self.res_w.show()

    def fail(self, msg):
        """msg = error + '\\n\\n' + traceback: the first part is shown, the log has everything."""
        self._status('The generation failed', msg.split('\n\n')[0], 'error', 'danger')
        self.show_log(True)

    def open_pptx(self):
        if self.out_path and os.path.isfile(self.out_path):
            os.startfile(self.out_path)

    def open_dir(self):
        if self.out_path:
            QDesktopServices.openUrl(QUrl.fromLocalFile(os.path.dirname(os.path.abspath(self.out_path))))


# =========================================================================== background generation
class Worker(QThread):
    """Reads the reports, analyses them and builds the PowerPoint in a thread (the window stays responsive).
    samples = [(name, desc, [paths], extra)]; cache = {(path, mtime): parsed report} shared between runs."""
    log = pyqtSignal(str)
    progress = pyqtSignal(int, int, str)       # (step, total, message)
    done = pyqtSignal(str, list)               # (pptx path, analysis results)
    failed = pyqtSignal(str)                   # error + '\n\n' + traceback

    def __init__(self, samples, out, opts, cache):
        super().__init__()
        self.samples, self.out, self.opts, self.cache = samples, out, opts, cache

    def run(self):
        try:
            evaluation = self.opts['report_type'] == 'evaluation'
            total = sum(len(s[2]) for s in self.samples) + len(self.samples) + 10    # 10 = PowerPoint steps (estimate)
            i = 0
            results, evals = [], []
            for name, desc, paths, extra in self.samples:
                reps, combis = [], []
                for p in paths:
                    self.progress.emit(i, total, 'Reading %s — %s' % (name, os.path.basename(p)))
                    key = (p, os.path.getmtime(p))             # a modified file is read again
                    if key not in self.cache:
                        self.log.emit('Reading  %s / %s' % (name, os.path.basename(p)))
                        self.cache[key] = parse_report(p)
                    r = self.cache[key]
                    i += 1
                    if r.bench == 'Combi':
                        self.log.emit('   → Combination %s: %d positions, score %.1f %%%s'
                                      % (r.condition, len(r.points), r.score or 0,
                                         ' (%d manual retest(s), 1st pass %.1f %%)'
                                         % (len(r.retested), r.first_score) if r.retested else ''))
                        if r.sample_mismatch:
                            self.log.emit('   ⚠ the Excel sheet "%s" refers to Sample %d: check the file'
                                          % (r.sheet, r.sample_mismatch))
                        combis.append(r)
                        continue
                    self.log.emit('   → %s: %d points, LMA %d positions, FDT %d run(s)'
                                  % (r.bench, len(r.verdicts), len(r.lma), len(r.fdt)))
                    if not r.verdicts:
                        self.log.emit('   ⚠ no verdict found in this file (unknown format?)')
                    reps.append(r)
                if not evaluation and not ({'FIME', 'Keolabs'} <= {r.bench for r in reps}):
                    self.log.emit('   ⚠ %s: a bench is missing, the comparison will be empty' % name)
                self.progress.emit(i, total, 'Analysing %s…' % name)
                S = analyse_sample(name, desc, reps)
                if evaluation:
                    evals.append(evaluate(name, desc, reps, extra, combis=combis))
                self.log.emit('%s: %d/%d identical verdicts, mean LMA dev. %s, FDT max Δ %s'
                              % (name, S.n_same, S.n_common,
                                 '-' if S.lma_mean_rel is None else '%.1f %%' % S.lma_mean_rel,
                                 '-' if S.fdt_max_delta is None else '%.2f /fc' % S.fdt_max_delta))
                S.combis = combis
                results.append(S)
                i += 1

            state = {'i': i}

            def step(msg):
                """Progress callback of the report builders (bar capped at total - 1)."""
                self.log.emit(msg)
                self.progress.emit(min(state['i'], total - 1), total, msg)
                state['i'] += 1

            if evaluation:
                build_eval_report(evals, self.out, self.opts['eval'], progress=step, results=results)
            else:
                build_report(results, self.out, title=self.opts['title'], subtitle=self.opts['subtitle'],
                             footer=self.opts['footer'], progress=step,
                             parts=self.opts['parts'])
            self.progress.emit(total, total, 'Done')
            self.done.emit(self.out, results)
        except Exception as e:  # noqa: BLE001
            self.failed.emit('%s\n\n%s' % (e, traceback.format_exc()))


# =========================================================================== main window
class Main(QMainWindow):
    """Sidebar (3 steps) | page title, pages, bottom bar. settings = QSettings (Windows registry),
    cache = parsed reports shared by the Workers, generated = a PowerPoint was made in this session."""

    def __init__(self):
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

        self.toast_w = Toast(central)
        self.p_samples.changed.connect(self.refresh)
        self.p_settings.changed.connect(self.refresh)
        for seq, fn in (('Ctrl+N', lambda: self.p_samples.add_sample()), ('Ctrl+I', self.p_samples.import_dialog),
                        ('Ctrl+Return', self.generate), ('Ctrl+Enter', self.generate),
                        ('Ctrl+1', lambda: self.go_page(0)), ('Ctrl+2', lambda: self.go_page(1)),
                        ('Ctrl+3', lambda: self.go_page(2)), ('F1', self.show_help)):
            QShortcut(QKeySequence(seq), self, activated=fn)

        self._restore_session()
        self.go_page(0)

    # ------------------------------------------------------------------ layout
    def _sidebar(self):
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
        tv.addWidget(label('Correlation', 'Brand'))
        tv.addWidget(label('FIME × Keolabs  ·  EMVCo', 'BrandSub'))
        h.addLayout(tv, 1)
        v.addLayout(h)
        v.addSpacing(34)
        v.addWidget(label('   STEPS', 'BrandSub'))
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
        b_help = QPushButton('  Help && shortcuts')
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
        """Summary, Back / Next, Generate."""
        bar = QFrame()
        bar.setObjectName('BottomBar')
        h = QHBoxLayout(bar)
        h.setContentsMargins(36, 12, 36, 12)
        h.setSpacing(10)
        self.sum_ico = glyph('info', 15, 'CheckIcon')
        h.addWidget(self.sum_ico)
        self.summary = label('', 'Summary')
        h.addWidget(self.summary, 1)
        self.b_back = button('Back', 'back', C_NEUTRAL, 'Ghost')
        self.b_back.clicked.connect(lambda: self.go_page(self.stack.currentIndex() - 1))
        self.b_next = button('Next', 'next', C_ACCENT)
        self.b_next.setLayoutDirection(Qt.RightToLeft)          # arrow icon on the right
        self.b_next.clicked.connect(lambda: self.go_page(self.stack.currentIndex() + 1))
        self.b_gen = button('Generate the PowerPoint', 'play', C_WHITE, 'Primary', 'Ctrl+Enter')
        self.b_gen.clicked.connect(self.generate)
        h.addWidget(self.b_back)
        h.addWidget(self.b_next)
        h.addWidget(self.b_gen)
        return bar

    # ------------------------------------------------------------------ navigation / state
    def go_page(self, i):
        """Show step i (0 = samples, 1 = settings, 2 = generate)."""
        i = max(0, min(len(PAGES) - 1, i))
        self.stack.setCurrentIndex(i)
        for k, n in enumerate(self.nav):
            n.setActive(k == i)
        self.page_title.setText(PAGES[i][0])
        self.page_sub.setText(PAGES[i][1])
        self.b_back.setVisible(i > 0)
        self.b_next.setVisible(i < len(PAGES) - 1)
        self.refresh()

    @staticmethod
    def mismatch_checks(cards):
        """Block the generation when a sample has no kind of report in common with the other samples
        (e.g. one sample with only Combination tests, the others with FIME / Keolabs reports)."""
        kinds = {}
        for c in cards:
            k = {b for b in ('FIME', 'Keolabs', 'Combi') if c.count(b)}
            if k:
                kinds[c.label_text()] = k
        res = []
        for name, k in kinds.items():
            others = set().union(*(v for n, v in kinds.items() if n != name))
            if others and not k & others:
                word = lambda s: ' + '.join('Combination' if b == 'Combi' else b for b in sorted(s))
                res.append(('danger', '%s has only %s reports, no kind in common with the other samples (%s): '
                                      'the samples cannot be compared.' % (name, word(k), word(others))))
        return res

    def checks(self):
        """Checks before generating: [(kind, text)], kind 'ok' / 'warn' / 'danger' ('danger' blocks)."""
        res = []
        cards = self.p_samples.cards
        if not any(c.paths for c in cards):
            res.append(('danger', 'No report loaded — add reports in "Samples & reports".'))
        ev = self.p_settings.rtype == 'evaluation'
        for c in cards:
            nf, nk = c.counts()
            st = c.state()
            name = c.label_text()
            if ev and st in ('combi', 'incomplete', 'ready'):
                nc = c.n_combi()
                ex = c.extra_values()
                miss = [lab for k, lab, _ in EXTRA_FIELDS if not ex.get(k)]
                files = ' + '.join(['%d %s report(s)' % (n, b) for b, n in (('FIME', nf), ('Keolabs', nk)) if n]
                                   + (['%d Combination test(s)' % nc] if nc else [])) or 'no EMVCo report'
                res.append(('ok', '%s: %s%s' % (name, files, '.' if not miss or nc else
                                                ' — values not filled in (optional): %s.' % ', '.join(miss))))
            elif st == 'combi':
                res.append(('warn', '%s: Combination tests only (%d) — only used by the "Project Evaluation" '
                                    'report (Settings).' % (name, c.n_combi())))
            elif st == 'empty':
                res.append(('warn', '%s: no report, this sample will be ignored.' % name))
            elif st == 'incomplete':
                res.append(('warn', '%s: %s only (%d run(s)) — included in the sample comparison, no FIME / '
                                    'Keolabs correlation.' % (name, 'FIME' if nf else 'Keolabs', nf or nk)))
            else:
                res.append(('ok', '%s: %d FIME run(s), %d Keolabs run(s).' % (name, nf, nk)))
        res += self.mismatch_checks(cards)
        parts = self.p_settings.selected_parts()
        n_files = sum(1 for c in cards if c.paths)
        if ev:
            res.append(('ok', 'EMVCo product evaluation report: summary, conclusion, 3D position views, FDT, LMA '
                              '(%d sample%s).' % (n_files, 's' * (n_files > 1))))
        elif not parts:
            res.append(('danger', 'No part selected in "PowerPoint content" (Settings).'))
        elif parts == ('compare',) and n_files < 2:
            res.append(('danger', 'The sample comparison needs at least 2 samples with reports.'))
        elif 'compare' in parts and n_files < 2:
            res.append(('warn', 'Only one sample: the "Sample comparison" part will be skipped.'))
        elif 'compare' in parts:
            res.append(('ok', '%d samples compared on the same charts (PASS/FAIL, CAB111, LMA, FDT).' % n_files))
        out = self.p_settings.out_path()
        if not out:
            res.append(('danger', 'No output file set (see "Settings").'))
        else:
            locked = False
            if os.path.exists(out):
                try:
                    open(out, 'a').close()          # fails if the file is open in PowerPoint
                except OSError:
                    locked = True
            if locked:
                res.append(('danger', 'The output file is open in PowerPoint, close it: ' + out))
            else:
                res.append(('ok', 'Output: ' + out + ('  (will be replaced)' if os.path.exists(out) else '')))
        return res

    def refresh(self):
        """Update the sidebar status lines, the check-list (step 3 only) and the bottom summary."""
        cards = self.p_samples.cards
        n = len(cards)
        nr = sum(len(c.paths) for c in cards)
        ev = self.p_settings.rtype == 'evaluation'
        ready = sum(1 for c in cards if c.state() == 'ready' or (ev and c.state() in ('incomplete', 'combi')))
        with_files = sum(1 for c in cards if c.paths)
        self.nav[0].sub.setText('%d sample%s · %d report%s' % (n, 's' * (n > 1), nr, 's' * (nr > 1)))
        self.nav[0].setDone(nr > 0)
        self.nav[1].sub.setText(REPORT_TYPES[self.p_settings.rtype][0])
        self.nav[1].setDone(bool(self.p_settings.out_path()))
        busy = self.worker is not None and self.worker.isRunning()
        ch = None
        if self.stack.currentIndex() == 2 and not busy:
            ch = self.checks()
            self.p_gen.set_checks(ch)
        if busy:
            self.nav[2].sub.setText('Running…')
        elif self.generated:
            self.nav[2].sub.setText('Done')
        else:
            self.nav[2].sub.setText('Ready' if ready else 'Waiting for reports')
        self.nav[2].setDone(self.generated)

        if not nr:
            kind, txt = 'idle', 'Start by adding reports or importing a campaign folder.'
        elif ready < with_files and not ev:
            kind, txt = 'warn', ('%d sample(s) on one bench only: no FIME / Keolabs correlation for them'
                                 % (with_files - ready))
        else:
            kind, txt = 'ok', '%d sample%s ready  ·  %d report%s' % (ready, 's' * (ready > 1), nr, 's' * (nr > 1))
        if ch and any(k == 'danger' for k, _ in ch):
            kind, txt = 'danger', next(t for k, t in ch if k == 'danger')
        self.summary.setText(txt)
        self.sum_ico.setText(GLYPHS[{'ok': 'check', 'warn': 'warn', 'danger': 'error'}.get(kind, 'info')])
        set_prop(self.sum_ico, 'kind', kind)
        self.b_gen.setEnabled(not busy)

    def report_type(self):
        """'correlation' or 'evaluation' (from QSettings while the settings page is not built yet)."""
        p = getattr(self, 'p_settings', None)
        return p.rtype if p is not None and p.rtype else self.settings.value('report_type', 'correlation')

    def on_report_type(self, k):
        """Report type changed: show / hide the typed values of the cards and refresh their status."""
        for c in getattr(getattr(self, 'p_samples', None), 'cards', []):
            c.extra_w.setVisible(k == 'evaluation')
            c.refresh()
        if hasattr(self, 'p_gen'):
            self.refresh()

    def toast(self, msg, kind='info'):
        self.toast_w.show_msg(msg, kind)

    def last_dir(self):
        return self.settings.value('last_dir', os.path.expanduser('~'))

    def set_last_dir(self, d):
        self.settings.setValue('last_dir', d)

    # ------------------------------------------------------------------ theme / help
    def _theme_btn_text(self):
        dark = T.get('dark', False)
        self.b_theme.setText('  Light theme' if dark else '  Dark theme')
        self.b_theme.setIcon(icon('sun' if dark else 'moon', C_WHITE))

    def toggle_theme(self):
        """Switch light / dark, re-apply the style sheet and the shadow colors."""
        from PyQt5.QtGui import QColor
        set_theme(not T.get('dark', False))
        self.settings.setValue('dark', 'true' if T['dark'] else 'false')
        QApplication.instance().setStyleSheet(stylesheet())
        for eff in self.findChildren(QGraphicsDropShadowEffect):
            eff.setColor(QColor(10, 14, 50, T['shadow']))
        self._theme_btn_text()
        self.update()

    def show_help(self):
        QMessageBox.information(self, 'Help – ' + APP_NAME, """
<h3>How does it work?</h3>
<ol>
<li><b>Samples &amp; reports</b>: drop a campaign folder on the "Smart import" banner
    (sorted automatically by Sample1, Sample2…) or drag the reports on each card.
    FIME = Word <i>.docx</i>, Keolabs = <i>.pdf</i>, one file per run.</li>
<li><b>Settings</b>: title, subtitle, footer, output file.</li>
<li><b>Generate</b>: check the list, then click "Generate the PowerPoint".
    A summary per sample is shown at the end.</li>
</ol>
<h3>Shortcuts</h3>
<table cellspacing="4">
<tr><td><b>Ctrl+N</b></td><td>Add a sample</td></tr>
<tr><td><b>Ctrl+I</b></td><td>Import a campaign folder</td></tr>
<tr><td><b>Ctrl+Enter</b></td><td>Generate the PowerPoint</td></tr>
<tr><td><b>Ctrl+1 / 2 / 3</b></td><td>Go to step 1, 2 or 3</td></tr>
</table>
<p>Your session (samples and reports) is restored automatically next time.</p>
""")

    # ------------------------------------------------------------------ session
    def _restore_session(self):
        """Reload the last session (JSON list of {name, desc, paths, extra}); 3 empty samples otherwise.
        Reports whose file no longer exists are skipped."""
        try:
            data = json.loads(self.settings.value('session', '[]') or '[]')
        except ValueError:
            data = []
        data = [d for d in data if isinstance(d, dict)]
        for d in data:
            self.p_samples.add_sample(d.get('name'), d.get('desc', ''),
                                      [p for p in d.get('paths', []) if os.path.isfile(p)], quiet=True,
                                      extra=d.get('extra'))
        if not data:
            for _ in range(3):
                self.p_samples.add_sample(quiet=True)

    def _save(self):
        """Save the settings and the session in QSettings."""
        s, p = self.settings, self.p_settings
        for k, w in (('title', p.title), ('subtitle', p.subtitle), ('footer', p.footer), ('out', p.out)):
            s.setValue(k, w.text())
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
        if self.worker is not None and self.worker.isRunning():
            if QMessageBox.question(self, APP_NAME, 'A generation is running. Quit anyway?',
                                    QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
                e.ignore()
                return
        self._save()
        super().closeEvent(e)

    # ------------------------------------------------------------------ generation
    def generate(self):
        """Checks, save, then start the Worker with the samples that have reports."""
        if self.worker is not None and self.worker.isRunning():
            return
        self.go_page(2)
        ch = self.checks()
        self.p_gen.set_checks(ch)
        if any(k == 'danger' for k, _ in ch):
            self.toast(next(t for k, t in ch if k == 'danger'), 'danger')
            return
        samples = [(c.label_text(), c.desc.text().strip(), list(c.paths), c.extra_values())
                   for c in self.p_samples.cards if c.paths]
        out = self.p_settings.out_path()
        os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
        self._save()
        p = self.p_settings
        opts = {'title': p.title.text().strip() or CORR_TITLE, 'subtitle': p.subtitle.text().strip(),
                'footer': p.footer.text().strip(), 'parts': p.selected_parts(),
                'report_type': p.rtype, 'eval': p.eval_opts()}
        self.generated = False
        self.p_gen.start()
        self.b_gen.setText('Generating…')
        self.worker = Worker(samples, out, opts, self.cache)
        self.worker.log.connect(self.p_gen.log.appendPlainText)
        self.worker.progress.connect(self.p_gen.progress)
        self.worker.done.connect(self.on_done)
        self.worker.failed.connect(self.on_fail)
        self.worker.finished.connect(self.refresh)
        self.worker.start()
        self.refresh()

    def on_done(self, path, results):
        self.b_gen.setText('Generate the PowerPoint')
        self.generated = True
        self.p_gen.log.appendPlainText('✔ PowerPoint generated: ' + path)
        self.p_gen.finish(path, results)
        self.toast('PowerPoint generated: ' + os.path.basename(path), 'ok')
        if self.p_settings.open_after.isChecked():
            try:
                os.startfile(path)
            except (OSError, AttributeError):      # AttributeError: not on Windows
                pass

    def on_fail(self, msg):
        self.b_gen.setText('Generate the PowerPoint')
        self.p_gen.log.appendPlainText('✖ ERROR: ' + msg)
        self.p_gen.fail(msg)
        self.toast('Error during the generation', 'danger')
        QMessageBox.critical(self, APP_NAME, 'Error during the generation:\n\n' + msg.split('\n\n')[0])


def main():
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
