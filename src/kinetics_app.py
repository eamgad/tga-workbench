"""
TGA Workbench: a Windows desktop app for thermal-kinetics analysis.

Two analyses, taken from the two Excel workbooks:

  Single heating rate   Coats-Redfern, Wanjun et al, Madhusudanan-Krishnan-Ninan
                        and Tang et al integral methods screened over 20
                        reaction models, plus the thermodynamic parameters.

  Multi heating rate    Kissinger-Akahira-Sunose, Flynn-Wall-Ozawa, Friedman and
                        the iterative isoconversional procedure over a grid of
                        conversions and heating rates.

Run with:  python kinetics_app.py
"""

from __future__ import annotations

import csv
import hashlib
import math
import os
import subprocess
import sys

import matplotlib

matplotlib.use("QtAgg")

from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg
from matplotlib.figure import Figure
from PySide6.QtCore import Qt, QTimer, QUrl
from PySide6.QtGui import (QColor, QFont, QImage, QKeySequence, QPainter, QPen,
                           QTextDocument)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QCheckBox,
    QComboBox,
    QSplitter,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QScrollArea,
    QSizePolicy,
    QStackedWidget,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from PySide6.QtPrintSupport import QPrintDialog, QPrinter

from kinetics import core
from kinetics.default_sheet import DEFAULT_BETAS, DEFAULT_NAME, DEFAULT_ROWS
from kinetics.workbooks import SourceFileError, read_source_file
from kinetics_about import AboutDialog
from kinetics_about import APP_VERSION
from presentation import DECK_NAME as DECK_FILE
from presentation import open_presentation
from presentation import staged_path as staged_deck_path

APP_TITLE = "TGA Workbench"

SHORT_NAME = {
    "Coats and Redfern": "Coats-Redfern",
    "Wanjun et al": "Wanjun",
    "Madhusudanan-Krishnan-Ninan": "MKN",
    "Tang et al": "Tang",
}

EXAMPLE_T_C = [157.7, 162.5, 166.0, 169.3, 172.6, 175.6, 178.8, 182.7]
EXAMPLE_ALPHA = [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8]
EXAMPLE_BETA = 10.0
EXAMPLE_TP = 450.0

EXAMPLE_ALPHAS = [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9]
EXAMPLE_BETAS = [5.0, 10.0, 15.0, 20.0]
EXAMPLE_TEMPS = [
    [523.1, 528.1, 538.1, 543.1, 548.1, 553.1, 558.1, 568.1, 573.1],
    [533.1, 538.1, 548.1, 553.1, 558.1, 563.1, 568.1, 578.1, 583.1],
    [538.1, 543.1, 553.1, 558.1, 563.1, 568.1, 573.1, 583.1, 588.1],
    [543.1, 548.1, 558.1, 563.1, 568.1, 573.1, 578.1, 588.1, 593.1],
]

# d(alpha)/dt at the same grid, derived from the example temperatures the way the
# multi heating rate page derives it when no measured rates are supplied.
EXAMPLE_DADT = core.derive_dadt(EXAMPLE_ALPHAS, EXAMPLE_BETAS, EXAMPLE_TEMPS)["dadt"]

STYLE = """
/* the window ground is plain white: no tinted layout colour behind the panels */
QMainWindow { background: #ffffff; }
/* a page is plain white: no tinted wash behind the tables or the charts */
QWidget#page {
    background: #ffffff;
}
QFrame#topbar {
    /* the header band takes the colour of the selected tab, so the window
       reads as one family rather than a pale ground with one strong button */
    background: #c9cfda;
    border: none; border-bottom: 1px solid #aeb5c2;
}
QLabel#brand { color: #1b1d23; font-size: 21px; font-weight: 700; }
QLabel#brandsub { color: #3b4157; font-size: 13px; }
QPushButton#aboutbtn {
    background: #ffffff; color: #26293a;
    border: 1px solid #c3c8d2;
    border-radius: 10px; padding: 8px 20px; font-size: 15px; font-weight: 600;
}
QPushButton#aboutbtn:hover { background: #f4f5f8; border-color: #aab0bd; }
QLabel { color: #1b1d23; font-size: 14px; }
QLabel#h1 { font-size: 25px; font-weight: 700; }
QLabel#h2 { font-size: 16px; font-weight: 700; }
QLabel#cardtitle { font-size: 23px; font-weight: 600; }
QLabel#cardsub { font-size: 14px; color: #4b5162; }
QLabel#muted { font-size: 13px; color: #5b6172; }
QLabel#value { font-size: 15px; font-weight: 600; }
QFrame#card {
    background: qlineargradient(x1:0, y1:0, x2:0.85, y2:1,
        stop:0 #ffffff, stop:1 #e9e2ff);
    border: 1px solid #cfc7f0; border-radius: 16px;
}
QFrame#panel { background: #ffffff; border: 1px solid #e0e2f0; border-radius: 12px; }
QFrame#softpanel {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #eef2ff, stop:1 #fdf2f8);
    border: 1px solid #dcd6f3; border-radius: 12px;
}
QPushButton#start {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4f46e5, stop:1 #db2777);
    color: #ffffff; border: none; border-radius: 10px;
    padding: 12px 22px; font-size: 15px; font-weight: 700; letter-spacing: 1px;
}
QPushButton#start:hover {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4338ca, stop:1 #be185d);
}
QPushButton {
    background: #eceef9; color: #26293a; border: 1px solid #d9dcea;
    border-radius: 9px; padding: 7px 14px; font-size: 14px;
}
QPushButton:hover { background: #e2e4f4; }
QPushButton:disabled { color: #9aa0b0; background: #f1f2f8; border-color: #e6e8f2; }
QPushButton#accent {
    /* the primary action, in the selected tab's colour: it stays first among
       the buttons by its border and weight, not by a strong colour */
    background: #c9cfda; color: #1b1d23;
    border: 2px solid #8d95a6; border-radius: 9px;
    padding: 7px 16px; font-weight: 700; font-size: 14px;
}
QPushButton#accent:hover { background: #bfc6d3; border-color: #7c8598; }
QPushButton#accent:pressed { background: #b3bac9; border-color: #6f7889; }
QLineEdit {
    background: #ffffff; border: 1px solid #d9dcea; border-radius: 8px;
    padding: 6px 8px; font-size: 15px; color: #1b1d23;
}
QComboBox {
    background: #ffffff; border: 1px solid #d9dcea; border-radius: 8px;
    padding: 5px 8px; font-size: 14px; color: #1b1d23;
}
QTableWidget {
    background: #ffffff; border: 1px solid #e2e5ef; border-radius: 9px;
    gridline-color: #eef0f6; font-size: 14px;
}
QHeaderView::section {
    background: #f2f3f9; color: #3b4157; border: none; padding: 5px;
    font-size: 13px; font-weight: 700;
}
QTabWidget::pane { border: 1px solid #e2e5ef; border-radius: 11px; background: #ffffff; }
QTabBar::tab {
    background: #eef0f7; color: #3b4157; padding: 8px 15px; margin-right: 5px;
    border-radius: 9px; font-size: 14px;
}
QTabBar::tab:selected {
    background: #c9cfda; color: #1b1d23;
    border: 1px solid #aeb5c2;
}
QScrollBar:vertical { background: #f2f3f9; width: 12px; margin: 0; }
QScrollBar::handle:vertical { background: #c9cde0; border-radius: 6px; min-height: 26px; }
QScrollBar:horizontal { background: #f2f3f9; height: 12px; margin: 0; }
QScrollBar::handle:horizontal { background: #c9cde0; border-radius: 6px; min-width: 26px; }
"""


# --------------------------------------------------------------------------
# painted icons, so the app needs no image files
# --------------------------------------------------------------------------

class ChipIcon(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(46, 46)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        pen = QPen(QColor("#1b1d23"))
        pen.setWidth(2)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        p.drawRoundedRect(10, 10, 26, 26, 5, 5)
        p.drawRoundedRect(18, 18, 10, 10, 2, 2)
        for i in range(3):
            off = 14 + i * 9
            p.drawLine(off, 3, off, 10)
            p.drawLine(off, 36, off, 43)
            p.drawLine(3, off, 10, off)
            p.drawLine(36, off, 43, off)


class RadialIcon(QWidget):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setFixedSize(46, 46)

    def paintEvent(self, event):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        pen = QPen(QColor("#1b1d23"))
        pen.setWidth(2)
        p.setPen(pen)
        p.setBrush(Qt.NoBrush)
        for start in (0, 120, 240):
            p.drawArc(5, 5, 36, 36, start * 16, 70 * 16)
        p.drawEllipse(19, 19, 8, 8)


# --------------------------------------------------------------------------
# a table that accepts a pasted block of numbers, as copied from Excel
# --------------------------------------------------------------------------

class PasteTable(QTableWidget):
    def keyPressEvent(self, event):
        if event.matches(QKeySequence.Paste):
            self.paste_from_clipboard()
            return
        super().keyPressEvent(event)

    def paste_from_clipboard(self):
        text = QApplication.clipboard().text()
        if not text.strip():
            return
        lines = text.replace("\r", "").split("\n")
        while lines and not lines[-1].strip():
            lines.pop()
        blocks = []
        for line in lines:
            if "\t" in line:
                parts = line.split("\t")
            elif ";" in line:
                parts = line.split(";")
            elif " " in line.strip():
                parts = line.split()
            else:
                parts = [line]
            blocks.append([p.strip() for p in parts])
        start_row = max(self.currentRow(), 0)
        start_col = max(self.currentColumn(), 0)
        n_rows = len(blocks)
        while self.rowCount() < start_row + n_rows:
            self.insertRow(self.rowCount())
        for i, parts in enumerate(blocks):
            for j, value in enumerate(parts):
                col = start_col + j
                if col >= self.columnCount():
                    break
                if value == "":
                    continue
                self.setItem(start_row + i, col, QTableWidgetItem(value))


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------

def fmt(value, digits=3):
    if value is None:
        return "-"
    if isinstance(value, float) and value != value:
        return "-"
    if isinstance(value, float) and value != 0 and (abs(value) >= 1e5 or abs(value) < 1e-2):
        return f"{value:.4e}"
    return f"{value:.{digits}f}"


def make_table(headers, rows, widths=None, highlight_row=None, font_px=13, left_cols=(0,),
               row_px=26):
    table = QTableWidget(len(rows), len(headers))
    table.setHorizontalHeaderLabels(headers)
    table.verticalHeader().setVisible(False)
    table.verticalHeader().setDefaultSectionSize(row_px)
    table.verticalHeader().setSectionResizeMode(QHeaderView.Fixed)
    table.setEditTriggers(QAbstractItemView.NoEditTriggers)
    table.setSelectionBehavior(QAbstractItemView.SelectRows)
    table.setSelectionMode(QAbstractItemView.SingleSelection)
    table.setWordWrap(False)
    table.setMinimumHeight(90)
    table.setStyleSheet(f"QTableWidget {{ font-size: {font_px}px; }}")
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            item = QTableWidgetItem(str(value))
            if c in left_cols:
                item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            else:
                item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
            table.setItem(r, c, item)
    header = table.horizontalHeader()
    header.setSectionResizeMode(QHeaderView.Stretch)
    header.setDefaultAlignment(Qt.AlignRight | Qt.AlignVCenter)
    for c in left_cols:
        item = table.horizontalHeaderItem(c)
        if item is not None:
            item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
    if widths:
        for i, w in enumerate(widths):
            header.setSectionResizeMode(i, QHeaderView.Interactive)
            table.setColumnWidth(i, w)
    if highlight_row is not None and highlight_row < len(rows):
        for c in range(len(headers)):
            item = table.item(highlight_row, c)
            if item:
                item.setBackground(QColor("#eef1ff"))
                font = item.font()
                font.setBold(True)
                item.setFont(font)
    return table


def plot_canvas(min_width=300, min_height=210):
    fig = Figure(figsize=(5.2, 3.4), dpi=100, facecolor="#ffffff")
    canvas = FigureCanvasQTAgg(fig)
    canvas.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
    canvas.setMinimumSize(min_width, min_height)
    canvas.mpl_connect("resize_event", _retighten)
    return fig, canvas


def _retighten(event=None):
    """Re-fit the axes after the canvas is resized, never raising on a tiny canvas."""
    fig = event.canvas.figure
    try:
        for ax in fig.axes:
            fit_drawing(fig, ax, pad=0.9)
    except Exception:      # noqa: BLE001  a squeezed canvas just keeps its old layout
        try:
            fig.tight_layout(pad=0.9)
        except Exception:  # noqa: BLE001
            pass


class CornerGrip(QWidget):
    """The square where the two dividers meet: dragging it moves both at once."""

    def __init__(self, parent, callback, horizontal_only=False):
        super().__init__(parent)
        self.setFixedSize(15, 15)
        if horizontal_only:
            self.setCursor(Qt.SplitHCursor)
            self.setToolTip("Drag to change the table and chart widths")
        else:
            self.setCursor(Qt.SizeFDiagCursor)
            self.setToolTip("Drag to move both dividers at once")
        self.setAttribute(Qt.WA_StyledBackground, True)   # a plain QWidget needs this to paint the stylesheet
        self.setStyleSheet("background: #cdd2e8; border: 1px solid #98a0c0; "
                           "border-radius: 3px;")
        self._callback = callback
        self._last = None

    def mousePressEvent(self, event):
        self._last = event.globalPosition().toPoint()
        event.accept()

    def mouseMoveEvent(self, event):
        if self._last is None:
            return
        point = event.globalPosition().toPoint()
        self._callback(point.x() - self._last.x(), point.y() - self._last.y())
        self._last = point
        event.accept()

    def mouseReleaseEvent(self, event):
        self._last = None
        event.accept()


class TwoAxisPane(QWidget):
    """A table beside a chart, with a strip underneath, and a grip at the corner.

    Two dividers: one between the table and the chart (width), one between that
    top row and the strip below it (height, which shortens the table and the
    chart together).  Each side has a floor.  The grip where they meet moves
    both at once, so one diagonal drag can make the table narrow and tall and
    the chart wide and short.  Both splits are stored as fractions in the
    page's session store, so they survive a recalculation.
    """

    def __init__(self, top, chart, bottom, store, key, h_ratio=0.5, v_ratio=0.8,
                 min_left=340, min_right=280, min_bottom=60, parent=None):
        super().__init__(parent)
        self._store = store
        self._key_h = key + "_h"
        self._key_v = key + "_v"
        self._default_h = h_ratio
        self._default_v = v_ratio
        self._min_left, self._min_right = min_left, min_right
        self._min_bottom = min_bottom

        self._hint_only = bottom is None
        if bottom is None:
            bottom = QLabel("Drag the divider between the table and the chart to change "
                            "their widths, or the square on the divider to do the same "
                            "with one gesture.")
            bottom.setObjectName("muted")
            bottom.setWordWrap(True)
            bottom.setMargin(8)
            bottom.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        self.bottom_widget = bottom

        self.hsplit = QSplitter(Qt.Horizontal)
        self.hsplit.setChildrenCollapsible(False)
        self.hsplit.setHandleWidth(8)
        self.hsplit.addWidget(top)
        self.hsplit.addWidget(chart)
        top.setMinimumWidth(min_left)
        chart.setMinimumWidth(min_right)
        self.hsplit.setStretchFactor(0, 1)
        self.hsplit.setStretchFactor(1, 1)

        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)

        if self._hint_only:
            # Nothing below the table and chart shares the height with them, so a
            # second divider could only open an empty band: the two of them fill
            # the whole card and the hint sits under them at its own height.
            self.vsplit = None
            lay.addWidget(self.hsplit, 1)
            lay.addWidget(bottom, 0)
        else:
            self.vsplit = QSplitter(Qt.Vertical)
            self.vsplit.setChildrenCollapsible(False)
            self.vsplit.setHandleWidth(8)
            self.vsplit.addWidget(self.hsplit)
            self.vsplit.addWidget(bottom)
            bottom.setMinimumHeight(min_bottom)
            self.vsplit.setStretchFactor(0, 1)
            self.vsplit.setStretchFactor(1, 0)
            self.vsplit.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
            lay.addWidget(self.vsplit)

        self.grip = CornerGrip(self, self._drag, horizontal_only=self._hint_only)
        self.hsplit.setSizes([int(h_ratio * 10000), int((1 - h_ratio) * 10000)])
        if self.vsplit is not None:
            self.vsplit.setSizes([int(v_ratio * 10000), int((1 - v_ratio) * 10000)])
            self.vsplit.splitterMoved.connect(lambda *a: self._remember())
        self.hsplit.splitterMoved.connect(lambda *a: self._remember())
        QTimer.singleShot(0, self._restore)

    # -- geometry
    def _place(self):
        try:
            x = self.hsplit.sizes()[0] + self.hsplit.handleWidth() // 2
            if self.vsplit is not None:
                y = self.vsplit.sizes()[0] + self.vsplit.handleWidth() // 2
            else:
                y = self.hsplit.height() - 1
            self.grip.move(x - self.grip.width() // 2, y - self.grip.height() // 2)
            self.grip.raise_()
        except RuntimeError:
            # a result page that has been replaced: its widgets are gone and
            # there is nothing left to place
            return

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._place()

    def showEvent(self, event):
        super().showEvent(event)
        QTimer.singleShot(0, self._place)

    # -- the split, remembered
    def _remember(self):
        hs = self.hsplit.sizes()
        if sum(hs) > 0:
            self._store[self._key_h] = [x / sum(hs) for x in hs]
        if self.vsplit is not None:
            vs = self.vsplit.sizes()
            if sum(vs) > 0:
                self._store[self._key_v] = [x / sum(vs) for x in vs]
        self._place()

    def _restore(self):
        pairs = [(self.hsplit, self._key_h, self._default_h)]
        if self.vsplit is not None:
            pairs.append((self.vsplit, self._key_v, self._default_v))
        for split, key, default in pairs:
            total = sum(split.sizes())
            if total <= 0:
                continue
            ratio = self._store.get(key) or [default, 1.0 - default]
            split.setSizes([max(1, int(round(total * r))) for r in ratio])
        self._place()

    # -- the grip
    def _drag(self, dx, dy):
        if dx:
            sizes = self.hsplit.sizes()
            total = sum(sizes)
            first = min(max(sizes[0] + dx, self._min_left), total - self._min_right)
            if first > 0:
                self.hsplit.setSizes([first, total - first])
        if dy and self.vsplit is not None:
            sizes = self.vsplit.sizes()
            total = sum(sizes)
            first = min(max(sizes[0] + dy, 200), total - self._min_bottom)
            if first > 0:
                self.vsplit.setSizes([first, total - first])
        self._remember()


def make_splitter(orientation, first, second, store, key, default, min_first, min_second):
    """A draggable divider between two panes, its split remembered for the session.

    The split is stored as a fraction of the width (or height) so it survives a
    rebuild of the tab and a change of window size.
    """
    sp = QSplitter(orientation)
    sp.setChildrenCollapsible(False)
    sp.setHandleWidth(8)
    sp.addWidget(first)
    sp.addWidget(second)
    if orientation == Qt.Horizontal:
        first.setMinimumWidth(min_first)
        second.setMinimumWidth(min_second)
    else:
        first.setMinimumHeight(min_first)
        second.setMinimumHeight(min_second)
    sp.setStretchFactor(0, 1)
    sp.setStretchFactor(1, 1)
    sp.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
    sp.setSizes([int(x * 10000) for x in default])

    def _remember(_pos=None, _idx=None, s=sp, k=key):
        sizes = s.sizes()
        total = sum(sizes) or 1
        store[k] = [x / total for x in sizes]

    def _restore(s=sp, k=key):
        ratio = store.get(k)
        if not ratio:
            return
        total = sum(s.sizes())
        if total <= 0:
            return
        s.setSizes([max(1, int(round(total * r))) for r in ratio])

    sp.splitterMoved.connect(_remember)
    QTimer.singleShot(0, _restore)
    return sp


def card_frame():
    frame = QFrame()
    frame.setObjectName("card")
    return frame


def fit_drawing(fig, ax, pad=0.9):
    """Lay the figure out, shrinking the text until nothing spills outside it.

    At 980x640 a chart can be as narrow as 260 px, where the title, the axis
    titles and the tick labels together are wider than the figure; matplotlib
    then declines to apply the layout and the decorations run off the edge.
    Each pass shrinks the text a little and re-lays out, until the tight
    bounding box of the whole figure sits inside the figure.
    """
    w, h = fig.get_size_inches()
    try:
        renderer = fig.canvas.get_renderer()
    except Exception:                                   # noqa: BLE001
        renderer = None
    if renderer is None:
        try:
            fig.canvas.draw()
            renderer = fig.canvas.get_renderer()
        except Exception:                               # noqa: BLE001
            renderer = None
    import warnings
    for step in range(9):
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            fig.tight_layout(pad=pad)
        if renderer is None:
            return
        bb = fig.get_tightbbox(renderer)
        if bb.x0 > -0.01 and bb.y0 > -0.01 and bb.x1 < w + 0.01 and bb.y1 < h + 0.01:
            return
        shrink = 0.5 if step < 4 else 0.35
        for artist in (ax.title, ax.xaxis.label, ax.yaxis.label):
            size = artist.get_fontsize()
            if size - shrink >= 4.0:
                artist.set_fontsize(size - shrink)
        for tick in ax.get_xticklabels() + ax.get_yticklabels():
            size = tick.get_fontsize()
            if size - shrink >= 4.0:
                tick.set_fontsize(size - shrink)


def plain_ground(fig, ax):
    """A chart on plain white: no tinted layout colour behind or inside it."""
    fig.patch.set_facecolor("#ffffff")
    fig.patch.set_alpha(1.0)
    ax.set_facecolor("#ffffff")
    ax.patch.set_alpha(1.0)


class DraggableLegend:
    """A legend he can pick up and drop anywhere on the chart.

    Where it lands is kept in the page's position dict under its key, so the same
    chart drawn again (a re-run, another model, a save or a print) puts the legend
    back where he left it instead of in the default corner.
    """

    def __init__(self, legend, fig, key, store, registry):
        self.legend = legend
        self.fig = fig
        self.key = key
        self.store = store
        self.registry = registry
        owner = legend.axes if legend.axes is not None else fig
        self.transform = owner.transAxes if hasattr(owner, "transAxes") else fig.transFigure
        self.canvas = fig.canvas
        self._offset = None
        self._cids = [self.canvas.mpl_connect(name, getattr(self, name))
                      for name in ("button_press_event", "motion_notify_event",
                                   "button_release_event")]

    def disconnect(self):
        for cid in self._cids:
            try:
                self.canvas.mpl_disconnect(cid)
            except Exception:      # noqa: BLE001
                pass
        self._cids = []

    def _lower_left(self):
        bbox = self.legend.get_window_extent()
        inv = self.transform.inverted()
        return inv.transform((bbox.x0, bbox.y0))

    def button_press_event(self, event):
        if getattr(event, "button", None) != 1 or event.x is None:
            return
        bbox = self.legend.get_window_extent()
        if not (bbox.x0 <= event.x <= bbox.x1 and bbox.y0 <= event.y <= bbox.y1):
            return
        inv = self.transform.inverted()
        lx, ly = inv.transform((bbox.x0, bbox.y0))
        px, py = inv.transform((event.x, event.y))
        self._offset = (px - lx, py - ly)

    def motion_notify_event(self, event):
        if self._offset is None or event.x is None:
            return
        inv = self.transform.inverted()
        px, py = inv.transform((event.x, event.y))
        self._place(px - self._offset[0], py - self._offset[1])
        self.canvas.draw_idle()

    def button_release_event(self, event):
        if self._offset is None:
            return
        self._offset = None
        self.store[self.key] = self._lower_left()
        self.canvas.draw_idle()

    def _place(self, x0, y0):
        try:
            self.legend.set_loc("lower left")
        except AttributeError:          # very old matplotlib
            self.legend._loc = 3
        self.legend.set_bbox_to_anchor((x0, y0), transform=self.transform)


def place_legend(owner, fig, key, store, registry, handles=None, labels=None,
                 fontsize=9.0, default_loc="best", **kw):
    """A framed legend that can be dragged, put back where it was left."""
    common = dict(fontsize=fontsize, frameon=True, fancybox=False, edgecolor="#9aa0b4",
                  framealpha=1.0, borderpad=0.6, labelspacing=0.45, borderaxespad=0.0)
    args = (handles, labels) if handles is not None else ()
    pos = store.get(key)
    if pos is None:
        legend = owner.legend(*args, loc=default_loc, **common, **kw)
    else:
        kw.pop("bbox_to_anchor", None)
        legend = owner.legend(*args, loc="lower left", bbox_to_anchor=pos,
                              bbox_transform=(owner.transAxes if hasattr(owner, "transAxes")
                                              else fig.transFigure),
                              **common, **kw)
    old = registry.pop(key, None)
    if old is not None:
        old.disconnect()
    registry[key] = DraggableLegend(legend, fig, key, store, registry)
    return legend


def style_axes(ax, xlabel, ylabel, title):
    from matplotlib.ticker import MaxNLocator
    ax.xaxis.set_major_locator(MaxNLocator(nbins=4))
    ax.yaxis.set_major_locator(MaxNLocator(nbins=6))
    ax.set_xlabel(xlabel, fontsize=8)
    ax.set_ylabel(ylabel, fontsize=8)
    ax.set_title(title, fontsize=7.6, color="#1b1d23")
    ax.tick_params(labelsize=6.8)
    ax.grid(alpha=0.25, linestyle=":")
    for spine in ("top", "right"):
        ax.spines[spine].set_visible(False)


# --------------------------------------------------------------------------
# the lecture PDF that travels inside the program
# --------------------------------------------------------------------------

PDF_NAME = "KM.pdf"


def bundle_folder():
    """Where the files packed inside the program are unpacked at run time."""
    return getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))


def bundled_file(name):
    return os.path.join(bundle_folder(), name)


def program_folder():
    """The folder the program itself sits in."""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    return os.path.dirname(os.path.abspath(__file__))


def open_with_system_viewer(path):
    """Ask the operating system to open a file or folder. Returns (ok, detail)."""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)                                    # noqa: S606
            return True, ""
        opener = "open" if sys.platform == "darwin" else "xdg-open"
        proc = subprocess.Popen([opener, path], stdout=subprocess.DEVNULL,
                                stderr=subprocess.PIPE)
        try:
            code = proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            return True, ""            # still running, so it opened something
        if code != 0:
            err = (proc.stderr.read() or b"").decode("utf-8", "replace").strip()
            err = err.splitlines()[0][:120] if err else ""
            return False, f"{opener} exited with {code}" + (f": {err}" if err else "")
        return True, ""
    except Exception as exc:                                       # noqa: BLE001
        return False, f"{type(exc).__name__}: {str(exc).splitlines()[0][:120]}"


class SinglePage(QWidget):
    def __init__(self, go_home, store=None, parent=None):
        super().__init__(parent)
        self.setObjectName("page")
        # where he dragged each legend, and the draggers in force
        self._legend_pos = {}
        self._legends = {}
        self.store = store if store is not None else SourceStore()
        self._store_version = -1
        self.result = None
        self._fit_figs = {}
        self._split_sizes = {}
        self.source_note = ""
        self.alphas = list(EXAMPLE_ALPHAS)
        self.betas = list(EXAMPLE_BETAS)
        self.temps = [list(r) for r in EXAMPLE_TEMPS]
        self.dadt_used = [list(r) for r in EXAMPLE_DADT]

        outer = QVBoxLayout(self)
        outer.setContentsMargins(22, 14, 22, 14)
        outer.setSpacing(10)

        head = QHBoxLayout()
        back = QPushButton("←  Back")
        back.clicked.connect(go_home)
        head.addWidget(back)
        title = QLabel("Single heating rate")
        title.setObjectName("h1")
        head.addSpacing(10)
        head.addWidget(title)
        head.addStretch(1)
        self.export_btn = QPushButton("Export results as CSV")
        self.export_btn.clicked.connect(self._export)
        self.export_btn.setEnabled(False)
        head.addWidget(self.export_btn)
        self.toggle_btn = QPushButton("Hide inputs")
        self.toggle_btn.setToolTip("Hide the input card to give the table and the chart the "
                                   "whole window.")
        self.toggle_btn.clicked.connect(self._toggle_inputs)
        head.addWidget(self.toggle_btn)
        outer.addLayout(head)

        self.status = QLabel("")
        self.status.setObjectName("muted")
        self.status.setWordWrap(True)
        outer.addWidget(self.status)

        body = QHBoxLayout()
        body.setSpacing(14)
        outer.addLayout(body, 1)

        left = card_frame()
        left.setFixedWidth(384)
        self.input_card = left
        lv = QVBoxLayout(left)
        lv.setContentsMargins(16, 14, 16, 14)
        lv.setSpacing(6)

        lv.addWidget(self._label("Heating rate β (°C/min)"))
        self.beta_edit = QLineEdit(f"{EXAMPLE_BETA:g}")
        lv.addWidget(self.beta_edit)
        lv.addWidget(self._label("Peak temperature Tp"))
        tp_row = QHBoxLayout()
        tp_row.setSpacing(6)
        self.tp_edit = QLineEdit(f"{EXAMPLE_TP:g}")
        tp_row.addWidget(self.tp_edit, 1)
        self.tp_unit = QComboBox()
        self.tp_unit.addItems(["K", "°C"])
        self.tp_unit.setFixedWidth(72)
        tp_row.addWidget(self.tp_unit)
        lv.addLayout(tp_row)
        tp_hint = QLabel("Tp in kelvin by default: your sheet's own thermodynamic numbers "
                         "only come out that way (450 K = 177 °C).")
        tp_hint.setToolTip("Your sheet does not label Tp. Its own thermodynamic cells "
                           "reproduce exactly only with 450 K, which is 177 °C and sits "
                           "inside your measured range, so K is the default.")
        tp_hint.setObjectName("muted")
        tp_hint.setWordWrap(True)
        lv.addWidget(tp_hint)
        lv.addSpacing(4)
        lv.addWidget(self._label("Temperature and conversion"))
        hint = QLabel("Paste two columns straight from Excel if you like.")
        hint.setObjectName("muted")
        lv.addWidget(hint)

        self.table = PasteTable(len(EXAMPLE_T_C), 2)
        self.table.verticalHeader().setDefaultSectionSize(24)
        self.table.setHorizontalHeaderLabels(["T (°C)", "α"])
        self.table.verticalHeader().setVisible(True)
        self.table.verticalHeader().setDefaultSectionSize(24)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setMinimumHeight(220)
        lv.addWidget(self.table, 1)
        self._fill_example()

        rowbtns = QHBoxLayout()
        add = QPushButton("Add row")
        add.clicked.connect(lambda: self.table.insertRow(self.table.rowCount()))
        remove = QPushButton("Remove row")
        remove.clicked.connect(self._remove_row)
        rowbtns.addWidget(add)
        rowbtns.addWidget(remove)
        lv.addLayout(rowbtns)

        reset = QPushButton("Reset to workbook example")
        reset.clicked.connect(self._reset_example)
        lv.addWidget(reset)

        calc = QPushButton("CALCULATE")
        calc.setObjectName("accent")
        calc.setMinimumHeight(38)
        calc.setCursor(Qt.PointingHandCursor)
        calc.clicked.connect(self.calculate)
        lv.addWidget(calc)
        body.addWidget(left)

        self.tabs = QTabWidget()
        body.addWidget(self.tabs, 1)
        self._placeholder()

    def _toggle_inputs(self):
        show = not self.input_card.isVisible()
        self.input_card.setVisible(show)
        self.toggle_btn.setText("Hide inputs" if show else "Show inputs")

    def _label(self, text):
        lab = QLabel(text)
        lab.setObjectName("h2")
        return lab

    def _fill_example(self):
        for r, (t, a) in enumerate(zip(EXAMPLE_T_C, EXAMPLE_ALPHA)):
            self.table.setItem(r, 0, QTableWidgetItem(f"{t:g}"))
            self.table.setItem(r, 1, QTableWidgetItem(f"{a:g}"))

    def _remove_row(self):
        row = self.table.currentRow()
        if row < 0:
            row = self.table.rowCount() - 1
        if self.table.rowCount() > 2:
            self.table.removeRow(row)

    def set_data(self, pairs, beta, note=""):
        self.source_note = note
        self.table.setRowCount(len(pairs))
        for i, (t, a) in enumerate(pairs):
            self.table.setItem(i, 0, QTableWidgetItem(f"{t:g}"))
            self.table.setItem(i, 1, QTableWidgetItem(f"{a:.6g}"))
        self.beta_edit.setText(f"{beta:g}")

    def _reset_example(self):
        self.table.setRowCount(len(EXAMPLE_T_C))
        self._fill_example()
        self.beta_edit.setText(f"{EXAMPLE_BETA:g}")
        self.tp_edit.setText(f"{EXAMPLE_TP:g}")

    def _placeholder(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        lab = QLabel("Press Run to fit the four integral methods over the 20 reaction models.")
        lab.setObjectName("muted")
        lab.setAlignment(Qt.AlignCenter)
        lay.addWidget(lab)
        self.tabs.addTab(page, "Results")

    def _read_inputs(self):
        try:
            beta = float(self.beta_edit.text().replace(",", "."))
            tp = float(self.tp_edit.text().replace(",", "."))
        except ValueError:
            raise ValueError("The heating rate and the peak temperature must be numbers.")
        tp_unit = "C" if self.tp_unit.currentText() == "°C" else "K"
        t_c, alpha = [], []
        for r in range(self.table.rowCount()):
            t_item = self.table.item(r, 0)
            a_item = self.table.item(r, 1)
            t_text = t_item.text().strip() if t_item else ""
            a_text = a_item.text().strip() if a_item else ""
            if not t_text and not a_text:
                continue
            try:
                t_c.append(float(t_text.replace(",", ".")))
                alpha.append(float(a_text.replace(",", ".")))
            except ValueError:
                raise ValueError(f"Row {r + 1}: both cells must be numbers.")
        return t_c, alpha, beta, tp, tp_unit

    def _show_source_pairs(self, pairs):
        """Put the source run in the table, read-only: the source owns the data."""
        self._filling = True
        self.table.setRowCount(len(pairs))
        for i, (t, a) in enumerate(pairs):
            self.table.setItem(i, 0, QTableWidgetItem(f"{t:g}"))
            self.table.setItem(i, 1, QTableWidgetItem(f"{a:.6g}"))
        self._filling = False
        self.table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.table.setToolTip("Shown from the Source data screen, which owns the data: "
                              "edit it there and this page follows.")

    def showEvent(self, event):
        super().showEvent(event)
        if self.store.has_data() and self.store.version != self._store_version:
            self.calculate()
        elif not self.store.has_data() and self.result is not None:
            self.status.setStyleSheet("color: #92400e;")
            self.status.setText("No source is loaded: these results are from the last "
                                "calculation and no longer follow the source.")

    def calculate(self):
        notes = []
        if self.store.has_data():
            pairs, res, run = self.store.single_pairs()
            if not pairs:
                self.status.setStyleSheet("color: #b91c1c;")
                self.status.setText("The source has no row inside the fit window.")
                return
            t_c = [p[0] for p in pairs]
            alpha = [p[1] for p in pairs]
            beta = run["beta"]
            try:
                tp = float(self.tp_edit.text().replace(",", "."))
            except ValueError:
                tp = EXAMPLE_TP
            tp_unit = "C" if self.tp_unit.currentText() == "\u00b0C" else "K"
            self._show_source_pairs(pairs)
            self.source_note = self.store.single_note()
            self._store_version = self.store.version
        else:
            try:
                t_c, alpha, beta, tp, tp_unit = self._read_inputs()
            except Exception as exc:      # noqa: BLE001
                self.status.setStyleSheet("color: #b91c1c;")
                self.status.setText("Cannot calculate: " + str(exc))
                return
            self.table.setEditTriggers(QAbstractItemView.DoubleClicked
                                       | QAbstractItemView.EditKeyPressed
                                       | QAbstractItemView.AnyKeyPressed)
            self.source_note = "Typed on this page: no source is loaded."
        try:
            self.result = core.single_rate(t_c, alpha, beta, tp, tp_unit)
        except Exception as exc:      # noqa: BLE001
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("Cannot calculate: " + str(exc))
            return
        self._build_results()
        self.export_btn.setEnabled(True)
        if self.input_card.isVisible():
            self._toggle_inputs()
        dropped = self.result.get("dropped") or []
        if dropped:
            shown = "; ".join(f"row {d['row']} (T {d['t']:g} \u00b0C, \u03b1 {d['alpha']:g})"
                              for d in dropped[:4])
            more = f" and {len(dropped) - 4} more" if len(dropped) > 4 else ""
            notes.append(f"{len(dropped)} point(s) dropped because \u03b1 is not strictly "
                         f"between 0 and 1, where g(\u03b1) or its logarithm has no value: "
                         f"{shown}{more}. {len(self.result['used'])} points were fitted.")
        if self.source_note:
            notes.append(self.source_note)
        thermo = self.result.get("thermo") or {}
        if thermo.get("ds_j") != thermo.get("ds_j"):
            notes.append(f"\u0394S and \u0394G are blank: the best model "
                         f"({self.result['overall'].model}) gives Ea "
                         f"{self.result['overall'].ea_kj:.1f} kJ/mol, so A is not positive "
                         f"and the Eyring logarithm has no value. \u0394H is still shown, "
                         f"and the fit itself is unchanged.")
        if notes:
            self.status.setStyleSheet("color: #92400e;")
            self.status.setText("  ".join(notes))
        else:
            self.status.setStyleSheet("")
            self.status.setText("")

    def _build_results(self):
        self.tabs.clear()
        self.tabs.addTab(self._summary_tab(), "Summary")
        for method in core.METHODS:
            self.tabs.addTab(self._method_tab(method), SHORT_NAME[method])
        self.tabs.setCurrentIndex(0)

    def _summary_tab(self):
        page = QWidget()
        lay = QHBoxLayout(page)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(12)

        left = QVBoxLayout()
        left.setSpacing(6)
        head = QLabel("Best fit of each method (highest R²)")
        head.setObjectName("h2")
        left.addWidget(head)
        caveat = QLabel("Ranked by R² only: the best straight line, not an identified "
                        "reaction mechanism. A for each method is on its own tab.")
        caveat.setObjectName("muted")
        caveat.setWordWrap(True)
        left.addWidget(caveat)
        rows = []
        for method in core.METHODS:
            b = self.result["best_per_method"][method]
            rows.append([SHORT_NAME[method], b.model, fmt(b.r2, 6), fmt(b.ea_kj, 2)])
        table = make_table(["Method", "Model", "R²", "Ea (kJ/mol)"], rows,
                           widths=[128, 58, 92, 100], font_px=13)
        table.setMinimumWidth(378)
        left.addWidget(table)
        left.addStretch(1)

        thermo = QFrame()
        thermo.setObjectName("softpanel")
        tv = QVBoxLayout(thermo)
        tv.setContentsMargins(14, 10, 14, 14)
        tv.setSpacing(3)
        t0 = self.result["thermo"]
        if t0["tp_unit"] == "K":
            tp_text = f"Tp = {t0['tp_input']:g} K"
        else:
            tp_text = f"Tp = {t0['tp_input']:g} °C = {t0['tp_k']:.0f} K"
        th = QLabel(f"Thermodynamic parameters at {tp_text}")
        th.setObjectName("h2")
        tv.addWidget(th)
        ov = self.result["overall"]
        best = QLabel(f"Overall best fit: {self.result['overall_method']}, model {ov.model}, "
                      f"R² = {ov.r2:.6f}, Ea = {ov.ea_kj:.3f} kJ/mol, A = {ov.a_factor:.3e} min⁻¹")
        best.setObjectName("muted")
        best.setWordWrap(True)
        tv.addWidget(best)
        t = self.result["thermo"]
        for name, value in (("ΔS (J/mol/K, Eyring)", fmt(t["ds_j"], 2)),
                            ("ΔH (kJ/mol)", fmt(t["dh_kj"], 2)),
                            ("ΔG (kJ/mol)", fmt(t["dg_kj"], 2))):
            row = QHBoxLayout()
            n = QLabel(name)
            n.setObjectName("muted")
            v = QLabel(value)
            v.setObjectName("value")
            row.addWidget(n)
            row.addStretch(1)
            row.addWidget(v)
            tv.addLayout(row)
        note = QLabel(f"ΔS uses A in s⁻¹, as the Eyring relation requires: "
                      f"A = {t['a_per_min']:.3e} min⁻¹ = {t['a_per_s']:.3e} s⁻¹. "
                      f"ΔG = ΔH − T·ΔS.")
        note.setObjectName("fine")
        note.setWordWrap(True)
        tv.addWidget(note)
        tv.addStretch(1)
        thermo.setMinimumHeight(150)
        left_w = QWidget()
        left_w.setLayout(left)

        fig, canvas = plot_canvas(300, 200)
        self.summary_fig = fig
        self._single_plot(fig, canvas, self.result["overall_method"], self.result["overall"].model,
                          key="single-summary")
        pane = TwoAxisPane(left_w, canvas, thermo, self._split_sizes, "single_summary",
                           h_ratio=0.52, v_ratio=0.66, min_left=430, min_right=280,
                           min_bottom=140)
        lay.addWidget(pane, 1)
        return page

    def _single_plot(self, fig, canvas, method, model, key=None):
        """Draw the plot now, and redraw it whenever the pane is resized.

        Redrawing (rather than only re-fitting) lets the text shrink to fit when
        the chart is dragged narrow, so the title and axis titles stay inside.
        """
        self._plot(fig, method, model, key)
        canvas.mpl_connect("resize_event",
                           lambda event, c=canvas: self._on_single_resize(c))

    def _on_single_resize(self, canvas):
        args = getattr(canvas, "_plot_args", None)
        if not self.result or not args:
            return
        if not canvas.isVisible():
            # a chart on a tab that has just been replaced: drawing it again would
            # only take the legend's dragger away from the chart now on screen
            return
        self._plot(canvas.figure, *args)

    def _plot(self, fig, method, model, key=None):
        # the legend position belongs to this chart, not to the method: the summary
        # plot and the method's own tab are two charts and each keeps its own place
        key = key or ("single-tab:" + method)
        fig.canvas._plot_args = (method, model, key)
        fig.clear()
        ax = fig.add_subplot(111)
        plain_ground(fig, ax)
        pairs = self.result.get("used") if self.result else None
        if not pairs:
            return
        t_k = [t + 273 for t, a in pairs]
        xs = [1 / t for t in t_k]
        ys = []
        for a, t in zip([a for t, a in pairs], t_k):
            try:
                ys.append(math.log(core.g_of_alpha(model, a)
                                   / core.temperature_factor(method, t)))
            except (ValueError, ZeroDivisionError, OverflowError):
                ys.append(float("nan"))
        m = next(x for x in self.result["methods"][method].models if x.model == model)
        ax.plot(xs, ys, "o", color="#4f46e5", markersize=2.4, markeredgewidth=0,
                label="data")
        line_x = [min(xs), max(xs)]
        ax.plot(line_x, [m.slope * x + m.intercept for x in line_x], "-", color="#ef5b5b",
                linewidth=1.5, label="fit")
        style_axes(ax, "1/T  (1/K)", core.axis_label(method),
                   f"{method} · {model}\nEa {m.ea_kj:.2f} kJ/mol · R² {m.r2:.5f}")
        place_legend(ax, fig, key, self._legend_pos, self._legends,
                     fontsize=9.0, default_loc="best")
        fit_drawing(fig, ax, pad=1.0)

    def _method_tab(self, method):
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(6)

        if method in ("Coats and Redfern", "Wanjun et al"):
            # the two methods share the ordinate and the slope, so they cannot give
            # different Ea; saying so on the tab stops the identical columns reading
            # like a fault
            same = QLabel("Coats-Redfern and Wanjun et al. share this plot and give the "
                          "same Ea; they differ only in the pre-exponential factor A.")
            same.setObjectName("muted")
            same.setWordWrap(True)
            lay.addWidget(same)
        caveat = QLabel("Models ranked by R². A high R² shows a good straight line, "
                        "not proof of a mechanism.")
        caveat.setObjectName("muted")
        lay.addWidget(caveat)
        res = self.result["methods"][method]
        best = res.best
        rows, best_index = [], 0
        for i, m in enumerate(res.models):
            rows.append([core.MODEL_NAMES[m.model].replace("  ", "   "), fmt(m.slope, 2),
                         fmt(m.intercept, 2), fmt(m.r2, 6), fmt(m.ea_kj, 2), f"{m.a_factor:.3e}"])
            if m.model == best.model:
                best_index = i
        table = make_table(["Model  g(α)", "Slope", "Intercept", "R²", "Ea (kJ/mol)", "A (1/min)"],
                           rows, widths=[205, 95, 95, 95, 90, 100],
                           highlight_row=best_index, font_px=13)
        fig, canvas = plot_canvas(260, 170)
        self._single_plot(fig, canvas, method, best.model)
        pane = TwoAxisPane(table, canvas, None, self._split_sizes, "single_" + method,
                           h_ratio=0.52, v_ratio=0.82, min_left=380, min_right=260)
        lay.addWidget(pane, 1)
        return page

    def export_csv(self, path):
        """Write the single result: every model of every method, then the thermodynamic parameters."""
        if not self.result:
            raise ValueError("nothing to export: the single heating rate analysis has not run")
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(["method", "model", "slope", "intercept", "R2", "Ea_kJ_per_mol", "A_per_min"])
            for method in core.METHODS:
                for m in self.result["methods"][method].models:
                    w.writerow([method, m.model, m.slope, m.intercept, m.r2, m.ea_kj, m.a_factor])
            t = self.result["thermo"]
            w.writerow([])
            w.writerow(["dS_J_per_mol_K", t["ds_j"]])
            w.writerow(["dH_kJ_per_mol", t["dh_kj"]])
            w.writerow(["dG_kJ_per_mol", t["dg_kj"]])
        return path

    def _export(self):
        if not self.result:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save results", "single_heating_rate_results.csv",
                                              "CSV files (*.csv)")
        if not path:
            return
        self.export_csv(path)
        QMessageBox.information(self, APP_TITLE, f"Saved to\n{path}")


# --------------------------------------------------------------------------
# multi heating rate page
# --------------------------------------------------------------------------

class MultiPage(QWidget):
    def __init__(self, go_home, store=None, parent=None):
        super().__init__(parent)
        self.setObjectName("page")
        # where he dragged each legend, and the draggers in force
        self._legend_pos = {}
        self._legends = {}
        self.store = store if store is not None else SourceStore()
        self._store_version = -1
        self.result = None
        self._fit_figs = {}
        self._split_sizes = {}
        self.alphas = list(EXAMPLE_ALPHAS)
        self.betas = list(EXAMPLE_BETAS)
        self.temps = [list(r) for r in EXAMPLE_TEMPS]
        self.dadt_used = [list(r) for r in EXAMPLE_DADT]

        outer = QVBoxLayout(self)
        outer.setContentsMargins(22, 14, 22, 14)
        outer.setSpacing(10)

        head = QHBoxLayout()
        back = QPushButton("←  Back")
        back.clicked.connect(go_home)
        head.addWidget(back)
        title = QLabel("Multi heating rate")
        title.setObjectName("h1")
        head.addSpacing(10)
        head.addWidget(title)
        head.addStretch(1)
        self.status = QLabel("")
        self.status.setObjectName("muted")
        self.status.setWordWrap(True)
        head.addWidget(self.status)
        self.export_btn = QPushButton("Export results as CSV")
        self.export_btn.clicked.connect(self._export)
        self.export_btn.setEnabled(False)
        head.addWidget(self.export_btn)
        self.toggle_btn = QPushButton("Hide inputs")
        self.toggle_btn.setToolTip("Hide the input card to give the table and the chart the "
                                   "whole window.")
        self.toggle_btn.clicked.connect(self._toggle_inputs)
        head.addWidget(self.toggle_btn)
        outer.addLayout(head)

        self.status = QLabel("")
        self.status.setObjectName("muted")
        self.status.setWordWrap(True)
        outer.addWidget(self.status)

        card = card_frame()
        self.input_card = card
        cv = QVBoxLayout(card)
        cv.setContentsMargins(14, 12, 14, 12)
        cv.setSpacing(6)
        outer.addWidget(card)

        lists = QHBoxLayout()
        lists.setSpacing(8)
        beta_lbl = QLabel("Heating rates β:")
        beta_lbl.setToolTip("Heating rate in °C/min, one row per rate in the grid below.")
        lists.addWidget(beta_lbl)
        self.beta_list = QLineEdit(", ".join(f"{b:g}" for b in EXAMPLE_BETAS))
        self.beta_list.setCursorPosition(0)
        self.beta_list.setFixedWidth(150)
        lists.addWidget(self.beta_list)
        lists.addSpacing(10)
        lists.addWidget(QLabel("Conversions α:"))
        self.alpha_list = QLineEdit(", ".join(f"{a:g}" for a in EXAMPLE_ALPHAS))
        self.alpha_list.setCursorPosition(0)
        self.alpha_list.setMinimumWidth(150)
        lists.addWidget(self.alpha_list, 1)
        apply_btn = QPushButton("Apply")
        apply_btn.clicked.connect(self._apply_lists)
        lists.addWidget(apply_btn)
        reset = QPushButton("Reset example")
        reset.clicked.connect(self._reset_example)
        lists.addWidget(reset)
        calc = QPushButton("CALCULATE")
        calc.setObjectName("accent")
        calc.setMinimumHeight(32)
        calc.setMinimumWidth(140)
        calc.setCursor(Qt.PointingHandCursor)
        calc.clicked.connect(self.calculate)
        lists.addWidget(calc)
        cv.addLayout(lists)

        grids = QHBoxLayout()
        grids.setSpacing(12)
        left_col = QVBoxLayout()
        left_col.setSpacing(2)
        h = QLabel("Temperature at each conversion (K)")
        h.setObjectName("h2")
        left_col.addWidget(h)
        hint = QLabel("One row per heating rate, one column per conversion.")
        hint.setObjectName("muted")
        left_col.addWidget(hint)
        self.temp_table = PasteTable()
        self.temp_table.verticalHeader().setVisible(False)
        self.temp_table.verticalHeader().setDefaultSectionSize(24)
        self.temp_table.setMinimumHeight(140)
        left_col.addWidget(self.temp_table, 1)
        grids.addLayout(left_col, 5)

        right_col = QVBoxLayout()
        right_col.setSpacing(2)
        h2 = QLabel("dα/dt at each conversion (1/min), optional")
        h2.setObjectName("h2")
        right_col.addWidget(h2)
        hrow = QHBoxLayout()
        hrow.setSpacing(6)
        hint2 = QLabel("Friedman only. Empty: dα/dT from the temperature table.")
        hint2.setObjectName("muted")
        hrow.addWidget(hint2, 1)
        hrow.addWidget(QLabel("Route:"))
        self.friedman_route = QComboBox()
        self.friedman_route.addItems(["Automatic", "Measured", "Derived"])
        self.friedman_route.setToolTip(
            "Automatic uses measured dα/dt when this grid is filled and derived otherwise.\n"
            "Measured: used exactly as pasted.\n"
            "Derived: dα/dT from the temperature table times the heating rate, "
            "dα/dt = β·dα/dT.")
        self.friedman_route.setSizeAdjustPolicy(QComboBox.AdjustToContents)
        hrow.addWidget(self.friedman_route, 0)
        right_col.addLayout(hrow)
        self.dadt_table = PasteTable()
        self.dadt_table.verticalHeader().setVisible(False)
        self.dadt_table.verticalHeader().setDefaultSectionSize(24)
        self.dadt_table.setMinimumHeight(140)
        right_col.addWidget(self.dadt_table, 1)
        grids.addLayout(right_col, 4)
        cv.addLayout(grids)

        self.tabs = QTabWidget()
        outer.addWidget(self.tabs, 1)
        self._rebuild_grids(EXAMPLE_BETAS, EXAMPLE_ALPHAS, EXAMPLE_TEMPS)
        self._placeholder()

    # ---- grids

    def _rebuild_grids(self, betas, alphas, temps=None, dadt=None):
        headers = ["β (°C/min)"] + [f"α={a:g}" for a in alphas]
        short_headers = ["β (°C/min)"] + [f"{a:g}" for a in alphas]
        for table, values, head in ((self.temp_table, temps, headers),
                                    (self.dadt_table, dadt, short_headers)):
            table.clear()
            table.setRowCount(len(betas))
            table.setColumnCount(len(alphas) + 1)
            table.setHorizontalHeaderLabels(head)
            table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
            table.horizontalHeader().setSectionResizeMode(0, QHeaderView.Interactive)
            table.setColumnWidth(0, 78)
            table.setFixedHeight(34 + 26 * len(betas) + 6)
            table.setStyleSheet("QTableWidget { font-size: 10px; }")
            table.horizontalHeader().setMinimumSectionSize(22)
            for r, b in enumerate(betas):
                table.setItem(r, 0, QTableWidgetItem(f"{b:g}"))
                for c in range(len(alphas)):
                    text = ""
                    if values is not None and r < len(values) and c < len(values[r]):
                        v = values[r][c]
                        text = "" if v is None else f"{v:g}"
                    table.setItem(r, c + 1, QTableWidgetItem(text))

    def grid_alphas(self):
        out = []
        for c in range(1, self.temp_table.columnCount()):
            item = self.temp_table.horizontalHeaderItem(c)
            text = item.text() if item else ""
            try:
                out.append(float(text.split("=")[-1].replace(",", ".")))
            except ValueError:
                raise ValueError(f"Column {c}: the conversion header must look like α=0.5.")
        return out

    def _fit_number_columns(self):
        """Width the grid columns to the numbers they hold.

        The example grid has nine conversions; a loaded run can have any
        number of them, so after a load each column is widened to fit its
        header and its widest number instead of being squeezed into an equal
        share of the window.
        """
        for table in (self.temp_table, self.dadt_table):
            header = table.horizontalHeader()
            fm = table.fontMetrics()
            for c in range(table.columnCount()):
                header.setSectionResizeMode(c, QHeaderView.Interactive)
                item = table.horizontalHeaderItem(c)
                widest = fm.horizontalAdvance(item.text()) if item else 0
                for r in range(table.rowCount()):
                    cell = table.item(r, c)
                    if cell is not None and cell.text():
                        widest = max(widest, fm.horizontalAdvance(cell.text()))
                table.setColumnWidth(c, max(widest + 16, 62))

    def set_grids(self, betas, alphas, temps, rates):
        self.beta_list.setText(", ".join(f"{b:g}" for b in betas))
        self.alpha_list.setText(", ".join(f"{a:g}" for a in alphas))
        self.beta_list.setCursorPosition(0)
        self.alpha_list.setCursorPosition(0)
        self._rebuild_grids(betas, alphas)
        self._fit_number_columns()
        for i in range(len(betas)):
            for j in range(len(alphas)):
                self.temp_table.setItem(i, j + 1, QTableWidgetItem(temps[i][j]))
                self.dadt_table.setItem(i, j + 1, QTableWidgetItem(rates[i][j]))

    def _apply_lists(self):
        try:
            betas = [float(x) for x in self.beta_list.text().replace(";", ",").split(",") if x.strip()]
            alphas = [float(x) for x in self.alpha_list.text().replace(";", ",").split(",") if x.strip()]
        except ValueError:
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("The heating rates and conversions must be numbers "
                                "separated by commas, for example 5, 10, 15, 20.")
            return
        if len(betas) < 2:
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("At least two heating rates are needed.")
            return
        if not alphas:
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("At least one conversion is needed.")
            return
        self.status.setStyleSheet("")
        self.status.setText("")
        temps = self._grid_values(self.temp_table, len(betas), len(alphas))
        dadt = self._grid_values(self.dadt_table, len(betas), len(alphas))
        self._rebuild_grids(betas, alphas, temps, dadt)

    @staticmethod
    def _grid_values(table, nrows, ncols):
        out = []
        for r in range(min(nrows, table.rowCount())):
            row = []
            for c in range(min(ncols, table.columnCount() - 1)):
                item = table.item(r, c + 1)
                text = item.text().strip() if item else ""
                try:
                    row.append(float(text.replace(",", ".")) if text else None)
                except ValueError:
                    row.append(None)
            out.append(row)
        return out

    def _toggle_inputs(self):
        show = not self.input_card.isVisible()
        self.input_card.setVisible(show)
        self.toggle_btn.setText("Hide inputs" if show else "Show inputs")

    def _reset_example(self):
        self.beta_list.setText(", ".join(f"{b:g}" for b in EXAMPLE_BETAS))
        self.alpha_list.setText(", ".join(f"{a:g}" for a in EXAMPLE_ALPHAS))
        self._rebuild_grids(EXAMPLE_BETAS, EXAMPLE_ALPHAS, EXAMPLE_TEMPS)

    def _placeholder(self):
        page = QWidget()
        lay = QVBoxLayout(page)
        lab = QLabel("Press Run to compute KAS, FWO, Friedman and the iterative procedure\n"
                     "at every conversion, from every loaded run.")
        lab.setObjectName("muted")
        lab.setAlignment(Qt.AlignCenter)
        lab.setWordWrap(True)
        lay.addWidget(lab)
        self.tabs.addTab(page, "Results")

    # ---- calculation

    def _read_inputs(self):
        alphas = []
        for c in range(1, self.temp_table.columnCount()):
            item = self.temp_table.horizontalHeaderItem(c)
            text = item.text() if item else ""
            try:
                alphas.append(float(text.split("=")[-1].replace(",", ".")))
            except ValueError:
                raise ValueError(f"Column {c}: the conversion header must look like α=0.5.")
        betas, temps = [], []
        for r in range(self.temp_table.rowCount()):
            b_item = self.temp_table.item(r, 0)
            if not b_item or not b_item.text().strip():
                continue
            try:
                betas.append(float(b_item.text().replace(",", ".")))
            except ValueError:
                raise ValueError(f"Row {r + 1}: the heating rate must be a number.")
            row = []
            for c in range(1, self.temp_table.columnCount()):
                cell = self.temp_table.item(r, c)
                text = cell.text().strip() if cell else ""
                if not text:
                    raise ValueError(f"Row {r + 1}, column {c}: a temperature is missing.")
                try:
                    row.append(float(text.replace(",", ".")))
                except ValueError:
                    raise ValueError(f"Row {r + 1}, column {c}: the temperature must be a number.")
            temps.append(row)

        dadt, complete = [], True
        for r in range(min(len(betas), self.dadt_table.rowCount())):
            row = []
            for c in range(len(alphas)):
                cell = self.dadt_table.item(r, c + 1)
                text = cell.text().strip() if cell else ""
                if not text:
                    complete = False
                    row.append(None)
                    continue
                try:
                    row.append(float(text.replace(",", ".")))
                except ValueError:
                    raise ValueError(f"dα/dt row {r + 1}, column {c + 1}: must be a number.")
            dadt.append(row)
        return alphas, betas, temps, (dadt if complete else None)

    def showEvent(self, event):
        super().showEvent(event)
        if self.store.has_data() and self.store.version != self._store_version:
            self.calculate()
        elif not self.store.has_data() and self.result is not None:
            self.status.setStyleSheet("color: #92400e;")
            self.status.setText("No source is loaded: these results are from the last "
                                "calculation and no longer follow the source.")

    def _load_store_grids(self):
        """Fill both grids from the shared source; returns the note line."""
        alphas = self.grid_alphas()
        betas, temps, rates, points = self.store.multi_grids(alphas)
        if not betas:
            raise ValueError("the source has no run with at least three rows")
        self.set_grids(betas, alphas, temps, rates)
        self._store_version = self.store.version
        return self.store.multi_note(len(betas), points)

    def calculate(self):
        note = ""
        try:
            if self.store.has_data():
                note = self._load_store_grids()
        except Exception as exc:      # noqa: BLE001
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("Cannot read the source: " + str(exc))
            return
        try:
            alphas, betas, temps, dadt = self._read_inputs()
            route = ("auto", "measured", "derived")[self.friedman_route.currentIndex()]
            self.result = core.multi_rate(alphas, betas, temps, dadt, route)
            self.alphas, self.betas = alphas, betas
            self.temps = temps
            self.dadt_used = self.result.get("friedman_dadt")
        except Exception as exc:      # noqa: BLE001
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("Cannot calculate: " + str(exc))
            return
        if note:
            self.status.setStyleSheet("color: #92400e;")
            self.status.setText(note)
        else:
            self.status.setStyleSheet("")
            self.status.setText("No source is loaded: these grids are typed on this page.")
        self._build_results()
        self.export_btn.setEnabled(True)
        if self.input_card.isVisible():
            self._toggle_inputs()      # give the table and the chart the window

    def _build_results(self):
        self.tabs.clear()
        self.tabs.addTab(self._summary_tab(), "Summary")
        self.tabs.addTab(self._method_tab("kas", "Kissinger-Akahira-Sunose"), "KAS")
        self.tabs.addTab(self._method_tab("fwo", "Flynn-Wall-Ozawa"), "FWO")
        self.tabs.addTab(self._friedman_tab(), "Friedman")
        self.tabs.addTab(self._method_tab("iterative", "Iterative procedure"), "Iterative")
        self.tabs.setCurrentIndex(0)

    def _summary_tab(self):
        page = QWidget()
        lay = QHBoxLayout(page)
        lay.setContentsMargins(12, 12, 12, 12)
        lay.setSpacing(12)

        left = QVBoxLayout()
        head = QLabel("Activation energy at each conversion (kJ/mol)")
        head.setObjectName("h2")
        left.addWidget(head)
        keys = ["kas", "fwo", "iterative"] + (["friedman"] if "friedman" in self.result else [])
        labels = {"kas": "KAS", "fwo": "FWO", "iterative": "Iterative", "friedman": "Friedman"}
        rows = []
        for j, r in enumerate(self.result[keys[0]]):
            rows.append([f"{r['alpha']:g}"] + [fmt(self.result[k][j]["ea_kj"], 2) for k in keys])
        rows.append(["Mean"] + [fmt(self.result[k + "_mean"], 2) for k in keys])
        table = make_table(["α"] + [labels[k] for k in keys], rows,
                           highlight_row=len(rows) - 1, row_px=22)
        table.setMinimumWidth(340)
        left.addWidget(table, 1)
        left_w = QWidget()
        left_w.setLayout(left)

        fig, canvas = plot_canvas(300, 200)
        self.summary_fig = fig
        self._summary_labels = labels
        right = QVBoxLayout()
        right.setSpacing(4)
        trow = QHBoxLayout()
        self.trend_check = QCheckBox("Fitted lines")
        self.trend_check.setToolTip(
            "Draw each method as one least-squares straight line through its own Ea points "
            "over the conversions shown.  The markers stay at the per-conversion values, and "
            "the line's slope is in kJ/mol per unit \u03b1, so it describes the trend of Ea "
            "and is not itself an activation energy.  Untick to see the points alone.")
        self.trend_check.setChecked(True)
        self.trend_check.toggled.connect(self._draw_summary)
        trow.addWidget(self.trend_check)
        trow.addStretch(1)
        right.addLayout(trow)
        right.addWidget(canvas, 1)
        right_w = QWidget()
        right_w.setLayout(right)
        self._draw_summary()
        pane = TwoAxisPane(left_w, right_w, None, self._split_sizes, "multi_summary",
                           h_ratio=0.50, v_ratio=0.86, min_left=410, min_right=300)
        lay.addWidget(pane, 1)
        return page

    def _draw_summary(self, fig=None, key="multi-summary"):
        """Ea against conversion: the per-conversion points, and a straight fit through each."""
        if not hasattr(fig, "add_subplot"):
            # also called from the checkbox, which passes its own state
            fig = getattr(self, "summary_fig", None)
        if fig is None or not self.result:
            return
        fig.clear()
        ax = fig.add_subplot(111)
        plain_ground(fig, ax)
        keys = ["kas", "fwo", "iterative"] + (["friedman"] if "friedman" in self.result else [])
        labels = {"kas": "KAS", "fwo": "FWO", "iterative": "Iterative", "friedman": "Friedman"}
        colors = {"kas": "#4f46e5", "fwo": "#ef5b5b", "iterative": "#12a594", "friedman": "#e08c12"}
        show_fit = bool(getattr(self, "trend_check", None) and self.trend_check.isChecked())
        fits = []
        for k in keys:
            xs = [r["alpha"] for r in self.result[k]]
            ys = [r["ea_kj"] for r in self.result[k]]
            # the points stay exactly where the calculation put them
            ax.plot(xs, ys, "o", label=labels[k], color=colors[k], markersize=2.2,
                    markeredgewidth=0)
            if show_fit and len(xs) >= 2:
                slope, intercept, r2 = core.linfit(xs, ys)
                x0, x1 = min(xs), max(xs)
                ax.plot([x0, x1], [slope * x0 + intercept, slope * x1 + intercept],
                        "-", linewidth=1.5, color=colors[k], alpha=0.95)
                fits.append((labels[k], colors[k], slope, intercept, r2, x0, x1))
        style_axes(ax, "conversion \u03b1", "Ea (kJ/mol)",
                   "Activation energy against conversion"
                   + ("  (default sheet, opened with the program)" if self.store.default_sheet
                      else ("  (example data, no file loaded)" if self.store.example else "")))
        handles, names = ax.get_legend_handles_labels()
        if fits:
            from matplotlib.lines import Line2D
            handles.append(Line2D([], [], color="#6b7280", linewidth=1.5))
            names.append("straight: least-squares fit")
        place_legend(ax, fig, key, self._legend_pos, self._legends,
                     handles, names, fontsize=9.5, default_loc="upper right")
        for i, (name, colour, slope, intercept, r2, x0, x1) in enumerate(fits):
            ax.text(0.995, 0.045 + 0.055 * (len(fits) - 1 - i),
                    f"{name}  slope {slope:+.2f} kJ/mol per \u03b1, intercept {intercept:.1f} kJ/mol, "
                    f"R\u00b2 {r2:.4f}",
                    transform=ax.transAxes, fontsize=5.4, color=colour,
                    ha="right", va="bottom")
        fig.tight_layout(pad=1.0)
        try:
            fig.canvas.draw_idle()
        except Exception:      # noqa: BLE001
            pass

    def _method_tab(self, key, title, extra=None):
        page = QWidget()
        lay = QHBoxLayout(page)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(12)

        left = QVBoxLayout()
        left.setSpacing(6)
        head = QLabel(f"{title}: mean Ea = {self.result[key + '_mean']:.2f} kJ/mol")
        head.setObjectName("h2")
        head.setWordWrap(True)
        left.addWidget(head)
        notes = {
            "kas": "Every Ea is computed from your temperatures; A uses the standard "
                   "Kissinger relation, not the workbook's A column (about 0.02 1/min).",
            "fwo": "Every Ea is computed from your temperatures, not from the workbook's "
                   "pasted cells. Those agree within 0.003 % at eight conversions; at "
                   "\u03b1 = 0.7 the workbook's 183.50 kJ/mol does not come from its own "
                   "temperatures, which give 179.17.",
            "iterative": "Four passes of the Ozawa fit, H(x) re-evaluated each time; the Ea "
                         "shown is the mean of the four, as in the workbook.",
            "friedman": ("Route: measured d\u03b1/dt from the input grid."
                         if self.result.get("friedman_route") == "measured" else
                         "Route: derived, d\u03b1/dt = \u03b2\u00b7d\u03b1/dT from your T(\u03b1) table.")
                        + "  Friedman uses the main temperature grid only: your workbook's "
                          "block, 436-482 K, is never combined with it.",
        }
        if key in notes:
            sub = QLabel(notes[key])
            sub.setObjectName("muted")
            sub.setWordWrap(True)
            left.addWidget(sub)

        rows = []
        has_a = key in ("kas", "fwo")
        for r in self.result[key]:
            row = [f"{r['alpha']:g}", fmt(r["slope"], 3), fmt(r["r2"], 6), fmt(r["ea_kj"], 2)]
            if has_a:
                row.append(f"{r['a_factor']:.3e}")
            rows.append(row)
        headers = ["\u03b1", "Slope", "R\u00b2", "Ea (kJ/mol)"] + (["A (1/min)"] if has_a else [])
        table = make_table(headers, rows, font_px=12, row_px=20)
        table.setMinimumWidth(340)
        left.addWidget(table, 1)
        if extra is not None:
            left.addWidget(extra)
        left_w = QWidget()
        left_w.setLayout(left)

        right = QVBoxLayout()
        right.setSpacing(4)
        row = QHBoxLayout()
        lab = QLabel("Fit plot")
        lab.setObjectName("h2")
        row.addWidget(lab)
        combo = QComboBox()
        combo.addItem("All conversions")
        for a in self.alphas:
            combo.addItem(f"\u03b1 = {a:g}")
        combo.setCurrentIndex(0)
        combo.currentIndexChanged.connect(lambda i, k=key: self._draw_fit(k, i))
        row.addWidget(combo)
        row.addStretch(1)
        right.addLayout(row)
        fig, canvas = plot_canvas(300, 200)
        right.addWidget(canvas, 1)
        right_w = QWidget()
        right_w.setLayout(right)
        self._fit_figs[key] = fig
        self._fit_index = getattr(self, "_fit_index", {})
        self._fit_index[key] = 0
        canvas.mpl_connect("resize_event", lambda event, k=key: self._on_fit_resize(k))
        self._draw_fit(key, 0)
        pane = TwoAxisPane(left_w, right_w, None, self._split_sizes, "multi_" + key,
                           h_ratio=0.50, v_ratio=0.84, min_left=340, min_right=360)
        lay.addWidget(pane, 1)
        return page

    def _on_fit_resize(self, key):
        """Redraw the fit plot at the new width, so its legend always fits inside."""
        self._draw_fit(key, self._fit_index.get(key, 0))

    def _draw_fit(self, key, index):
        fig = self._fit_figs.get(key)
        if fig is None or not self.result or (key == "friedman" and "friedman" not in self.result):
            return
        self._fit_index[key] = index
        fig.clear()
        ax = fig.add_subplot(111)
        plain_ground(fig, ax)
        ylab = {"kas": "ln(\u03b2/T\u00b2)", "fwo": "ln(\u03b2)",
                "friedman": "ln(d\u03b1/dt)", "iterative": "ln(\u03b2/H(x))"}[key]
        title = {"kas": "KAS: ln(\u03b2/T\u00b2) against 1000/T",
                 "fwo": "FWO: ln(\u03b2) against 1000/T",
                 "friedman": "Friedman: ln(d\u03b1/dt) against 1000/T",
                 "iterative": "Iterative: ln(\u03b2/H(x)) against 1000/T"}[key]
        colors = ["#4f46e5", "#ef5b5b", "#12a594", "#e08c12", "#7c3aed",
                  "#0ea5e9", "#db2777", "#65a30d", "#a16207"]
        for j, a in enumerate(self.alphas):
            if index and j != index - 1:
                continue
            row = self.result[key][j]
            temps = [self.temps[i][j] for i in range(len(self.betas))]
            rates = [self.dadt_used[i][j] for i in range(len(self.betas))] if self.dadt_used else None
            try:
                xs, ys = core.method_points(key, self.betas, temps, rates=rates,
                                            ea_kj=row["ea_kj"], row=row)
            except Exception:      # noqa: BLE001
                continue
            c = colors[j % len(colors)]
            ax.plot(xs, ys, "o", ms=2.2, markeredgewidth=0, color=c,
                    label=f"\u03b1={a:g}  R\u00b2={row['r2']:.5f}")
            x0, x1 = min(xs), max(xs)
            ax.plot([x0, x1],
                    [row["slope"] * x0 + row["intercept"], row["slope"] * x1 + row["intercept"]],
                    "-", lw=1.2, color=c)
        if index:
            title += f"   \u03b1 = {self.alphas[index - 1]:g},  R\u00b2 = {self.result[key][index - 1]['r2']:.6f}"
        style_axes(ax, "1000/T (1/K)", ylab, title)
        short = None
        if index == 0:
            w_in, h_in = fig.get_size_inches()
            px = w_in * fig.dpi
            py = h_in * fig.dpi
            if py < 250:
                short = (3, 4.9)         # a short chart: legend as a figure band below the axes
            elif py < 320:
                place_legend(ax, fig, "fit:" + key, self._legend_pos, self._legends,
                             fontsize=7.6, default_loc="upper center",
                             bbox_to_anchor=(0.5, -0.26), ncol=3,
                             handletextpad=0.3, columnspacing=0.9)
            elif px < 360:
                place_legend(ax, fig, "fit:" + key, self._legend_pos, self._legends,
                             fontsize=7.6, default_loc="upper center",
                             bbox_to_anchor=(0.5, -0.20), ncol=1,
                             handletextpad=0.3, columnspacing=0.9)
            elif px < 520:
                place_legend(ax, fig, "fit:" + key, self._legend_pos, self._legends,
                             fontsize=7.6, default_loc="upper center",
                             bbox_to_anchor=(0.5, -0.20), ncol=2,
                             handletextpad=0.3, columnspacing=0.9)
            else:
                place_legend(ax, fig, "fit:" + key, self._legend_pos, self._legends,
                             fontsize=7.6, default_loc="upper center",
                             bbox_to_anchor=(0.5, -0.20), ncol=3,
                             handletextpad=0.3, columnspacing=0.9)
        fit_drawing(fig, ax, pad=0.9)
        if short is not None:
            ncol, fs = short
            fig.subplots_adjust(bottom=0.38)
            hs, ns = ax.get_legend_handles_labels()
            place_legend(fig, fig, "fit:" + key, self._legend_pos, self._legends,
                         hs, ns, fontsize=fs, default_loc="lower center",
                         bbox_to_anchor=(0.5, 0.02), ncol=ncol,
                         handletextpad=0.3, columnspacing=0.9)

    def _friedman_tab(self):
        if "friedman" not in self.result:
            page = QWidget()
            lay = QVBoxLayout(page)
            lab = QLabel("Friedman needs d\u03b1/dt at the same conversions and heating rates as "
                         "the temperatures.\n\nEither paste measured d\u03b1/dt in the right-hand "
                         "grid, or leave that grid empty and let the program take d\u03b1/dT from "
                         "your temperature table (which needs at least two conversions).")
            lab.setObjectName("muted")
            lab.setAlignment(Qt.AlignCenter)
            lab.setWordWrap(True)
            lay.addWidget(lab, 1)
            return page

        head2 = QLabel("d\u03b1/dt used (1/min) at each heating rate \u03b2 (\u00b0C/min)")
        head2.setObjectName("h2")
        drows = [[f"{b:g}"] + [f"{v:.4g}" for v in row]
                 for b, row in zip(self.betas, self.result["friedman_dadt"])]
        work = make_table(["\u03b2"] + [f"\u03b1={a:g}" for a in self.alphas], drows,
                          font_px=11, row_px=19)
        work.setMaximumWidth(420)
        box = QWidget()
        bl = QVBoxLayout(box)
        bl.setContentsMargins(0, 6, 0, 0)
        bl.setSpacing(3)
        bl.addWidget(head2)
        bl.addWidget(work)
        return self._method_tab("friedman", "Friedman", extra=box)

    def export_csv(self, path):
        """Write the multi result: one row per conversion, a column group per method.

        Each method contributes its fitted slope, intercept, R squared and the
        activation energy that follows from the slope, so the file carries the
        fit itself and not only its result.  A trailing mean row gives the
        average Ea over the conversions, the same number the Summary shows.
        """
        if not self.result:
            raise ValueError("nothing to export: the multi heating rate analysis has not run")
        keys = [k for k in ("kas", "fwo", "iterative", "friedman") if k in self.result]
        labels = {"kas": "KAS", "fwo": "FWO", "iterative": "Iterative", "friedman": "Friedman"}
        header = ["alpha"]
        for k in keys:
            header += [f"{labels[k]}_slope", f"{labels[k]}_intercept", f"{labels[k]}_R2",
                       f"{labels[k]}_Ea_kJ_per_mol"]
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.writer(fh)
            w.writerow(header)
            for j, row in enumerate(self.result[keys[0]]):
                line = [f"{row['alpha']:g}"]
                for k in keys:
                    r = self.result[k][j]
                    line += [f"{r['slope']:.6f}", f"{r['intercept']:.6f}",
                             f"{r['r2']:.6f}", f"{r['ea_kj']:.6f}"]
                w.writerow(line)
            w.writerow([])
            w.writerow(["mean_Ea_kJ_per_mol"] + [f"{self.result[k + '_mean']:.6f}" for k in keys])
        return path

    def _export(self):
        if not self.result:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save results", "multi_heating_rate_results.csv",
                                              "CSV files (*.csv)")
        if not path:
            return
        self.export_csv(path)
        QMessageBox.information(self, APP_TITLE, f"Saved to\n{path}")


# --------------------------------------------------------------------------
# multi heating rate page
# --------------------------------------------------------------------------

SOURCE_BETAS = [5.0, 10.0, 15.0, 20.0]


def _number(text):
    return float(str(text).strip().replace(",", "."))


# The example rows the Source page starts with and the multi page runs when no
# file has been loaded.  They are one first-order reaction (Ea = 170 kJ/mol, the
# same activation energy the workbook example is documented with) at four heating
# rates, so the four runs agree with each other and the multi-rate methods return
# a straight line near 170 instead of a curve.  The original demo rows read from
# the 'Free Model methods' workbook are not in the archive; the earlier rebuild
# kept its temperature ranges but regenerated each run on its own, which made the
# four runs mutually inconsistent: their KAS climbed 114.7 to 120.1 with a mean
# of 118.8, and that curve was mistaken for a user's own result.
SOURCE_EXAMPLE = [
    [  # one run, (T in degC, W)
        (135.3, 98.86), (136.9, 98.86), (138.4, 98.85), (140.0, 98.84), (141.5, 98.82),
        (143.1, 98.81), (144.6, 98.79), (146.2, 98.76), (147.7, 98.73), (149.3, 98.70),
        (150.8, 98.66), (152.4, 98.61), (153.9, 98.56), (155.5, 98.49), (157.0, 98.41),
        (158.6, 98.31), (160.1, 98.20), (161.7, 98.07), (163.2, 97.92), (164.8, 97.74),
        (166.3, 97.53), (167.9, 97.29), (169.4, 97.01), (171.0, 96.69), (172.5, 96.31),
        (174.1, 95.89), (175.6, 95.41), (177.2, 94.86), (178.7, 94.25), (180.3, 93.57),
        (181.8, 92.82), (183.4, 92.00), (184.9, 91.12), (186.5, 90.18), (188.0, 89.19),
        (189.6, 88.18), (191.1, 87.16), (192.7, 86.16), (194.2, 85.20), (195.8, 84.30),
        (197.3, 83.49), (198.9, 82.80), (200.4, 82.22), (202.0, 81.77), (203.5, 81.44),
        (205.1, 81.21), (206.6, 81.06), (208.2, 80.97), (209.7, 80.93)
    ],
    [  # one run, (T in degC, W)
        (140.8, 98.59), (142.4, 98.59), (144.0, 98.58), (145.5, 98.57), (147.1, 98.55),
        (148.7, 98.54), (150.2, 98.52), (151.8, 98.50), (153.3, 98.47), (154.9, 98.44),
        (156.5, 98.40), (158.0, 98.36), (159.6, 98.30), (161.2, 98.24), (162.7, 98.17),
        (164.3, 98.08), (165.8, 97.98), (167.4, 97.86), (169.0, 97.72), (170.5, 97.55),
        (172.1, 97.36), (173.7, 97.14), (175.2, 96.88), (176.8, 96.59), (178.3, 96.25),
        (179.9, 95.86), (181.5, 95.42), (183.0, 94.92), (184.6, 94.37), (186.2, 93.74),
        (187.7, 93.05), (189.3, 92.30), (190.8, 91.48), (192.4, 90.61), (194.0, 89.68),
        (195.5, 88.72), (197.1, 87.73), (198.7, 86.75), (200.2, 85.78), (201.8, 84.87),
        (203.3, 84.01), (204.9, 83.25), (206.5, 82.60), (208.0, 82.06), (209.6, 81.64),
        (211.2, 81.33), (212.7, 81.11), (214.3, 80.97), (215.8, 80.89), (217.4, 80.85)
    ],
    [  # one run, (T in degC, W)
        (144.1, 98.32), (145.8, 98.31), (147.5, 98.30), (149.2, 98.29), (150.9, 98.27),
        (152.6, 98.25), (154.3, 98.23), (156.0, 98.21), (157.7, 98.18), (159.4, 98.14),
        (161.1, 98.10), (162.8, 98.04), (164.5, 97.98), (166.1, 97.91), (167.8, 97.82),
        (169.5, 97.71), (171.2, 97.58), (172.9, 97.43), (174.6, 97.26), (176.3, 97.05),
        (178.0, 96.81), (179.7, 96.53), (181.4, 96.20), (183.1, 95.83), (184.8, 95.39),
        (186.5, 94.90), (188.1, 94.33), (189.8, 93.70), (191.5, 93.00), (193.2, 92.22),
        (194.9, 91.37), (196.6, 90.45), (198.3, 89.48), (200.0, 88.47), (201.7, 87.45),
        (203.4, 86.42), (205.1, 85.43), (206.8, 84.49), (208.5, 83.65), (210.2, 82.91),
        (211.8, 82.29), (213.5, 81.81), (215.2, 81.46), (216.9, 81.21), (218.6, 81.05),
        (220.3, 80.96), (222.0, 80.91)
    ],
    [  # one run, (T in degC, W)
        (146.5, 98.32), (148.3, 98.31), (150.1, 98.30), (151.9, 98.28), (153.7, 98.27),
        (155.5, 98.25), (157.3, 98.23), (159.1, 98.20), (160.8, 98.16), (162.6, 98.12),
        (164.4, 98.07), (166.2, 98.01), (168.0, 97.94), (169.8, 97.85), (171.6, 97.75),
        (173.4, 97.63), (175.2, 97.48), (177.0, 97.30), (178.8, 97.09), (180.5, 96.85),
        (182.3, 96.56), (184.1, 96.22), (185.9, 95.83), (187.7, 95.37), (189.5, 94.85),
        (191.3, 94.25), (193.1, 93.58), (194.9, 92.83), (196.7, 92.00), (198.5, 91.09),
        (200.2, 90.11), (202.0, 89.09), (203.8, 88.02), (205.6, 86.95), (207.4, 85.89),
        (209.2, 84.89), (211.0, 83.97), (212.8, 83.16), (214.6, 82.48), (216.4, 81.95),
        (218.2, 81.55), (219.9, 81.28), (221.7, 81.10), (223.5, 81.00), (225.3, 80.95)
    ],
]


class SourceStore:
    """The one copy of the source data, shared by the source, single and multi pages.

    Nothing is copied from page to page: both calculation pages read this object
    when they run, and version changes whenever the data or a setting does, so a
    page that is out of date refreshes instead of showing a stale copy.
    """

    def __init__(self):
        # the program opens on the user's own sheet, compiled into it, so there is
        # a file to read nothing of and nothing beside the exe to lose
        self.runs = [{"beta": b, "rows": list(r), "alpha": None, "sheet": DEFAULT_NAME}
                     for b, r in zip(DEFAULT_BETAS, DEFAULT_ROWS)]
        self.default_sheet = True
        # the synthetic example is still in the code as a fallback, and is no
        # longer what opens
        self.example = False
        # sheets the last file carried that could not be read, named in full
        self.skipped_sheets: list[str] = []
        # alpha and dalpha/dt columns the last file carried, which were not read
        self.ignored_columns: list[str] = []
        self.current = 0
        self.smooth = True
        self.window = 9
        self.fit_window = False
        self.fit_lo = 0.05
        self.fit_hi = 0.95
        self.version = 0

    def source_name(self):
        """How the data on screen is named, wherever a screen names it."""
        if self.default_sheet:
            return f"the default sheet, {DEFAULT_NAME}"
        if self.example:
            return "example data, no file loaded"
        return "the loaded file"

    def touch(self):
        self.version += 1

    def loaded_runs(self):
        return [(i, r) for i, r in enumerate(self.runs) if len(r["rows"]) >= 3]

    def has_data(self):
        return bool(self.loaded_runs())

    def selected(self):
        runs = self.loaded_runs()
        if not runs:
            return None
        if self.current not in [i for i, _ in runs]:
            self.current = runs[0][0]
        return self.runs[self.current]

    def smoothing_clause(self, points):
        if self.smooth:
            return (f"W smoothed before differentiating (Savitzky-Golay quadratic, "
                    f"window {self.window} of {points} points)")
        return "raw weights, no smoothing"

    def single_pairs(self):
        """(pairs, run result, run) for the selected run, or (None, None, None)."""
        run = self.selected()
        if run is None:
            return None, None, None
        rows = run["rows"]
        given = run.get("alpha")
        res = core.source_run([r[0] for r in rows], [r[1] for r in rows], run["beta"],
                              smooth=self.smooth, window=self.window, alpha=given)
        pairs = [(t, a) for (t, w), a in zip(rows, res["alpha"])]
        if self.fit_window:
            pairs = [(t, a) for t, a in pairs if self.fit_lo <= a <= self.fit_hi]
        return pairs, res, run

    def single_note(self):
        pairs, res, run = self.single_pairs()
        if res is None:
            return ""
        if self.default_sheet:
            source = f"Default sheet {DEFAULT_NAME}, run {self.current + 1}"
        elif self.example:
            source = "Example data, no file loaded"
        else:
            source = f"Source: run {self.current + 1}"
        bits = [f"{source}, \u03b2 {run['beta']:g} \u00b0C/min, "
                f"{res['points']} rows, {self.smoothing_clause(res['points'])}"]
        if self.fit_window:
            bits.append(f"fit window \u03b1 {self.fit_lo:g} to {self.fit_hi:g}: "
                        f"{len(pairs)} of {res['points']} points used")
        else:
            bits.append("no fit window, every row used")
        return "  \u00b7  ".join(bits)

    def multi_grids(self, alphas):
        """(betas, temperature rows, rate rows, points) for every run with data."""
        runs = self.loaded_runs()
        if not runs:
            return None, None, None, None
        if len(runs) < 2:
            raise ValueError(
                "the multiple heating rate page needs at least two runs at different "
                f"heating rates, and the source has {len(runs)}")
        betas, temps, rates, points = [], [], [], 0
        for i, run in runs:
            g = core.run_to_grid(alphas, [x[0] for x in run["rows"]],
                                 [x[1] for x in run["rows"]], run["beta"],
                                 smooth=self.smooth, window=self.window,
                                 alpha=run.get("alpha"))
            missing = [a for a, v in zip(alphas, g["temps"]) if v is None]
            if missing:
                raise ValueError(
                    f"run \u03b2 = {run['beta']:g}: its data does not cover \u03b1 = "
                    + ", ".join(f"{a:g}" for a in missing))
            betas.append(run["beta"])
            temps.append([f"{v:.3f}" for v in g["temps"]])
            rates.append([f"{v:.6g}" for v in g["rates"]])
            points = max(points, g["points"])
        return betas, temps, rates, points

    def multi_note(self, n_runs, points):
        betas = [f"{r['beta']:g}" for _, r in self.loaded_runs()]
        if self.default_sheet:
            source = f"Default sheet {DEFAULT_NAME}, {n_runs} runs"
        elif self.example:
            source = "Example data, no file loaded"
        else:
            source = f"Source: {n_runs} run{'s' if n_runs != 1 else ''}"
        return (f"{source} (\u03b2 {', '.join(betas)} \u00b0C/min), "
                f"{self.smoothing_clause(points)} per run")


class SourcePage(QWidget):
    def __init__(self, go_home, send_multi, send_single, store=None, parent=None):
        super().__init__(parent)
        self.setObjectName("page")
        self.send_multi = send_multi
        self.send_single = send_single
        self.multi_page = None
        self.single_page = None
        self._updating = False
        self.store = store if store is not None else SourceStore()

        outer = QVBoxLayout(self)
        outer.setContentsMargins(22, 14, 22, 14)
        outer.setSpacing(10)

        head = QHBoxLayout()
        back = QPushButton("\u2190  Back")
        back.clicked.connect(go_home)
        head.addWidget(back)
        title = QLabel("Source data")
        title.setObjectName("h1")
        head.addSpacing(10)
        head.addWidget(title)
        head.addStretch(1)
        load = QPushButton("Load .xlsx or .csv")
        load.clicked.connect(self._load_file)
        head.addWidget(load)
        to_single = QPushButton("Open single heating rate")
        to_single.setToolTip("Both pages read this same source, so there is nothing to send: "
                             "this opens the page on the run shown here.")
        to_single.clicked.connect(self._send_to_single)
        head.addWidget(to_single)
        to_multi = QPushButton("Open multi heating rate")
        to_multi.setObjectName("accent")
        to_multi.setMinimumHeight(32)
        to_multi.clicked.connect(self._send_to_multi)
        head.addWidget(to_multi)
        outer.addLayout(head)
        self.status = QLabel("")
        self.status.setObjectName("muted")
        self.status.setWordWrap(True)
        outer.addWidget(self.status)

        card = card_frame()
        cv = QVBoxLayout(card)
        cv.setContentsMargins(14, 12, 14, 12)
        cv.setSpacing(6)

        row = QHBoxLayout()
        row.setSpacing(8)
        row.addWidget(QLabel("Run:"))
        self.run_box = QComboBox()
        self.run_box.setMinimumWidth(190)
        self.run_box.currentIndexChanged.connect(self._switch_run)
        row.addWidget(self.run_box)
        row.addWidget(QLabel("\u03b2 (\u00b0C/min):"))
        # the heating rate is picked from the rates the loaded runs carry, not typed:
        # choosing one selects that run, the same as the Run list beside it
        self.beta_box = QComboBox()
        self.beta_box.setFixedWidth(90)
        self.beta_box.setToolTip("The heating rates the loaded runs carry.  Choosing one "
                                 "selects that run, the same as the Run list above.")
        self.beta_box.currentIndexChanged.connect(self._beta_picked)
        row.addWidget(self.beta_box)
        add = QPushButton("Add row")
        add.clicked.connect(lambda: self.table.insertRow(self.table.rowCount()))
        row.addWidget(add)
        remove = QPushButton("Remove row")
        remove.clicked.connect(self._remove_row)
        row.addWidget(remove)
        clear = QPushButton("Clear run")
        clear.clicked.connect(self._clear_run)
        row.addWidget(clear)
        row.addStretch(1)
        self.summary = QLabel("")
        self.summary.setObjectName("muted")
        cv.addLayout(row)

        sm_row = QHBoxLayout()
        sm_row.setSpacing(8)
        self.smooth_check = QCheckBox("Smooth W before differentiating")
        self.smooth_check.setChecked(True)
        self.smooth_check.setToolTip(
            "Savitzky-Golay quadratic through a moving window.  \u03b1 and d\u03b1/dt are "
            "then taken from the smoothed weight, so the temperature at each conversion "
            "shifts a little.  Untick to use your raw weights.")
        self.smooth_check.toggled.connect(self._smooth_changed)
        sm_row.addWidget(self.smooth_check)
        sm_row.addWidget(QLabel("window"))
        self.window_box = QComboBox()
        for w in (5, 7, 9, 11, 15, 21):
            self.window_box.addItem(str(w))
        self.window_box.setCurrentText("9")
        self.window_box.setFixedWidth(62)
        self.window_box.currentIndexChanged.connect(self._smooth_changed)
        sm_row.addWidget(self.window_box)
        sm_row.addWidget(QLabel("points"))
        self.smooth_state = QLabel("")
        self.smooth_state.setObjectName("muted")
        sm_row.addWidget(self.smooth_state)
        sm_row.addStretch(1)
        sm_row.addWidget(self.summary)
        cv.addLayout(sm_row)

        fw_row = QHBoxLayout()
        fw_row.setSpacing(8)
        self.fit_check = QCheckBox("Fit window \u03b1")
        self.fit_check.setToolTip("Used by the single heating rate page: fit only the rows whose "
                                  "conversion lies inside this window.  The multiple heating "
                                  "rate page reads every run at the conversions on its grid.")
        self.fit_check.toggled.connect(self._fit_changed)
        fw_row.addWidget(self.fit_check)
        self.fit_lo = QLineEdit("0.05")
        self.fit_lo.setFixedWidth(54)
        self.fit_hi = QLineEdit("0.95")
        self.fit_hi.setFixedWidth(54)
        fw_row.addWidget(self.fit_lo)
        fw_row.addWidget(QLabel("to"))
        fw_row.addWidget(self.fit_hi)
        self.fit_state = QLabel("")
        self.fit_state.setObjectName("muted")
        fw_row.addWidget(self.fit_state)
        fw_row.addStretch(1)
        self.fit_lo.editingFinished.connect(self._fit_changed)
        self.fit_hi.editingFinished.connect(self._fit_changed)
        cv.addLayout(fw_row)

        hint = QLabel("Paste two columns, T (\u00b0C) and W, straight from Excel, or load a workbook. "
                      "\u03b1 = (W1 \u2212 W)/(W1 \u2212 Wf) from the first and last weight, and "
                      "d\u03b1/dt = \u0394\u03b1/\u0394t with \u0394t = \u0394T/\u03b2. "
                      "Both are computed, not typed, and are hidden until you tick the box below. "
                      "A workbook's own \u03b1 or d\u03b1/dt columns are ignored: W is the input.")
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        cv.addWidget(hint)

        # the computed columns are shown by default: the Data tab opens with every
        # column it has, not with two of them, and this box takes them away
        self.show_derived = QCheckBox("Show derived columns on the Data tab")
        self.show_derived.setToolTip("Show \u03b1 and d\u03b1/dt beside T and W on the Data tab.  "
                                     "The source table above stays raw, T and W only.  They are "
                                     "computed from T and W either way, and every analysis uses "
                                     "them whether they are shown or not.")
        self.show_derived.setChecked(False)
        self.show_derived.toggled.connect(self._derived_toggled)
        cv.addWidget(self.show_derived)
        # the window that holds both tables sets this, so one box drives both
        self.on_derived_change = None

        self.table = PasteTable(24, 4)
        self.table.setHorizontalHeaderLabels(["T (\u00b0C)", "W", "\u03b1", "d\u03b1/dt (1/min)"])
        self.table.verticalHeader().setVisible(True)
        self.table.verticalHeader().setDefaultSectionSize(22)
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.table.setStyleSheet("QTableWidget { font-size: 12px; }")
        self.table.itemChanged.connect(self._on_edit)
        cv.addWidget(self.table, 1)
        outer.addWidget(card, 1)

        foot = QLabel("Both pages read this one source: the single heating rate page uses the run "
                      "shown here, the multiple heating rate page uses every run with data. Nothing "
                      "is copied from page to page, so nothing can go stale.")
        foot.setObjectName("muted")
        foot.setWordWrap(True)
        outer.addWidget(foot)

        # every column on show when the program opens, in this table and on the
        # Data tab; the box takes them away again
        self.show_derived.setChecked(True)
        self._set_derived_visible(True)
        self._rebuild_run_box()
        self._load_run(0)

    # ---- the computed columns

    def _set_derived_visible(self, on):
        """This table is the raw source, so it shows T and W and nothing else.

        The computed columns belong to the Data tab, where Show derived columns
        governs them; they are never shown here."""
        for col in (2, 3):
            self.table.setColumnHidden(col, True)

    def _derived_toggled(self, on):
        self._set_derived_visible(on)
        if self.on_derived_change is not None:
            self.on_derived_change(on)

    # ---- runs

    # the run list lives in the store, so both calculation pages see the same one
    @property
    def runs(self):
        return self.store.runs

    @runs.setter
    def runs(self, value):
        self.store.runs = value
        self.store.touch()

    @property
    def current(self):
        return self.store.current

    @current.setter
    def current(self, value):
        self.store.current = value
        self.store.touch()


    def _rebuild_beta_box(self):
        """The rates the loaded runs carry, one entry each, with the run on show selected."""
        self._updating = True
        self.beta_box.clear()
        # only the runs that carry data: an emptied run slot keeps its rate but has
        # nothing to select, and the analyses do not read it either
        loaded = [run for _i, run in self.store.loaded_runs()] or list(self.runs)
        seen = []
        for run in loaded:
            b = run["beta"]
            if all(abs(b - s) > 1e-9 for s in seen):
                seen.append(b)
                self.beta_box.addItem(f"{b:g}", b)
        if self.runs:
            cur = self.runs[self.current]["beta"]
            for k in range(self.beta_box.count()):
                if abs(float(self.beta_box.itemData(k)) - cur) < 1e-9:
                    self.beta_box.setCurrentIndex(k)
                    break
        self._updating = False

    def _beta_picked(self, index):
        """Choosing a heating rate selects the run that carries it."""
        if self._updating or index < 0:
            return
        try:
            beta = float(self.beta_box.itemData(index))
        except (TypeError, ValueError):
            return
        for i, run in enumerate(self.runs):
            if abs(run["beta"] - beta) < 1e-9:
                if i != self.current:
                    self._store_run()
                    self.current = i
                    self._load_run(i)
                    self._rebuild_run_box()
                return

    def _rebuild_run_box(self):
        self._updating = True
        self.run_box.clear()
        for i, run in enumerate(self.runs):
            n = len(run["rows"])
            self.run_box.addItem(f"Run {i + 1}  \u00b7  \u03b2 = {run['beta']:g}  ({n} rows)")
        self.run_box.setCurrentIndex(self.current)
        self._updating = False
        self._rebuild_beta_box()

    def _switch_run(self, index):
        if self._updating or index < 0:
            return
        self._store_run()
        self.current = index
        self._load_run(index)

    def _store_run(self):
        try:
            self.runs[self.current]["rows"] = self._rows()
        except ValueError:
            pass

    def _load_run(self, index):
        run = self.runs[index]
        self._updating = True
        self.table.clearContents()
        self.table.setRowCount(max(len(run["rows"]) + 2, 12))
        for r, (t, w) in enumerate(run["rows"]):
            self.table.setItem(r, 0, QTableWidgetItem(f"{t:g}"))
            # a sheet that carries α has no weight: the cell stays empty rather
            # than being filled with a number the file does not contain
            self.table.setItem(r, 1, QTableWidgetItem("" if w is None else f"{w:g}"))
        self._updating = False
        self._rebuild_beta_box()
        self._refresh()

    def _clear_run(self):
        self.runs[self.current]["rows"] = []
        self._load_run(self.current)
        self._rebuild_run_box()

    def _remove_row(self):
        row = self.table.currentRow()
        if row < 0:
            row = self.table.rowCount() - 1
        self.table.removeRow(row)
        self._refresh()

    def _rows(self):
        out = []
        for r in range(self.table.rowCount()):
            t = self.table.item(r, 0)
            w = self.table.item(r, 1)
            ts = t.text().strip() if t else ""
            ws = w.text().strip() if w else ""
            if not ts and not ws:
                continue
            if not ts:
                raise ValueError(f"row {r + 1}: T is needed")
            if not ws:
                if self.runs[self.current].get("alpha"):
                    out.append((_number(ts), None))
                    continue
                raise ValueError(f"row {r + 1}: both T and W are needed")
            out.append((_number(ts), _number(ws)))
        return out

    def _smooth_params(self):
        """(smooth, window) as chosen on the page, written through to the store."""
        try:
            window = int(self.window_box.currentText())
        except (ValueError, AttributeError):
            window = 9
        smooth = bool(self.smooth_check.isChecked())
        if (self.store.smooth, self.store.window) != (smooth, window):
            self.store.smooth, self.store.window = smooth, window
            self.store.touch()
        return smooth, window

    def _smooth_changed(self, *args):
        self._smooth_params()
        self._refresh()

    def _fit_changed(self, *args):
        on = bool(self.fit_check.isChecked())
        self.fit_lo.setEnabled(on)
        self.fit_hi.setEnabled(on)
        try:
            lo = float(self.fit_lo.text().replace(",", "."))
            hi = float(self.fit_hi.text().replace(",", "."))
        except ValueError:
            self.fit_state.setText("the window must be two numbers")
            return
        if not 0 <= lo < hi <= 1:
            self.fit_state.setText("the window must run from a lower to a higher \u03b1 "
                                   "between 0 and 1")
            return
        self.store.fit_window, self.store.fit_lo, self.store.fit_hi = on, lo, hi
        self.store.touch()
        pairs, res, run = self.store.single_pairs()
        if on and res is not None:
            self.fit_state.setText(f"{len(pairs)} of {res['points']} rows inside it")
        else:
            self.fit_state.setText("off: the single page fits every row" if not on else "")

    def _smoothing_note(self, res):
        if res.get("w1") is None:
            return ("Conversion \u03b1 read from the file; d\u03b1/dt = \u0394\u03b1/\u0394t with "
                    "\u0394t = \u0394T/\u03b2.  No weight column was needed or used.")
        if not res.get("smooth"):
            return "No smoothing: your raw weights, exactly as entered."
        return (f"W smoothed before differentiating: Savitzky-Golay quadratic, "
                f"window {res['window']} of {res['points']} points, applied to the whole "
                f"trace.  \u03b1 and d\u03b1/dt come from the smoothed W; the two end "
                f"weights are kept exactly as measured (W1 {res['w1']:.4g}, "
                f"Wf {res['wf']:.4g}).")

    def _on_edit(self, item):
        if self._updating or item.column() > 1:
            return
        self._refresh()

    def _refresh(self):
        if self._updating:
            return
        self._updating = True
        try:
            rows = self._rows()
            if len(rows) < 3:
                self.summary.setText("Enter at least three rows of T and W.")
                return
            smooth, window = self._smooth_params()
            given = self.runs[self.current].get("alpha") if self.runs else None
            if any(w is None for _, w in rows):
                if not given or len(given) < len(rows):
                    raise ValueError(
                        "this run's \u03b1 came from the file, so its weight column is "
                        "empty: edit T only, or clear the run and paste T and W")
                weights = None
                given = list(given[:len(rows)])
            else:
                weights = [r[1] for r in rows]
                given = None
            res = core.source_run([r[0] for r in rows], weights,
                                  self.runs[self.current]["beta"],
                                  smooth=smooth, window=window, alpha=given)
            self.last_run = res
            self.store.touch()
            for i, (a, d) in enumerate(zip(res["alpha"], res["dadt"])):
                for col, val in ((2, a), (3, d)):
                    text = "" if val is None else f"{val:.6g}"
                    cell = self.table.item(i, col)
                    if cell is None:
                        cell = QTableWidgetItem()
                        cell.setFlags(cell.flags() & ~Qt.ItemIsEditable)
                        self.table.setItem(i, col, cell)
                    cell.setText(text)
            if res.get("w1") is None:
                self.summary.setText(
                    f"\u03b1 {res['alpha'][0]:.2f} to {res['alpha'][-1]:.2f}  "
                    f"{len(rows)} rows  (\u03b1 read from the file: this run has no weight column)")
            else:
                self.summary.setText(f"W1 {res['w1']:.4g}  Wf {res['wf']:.4g}  "
                                     f"\u03b1 {res['alpha'][0]:.2f} to {res['alpha'][-1]:.2f}  "
                                     f"{len(rows)} rows")
            if res.get("flat_rows"):
                self.summary.setText(self.summary.text()
                                     + "  (d\u03b1/dt blank at rows "
                                     + ", ".join(str(n) for n in res["flat_rows"][:6])
                                     + (", ..." if len(res["flat_rows"]) > 6 else "")
                                     + ": T does not rise there)")
            if res.get("smooth"):
                self.smooth_state.setText(
                    f"applied to {res['points']} points")
            else:
                self.smooth_state.setText("off: raw weights")
        except Exception as exc:      # noqa: BLE001
            self.summary.setText(str(exc))
        finally:
            self._updating = False

    # ---- files and sending

    def _load_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open source data", "",
            "Data files (*.xlsx *.xlsm *.csv *.txt);;All files (*)")
        if not path:
            return
        err = self.load_path(path)
        if err:
            QMessageBox.warning(self, APP_TITLE, err)

    def load_path(self, path):
        """Read one file into the runs.  Returns "" on success, else the message."""
        try:
            runs = read_source_file(path)
        except SourceFileError as exc:
            return f"Could not read that file:\n\n{exc}"
        except Exception as exc:      # noqa: BLE001
            return f"Could not read that file:\n\n{exc}"
        if not runs:
            return "No columns of T and W were found in that file."
        self._adopt(runs)
        return ""

    def _adopt(self, runs):
        while len(self.runs) < len(runs):
            self.runs.append({"beta": SOURCE_BETAS[len(self.runs) % 4], "rows": [],
                              "alpha": None, "sheet": None})
        for i, run in enumerate(runs):
            kept = self.runs[i]["beta"] if i < len(self.runs) else SOURCE_BETAS[i % 4]
            self.runs[i] = {"beta": run["beta"] if run["beta"] else kept,
                            "rows": run["rows"],
                            "alpha": run.get("alpha"),
                            "sheet": run.get("sheet"),
                            "dsc": run.get("dsc"),
                            "dsc_header": run.get("dsc_header"),
                            "dsc_column": run.get("dsc_column")}
        # runs beyond the ones in the file are emptied, so no example rows are
        # left behind looking like part of his data
        for i in range(len(runs), len(self.runs)):
            self.runs[i] = {"beta": self.runs[i]["beta"], "rows": [], "alpha": None,
                            "sheet": None, "dsc": None, "dsc_header": None,
                            "dsc_column": None}
        self.store.skipped_sheets = list(runs[0].get("skipped") or []) if runs else []
        self.store.ignored_columns = list(runs[0].get("ignored") or []) if runs else []
        self.store.example = False
        self.store.default_sheet = False
        self.current = 0
        self._rebuild_run_box()
        self._load_run(0)

    def _send_to_multi(self):
        try:
            self._store_run()
            self.store.touch()
            if not self.store.has_data():
                raise ValueError("no run has data yet")
            self.send_multi()
        except Exception as exc:      # noqa: BLE001
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("Cannot open the multi page: " + str(exc))

    def _send_to_single(self):
        try:
            self._store_run()
            self.store.touch()
            if not self.store.has_data():
                raise ValueError("no run has data yet")
            self.send_single()
        except Exception as exc:      # noqa: BLE001
            self.status.setStyleSheet("color: #b91c1c;")
            self.status.setText("Cannot open the single page: " + str(exc))


# --------------------------------------------------------------------------
# main window
# --------------------------------------------------------------------------

def layouttest(out_dir: str) -> int:
    """Drive every divider to its extremes and record what happens.

    Used to check a built program without clicking:
        "TGA Workbench.exe" --layouttest C:\\path\\out
    Writes layout.txt and one PNG per extreme beside it.
    """
    import os
    from PySide6.QtCore import QPoint
    from PySide6.QtTest import QTest
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg

    app = QApplication.instance() or QApplication(sys.argv[:1])
    os.makedirs(out_dir, exist_ok=True)
    win = WorkspaceWindow()
    win.resize(1280, 820)
    win.show()

    def pump(n=8):
        for _ in range(n):
            app.processEvents()

    def chart_state(canvas):
        fig = canvas.figure
        fig.canvas.draw()
        bb = fig.get_tightbbox(fig.canvas.get_renderer())
        w, h = fig.get_size_inches()
        inside = (bb.x0 > -0.02 and bb.y0 > -0.02
                  and bb.x1 < w + 0.02 and bb.y1 < h + 0.02)
        return inside, (bb.x0, bb.y0, bb.x1, bb.y1, w, h)

    def drag_handle(handle, dx, dy):
        point = handle.rect().center()
        QTest.mousePress(handle, Qt.LeftButton, Qt.NoModifier, point)
        QTest.mouseMove(handle, point + QPoint(dx, dy))
        QTest.mouseRelease(handle, Qt.LeftButton, Qt.NoModifier, point + QPoint(dx, dy))
        pump()

    def grip(pane, dx, dy):
        drag_handle(pane.grip, dx, dy)
        drag_handle(pane.grip, dx, dy)      # twice, so it really reaches the stop

    def edge(split, dx, dy):
        drag_handle(split.handle(1), dx, dy)
        drag_handle(split.handle(1), dx, dy)

    lines = [f"window {win.width()}x{win.height()}"]
    voids = []

    def void_of(pane):
        """Empty height left in the card below the content, in pixels.

        The table and chart, whatever sits under them, and the divider between
        must add up to the card's height; anything left over is an empty band.
        """
        top_h = (pane.vsplit.widget(0).height() if pane.vsplit is not None
                 else pane.hsplit.height())
        strip = pane.bottom_widget
        used = strip.sizeHint().height() if pane._hint_only else strip.height()
        gap = 0 if pane.vsplit is None else pane.vsplit.handleWidth()
        return max(0, pane.height() - top_h - used - gap)

    def report(pane, label, tag):
        canvases = pane.findChildren(FigureCanvasQTAgg)
        canvas = canvases[0]
        inside, bb = chart_state(canvas)
        holder = pane.vsplit.widget(0) if pane.vsplit is not None else pane.hsplit.widget(0)
        tables = holder.findChildren(QTableWidget)
        table = tables[0] if tables else holder
        bars = ""
        if tables:
            bars = (("v" if table.verticalScrollBar().isVisible() else "-")
                    + ("h" if table.horizontalScrollBar().isVisible() else "-"))
        void = void_of(pane)
        voids.append((void, label))
        lines.append(f"{label}: table {table.width()}x{table.height()}, "
                     f"chart {canvas.width()}x{canvas.height()}, labels inside={inside}, "
                     f"unfilled band {void} px, "
                     f"figure {bb[4]:.2f}x{bb[5]:.2f} in, tight bbox "
                     f"{bb[0]:.2f},{bb[1]:.2f} to {bb[2]:.2f},{bb[3]:.2f} in, "
                     f"scrollbars {bars}")
        win.grab().save(os.path.join(out_dir, f"{tag}.png"))

    def exercise(page_name, tabs, tag_prefix):
        for index in range(tabs.count()):
            tabs.setCurrentIndex(index)
            pump()
            panes = tabs.widget(index).findChildren(TwoAxisPane)
            if not panes:
                continue
            pane = panes[0]
            name = f"{page_name} {tabs.tabText(index)}"
            corners = ((-700, -700, "1 table small and short"),
                       (-700, 700, "2 table small and tall"),
                       (700, -700, "3 table large and short"),
                       (700, 700, "4 table large and tall"))
            for dx, dy, corner in corners:
                grip(pane, dx, dy)
                number = corner.split()[0]
                report(pane, f"{name} corner {corner[2:]}",
                       f"{tag_prefix}-{index}-corner-{number}")
            edge(pane.hsplit, -700, 0)
            report(pane, f"{name} edge divider far left", f"{tag_prefix}-{index}-edge-left")
            edge(pane.hsplit, 700, 0)
            report(pane, f"{name} edge divider far right", f"{tag_prefix}-{index}-edge-right")
            if pane.vsplit is not None:
                edge(pane.vsplit, 0, -700)
                report(pane, f"{name} edge divider to the top", f"{tag_prefix}-{index}-edge-top")
                edge(pane.vsplit, 0, 700)
                report(pane, f"{name} edge divider to the bottom", f"{tag_prefix}-{index}-edge-bottom")
            else:
                report(pane, f"{name} edge divider to the top (no vertical divider: nothing "
                             f"below shares the height)", f"{tag_prefix}-{index}-edge-top")
                report(pane, f"{name} edge divider to the bottom (no vertical divider)",
                       f"{tag_prefix}-{index}-edge-bottom")

    win.grab().save(os.path.join(out_dir, "window.png"))
    lines.append(f"left column width {win.results.parent().widget(0).width()}, "
                 f"results {win.results.width()}x{win.results.height()}")

    win.analysis_box.setCurrentIndex(0)
    pump()
    win._run()
    pump()
    lines.append(f"single: tabs {[win.results.tabText(i) for i in range(win.results.count())]}")
    exercise("single", win.results, "single")

    win.analysis_box.setCurrentIndex(1)
    pump()
    win._run()
    pump()
    lines.append(f"multi: tabs {[win.results.tabText(i) for i in range(win.results.count())]}")
    exercise("multi", win.results, "multi")

    # the fitted lines, on and off, on the summary
    for i in range(win.results.count()):
        if win.results.tabText(i) == "Summary":
            win.results.setCurrentIndex(i)
            break
    pump()
    win.multi.trend_check.setChecked(True)
    pump(15)
    win.grab().save(os.path.join(out_dir, "summary-trend.png"))
    win.multi.trend_check.setChecked(False)
    pump()

    worst = max(voids) if voids else (0, "")
    lines.append(f"empty band: worst {worst[0]} px ({worst[1]}), "
                 f"states over 12 px: {sum(1 for v, _ in voids if v > 12)} of {len(voids)}")
    with open(os.path.join(out_dir, "layout.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


def pdftest(out_dir: str) -> int:
    """Click the lecture button and record what it opened.

    Used to check a built program without a person clicking:
        "TGA Workbench.exe" --pdftest C:\\path\\out
    Writes pdftest.txt and home-pdf.png beside it.
    """
    from PySide6.QtTest import QTest

    app = QApplication.instance() or QApplication(sys.argv[:1])
    os.makedirs(out_dir, exist_ok=True)
    win = WorkspaceWindow()
    win.resize(1280, 820)
    win.show()
    for _ in range(12):
        app.processEvents()

    path = bundled_file(PDF_NAME)
    beside = os.path.join(program_folder(), PDF_NAME)

    def digest(p):
        with open(p, "rb") as fh:
            return hashlib.sha256(fh.read()).hexdigest()

    lines = [f"program folder {program_folder()}",
             f"bundle folder {bundle_folder()}",
             f"resolved path {path}",
             f"file exists {os.path.exists(path)}",
             f"file size {os.path.getsize(path) if os.path.exists(path) else 0}",
             f"file sha256 {digest(path) if os.path.exists(path) else '(missing)'}"]
    if os.path.exists(beside):
        lines.append(f"a {PDF_NAME} also sits beside the program: size {os.path.getsize(beside)}, "
                     f"sha256 {digest(beside)}")
    else:
        lines.append(f"no {PDF_NAME} sits beside the program")
    lines.append(f"button label {win.lecture_btn.text()!r}")

    QTest.mouseClick(win.lecture_btn, Qt.LeftButton)
    for _ in range(12):
        app.processEvents()
    lines.append(f"status line after one click: {win.status.text()!r}")
    win.grab().save(os.path.join(out_dir, "window-pdf.png"))

    with open(os.path.join(out_dir, "pdftest.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


def presentationtest(out_dir: str) -> int:
    """Press Presentation and record what happened, without a person clicking.

    Used to check a built program without opening a viewer:
        "TGA Workbench.exe" --presentationtest C:\\path\\out
    Writes presentationtest.txt, window-presentation.png and header-row.png
    beside it.  The header strip is the row the parent asked to see: the
    Presentation button beside About, as the program draws it.
    """
    from PySide6.QtCore import QPoint, QRect
    from PySide6.QtTest import QTest

    import presentation

    app = QApplication.instance() or QApplication(sys.argv[:1])
    os.makedirs(out_dir, exist_ok=True)
    win = WorkspaceWindow()
    win.resize(1280, 820)
    win.show()
    for _ in range(12):
        app.processEvents()

    bar = win.findChild(QFrame, "topbar")
    buttons = [b.text() for b in bar.findChildren(QPushButton)] if bar else []
    deck = presentation.presentation_path()
    lines = [f"deck path {deck or '(missing)'}",
             f"deck size {os.path.getsize(deck) if deck else 0}",
             f"staged path {presentation.staged_path()}",
             f"buttons in the header, left to right: {buttons}",
             f"presentation button label {win.presentation_btn.text()!r}",
             f"status before the click: {win.status.text()!r}"]

    QTest.mouseClick(win.presentation_btn, Qt.LeftButton)
    for _ in range(12):
        app.processEvents()
    lines.append(f"status after the click: {win.status.text()!r}")
    staged = presentation.staged_path()
    lines.append(f"staged copy exists {os.path.exists(staged)}")
    lines.append(f"staged copy size {os.path.getsize(staged) if os.path.exists(staged) else 0}")

    shot = win.grab()
    shot.save(os.path.join(out_dir, "window-presentation.png"))
    if bar:
        top_left = bar.mapTo(win, QPoint(0, 0))
        # a few pixels more than the bar: the buttons sit low in it, and the
        # strip is meant to show them whole
        strip = shot.copy(QRect(top_left.x(), top_left.y(),
                                bar.width(), bar.height() + 12))
        strip.save(os.path.join(out_dir, "header-row.png"))

    with open(os.path.join(out_dir, "presentationtest.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


def selftest(out_path: str) -> int:
    """Run the example data through both analyses and write the key numbers.

    Used to check a built program without clicking anything:
        "TGA Workbench.exe" --selftest C:\\path\\out.txt
    """
    single = core.single_rate(EXAMPLE_T_C, EXAMPLE_ALPHA, EXAMPLE_BETA, EXAMPLE_TP)
    multi = core.multi_rate(EXAMPLE_ALPHAS, EXAMPLE_BETAS, EXAMPLE_TEMPS)
    lines = [
        f"single_model={single['overall'].model}",
        f"single_method={single['overall_method']}",
        f"single_r2={single['overall'].r2:.10f}",
        f"single_ea_kj={single['overall'].ea_kj:.6f}",
        f"single_a_per_min={single['overall'].a_factor:.6e}",
        f"thermo_tp_k={single['thermo']['tp_k']:.1f}",
        f"thermo_ds_j={single['thermo']['ds_j']:.4f}",
        f"thermo_dh_kj={single['thermo']['dh_kj']:.4f}",
        f"thermo_dg_kj={single['thermo']['dg_kj']:.4f}",
        f"kas_mean_kj={multi['kas_mean']:.6f}",
        f"fwo_mean_kj={multi['fwo_mean']:.6f}",
        f"iterative_mean_kj={multi['iterative_mean']:.6f}",
        f"kas_first_kj={multi['kas'][0]['ea_kj']:.6f}",
    ]
    if multi.get("friedman"):
        lines += [
            "--- v1.2 additions ---",
            f"friedman_route={multi['friedman_route']}",
            f"friedman_mean_kj={multi['friedman_mean']:.6f}",
            f"friedman_first_kj={multi['friedman'][0]['ea_kj']:.6f}",
            f"friedman_last_kj={multi['friedman'][-1]['ea_kj']:.6f}",
        ]
    src_temps, src_rates = [], []
    for beta, rows in zip(SOURCE_BETAS, SOURCE_EXAMPLE):
        g = core.run_to_grid(EXAMPLE_ALPHAS, [r[0] for r in rows], [r[1] for r in rows], beta)
        src_temps.append([round(v, 3) for v in g["temps"]])
        src_rates.append([round(v, 6) for v in g["rates"]])
    src = core.multi_rate(EXAMPLE_ALPHAS, SOURCE_BETAS, src_temps, src_rates)
    dt_max = max(abs(a - b) for r1, r2 in zip(src_temps, EXAMPLE_TEMPS) for a, b in zip(r1, r2))
    dr_max = max(abs(a - b) / b for r1, r2 in zip(src_rates, EXAMPLE_DADT) for a, b in zip(r1, r2))
    lines += [
        "--- v1.4: source chain, T and W read into the grids ---",
        f"v14_max_temp_diff_k={dt_max:.4f}",
        f"v14_max_rate_rel_diff={dr_max:.2e}",
        f"v14_kas_mean_kj={src['kas_mean']:.6f}",
        f"v14_fwo_mean_kj={src['fwo_mean']:.6f}",
        f"v14_iterative_mean_kj={src['iterative_mean']:.6f}",
        f"v14_friedman_mean_kj={src['friedman_mean']:.6f}",
    ]
    # ---- v2.0.2: the workbook layouts a real file arrives in
    # Each layout is written as a real .xlsx here and read back through the
    # same reader the page uses, so the build proves every shape it claims.
    import os
    import tempfile

    from kinetics import workbooks

    tmp = tempfile.mkdtemp(prefix="km-layouts-")
    made = workbooks.build_layout_fixtures(tmp)
    lines += ["--- v2.0.2: workbook layouts ---", f"xlsx_layouts={len(made)}"]
    for name, path in made:
        tag = name.replace(".xlsx", "")
        try:
            runs = workbooks.read_source_file(path)
        except workbooks.SourceFileError as exc:
            lines.append(f"xlsx_{tag}_refused={exc}")
            continue
        run = runs[0]
        first_t, first_w = run["rows"][0]
        lines.append(f"xlsx_{tag}_runs={len(runs)}")
        lines.append(f"xlsx_{tag}_rows={len(run['rows'])}")
        lines.append(f"xlsx_{tag}_first_tw={first_t:.1f},{first_w:.2f}")
    per_sheet = workbooks.read_source_file(os.path.join(tmp, "one_run_per_sheet.xlsx"))
    lines.append("xlsx_one_run_per_sheet_betas="
                 + ",".join(f"{r['beta']:g}" for r in per_sheet))
    # a workbook that carries its own alpha and dalpha/dt beside T and W: both are
    # ignored, alpha comes from W (the file's alpha starts at 0.31, W gives 0.0)
    wa = workbooks.read_source_file(os.path.join(tmp, "weights_and_alpha.xlsx"))[0]
    wa_res = core.source_run([r[0] for r in wa["rows"]], [r[1] for r in wa["rows"]],
                             wa["beta"], alpha=wa["alpha"])
    lines.append(f"xlsx_weights_and_alpha_alpha_from_file={wa['alpha'] is not None}")
    lines.append(f"xlsx_weights_and_alpha_alpha_first={wa_res['alpha'][0]:.4f}")
    lines.append(f"xlsx_weights_and_alpha_from_alpha={wa_res['from_alpha']}")
    lines.append(f"xlsx_weights_and_alpha_dadt_second={wa_res['dadt'][1]:.6f}")
    lines.append("xlsx_weights_and_alpha_ignored=" + (wa.get("ignored") or [""])[0])
    # four runs side by side in one sheet: every block read, each with its own
    # heating rate, and the multi-rate methods run on all four
    four = workbooks.read_source_file(os.path.join(tmp, "four_runs_side_by_side.xlsx"))
    lines.append(f"xlsx_four_blocks_runs={len(four)}")
    lines.append("xlsx_four_blocks_betas="
                 + ",".join(f"{r['beta']:g}" for r in four))
    lines.append("xlsx_four_blocks_rows="
                 + ",".join(str(len(r['rows'])) for r in four))
    lines.append("xlsx_four_blocks_first_t="
                 + ",".join(f"{r['rows'][0][0]:.1f}" for r in four))
    # a cell that is not a number must be named, not turned into one
    import openpyxl

    bad_path = os.path.join(tmp, "bad_cell.xlsx")
    bad = openpyxl.Workbook()
    bad_ws = bad.active
    bad_ws.title = "Bad"
    bad_ws["A2"], bad_ws["B2"] = "T (C)", "W (mg)"
    for i, (t, w) in enumerate(zip(*workbooks._sample(8))):
        bad_ws.cell(3 + i, 1, t)
        bad_ws.cell(3 + i, 2, w)
    bad_ws.cell(6, 2, "n/a")
    bad.save(bad_path)
    try:
        workbooks.read_source_file(bad_path)
        bad_msg = "no error"
    except workbooks.SourceFileError as exc:
        bad_msg = str(exc)
    lines.append(f"xlsx_bad_cell_message={bad_msg}")
    # the reported layout: four runs three columns apart in one sheet, the heating
    # rate in row 1, and an analysis table on a second sheet that cannot be read.
    # The table is named and skipped, and the four runs are read with their own
    # rates: 5, 10, 15, 20, not the neighbour's.
    apart = workbooks.read_source_file(
        os.path.join(tmp, "blocks_three_apart_and_analysis.xlsx"))
    lines.append(f"xlsx_blocks_three_apart_runs={len(apart)}")
    lines.append("xlsx_blocks_three_apart_betas="
                 + ",".join(f"{r['beta']:g}" for r in apart))
    lines.append("xlsx_blocks_three_apart_rows="
                 + ",".join(str(len(r['rows'])) for r in apart))
    lines.append(f"xlsx_blocks_three_apart_skipped={len(apart[0].get('skipped') or [])}")
    lines.append("xlsx_blocks_three_apart_skipped_message="
                 + ((apart[0].get("skipped") or [""])[0]))
    # ---- v3.0.8: the sheet the program opens with
    # it is compiled in, so the build proves both the data it carries and the
    # numbers the program shows before anything is loaded
    from kinetics.default_sheet import DEFAULT_BETAS, DEFAULT_ROWS
    lines.append("--- v3.0.8: the sheet the program opens with ---")
    lines.append("default_betas=" + ",".join(f"{b:g}" for b in DEFAULT_BETAS))
    lines.append("default_rows=" + ",".join(str(len(r)) for r in DEFAULT_ROWS))
    lines.append("default_first_tw=" + ",".join(f"{r[0][0]:g}/{r[0][1]:g}" for r in DEFAULT_ROWS))
    lines.append("default_last_tw=" + ",".join(f"{r[-1][0]:g}/{r[-1][1]:g}" for r in DEFAULT_ROWS))
    # ---- v3.0.17: the presentation that travels inside the program
    # The deck is a data file in the build, so the build proves it is there, how
    # big it is, how many slides and speaker notes it carries, and that it can be
    # copied out to a folder that outlives the program before it is opened.
    import zipfile

    import presentation

    lines.append("--- v3.0.17: the presentation inside the program ---")
    deck = presentation.presentation_path()
    lines.append(f"deck_found={bool(deck)}")
    lines.append(f"deck_name={DECK_FILE}")
    blob = b""
    if deck:
        with open(deck, "rb") as fh:
            blob = fh.read()
        with zipfile.ZipFile(deck) as zf:
            names = zf.namelist()
        slides = [n for n in names
                  if n.startswith("ppt/slides/slide") and n.endswith(".xml")]
        notes = [n for n in names
                 if n.startswith("ppt/notesSlides/notesSlide") and n.endswith(".xml")]
        lines.append(f"deck_slides={len(slides)}")
        lines.append(f"deck_note_slides={len(notes)}")
    lines.append(f"deck_bytes={len(blob)}")
    lines.append(f"deck_sha256={hashlib.sha256(blob).hexdigest() if blob else '(missing)'}")
    staged, problem = presentation.stage()
    lines.append(f"deck_staged_problem={problem or 'none'}")
    lines.append(f"deck_staged_name={os.path.basename(staged) if staged else '(none)'}")
    lines.append(f"deck_staged_matches="
                 f"{bool(staged) and os.path.getsize(staged) == len(blob)}")
    with open(out_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


# --------------------------------------------------------------------------
# the workspace: source and settings on the left, results in tabs on the right
# --------------------------------------------------------------------------

STATUS_COLOURS = {"ok": "#374151", "warn": "#92400e", "error": "#b91c1c"}


class WorkspaceWindow(QMainWindow):
    """One window for both analyses.

    The left column holds the source table and the settings that apply to the
    analysis on show; the right pane holds that analysis's results.  One Run
    button runs whichever analysis the tabs are showing and one line at the
    bottom of the window says what happened.  Single heating rate reads the
    selected run and nothing else; multi heating rate reads every loaded run.
    The left column states which of the two is in force.
    """

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle(APP_TITLE)
        self.resize(1420, 880)
        self.setMinimumSize(1180, 720)
        self.setStyleSheet(STYLE)

        self.store = SourceStore()
        self.source = SourcePage(lambda: None, lambda: None, lambda: None, self.store)
        self.source.on_derived_change = self._set_derived_columns
        self.single = SinglePage(lambda: None, self.store)
        self.multi = MultiPage(lambda: None, self.store)
        self.source.single_page = self.single
        self.source.multi_page = self.multi
        self._analysis = "single"
        self._loaded_name = ""
        self._multi_fig = None
        self._multi_plot_widget = None
        self._single_fig = None
        self._single_canvas = None
        self._single_plot_widget = None

        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        bar = QFrame()
        bar.setObjectName("topbar")
        bar.setFixedHeight(60)
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(24, 0, 16, 0)
        bl.setSpacing(12)
        brand = QLabel(APP_TITLE)
        brand.setObjectName("brand")
        bl.addWidget(brand)
        sub = QLabel("Thermogravimetric analysis")
        sub.setObjectName("brandsub")
        bl.addWidget(sub)
        bl.addStretch(1)
        self.lecture_btn = QPushButton(f"Lecture notes ({PDF_NAME})")
        self.lecture_btn.setObjectName("aboutbtn")
        self.lecture_btn.setCursor(Qt.PointingHandCursor)
        self.lecture_btn.clicked.connect(self._open_pdf)
        bl.addWidget(self.lecture_btn)
        self.presentation_btn = QPushButton("Presentation")
        self.presentation_btn.setObjectName("aboutbtn")
        self.presentation_btn.setCursor(Qt.PointingHandCursor)
        self.presentation_btn.setToolTip("The talk that ships with this program: "
                                         + DECK_FILE)
        self.presentation_btn.clicked.connect(self._open_presentation)
        bl.addWidget(self.presentation_btn)
        about = QPushButton("About")
        about.setObjectName("aboutbtn")
        about.setCursor(Qt.PointingHandCursor)
        about.clicked.connect(self._show_about)
        bl.addWidget(about)
        root.addWidget(bar)

        body = QSplitter(Qt.Horizontal)
        body.setChildrenCollapsible(False)
        body.addWidget(self._left_column())
        body.addWidget(self._results_pane())
        body.setStretchFactor(0, 0)
        body.setStretchFactor(1, 1)
        body.setSizes([408, 1010])
        root.addWidget(body, 1)

        self.status = QLabel("Ready.")
        self.status.setObjectName("statusline")
        self.status.setWordWrap(True)
        self.status.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Minimum)
        self.status.setMinimumHeight(self.status.fontMetrics().height() * 2 + 10)
        root.addWidget(self.status)

        self.setCentralWidget(central)
        self.source.run_box.currentIndexChanged.connect(lambda *a: self._fill_data())
        self.source.table.itemChanged.connect(lambda *a: self._fill_data())
        self._switch_analysis(0)
        self._fill_data()
        self._fill_input()
        # the sheet the program opens with is already loaded, so the analysis is
        # run once at startup: Export CSV, Save chart as PNG and Print this tab
        # all work without the user loading or pressing anything first
        QTimer.singleShot(0, self._run)

    # ---- the left column -------------------------------------------------

    def _left_column(self):
        col = QWidget()
        col.setObjectName("sidecol")
        outer = QVBoxLayout(col)
        outer.setContentsMargins(14, 12, 14, 10)
        outer.setSpacing(7)

        head = QLabel("Analysis")
        head.setObjectName("h2")
        outer.addWidget(head)
        self.analysis_box = QComboBox()
        self.analysis_box.addItems(["Single heating rate", "Multi heating rate"])
        self.analysis_box.currentIndexChanged.connect(self._switch_analysis)
        outer.addWidget(self.analysis_box)
        self.scope = QLabel("")
        self.scope.setObjectName("muted")
        self.scope.setWordWrap(True)
        outer.addWidget(self.scope)

        src = QLabel("Source data")
        src.setObjectName("h2")
        outer.addWidget(src)
        self.load_btn = QPushButton("Load .xlsx or .csv")
        self.load_btn.clicked.connect(self._load_file)
        outer.addWidget(self.load_btn)

        row = QHBoxLayout()
        row.setSpacing(6)
        row.addWidget(QLabel("Run"))
        row.addWidget(self.source.run_box, 1)
        outer.addLayout(row)
        row = QHBoxLayout()
        row.setSpacing(6)
        row.addWidget(QLabel("\u03b2 (\u00b0C/min)"))
        row.addWidget(self.source.beta_box)
        row.addStretch(1)
        outer.addLayout(row)

        # the table gives way before the controls under it do, so the switches
        # stay on screen in a short window
        self.source.table.setMinimumHeight(110)
        outer.addWidget(self.source.table, 3)

        # the switch for the computed columns sits under the table it governs:
        # the Data tab opens with every column, and this takes them away again
        outer.addWidget(self.source.show_derived)
        outer.addWidget(self.source.smooth_check)
        row = QHBoxLayout()
        row.setSpacing(6)
        row.addWidget(QLabel("window"))
        row.addWidget(self.source.window_box)
        row.addSpacing(8)
        row.addWidget(self.source.fit_check)
        row.addWidget(self.source.fit_lo)
        row.addWidget(QLabel("to"))
        row.addWidget(self.source.fit_hi)
        row.addStretch(1)
        outer.addLayout(row)
        self.source.summary.setWordWrap(True)
        outer.addWidget(self.source.summary)

        self.single_box = QWidget()
        sb = QVBoxLayout(self.single_box)
        sb.setContentsMargins(0, 4, 0, 0)
        sb.setSpacing(4)
        t = QLabel("Single heating rate")
        t.setObjectName("h2")
        sb.addWidget(t)
        row = QHBoxLayout()
        row.setSpacing(6)
        row.addWidget(QLabel("Tp (peak)"))
        row.addWidget(self.single.tp_edit, 1)
        row.addWidget(self.single.tp_unit)
        sb.addLayout(row)
        note = QLabel("Reads the selected run only.")
        note.setObjectName("muted")
        sb.addWidget(note)
        outer.addWidget(self.single_box)

        self.multi_box = QWidget()
        mb = QVBoxLayout(self.multi_box)
        mb.setContentsMargins(0, 4, 0, 0)
        mb.setSpacing(4)
        t = QLabel("Multi heating rate")
        t.setObjectName("h2")
        mb.addWidget(t)
        mb.addWidget(QLabel("\u03b1 grid"))
        mb.addWidget(self.multi.alpha_list)
        mb.addWidget(QLabel("\u03b2 list"))
        mb.addWidget(self.multi.beta_list)
        note = QLabel("Reads every loaded run.")
        note.setObjectName("muted")
        mb.addWidget(note)
        outer.addWidget(self.multi_box)

        outer.addStretch(1)

        # a short window scrolls the settings rather than pressing its rows together,
        # and Run and Export CSV stay where they are
        scroll = QScrollArea()
        scroll.setObjectName("sidecol")
        scroll.setWidget(col)
        scroll.setWidgetResizable(True)
        scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        scroll.setFrameShape(QFrame.NoFrame)

        self.run_btn = QPushButton("Run")
        self.run_btn.setObjectName("accent")
        self.run_btn.setMinimumHeight(38)
        self.run_btn.clicked.connect(self._run)
        self.export_btn = QPushButton("Export CSV")
        self.export_btn.setMinimumHeight(30)
        self.export_btn.setEnabled(False)
        self.export_btn.setToolTip("Write the result on show to a CSV file.")
        self.export_btn.clicked.connect(self._export)
        self.save_chart_btn = QPushButton("Save chart as PNG")
        self.save_chart_btn.setMinimumHeight(30)
        self.save_chart_btn.setToolTip("Save the chart on the tab you are looking at as a PNG, "
                                       "300 dpi, with a white ground.")
        self.save_chart_btn.clicked.connect(self._save_chart)
        self.print_btn = QPushButton("Print this tab")
        self.print_btn.setMinimumHeight(30)
        self.print_btn.setToolTip("Print the chart on this tab with the numbers that belong to "
                                  "it: the table beside it, or the summary it comes from.")
        self.print_btn.clicked.connect(self._print_tab)

        side = QWidget()
        side.setObjectName("sidecol")
        sl = QVBoxLayout(side)
        sl.setContentsMargins(0, 0, 0, 8)
        sl.setSpacing(6)
        sl.addWidget(scroll, 1)
        buttons = QWidget()
        bl2 = QVBoxLayout(buttons)
        bl2.setContentsMargins(14, 0, 14, 0)
        bl2.setSpacing(6)
        bl2.addWidget(self.run_btn)
        bl2.addWidget(self.export_btn)
        row2 = QHBoxLayout()
        row2.setSpacing(6)
        row2.addWidget(self.save_chart_btn, 1)
        row2.addWidget(self.print_btn, 1)
        bl2.addLayout(row2)
        sl.addWidget(buttons)
        side.setMinimumWidth(392)
        side.setMaximumWidth(478)
        return side

    # ---- the right pane --------------------------------------------------

    def _results_pane(self):
        self.results = QTabWidget()
        self.results.setObjectName("results")
        self.results.setDocumentMode(False)

        self.data_view = QTableWidget(0, 5)
        self.data_view.setHorizontalHeaderLabels(
            ["T (\u00b0C)", "W", "\u03b1", "d\u03b1/dt", "in fit"])
        # the row numbers stay: a data grid reads from the left, numbered, not as
        # two columns stretched across the pane and pressed against its right edge
        self.data_view.verticalHeader().setVisible(True)
        self.data_view.verticalHeader().setDefaultSectionSize(22)
        self.data_view.verticalHeader().setSectionResizeMode(QHeaderView.Fixed)
        self.data_view.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.data_view.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.data_view.setSelectionMode(QAbstractItemView.SingleSelection)
        self.data_view.setWordWrap(False)
        self.data_view.setStyleSheet("QTableWidget { font-size: 13px; }")
        # \u03b1, d\u03b1/dt and the in-fit flag are computed, so the tab opens with the
        # two columns the file actually carries; Show derived columns brings them back
        for col in (2, 3, 4):
            self.data_view.setColumnHidden(col, True)
        hh = self.data_view.horizontalHeader()
        hh.setSectionResizeMode(QHeaderView.Fixed)
        hh.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        for col, width in enumerate((150, 150, 130, 150, 90)):
            self.data_view.setColumnWidth(col, width)

        # multi heating rate shows the file the way the workbook has it: one block
        # per run, side by side, each headed with its heating rate.  The blocks sit
        # in a scrolling row so a long file scrolls sideways instead of squeezing
        self.data_multi = QWidget()
        self.data_multi.setObjectName("multirow")
        mlay = QVBoxLayout(self.data_multi)
        mlay.setContentsMargins(0, 0, 0, 0)
        self.multi_blocks_scroll = QScrollArea()
        self.multi_blocks_scroll.setWidgetResizable(True)
        self.multi_blocks_scroll.setFrameShape(QFrame.NoFrame)
        self.multi_blocks_row = QWidget()
        self.multi_blocks_row.setObjectName("multirow")
        self.multi_blocks_lay = QHBoxLayout(self.multi_blocks_row)
        self.multi_blocks_lay.setContentsMargins(10, 10, 10, 10)
        self.multi_blocks_lay.setSpacing(16)
        self.multi_blocks_scroll.setWidget(self.multi_blocks_row)
        mlay.addWidget(self.multi_blocks_scroll, 1)

        # the Input tab draws the data it describes: the TGA curve on the left
        # axis and, when the file carries one, the heat-flow curve on the right
        self.input_view = QWidget()
        self._input_legend_pos = {}
        self._input_legends = {}
        input_lay = QVBoxLayout(self.input_view)
        input_lay.setContentsMargins(8, 8, 8, 8)
        input_lay.setSpacing(6)
        self.input_caption = QLabel("")
        self.input_caption.setObjectName("muted")
        self.input_caption.setWordWrap(True)
        input_lay.addWidget(self.input_caption)
        self._input_fig, self._input_canvas = plot_canvas(420, 250)
        input_lay.addWidget(self._input_canvas, 1)
        self.input_text = QPlainTextEdit()
        self.input_text.setReadOnly(True)
        self.input_text.setStyleSheet("QPlainTextEdit { font-family: Consolas, monospace; font-size: 13px; }")
        self.input_text.setMaximumHeight(140)
        input_lay.addWidget(self.input_text)
        self._input_shown = None
        self.output_view = QPlainTextEdit()
        self.output_view.setReadOnly(True)
        self.output_view.setStyleSheet("QPlainTextEdit { font-family: Consolas, monospace; font-size: 13px; }")
        self.output_view.setPlainText("Nothing has been run yet.  Press Run.")
        return self.results

    def _single_plot(self):
        if self._single_plot_widget is None:
            fig, canvas = plot_canvas(320, 220)
            self._single_fig = fig
            self._single_canvas = canvas
            w = QWidget()
            w.setObjectName("plotground")
            w.setStyleSheet("QWidget#plotground { background: #ffffff; }")
            lay = QVBoxLayout(w)
            lay.setContentsMargins(10, 10, 10, 10)
            lay.addWidget(canvas, 1)
            self._single_plot_widget = w
        r = self.single.result
        if r and self._single_fig is not None:
            self.single._single_plot(self._single_fig, self._single_canvas,
                                     r["overall_method"], r["overall"].model,
                                     key="single-plot")
        return self._single_plot_widget

    def _multi_plot(self):
        if self._multi_plot_widget is None:
            fig, canvas = plot_canvas(320, 220)
            self._multi_fig = fig
            w = QWidget()
            w.setObjectName("plotground")
            w.setStyleSheet("QWidget#plotground { background: #ffffff; }")
            lay = QVBoxLayout(w)
            lay.setContentsMargins(10, 10, 10, 10)
            lay.addWidget(canvas, 1)
            self._multi_plot_widget = w
        if self.multi.result and self._multi_fig is not None:
            self.multi._draw_summary(fig=self._multi_fig, key="multi-plot")
        return self._multi_plot_widget

    def _populate_tabs(self):
        page = self.single if self._analysis == "single" else self.multi
        keep = {self.data_view, self.data_multi, self.input_view, self.output_view,
                self._multi_plot_widget, self._single_plot_widget}
        self.results.blockSignals(True)
        while self.results.count():
            w = self.results.widget(0)
            self.results.removeTab(0)
            if w is not None and w not in keep:
                w.setParent(None)
        self.results.addTab(self.data_view if self._analysis == "single" else self.data_multi,
                            "Data")
        self.results.addTab(self.input_view, "Input")
        if not getattr(self, "_input_tab_wired", False):
            self.results.currentChanged.connect(self._on_result_tab)
            self._input_tab_wired = True
        self.results.addTab(self.output_view, "Output")
        items = []
        while page.tabs.count():
            text = page.tabs.tabText(0)
            w = page.tabs.widget(0)
            page.tabs.removeTab(0)
            if w is not None:
                items.append((text, w))
        for text, w in items:
            self.results.addTab(w, "Plot" if text == "Results" else text)
            if text == "Summary":
                plot = self._single_plot() if self._analysis == "single" else self._multi_plot()
                self.results.addTab(plot, "Plot")
        self.results.blockSignals(False)
        self.results.setCurrentIndex(0)

    # ---- the settings and the run ---------------------------------------

    def _switch_analysis(self, index):
        self._analysis = "single" if index == 0 else "multi"
        single_mode = self._analysis == "single"
        self.single_box.setVisible(single_mode)
        self.multi_box.setVisible(not single_mode)
        # multi heating rate reads every run with its own heating rate, so the run
        # selector and the beta field would be controls that do nothing
        self.source.run_box.setEnabled(single_mode)
        self.source.beta_box.setEnabled(single_mode)
        self.source.run_box.setToolTip(
            "" if single_mode else
            "Multi heating rate reads every loaded run, so there is no run to choose here.")
        self.source.beta_box.setToolTip(
            "" if single_mode else
            "Multi heating rate uses each run's own heating rate.")
        n = len(self.store.loaded_runs())
        if self._analysis == "single":
            text = ("Single heating rate reads the run selected under Source data, and no other "
                    "run, so the results belong to that one heating rate.")
        else:
            text = (f"Multi heating rate reads every loaded run: {n} run"
                    f"{'' if n == 1 else 's'} with data.  The results are isoconversional, one set "
                    "per conversion, and a single run is not enough.")
        # the line describes what is on screen, so it never counts the example as
        # if it were the user's file
        if self.store.default_sheet:
            text = f"Default sheet {DEFAULT_NAME}, opened with the program.  " + text
        elif self.store.example:
            text = "Example data, no file loaded.  " + text
        self.scope.setText(text)
        self._populate_tabs()
        # the Data tab lists what the analysis on show reads: one run, or every
        # run, so its columns are laid out again when the analysis changes
        self._fill_data()
        # the Input tab draws the analysis on show, so it is redrawn when the
        # analysis changes rather than keeping the other one's chart
        if getattr(self, "_input_fig", None) is not None:
            self._fill_input()
        # the line at the foot belongs to the analysis on show: the other one's
        # last result would read as if it described this screen
        page = self.single if self._analysis == "single" else self.multi
        if getattr(page, "result", None):
            self._set_status(self._result_line(page), "ok")
        else:
            self._set_status("Multi heating rate has not been run yet.  Press Run."
                             if self._analysis == "multi" else
                             "Single heating rate has not been run yet.  Press Run.", "ok")

    # ---- getting a chart and its numbers out of the program

    def _tab_figure(self, index=None):
        """The chart on this tab, or None when the tab has no chart."""
        if index is None:
            index = self.results.currentIndex()
        page = self.results.widget(index)
        if page is None:
            return None
        for canvas in page.findChildren(FigureCanvasQTAgg):
            return canvas.figure
        if index == 0:                       # the Data tab is itself a table
            return None
        return None

    def _tab_tables(self, index=None):
        """(caption, headers, rows) for every table on this tab, as plain text."""
        if index is None:
            index = self.results.currentIndex()
        out = []
        pages = [index]
        if self.results.tabText(index) == "Plot":
            # the summary chart's numbers live on the Summary tab beside it
            names = [self.results.tabText(i) for i in range(self.results.count())]
            if "Summary" in names:
                pages.append(names.index("Summary"))
        for i in pages:
            page = self.results.widget(i)
            if page is None:
                continue
            # the Data tab is a table itself, not a page holding one, so it has to
            # be taken as it is or Print this tab would say there is nothing there
            tables = ([page] if isinstance(page, QTableWidget)
                      else page.findChildren(QTableWidget))
            for table in tables:
                if table.rowCount() == 0:
                    continue
                # a hidden column is not on the screen, so it is not on the page
                cols = [c for c in range(table.columnCount())
                        if not table.isColumnHidden(c)]
                headers = []
                for c in cols:
                    item = table.horizontalHeaderItem(c)
                    headers.append(item.text() if item is not None else "")
                rows = []
                for r in range(table.rowCount()):
                    row = []
                    for c in cols:
                        cell = table.item(r, c)
                        row.append(cell.text() if cell is not None else "")
                    rows.append(row)
                caption = self.results.tabText(i)
                blk = table.property("block")
                if blk:
                    caption += f"  \u00b7  {blk} \u00b0C/min"
                if len(pages) > 1 and i != index:
                    caption += " (the numbers behind this chart)"
                out.append((caption, headers, rows))
        return out

    def _tab_caption(self):
        run = self.store.selected()
        source = (self._loaded_name or self.store.source_name()
                  if not self.store.default_sheet else self.store.source_name())
        bits = [f"{APP_TITLE} {APP_VERSION}",
                "single heating rate" if self._analysis == "single" else "multi heating rate",
                self.results.tabText(self.results.currentIndex()),
                f"source: {source}"]
        if run is not None and self._analysis == "single":
            bits.append(f"run \u03b2 {run['beta']:g} \u00b0C/min")
        return "  \u00b7  ".join(bits)

    def _figure_png(self, fig, dpi=200):
        """The figure as PNG bytes, on white, sized for a page."""
        import io as _io
        buf = _io.BytesIO()
        fig.savefig(buf, format="png", dpi=dpi, facecolor="#ffffff",
                    bbox_inches="tight", pad_inches=0.18)
        return buf.getvalue()

    def _save_chart(self):
        fig = self._tab_figure()
        if fig is None:
            self._set_status("This tab has no chart.  Open a tab with a chart, then save it.",
                             "warn")
            return
        name = "TGA_%s_%s.png" % (
            "single" if self._analysis == "single" else "multi",
            "".join(ch if ch.isalnum() else "_" for ch in self.results.tabText(
                self.results.currentIndex())))
        path, _ = QFileDialog.getSaveFileName(self, "Save the chart", name, "PNG image (*.png)")
        if not path:
            return
        if not path.lower().endswith(".png"):
            path += ".png"
        try:
            with open(path, "wb") as fh:
                fh.write(self._figure_png(fig, dpi=300))
        except Exception as exc:      # noqa: BLE001
            self._set_status("Could not write that file: " + str(exc), "error")
            return
        self._set_status(f"Saved the chart as {os.path.basename(path)} at 300 dpi.", "ok")

    def print_document(self, width_px=500):
        """The page the Print button prints: the chart, then the numbers with it.

        width_px is the chart width in the document's own units (about 96 to the
        inch, the width of A4 less its margins), so the page comes out the same
        whatever the printer resolution is.
        """
        doc = QTextDocument()
        parts = [f"<h2 style='margin:0 0 2px 0'>{self._tab_caption()}</h2>"]
        fig = self._tab_figure()
        if fig is not None:
            image = QImage.fromData(self._figure_png(fig, dpi=200), "PNG")
            doc.addResource(QTextDocument.ImageResource, QUrl("chart.png"), image)
            parts.append("<p style='margin:6px 0 10px 0'>"
                         f"<img src='chart.png' width='{int(width_px * 0.96)}'></p>")
        for caption, headers, rows in self._tab_tables():
            parts.append(f"<h3 style='margin:10px 0 4px 0'>{caption}</h3>")
            parts.append("<table border='1' cellspacing='0' cellpadding='3' "
                         "style='border-collapse:collapse; font-size:9pt'>")
            parts.append("<tr>" + "".join(f"<th>{h}</th>" for h in headers) + "</tr>")
            for row in rows:
                parts.append("<tr>" + "".join(f"<td>{c}</td>" for c in row) + "</tr>")
            parts.append("</table>")
        doc.setHtml("".join(parts))
        return doc

    def _print_tab(self):
        if self._tab_figure() is None and not self._tab_tables():
            self._set_status("There is nothing on this tab to print yet.  Press Run first.",
                             "warn")
            return
        printer = QPrinter(QPrinter.HighResolution)
        printer.setDocName(f"{APP_TITLE} {APP_VERSION}")
        dialog = QPrintDialog(printer, self)
        dialog.setWindowTitle("Print this tab")
        if dialog.exec() != QPrintDialog.Accepted:
            return
        try:
            self.print_document().print_(printer)
        except Exception as exc:      # noqa: BLE001
            self._set_status("Could not print: " + str(exc), "error")
            return
        self._set_status("Sent to the printer.", "ok")

    def _derived_columns(self):
        """Which columns of the Data tab are computed rather than in the file.

        Multi heating rate puts the heating rate in the first column, so the
        computed ones sit one place further right there."""
        return (3, 4, 5) if self._analysis == "multi" else (2, 3, 4)

    def _set_derived_columns(self, on):
        """Show or hide the computed columns of the Data tab.  Display only: the
        smoothing, the \u03b1 grid, both analyses, the plots and the exports read the
        same numbers whether the columns are on screen or not."""
        if self._analysis == "multi":
            # the blocks carry the computed columns inside each run's group
            self._fill_data_multi()
            return
        for col in self._derived_columns():
            self.data_view.setColumnHidden(col, not on)

    def _set_status(self, text, kind="ok"):
        self.status.setStyleSheet(f"color: {STATUS_COLOURS.get(kind, STATUS_COLOURS['ok'])};")
        self.status.setText(text)

    def _load_file(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "Open source data", "",
            "Data files (*.xlsx *.xlsm *.csv *.txt);;All files (*)")
        if path:
            self.load_path(path)

    def load_path(self, path):
        err = self.source.load_path(path)
        if err:
            # nothing on screen has changed, so the message says what is still
            # there: a failed load must not leave a screen that reads like loaded data
            still = (self.store.source_name() if self.store.default_sheet or self.store.example
                     else f"the last file that loaded, {self._loaded_name}")
            self._set_status(" ".join(err.split())
                             + f"  The screen still shows {still}.", "error")
            return err
        self._loaded_name = os.path.basename(path)
        self._fill_data()
        self._fill_input()
        self._switch_analysis(self.analysis_box.currentIndex())
        n = len(self.store.loaded_runs())
        text = (f"Loaded {self._loaded_name}: {n} run"
                f"{'' if n == 1 else 's'} with data.  Press Run.")
        if self.store.skipped_sheets:
            text += ("  Skipped a sheet that could not be read: "
                     + "; ".join(self.store.skipped_sheets))
        if self.store.ignored_columns:
            text += ("  Ignored a computed column the file carries, since alpha and "
                     "dalpha/dt are calculated from W: "
                     + "; ".join(self.store.ignored_columns))
        self._set_status(text, "warn")
        return ""

    def _run(self):
        try:
            self.source._store_run()
        except Exception as exc:      # noqa: BLE001
            self._set_status("Cannot read the source table: " + str(exc), "error")
            return
        self.store.touch()
        page = self.single if self._analysis == "single" else self.multi
        page.status.setText("")
        page.status.setStyleSheet("")
        page.calculate()
        msg = page.status.text().strip()
        sheet = page.status.styleSheet()
        # the pages colour their own label amber for their plain source note as well,
        # so only a note that actually warns keeps the amber here
        if "#b91c1c" in sheet:
            kind = "error"
        elif "dropped" in msg or "blank" in msg:
            kind = "warn"
        else:
            kind = "ok"
        if kind == "error":
            text = msg or "The run did not finish."
            self.output_view.setPlainText(text)
            self._set_status(text, "error")
            return
        # the foot line names the run the numbers came from, so it is worth knowing
        # which run that was: the selection can move afterwards
        if self._analysis == "single":
            run = self.store.selected()
            self._single_beta = None if run is None else run["beta"]
        summary = self._result_line(page)
        if msg and ("dropped" in msg or "blank" in msg):
            # a note the user has to know about; the rest of the page's text is in Output
            kind = "warn"
            summary = summary + "  \u00b7  " + msg.split(":")[0]
        self._set_status(self._clip(summary), kind)
        self._fill_data()
        self._fill_input()
        self._fill_output()
        self._populate_tabs()
        self.export_btn.setEnabled(bool(page.result))

    def _clip(self, text, limit=180):
        """The status line is two lines: anything longer is cut, with the full text in Output."""
        text = " ".join(text.split())
        return text if len(text) <= limit else text[:limit - 3].rstrip() + "..."

    def _export(self):
        page = self.single if self._analysis == "single" else self.multi
        if not page.result:
            self._set_status("There is no result to export yet.  Press Run first.", "warn")
            return
        default = ("single_heating_rate_results.csv" if self._analysis == "single"
                   else "multi_heating_rate_results.csv")
        path, _ = QFileDialog.getSaveFileName(self, "Save results", default, "CSV files (*.csv)")
        if not path:
            return
        try:
            page.export_csv(path)
        except Exception as exc:      # noqa: BLE001
            self._set_status("Could not write that file: " + str(exc), "error")
            return
        self._set_status(f"Saved {os.path.basename(path)}.", "ok")

    def _result_line(self, page):
        if self._analysis == "single":
            r = self.single.result
            if not r:
                return "No result."
            run = self.store.selected() or {"beta": 0.0}
            beta = getattr(self, "_single_beta", None)
            beta = run["beta"] if beta is None else beta
            best = r["overall"]
            return (f"single heating rate, run \u03b2 {beta:g} \u00b0C/min: "
                    f"{len(r.get('used') or [])} points, best {best.model} "
                    f"R\u00b2 {best.r2:.4f}, Ea {best.ea_kj:.1f} kJ/mol")
        r = self.multi.result
        if not r:
            return "No result."
        keys = [k for k in ("kas", "fwo", "iterative", "friedman") if k in r]
        labels = {"kas": "KAS", "fwo": "FWO", "iterative": "Iterative", "friedman": "Friedman"}
        parts = ", ".join(f"{labels[k]} {r[k + '_mean']:.1f}" for k in keys)
        return (f"multi heating rate, {len(self.multi.betas)} runs \u00d7 "
                f"{len(self.multi.alphas)} conversions, mean Ea kJ/mol: {parts}")

    # ---- the three shared views -----------------------------------------

    def _data_columns(self):
        """Give the Data tab the columns the analysis on show needs.

        Single heating rate shows the one run selected under Source data.  Multi
        heating rate has no single run to show: it reads every loaded run, so the
        table carries them all and names each row's heating rate in the first
        column, so a row never needs the run selector to be read.
        """
        tv = self.data_view
        multi = self._analysis == "multi"
        heads = (["\u03b2 (\u00b0C/min)", "T (\u00b0C)", "W",
                  "\u03b1", "d\u03b1/dt", "in fit"] if multi
                 else ["T (\u00b0C)", "W", "\u03b1", "d\u03b1/dt", "in fit"])
        widths = ([100, 120, 120, 100, 120, 70] if multi else [150, 150, 130, 150, 90])
        tv.clearContents()
        tv.setRowCount(0)
        tv.setColumnCount(len(heads))
        tv.setHorizontalHeaderLabels(heads)
        # a column hidden for the other analysis must not stay hidden here: the
        # heating rate takes the first place in multi, so every index moves
        for col in range(len(heads)):
            tv.setColumnHidden(col, False)
        for col, width in enumerate(widths):
            tv.setColumnWidth(col, width)
        on = self.source.show_derived.isChecked()
        for col in self._derived_columns():
            tv.setColumnHidden(col, not on)

    def _clear_multi_blocks(self):
        while self.multi_blocks_lay.count():
            item = self.multi_blocks_lay.takeAt(0)
            w = item.widget()
            if w is not None:
                w.setParent(None)
                w.deleteLater()

    def _fill_data_multi(self):
        """The file as the workbook has it: one block per run, side by side.

        Each block is headed with its heating rate and then carries that run's own
        rows, T and W, plus \u03b1, d\u03b1/dt and the in-fit flag when Show derived
        columns is on.  The blocks are not padded to a common depth: his are 49, 50,
        47 and 45 rows long and they end where the file ends."""
        self._clear_multi_blocks()
        derived = self.source.show_derived.isChecked()
        heads = ["T (\u00b0C)", "W"]
        widths = [92, 92]
        if derived:
            heads += ["\u03b1", "d\u03b1/dt", "in fit"]
            widths += [92, 104, 58]
        for _idx, run in self.store.loaded_runs():
            rows = run["rows"]
            try:
                res = core.source_run([r[0] for r in rows], [r[1] for r in rows], run["beta"],
                                      smooth=self.store.smooth, window=self.store.window,
                                      alpha=run.get("alpha"))
                alphas, rates = res["alpha"], res["dadt"]
            except Exception:      # noqa: BLE001  a half-typed table has no conversion column
                alphas, rates = [None] * len(rows), [None] * len(rows)
            tv = QTableWidget(len(rows), len(heads))
            tv.setHorizontalHeaderLabels(heads)
            tv.verticalHeader().setVisible(True)
            tv.verticalHeader().setDefaultSectionSize(22)
            tv.setEditTriggers(QAbstractItemView.NoEditTriggers)
            tv.setSelectionBehavior(QAbstractItemView.SelectRows)
            tv.setSelectionMode(QAbstractItemView.SingleSelection)
            tv.setWordWrap(False)
            tv.setStyleSheet("QTableWidget { font-size: 13px; }")
            hh = tv.horizontalHeader()
            hh.setSectionResizeMode(QHeaderView.Fixed)
            hh.setDefaultAlignment(Qt.AlignLeft | Qt.AlignVCenter)
            for c, width in enumerate(widths):
                tv.setColumnWidth(c, width)
            for i, (t, w) in enumerate(rows):
                vals = [f"{t:g}", "" if w is None else f"{w:g}"]
                if derived:
                    a = alphas[i] if i < len(alphas) else None
                    d = rates[i] if i < len(rates) else None
                    used = "yes"
                    if self.store.fit_window and a is not None:
                        used = "yes" if self.store.fit_lo <= a <= self.store.fit_hi else "no"
                    vals += ["" if a is None else f"{a:.4f}",
                             "" if d is None else f"{d:.6g}", used]
                for j, v in enumerate(vals):
                    item = QTableWidgetItem(v)
                    item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                    item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
                    tv.setItem(i, j, item)
            # the block stands at its own depth, so the blocks end where the runs do
            # the block is exactly as wide as its columns, so no column is clipped
            # and the block carries no scrollbar of its own: the row scrolls
            tv.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
            tv.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
            tv.setFixedHeight(hh.sizeHint().height() + 22 * len(rows) + 4)
            tv.setFixedWidth(sum(widths) + tv.verticalHeader().sizeHint().width()
                             + 2 * tv.frameWidth() + 18)
            # the last column takes any slack, so no column is ever cut off
            hh.setSectionResizeMode(len(heads) - 1, QHeaderView.Stretch)
            tv.setProperty("block", f"\u03b2 {run['beta']:g}")
            wrap = QWidget()
            wl = QVBoxLayout(wrap)
            wl.setContentsMargins(0, 0, 0, 0)
            wl.setSpacing(4)
            cap = QLabel(f"\u03b2 = {run['beta']:g} \u00b0C/min")
            cap.setObjectName("h2")
            wl.addWidget(cap)
            sub = QLabel(f"{len(rows)} rows")
            sub.setObjectName("muted")
            wl.addWidget(sub)
            wl.addWidget(tv)
            wl.addStretch(1)
            self.multi_blocks_lay.addWidget(wrap, 0, Qt.AlignTop)
        self.multi_blocks_lay.addStretch(1)

    def _fill_data(self):
        tv = self.data_view
        if self._analysis == "single":
            self._data_columns()
        # a result belongs to the run it was computed from: when the run on show is
        # another one, the foot line says so instead of reading as if it described it
        if self._analysis == "single" and self.single.result is not None:
            run = self.store.selected()
            was = getattr(self, "_single_beta", None)
            if run is not None and was is not None and abs(run["beta"] - was) > 1e-9:
                self._set_status(f"Run \u03b2 {run['beta']:g} \u00b0C/min is on show, not the run "
                                 f"analysed (\u03b2 {was:g}).  Press Run to analyse it.", "warn")
        if self._analysis == "multi":
            self._fill_data_multi()
            return
        run = self.store.selected()
        if run is None:
            tv.setRowCount(0)
            return
        rows = run["rows"]
        try:
            res = core.source_run([r[0] for r in rows], [r[1] for r in rows], run["beta"],
                                  smooth=self.store.smooth, window=self.store.window,
                                  alpha=run.get("alpha"))
        except Exception:      # noqa: BLE001  a half-typed table has no conversion column yet
            tv.setRowCount(0)
            return
        alphas, rates = res["alpha"], res["dadt"]
        tv.setRowCount(len(rows))
        for i, (t, w) in enumerate(rows):
            a = alphas[i]
            d = rates[i]
            used = "yes"
            if self.store.fit_window:
                used = "yes" if self.store.fit_lo <= a <= self.store.fit_hi else "no"
            vals = [f"{t:g}", "" if w is None else f"{w:g}", f"{a:.4f}",
                    "" if d is None else f"{d:.6g}", used]
            for j, v in enumerate(vals):
                item = QTableWidgetItem(v)
                item.setFlags(Qt.ItemIsEnabled | Qt.ItemIsSelectable)
                item.setTextAlignment(Qt.AlignLeft | Qt.AlignVCenter)
                tv.setItem(i, j, item)

    def _fill_input(self):
        lines = []
        run = self.store.selected()
        runs = self.store.loaded_runs()
        if self._analysis == "single":
            lines.append("analysis      single heating rate")
            if run is None:
                lines.append("run           none with data")
            else:
                lines.append(f"run           {self.store.current + 1} of {len(self.store.runs)}, "
                             f"\u03b2 {run['beta']:g} \u00b0C/min, {len(run['rows'])} rows")
            lines.append("runs read     this run only")
            try:
                tp = float(self.single.tp_edit.text().replace(",", "."))
            except ValueError:
                tp = float("nan")
            unit = "\u00b0C" if self.single.tp_unit.currentText() == "\u00b0C" else "K"
            lines.append(f"Tp            {tp:g} {unit}")
        else:
            lines.append("analysis      multi heating rate")
            lines.append("runs read     all loaded runs with data: " + ", ".join(
                f"\u03b2 {r['beta']:g} ({len(r['rows'])} rows)" for _, r in runs) if runs else
                "runs read     none")
            lines.append(f"\u03b1 grid       {self.multi.alpha_list.text().strip()}")
        lines.append("smoothing     " + ("Savitzky-Golay quadratic, window "
                                         f"{self.store.window}" if self.store.smooth
                                         else "off, raw weights"))
        lines.append("fit window    " + (f"\u03b1 {self.store.fit_lo:g} to {self.store.fit_hi:g}"
                                         if self.store.fit_window else "off, every row"))
        lines.append("source        " + (self.store.source_name() if
                                         (self.store.default_sheet or self.store.example)
                                         else "the loaded file"))
        self.input_text.setPlainText("\n".join(lines))
        self._draw_input_chart()

    def _on_result_tab(self, index):
        """Redraw the Input tab's chart when that tab comes to the front."""
        if self.results.tabText(index) != "Input":
            return
        if getattr(self, "_input_fig", None) is None:
            return
        if self._input_shown != self._analysis:
            self._fill_input()

    def _draw_input_chart(self):
        """The loaded data as a picture: TGA on the left axis, heat flow on the right."""
        fig = self._input_fig
        fig.clear()
        ax = fig.add_subplot(111)
        plain_ground(fig, ax)
        self._input_shown = self._analysis
        if self._analysis == "single":
            run = self.store.selected()
            shown = [run] if run is not None else []
            title = ("Input data: run %d, \u03b2 %g \u00b0C/min"
                     % (self.store.current + 1, run["beta"])) if run else "Input data"
        else:
            shown = [r for _, r in self.store.loaded_runs()]
            title = f"Input data: {len(shown)} run" + ("" if len(shown) == 1 else "s")
        if not shown:
            self.input_caption.setText("No data loaded: nothing to draw.")
            ax.text(0.5, 0.5, "no data", ha="center", va="center", transform=ax.transAxes)
            style_axes(ax, "T (\u00b0C)", "W", title)
            fit_drawing(fig, ax, pad=0.9)
            return
        palette = ["#4f46e5", "#ef5b5b", "#0f9d8f", "#d97706", "#7c3aed", "#2563eb"]
        heat_runs = [r for r in shown if any(h is not None for h in (r.get("dsc") or []))]
        right = ax.twinx() if heat_runs else None
        if right is not None:
            plain_ground(fig, right)
        many = len(shown) > 1
        for i, run in enumerate(shown):
            colour = palette[i % len(palette)]
            temps = [t for t, w in run["rows"]]
            weights = [w for t, w in run["rows"]]
            ax.plot(temps, weights, "-o", color=colour, markersize=2.2, linewidth=1.1,
                    markeredgewidth=0,
                    label=(f"TGA \u03b2 {run['beta']:g}" if many else "TGA (W)"))
            heats = run.get("dsc") or []
            points = [(t, h) for (t, w), h in zip(run["rows"], heats) if h is not None]
            if points and right is not None:
                right.plot([p[0] for p in points], [p[1] for p in points], "--",
                           color=colour, linewidth=1.2,
                           label=(f"DSC \u03b2 {run['beta']:g}" if many else "DSC"))
        style_axes(ax, "T (\u00b0C)", "W", title)
        if right is not None:
            header = heat_runs[0].get("dsc_header") or "heat flow"
            right.set_ylabel(header, fontsize=9)
            right.tick_params(labelsize=8)
            handles, names = ax.get_legend_handles_labels()
            more_h, more_n = right.get_legend_handles_labels()
            handles, names = handles + more_h, names + more_n
        else:
            handles, names = ax.get_legend_handles_labels()
        if handles:
            place_legend(ax, fig, "input", self._input_legend_pos, self._input_legends,
                         handles, names, fontsize=8.5, default_loc="best")
        fit_drawing(fig, ax, pad=0.9)
        if heat_runs:
            header = heat_runs[0].get("dsc_header")
            column = heat_runs[0].get("dsc_column")
            where = f"column {column} ('{header}')" if column else f"'{header}'"
            self.input_caption.setText(f"Heat flow read from {where}; the right axis carries it.")
        elif self.store.default_sheet:
            self.input_caption.setText(f"No heat-flow (DSC) column in {DEFAULT_NAME}, so the "
                                       "chart draws the TGA curve alone.")
        elif self.store.example:
            self.input_caption.setText("Example data: no heat-flow column, so the chart "
                                       "draws the TGA curve alone.")
        else:
            self.input_caption.setText("No heat-flow (DSC) column in this file, so the chart "
                                       "draws the TGA curve alone.")
        self._input_canvas.draw_idle()

    def _fill_output(self):
        if self._analysis == "single":
            self.output_view.setPlainText(self._single_log())
        else:
            self.output_view.setPlainText(self._multi_log())

    def _single_log(self):
        r = self.single.result
        if not r:
            return "Nothing has been run yet.  Press Run."
        out = ["single heating rate", ""]
        note = " ".join(self.single.status.text().split())
        if note:
            out += ["note: " + note, ""]
        src = getattr(self.single, "source_note", "")
        if src:
            out += [src, ""]
        out.append(f"points fitted  {len(r.get('used') or [])}")
        best = r["overall"]
        out.append(f"best model     {best.model}  (method {r.get('overall_method', '')})")
        out.append(f"               slope {best.slope:.6g}  intercept {best.intercept:.6g}  "
                   f"R\u00b2 {best.r2:.6f}")
        out.append(f"               Ea {best.ea_kj:.2f} kJ/mol   A {best.a_factor:.4e} 1/min")
        out.append("")
        out.append("best model in each method, by R\u00b2")
        for method in core.METHODS:
            models = r["methods"][method].models
            top = max(models, key=lambda m: m.r2)
            out.append(f"  {method:<32} {top.model:<4} R\u00b2 {top.r2:.6f}   "
                       f"Ea {top.ea_kj:8.2f} kJ/mol   A {top.a_factor:.4e}")
        th = r.get("thermo") or {}
        out.append("")
        out.append(f"thermo at Tp {th.get('tp_k', float('nan')):.1f} K: "
                   f"\u0394S {th.get('ds_j', float('nan')):.2f} J/mol/K   "
                   f"\u0394H {th.get('dh_kj', float('nan')):.2f} kJ/mol   "
                   f"\u0394G {th.get('dg_kj', float('nan')):.2f} kJ/mol")
        return "\n".join(out)

    def _multi_log(self):
        r = self.multi.result
        if not r:
            return "Nothing has been run yet.  Press Run."
        keys = [k for k in ("kas", "fwo", "iterative", "friedman") if k in r]
        labels = {"kas": "KAS", "fwo": "FWO", "iterative": "Iterative", "friedman": "Friedman"}
        out = ["multi heating rate", ""]
        out.append("heating rates  " + ", ".join(f"{b:g}" for b in self.multi.betas))
        out.append("conversions    " + ", ".join(f"{a:g}" for a in self.multi.alphas))
        out.append("")
        head = f"{'alpha':>6}" + "".join(f"{labels[k]:>12}" for k in keys)
        out.append(head)
        for j, row in enumerate(r[keys[0]]):
            line = f"{row['alpha']:>6.2f}"
            for k in keys:
                line += f"{r[k][j]['ea_kj']:>12.2f}"
            out.append(line)
        out.append(f"{'mean':>6}" + "".join(f"{r[k + '_mean']:>12.2f}" for k in keys))
        out.append("")
        out.append("least-squares fit of Ea against alpha, per method")
        for k in keys:
            xs = [row["alpha"] for row in r[k]]
            ys = [row["ea_kj"] for row in r[k]]
            if len(xs) < 2:
                continue
            slope, intercept, r2 = core.linfit(xs, ys)
            out.append(f"  {labels[k]:<10} slope {slope:+8.2f} kJ/mol per \u03b1   "
                       f"intercept {intercept:8.2f} kJ/mol   R\u00b2 {r2:.4f}")
        return "\n".join(out)

    # ---- the lecture notes and the about dialog --------------------------

    def _open_pdf(self):
        path = bundled_file(PDF_NAME)
        if not os.path.exists(path):
            self._set_status(f"{PDF_NAME} is missing from this copy of the program.  "
                             f"The folder that holds the program is {program_folder()}.", "warn")
            return
        ok, detail = open_with_system_viewer(path)
        if ok:
            self._set_status(f"Opening {PDF_NAME} in your PDF viewer.", "ok")
        else:
            self._set_status(f"No PDF viewer started for {PDF_NAME}"
                             + (f" ({detail})" if detail else "")
                             + f".  The folder that holds it is {program_folder()}.", "warn")

    def _open_presentation(self):
        """Open the deck carried inside this build, or say why it cannot."""
        path, problem = open_presentation()
        if not problem:
            self._set_status(f"Opening the presentation from {os.path.dirname(path)}.  "
                             f"It travels inside the program: no internet, nothing to download.", "ok")
        elif problem == "missing":
            self._set_status(f"The presentation is not in this build: {DECK_FILE} was not "
                             f"found in the program's assets folder.  The build is "
                             f"{APP_VERSION}; the release page has the same version with the "
                             f"deck inside it.", "warn")
        elif problem == "copy":
            self._set_status(f"The presentation could not be copied out of the program to "
                             f"{os.path.dirname(staged_deck_path())}.  Nothing was opened, and "
                             f"the folder it tried to write is named here so the reason can be "
                             f"read off the machine.", "warn")
        else:
            self._set_status(f"The presentation was written to {path} but this machine has no "
                             f"program set to open a .pptx file.  Open that file by hand, or set "
                             f"a default program for .pptx and press Presentation again.", "warn")

    def _show_about(self):
        AboutDialog(self).exec()


def exporttest(out_dir: str) -> int:
    """Write both CSV exports from the built program, with no window and no clicking.

    Used to check a built program:
        "TGA Workbench.exe" --exporttest C:\\path\\out
    Writes exporttest.txt and the two CSVs beside it, and exits 0 only when the
    multi file carries one row per conversion with every method's slope,
    intercept and R squared, and the single file carries every model.
    """
    import csv as _csv

    app = QApplication.instance() or QApplication(sys.argv[:1])
    os.makedirs(out_dir, exist_ok=True)
    lines, ok = [], True
    win = WorkspaceWindow()

    def pump(n=8):
        for _ in range(n):
            app.processEvents()

    def fail(name, detail=""):
        nonlocal ok
        ok = False
        lines.append(f"FAIL {name}" + (f"  {detail}" if detail else ""))

    def note(name, detail=""):
        lines.append(f"ok   {name}" + (f"  {detail}" if detail else ""))

    # single heating rate, on the example data the program carries
    win.analysis_box.setCurrentIndex(0)
    pump()
    win._run()
    pump()
    single_path = os.path.join(out_dir, "single_heating_rate_results.csv")
    try:
        win.single.export_csv(single_path)
        rows = list(_csv.reader(open(single_path, encoding="utf-8")))
        models = [r for r in rows[1:] if len(r) == 7 and r[0]]
        note("single rows", f"{len(models)} model fits")
        if models and rows[0] != ["method", "model", "slope", "intercept", "R2",
                                  "Ea_kJ_per_mol", "A_per_min"]:
            fail("single header", str(rows[0]))
        if len(models) != 80:
            fail("single model rows", f"{len(models)} of 80")
    except Exception as exc:      # noqa: BLE001
        fail("single export", f"{type(exc).__name__}: {exc}")

    # multi heating rate, on the same example data
    win.analysis_box.setCurrentIndex(1)
    pump()
    win._run()
    pump()
    multi_path = os.path.join(out_dir, "multi_heating_rate_results.csv")
    try:
        win.multi.export_csv(multi_path)
        rows = list(_csv.reader(open(multi_path, encoding="utf-8")))
        head = rows[0]
        want = ["alpha"] + [f"{m}_{c}" for m in ("KAS", "FWO", "Iterative", "Friedman")
                            for c in ("slope", "intercept", "R2", "Ea_kJ_per_mol")]
        data = [r for r in rows[1:] if r and r[0] and r[0] != "mean_Ea_kJ_per_mol"]
        means = [r for r in rows if r and r[0] == "mean_Ea_kJ_per_mol"]
        note("multi rows", f"{len(data)} conversions, {len(head)} columns")
        if head != want:
            fail("multi header", str(head))
        if len(data) != len(win.multi.alphas):
            fail("multi row count", f"{len(data)} of {len(win.multi.alphas)}")
        for r in data:
            if len(r) != len(want):
                fail("multi row width", str(r))
                break
            try:
                [float(v) for v in r]
            except ValueError:
                fail("multi row is not numeric", str(r))
                break
        if len(means) != 1 or len(means[0]) != 5:
            fail("multi mean row", str(means))
        else:
            note("multi mean", ", ".join(means[0][1:]))
        first = data[0]
        note("multi first row", ", ".join(first[:5]))
    except Exception as exc:      # noqa: BLE001
        fail("multi export", f"{type(exc).__name__}: {exc}")

    lines.append("export test " + ("passed" if ok else "FAILED"))
    with open(os.path.join(out_dir, "exporttest.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0 if ok else 1


def main():
    if "--layouttest" in sys.argv:
        idx = sys.argv.index("--layouttest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "layouttest"
        sys.exit(layouttest(out))
    if "--pdftest" in sys.argv:
        idx = sys.argv.index("--pdftest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "pdftest"
        sys.exit(pdftest(out))
    if "--exporttest" in sys.argv:
        idx = sys.argv.index("--exporttest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "exporttest"
        sys.exit(exporttest(out))
    if "--presentationtest" in sys.argv:
        idx = sys.argv.index("--presentationtest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "presentationtest"
        sys.exit(presentationtest(out))
    if "--selftest" in sys.argv:
        idx = sys.argv.index("--selftest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "selftest.txt"
        sys.exit(selftest(out))
    app = QApplication(sys.argv)
    app.setApplicationName(APP_TITLE)
    font = QFont()
    font.setFamily("Segoe UI")
    font.setPointSize(11)
    app.setFont(font)
    window = WorkspaceWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
