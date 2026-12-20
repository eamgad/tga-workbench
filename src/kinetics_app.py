"""
Kinetic Models: a Windows desktop app for thermal-kinetics analysis.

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
from PySide6.QtCore import Qt, QTimer
from PySide6.QtGui import QColor, QFont, QKeySequence, QPainter, QPen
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
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from kinetics import core
from kinetics_about import AboutDialog

APP_TITLE = "Kinetic Models"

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
QMainWindow { background: #eef1fb; }
QWidget#page {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #dbeafe, stop:0.5 #ede9fe, stop:1 #fce7f3);
}
QFrame#topbar {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
        stop:0 #4f46e5, stop:0.5 #7c3aed, stop:1 #db2777);
    border: none;
}
QLabel#brand { color: #ffffff; font-size: 21px; font-weight: 700; }
QLabel#brandsub { color: #eee9ff; font-size: 13px; }
QPushButton#aboutbtn {
    background: rgba(255,255,255,0.20); color: #ffffff;
    border: 1px solid rgba(255,255,255,0.60);
    border-radius: 10px; padding: 8px 20px; font-size: 15px; font-weight: 600;
}
QPushButton#aboutbtn:hover { background: rgba(255,255,255,0.34); }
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
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4f46e5, stop:1 #7c3aed);
    color: #ffffff; border: none; font-weight: 700; font-size: 14px;
}
QPushButton#accent:hover {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4338ca, stop:1 #6d28d9);
}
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
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4f46e5, stop:1 #7c3aed);
    color: #ffffff;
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
        x = self.hsplit.sizes()[0] + self.hsplit.handleWidth() // 2
        if self.vsplit is not None:
            y = self.vsplit.sizes()[0] + self.vsplit.handleWidth() // 2
        else:
            y = self.hsplit.height() - 1
        self.grip.move(x - self.grip.width() // 2, y - self.grip.height() // 2)
        self.grip.raise_()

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


# --------------------------------------------------------------------------
# home
# --------------------------------------------------------------------------

class HomePage(QWidget):
    def __init__(self, on_single, on_multi, on_source, parent=None):
        super().__init__(parent)
        self.setObjectName("page")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(56, 30, 56, 34)
        outer.setSpacing(0)
        outer.addStretch(2)

        title = QLabel('<span style="color:#2f5bd6;">Kinetic</span> '
                       '<span style="color:#1b1d23;">Models</span>')
        title.setAlignment(Qt.AlignCenter)
        title.setStyleSheet("font-size: 56px; font-weight: 700;")
        outer.addWidget(title)

        sub = QLabel("Choose the method to start with.")
        sub.setAlignment(Qt.AlignCenter)
        sub.setStyleSheet("font-size: 17px; color:#5b6172;")
        outer.addWidget(sub)
        outer.addSpacing(44)

        cards = QHBoxLayout()
        cards.setSpacing(28)
        cards.addWidget(self._card("Single heating rate", "Start single heating rate calculations.",
                                   ChipIcon(), on_single))
        cards.addWidget(self._card("Multi heating rate", "Start multi heating rate calculations.",
                                   RadialIcon(), on_multi))
        cards.addWidget(self._card("Source data", "T and W in, α and dα/dt out.",
                                   RadialIcon(), on_source))
        outer.addLayout(cards)
        outer.addSpacing(26)

        pdfrow = QHBoxLayout()
        pdfrow.setSpacing(10)
        pdfrow.addStretch(1)
        self.pdf_btn = QPushButton(f"Open {PDF_NAME}")
        self.pdf_btn.setObjectName("accent")
        self.pdf_btn.setCursor(Qt.PointingHandCursor)
        self.pdf_btn.setToolTip("Open the lecture that comes with the program")
        self.pdf_btn.clicked.connect(self._open_pdf_clicked)
        pdfrow.addWidget(self.pdf_btn)
        self.pdf_folder_btn = QPushButton("Open the folder that holds it")
        self.pdf_folder_btn.setCursor(Qt.PointingHandCursor)
        self.pdf_folder_btn.clicked.connect(self._open_pdf_folder_clicked)
        self.pdf_folder_btn.hide()
        pdfrow.addWidget(self.pdf_folder_btn)
        pdfrow.addStretch(1)
        outer.addLayout(pdfrow)

        self.pdf_status = QLabel("")
        self.pdf_status.setObjectName("muted")
        self.pdf_status.setAlignment(Qt.AlignCenter)
        self.pdf_status.setWordWrap(True)
        outer.addWidget(self.pdf_status)
        outer.addStretch(3)

    def _card(self, title, subtitle, icon, handler):
        frame = card_frame()
        frame.setMinimumHeight(272)
        lay = QVBoxLayout(frame)
        lay.setContentsMargins(30, 28, 30, 26)
        lay.setSpacing(6)
        lay.addWidget(icon)
        lay.addSpacing(26)
        t = QLabel(title)
        t.setObjectName("cardtitle")
        t.setWordWrap(True)
        lay.addWidget(t)
        s = QLabel(subtitle)
        s.setObjectName("cardsub")
        s.setWordWrap(True)
        lay.addWidget(s)
        lay.addStretch(1)
        btn = QPushButton("START")
        btn.setObjectName("start")
        btn.setCursor(Qt.PointingHandCursor)
        btn.clicked.connect(handler)
        lay.addWidget(btn)
        return frame

    # -- the lecture PDF
    def open_pdf(self):
        """Open the copy packed inside the program. Returns (ok, message, path)."""
        path = bundled_file(PDF_NAME)
        if not os.path.exists(path):
            self.pdf_folder_btn.show()
            return (False,
                    f"{PDF_NAME} is missing from this copy of the program. "
                    f"You can open the folder that holds the program instead.",
                    path)
        ok, detail = open_with_system_viewer(path)
        if ok:
            self.pdf_folder_btn.hide()
            return True, f"Opening {PDF_NAME} in your PDF viewer.", path
        self.pdf_folder_btn.show()
        return (False,
                f"No PDF viewer started for {PDF_NAME}" + (f" ({detail})" if detail else "")
                + ". You can open the folder that holds it and open it from there.",
                path)

    def _open_pdf_clicked(self):
        ok, message, _path = self.open_pdf()
        self.pdf_status.setText(message)

    def _open_pdf_folder_clicked(self):
        path = bundled_file(PDF_NAME)
        folder = os.path.dirname(path) if os.path.exists(path) else program_folder()
        ok, detail = open_with_system_viewer(folder)
        if ok:
            self.pdf_status.setText(f"Opening the folder {folder}.")
        else:
            self.pdf_status.setText("The folder could not be opened"
                                    + (f" ({detail})" if detail else "")
                                    + f". It is {folder}.")


# --------------------------------------------------------------------------
# single heating rate page
# --------------------------------------------------------------------------

class SinglePage(QWidget):
    def __init__(self, go_home, store=None, parent=None):
        super().__init__(parent)
        self.setObjectName("page")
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
        lab = QLabel("Enter the temperature and conversion pairs, then press CALCULATE.")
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
        self._single_plot(fig, canvas, self.result["overall_method"], self.result["overall"].model)
        pane = TwoAxisPane(left_w, canvas, thermo, self._split_sizes, "single_summary",
                           h_ratio=0.52, v_ratio=0.66, min_left=430, min_right=280,
                           min_bottom=140)
        lay.addWidget(pane, 1)
        return page

    def _single_plot(self, fig, canvas, method, model):
        """Draw the plot now, and redraw it whenever the pane is resized.

        Redrawing (rather than only re-fitting) lets the text shrink to fit when
        the chart is dragged narrow, so the title and axis titles stay inside.
        """
        self._plot(fig, method, model)
        canvas.mpl_connect("resize_event",
                           lambda event, c=canvas: self._on_single_resize(c))

    def _on_single_resize(self, canvas):
        args = getattr(canvas, "_plot_args", None)
        if not self.result or not args:
            return
        self._plot(canvas.figure, *args)

    def _plot(self, fig, method, model):
        fig.canvas._plot_args = (method, model)
        fig.clear()
        ax = fig.add_subplot(111)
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
        ax.plot(xs, ys, "o", color="#4f46e5", markersize=5, label="data")
        line_x = [min(xs), max(xs)]
        ax.plot(line_x, [m.slope * x + m.intercept for x in line_x], "-", color="#ef5b5b",
                linewidth=1.5, label="fit")
        style_axes(ax, "1/T  (1/K)", core.axis_label(method),
                   f"{method} · {model}\nEa {m.ea_kj:.2f} kJ/mol · R² {m.r2:.5f}")
        ax.legend(fontsize=7, frameon=False, loc="best")
        fit_drawing(fig, ax, pad=1.0)

    def _method_tab(self, method):
        page = QWidget()
        lay = QVBoxLayout(page)
        lay.setContentsMargins(12, 10, 12, 10)
        lay.setSpacing(6)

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

    def _export(self):
        if not self.result:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save results", "single_heating_rate_results.csv",
                                              "CSV files (*.csv)")
        if not path:
            return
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
        QMessageBox.information(self, APP_TITLE, f"Saved to\n{path}")


# --------------------------------------------------------------------------
# multi heating rate page
# --------------------------------------------------------------------------

class MultiPage(QWidget):
    def __init__(self, go_home, store=None, parent=None):
        super().__init__(parent)
        self.setObjectName("page")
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
        lab = QLabel("Enter the temperature of each conversion at each heating rate, then press CALCULATE.")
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
        self.trend_check = QCheckBox("Trend line")
        self.trend_check.setToolTip("A least-squares straight line through each method's nine "
                                    "Ea points, drawn dashed beside them.  It is a summary of "
                                    "the trend, not a second set of results.")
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

    def _draw_summary(self):
        """The Ea-against-conversion chart, with an optional straight trend per method."""
        fig = getattr(self, "summary_fig", None)
        if fig is None or not self.result:
            return
        fig.clear()
        ax = fig.add_subplot(111)
        keys = ["kas", "fwo", "iterative"] + (["friedman"] if "friedman" in self.result else [])
        labels = {"kas": "KAS", "fwo": "FWO", "iterative": "Iterative", "friedman": "Friedman"}
        colors = {"kas": "#4f46e5", "fwo": "#ef5b5b", "iterative": "#12a594", "friedman": "#e08c12"}
        trend = bool(getattr(self, "trend_check", None) and self.trend_check.isChecked())
        trends = []
        for k in keys:
            xs = [r["alpha"] for r in self.result[k]]
            ys = [r["ea_kj"] for r in self.result[k]]
            ax.plot(xs, ys, "o-", label=labels[k], color=colors[k], markersize=3.5, linewidth=1.3)
            if trend and len(xs) >= 2:
                slope, intercept, r2 = core.linfit(xs, ys)
                x0, x1 = min(xs), max(xs)
                ax.plot([x0, x1], [slope * x0 + intercept, slope * x1 + intercept],
                        linestyle=(0, (4, 3)), linewidth=1.1, color=colors[k], alpha=0.9)
                trends.append(f"{labels[k]} {slope:+.1f}")
        style_axes(ax, "conversion \u03b1", "Ea (kJ/mol)",
                   "Activation energy against conversion")
        handles, names = ax.get_legend_handles_labels()
        if trend and trends:
            from matplotlib.lines import Line2D
            handles.append(Line2D([], [], linestyle=(0, (4, 3)), color="#6b7280",
                                  linewidth=1.1))
            names.append("dashed: least-squares trend, kJ/mol per \u03b1")
            ax.text(0.995, 0.02, "   ".join(trends), transform=ax.transAxes,
                    fontsize=5.9, color="#6b7280", ha="right", va="bottom")
        ax.legend(handles, names, fontsize=7.2, frameon=False, loc="upper left")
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
            ax.plot(xs, ys, "o", ms=4, color=c, label=f"\u03b1={a:g}  R\u00b2={row['r2']:.5f}")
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
                ax.legend(fontsize=5.4, frameon=False, ncol=3, loc="upper center",
                          bbox_to_anchor=(0.5, -0.26), handletextpad=0.3, columnspacing=0.9)
            elif px < 360:
                ax.legend(fontsize=5.4, frameon=False, ncol=1, loc="upper center",
                          bbox_to_anchor=(0.5, -0.20), handletextpad=0.3, columnspacing=0.9)
            elif px < 520:
                ax.legend(fontsize=5.8, frameon=False, ncol=2, loc="upper center",
                          bbox_to_anchor=(0.5, -0.20), handletextpad=0.3, columnspacing=0.9)
            else:
                ax.legend(fontsize=6.0, frameon=False, ncol=3, loc="upper center",
                          bbox_to_anchor=(0.5, -0.20), handletextpad=0.3, columnspacing=0.9)
        fit_drawing(fig, ax, pad=0.9)
        if short is not None:
            ncol, fs = short
            fig.subplots_adjust(bottom=0.38)
            hs, ns = ax.get_legend_handles_labels()
            fig.legend(hs, ns, fontsize=fs, frameon=False, ncol=ncol,
                       loc="lower center", bbox_to_anchor=(0.5, 0.02),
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

    def _export(self):
        if not self.result:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Save results", "single_heating_rate_results.csv",
                                              "CSV files (*.csv)")
        if not path:
            return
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
        QMessageBox.information(self, APP_TITLE, f"Saved to\n{path}")


# --------------------------------------------------------------------------
# multi heating rate page
# --------------------------------------------------------------------------

SOURCE_BETAS = [5.0, 10.0, 15.0, 20.0]


def _number(text):
    return float(str(text).strip().replace(",", "."))


def _runs_from_sheet(ws):
    starts = []
    for r in range(1, 7):
        for c in range(1, min(ws.max_column, 90) + 1):
            v = ws.cell(r, c).value
            if not isinstance(v, str):
                continue
            t = v.strip().lower().replace(" ", "")
            if not (t.startswith("t") and ("deg" in t or "\u00b0" in t
                                           or t in ("t", "t/c", "t(c)", "t/k", "t(k)",
                                                    "temp", "temp/c", "temp(c)",
                                                    "temperature", "temperature/c",
                                                    "temperature(c)"))):
                continue
            wv = ws.cell(r, c + 1).value
            if isinstance(wv, str) and wv.strip().lower().replace(" ", "").startswith("w"):
                if not any(abs(c - s[1]) < 2 and r == s[0] for s in starts):
                    starts.append((r, c))
    runs = []
    for hr, col in starts:
        rows = []
        for r in range(hr + 1, ws.max_row + 1):
            t = ws.cell(r, col).value
            w = ws.cell(r, col + 1).value
            if isinstance(t, (int, float)) and isinstance(w, (int, float)):
                rows.append((float(t), float(w)))
            elif rows:
                break
        if len(rows) < 3:
            continue
        beta = None
        for c in range(col, min(col + 9, ws.max_column) + 1):
            v = ws.cell(max(hr - 1, 1), c).value
            if isinstance(v, (int, float)) and v > 0:
                beta = float(v)
                break
        runs.append((beta, rows))
    if not runs:
        rows = []
        for r in range(1, ws.max_row + 1):
            t = ws.cell(r, 1).value
            w = ws.cell(r, 2).value
            if isinstance(t, (int, float)) and isinstance(w, (int, float)):
                rows.append((float(t), float(w)))
        if len(rows) >= 3:
            runs.append((None, rows))
    for i, (beta, rows) in enumerate(runs):
        if beta is None:
            runs[i] = (SOURCE_BETAS[i] if i < len(SOURCE_BETAS) else 5.0 * (i + 1), rows)
    return runs


def _read_text(path):
    """The whole file as text, whichever way Excel saved it.

    Excel writes a csv in the Windows code page (cp1252, so the degree sign is
    byte 0xb0) or as UTF-16 when "Unicode Text" is chosen, and neither is valid
    UTF-8.  The byte-order mark settles UTF-16; otherwise UTF-8 is tried first
    and cp1252, which cannot fail, is the last resort.
    """
    raw = open(path, "rb").read()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def _separator(text):
    """The field separator that turns the most lines into a pair of numbers.

    Counting the separators alone is not enough: a semicolon file with decimal
    commas holds twice as many commas as semicolons, and a counting rule would
    split "320,0" in two.
    """
    best, best_hits = ",", -1
    for sep in ("\t", ";", ","):
        hits = 0
        for line in text.splitlines()[:200]:
            parts = [p.strip().strip('"') for p in line.split(sep)]
            if len(parts) < 2:
                continue
            try:
                _number(parts[0])
                _number(parts[1])
            except ValueError:
                continue
            hits += 1
        if hits > best_hits:
            best, best_hits = sep, hits
    return best


def _rows_from_text(text):
    """The runs in the text, as lists of (T, W).

    A header line, a units line or a blank line does not end a run; a run ends
    where the temperature starts again below where the previous block stopped,
    which is what a second run pasted under the first looks like.
    """
    sep = _separator(text)
    blocks, rows = [], []
    for line in text.splitlines():
        if not line.strip():
            if len(rows) >= 3:
                blocks.append(rows)
            rows = []
            continue
        parts = [p.strip().strip('"') for p in line.split(sep)]
        if len(parts) < 2:
            continue
        try:
            rows.append((_number(parts[0]), _number(parts[1])))
        except ValueError:
            continue
    if len(rows) >= 3:
        blocks.append(rows)
    runs = []
    for block in blocks:
        if runs and block[0][0] > runs[-1][-1][0]:
            runs[-1] = runs[-1] + block
        else:
            runs.append(block)
    return runs


def read_source_file(path):
    """Runs of (T in degC, W) from a csv, txt or workbook.

    A csv carries no heating rate, so the beta comes back as None and the page
    keeps the one already in that run's box.
    """
    low = path.lower()
    if low.endswith((".csv", ".txt")):
        return [(None, rows) for rows in _rows_from_text(_read_text(path))]
    try:
        import openpyxl
    except ImportError as exc:      # a build without openpyxl can still read csv
        raise RuntimeError("reading .xlsx needs openpyxl, which this build does not "
                           "carry; save the sheet as .csv and open that instead") from exc
    wb = openpyxl.load_workbook(path, data_only=True)
    for ws in wb.worksheets:
        runs = _runs_from_sheet(ws)
        if runs:
            return runs
    return []


SOURCE_EXAMPLE = [
    [  # one run, (T in degC, W)
        (157.7, 98.9), (158.6, 98.88), (159.5, 98.85), (160.4, 98.83), (161.3, 98.8), (162.2, 98.77),
        (163.1, 98.73), (164, 98.69), (164.9, 98.65), (165.8, 98.6), (166.7, 98.55), (167.6, 98.49),
        (168.5, 98.43), (169.4, 98.36), (170.3, 98.29), (171.2, 98.2), (172.1, 98.11), (173, 98.01),
        (173.9, 97.9), (174.8, 97.78), (175.7, 97.65), (176.6, 97.5), (177.5, 97.34), (178.4, 97.17),
        (179.3, 96.98), (180.2, 96.77), (181.1, 96.54), (182, 96.3), (182.9, 96.02), (183.8, 95.73),
        (184.7, 95.4), (185.6, 95.05), (186.5, 94.66), (187.4, 94.24), (188.3, 93.78), (189.2, 93.28),
        (190.1, 92.73), (191, 92.14), (191.9, 91.49), (192.8, 90.78), (193.7, 90.01), (194.6, 89.18),
        (195.5, 88.27), (196.4, 87.28), (197.3, 86.2), (198.2, 85.03), (199.1, 83.77), (200, 82.39),
        (200.9, 80.89),
    ],
    [  # one run, (T in degC, W)
        (168.6, 98.63), (169.5, 98.61), (170.4, 98.58), (171.3, 98.55), (172.2, 98.52), (173.1, 98.49),
        (174, 98.45), (174.9, 98.41), (175.8, 98.37), (176.7, 98.32), (177.6, 98.27), (178.5, 98.21),
        (179.4, 98.14), (180.3, 98.07), (181.2, 98), (182.1, 97.92), (183, 97.82), (183.9, 97.73),
        (184.8, 97.62), (185.7, 97.5), (186.6, 97.37), (187.5, 97.23), (188.4, 97.07), (189.3, 96.91),
        (190.2, 96.72), (191.1, 96.52), (192, 96.31), (192.9, 96.07), (193.8, 95.81), (194.7, 95.53),
        (195.6, 95.23), (196.5, 94.9), (197.4, 94.54), (198.3, 94.15), (199.2, 93.73), (200.1, 93.26),
        (201, 92.76), (201.9, 92.22), (202.8, 91.63), (203.7, 90.99), (204.6, 90.3), (205.5, 89.55),
        (206.4, 88.74), (207.3, 87.85), (208.2, 86.9), (209.1, 85.87), (210, 84.75), (210.9, 83.54),
        (211.8, 82.23), (212.7, 80.81),
    ],
    [  # one run, (T in degC, W)
        (176.6, 98.35), (177.5, 98.32), (178.4, 98.28), (179.31, 98.24), (180.21, 98.2), (181.11, 98.16),
        (182.01, 98.11), (182.92, 98.05), (183.82, 97.99), (184.72, 97.93), (185.62, 97.85), (186.52, 97.78),
        (187.43, 97.69), (188.33, 97.6), (189.23, 97.5), (190.13, 97.38), (191.03, 97.26), (191.94, 97.13),
        (192.84, 96.99), (193.74, 96.84), (194.64, 96.67), (195.55, 96.48), (196.45, 96.28), (197.35, 96.06),
        (198.25, 95.82), (199.15, 95.57), (200.06, 95.29), (200.96, 94.99), (201.86, 94.66), (202.76, 94.3),
        (203.67, 93.91), (204.57, 93.49), (205.47, 93.04), (206.37, 92.54), (207.27, 92), (208.18, 91.42),
        (209.08, 90.79), (209.98, 90.12), (210.88, 89.38), (211.78, 88.59), (212.69, 87.73), (213.59, 86.8),
        (214.49, 85.77), (215.39, 84.69), (216.3, 83.51), (217.2, 82.25), (218.1, 80.88),
    ],
    [  # one run, (T in degC, W)
        (182, 98.35), (182.9, 98.31), (183.8, 98.27), (184.71, 98.22), (185.61, 98.17), (186.51, 98.11),
        (187.41, 98.05), (188.32, 97.98), (189.22, 97.9), (190.12, 97.82), (191.02, 97.74), (191.93, 97.64),
        (192.83, 97.54), (193.73, 97.42), (194.63, 97.3), (195.53, 97.16), (196.44, 97.02), (197.34, 96.86),
        (198.24, 96.69), (199.14, 96.5), (200.05, 96.3), (200.95, 96.08), (201.85, 95.83), (202.75, 95.57),
        (203.65, 95.29), (204.56, 94.98), (205.46, 94.65), (206.36, 94.29), (207.26, 93.9), (208.17, 93.48),
        (209.07, 93.02), (209.97, 92.51), (210.87, 91.98), (211.77, 91.4), (212.68, 90.77), (213.58, 90.09),
        (214.48, 89.36), (215.38, 88.57), (216.29, 87.71), (217.19, 86.79), (218.09, 85.77), (218.99, 84.69),
        (219.9, 83.53), (220.8, 82.27), (221.7, 80.92),
    ],
]


class SourceStore:
    """The one copy of the source data, shared by the source, single and multi pages.

    Nothing is copied from page to page: both calculation pages read this object
    when they run, and version changes whenever the data or a setting does, so a
    page that is out of date refreshes instead of showing a stale copy.
    """

    def __init__(self):
        self.runs = [{"beta": b, "rows": list(r)} for b, r in zip(SOURCE_BETAS, SOURCE_EXAMPLE)]
        self.current = 0
        self.smooth = True
        self.window = 9
        self.fit_window = False
        self.fit_lo = 0.05
        self.fit_hi = 0.95
        self.version = 0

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
        res = core.source_run([r[0] for r in rows], [r[1] for r in rows], run["beta"],
                              smooth=self.smooth, window=self.window)
        pairs = [(t, a) for (t, w), a in zip(rows, res["alpha"])]
        if self.fit_window:
            pairs = [(t, a) for t, a in pairs if self.fit_lo <= a <= self.fit_hi]
        return pairs, res, run

    def single_note(self):
        pairs, res, run = self.single_pairs()
        if res is None:
            return ""
        bits = [f"Source: run {self.current + 1}, \u03b2 {run['beta']:g} \u00b0C/min, "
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
        betas, temps, rates, points = [], [], [], 0
        for i, run in runs:
            g = core.run_to_grid(alphas, [x[0] for x in run["rows"]],
                                 [x[1] for x in run["rows"]], run["beta"],
                                 smooth=self.smooth, window=self.window)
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
        return (f"Source: {n_runs} run{'s' if n_runs != 1 else ''} "
                f"(\u03b2 {', '.join(betas)} \u00b0C/min), "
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
        self.beta_edit = QLineEdit()
        self.beta_edit.setFixedWidth(70)
        self.beta_edit.editingFinished.connect(self._beta_changed)
        row.addWidget(self.beta_edit)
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
                      "The two right-hand columns are computed, not typed.")
        hint.setObjectName("muted")
        hint.setWordWrap(True)
        cv.addWidget(hint)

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

        self._rebuild_run_box()
        self._load_run(0)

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


    def _beta(self):
        try:
            b = _number(self.beta_edit.text())
        except ValueError:
            raise ValueError("the heating rate must be a number")
        if b <= 0:
            raise ValueError("the heating rate must be positive")
        return b

    def _beta_changed(self):
        self.runs[self.current]["beta"] = self._beta()
        self._rebuild_run_box()
        self._refresh()

    def _rebuild_run_box(self):
        self._updating = True
        self.run_box.clear()
        for i, run in enumerate(self.runs):
            n = len(run["rows"])
            self.run_box.addItem(f"Run {i + 1}  \u00b7  \u03b2 = {run['beta']:g}  ({n} rows)")
        self.run_box.setCurrentIndex(self.current)
        self._updating = False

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
        self.beta_edit.setText(f"{run['beta']:g}")
        self.table.clearContents()
        self.table.setRowCount(max(len(run["rows"]) + 2, 12))
        for r, (t, w) in enumerate(run["rows"]):
            self.table.setItem(r, 0, QTableWidgetItem(f"{t:g}"))
            self.table.setItem(r, 1, QTableWidgetItem(f"{w:g}"))
        self._updating = False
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
            if not ts or not ws:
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
            res = core.source_run([r[0] for r in rows], [r[1] for r in rows], self._beta(),
                                  smooth=smooth, window=window)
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
        try:
            runs = read_source_file(path)
        except Exception as exc:      # noqa: BLE001
            QMessageBox.warning(self, APP_TITLE, f"Could not read that file:\n{exc}")
            return
        if not runs:
            QMessageBox.warning(self, APP_TITLE, "No columns of T and W were found in that file.")
            return
        while len(self.runs) < len(runs):
            self.runs.append({"beta": SOURCE_BETAS[len(self.runs) % 4], "rows": []})
        for i, (beta, rows) in enumerate(runs):
            kept = self.runs[i]["beta"] if i < len(self.runs) else SOURCE_BETAS[i % 4]
            self.runs[i] = {"beta": beta if beta else kept, "rows": rows}
        # runs beyond the ones in the file are emptied, so no example rows are
        # left behind looking like part of his data
        for i in range(len(runs), len(self.runs)):
            self.runs[i] = {"beta": self.runs[i]["beta"], "rows": []}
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

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_TITLE)
        self.resize(1180, 740)
        self.setMinimumSize(980, 640)
        self.setStyleSheet(STYLE)

        central = QWidget()
        root = QVBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        bar = QFrame()
        bar.setObjectName("topbar")
        bar.setFixedHeight(66)
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(26, 0, 18, 0)
        bl.setSpacing(12)
        brand = QLabel(APP_TITLE)
        brand.setObjectName("brand")
        bl.addWidget(brand)
        brandsub = QLabel("Thermal-kinetics analysis")
        brandsub.setObjectName("brandsub")
        bl.addWidget(brandsub)
        bl.addStretch(1)
        about = QPushButton("About")
        about.setObjectName("aboutbtn")
        about.setCursor(Qt.PointingHandCursor)
        about.clicked.connect(self._show_about)
        bl.addWidget(about)
        root.addWidget(bar)

        self.stack = QStackedWidget()
        self.store = SourceStore()
        self.home = HomePage(self._show_single, self._show_multi, self._show_source)
        self.single = SinglePage(self._go_home, self.store)
        self.multi = MultiPage(self._go_home, self.store)
        self.source = SourcePage(self._go_home, self._show_multi, self._show_single, self.store)
        self.source.multi_page = self.multi
        self.source.single_page = self.single
        self.stack.addWidget(self.home)
        self.stack.addWidget(self.single)
        self.stack.addWidget(self.multi)
        self.stack.addWidget(self.source)
        root.addWidget(self.stack, 1)
        self.setCentralWidget(central)

    def _go_home(self):
        self.stack.setCurrentWidget(self.home)

    def _show_single(self):
        self.stack.setCurrentWidget(self.single)

    def _show_multi(self):
        self.stack.setCurrentWidget(self.multi)

    def _show_source(self):
        self.stack.setCurrentWidget(self.source)

    def _show_about(self):
        AboutDialog(self).exec()


def layouttest(out_dir: str) -> int:
    """Drive every divider to its extremes and record what happens.

    Used to check a built program without clicking:
        "Kinetic Models.exe" --layouttest C:\\path\\out
    Writes layout.txt and one PNG per extreme beside it.
    """
    import os
    from PySide6.QtCore import QPoint
    from PySide6.QtTest import QTest
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg

    app = QApplication.instance() or QApplication(sys.argv[:1])
    os.makedirs(out_dir, exist_ok=True)
    win = MainWindow()
    win.resize(980, 640)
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

    win.grab().save(os.path.join(out_dir, "home.png"))
    lines.append(f"home page minimum width needed: {win.home.minimumSizeHint().width()}")

    win._show_single()
    pump()
    win.single.calculate()
    pump()
    lines.append(f"single page: input card hidden={not win.single.input_card.isVisible()}, "
                 f"tabs {win.single.tabs.width()}x{win.single.tabs.height()}")
    exercise("single", win.single.tabs, "single")

    win._show_multi()
    pump()
    win.multi.calculate()
    pump()
    exercise("multi", win.multi.tabs, "multi")

    # the trend line, on and off, on the summary
    win.multi.tabs.setCurrentIndex(0)
    pump()
    win.multi.trend_check.setChecked(True)
    pump(15)
    win.grab().save(os.path.join(out_dir, "summary-trend.png"))
    win.multi.trend_check.setChecked(False)
    pump()

    win._show_source()
    pump()
    win.grab().save(os.path.join(out_dir, "source.png"))
    lines.append(f"source page: smooth ticked={win.source.smooth_check.isChecked()}, "
                 f"window {win.source.window_box.currentText()}, "
                 f"summary '{win.source.summary.text()}'")

    worst = max(voids) if voids else (0, "")
    lines.append(f"empty band: worst {worst[0]} px ({worst[1]}), "
                 f"states over 12 px: {sum(1 for v, _ in voids if v > 12)} of {len(voids)}")
    with open(os.path.join(out_dir, "layout.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


def pdftest(out_dir: str) -> int:
    """Click the lecture button and record what it opened.

    Used to check a built program without a person clicking:
        "Kinetic Models.exe" --pdftest C:\\path\\out
    Writes pdftest.txt and home-pdf.png beside it.
    """
    from PySide6.QtTest import QTest

    app = QApplication.instance() or QApplication(sys.argv[:1])
    os.makedirs(out_dir, exist_ok=True)
    win = MainWindow()
    win.resize(980, 640)
    win.show()
    for _ in range(12):
        app.processEvents()

    home = win.home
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
    lines.append(f"button label {home.pdf_btn.text()!r}")

    QTest.mouseClick(home.pdf_btn, Qt.LeftButton)
    for _ in range(12):
        app.processEvents()
    lines.append(f"message on the page after one click: {home.pdf_status.text()!r}")
    lines.append(f"'open the folder' button shown: {home.pdf_folder_btn.isVisible()}")
    win.grab().save(os.path.join(out_dir, "home-pdf.png"))

    if home.pdf_folder_btn.isVisible():
        QTest.mouseClick(home.pdf_folder_btn, Qt.LeftButton)
        for _ in range(12):
            app.processEvents()
        lines.append(f"message on the page after the folder button: {home.pdf_status.text()!r}")
        win.grab().save(os.path.join(out_dir, "home-pdf-folder.png"))

    with open(os.path.join(out_dir, "pdftest.txt"), "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


def selftest(out_path: str) -> int:
    """Run the example data through both analyses and write the key numbers.

    Used to check a built program without clicking anything:
        "Kinetic Models.exe" --selftest C:\\path\\out.txt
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
    with open(out_path, "w", encoding="utf-8") as fh:
        fh.write("\n".join(lines) + "\n")
    return 0


def main():
    if "--layouttest" in sys.argv:
        idx = sys.argv.index("--layouttest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "layouttest"
        sys.exit(layouttest(out))
    if "--pdftest" in sys.argv:
        idx = sys.argv.index("--pdftest")
        out = sys.argv[idx + 1] if len(sys.argv) > idx + 1 else "pdftest"
        sys.exit(pdftest(out))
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
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
