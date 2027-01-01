"""About dialog for TGA Workbench: program information and the author's CV.

The CV text is kept here, in one place, so it is easy to correct.
Facts come from the author's own CV, supplied 14 December 2026.

Deliberately left out of the visible About text: home address, date of birth,
marital status, mobile number and personal e-mail addresses. Add them back here
only if the author asks for them in the app.
"""

from __future__ import annotations

import os

from PySide6.QtCore import Qt, QStandardPaths, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

APP_TITLE = "TGA Workbench"
APP_VERSION = "3.0.16"
BUILD_DATE = "1 January 2027"

ORCID_URL = "https://orcid.org/0000-0002-3458-3502"
ORCID_DISPLAY = "0000-0002-3458-3502"
YOUTUBE_URL = "https://youtube.com/@compuchem"
SCHOLAR_URL = "http://scholar.google.com/citations?user=-QogXwUAAAAJ"

AUTHOR_NAME = "Prof. Dr. Elshafie Ahmed Mahmoud Gad"
AUTHOR_TITLE = "Professor of Petroleum and Petrochemicals"
AUTHOR_INSTITUTE = "Egyptian Petroleum Research Institute (EPRI), Nasr City, Cairo, Egypt"

PROFILE = (
    "Physical chemist, working on petroleum, refining, "
    "petrochemicals, polymers and surface-active agents. Long research and industrial "
    "experience in applied physical chemistry: polymer-cement composites, concrete "
    "superplasticizers, computational chemistry and QSPR, and nanoparticle and "
    "surfactant interactions. Current interests are computational science and "
    "statistical analysis."
)

# The author's own words, added at his request.
ACKNOWLEDGEMENT = (
    "Thanks to Prof. Dr. Mahmoud Mousa, Professor of Physical Chemistry, Faculty of "
    "Science, Benha University, Egypt, for his assistance in the scientific basis of "
    "the kinetics of thermal decomposition of solids."
)

QUALIFICATIONS = [
    ("PhD, Physical Chemistry", "Faculty of Science, Ain Shams University, Cairo", "1989"),
    ("MSc, Physical Chemistry", "Faculty of Science, Ain Shams University, Cairo", "1985"),
    ("BSc, Chemistry", "Faculty of Science, Ain Shams University, Cairo", "1977"),
]

POSITIONS = [
    ("Professor of Petroleum and Petrochemicals",
     "Egyptian Petroleum Research Institute (EPRI)", "2001 to present"),
    ("Professor, Chemistry Department, Faculty of Applied Science",
     "Umm Al-Qura University, Saudi Arabia", "2005 to 2015"),
    ("Project Leader, Cairo Development Center",
     "Fosroc International Group", "1998 to 2002"),
    ("Associate Professor, Researcher, Lecturer Assistant, Research Assistant, Chemist",
     "Egyptian Petroleum Research Institute (EPRI)", "1979 to 2001"),
]

INTERESTS = (
    "Mechanism of solid-state decomposition by iso-conversional and model-fitting "
    "methods; thermodynamic parameters of adsorption and micellization; QSPR modelling; "
    "HLB and critical micelle concentration calculations; computational chemistry with "
    "ORCA, Quantum ESPRESSO and AutoDock; concrete admixture and polymer-cement work."
)

PUBLICATIONS = [
    ("Kammar, E. A., Gad, E. A. M. &amp; Mousa, M. A. (2022). Kinetics of thermal "
     "decomposition of ammonium perchlorate with nanocrystals of Ni<sub>x</sub>Co<sub>1-x</sub>Fe<sub>2</sub>O<sub>4</sub> "
     "ferrites. <i>Journal of Thermal Analysis and Calorimetry</i>, 147, 8119-8135."),
    ("Mohamed, W. A. A. et al. &amp; Gad, E. A. M. (2022). Degradation of local Brilliant "
     "Blue R dye with PVDF/MWCNTs/TiO<sub>2</sub> photocatalysts and plasma discharge. "
     "<i>Journal of Environmental Chemical Engineering</i>, 10(1), 106854."),
    ("Gad, E. A. M. et al. (2021). Comparative study on quantum descriptors, molecular "
     "docking and dynamic simulation of antiviral drugs with Covid-19. <i>Egyptian "
     "Journal of Petroleum</i>, 30(1), 15-23."),
    ("Gad, E. A. M., Kamar, E. M. &amp; Mousa, M. A. (2020). Electronic and photovoltaic "
     "properties of chromen-2-one-based organic dyes for dye-sensitized solar cells. "
     "<i>Egyptian Journal of Petroleum</i>, 29(2), 203-209."),
    ("Gad, E. A. M., Habib, A. O. &amp; Mousa, M. M. (2018). Understanding the mechanism "
     "of decomposition reactions of neat and superplasticized ordinary Portland cement "
     "pastes using thermal analysis. <i>Journal of Silicate Based and Composite "
     "Materials</i>, 70(4), 118-124."),
    ("Al-Fahemi, J. H., Abdallah, M., Gad, E. A. M. &amp; Jahadly, B. A. A. L. (2016). "
     "Melatonin drug as a safe corrosion inhibitor for carbon steel, studied by DFT. "
     "<i>Journal of Molecular Liquids</i>, 222, 1157-1163."),
]

PUBLICATION_NOTE = (
    "Earlier papers from 1985 onwards are listed in the ORCID record, which also carries "
    "the full list."
)

PROFILE_PAGE_NAMES = (
    "Prof.Dr.ElshafieGad.html",
    "Prof. Dr. Elshafie Gad.html",
)


def profile_page_url() -> QUrl:
    """The local profile page if it is on the Desktop, otherwise the ORCID record."""
    desktop = QStandardPaths.writableLocation(QStandardPaths.DesktopLocation)
    if desktop:
        for name in PROFILE_PAGE_NAMES:
            path = os.path.join(desktop, name)
            if os.path.exists(path):
                return QUrl.fromLocalFile(path)
    return QUrl(ORCID_URL)


ABOUT_STYLE = """
QDialog { background: #f4f5fb; }
QWidget#aboutbody { background: #f4f5fb; }
QFrame#abouthead {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #4f46e5, stop:0.5 #7c3aed, stop:1 #db2777);
    border: none;
}
QLabel#abouttitle { color: #ffffff; font-size: 27px; font-weight: 700; }
QLabel#aboutsub { color: #efeaff; font-size: 15px; }
QLabel { color: #1b1d23; font-size: 15px; }
QLabel#name { font-size: 22px; font-weight: 700; color: #2b1a63; }
QLabel#role { font-size: 16px; color: #4b3f7a; }
QLabel#sect { font-size: 16px; font-weight: 700; color: #4f46e5; }
QLabel#body { font-size: 15px; }
QLabel#fine { font-size: 13px; color: #5b6172; }
QLabel#pub { font-size: 14px; color: #262a3a; }
QFrame#block {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
        stop:0 #ffffff, stop:1 #f7f4ff);
    border: 1px solid #e2ddf7; border-radius: 12px;
}
QPushButton {
    background: #eceef9; color: #26293a; border: 1px solid #d9dcea;
    border-radius: 9px; padding: 9px 16px; font-size: 15px;
}
QPushButton:hover { background: #e2e4f4; }
QPushButton#primary {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4f46e5, stop:1 #db2777);
    color: #ffffff; border: none; font-weight: 700;
}
QPushButton#primary:hover {
    background: qlineargradient(x1:0, y1:0, x2:1, y2:0, stop:0 #4338ca, stop:1 #be185d);
}
QScrollArea { border: none; background: #f4f5fb; }
QScrollBar:vertical { background: #eef0f7; width: 12px; margin: 0; }
QScrollBar::handle:vertical { background: #c9cde0; border-radius: 6px; min-height: 26px; }
"""


def _label(text: str, name: str = "body", rich: bool = False) -> QLabel:
    lab = QLabel(text)
    lab.setObjectName(name)
    lab.setWordWrap(True)
    if rich:
        lab.setTextFormat(Qt.RichText)
    lab.setTextInteractionFlags(Qt.TextSelectableByMouse)
    return lab


def _block(rows) -> QFrame:
    """A rounded block listing dated positions or qualifications."""
    frame = QFrame()
    frame.setObjectName("block")
    lay = QVBoxLayout(frame)
    lay.setContentsMargins(16, 12, 16, 12)
    lay.setSpacing(10)
    for role, place, when in rows:
        line = QLabel(
            f'<span style="font-size:16px; font-weight:600;">{role}</span><br>'
            f'<span style="font-size:14px; color:#3f4557;">{place}</span><br>'
            f'<span style="font-size:13px; color:#6b7280;">{when}</span>'
        )
        line.setWordWrap(True)
        line.setTextFormat(Qt.RichText)
        lay.addWidget(line)
    return frame


class AboutDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("About " + APP_TITLE)
        self.resize(880, 700)
        self.setMinimumSize(720, 560)
        self.setStyleSheet(ABOUT_STYLE)

        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        head = QFrame()
        head.setObjectName("abouthead")
        hl = QVBoxLayout(head)
        hl.setContentsMargins(28, 22, 28, 22)
        hl.setSpacing(4)
        t = QLabel(APP_TITLE)
        t.setObjectName("abouttitle")
        hl.addWidget(t)
        s = QLabel("Thermal-kinetics analysis for single and multi heating-rate data")
        s.setObjectName("aboutsub")
        hl.addWidget(s)
        v = QLabel(f"Version {APP_VERSION}  ·  built {BUILD_DATE}")
        v.setObjectName("aboutsub")
        hl.addWidget(v)
        outer.addWidget(head)

        body = QWidget()
        body.setObjectName("aboutbody")
        bl = QVBoxLayout(body)
        bl.setContentsMargins(28, 20, 28, 18)
        bl.setSpacing(14)

        bl.addWidget(_label(AUTHOR_NAME, "name"))
        bl.addWidget(_label(AUTHOR_TITLE, "role"))
        bl.addWidget(_label(AUTHOR_INSTITUTE, "fine"))

        bl.addWidget(_label("Profile", "sect"))
        bl.addWidget(_label(PROFILE))

        bl.addWidget(_label("Acknowledgement", "sect"))
        bl.addWidget(_label(ACKNOWLEDGEMENT))

        bl.addWidget(_label("Qualifications", "sect"))
        bl.addWidget(_block(QUALIFICATIONS))

        bl.addWidget(_label("Positions", "sect"))
        bl.addWidget(_block(POSITIONS))

        bl.addWidget(_label("Research interests", "sect"))
        bl.addWidget(_label(INTERESTS))

        bl.addWidget(_label("Selected publications", "sect"))
        for entry in PUBLICATIONS:
            bl.addWidget(_label("•  " + entry, "pub", rich=True))
        bl.addWidget(_label(PUBLICATION_NOTE, "fine"))

        bl.addWidget(_label("Links", "sect"))
        links = QLabel(
            f'<p style="margin:0 0 8px 0; font-size:16px;">'
            f'<a href="{ORCID_URL}">ORCID record {ORCID_DISPLAY}</a></p>'
            f'<p style="margin:0 0 8px 0; font-size:16px;">'
            f'<a href="{YOUTUBE_URL}">YouTube channel @compuchem</a></p>'
            f'<p style="margin:0 0 8px 0; font-size:16px;">'
            f'<a href="{SCHOLAR_URL}">Google Scholar</a></p>'
        )
        links.setObjectName("body")
        links.setTextFormat(Qt.RichText)
        links.setOpenExternalLinks(True)
        links.setTextInteractionFlags(Qt.TextBrowserInteraction)
        bl.addWidget(links)

        bl.addWidget(_label("About this program", "sect"))
        bl.addWidget(_label(
            "TGA Workbench runs the two analyses from your Excel workbooks offline, "
            "with no internet connection. Single heating rate screens the Coats-Redfern, "
            "Wanjun, Madhusudanan-Krishnan-Ninan and Tang integral methods over 20 "
            "reaction models and adds the thermodynamic parameters. Multi heating rate "
            "runs Kissinger-Akahira-Sunose, Flynn-Wall-Ozawa, Friedman and the iterative "
            "procedure over your grid of conversions and heating rates. Results can be "
            "exported to CSV."
        ))
        bl.addWidget(_label(
            "Every number was checked against the workbooks: 47 of the 68 single-rate "
            "model fits match exactly, and KAS and the iterative procedure match exactly. "
            "FWO matches within 0.003 percent at eight conversions; at alpha = 0.7 your "
            "sheet's pasted value, 183.50 kJ/mol, does not come from its own temperatures, "
            "which give 179.17, so the program computes that one from the temperatures too. "
            "Friedman is computed from measured dalpha/dt when you supply it, and otherwise "
            "from dalpha/dT taken from your conversion table. Rankings by R squared are "
            "fits, not proof of a mechanism.", "fine"))
        bl.addStretch(1)

        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setWidget(body)
        outer.addWidget(scroll, 1)

        foot = QWidget()
        fl = QHBoxLayout(foot)
        fl.setContentsMargins(28, 10, 28, 16)
        fl.setSpacing(12)
        fl.addWidget(_label("CV details supplied by the author. The profile button opens "
                            "the HTML file on your Desktop (Prof.Dr.ElshafieGad.html); if "
                            "that file is not there, the ORCID record opens instead.", "fine"), 1)

        prof = QPushButton("Open Desktop profile page")
        prof.setObjectName("primary")
        prof.setCursor(Qt.PointingHandCursor)
        prof.clicked.connect(self._open_profile)
        fl.addWidget(prof)

        orcid_btn = QPushButton("Open ORCID record")
        orcid_btn.setCursor(Qt.PointingHandCursor)
        orcid_btn.clicked.connect(lambda: QDesktopServices.openUrl(QUrl(ORCID_URL)))
        fl.addWidget(orcid_btn)

        close = QPushButton("Close")
        close.clicked.connect(self.accept)
        fl.addWidget(close)
        outer.addWidget(foot)

    def _open_profile(self):
        QDesktopServices.openUrl(profile_page_url())
