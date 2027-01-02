"""The talk that ships with the program: the deck, carried inside the build.

The deck is a data file in the package, so a one-file exe carries it the same
way it carries the lecture notes: no download, no internet, nothing to find on
the machine.  It is copied out to the machine's own temporary folder before it
is opened, because the folder a one-file exe unpacks into is deleted when the
program exits, and PowerPoint is still reading the file after that.
"""

from __future__ import annotations

import os
import shutil
import sys
import tempfile

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices

from kinetics_about import APP_VERSION

DECK_NAME = "tga-workbench-presentation.pptx"


def bundle_folder():
    """Where the files packed inside the program are unpacked at run time."""
    return getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))


def presentation_path():
    """The deck as it sits in this build, or an empty string if it is not there.

    In the source tree and in a one-file exe the deck sits in an assets folder
    beside the program's own modules, so the same line finds it in both.
    """
    here = os.path.dirname(os.path.abspath(__file__))
    for folder in (os.path.join(bundle_folder(), "assets"),
                   os.path.join(here, "assets")):
        candidate = os.path.join(folder, DECK_NAME)
        if os.path.isfile(candidate):
            return candidate
    return ""


def staged_path():
    """Where the copy that is opened is written: one folder per version.

    One path, reused: a second press overwrites the copy rather than leaving a
    pile of decks in the temp folder, and the copy is only rewritten when its
    size differs, so a viewer already open on it is not disturbed for nothing.
    """
    folder = os.path.join(tempfile.gettempdir(), "TGA-Workbench-%s" % APP_VERSION)
    return os.path.join(folder, DECK_NAME)


def stage():
    """Copy the deck out of the program.  Returns ``(path, problem)``.

    ``path`` is "" when the build carries no deck; ``problem`` is "" when the
    copy is on disk and ready to open, and otherwise "missing" or "copy".
    """
    source = presentation_path()
    if not source:
        return "", "missing"
    target = staged_path()
    try:
        if not (os.path.isfile(target)
                and os.path.getsize(target) == os.path.getsize(source)):
            os.makedirs(os.path.dirname(target), exist_ok=True)
            partial = target + ".part"
            shutil.copyfile(source, partial)
            os.replace(partial, target)
    except OSError:
        return "", "copy"
    return target, ""


def open_presentation():
    """Stage the deck and hand it to whatever the machine uses for a .pptx.

    Returns ``(path, problem)``.  ``path`` is "" when the build carries no deck.
    ``problem`` is "" when the deck reached a viewer, and otherwise says which
    of the three things went wrong: "missing", "copy" or "viewer".  The window
    turns that into a sentence, because a button that fails silently, or blames
    the wrong thing, is worse than no button at all.
    """
    target, problem = stage()
    if problem:
        return target, problem
    if not QDesktopServices.openUrl(QUrl.fromLocalFile(target)):
        return target, "viewer"
    return target, ""
