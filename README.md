# TGA Workbench

Source and build repository for TGA Workbench, the Windows program for
thermogravimetric analysis. It runs two analyses, taken from the two Excel workbooks:

    Single heating rate   Coats-Redfern, Wanjun et al, Madhusudanan-Krishnan-Ninan
                          and Tang et al screened over 20 reaction models, with the
                          thermodynamic parameters at the peak temperature.

    Multi heating rate    Kissinger-Akahira-Sunose, Flynn-Wall-Ozawa, Friedman and the
                          iterative isoconversional procedure over a grid of
                          conversions and heating rates.

Both run offline and read the data from the user's own workbook: csv, txt and every
xlsx layout the reader accepts. Nothing is invented to stand in for a cell the file
does not carry.

The program is published from the eamgad.github.io repository, as an exe in its
releases: https://github.com/eamgad/eamgad.github.io/releases

This repository holds the source. FIXES.md records each fault found and fixed, with
the before and after checks.

    src/kinetics_app.py        the app
    src/kinetics/core.py       the calculations
    src/kinetics/workbooks.py  the reader: csv, txt and every xlsx layout it accepts
    src/kinetics_about.py      the About dialog and the version constant
    src/TGA Workbench.spec     PyInstaller one-file configuration
    src/KM.pdf                 the lecture PDF bundled into the exe
    src/assets/tga-workbench-presentation.pptx
                               the talk bundled into the exe, opened by Presentation

## Build

Windows only: PyInstaller does not cross compile. Push to `main`, or run the
"Build TGA Workbench v3.0.17" workflow by hand. The workflow installs the pinned
versions, runs

    pyinstaller --noconfirm --clean "TGA Workbench.spec"

in `src`, runs the built exe with `--selftest` and fails unless every line matches
(the documented numbers, the workbook layouts, then the deck carried inside the
build: its name, its slide count, its size and its sha256), then uploads
`dist/TGA Workbench 3.0.17.exe` as a build artifact.

This repository is public. The program is distributed as an exe only, and no
user's data file is part of it: the self test writes the workbook layouts it
reads instead of carrying a real file.
