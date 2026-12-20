# Kinetic Models v2.0.2 (private build repository)

Private source and build repository for Kinetic Models v2.0.2, the Windows program
published at https://github.com/eamgad/eamgad.github.io/releases/tag/kinetic-models-v2.0.2

This is the v1.14 source with the faults fixed; FIXES.md records each fault and the
before/after checks. v2.0.2 adds the workbook reader in src/kinetics/workbooks.py and
bundles openpyxl, which is what reads .xlsx.

    src/kinetics_app.py        the app, with the file loader fixed
    src/kinetics/core.py       the calculations, with alpha independent of T
    src/kinetics/workbooks.py  the reader: csv, txt and every xlsx layout it accepts
    src/kinetics_about.py      the About dialog and the version constant
    src/Kinetic Models.spec    PyInstaller one-file configuration
    src/KM.pdf                 the lecture PDF bundled into the exe

## Build

Windows only: PyInstaller does not cross compile. Push to `main`, or run the
"Build Kinetic Models v2.0.2" workflow by hand. The workflow installs the pinned
versions, runs

    pyinstaller --noconfirm --clean "Kinetic Models.spec"

in `src`, runs the built exe with `--selftest` and fails unless every line matches
(the thirteen documented numbers, then the workbook layouts), then uploads
`dist/Kinetic Models v2.0.exe` as a build artifact.

Keep this repository private. The program is distributed as an exe only.
