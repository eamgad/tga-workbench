# Kinetic Models v2.0 (private build repository)

Private source and build repository for Kinetic Models v2.0, the Windows program
published at https://github.com/eamgad/eamgad.github.io/releases/tag/kinetic-models-v2.0

This is the v1.14 source with three faults fixed; FIXES.md records each fault and
the before/after checks.

    src/kinetics_app.py        the app, with the file loader fixed
    src/kinetics/core.py       the calculations, with alpha independent of T
    src/kinetics_about.py      the About dialog and the version constant
    src/Kinetic Models.spec    PyInstaller one-file configuration
    src/KM.pdf                 the lecture PDF bundled into the exe

## Build

Windows only: PyInstaller does not cross compile. Push to `main`, or run the
"Build Kinetic Models v2.0" workflow by hand. The workflow installs the pinned
versions, runs

    pyinstaller --noconfirm --clean "Kinetic Models.spec"

in `src`, runs the built exe with `--selftest` and fails unless the thirteen
self-test lines match the values in FIXES.md, then uploads
`dist/Kinetic Models v2.0.exe` as a build artifact.

Keep this repository private. The program is distributed as an exe only.
