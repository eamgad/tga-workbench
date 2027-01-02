# Kinetic Models v1.14, fixed

This folder holds the source the v1.14 exe was built from, with three faults fixed
and the calculations checked. Read "Where this source comes from" first, because
it is not the original file tree.

## Where this source comes from

The archive "Kinetic Models v1.1 source and build handoff" contains v1.1 only. v1.1
has no Source data page: no Run selector, no "Load .xlsx or .csv", no smoothing,
no fit window. In v1.1 you type T and alpha by hand and alpha is never computed
from W. All three faults are in code that the archive does not contain.

The v1.14 source was never archived either. GitHub carries the exe and the PDF,
nothing else, and the machine that built the exe is gone. What survives is the
record of the build session itself, so the tree here was rebuilt by replaying that
session's 566 recorded file edits onto the v1.1 tree.

The rebuild is checkable. The app's own self test prints the thirteen lines the
v1.1 handoff says a rebuild must reproduce, and they come out digit for digit:

    single_model=F2
    single_method=Tang et al
    single_r2=0.9985166936
    single_ea_kj=222.009838
    single_a_per_min=1.500209e+26
    thermo_tp_k=450.0
    thermo_ds_j=210.4212
    thermo_dh_kj=218.2685
    thermo_dg_kj=123.5790
    kas_mean_kj=172.716752
    fwo_mean_kj=173.058689
    iterative_mean_kj=172.967669
    kas_first_kj=157.042031

One piece is not original. The built-in example data (SOURCE_EXAMPLE) was read
from the workbook "Free Model methods", which is not in the archive. It has been
rebuilt to the same shape, four runs of 49, 50, 47 and 45 rows with the same
temperature ranges and the same first and last weights, from a first-order model
with Ea = 170 kJ/mol. Your own files replace it as soon as you load one, so it
only changes the demo rows. If you want the original back, load your workbook and
the table is yours again.

## Fault 1: alpha and d-alpha/dt stay empty

alpha = (W1 - W)/(W1 - Wf) needs only the weights. d-alpha/dt = (delta alpha/delta T)/beta
needs the temperature as well. Both were computed by one function, core.source_run,
which raised "the temperature must rise from row to row" as soon as any two
neighbouring rows had the same temperature or a temperature that fell. That is
ordinary in a TGA export: an isothermal hold at the start or the end, or two rows
that round to the same temperature. One such row emptied both columns for the
whole run, and the only sign of it was a message in the summary line.

Changed in kinetics/core.py:

    alpha is now formed first, from the weights alone, and is never affected by
    the temperature column;
    a row whose temperature does not rise gets a blank d-alpha/dt instead of
    killing the column, and the row numbers are reported in the summary line;
    run_to_grid skips those blank rows when it interpolates.

## Fault 2: a csv file could not be loaded

read_source_file opened every csv as UTF-8 only. Excel on Windows writes a csv in
the Windows code page, where the degree sign is byte 0xb0, and writes "Unicode
Text" as UTF-16. Neither is valid UTF-8, so both raised UnicodeDecodeError and the
app showed "Could not read that file: 'utf-8' codec can't decode byte 0xb0".

The separator handling was worse than failing. It replaced every semicolon with a
comma and then split on commas, so a semicolon file with decimal commas, which is
what Excel writes in an Arabic or European locale, turned "320,0;98,59" into
T = 320.0 and W = 0.0. Every row was wrong and nothing said so.

Changed in kinetics_app.py:

    _read_text reads the bytes and picks the encoding: UTF-16 when there is a
    byte-order mark, otherwise UTF-8, otherwise cp1252, which cannot fail;
    _separator picks the separator that turns the most lines into a pair of
    numbers, so a semicolon file with decimal commas is split on semicolons;
    _rows_from_text returns one run per temperature restart, so several runs
    pasted one under another become several runs;
    quoted fields are accepted, and a missing openpyxl now says so plainly
    instead of failing on the import.

## Fault 3: T and W from an xlsx

The multi-run detector looked for a header cell starting with T that contained
"deg" or a degree sign, or was exactly t, t/c or t(c). "T (C)", which is what
everybody types, was not recognised, so the reader fell back to columns A and B
and loaded only the first run, with the heating rate lost.

Changed in kinetics_app.py: the header test ignores spaces and also accepts
t/k, t(k), temp, temp/c, temp(c), temperature, temperature/c and temperature(c).

Also changed: a csv carries no heating rate, so it now comes back as None and the
page keeps the beta already in that run's box, instead of forcing every run to
5 C/min. Three csv files at 5, 10 and 20 used to arrive as three runs at 5, which
made FWO divide by zero and KAS return nonsense. And after a load, run boxes
beyond the runs in the file are emptied, so a three-run workbook no longer leaves
the demo rows sitting in a fourth run looking like part of your data.

## Before and after, on the same files

Files in testdata, built by tools/make_data.py from a first-order model with a
known answer (Ea = 170.0 kJ/mol, A = 1e13 1/min, three runs at 5, 10 and 20 C/min,
W from 98.59 to 80.89).

    file                 v1.14                                  fixed
    plain_b10.csv        ok 1 run, 69 rows                      ok 1 run, 69 rows
    euro_b10.csv         FAIL UnicodeDecodeError                ok 1 run, 69 rows
    utf16_b10.csv        FAIL UnicodeDecodeError                ok 1 run, 69 rows
    threecol_b10.csv     ok 1 run, 69 rows                      ok 1 run, 69 rows
    noheader_b10.csv     ok 1 run, 69 rows                      ok 1 run, 69 rows
    stacked_runs.csv     ok 1 run, 212 rows                     ok 3 runs, 86/69/57
    one_run.xlsx         ok 1 run, 86 rows                      ok 1 run, 86 rows
    three_runs.xlsx      ok 1 run, 86 rows (2 runs lost)        ok 3 runs, 86/69/57

The semicolon and UTF-16 files now give exactly the same 69 pairs as the plain
comma file, checked value by value.

The summary line after loading plain_b10.csv reads W1 98.59, Wf 80.89,
alpha 0.00 to 1.00, 69 rows, and both columns are filled for every row.

A trace with one repeated temperature:

    v1.14   raised, both columns empty
    fixed   alpha filled 70/70, d-alpha/dt filled 68/70, row 21 blank and named

Three csv files at 5, 10 and 20 C/min:

    v1.14   beta 5, 5, 5     FWO raised ZeroDivisionError
    fixed   beta 5, 10, 20   KAS 164.33  FWO 166.68  Friedman 170.05  iterative 165.17

## The same path, through the page itself

Run headless with the PySide6 the app is built with (6.12.1), pressing the page's
own Load .xlsx or csv button:

    plain_b10.csv   run box "Run 1 · beta = 5 (69 rows)"
                    summary "W1 98.59  Wf 80.89  alpha 0.00 to 1.00  69 rows"
                    alpha filled 69 of 69 rows, d-alpha/dt 68 of 69
                    the alpha cell is not editable
    three_runs.xlsx three runs: beta 5 with 86 rows, beta 10 with 69, beta 20 with 57

## The calculations, checked against an independent calculation

Not against the app's own earlier output, and not against the workbook: against a
data set whose answer is known, and against my own implementation of each formula.

Single heating rate, beta = 10, alpha 0.05 to 0.95:

    method                        best model   Ea kJ/mol    R2        my own fit
    Coats and Redfern             A1,F1          179.93     0.999216   179.93
    Wanjun et al                  A1,F1          179.93     0.999216   179.93
    Madhusudanan-Krishnan-Ninan   A1,F1          180.19     0.999222   -
    Tang et al                    A1,F1          180.24     0.999224   180.24

The app and my own fits agree to 0.01 kJ/mol. The 6 per cent gap to the true 170
is the known approximation of the integral methods: they drop the 2RT/Ea term, and
2RT/Ea is 6.4 per cent at 650 K with Ea = 170. It is not a code error, and it is
the reason the multi heating rate methods are the better ones for Ea.

Multi heating rate, three runs at 5, 10 and 20 C/min:

    alpha   KAS     FWO     Friedman  iterative
    0.1     152.35  154.79  167.32    153.22
    0.2     160.39  162.62  169.82    161.20
    0.3     163.44  165.66  168.57    164.24
    0.4     165.19  167.43  168.97    166.01
    0.5     166.23  168.52  168.87    167.06
    0.6     167.08  169.41  170.03    167.93
    0.7     167.53  169.92  170.18    168.39
    0.8     168.03  170.49  172.13    168.91
    0.9     168.70  171.25  174.53    169.62
    mean    164.33  166.68  170.05    165.17

KAS and FWO reproduce my own implementation of the same formulae exactly: the
largest per-conversion difference is 0.00 kJ/mol. Friedman, which uses the rates
directly, lands on the true 170.05. The low values at alpha = 0.1 and 0.2 are the
usual low-conversion bias with only three heating rates, not a code fault.

## Build

The exe cannot be rebuilt in the environment this was prepared in: there is no
Windows Python, no wine and no PyInstaller there, and PyInstaller does not cross
compile. It has to be run on Windows, from this folder:

    pyinstaller --noconfirm --clean "Kinetic Models.spec"

Output: dist/Kinetic Models.exe. Then check it:

    "dist\Kinetic Models.exe" --selftest C:\path\out.txt

The first thirteen lines of out.txt must be the thirteen listed above. The v14_
lines below them depend on the example data and will differ from your old build,
for the reason given at the top.

## Files here

    src/kinetics_app.py        the app, with the loader fixed
    src/kinetics/core.py       the calculations, with alpha independent of T
    src/kinetics_about.py      the About dialog
    src/kinetics/__init__.py
    src/Kinetic Models.spec    PyInstaller one-file configuration
    src/requirements-lock.txt  the versions v1.1 was built with
    testdata/                  the csv and xlsx files used above
    tools/                     the scripts that made the data and ran the checks

## v2.0.2: the workbook reader

The build v2.0.1 shipped could not open a workbook at all. openpyxl, the package
that reads .xlsx, was never installed in the build, so every workbook ended at
"reading .xlsx needs openpyxl, which this build does not carry". With no run
loaded, the multiple heating rate page had nothing to run, which is the other
half of the report. openpyxl==3.1.5 and et_xmlfile==2.0.0 are now installed by
the workflow and named in the spec's hiddenimports, because the app imports
openpyxl inside the loader rather than at the top of the file.

The reader moved to src/kinetics/workbooks.py and now reads the shapes a real
workbook arrives in, without inventing anything:

- the header is found anywhere in the first 40 rows, so a title row, a notes
  row or blank rows above it do not stop the read;
- a two-row header ("Temperature" over "(C)") is joined into one column name;
- merged header cells are read as their own text in every column they cover;
- every sheet is read, so runs may sit side by side in one sheet or one per
  sheet, and the same run copied onto a second sheet is counted once;
- columns are matched by their header, not by their neighbours, so a time
  column, a dm/dt column or a notes column between or beside T and W is skipped;
- numbers stored as text are read, with a comma for the decimal point and with
  the unit typed into the cell ("157,7 °C", "98,9 mg");
- a temperature column in kelvin is converted to °C, and a Celsius column is
  preferred when a sheet carries both;
- a sheet that carries a conversion column (α, alpha, conversion) instead of a
  weight column is read as it stands: α comes from the file and only dα/dt is
  formed from it, because a weight column is not there to be read;
- the heating rate is read from a label such as "β1=10" or "β = 10 °C/min", and
  the run keeps the rate the file gives it;
- a cell that is not a number stops the read with the sheet, the row and the
  column named, instead of being turned into a number or silently dropped.

The self test now writes nine workbooks, one per layout, reads each back through
the same reader the page uses, and prints what it found, so the build proves
every layout it claims. The workflow compares all of those lines, not the first
thirteen.

## v2.0.3: the example data, and saying when it is the example

The report was that the multi heating rate page in v2.0.1 drew activation energy
climbing from 114.70 kJ/mol at conversion 0.1 to 120.13 at 0.9, where the earlier
versions drew a straight line. The numbers were not the user's workbook. They were
this program's built-in example.

Every one of the thirty-six numbers and all four means match the example rows
(SOURCE_EXAMPLE) to 0.01:

    alpha   0.1     0.2     0.3     0.4     0.5     0.6     0.7     0.8     0.9     mean
    KAS     114.70  117.60  118.61  119.19  119.54  119.70  119.95  120.05  120.14  118.83
    FWO     116.36  119.22  120.24  120.84  121.21  121.39  121.65  121.77  121.87  120.51
    iter    115.30  118.19  119.20  119.79  120.14  120.31  120.56  120.67  120.76  119.44
    Fried   123.53  122.51  122.91  122.16  121.96  121.29  122.56  122.11  121.65  122.30

v2.0.1 could not open any .xlsx at all, because openpyxl was not in that build, so
no file was loaded and the page ran the example. The status line it printed read
"Source: 4 runs (β 5, 10, 15, 20 °C/min), W smoothed ...", exactly as it does for a
loaded file, so nothing on the page said the rows were the example. That is the
fault: a failed load was invisible.

Two things changed.

1. The example rows are regenerated. They are one first-order reaction with
   Ea = 170 kJ/mol at 5, 10, 15 and 20 °C/min, with the same four row counts
   (49, 50, 47, 45) and the same first and last weights as before. The earlier
   rebuild kept the original temperature ranges but regenerated each run on its
   own, so the four runs did not agree: for Ea = 170 the temperature at α = 0.5
   must move 15 K from 5 to 20 °C/min and it moved 20 K, which is why the example
   bent upward. On the same grid the example now reads

       KAS 170.08 ... 169.01 (mean 169.76)   FWO 168.82 ... 168.29 (mean 168.80)
       iterative 169.86 ... 168.94 (mean 169.63)   Friedman mean 170.58

   a straight line at the documented activation energy.

2. Every note that describes the rows says when they are the example: the status
   line reads "Example data, no file loaded (β ...)", the summary heading carries
   "example data", and so does the chart title. The flag clears the moment a file
   is read.

The reader and the calculations did not change. On a four-run workbook shaped like
the reported one (T°C, T°K and a conversion column, no weight column, 50 rows a run)
the page gives KAS 114.31 ... 114.74, and the same data fed as weights gives
114.65 ... 114.63: the conversion column costs 0.05 kJ/mol, not a bend.

## v2.0.3: four runs side by side in one sheet

The workbook that was reported puts its four runs across the width of one sheet:
"free model methods", 52 rows by 59 columns, block 1 in A:N, block 2 in P:AC,
block 3 in AE:AR, block 4 in AT:BG. Row 1 carries the heating rate of each block
as a label cell ("β1=") with the number beside it (5, 10, 15, 20), row 2 is the
header (T°c, W, α, α=(W1-wt)/(W1-Wf), dα, dT, tmin, dt, dα/dt, lndα/dt, T°k,
1/T°k, E J/mole, dα/dT), and every number in the sheet is stored as text.

v2.0.2 read the first block and stopped there: one run, with the heating rate
missing, so the multi heating rate page could not run on the file at all. The
reader now finds every block of columns in the header row, reads each block from
its own T and W columns, and takes each block's own heating rate from the label
in row 1. Nothing else changed: the weights still give α, the text numbers are
still read as numbers, and a cell that is not a number still stops the read with
the sheet, row and column named.

Read that way the file gives four runs, 49, 50, 47 and 45 rows at 5, 10, 15 and
20 °C/min, and the page gives

    α      KAS     FWO     iterative  Friedman
    0.1    93.45   95.93   94.28      108.56
    0.2    95.78   98.20   96.60      106.48
    0.3    97.62   100.00  98.42      108.94
    0.4    99.75   102.07  100.54     112.30
    0.5    101.53  103.80  102.30     111.86
    0.6    102.88  105.13  103.65     111.34
    0.7    104.72  106.92  105.47     115.06
    0.8    106.90  109.05  107.64     118.35
    0.9    109.12  111.22  109.85     118.56
    mean   101.31  103.59  102.08     112.38

Those numbers are the data's own. The KAS value at every conversion was checked
against a separate implementation of the same formula written for this check, and
they agree to 0.01 kJ/mol. The line rises because the four runs do not share one
activation energy: at α = 0.1 the run at 20 °C/min is 22.6 K above the run at
5 °C/min, at α = 0.9 it is 21.8 K above it, and one Ea would keep that gap the
same. Each run analysed alone by Coats and Redfern gives 279, 292, 307 and 315
kJ/mol, which is a second sign that the runs are not one single-step reaction.

The self test now writes this layout (four blocks side by side, text numbers, the
heating rate in row 1) and reads it back, and prints the four heating rates and
the four row counts it found.

## v3.0.1: a sheet that cannot be read no longer costs the file

The workbook that was reported has three sheets: "Sheet1" with the four runs side
by side in A:B, E:F, I:J and M:N, "free model methods" with the same four runs
worked up (alpha, dalpha/dt and the rest), and "friedman method", an analysis
table whose temperature column carries the word "None" at row 9. Version 3.0.0
failed that file in three ways.

1. One unreadable sheet stopped the whole file. The reader raised on "friedman
   method" and the four good runs in "Sheet1" were never read, so the screen kept
   the built-in example and looked as if nothing had loaded. Each sheet is now
   read on its own: a sheet that cannot be read is skipped, named in the note
   under the table, and every other sheet is still read.

2. Analysis sheets were read as data. "free model methods" holds the same four
   runs as "Sheet1" with extra columns, and "friedman method" holds a table of
   results. Reading all of them gave eight runs, two at each heating rate. The
   first sheet that carries more than one run is now the data table and no other
   sheet is merged into it, and when a workbook carries both weights and a
   conversion-only table the weight runs are the data.

3. A block's heating rate was looked for in a window that reached into the
   neighbouring block. With the four blocks three columns apart the window for
   block 2 started at column 1, so it read block 1's "beta1 = 5" and the file gave
   5, 5, 10, 15 instead of 5, 10, 15, 20. The window now starts at the middle of
   the gap after the previous block.

Read now, the file gives its four runs at 5, 10, 15 and 20 C/min with 49, 50, 47
and 45 rows, and the note under the table names the sheet it skipped:

    Loaded ...: 4 runs with data.  Press Run.  Skipped a sheet that could not be
    read: sheet 'friedman method', row 9, column B: 'None' is not a temperature.

The multi heating rate page on those four runs gives the same table v2.0.3 gave
(KAS 93.45 to 109.12, mean 101.31 kJ/mol; FWO mean 103.59; iterative mean 102.08;
Friedman mean 112.38), so nothing in the calculation moved.

Two screen faults were fixed with it. The scope line above the results now says
"Example data, no file loaded." whenever the store still holds the built-in
example, so the example is never counted as the user's data. A failed load now
says what is still on screen ("The screen still shows the example data, no file
loaded." or the last file that loaded) instead of leaving a screen that reads
like the file had loaded.

The self test writes this layout as fixture 11
(blocks_three_apart_and_analysis.xlsx: four blocks three columns apart, the
heating rate in row 1, and an analysis sheet that cannot be read), reads it back,
and checks the four runs, their rates, their row counts and the skipped sheet's
message. The self test is now 73 lines, up from 65.

## v3.0.2: the Data tab shows the columns the file carries

The Data tab and the small table under Source data both showed T, W, alpha and
dalpha/dt side by side, which made two computed columns look like columns the
user supplies or checks. Alpha and dalpha/dt are computed from T and W inside the
program, so both tables now open with T and W only, and one small checkbox,
"Show derived columns", brings them back. It is off by default and it drives both
tables at once.

The "in fit" column at the far right of the Data tab is computed in the same way
(it says whether a row's conversion lies inside the fit window), so it is hidden
with them and appears with them.

Nothing else changed. The columns are still computed, and the smoothing, the
alpha grid, both analyses, the plots and the CSV exports read exactly the values
they read before: on the reported workbook the multi heating rate page still
gives KAS 93.45 to 109.12 kJ/mol (mean 101.31), FWO 103.59, iterative 102.08 and
Friedman 112.38, and the self test prints the same 73 lines.

## v3.0.3: alpha comes from the weights, never from the file

The reported workbook carries alpha and dalpha/dt columns he calculated in the
sheet himself, beside T and W. Those columns are now ignored: alpha is computed
from W as (W1 - W)/(W1 - Wf), and dalpha/dt from alpha and the heating rate,
whether or not the file carries columns for them.

- The reader no longer takes a conversion column from a file. A block of columns
  is a run when it has T and W; an alpha or dalpha/dt column beside them is
  named in the note under the table and not read: "Ignored a computed column the
  file carries, since alpha and dalpha/dt are calculated from W: sheet
  'Sheet1', column C ('alpha')".
- A sheet that carries only T and alpha has nothing to compute alpha from, so it
  is not a run, and a file with no weights anywhere is refused with a message
  that says why.
- The Friedman route on the multi heating rate page still offers measured and
  derived dalpha/dt, but both are formed from the weights now: measured is the
  dalpha/dt column the program builds from W against time, derived is
  beta * dalpha/dT from the T(alpha) table. A dalpha/dt column in the file is
  never used, so a file that carried measured rates gives the W-derived rates
  instead.

Checked on the reported workbook twice: once as it is, where Sheet1 carries T and
W only, and once with alpha and dalpha/dt columns added to all four blocks, filled
with values the weights do not give. The two give exactly the same table:

    alpha  KAS     FWO     iterative  Friedman
    0.10   93.45   95.93   94.28      108.56
    0.20   95.78   98.20   96.60      106.48
    0.30   97.62   100.00  98.42      108.94
    0.40   99.75   102.07  100.54     112.30
    0.50   101.53  103.80  102.30     111.86
    0.60   102.88  105.13  103.65     111.34
    0.70   104.72  106.92  105.47     115.06
    0.80   106.90  109.05  107.64     118.35
    0.90   109.12  111.22  109.85     118.56
    mean   101.31  103.59  102.08     112.38

and the second run's note names the ignored column. The self test now writes a
workbook with weights and a deliberately different alpha beside them, checks that
alpha comes from W and that the file's column is named as ignored, and checks
that a conversion-only sheet is refused with the reason.

## v3.0.4: plain charts, finer points

The charts sat on the app's tinted ground: the window background was #eef1fb and
the pages carried a blue-to-pink wash, which showed as a coloured band around
each plot. The plotted points were also large.

- The window ground and the pages are plain white now, and every chart is drawn
  on an explicitly white figure and axes, so nothing tinted shows behind or
  around a plot.
- The points are smaller: the single heating rate fit chart went from 5.0 to 2.4
  and the multi heating rate charts from 4.0 to 2.2, with no marker edge, so a
  dense run reads as fine dots instead of blobs.
- Applied to all three charts: the single heating rate fit chart, the multi
  heating rate summary of Ea against alpha, and the per-method fit charts on the
  KAS, FWO, Friedman and Iterative tabs.

Nothing in the data or the calculation changed; the self test prints the same 77
lines.

## v3.0.5: the profile line in the About box

The Profile paragraph in the About box opened with "Professor and Doctor of
Physical Chemistry, working on petroleum, refining, petrochemicals, polymers and
surface-active agents." It now opens with "Physical chemist, working on
petroleum, refining, petrochemicals, polymers and surface-active agents." The
rest of the paragraph, the name line above it and the role line under it are
unchanged. Nothing in the program's behaviour changed; the self test prints the
same 77 lines.

The About box also carried a hard-coded build date of 27 December 2026, which
every build since then repeated. It now says 1 January 2027.

## v3.0.5: getting a chart out, and printing it

Until now the only way out of the program was the Export CSV button: there was
no print path and no way to save a chart. Two buttons now sit under Run and
Export CSV.

- Save chart as PNG writes the chart on the tab being looked at, at 300 dpi on a
  white ground, laid out tightly so nothing is cut off.
- Print this tab prints one page: a line naming the program, the version, the
  analysis, the tab and the source file, then the chart, then the numbers that
  belong to it. On a method tab that is the table beside the chart (all 20 models
  for a single heating rate method, the conversion table for a multi rate one);
  on the Plot tab it is the Summary table, so a printed chart never comes out
  without its numbers.

The CSV export is unchanged and always writes the whole result of the analysis,
not just the visible tab. Single heating rate: one row per model per method with
slope, intercept, R2, Ea and A, then the thermodynamic block. Multi heating
rate: one row per conversion with slope, intercept, R2 and Ea for each method,
then a mean row.

## v3.0.6: a legend he can pick up and drop

The legend on every chart is now a framed box with larger text, and it can be
dragged anywhere on the chart with the mouse.

- The frame is drawn on a white ground, so the legend stays readable over the
  points and the lines instead of relying on the empty corner.
- Text size: 9.5 pt on the multi heating rate summary, 9.0 pt on the single
  heating rate charts, 7.6 pt on the per-method fit charts (which carry up to
  nine entries). Before, these were 7.0, 7.0 and 5.4 to 6.0 pt.
- Pick the legend up with the left button anywhere inside the box and drop it
  where it should sit. Its place is remembered per chart, for as long as the
  page is open: running the analysis again, changing the model or the fit
  window, resizing the window, saving the chart and printing the tab all put
  the legend back where it was left rather than in its default corner.
- Each chart keeps its own place: the summary chart on the Plot tab, the chart
  beside the summary table, the single heating rate chart, and each method's fit
  chart all move independently.
- The exported PNG and the printed page take the legend from the same chart, so
  they show it where it was dragged.

Nothing in the data or the calculation changed; the self test prints the same 77
lines.

## v3.0.7: the Input tab draws the data

The Input tab used to be a block of text. It now draws the loaded data: the TGA
curve (weight against temperature) on the left axis and, when the file carries
one, the heat-flow curve on the right axis, in one chart. The text summary stays
under the chart.

- A heat-flow column is read only when its header says so: "DSC", "DSC (mW/mg)",
  "Heat flow (W/g)", "HF (mW)", "uV" and their spellings. The line above the
  chart names the column letter and the header that was accepted, so there is no
  guessing: a column that is not clearly a heat-flow column is not read. A file
  with no such column says so in one line and the chart draws the TGA curve
  alone, with no empty right axis.
- Single heating rate: the run selected under Source data. Multi heating rate:
  every loaded run, TGA solid and DSC dashed, one colour per run.
- The chart follows the same rules as the others: plain white ground, small
  markers, a framed legend he can drag (its place kept for as long as the page is
  open), and Save chart as PNG and Print this tab work on it.
- Fixed a latent fault in the reader found while testing: a non-numeric cell in
  the temperature column at the end of a run, such as a heating-rate label
  written under the data, raised NameError instead of ending the run cleanly.

The Coats-Redfern and Wanjun tabs also carry the line about the two of them
sharing the plot and the Ea, and differing only in A.

The Wanjun pre-exponential factor is not in this build: it waits on which peak
temperature is meant. The self test prints the same 77 lines.

## v3.0.8: the program opens on his own sheet

The four runs of TGA-66693ff2.xlsx (5, 10, 15 and 20 degC/min, 49, 50, 47 and 45
rows) are now the data the program opens with, instead of the synthetic example
it used to carry.

They are compiled into the program, in kinetics/default_sheet.py, and not
shipped as a data file beside the exe: the exe is one file, so a separate sheet
can be lost, renamed or blocked, and then the program would open on nothing. As
compiled values it opens on the same data everywhere, with no file present and
nothing to configure.

- The left panel names it: "Default sheet TGA-66693ff2.xlsx, opened with the
  program." in place of "Example data, no file loaded", and the Source, Summary,
  Input and printed-page captions name it the same way.
- Run, Export CSV, Save chart as PNG and Print this tab all work on it straight
  from startup, with nothing loaded.
- Loading a file still replaces it. The synthetic example stays in the code as a
  fallback, but it is no longer what opens.

On the default sheet: multi heating rate gives KAS 101.31, FWO 103.59, Iterative
102.08 and Friedman 112.38 kJ/mol, and single heating rate on run 1 gives Tang et
al., F3/2, Ea 249.84 kJ/mol - the same numbers his file gives when it is loaded
by hand.

The self test prints 82 lines: it adds the default sheet's four heating rates,
its row counts and the first and last T/W pair of each run, so the compiled data
cannot drift without the build failing.

The Input tab also had a fault of its own, found when the multi heating rate
chart was checked: the canvas is reused between drawings and was never told to
repaint, so after switching from single to multi the tab kept the previous
picture (one curve, "run 1") while the figure behind it already held four. It is
repainted now, and the chart is redrawn whenever the analysis changes or the tab
comes to the front. Multi heating rate draws every loaded run in one chart, one
colour per run, with the legend naming each by its heating rate.

The header band and the selected tab are pale grey now instead of the purple
gradient, with dark text: the band a light grey (#eef0f3 to #dcdfe5) and the
selected tab (#c9cfda) a shade deeper than the idle tabs (#eef0f7), so the tab
being looked at still reads at a glance. The charts keep every colour they had;
the Run button and the About button keep their own look.

## v3.0.9: the Data tab reads from the left

The Data tab stretched its two columns across the whole pane and right-aligned
the text inside them, so every number sat at the right edge with a wide empty
band on the left and the header row over on the right. It now numbers its rows,
gives T and W a fixed width, and starts them at the left of the pane with the
header on top, so the grid reads the way a table of data should. The derived
columns (alpha, dalpha/dt, in fit) keep their widths behind Show derived columns.

## v3.0.10: header band and Run button in the selected tab's colour

The header band and the primary action button now take the colour of the
selected tab, a pale blue-grey, with dark text. The Run button keeps its place
as the first action by a darker border and bold weight rather than by a strong
colour, so the window reads as one family. Chart colours are untouched.

## v3.0.11: acknowledgement in the About box

The About box carries a new section, Acknowledgement, between Profile and
Qualifications, in the same style as the other section headings: the author's
thanks to Prof. Dr. Mahmoud Mousa for his assistance in the scientific basis of
the kinetics of thermal decomposition of solids.

## v3.0.12: the Data tab carries every run in multi heating rate

Single heating rate still shows the one run selected under Source data. Multi
heating rate reads every loaded run, so its Data tab now lists them all: the
heating rate in the first column, then T and W, then the computed columns when
Show derived columns is on. Alternate runs carry a faint tint so the boundary
between runs is visible while scrolling. On his four-block sheet that is 191
rows: 49 at 5, 50 at 10, 47 at 15 and 45 at 20 degrees per minute.

Print this tab also works on the Data tab now, in both modes, and prints only
the columns on screen. Before, it said there was nothing on that tab to print,
because the tab is a table itself rather than a page holding one.

The line at the foot of the window follows the analysis on show instead of
keeping the other one's last result.

## v3.0.13: the Data tab opens with all its columns

The Data tab opens showing every column it has, in both analyses: T and W, then
alpha, dalpha/dt and the in-fit flag, and in multi heating rate the heating rate
first. Before, the computed columns were hidden at startup and the switch that
brings them back was not on the window at all, so the columns could not be
shown from the program.

Show derived columns now sits under the source table it governs, ticked, and
unticking it takes those columns away from the Data tab and from the source
table. Nothing else changes: every analysis reads the same numbers whether the
columns are on screen or not.

## v3.0.14: the acknowledgement names his position

The Acknowledgement section in the About box now reads: thanks to Prof. Dr.
Mahmoud Mousa, Professor of Physical Chemistry, Faculty of Science, Benha
University, Egypt, for his assistance in the scientific basis of the kinetics of
thermal decomposition of solids.

## v3.0.15: the source table is raw, and the heating rate is a dropdown

The table under Load .xlsx or .csv shows T and W and nothing else, the columns
the file carries. alpha and dalpha/dt are computed and belong to the Data tab,
where Show derived columns governs them; they are no longer shown in the raw
source table.

The heating rate under the Run list is now a dropdown of the rates the loaded
runs carry, 5, 10, 15 and 20 on the four-block sheet, and it lists only runs
with data. Choosing a rate selects that run, and the Run list beside it follows.
No typing.

The line at the foot of the window now names the run the numbers came from, and
says so when the run on show is a different one: before, it kept the old numbers
while reading with the new run's rate.

## v3.0.16: the multi Data tab is four blocks side by side

In multi heating rate the Data tab now shows the file the way the workbook has
it: one block per run, side by side, in the order the Input tab plots them, each
headed with its heating rate and its row count, then that run's own T and W. The
blocks are not padded to a common depth: his are 49, 50, 47 and 45 rows and each
ends where the file ends. With Show derived columns on, that run's alpha,
dalpha/dt and in-fit follow inside its own block, so each run reads across as one
group, and the row scrolls sideways rather than squeezing the columns.

Single heating rate is unchanged: T, W, alpha, dalpha/dt and in-fit for the
selected run.

## v3.0.17: the presentation, and a button that opens it

The talk now travels inside the exe the way the lecture notes do. It is a data
file in the build, copied out to a folder that outlives the program before it is
opened, because the folder a one-file exe unpacks into is deleted on exit and
PowerPoint is still reading the file after that.

Presentation sits in the header between Lecture notes and About. It opens the
deck in whatever the machine uses for a .pptx, and it says which of three things
went wrong when it cannot: the deck is not in this build, the copy to the
temporary folder failed, or no program is set to open a .pptx. The three
sentences are different, and each names what to do next.

The build now proves the deck is inside it: the self test prints the deck's
name, its slide count, its speaker-note count, its byte size and its sha256, and
stages a copy, so a build that loses the deck fails on the runner instead of on
his machine.
