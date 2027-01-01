"""Reading a source file: the runs of T and W (or T and alpha) inside it.

A csv carries two plain columns.  A workbook does not: the data can start under
a title, below a two-row header, in merged cells, spread over several sheets,
with a time column, a dm/dt column or a notes column in between, with the
numbers stored as text, with a comma for the decimal point, or with the unit
typed into the cell.  All of that is read here.

Two rules hold throughout:

* a value is never invented.  A cell that is not a number is not turned into
  one, and a row that is not in the file is not added;
* when a file cannot be read the error names the sheet, the row and the column
  that stopped it, so the file can be fixed rather than guessed at.
"""

from __future__ import annotations

import re

# how far down a sheet a header may sit (title rows, notes, blank rows above it)
HEADER_SCAN_ROWS = 40
# columns are capped so a stray cell in XFD does not make the scan huge
HEADER_SCAN_COLS = 200


class SourceFileError(Exception):
    """A file that cannot be read, saying exactly which sheet, row and column."""


# --------------------------------------------------------------------------
# header words
# --------------------------------------------------------------------------

def _norm(text) -> str:
    """A header cell as one lowercase word: no spaces, no brackets, no degree sign."""
    t = str(text).strip().lower()
    for a, b in (("\u00b0", "deg"), ("\u00ba", "deg"), ("\u02da", "deg"),
                 ("\u03b1", "alpha"), ("\u03b2", "beta"), ("\u0394", "d"),
                 ("\u03b4", "d")):
        t = t.replace(a, b)
    for ch in " \t\n\r_()-.,;:":
        t = t.replace(ch, "")
    return t


_TIME_WORDS = {
    "time", "times", "tmin", "tsec", "th", "t/s", "t/min", "t/h", "min", "mins",
    "minute", "minutes", "s", "sec", "secs", "second", "seconds", "hour", "hours",
    "elapsedtime", "time/min", "time(s)", "time(min)",
}

_ALPHA_WORDS = {
    "alpha", "alpha%", "alphat", "conversion", "conversion%", "conversionalpha",
    "fractionalconversion", "degreeofconversion", "extentofconversion",
    "reactedfraction", "x", "a",
}

_KELVIN_HINTS = ("degk", "kelvin", "(k)", "k)")


def _classify(header) -> str | None:
    """'t' for a temperature column, 'w' for weight, 'a' for conversion, else None."""
    if header is None:
        return None
    t = _norm(header)
    if not t or t.isdigit():
        return None
    if t in _TIME_WORDS or t.startswith("time") or t.startswith("elapsed"):
        return None
    # temperature: "T", "T (C)", "T(C)", "t/k", "T\u00b0c", "temp", "temperature (\u00b0C)"
    if t.startswith("temp") or t.startswith("temperature"):
        return "t"
    if t in {"t", "tc", "tk", "t/c", "t/k", "tdeg", "tdegc", "tdegk", "tcel",
             "tkel", "tcelcius", "tcelsius", "tkelvin", "tcentigrade"}:
        return "t"
    if t.startswith("tdeg") or t.startswith("tcel") or t.startswith("tkel"):
        return "t"
    # weight: "W", "W (mg)", "weight", "mass", "W%"
    if t.startswith("weight") or t.startswith("mass"):
        return "w"
    if t in {"w", "wmg", "wg", "wkg", "w%", "w/w", "wt", "wt%", "sampleweight"}:
        return "w"
    if (t.startswith("w") and len(t) > 1 and not t[1].isdigit()
            and t not in {"wf", "w1", "w0", "winitial", "wfinal", "wi", "w1%"}):
        rest = t[1:]
        if any(u in rest for u in ("mg", "g", "%", "gram", "mass")):
            return "w"
    # heat flow: "DSC", "DSC (mW/mg)", "Heat flow (W/g)", "HF (mW)", "uV"
    if t.startswith("dsc") or t.startswith("heatflow") or t.startswith("heatfloww"):
        return "d"
    if t in {"hf", "hfmw", "hfwg", "uv", "uvmg", "microvolt", "mw", "mwm"}:
        return "d"
    # conversion: "\u03b1", "alpha", "conversion"
    if t in _ALPHA_WORDS:
        return "a"
    if t.startswith("alpha") and t[5:].strip("") in {"", "%", "t", "deg", "(%)"}:
        return "a"
    if t.startswith("conversion"):
        return "a"
    return None


def _is_kelvin(header) -> bool:
    t = _norm(header)
    return "degk" in t or "kelvin" in t or t in {"tk", "t/k", "tkel", "tkelvin"}


# --------------------------------------------------------------------------
# cell values
# --------------------------------------------------------------------------

_NUMBER_RE = re.compile(
    r"""^\s*
        (?P<sign>[+-]?)
        (?P<num>\d{1,3}(?:[ .,\u00a0]\d{3})+(?:[.,]\d+)?|\d+(?:[.,]\d+)?)
        \s*
        (?P<unit>[^\d]*)$""",
    re.VERBOSE,
)

_UNIT_OK = re.compile(r"^[\s\u00b0\u00ba\u02da%\u00b5\u03bcA-Za-z/().\u00b7*^0-9+-]*$")


def _comma_policy(texts) -> bool | None:
    """True when a comma in these cells is a decimal point, False when it groups thousands.

    "100,000 mg" is 100.000 in a German export and 100000 in an English one, so
    the column decides, not the single cell: a comma followed by one or two
    digits somewhere in the column makes every comma in it a decimal point, and
    a dot in the same column makes the commas thousands separators.
    """
    fractions = []
    dot_seen = False
    for value in texts:
        if not isinstance(value, str):
            continue
        found = re.match(r"^\s*[+-]?\d+([.,])(\d+)", value)
        if not found:
            continue
        if "." in value and "," in value:
            dot_seen = True
        if found.group(1) == ",":
            fractions.append(len(found.group(2)))
        elif found.group(1) == ".":
            dot_seen = True
    if not fractions:
        return None
    if any(n != 3 for n in fractions):
        return True
    if dot_seen:
        return False
    return True


def _split_number(text: str, comma_decimal: bool | None = None):
    """(value, unit) from a cell such as "157,7 \u00b0C", or None if it is not a number."""
    m = _NUMBER_RE.match(text)
    if not m:
        return None
    num, unit = m.group("num"), (m.group("unit") or "").strip()
    if unit and not _UNIT_OK.match(unit):
        return None
    # a lone letter or word is a unit; a word that is not a known unit still is
    # one, but a number followed by more digits was rejected above
    if comma_decimal is True:
        num = num.replace(".", "").replace(",", ".") if "," in num else num.replace(",", "")
    elif comma_decimal is False:
        num = num.replace(",", "")
    elif "," in num and "." in num:
        # 1,234.5 is a thousand separator; 1.234,5 is a decimal comma
        if num.rfind(",") < num.rfind("."):
            num = num.replace(",", "")
        else:
            num = num.replace(".", "").replace(",", ".")
    elif "," in num:
        parts = num.split(",")
        if len(parts) > 1 and all(len(p) == 3 for p in parts[1:]) and len(parts[0]) <= 3:
            num = "".join(parts)
        else:
            num = num.replace(",", ".")
    else:
        num = num.replace(" ", "").replace("\u00a0", "")
    try:
        value = float(m.group("sign") + num)
    except ValueError:
        return None
    return value, unit


def _number_from(cell, comma_decimal: bool | None = None):
    """A float from a cell, or None when the cell is empty or not a number."""
    if cell is None:
        return None
    if isinstance(cell, bool):
        return None
    if isinstance(cell, (int, float)):
        return float(cell)
    if isinstance(cell, str):
        if not cell.strip():
            return None
        got = _split_number(cell, comma_decimal)
        return None if got is None else got[0]
    return None


def _column_letter(col: int) -> str:
    name = ""
    while col > 0:
        col, rem = divmod(col - 1, 26)
        name = chr(65 + rem) + name
    return name


# --------------------------------------------------------------------------
# one worksheet
# --------------------------------------------------------------------------

class _Sheet:
    """A worksheet read once, with merged cells filled in for the header area."""

    def __init__(self, ws):
        self.ws = ws
        self.title = ws.title
        self.max_row = ws.max_row or 0
        self.max_col = min(ws.max_column or 0, HEADER_SCAN_COLS)
        self._filled: dict[tuple[int, int], object] = {}
        for rng in ws.merged_cells.ranges:
            if rng.min_row > HEADER_SCAN_ROWS:
                continue
            value = ws.cell(rng.min_row, rng.min_col).value
            if value is None:
                continue
            for r in range(rng.min_row, min(rng.max_row, HEADER_SCAN_ROWS) + 1):
                for c in range(rng.min_col, min(rng.max_col, self.max_col) + 1):
                    self._filled[(r, c)] = value

    def cell(self, row: int, col: int):
        if (row, col) in self._filled:
            return self._filled[(row, col)]
        return self.ws.cell(row, col).value


def _find_columns(sheet: _Sheet):
    """(header_row, data_row, [block, ...]) for the header row that holds T and W.

    A sheet may carry several runs side by side, each its own block of columns,
    which is how the reported workbook is laid out: four runs, each starting
    with its own T column.  Every block is returned in column order, so each run
    is read from its own columns and gets its own heating rate.

    A block is {'t': (col, header, kelvin), 'w': (...), 'a': (...)}.  A block
    with no W is not a run: alpha and dalpha/dt are computed from the weights, so
    a conversion column on its own has nothing to compute from and is not read.
    A two-row header is joined, so "Temperature" above "(C)" still reads as one
    column, and merged header cells are seen in every column they cover.
    """
    last = min(sheet.max_row, HEADER_SCAN_ROWS)
    # a one-row header is tried everywhere first: a two-row header would
    # otherwise pair a label on the row above with the real header and win
    for span in (1, 2):
        for row in range(1, last + 1):
            blocks: list[dict[str, tuple[int, str, bool]]] = []
            cur: dict[str, tuple[int, str, bool]] = {}
            for col in range(1, sheet.max_col + 1):
                first = sheet.cell(row, col)
                text = str(first).strip() if isinstance(first, str) else ""
                if span == 2:
                    second = sheet.cell(row + 1, col)
                    if isinstance(second, str) and second.strip():
                        text = (text + " " + second.strip()).strip()
                kind = _classify(text)
                if kind is None:
                    continue
                if kind == "t" and "t" in cur:
                    # another temperature column: either the kelvin column beside
                    # a celsius one, or the start of the next run
                    if cur["t"][2] and not _is_kelvin(text):
                        cur["t"] = (col, text, False)      # prefer celsius
                        continue
                    if not cur["t"][2] and _is_kelvin(text):
                        continue                           # keep celsius
                    blocks.append(cur)
                    cur = {}
                if kind in cur:
                    continue
                cur[kind] = (col, text, _is_kelvin(text) if kind == "t" else False)
            if cur:
                blocks.append(cur)
            blocks = [b for b in blocks if "t" in b and "w" in b]
            if not blocks:
                continue
            data_row = row + span
            # blank rows between the header and the first value are allowed
            probe = data_row
            while probe <= sheet.max_row and probe < data_row + 10:
                if any(_number_from(sheet.cell(probe, c)) is not None
                       for block in blocks for c, _, _ in block.values()):
                    break
                probe += 1
            if probe > sheet.max_row:
                continue
            return row, probe, blocks
    return None


_BETA_NAME = re.compile(
    r"(\d+(?:[.,]\d+)?)\s*(?:\u00b0\s*)?[cCkK]\s*(?:/|per|\s)\s*(?:min|minute)", re.IGNORECASE)


def _beta_from_name(name: str) -> float | None:
    """A heating rate written into the sheet name, as in "10 C/min"."""
    found = _BETA_NAME.search(name or "")
    if not found:
        return None
    try:
        value = float(found.group(1).replace(",", "."))
    except ValueError:
        return None
    return value if value > 0 else None


def _beta_label(text) -> bool:
    """A cell that names the heating rate: beta, b, \u03b21, "\u03b21=", "Beta =", "heating rate"."""
    if text is None:
        return False
    t = _norm(text).rstrip("=:")
    return t in {"beta", "b", "beta1", "heatingrate", "heatingratebeta", "rate"} or (
        t.startswith("beta") and t[4:].strip("=:").isdigit())


def _beta_from(sheet: _Sheet, header_row: int, columns,
               left: int | None = None, right: int | None = None) -> float | None:
    """The heating rate written above or beside this block's header, as a number.

    The label may sit anywhere in the block: the reported workbook writes
    "\u03b21=" in row 1 above the block's fifth column and the number in the cell
    beside it, and each of its four blocks names its own rate.
    """
    if left is None:
        left = min(c for c, _, _ in columns.values())
    if right is None:
        right = max(c for c, _, _ in columns.values())
    rows = list(range(1, max(header_row, 1)))
    rows += [header_row, header_row + 1]
    for row in rows:
        for col in range(max(left - 1, 1), min(sheet.max_col, right + 3) + 1):
            value = sheet.cell(row, col)
            if isinstance(value, str):
                found = re.search(
                    r"(?:\u03b2|beta)\s*\d*\s*[=:]\s*([0-9]+(?:[.,][0-9]+)?)",
                    value, re.IGNORECASE)
                if found:
                    return float(found.group(1).replace(",", "."))
                if _beta_label(value):
                    for step in range(1, 4):
                        got = _number_from(sheet.cell(row, col + step))
                        if got:
                            return got
            elif isinstance(value, (int, float)) and not isinstance(value, bool):
                label = sheet.cell(row, max(col - 1, 1))
                if isinstance(label, str) and _beta_label(label):
                    if value > 0:
                        return float(value)
    return None


def _blocks(sheet: _Sheet, data_row: int, columns) -> list[dict]:
    """Every run in this sheet, reading its own T and W columns.

    The weights are the measurement and alpha comes from them, so a conversion
    column beside them is not read: it is named in the run's "ignored" note.
    """
    t_col, t_head, kelvin = columns["t"]
    w_col = columns["w"][0]
    w_head = columns["w"][1]
    d_col = columns["d"][0] if "d" in columns else None

    blocks: list[dict] = []
    temps: list[float] = []
    values: list[float] = []
    heats: list = []
    skip_after_header = 2      # a units row right under the header is not data
    # the column, not the cell, decides what a comma means
    last = min(sheet.max_row, data_row + 400)
    t_policy = _comma_policy([sheet.cell(r, t_col) for r in range(data_row, last + 1)])
    v_policy = _comma_policy(
        [sheet.cell(r, w_col) for r in range(data_row, last + 1)])

    row = data_row
    while row <= sheet.max_row:
        raw_t = sheet.cell(row, t_col)
        raw_v = sheet.cell(row, w_col)
        t_val = _number_from(raw_t, t_policy)
        v_val = _number_from(raw_v, v_policy)
        empty = (raw_t is None or (isinstance(raw_t, str) and not raw_t.strip())) and \
                (raw_v is None or (isinstance(raw_v, str) and not raw_v.strip()))
        if empty:
            row += 1
            continue
        if t_val is None and skip_after_header > 0 and not temps:
            skip_after_header -= 1
            row += 1
            continue
        if t_val is None:
            # a label or a footnote: end the run, unless real rows follow it
            if _rows_follow(sheet, row + 1, t_col, w_col):
                raise SourceFileError(
                    f"sheet '{sheet.title}', row {row}, column "
                    f"{_column_letter(t_col)}: '{raw_t}' is not a temperature. "
                    f"The column is headed '{t_head}'.")
            break
        if v_val is None:
            if _rows_follow(sheet, row + 1, t_col, w_col):
                raise SourceFileError(
                    f"sheet '{sheet.title}', row {row}, column {_column_letter(w_col)}: "
                    f"'{raw_v}' is not a number. The column is headed '{w_head}'.")
            break
        if temps and t_val < temps[-1] - 1e-9 and _gap_before(sheet, row, t_col, w_col):
            # the temperature starts again lower down: a second run in this sheet
            blocks.append({"temps": temps, "values": values, "heats": heats})
            temps, values, heats = [], [], []
        if kelvin:
            t_val = t_val - 273.15
        temps.append(t_val)
        values.append(v_val)
        heats.append(_number_from(sheet.cell(row, d_col)) if d_col else None)
        row += 1
    if temps:
        blocks.append({"temps": temps, "values": values, "heats": heats})
    out = []
    for block in blocks:
        if len(block["temps"]) < 3:
            continue
        out.append({"temps": block["temps"], "values": block["values"],
                    "heats": block.get("heats") or [None] * len(block["temps"])})
    return out


def _rows_follow(sheet: _Sheet, row: int, t_col: int, v_col: int) -> bool:
    """True when a numeric pair still appears within a few rows (so a bad cell is not the end)."""
    for r in range(row, min(row + 6, sheet.max_row + 1)):
        if (_number_from(sheet.cell(r, t_col)) is not None
                and _number_from(sheet.cell(r, v_col)) is not None):
            return True
    return False


def _gap_before(sheet: _Sheet, row: int, t_col: int, w_col) -> bool:
    """True when a blank row sits between this row and the one above it."""
    above_t = sheet.cell(row - 1, t_col)
    return above_t is None or (isinstance(above_t, str) and not above_t.strip())


# --------------------------------------------------------------------------
# csv and text
# --------------------------------------------------------------------------

def _read_text(path: str) -> str:
    """The whole file as text, whichever way Excel saved it."""
    raw = open(path, "rb").read()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16")
    for encoding in ("utf-8-sig", "cp1252"):
        try:
            return raw.decode(encoding)
        except UnicodeDecodeError:
            continue
    return raw.decode("latin-1")


def _separator(text: str) -> str:
    """The field separator that turns the most lines into a pair of numbers."""
    best, best_hits = ",", -1
    for sep in ("\t", ";", ","):
        hits = 0
        for line in text.splitlines()[:200]:
            parts = [p.strip().strip('"') for p in line.split(sep)]
            if len(parts) < 2:
                continue
            if _split_number(parts[0]) is None or _split_number(parts[1]) is None:
                continue
            hits += 1
        if hits > best_hits:
            best, best_hits = sep, hits
    return best


def _rows_from_text(text: str) -> list[list[tuple[float, float]]]:
    """The runs in the text, as lists of (T, W)."""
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
        first, second = _split_number(parts[0]), _split_number(parts[1])
        if first is None or second is None:
            continue
        rows.append((first[0], second[0]))
    if len(rows) >= 3:
        blocks.append(rows)
    runs = []
    for block in blocks:
        if runs and block[0][0] > runs[-1][-1][0]:
            runs[-1] = runs[-1] + block
        else:
            runs.append(block)
    return runs


# --------------------------------------------------------------------------
# the file as a whole
# --------------------------------------------------------------------------

def read_source_file(path: str) -> list[dict]:
    """Every run in a csv, txt or workbook.

    Each run is {"beta", "rows", "alpha", "sheet"}.  rows are (T in degC, W) and
    alpha is None when the weights were read; when the sheet carries a
    conversion column instead of weights, rows are (T, None) and alpha holds the
    conversion exactly as the file gives it.
    """
    low = path.lower()
    if low.endswith((".csv", ".txt")):
        return [{"beta": None, "rows": rows, "alpha": None, "sheet": None}
                for rows in _rows_from_text(_read_text(path))]

    try:
        import openpyxl
    except ImportError as exc:      # a build without openpyxl can still read csv
        raise RuntimeError(
            "reading .xlsx needs the openpyxl package, which this build does not carry; "
            "save the sheet as .csv and open that instead") from exc

    try:
        wb = openpyxl.load_workbook(path, data_only=True)
    except Exception as exc:        # noqa: BLE001 - a corrupt or locked file
        raise SourceFileError(f"the workbook could not be opened: {exc}") from exc

    by_sheet: list[tuple[str, list[dict]]] = []
    skipped: list[str] = []
    for ws in wb.worksheets:
        try:
            sheet_runs = _runs_in_sheet(_Sheet(ws))
        except SourceFileError as exc:
            # one sheet that cannot be read does not stop the file: the sheet is
            # named in the note and every other sheet is still read
            skipped.append(str(exc))
            continue
        if sheet_runs:
            by_sheet.append((ws.title, sheet_runs))

    # a workbook often carries the data table on one sheet and the same runs again,
    # worked up, on another, with analysis tables after them.  The first sheet that
    # holds more than one run is the data table: a second sheet of several runs is
    # not merged into it, and a single-run sheet beside it is not either
    multi = [(title, sheet_runs) for title, sheet_runs in by_sheet if len(sheet_runs) >= 2]
    chosen = multi[:1] if multi else by_sheet
    runs: list[dict] = []
    for _title, sheet_runs in chosen:
        runs.extend(sheet_runs)
    if any(run["alpha"] is None for run in runs):
        # the weights are the measurement; a conversion-only table is a result
        # computed from them, so it is not a second set of runs
        runs = [run for run in runs if run["alpha"] is None]
    for run in runs:
        run["skipped"] = list(skipped)

    if runs:
        return runs
    if by_sheet:
        return []
    if skipped:
        raise SourceFileError("; ".join(skipped))
    raise SourceFileError(_nothing_found(wb, path))


def _runs_in_sheet(sheet: _Sheet) -> list[dict]:
    """Every run in one sheet, each block of columns with its own heating rate."""
    found = _find_columns(sheet)
    if found is None:
        return []
    header_row, data_row, columns_list = found
    runs: list[dict] = []
    seen: set = set()
    for i, columns in enumerate(columns_list):
        this_left = min(c for c, _, _ in columns.values())
        if i + 1 < len(columns_list):
            right = min(c for c, _, _ in columns_list[i + 1].values()) - 1
        else:
            right = sheet.max_col
        # the heating rate is looked for from the middle of the gap after the
        # previous block, so a label that belongs to the neighbouring block is
        # never read as this block's rate
        if i == 0:
            left = 1
        else:
            prev_right = max(c for c, _, _ in columns_list[i - 1].values())
            left = (prev_right + this_left) // 2 + 1
        beta = _beta_from(sheet, header_row, columns, left, right)
        if beta is None:
            beta = _beta_from_name(sheet.title)
        ignored = []
        if "a" in columns:
            # the sheet carries a conversion column of its own; it is not read
            ignored.append(f"sheet '{sheet.title}', column "
                           f"{_column_letter(columns['a'][0])} ('{columns['a'][1]}')")
        for block in _blocks(sheet, data_row, columns):
            rows = list(zip(block["temps"], block["values"]))
            key = (tuple(round(t, 4) for t in block["temps"]),
                   tuple(round(v, 4) for v in block["values"]))
            if key in seen:      # the same run written twice in one sheet
                continue
            seen.add(key)
            runs.append({"beta": beta, "rows": rows, "alpha": None,
                         "sheet": sheet.title, "ignored": list(ignored),
                         "dsc": block.get("heats"),
                         "dsc_header": columns["d"][1] if "d" in columns else None,
                         "dsc_column": _column_letter(columns["d"][0]) if "d" in columns else None})
    return runs


def _nothing_found(wb, path: str) -> str:
    """The most useful sentence about why no run could be read."""
    names = ", ".join(f"'{ws.title}'" for ws in wb.worksheets[:8])
    found: dict[str, tuple] = {}
    for ws in wb.worksheets:
        sheet = _Sheet(ws)
        for row in range(1, min(sheet.max_row, HEADER_SCAN_ROWS) + 1):
            for col in range(1, sheet.max_col + 1):
                value = sheet.cell(row, col)
                kind = _classify(value) if isinstance(value, str) else None
                if kind and kind not in found:
                    found[kind] = (sheet.title, row, col, value, kind)
            if "w" in found:
                break
        if "w" in found:
            break
    # a weight column would have been read, so name it if there is one; otherwise
    # the conversion column is the one that could not be used, and that is the
    # useful thing to say
    best = found.get("w") or found.get("a") or found.get("t")
    if best:
        title, row, col, value, kind = best
        what = {"t": "temperature", "w": "weight", "a": "conversion",
                "d": "heat flow"}[kind]
        extra = ""
        if kind == "a":
            extra = ("  This column is a conversion column, and conversion is computed "
                     "from the weights, so a sheet that carries only T and \u03b1 has "
                     "nothing to compute it from.")
        return (f"no run was found in this file. The nearest header is in sheet "
                f"'{title}', row {row}, column {_column_letter(col)} ('{value}'), a "
                f"{what} column, but the run below it could not be paired: a run needs "
                f"a temperature column (T) and a weight column (W, weight, mass)."
                + extra)
    return (f"no column of T and W (or T and \u03b1) was found in {path}. "
            f"Sheets in the file: {names}.")


# --------------------------------------------------------------------------
# workbooks that reproduce the layouts the reader must handle
# --------------------------------------------------------------------------

def _sample(n: int = 12, start: float = 160.0):
    """A small first-order run: rising T, falling W, three decimals."""
    temps = [round(start + 3.1 * i, 1) for i in range(n)]
    weights = [round(99.0 - 1.55 * i - 0.02 * i * i, 2) for i in range(n)]
    return temps, weights


def build_layout_fixtures(folder: str) -> list[tuple[str, str]]:
    """Write one workbook per real-world layout. Returns [(name, path)].

    These are the files the self test reads back, so every layout the reader
    claims to handle is proved on a workbook that really has that shape.
    """
    import os

    import openpyxl

    os.makedirs(folder, exist_ok=True)
    made: list[tuple[str, str]] = []

    def save(name: str, wb):
        path = os.path.join(folder, name)
        wb.save(path)
        made.append((name, path))

    temps, weights = _sample()

    # 1. a title row, a blank row, then the header, so nothing starts in A1
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "TGA"
    ws["A1"] = "Thermogravimetric analysis of the sample"
    ws["A2"] = "recorded 2017-01-22"
    ws["A4"], ws["B4"] = "T (\u00b0C)", "W (mg)"
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(5 + i, 1, t)
        ws.cell(5 + i, 2, w)
    save("title_and_blank_rows.xlsx", wb)

    # 2. a two-row header: "Temperature" over "(C)", "Weight" over "(mg)"
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"] = "Run 3"
    ws["B2"], ws["C2"] = "Temperature", "Weight"
    ws["B3"], ws["C3"] = "(\u00b0C)", "(mg)"
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(4 + i, 2, t)
        ws.cell(4 + i, 3, w)
    save("two_row_header.xlsx", wb)

    # 3. merged header cells over the two columns
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["B2"] = "Run 1, 10 \u00b0C/min"
    ws.merge_cells("B2:C2")
    ws["B4"], ws["C4"] = "T", "W"
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(5 + i, 2, t)
        ws.cell(5 + i, 3, w)
    save("merged_header.xlsx", wb)

    # 4. one run per sheet, three sheets, each with its own heating rate
    wb = openpyxl.Workbook()
    first = True
    for beta in (5, 10, 20):
        ws = wb.active if first else wb.create_sheet()
        first = False
        ws.title = f"{beta} C per min"
        ws["A1"] = f"\u03b2 = {beta} \u00b0C/min"
        ws["A3"], ws["B3"] = "T (\u00b0C)", "W (mg)"
        for i, (t, w) in enumerate(zip(*_sample(10, start=150 + beta))):
            ws.cell(4 + i, 1, t)
            ws.cell(4 + i, 2, w)
    save("one_run_per_sheet.xlsx", wb)

    # 5. numbers stored as text, comma decimal separator, unit inside the cell
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A2"], ws["B2"] = "Temperatur (\u00b0C)", "Masse (mg)"
    for i, (t, w) in enumerate(zip(temps, weights)):
        # three decimals after the comma: "99,000 mg" must stay 99 and not become
        # 99000, which is the one place a comma is genuinely ambiguous
        ws.cell(3 + i, 1, f"{t:.1f} \u00b0C".replace(".", ","))
        ws.cell(3 + i, 2, f"{w:.3f} mg".replace(".", ","))
    save("text_numbers_comma_units.xlsx", wb)

    # 6. extra columns on both sides: time, dm/dt and a notes column
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A2"], ws["B2"], ws["C2"], ws["D2"], ws["E2"] = (
        "time (min)", "T (\u00b0C)", "dm/dt", "W (mg)", "notes")
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(3 + i, 1, i * 0.5)
        ws.cell(3 + i, 2, t)
        ws.cell(3 + i, 3, -0.05 * i)
        ws.cell(3 + i, 4, w)
        ws.cell(3 + i, 5, "ok" if i % 3 else "drift")
    save("extra_columns.xlsx", wb)

    # 7. the single-run sheet named the way an instrument names it
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["B1"] = "Temperature (\u00b0C)", "Weight (mg)"
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(2 + i, 1, t)
        ws.cell(2 + i, 2, w)
    save("single_run_named_columns.xlsx", wb)

    # 8. weights with a conversion column and a rate column beside them, the way
    # the reported workbook carries the alpha he calculated himself.  The two
    # computed columns are deliberately not what the weights give: the reader
    # must use W and leave them alone.
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet 1"
    ws["A1"], ws["B1"] = "\u03b21", 10
    ws["D2"], ws["E2"], ws["F2"], ws["G2"] = "T\u00b0c", "W", "\u03b1", "d\u03b1/dt"
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(3 + i, 4, t)
        ws.cell(3 + i, 5, w)
        ws.cell(3 + i, 6, round(0.31 + 0.02 * i, 3))     # not the weights' alpha
        ws.cell(3 + i, 7, round(0.9 + 0.01 * i, 4))      # not the weights' rate
    save("weights_and_alpha.xlsx", wb)

    # 8b. T and alpha with no weights at all: nothing to compute alpha from, so
    # the file must be refused with a message that says so
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet 1"
    ws["A2"], ws["B2"] = "T\u00b0c", "\u03b1"
    for i, t in enumerate(temps):
        ws.cell(3 + i, 1, t)
        ws.cell(3 + i, 2, round(0.05 + 0.08 * i, 3))
    save("conversion_only.xlsx", wb)

    # 9. kelvin only
    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A2"], ws["B2"] = "T (K)", "W (mg)"
    for i, (t, w) in enumerate(zip(temps, weights)):
        ws.cell(3 + i, 1, round(t + 273.15, 2))
        ws.cell(3 + i, 2, w)
    save("kelvin_only.xlsx", wb)

    # 10. four runs side by side in one sheet, each its own block of columns, the
    # heating rate written in row 1 as "\u03b21=" with the number beside it, and
    # every number stored as text: the layout the reported workbook arrives in
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "free model methods"
    ws["C1"] = "W1-Wt"
    heads = ["T\u00b0c", "W", "\u03b1", "d\u03b1", "dT", "tmin", "dt",
             "d\u03b1/dt", "T\u00b0k"]
    for k, beta in enumerate((5, 10, 15, 20)):
        first = 1 + 15 * k          # A, P, AE, AT
        ws.cell(1, first + 4, "\u03b21=")
        ws.cell(1, first + 5, beta)
        for j, head in enumerate(heads):
            ws.cell(2, first + j, head)
        temps, weights = _sample(12, start=150 + 7 * beta)
        for i, (t, w) in enumerate(zip(temps, weights)):
            ws.cell(3 + i, first, f"{t:.1f}")
            ws.cell(3 + i, first + 1, f"{w:.2f}")
            ws.cell(3 + i, first + 2, f"{0.05 + 0.07 * i:.3f}")
    save("four_runs_side_by_side.xlsx", wb)

    # 11. the reported workbook: four runs in one sheet with only three columns
    # between them, the heating rate as a label in row 1 with the number beside
    # it, and an analysis table on a second sheet that cannot be read as data.
    # The table must be skipped and named, and the four runs must still be read
    # with their own rates (5, 10, 15, 20, not 5, 5, 10, 15).
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    for k, beta in enumerate((5, 10, 15, 20)):
        first = 1 + 4 * k           # A, E, I, M
        ws.cell(1, first, "\u03b21=")
        ws.cell(1, first + 1, beta)
        ws.cell(2, first, "T\u00b0c")
        ws.cell(2, first + 1, "W")
        temps, weights = _sample(10, start=155 + 8 * k)
        for i, (t, w) in enumerate(zip(temps, weights)):
            ws.cell(3 + i, first, f"{t:.1f}")
            ws.cell(3 + i, first + 1, f"{w:.2f}")
    table = wb.create_sheet("friedman method")
    table["A1"], table["B1"], table["C1"] = "T\u00b0c", "W", "\u03b1"
    for i in range(11):
        table.cell(2 + i, 1, round(430.0 + 3.5 * i, 1))
        table.cell(2 + i, 2, round(88.0 - 1.4 * i, 2))
        table.cell(2 + i, 3, round(0.05 + 0.09 * i, 3))
    table["B9"] = "None"            # a word where a number belongs
    save("blocks_three_apart_and_analysis.xlsx", wb)

    return made
