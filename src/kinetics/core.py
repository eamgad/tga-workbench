"""
Kinetics core: the calculations of the two Excel workbooks.

Workbook 1  ("Single heating rate"): Coats-Redfern, Wanjun et al,
            Madhusudanan-Krishnan-Ninan and Tang et al integral methods,
            each screened over the same set of 20 solid-state reaction models,
            plus the thermodynamic parameters (dG, dH, dS).
Workbook 2  ("Multiple heating rate"): Kissinger-Akahira-Sunose (KAS),
            Flynn-Wall-Ozawa (FWO), Friedman and the iterative isoconversional
            procedure, for a grid of conversions alpha x heating rates beta.

All numbers follow the workbook formulas.  Where the workbook itself uses a
formula that is not the standard one, both the workbook form and the standard
form are provided and the difference is reported by the validation script.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field

R = 8.314            # J/(mol K), as used in both workbooks
H_PLANCK = 6.626e-34  # J s   (workbook: =0.6626*10^-33)
K_BOLTZ = 1.3806e-23  # J/K   (workbook)
E_NEPER = 2.7183      # workbook value of e


# --------------------------------------------------------------------------
# reaction models, exactly as the workbook columns define them
# --------------------------------------------------------------------------

def _g(label: str, a: float) -> float:
    if label == "F1/3":      # workbook: 1-(1-a)^(2/3)
        return 1 - (1 - a) ** (2 / 3)
    if label == "F3/4":
        return 1 - (1 - a) ** 0.25
    if label == "F3/2":
        return (1 - a) ** -0.5 - 1
    if label == "F2":
        return (1 - a) ** -1 - 1
    if label == "F3":
        return (1 - a) ** -2 - 1
    if label == "P3/2":
        return a ** 1.5
    if label == "P1/2":
        return a ** 0.5
    if label == "P1/3":
        return a ** (1 / 3)
    if label == "P1/4":
        return a ** 0.25
    if label == "E1":
        return math.log(a)
    if label == "A1,F1":
        return -math.log(1 - a)
    if label == "A3/2":
        return (-math.log(1 - a)) ** (2 / 3)
    if label == "A2":
        return (-math.log(1 - a)) ** 0.5
    if label == "A3":
        return (-math.log(1 - a)) ** (1 / 3)
    if label == "A4":
        return (-math.log(1 - a)) ** 0.25
    if label == "Au":
        return math.log(a / (1 - a))
    if label == "R1,F0,P1":
        return a
    if label == "R2,F1/2":
        return 1 - (1 - a) ** 0.5
    if label == "R3,F2/3":
        return 1 - (1 - a) ** (2 / 3)
    if label == "D1":
        return a ** 2
    raise KeyError(label)


#: column order of the workbook sheets (G, H, I, J, K, M, N, O, P, Q, S, T,
#: U, V, W, X, Z, AA, AB, AD)
MODELS: list[str] = [
    "F1/3", "F3/4", "F3/2", "F2", "F3", "P3/2", "P1/2", "P1/3", "P1/4",
    "E1", "A1,F1", "A3/2", "A2", "A3", "A4", "Au", "R1,F0,P1", "R2,F1/2",
    "R3,F2/3", "D1",
]

MODEL_NAMES = {
    'F1/3': 'F1/3   1-(1-α)^2/3',
    'F3/4': 'F3/4   1-(1-α)^1/4',
    'F3/2': 'F3/2   (1-α)^-1/2 - 1',
    'F2': 'F2   (1-α)^-1 - 1',
    'F3': 'F3   (1-α)^-2 - 1',
    'P3/2': 'P3/2   α^3/2',
    'P1/2': 'P1/2   α^1/2',
    'P1/3': 'P1/3   α^1/3',
    'P1/4': 'P1/4   α^1/4',
    'E1': 'E1   ln α',
    'A1,F1': 'A1,F1   -ln(1-α)',
    'A3/2': 'A3/2   [-ln(1-α)]^2/3',
    'A2': 'A2   [-ln(1-α)]^1/2',
    'A3': 'A3   [-ln(1-α)]^1/3',
    'A4': 'A4   [-ln(1-α)]^1/4',
    'Au': 'Au   ln[α/(1-α)]',
    'R1,F0,P1': 'R1,F0,P1   α',
    'R2,F1/2': 'R2,F1/2   1-(1-α)^1/2',
    'R3,F2/3': 'R3,F2/3   1-(1-α)^1/3',
    'D1': 'D1   α^2',
}


def g_of_alpha(label: str, alpha: float) -> float:
    """Integral reaction model g(alpha) for one of the workbook models."""
    return _g(label, alpha)


# --------------------------------------------------------------------------
# small linear-algebra helpers (same definitions Excel SLOPE/RSQ/INTERCEPT use)
# --------------------------------------------------------------------------

def linfit(xs, ys):
    """Return (slope, intercept, r2) using Excel's least-squares definitions."""
    n = len(xs)
    if n < 2:
        raise ValueError("at least two points are needed for a fit")
    mx = sum(xs) / n
    my = sum(ys) / n
    sxx = sum((x - mx) ** 2 for x in xs)
    sxy = sum((x - mx) * (y - my) for x, y in zip(xs, ys))
    if sxx == 0:
        raise ValueError("all x values are identical, cannot fit a line")
    slope = sxy / sxx
    intercept = my - slope * mx
    syy = sum((y - my) ** 2 for y in ys)
    r2 = (sxy * sxy) / (sxx * syy) if syy > 0 else float("nan")
    return slope, intercept, r2


# --------------------------------------------------------------------------
# single heating rate
# --------------------------------------------------------------------------

@dataclass
class ModelResult:
    model: str
    slope: float
    intercept: float
    r2: float
    ea_j: float
    ea_kj: float
    a_factor: float


@dataclass
class MethodResult:
    method: str
    models: list[ModelResult] = field(default_factory=list)

    @property
    def valid(self) -> list[ModelResult]:
        return [m for m in self.models if m.r2 == m.r2]   # drop NaN rows

    @property
    def best(self) -> ModelResult:
        return max(self.valid, key=lambda m: m.r2)


METHODS = ["Coats and Redfern", "Wanjun et al", "Madhusudanan-Krishnan-Ninan", "Tang et al"]


def _temperature_factor(method: str, t: float) -> float:
    """Divisor applied to g(alpha) before taking the logarithm."""
    if method in ("Coats and Redfern", "Wanjun et al"):
        return t ** 2
    if method == "Madhusudanan-Krishnan-Ninan":
        return t ** 1.921503
    if method == "Tang et al":
        return t ** 1.894661
    raise KeyError(method)


def temperature_factor(method: str, t_kelvin: float) -> float:
    """The power of T that divides g(alpha) before the logarithm."""
    return _temperature_factor(method, t_kelvin)


def axis_label(method: str) -> str:
    """Label of the ordinate used by each method."""
    if method in ("Coats and Redfern", "Wanjun et al"):
        return "ln[g(α)/T²]"
    if method == "Madhusudanan-Krishnan-Ninan":
        return "ln[g(α)/T^1.9215]"
    return "ln[g(α)/T^1.8947]"


def _ea_from_slope(method: str, slope: float) -> float:
    """Activation energy in J/mol from the fitted slope (x = 1/T in K^-1)."""
    if method in ("Coats and Redfern", "Wanjun et al"):
        return -slope * R
    if method == "Madhusudanan-Krishnan-Ninan":
        return slope / -0.120394
    if method == "Tang et al":
        return -slope * R / 1.00145033
    raise KeyError(method)


def _a_factor(method: str, intercept: float, ea_j: float, beta: float) -> float:
    """Pre-exponential factor from the fitted intercept (workbook formulas)."""
    if method == "Coats and Redfern":
        return math.exp(intercept) * beta * ea_j / R
    if method == "Wanjun et al":
        return math.exp(intercept) * beta * (1.00198842 * ea_j + R * 560)
    if method == "Madhusudanan-Krishnan-Ninan":
        return beta * R * math.exp(intercept - (3.77205 - 1.921503 * math.log(ea_j))) / ea_j
    if method == "Tang et al":
        return math.exp(intercept - (3.635041 - 1.89466 * math.log(ea_j))) * beta * R / ea_j
    raise KeyError(method)


def single_rate(t_c, alpha, beta: float, tp: float, tp_unit: str = "K") -> dict:
    """Run the four integral methods over the 20 models.

    t_c, alpha : equally long sequences of temperature (degC) and conversion.
    beta       : heating rate (degC/min), so every A comes out per minute.
    tp         : peak temperature, used only by the thermodynamic terms.
    tp_unit    : "C" or "K", the unit of tp.  The workbook leaves it unlabelled,
                 but its own thermodynamic values only reproduce when the number
                 is read as kelvin, so "K" is the default.  The app shows the
                 choice and switches the arithmetic with it.
    """
    if len(t_c) != len(alpha):
        raise ValueError("the temperature and conversion lists must be the same length")
    if beta <= 0:
        raise ValueError("the heating rate must be positive")

    # A row that cannot enter the fit is dropped and reported, never fatal.
    keep, dropped = [], []
    for i, (t, a) in enumerate(zip(t_c, alpha)):
        if not 0 < a < 1:
            dropped.append({"row": i + 1, "t": t, "alpha": a,
                            "reason": "\u03b1 is not between 0 and 1"})
        elif not t + 273 > 0:
            dropped.append({"row": i + 1, "t": t, "alpha": a,
                            "reason": "temperature is at or below absolute zero"})
        else:
            keep.append(i)
    if len(keep) < 2:
        raise ValueError("fewer than two rows are usable"
                         + (": " + "; ".join(f"row {d['row']} ({d['reason']})" for d in dropped[:4])
                            if dropped else " and at least two are needed"))
    t_c = [t_c[i] for i in keep]
    alpha = [alpha[i] for i in keep]

    t_k = [t + 273 for t in t_c]
    inv_t = [1 / t for t in t_k]

    out: dict[str, MethodResult] = {}
    for method in METHODS:
        res = MethodResult(method)
        for model in MODELS:
            try:
                ys = [math.log(_g(model, a) / _temperature_factor(method, t))
                      for a, t in zip(alpha, t_k)]
            except (ValueError, ZeroDivisionError, OverflowError):
                ys = None          # g(alpha) <= 0 for this model: Excel shows #NUM!
            if ys is None or any(y != y for y in ys):
                res.models.append(ModelResult(model, float("nan"), float("nan"),
                                              float("nan"), float("nan"),
                                              float("nan"), float("nan")))
                continue
            slope, intercept, r2 = linfit(inv_t, ys)
            ea_j = _ea_from_slope(method, slope)
            try:
                a_fac = _a_factor(method, intercept, ea_j, beta)
            except (ValueError, ZeroDivisionError, OverflowError):
                a_fac = float("nan")     # a non-positive Ea has no A in these formulas
            res.models.append(ModelResult(model, slope, intercept, r2, ea_j,
                                          ea_j / 1000.0, a_fac))
        out[method] = res

    best_per_method = {m: out[m].best for m in METHODS}
    overall = max(best_per_method.values(), key=lambda m: m.r2)
    overall_method = next(m for m in METHODS if best_per_method[m] is overall)

    tp_k = tp if str(tp_unit).upper().startswith("K") else tp + 273.0
    # thermodynamic parameters of activation at the peak temperature.
    # Eyring wants A in 1/s, and A is fitted per minute, so it is converted.
    a_per_s = overall.a_factor / 60.0
    try:
        ds = R * math.log(a_per_s * H_PLANCK / (E_NEPER * K_BOLTZ * tp_k))      # J/(mol K)
    except (ValueError, ZeroDivisionError):
        ds = float("nan")
    dh = (overall.ea_j - R * tp_k) / 1000.0                                     # kJ/mol
    dg = (dh * 1000.0 - tp_k * ds) / 1000.0                                     # kJ/mol

    # the same three quantities as the workbook computes them, kept so the
    # validation script can show exactly what differs and why: the workbook
    # uses the number 450 as if it were kelvin, keeps A per minute, and writes
    # 8.341 for the gas constant.
    tp_sheet = tp
    try:
        ds_sheet = R * math.log(overall.a_factor * H_PLANCK / (E_NEPER * K_BOLTZ * tp_sheet))
    except (ValueError, ZeroDivisionError):
        ds_sheet = float("nan")
    dh_sheet = (overall.ea_j - 8.341 * tp_sheet) / 1000.0
    dg_sheet = (dh_sheet * 1000.0 - tp_sheet * ds_sheet) / 1000.0

    return {
        "methods": out,
        "best_per_method": best_per_method,
        "overall": overall,
        "overall_method": overall_method,
        "thermo": {
            "dg_kj": dg,
            "dh_kj": dh,
            "ds_j": ds,
            "tp_k": tp_k,
            "tp_input": tp,
            "tp_unit": "K" if str(tp_unit).upper().startswith("K") else "C",
            "a_per_s": a_per_s,
            "a_per_min": overall.a_factor,
        },
        "thermo_workbook": {
            "dg_kj": dg_sheet,
            "dh_kj": dh_sheet,
            "ds_j": ds_sheet,
        },
        "dropped": dropped,
        "used": list(zip(t_c, alpha)),
    }


# --------------------------------------------------------------------------
# multiple heating rate
# --------------------------------------------------------------------------

def _gas_alpha(alpha: float) -> float:
    """g(alpha) = (1-alpha)^-1 - 1, the F2 model the workbook uses for A."""
    return (1 - alpha) ** -1 - 1


def kas(alphas, betas, temps) -> list[dict]:
    """Kissinger-Akahira-Sunose: ln(beta/T^2) vs 1000/T."""
    rows = []
    for j, a in enumerate(alphas):
        xs = [1000.0 / temps[i][j] for i in range(len(betas))]
        ys = [math.log(betas[i] / temps[i][j] ** 2) for i in range(len(betas))]
        slope, intercept, r2 = linfit(xs, ys)
        ea_kj = -slope * R
        a_factor = math.exp(intercept) * ea_kj * 1000.0 * _gas_alpha(a) / R
        rows.append({"alpha": a, "slope": slope, "intercept": intercept, "r2": r2,
                     "ea_kj": ea_kj, "ea_j": ea_kj * 1000.0, "a_factor": a_factor})
    return rows


def fwo(alphas, betas, temps) -> list[dict]:
    """Flynn-Wall-Ozawa: ln(beta) vs 1000/T, Ea = -slope*R/1.0516."""
    rows = []
    for j, a in enumerate(alphas):
        xs = [1000.0 / temps[i][j] for i in range(len(betas))]
        ys = [math.log(betas[i]) for i in range(len(betas))]
        slope, intercept, r2 = linfit(xs, ys)
        ea_kj = -slope * R / 1.0516
        a_factor = math.exp(intercept + 5.331) * R * _gas_alpha(a) / (ea_kj * 1000.0)
        rows.append({"alpha": a, "slope": slope, "intercept": intercept, "r2": r2,
                     "ea_kj": ea_kj, "ea_j": ea_kj * 1000.0, "a_factor": a_factor})
    return rows


def friedman(alphas, betas, temps, dadt) -> list[dict]:
    """Friedman: ln(dalpha/dt) vs 1000/T, Ea = -slope*R (kJ/mol)."""
    rows = []
    for j, a in enumerate(alphas):
        xs = [1000.0 / temps[i][j] for i in range(len(betas))]
        ys = [math.log(dadt[i][j]) for i in range(len(betas))]
        slope, intercept, r2 = linfit(xs, ys)
        ea_kj = -slope * R
        rows.append({"alpha": a, "slope": slope, "intercept": intercept, "r2": r2,
                     "ea_kj": ea_kj, "ea_j": ea_kj * 1000.0})
    return rows


def derive_dadt(alphas, betas, temps) -> dict:
    """d(alpha)/dt from the slope of the conversion-against-temperature table.

    d(alpha)/dt = beta * d(alpha)/dT, and d(alpha)/dT = 1 / (dT/d(alpha)).
    dT/d(alpha) is a central difference over the two neighbouring conversions,
    one-sided at the first and last conversion, on the same temperature grid the
    other three methods use, so nothing from another temperature scale can
    enter.  Returns the d(alpha)/dt grid, the dT/d(alpha) grid and, for each
    point, which rule was used ("central" or "one-sided").
    """
    n = len(alphas)
    if n < 2:
        raise ValueError("at least two conversions are needed to derive dα/dt")
    if any(alphas[k + 1] <= alphas[k] for k in range(n - 1)):
        raise ValueError("the conversions must increase from left to right")
    dtdalpha, dadt, rule = [], [], []
    for i, beta in enumerate(betas):
        row_t, row_d, row_r = [], [], []
        for j in range(n):
            if n == 2 or j == 0:
                k0, k1, how = 0, 1, "one-sided"
            elif j == n - 1:
                k0, k1, how = n - 2, n - 1, "one-sided"
            else:
                k0, k1, how = j - 1, j + 1, "central"
            slope = ((temps[i][k1] - temps[i][k0])
                     / (alphas[k1] - alphas[k0]))
            if not slope > 0:
                raise ValueError(
                    "the temperature must rise with conversion at every point "
                    "to derive dα/dt")
            row_t.append(slope)
            row_d.append(beta / slope)
            row_r.append(how)
        dtdalpha.append(row_t)
        dadt.append(row_d)
        rule.append(row_r)
    return {"dadt": dadt, "dtdalpha": dtdalpha, "rule": rule}


# --------------------------------------------------------------------------
# source data: temperature and weight -> conversion and rate
# --------------------------------------------------------------------------

def alpha_from_weight(weights, w_initial=None, w_final=None) -> list[float]:
    """Conversion from the sample weight: alpha = (W1 - W) / (W1 - Wf).

    W1 and Wf are the first and last weights unless given explicitly, which is
    what the workbook's helper column does.
    """
    if len(weights) < 2:
        raise ValueError("at least two weight values are needed")
    w1 = weights[0] if w_initial is None else float(w_initial)
    wf = weights[-1] if w_final is None else float(w_final)
    if w1 == wf:
        raise ValueError("the first and last weight are equal, so α cannot be formed; "
                         "enter W1 and Wf by hand")
    return [(w1 - w) / (w1 - wf) for w in weights]


def _poly_eval_at_zero(xs, ys, degree) -> float:
    """Least-squares polynomial through (xs, ys), evaluated at x = 0."""
    n = degree + 1
    a = [[sum(x ** (i + j) for x in xs) for j in range(n)] for i in range(n)]
    b = [sum(y * x ** i for x, y in zip(xs, ys)) for i in range(n)]
    for col in range(n):                       # Gaussian elimination, partial pivot
        piv = max(range(col, n), key=lambda r: abs(a[r][col]))
        if abs(a[piv][col]) < 1e-12:
            return sum(ys) / len(ys)
        if piv != col:
            a[col], a[piv] = a[piv], a[col]
            b[col], b[piv] = b[piv], b[col]
        for r in range(col + 1, n):
            factor = a[r][col] / a[col][col]
            if factor:
                for c in range(col, n):
                    a[r][c] -= factor * a[col][c]
                b[r] -= factor * b[col]
    coef = [0.0] * n
    for r in range(n - 1, -1, -1):
        coef[r] = (b[r] - sum(a[r][c] * coef[c] for c in range(r + 1, n))) / a[r][r]
    return coef[0]


def savgol_smooth(values, window, polyorder=2):
    """Savitzky-Golay smoothing of a weight trace.

    A polynomial of degree polyorder is fitted through window points around
    each row and its centre value is kept.  Towards the two ends the window
    shrinks so the fit stays symmetric, and the first and last values are kept
    exactly as measured.  A quadratic keeps the height of a rate peak, which a
    plain moving average flattens.

    Returns (smoothed, window_used, points).  If the window is unusable (even,
    under 3, or longer than the trace) the trace comes back unchanged with
    window_used = 0.
    """
    values = [float(v) for v in values]
    n = len(values)
    window = int(window)
    if window % 2 == 0:
        window -= 1
    if window < 3 or n < 3:
        return values, 0, n
    window = min(window, n if n % 2 else n - 1)
    if window < 3:
        return values, 0, n
    half = window // 2
    out = []
    for i in range(n):
        # the window shrinks towards the ends and the two end values stay exactly
        # as measured, so W1 and Wf, and therefore alpha = 0 and 1, do not move
        reach = min(half, i, n - 1 - i)
        if reach == 0:
            out.append(values[i])
            continue
        idx = list(range(i - reach, i + reach + 1))
        xs = list(range(-reach, reach + 1))
        degree = min(polyorder, 2 * reach)
        out.append(_poly_eval_at_zero(xs, [values[j] for j in idx], degree))
    return out, window, n


def source_run(t_c, weights, beta, w_initial=None, w_final=None,
               smooth=False, window=9, polyorder=2, alpha=None) -> dict:
    """One run of raw data: conversion from the weights, dα/dt from β and dα/dT.

    t_c    : temperature in degC, rising.
    weights: sample weight, one per temperature.
    beta   : heating rate, degC/min, so the time between two rows is dT/beta.
    alpha  : the conversion the file already carries.  When it is given the
             weights are not read at all, because a sheet that carries α has no
             weight column to read and nothing may be invented to stand in for
             one.  dα/dt is formed from α exactly as it is from a weight-derived α.
    """
    if len(t_c) < 3:
        raise ValueError("at least three rows are needed")
    if beta <= 0:
        raise ValueError("the heating rate must be positive")
    if alpha is not None:
        alpha = [float(a) for a in alpha]
        if len(alpha) != len(t_c):
            raise ValueError("the temperature and conversion lists must be the same length")
        w_raw: list[float] = []
        w_used, window_used, points = [], 0, len(alpha)
        w1 = wf = None
        smooth_used = False
    else:
        if len(t_c) != len(weights):
            raise ValueError("the temperature and weight lists must be the same length")
        w_raw = [float(w) for w in weights]
        w_used, window_used, points = (savgol_smooth(w_raw, window, polyorder)
                                       if smooth else (w_raw, 0, len(w_raw)))
        alpha = alpha_from_weight(w_used, w_initial, w_final)
        w1 = w_used[0] if w_initial is None else float(w_initial)
        wf = w_used[-1] if w_final is None else float(w_final)
        smooth_used = bool(smooth and window_used)
    # alpha needs only the weights, so it is formed even where the temperature
    # column cannot give a rate.  A repeated or falling T leaves that row's
    # d(alpha)/dt blank instead of emptying the whole column.
    dadt: list[float | None] = [None]
    flat: list[int] = []
    for i in range(1, len(t_c)):
        dt = (t_c[i] - t_c[i - 1]) / beta
        if dt <= 0:
            flat.append(i + 1)
            dadt.append(None)
            continue
        dadt.append((alpha[i] - alpha[i - 1]) / dt)
    return {"alpha": alpha, "dadt": dadt, "w1": w1, "wf": wf, "flat_rows": flat,
            "smooth": smooth_used,
            "window": window_used, "polyorder": polyorder if window_used else 0,
            "points": points,
            "from_alpha": w1 is None,
            "w_raw_first": w_raw[0] if w_raw else None,
            "w_raw_last": w_raw[-1] if w_raw else None,
            "w_smooth": w_used}


def interp_at(targets, xs, ys) -> list[float | None]:
    """Linear interpolation of ys at each target x, from points sorted by xs."""
    out: list[float | None] = []
    for t in targets:
        val = None
        for i in range(len(xs) - 1):
            x0, x1 = xs[i], xs[i + 1]
            if x0 <= t <= x1 and x1 > x0:
                val = ys[i] + (t - x0) / (x1 - x0) * (ys[i + 1] - ys[i])
                break
        out.append(val)
    return out


def run_to_grid(alphas, t_c, weights, beta, w_initial=None, w_final=None,
                smooth=False, window=9, polyorder=2, alpha=None) -> dict:
    """Read one raw run at the requested conversions.

    Returns the temperatures (K) and dα/dt (1/min) at each conversion, on the
    run's own temperature scale, plus the full conversion and rate columns.
    """
    run = source_run(t_c, weights, beta, w_initial, w_final,
                     smooth=smooth, window=window, polyorder=polyorder, alpha=alpha)
    alpha, dadt = run["alpha"], run["dadt"]
    pts = [(alpha[i], t_c[i] + 273.0, dadt[i])
           for i in range(1, len(alpha)) if dadt[i] is not None]
    pts.sort()
    xs = [p[0] for p in pts]
    temps = interp_at(alphas, xs, [p[1] for p in pts])
    rates = interp_at(alphas, xs, [p[2] for p in pts])
    return {"alpha": alpha, "dadt": dadt, "temps": temps, "rates": rates,
            "w1": run["w1"], "wf": run["wf"], "beta": beta,
            "smooth": run["smooth"], "window": run["window"],
            "polyorder": run["polyorder"], "points": run["points"]}


def _h_x(x: float) -> float:
    """4th-order rational (Senum-Yang) approximation of the temperature integral."""
    return ((x ** 4 + 18 * x ** 3 + 88 * x ** 2 + 96 * x)
            / (x ** 4 + 20 * x ** 3 + 120 * x ** 2 + 240 * x + 120))


def _H_x(x: float) -> float:
    """H(x) exactly as the workbook builds it."""
    return (math.exp(-x) * _h_x(x) / x ** 2) / (0.0048 * math.exp(-1.0516 * x))


def iterative(alphas, betas, temps, iterations: int = 4) -> list[dict]:
    """Iterative isoconversional procedure, exactly as the '0.1'..'0.9' sheets.

    Pass 1 is the plain Ozawa fit (H(x) = 1).  Each later pass re-evaluates
    x = Ea/(RT) and H(x) with the previous estimate.  The reported value is the
    mean of the Ea from every pass, which is what the workbook averages.
    """
    rows = []
    for j, a in enumerate(alphas):
        ea_kj = None
        estimates = []
        slope = intercept = r2 = float("nan")
        for _ in range(iterations):
            xs, ys = [], []
            for i in range(len(betas)):
                xs.append(1000.0 / temps[i][j])
                if ea_kj is None:
                    ys.append(math.log(betas[i]))
                else:
                    x = ea_kj * 1000.0 / (R * temps[i][j])
                    ys.append(math.log(betas[i] / _H_x(x)))
            slope, intercept, r2 = linfit(xs, ys)
            ea_kj = slope * R / -1.0516
            estimates.append(ea_kj)
        rows.append({"alpha": a, "slope": slope, "r2": r2,
                     "ea_kj": sum(estimates) / len(estimates),
                     "ea_j": sum(estimates) / len(estimates) * 1000.0,
                     "estimates": estimates,
                     "xs": list(xs), "ys": list(ys), "intercept": intercept})
    return rows


def method_points(method, betas, temps, rates=None, ea_kj=None, row=None) -> tuple:
    """The (x, y) points one conversion contributes to its fit.

    kas       ln(beta/T^2)   against 1000/T
    fwo       ln(beta)       against 1000/T
    friedman  ln(dalpha/dt)  against 1000/T
    iterative ln(beta/H(x))  against 1000/T, with H(x) built from the fitted Ea
    """
    if method == "kas":
        return ([1000.0 / t for t in temps],
                [math.log(b / t ** 2) for b, t in zip(betas, temps)])
    if method == "fwo":
        return [1000.0 / t for t in temps], [math.log(b) for b in betas]
    if method == "friedman":
        if not rates:
            raise ValueError("Friedman needs dα/dt")
        return [1000.0 / t for t in temps], [math.log(r) for r in rates]
    if method == "iterative":
        if row is not None and row.get("xs"):
            return list(row["xs"]), list(row["ys"])
        xs, ys = [], []
        for b, t in zip(betas, temps):
            x = ea_kj * 1000.0 / (R * t)
            xs.append(1000.0 / t)
            ys.append(math.log(b / _H_x(x)))
        return xs, ys
    raise KeyError(method)


def multi_rate(alphas, betas, temps, dadt=None, friedman_route=None) -> dict:
    """Run every multi-heating-rate method on the alpha x beta grid.

    friedman_route says where d(alpha)/dt comes from:
      "measured"  the dadt grid, measured on this same grid of conversions and
                  heating rates;
      "derived"   d(alpha)/dT taken from the T(alpha) table above and converted
                  with the heating rate, d(alpha)/dt = beta * d(alpha)/dT;
      "auto"      measured when the dadt grid is filled, derived otherwise.
    Friedman always uses the same temperatures as the other three methods; no
    other temperature scale can reach it.
    """
    if len(temps) != len(betas):
        raise ValueError("one temperature row is needed for each heating rate")
    for row in temps:
        if len(row) != len(alphas):
            raise ValueError("each temperature row must have one value per conversion")
    if len(betas) < 2:
        raise ValueError("at least two heating rates are needed")
    for a in alphas:
        if not 0 < a < 1:
            raise ValueError("every conversion must be between 0 and 1")
    if dadt:
        for row in dadt:
            for v in row:
                if v is not None and not v > 0:
                    raise ValueError("every dα/dt value must be greater than zero")
    for row in temps:
        for t in row:
            if not t > 0:
                raise ValueError("temperatures must be in kelvin and positive")

    route = friedman_route or "auto"
    if route not in ("auto", "measured", "derived"):
        raise ValueError("unknown Friedman route")
    if route == "auto":
        route = "measured" if dadt else "derived"
    if route == "measured" and not dadt:
        raise ValueError("measured dα/dt was chosen but the dα/dt grid is empty")

    out = {"kas": kas(alphas, betas, temps),
           "fwo": fwo(alphas, betas, temps),
           "iterative": iterative(alphas, betas, temps),
           "friedman_route": None}
    if route == "derived" and len(alphas) >= 2:
        derived = derive_dadt(alphas, betas, temps)
        dadt = derived["dadt"]
        out["friedman_dtdalpha"] = derived["dtdalpha"]
        out["friedman_rule"] = derived["rule"]
    elif route == "derived":
        dadt = None          # one conversion is not enough to differentiate
    if dadt:
        out["friedman"] = friedman(alphas, betas, temps, dadt)
        out["friedman_dadt"] = dadt
        out["friedman_route"] = route
    for key in ("kas", "fwo", "iterative", "friedman"):
        if key in out:
            rows = out[key]
            out[key + "_mean"] = sum(r["ea_kj"] for r in rows) / len(rows)
    return out
