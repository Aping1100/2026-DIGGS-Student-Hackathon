"""
Shared building blocks for the design tools (retaining wall, pile foundation,
cantilever excavation, supported wall).

* All engines work in SI (m, kN, kPa, kN/m3, degrees).
* Results are described once, as a "report" (summary checks, tables, figures,
  references).  The web page and the Excel file are both rendered from that
  same report, so what is previewed on screen is what is exported.
"""

from __future__ import annotations

import base64
import io
import math
from functools import lru_cache
from typing import Any, Dict, Iterable, List, Optional, Sequence, Tuple

GAMMA_W = 9.81  # kN/m3
PA = 100.0  # atmospheric pressure used by the empirical correlations, kPa


# ---------------------------------------------------------------------------
# Units
# ---------------------------------------------------------------------------
# kind: (metric label, imperial label, multiplier SI -> imperial, decimals metric, decimals imperial)
UNITS: Dict[str, Tuple[str, str, float, int, int]] = {
    "length": ("m", "ft", 3.280839895, 2, 2),
    "distance": ("km", "mi", 0.6213711922, 1, 1),
    "area": ("m²", "ft²", 10.76391042, 3, 3),
    "settlement": ("mm", "in", 1.0 / 25.4, 1, 2),
    "gamma": ("kN/m³", "pcf", 6.365880354, 2, 1),
    "stress": ("kPa", "ksf", 1.0 / 47.88025898, 1, 3),
    "force": ("kN", "kip", 1.0 / 4.4482216153, 1, 1),
    "force_m": ("kN/m", "kip/ft", 0.0685217659, 1, 2),
    "moment": ("kN·m", "kip·ft", 0.7375621493, 1, 1),
    "moment_m": ("kN·m/m", "kip·ft/ft", 0.2248089431, 1, 2),
    "section_m": ("cm³/m", "in³/ft", 0.0186000744, 0, 2),
    "section": ("cm³", "in³", 1.0 / 16.387064, 0, 1),
    "steel_area": ("cm²", "in²", 0.15500031, 1, 2),
    "steel_area_run": ("cm²/m", "in²/ft", 0.0472440945, 1, 2),
    "temperature": ("°C", "°F", 1.8, 0, 0),  # a temperature difference
    "modulus": ("GPa", "ksi", 145.0377377, 1, 0),
    "steel": ("MPa", "ksi", 0.1450377377, 0, 1),
    "soil_modulus": ("MPa", "ksf", 20.88543423, 1, 0),
    "cv": ("m²/yr", "ft²/yr", 10.76391042, 2, 1),
    "inertia": ("cm⁴", "in⁴", 1.0 / 41.62314256, 0, 0),
    "inertia_run": ("cm⁴/m", "in⁴/ft", 0.3048 / 41.62314256, 0, 1),
    "nh": ("kN/m³", "pci", 0.0036839606, 0, 1),
    "angle": ("°", "°", 1.0, 1, 1),
    "factor": ("", "", 1.0, 2, 2),
    "coef": ("", "", 1.0, 3, 3),
    "count": ("", "", 1.0, 0, 0),
    "text": ("", "", 1.0, 0, 0),
}


def is_imperial(unit_system: Any) -> bool:
    return str(unit_system or "metric").strip().lower().startswith("imp")


def unit_label(kind: str, unit_system: str) -> str:
    u = UNITS[kind]
    return u[1] if is_imperial(unit_system) else u[0]


def to_si(value: float, kind: str, unit_system: str) -> float:
    return value / UNITS[kind][2] if is_imperial(unit_system) else value


def from_si(value: float, kind: str, unit_system: str) -> float:
    return value * UNITS[kind][2] if is_imperial(unit_system) else value


def show(value: Any, kind: str, unit_system: str) -> Any:
    """SI value -> rounded number in the user's units (text and None pass through)."""
    if value is None:
        return "-"
    if isinstance(value, str) or kind == "text":
        return value
    v = float(value)
    if math.isinf(v):
        return "> 10"
    if math.isnan(v):
        return "-"
    dec = UNITS[kind][4] if is_imperial(unit_system) else UNITS[kind][3]
    v = round(from_si(v, kind, unit_system), dec)
    return int(v) if dec == 0 else v


def show_text(value: Any, kind: str, unit_system: str) -> str:
    v = show(value, kind, unit_system)
    if isinstance(v, str):
        return v
    dec = UNITS[kind][4] if is_imperial(unit_system) else UNITS[kind][3]
    lab = unit_label(kind, unit_system)
    sep = "" if kind == "angle" else " "
    return f"{v:.{dec}f}{sep}{lab}".strip()


class InputError(ValueError):
    """A problem in the user's input, phrased so that it can be shown as is."""


def seismic_inputs(data):
    """PGA_M (g) and magnitude of a liquefaction request; both are needed, there is no default."""
    out = []
    for key, name, lo, hi in (("pga", "PGA_M (in g, for example 0.45)", 0, 3), ("mw", "Mw", 4, 9.5)):
        try:
            value = float(data.get(key))
        except (TypeError, ValueError):
            raise InputError(f"{name}: enter a number") from None
        if not (lo < value <= hi or value == lo > 0):  # also refuses NaN
            raise InputError(f"{name}: must be {'more than 0' if lo == 0 else f'at least {lo}'} and not more than {hi}")
        out.append(value)
    return out


class Reader:
    """Reads the request JSON, converts to SI and gives clear messages."""

    def __init__(self, data: Dict[str, Any], unit_system: Optional[str] = None):
        self.data = data or {}
        self.units = unit_system or self.data.get("unit_system") or "metric"

    def num(self, key: str, label: str, kind: str = "coef", default: Optional[float] = None,
            lo: Optional[float] = None, hi: Optional[float] = None, positive: bool = False) -> float:
        raw = self.data.get(key)
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            if default is None:
                raise InputError(f"{label} is required.")
            return default
        try:
            v = float(raw)
        except (TypeError, ValueError):
            raise InputError(f"{label} must be a number.")
        if not math.isfinite(v):
            raise InputError(f"{label} must be a finite number.")
        v = to_si(v, kind, self.units)
        if positive and v <= 0:
            raise InputError(f"{label} must be greater than 0.")
        if lo is not None and v < lo - 1e-9:
            raise InputError(f"{label} must be at least {show_text(lo, kind, self.units)}.")
        if hi is not None and v > hi + 1e-9:
            raise InputError(f"{label} must not exceed {show_text(hi, kind, self.units)}.")
        return v

    def opt(self, key: str, label: str, kind: str = "coef", **kw) -> Optional[float]:
        raw = self.data.get(key)
        if raw is None or (isinstance(raw, str) and not raw.strip()):
            return None
        return self.num(key, label, kind, **kw)

    def flag(self, key: str, default: bool = False) -> bool:
        raw = self.data.get(key)
        if raw is None or raw == "":
            return default
        if isinstance(raw, bool):
            return raw
        return str(raw).strip().lower() in ("1", "true", "yes", "on")

    def choice(self, key: str, label: str, options: Sequence[str], default: str) -> str:
        raw = self.data.get(key)
        if raw is None or raw == "":
            return default
        if raw not in options:
            raise InputError(f"{label}: '{raw}' is not one of {', '.join(options)}.")
        return raw


# ---------------------------------------------------------------------------
# Earth pressure coefficients
# ---------------------------------------------------------------------------
def rankine_ka(phi: float, alpha: float = 0.0) -> float:
    """Rankine Ka on a vertical plane, sloping backfill alpha (thrust parallel to slope)."""
    p, a = math.radians(phi), math.radians(alpha)
    if abs(alpha) < 1e-9:
        return math.tan(math.pi / 4 - p / 2) ** 2
    if alpha > phi + 1e-9:
        raise InputError("Backfill slope must not be steeper than the backfill friction angle.")
    root = math.sqrt(max(0.0, math.cos(a) ** 2 - math.cos(p) ** 2))
    return math.cos(a) * (math.cos(a) - root) / (math.cos(a) + root)


def rankine_kp(phi: float) -> float:
    return math.tan(math.pi / 4 + math.radians(phi) / 2) ** 2


def coulomb_ka(phi: float, delta: float = 0.0, alpha: float = 0.0) -> float:
    """Coulomb Ka, vertical wall face (thrust inclined at delta to the normal)."""
    return mononobe_okabe_ka(phi, delta, alpha, 0.0, 0.0)


def coulomb_kp(phi: float, delta: float = 0.0) -> float:
    """Coulomb Kp, vertical face, level ground."""
    p, d = math.radians(phi), math.radians(delta)
    root = math.sqrt(math.sin(p + d) * math.sin(p) / math.cos(d))
    if p + d > math.pi / 2 or root > 0.98:
        raise InputError("Coulomb passive pressure has no usable value for this friction angle and wall friction. Use Caquot-Kerisel.")
    denom = math.cos(d) * (1.0 - root) ** 2
    return math.cos(p) ** 2 / denom


def mononobe_okabe_ka(phi: float, delta: float, alpha: float, kh: float, kv: float) -> float:
    """Mononobe-Okabe Kae, vertical wall face."""
    p, d, a = math.radians(phi), math.radians(delta), math.radians(alpha)
    psi = math.atan2(kh, 1.0 - kv)
    if phi - alpha - math.degrees(psi) < -1e-9:
        raise InputError(
            "Mononobe-Okabe has no solution here: friction angle - backfill slope must be at least "
            f"{math.degrees(psi):.1f}° (seismic angle). Reduce kh or the slope."
        )
    root = math.sqrt(max(0.0, math.sin(p + d) * math.sin(p - psi - a)) / (math.cos(d + psi) * math.cos(a)))
    return math.cos(p - psi) ** 2 / (math.cos(psi) * math.cos(d + psi) * (1.0 + root) ** 2)


# Colour and line style of each earth pressure method, the same in every figure
METHOD_STYLE = {
    "Rankine": ("#257de0", "-"), "Coulomb": ("#f47230", "-"), "Caquot-Kerisel": ("#00b894", (0, (4, 2))), "At-rest": ("#6a4ce2", "-"),
}


def interp(x: float, xs: Sequence[float], ys: Sequence[float]) -> float:
    if x <= xs[0]:
        return ys[0]
    for i in range(1, len(xs)):
        if x <= xs[i]:
            t = (x - xs[i - 1]) / (xs[i] - xs[i - 1])
            return ys[i - 1] + t * (ys[i] - ys[i - 1])
    return ys[-1]


def log_spiral_kp(phi: float, ratio: float) -> float:
    """Passive coefficient, vertical face, level ground, delta = ratio·phi: UFC 3-220-20 (2025) Eq. 4-12."""
    if phi <= 0:
        return 1.0
    s = math.sin(math.radians(phi))
    return math.exp(math.log((1 + s) / (1 - s)) * (1.443 * min(max(ratio, 0.0), 1.0) * s + 1))


@lru_cache(maxsize=512)
def log_spiral_ka(phi: float, ratio: float) -> float:
    """
    Active coefficient, vertical face, level ground, delta = ratio·phi.

    Largest thrust over all log-spiral failure surfaces through the wall base (moment
    equilibrium about the pole, thrust at the lower third). The friction on the spiral
    points at the pole, so it drops out. A straight surface is the Coulomb wedge.
    """
    import numpy as np

    if phi <= 0:
        return 1.0
    ratio = min(max(ratio, 0.0), 1.0)
    d, t = math.radians(phi * ratio), math.tan(math.radians(phi))
    n = np.linspace(0, 1, 41)[:, None, None]

    def k(w, th):  # wall height 1; exit point at distance w; th = angle of the spiral at its pole
        w, th = np.meshgrid(w, th, indexing="ij")
        end = np.exp(-th * t)
        chord = np.hypot(w, 1.0)
        ra = chord / np.sqrt(1 + end ** 2 - 2 * end * np.cos(th))
        ang = np.arctan2(1.0, w) + np.arccos(np.clip((ra ** 2 + chord ** 2 - (end * ra) ** 2) / (2 * ra * chord), -1, 1))
        x0, y0 = ra * np.cos(ang), ra * np.sin(ang)
        r, a = ra * np.exp(-n * th * t), np.arctan2(-y0, -x0) + n * th
        zero = np.zeros_like(w)[None]
        x = np.concatenate([x0 + r * np.cos(a), zero, zero])
        y = np.concatenate([y0 + r * np.sin(a), zero + 1, zero])
        c = x[:-1] * y[1:] - x[1:] * y[:-1]
        moment = ((x[:-1] + x[1:]) * c).sum(axis=0) / 6 - 0.5 * c.sum(axis=0) * x0
        arm = (y0 - 1 / 3) * math.cos(d) - x0 * math.sin(d)
        ok = (arm > 1e-6) & (moment > 0)
        return np.where(ok, 2 * moment / np.where(ok, arm, 1.0), 0.0)

    w0, w1, t0, t1, best = 0.05, 3.0, 1e-3, 1.5, 0.0
    for _ in range(4):
        ws, ts = np.linspace(w0, w1, 41), np.linspace(t0, t1, 41)
        grid = k(ws, ts)
        i, j = np.unravel_index(int(np.argmax(grid)), grid.shape)
        best = max(best, float(grid[i, j]))
        dw, dt = (w1 - w0) / 20, (t1 - t0) / 20
        w0, w1, t0, t1 = max(0.01, ws[i] - dw), ws[i] + dw, max(1e-3, ts[j] - dt), ts[j] + dt
    return best


def at_rest_k0(phi: float, ocr: float = 1.0) -> float:
    """K0 = (1 - sin phi)·OCR^sin phi, not more than Rankine Kp: UFC 3-220-20 (2025) Eq. 4-2."""
    s = math.sin(math.radians(phi))
    return min((1 - s) * max(ocr, 1.0) ** s, rankine_kp(phi))


# Coulomb overestimates passive resistance above this delta/phi: UFC 3-220-20 (2025) p. 190
COULOMB_KP_LIMIT = 0.4


def horizontal_ka(phi: float, method: str, delta_ratio: float) -> float:
    """Horizontal component of Ka on a vertical face with level ground."""
    if phi <= 0:
        return 1.0
    if method == "Rankine":
        return rankine_ka(phi)
    d = phi * delta_ratio
    k = coulomb_ka(phi, d) if method == "Coulomb" else log_spiral_ka(phi, delta_ratio)
    return k * math.cos(math.radians(d))


def horizontal_kp(phi: float, method: str, delta_ratio: float) -> float:
    if phi <= 0:
        return 1.0
    if method == "Rankine":
        return rankine_kp(phi)
    d = phi * delta_ratio
    k = coulomb_kp(phi, d) if method == "Coulomb" else log_spiral_kp(phi, delta_ratio)
    return k * math.cos(math.radians(d))


# ---------------------------------------------------------------------------
# Bearing capacity (Vesic / Hansen depth and inclination factors)
# ---------------------------------------------------------------------------
def bearing_factors(phi: float) -> Tuple[float, float, float]:
    if phi <= 0:
        return 5.14, 1.0, 0.0
    p = math.radians(phi)
    nq = math.exp(math.pi * math.tan(p)) * math.tan(math.pi / 4 + p / 2) ** 2
    return (nq - 1) / math.tan(p), nq, 2 * (nq + 1) * math.tan(p)


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
INK = "#191919"
MUTED = "#666666"
GRID = "#e7e7e7"
C_ACTIVE = "#f47230"  # driving / active
C_PASSIVE = "#00b894"  # resisting / passive
C_WATER = "#257de0"
C_WARN = "#dc3c3d"
C_CONCRETE = "#c9ccd1"
C_SAND = "#f3e3bd"
C_CLAY = "#d9c2a7"


def new_figure(width: float, height: float, ncols: int = 1, ratios: Optional[Sequence[float]] = None):
    """Object-oriented matplotlib figure (no pyplot state: safe with threaded workers)."""
    import matplotlib

    matplotlib.use("Agg")
    from matplotlib.figure import Figure

    fig = Figure(figsize=(width, height), dpi=110, facecolor="white")
    axes = fig.subplots(1, ncols, width_ratios=ratios) if ncols > 1 else fig.subplots()
    for ax in (axes if ncols > 1 else [axes]):
        style_axes(ax)
    return fig, axes


def style_axes(ax) -> None:
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color("#c2c2c2")
    ax.tick_params(colors=MUTED, labelsize=8.5, length=3)
    ax.xaxis.label.set_color(MUTED)
    ax.yaxis.label.set_color(MUTED)
    ax.title.set_color(INK)


def label_box(**kw) -> Dict[str, Any]:
    d = dict(boxstyle="round,pad=0.18", facecolor="white", edgecolor="none", alpha=0.82)
    d.update(kw)
    return d


def figure_png(fig) -> bytes:
    buf = io.BytesIO()
    fig.savefig(buf, format="png", bbox_inches="tight", facecolor="white")
    return buf.getvalue()


def figure_entry(title: str, fig, note: str = "") -> Dict[str, Any]:
    return {"title": title, "note": note, "png": figure_png(fig)}


def png_data_uri(png: bytes) -> str:
    return "data:image/png;base64," + base64.b64encode(png).decode("ascii")


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
BASIS_NOTE = (
    "Based on IBC 2024 and ASCE 7-22. The edition adopted by the state or city, with its amendments, is the one that applies. "
    "This is a calculation aid: a licensed Professional Engineer must review the design."
)


def excavation_safety(rep: "Report", depth: float) -> None:
    """OSHA and IBC points that depend on the excavation depth (m)."""
    ft = depth / 0.3048
    if ft >= 5:
        rep.rule("Worker protection", "Protective system from 5 ft (1.5 m) deep, unless in stable rock", "OSHA 29 CFR 1926.652(a)", True)
    if ft > 20:
        rep.warnings.append("The excavation is deeper than 20 ft (6.1 m): OSHA Subpart P needs the protective system designed by a registered professional engineer.")
    rep.notes += [
        "OSHA 29 CFR 1926.651: keep spoil and equipment at least 2 ft (0.6 m) from the edge, control water, and have a competent person inspect every day.",
        "IBC 2024 §1804.1: do not remove the support of a neighboring foundation without underpinning or other protection. Neighbors are not checked here.",
    ]


class Report:
    def __init__(self, tool: str, title: str, unit_system: str):
        self.tool = tool
        self.title = title
        self.units = "imperial" if is_imperial(unit_system) else "metric"
        self.checks: List[Dict[str, Any]] = []
        self.values: List[Dict[str, Any]] = []
        self.inputs: List[Dict[str, Any]] = []
        self.tables: List[Dict[str, Any]] = []
        self.figures: List[Dict[str, Any]] = []
        self.notes: List[str] = []
        self.warnings: List[str] = []
        self.refs: List[str] = []
        self.basis: List[Dict[str, str]] = []  # where each required value comes from
        self.raw: Dict[str, Any] = {}  # SI numbers, for tests and other code

    def check(self, label: str, value: Optional[float], required: Optional[float], kind: str = "factor",
              sense: str = ">=", detail: str = "") -> bool:
        """Adds a pass/fail line; value None means 'does not apply' and is shown as such."""
        if value is None:
            self.checks.append({"label": label, "value": "-", "required": "-", "status": "N/A", "detail": detail})
            return True
        infinite = math.isinf(value)
        ok = value >= required - 1e-9 if sense == ">=" else value <= required + 1e-9
        self.checks.append({
            "label": label,
            "value": "> 10" if infinite else show_text(value, kind, self.units),
            "required": f"{'≥' if sense == '>=' else '≤'} {show_text(required, kind, self.units)}",
            "status": "OK" if ok else "NG",
            "detail": detail,
        })
        return ok

    def rule(self, item: str, requirement: str, source: str, code: bool) -> None:
        """Names the source of a required value; code=False marks engineering practice."""
        self.basis.append({"item": item, "requirement": requirement, "source": source, "kind": "Code" if code else "Practice"})

    def at_least(self, label: str, entered: float, minimum: float, source: str) -> float:
        """Never lets an entered safety factor go below the minimum of the source."""
        if entered >= minimum - 1e-9:
            return entered
        self.warnings.append(f"{label}: {entered:g} was entered, but {source} needs at least {minimum:g}. {minimum:g} was used.")
        return minimum

    def value(self, label: str, value: Any, kind: str = "coef", detail: str = "") -> None:
        self.values.append({"label": label, "value": show_text(value, kind, self.units), "detail": detail})

    def input(self, label: str, value: Any, kind: str = "coef") -> None:
        self.inputs.append({"label": label, "value": show_text(value, kind, self.units)})

    def table(self, title: str, columns: Sequence[Tuple[str, str]], rows: Iterable[Sequence[Any]], note: str = "") -> None:
        heads = []
        for name, kind in columns:
            u = unit_label(kind, self.units)
            heads.append(f"{name} ({u})" if u else name)
        out = [[show(v, columns[i][1], self.units) for i, v in enumerate(row)] for row in rows]
        self.tables.append({"title": title, "columns": heads, "rows": out, "note": note})

    def figure(self, title: str, fig, note: str = "") -> None:
        self.figures.append(figure_entry(title, fig, note))

    @property
    def passed(self) -> bool:
        return all(c["status"] != "NG" for c in self.checks)

    def as_json(self) -> Dict[str, Any]:
        from knowledge_base import references

        return {
            "status": "success",
            "tool": self.tool,
            "title": self.title,
            "unit_system": self.units,
            "passed": self.passed,
            "checks": self.checks,
            "values": self.values,
            "inputs": self.inputs,
            "tables": self.tables,
            "figures": [{"title": f["title"], "note": f["note"], "image": png_data_uri(f["png"])} for f in self.figures],
            "notes": self.notes,
            "warnings": self.warnings,
            "basis": self.basis,
            "basis_note": BASIS_NOTE,
            "references": references(self.refs),
        }

    def as_excel(self) -> io.BytesIO:
        return report_to_excel(self)


def _png_size(png: bytes) -> Tuple[int, int]:
    return int.from_bytes(png[16:20], "big"), int.from_bytes(png[20:24], "big")


def report_to_excel(rep: Report) -> io.BytesIO:
    from openpyxl import Workbook
    from openpyxl.drawing.image import Image
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from knowledge_base import references

    font = "Times New Roman"
    thin = Side(style="thin", color="999999")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", start_color="D7E4BC")
    fills = {
        "OK": PatternFill("solid", start_color="C6EFCE"),
        "NG": PatternFill("solid", start_color="FFC7CE"),
    }

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    def grid(sheet, row: int, head: Sequence[str], rows: Sequence[Sequence[Any]]) -> int:
        for c, h in enumerate(head, 1):
            cell = sheet.cell(row=row, column=c, value=h)
            cell.font = Font(name=font, bold=True, size=11)
            cell.fill = head_fill
            cell.border = border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        for r in rows:
            row += 1
            for c, v in enumerate(r, 1):
                cell = sheet.cell(row=row, column=c)
                cell.value = v
                if isinstance(v, str):
                    cell.data_type = "s"  # never let user text become a formula
                cell.font = Font(name=font, size=11)
                cell.border = border
                cell.alignment = Alignment(
                    horizontal="left" if isinstance(v, str) and len(v) > 8 else "center", vertical="center", wrap_text=True)
                if v in fills:
                    cell.fill = fills[v]
        return row + 2

    def heading(sheet, row: int, text: str, size: int = 12) -> int:
        cell = sheet.cell(row=row, column=1, value=text)
        cell.font = Font(name=font, bold=True, size=size)
        return row + 1

    row = heading(ws, 1, rep.title, 15) + 1
    if rep.checks:
        row = heading(ws, row, "Checks")
        row = grid(ws, row, ["Check", "Result", "Required", "Status", "How it was obtained"],
                   [[c["label"], c["value"], c["required"], c["status"], c["detail"]] for c in rep.checks])
    if rep.basis:
        row = heading(ws, row, "Code basis")
        row = grid(ws, row, ["Item", "Requirement", "Source", "Type"], [[b["item"], b["requirement"], b["source"], b["kind"]] for b in rep.basis])
        ws.cell(row=row - 1, column=1, value=BASIS_NOTE).font = Font(name=font, italic=True, size=10)
        row += 1
    if rep.values:
        row = heading(ws, row, "Key results")
        row = grid(ws, row, ["Item", "Value", "Remark"], [[v["label"], v["value"], v["detail"]] for v in rep.values])
    if rep.warnings:
        row = heading(ws, row, "Warnings")
        row = grid(ws, row, ["Warning"], [[w] for w in rep.warnings])
    if rep.inputs:
        row = heading(ws, row, "Input")
        row = grid(ws, row, ["Item", "Value"], [[v["label"], v["value"]] for v in rep.inputs])
    for col, width in zip("ABCDE", (46, 34, 34, 12, 60)):
        ws.column_dimensions[col].width = width

    if rep.figures:
        fs = wb.create_sheet("Figures")
        r = 1
        for f in rep.figures:
            r = heading(fs, r, f["title"])
            img = Image(io.BytesIO(f["png"]))
            w, h = _png_size(f["png"])
            k = min(1.0, 900.0 / w)
            img.width, img.height = int(w * k), int(h * k)
            fs.add_image(img, f"A{r}")
            r += int(h * k / 20) + 3

    if rep.tables:
        ts = wb.create_sheet("Calculation")
        r = 1
        widest = 1
        for t in rep.tables:
            r = heading(ts, r, t["title"])
            if t["note"]:
                ts.cell(row=r, column=1, value=t["note"]).font = Font(name=font, italic=True, size=10)
                r += 1
            r = grid(ts, r, t["columns"], t["rows"])
            widest = max(widest, len(t["columns"]))
        for c in range(1, widest + 1):
            ts.column_dimensions[get_column_letter(c)].width = 24 if c == 1 else 15

    rs = wb.create_sheet("Method and References")
    r = heading(rs, 1, "Method and assumptions")
    r = grid(rs, r, ["Note"], [[n] for n in rep.notes])
    r = heading(rs, r, "References")
    grid(rs, r, ["Topic", "Method", "Source"],
         [[k["title"], "; ".join(k.get("formulas", [])) or k.get("summary", ""), "; ".join(k["sources"])] for k in references(rep.refs)])
    rs.column_dimensions["A"].width = 60
    rs.column_dimensions["B"].width = 80
    rs.column_dimensions["C"].width = 60

    for sheet in wb.worksheets:
        sheet.sheet_view.showGridLines = False
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out
