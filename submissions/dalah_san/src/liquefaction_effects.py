"""
What liquefaction does to the site: settlement, lateral spreading and surface damage indexes.

It takes the same borings, water levels, PGA and magnitude as the triggering analysis and calls the
same FS functions (liquefaction.py), so both show the same factors of safety.  Inputs in user units, SI inside.

Settlement        Ishihara & Yoshimine (1992) as fitted by Idriss & Boulanger (2008); Zhang et al. (2002) for CPT;
                  Cetin et al. (2009) for SPT.  Read from UDOT UT-16.16, equations 67-89.
Lateral spreading Zhang et al. (2004); Youd et al. (2002); Kramer & Baska (2006); Hamada et al. (1986) as a rough check.
                  Read from WSDOT WA-RD 668.1 chapter 6, UDOT UT-21.20 and the Caltrans Geotechnical Manual (2026).
Damage indexes    LPI (Iwasaki) and LSN (van Ballegooy et al., 2014)
"""
import math
from typing import Any, Dict, List, Optional, Sequence, Tuple

import geo_common as gc
from geo_common import InputError, Reader, Report
from liquefaction import (
    NCEER2001, IdrissBoulanger2014, calculate_cpt_liquefaction_bi2014, calculate_cpt_liquefaction_youd2001,
    zhang_volumetric_strain,
)

FT = 0.3048
TSF = 95.7605
PCF = 0.157087
CLAYS = ("CL", "CH", "MH", "OL", "OH", "PT")
MAX_FIGURES = 3  # borings drawn in full

# ASCE 7-22 Table 12.13-2 (mm in metric, mm of the inch value in US units) and Table 12.13-3 (settlement
# difference / distance) for Risk Category I-II, III, IV
SPREAD_LIMIT = {"metric": {"II": 455.0, "III": 305.0, "IV": 100.0}, "imperial": {"II": 457.2, "III": 304.8, "IV": 101.6}}
TILT_LIMIT = {
    "single_wall": ("Single story, concrete or masonry walls", {"II": 0.0075, "III": 0.005, "IV": 0.002}),
    "single": ("Other single story", {"II": 0.015, "III": 0.010, "IV": 0.002}),
    "multi_wall": ("Multistory, concrete or masonry walls", {"II": 0.005, "III": 0.003, "IV": 0.002}),
    "multi": ("Other multistory", {"II": 0.010, "III": 0.006, "IV": 0.002}),
}

# Largest cyclic shear strain (%) of Zhang et al. (2004): Dr (%) -> (coefficient, exponent, FS where the cap starts, cap)
GAMMA_CURVES = {90: (3.26, -1.80, 0.70, 6.2), 80: (3.22, -2.08, 0.56, 10.0), 70: (3.20, -2.89, 0.59, 14.5),
                60: (3.58, -4.42, 0.66, 22.7), 50: (4.22, -6.39, 0.72, 34.1), 40: (3.31, -7.97, 1.00, 51.2)}


# ---------------------------------------------------------------------------
# Strains of one layer
# ---------------------------------------------------------------------------
def density_spt(n1cs: float) -> float:
    """Relative density (0-1), Idriss & Boulanger (2008)."""
    return math.sqrt(max(n1cs, 0.0) / 46.0)


def density_cpt(qc1ncs: float) -> float:
    """Relative density (0-1), Boulanger & Idriss (2014)."""
    return max(0.478 * max(qc1ncs, 21.0) ** 0.264 - 1.063, 0.0)


def gamma_yoshimine(fs: float, dr: float) -> float:
    """Largest shear strain (decimal), UT-16.16 equations 81-85."""
    if fs >= 2.0:
        return 0.0
    limit = max(1.859 * (1.1 - dr) ** 3, 0.0)
    d = max(dr, 0.392)  # the curve is not defined for looser sand
    f_alpha = 0.032 + 4.7 * d - 6.0 * d * d
    if fs <= f_alpha:
        return limit
    return min(limit, 0.035 * (2.0 - fs) * (1.0 - f_alpha) / (fs - f_alpha))


def strain_yoshimine(fs: float, dr: float) -> float:
    """Volumetric strain (decimal), UT-16.16 equation 80 written with Dr: 0.369·sqrt(N) = 2.5·Dr."""
    return 1.5 * math.exp(-2.5 * dr) * min(0.08, gamma_yoshimine(fs, dr))


def strain_cetin(csr: float, n1cs: float, stress: float, mw: float) -> float:
    """Volumetric strain (decimal), Cetin et al. (2009), UT-16.16 equations 67-75."""
    n = min(max(n1cs, 5.0), 40.0)
    dr = 100.0 * math.sqrt(n / 60.0)
    k_md = 0.361 * math.log(dr) - 0.579
    k_mw = 87.1 / mw ** 2.217
    k_sigma = (stress / 101.325) ** (min(max(1.0 - 0.005 * dr, 0.6), 0.8) - 1.0) if stress > 101.325 else 1.0
    x = min(max(csr / (k_md * k_mw * k_sigma), 0.05), 0.60)
    inside = (780.416 * math.log(x) - n + 2442.465) / (636.613 * n + 306.732)
    return max(1.879 * math.log(inside) + 5.583, 0.0) / 100.0 if inside > 0 else 0.0


def gamma_zhang(fs: float, dr: float) -> float:
    """Largest cyclic shear strain (decimal), Zhang et al. (2004); Dr as a decimal, values between the curves interpolated."""
    if fs >= 2.0:
        return 0.0

    def curve(d: int) -> float:
        a, b, start, cap = GAMMA_CURVES[d]
        if fs >= start:
            return a * fs ** b
        return min(250.0 * (1.0 - fs) + 3.5, cap) if d == 40 else cap

    d = min(max(100.0 * dr, 40.0), 100.0)
    if d >= 90:  # no strain at 100%
        return curve(90) * (100.0 - d) / 10.0 / 100.0
    low = int(d // 10) * 10
    return (curve(low) + (curve(low + 10) - curve(low)) * (d - low) / 10.0) / 100.0


# ---------------------------------------------------------------------------
# Lateral spreading at the ground surface (m)
# ---------------------------------------------------------------------------
def spread_zhang(ldi: float, slope: float, l_over_h: Optional[float]) -> float:
    """S in %, UT-21.20 equations 54 and 55. With a free face the slope is not added."""
    return 6.0 * l_over_h ** -0.8 * ldi if l_over_h else (slope + 0.2) * ldi


def _r_star(mw: float, r: float) -> float:
    return r + 10 ** (0.89 * mw - 5.64)


def spread_youd(mw: float, r: float, t15: float, f15: float, d50: float, slope: float = 0.0, w: float = 0.0) -> float:
    if t15 <= 0:
        return 0.0
    ground = -16.713 + 0.592 * math.log10(w) if w else -16.213 + 0.338 * math.log10(slope)
    return 10 ** (ground + 1.532 * mw - 1.406 * math.log10(_r_star(mw, r)) - 0.012 * r + 0.540 * math.log10(t15)
                  + 3.413 * math.log10(100.0 - f15) - 0.795 * math.log10(d50 + 0.1))


def spread_kramer(mw: float, r: float, parts: Sequence[Tuple[float, float, float]], slope: float = 0.0, w: float = 0.0) -> float:
    """parts: (thickness, middle depth, (N1)60cs) of the layers with FS <= 1. Kramer & Baska (2006), WA-RD 668.1 equations 6.3-6.4."""
    if not parts:
        return 0.0
    if w:
        t = max(5.474 * sum(h * math.exp(-0.08 * n - 0.10 * z) for h, z, n in parts), 0.001)
        top, bottom = -7.518 + 0.086 * t + 1.007 * math.log10(w), 1.0 + 0.0135 * (0.086 / t) ** 2
    else:
        t = max(2.586 * sum(h * math.exp(-0.05 * n - 0.04 * z) for h, z, n in parts), 0.001)
        top, bottom = -7.207 + 0.067 * t + 0.544 * slope, 1.0 + 0.0223 * (0.067 / t) ** 2
    root = (top + 1.231 * mw - 1.151 * math.log10(_r_star(mw, r)) - 0.01 * r) / bottom
    return max(root, 0.0) ** 2


def spread_hamada(thickness: float, slope: float) -> float:
    return 0.75 * math.sqrt(thickness) * slope ** (1.0 / 3.0)


# ---------------------------------------------------------------------------
# One boring or sounding
# ---------------------------------------------------------------------------
class Layer:
    """A slice of the ground: counted from top to bottom, tested at one depth."""

    def __init__(self, top: float, bottom: float, kind: str = "sand"):
        self.top, self.bottom, self.kind = top, bottom, kind  # kind: sand, dry, clay, skipped
        self.fs: Dict[str, float] = {}
        self.dr: Dict[str, float] = {}
        self.strain: Dict[str, float] = {}
        self.gamma: Dict[str, float] = {}
        self.n1 = self.n1cs = self.fc = 0.0

    @property
    def t(self) -> float:
        return max(self.bottom - self.top, 0.0)

    @property
    def mid(self) -> float:
        return 0.5 * (self.top + self.bottom)


class Hole:
    def __init__(self, name: str, water: float, triggers: Dict[str, str], settle: Dict[str, str]):
        self.name, self.water = name, water
        self.triggers = triggers  # key -> name
        self.settle = settle      # key -> name of the settlement method
        self.layers: List[Layer] = []
        self.spread: Dict[str, float] = {}  # name of the method -> m
        self.rough: Optional[float] = None

    def sand(self) -> List[Layer]:
        return [x for x in self.layers if x.kind == "sand" and x.t > 0]

    def settlement(self, key: str) -> float:
        """m. Keys ending in '*' use the depth weighting and calibration of Cetin et al. (2009), UT-16.16 equations 87-89."""
        if not key.endswith("*"):
            return sum(x.strain[key] * x.t for x in self.sand())
        rows = [(x.strain[key], x.t, max(1.0 - x.mid / 18.0, 0.0)) for x in self.sand() if x.mid < 18.0]
        weight = sum(t * d for _, t, d in rows)
        if weight <= 0:
            return 0.0
        factor = 1.15 if key.startswith("cetin") else 0.9
        return factor * sum(e * t * d for e, t, d in rows) / weight * sum(t for _, t, _ in rows)

    def ldi(self, trigger: str, kind: str = "zhang", limit: Optional[float] = None) -> float:
        end = limit or 1e9
        return sum(x.gamma[f"{kind}-{trigger}"] * max(min(x.bottom, end) - x.top, 0.0) for x in self.sand())

    def liquefied(self, trigger: str, depth: float = 1e9) -> List[Layer]:
        return [x for x in self.sand() if x.fs[trigger] <= 1.0 and x.top < depth]

    def lpi(self, trigger: str) -> float:
        total = 0.0
        for x in self.sand():
            a, b = x.top, min(x.bottom, 20.0)
            if x.fs[trigger] < 1.0 and b > a:
                total += (1.0 - x.fs[trigger]) * (10.0 * (b - a) - 0.25 * (b * b - a * a))
        return total

    def lsn(self, key: str) -> float:
        return 1000.0 * sum(x.strain[key] * math.log(x.bottom / max(x.top, 0.1)) for x in self.sand() if x.bottom > 0.1)

    def crust(self, trigger: str) -> Optional[float]:
        found = self.liquefied(trigger)
        return found[0].top if found else None


def _number(v: Any, what: str) -> float:
    try:
        x = float(v)
    except (TypeError, ValueError):
        raise InputError(f"{what} is missing or is not a number.")
    if not math.isfinite(x):
        raise InputError(f"{what} is missing or is not a number.")
    return x


SPT_TRIGGERS = {"IB2014": "Boulanger & Idriss (2014)", "NCEER2001": "Youd et al. (2001)"}
CPT_TRIGGERS = {"IB2014": "Boulanger & Idriss (2014)", "Youd2001": "Robertson & Wride (1998)"}
SHORT = {"IB2014": "B&I FS", "NCEER2001": "NCEER FS", "Youd2001": "R&W FS"}


def spt_hole(bh: Dict[str, Any], pga: float, mw: float, us: bool, energy: float) -> Hole:
    name = str(bh.get("name") or bh.get("id") or "Boring")
    k, g = (FT, PCF) if us else (1.0, 1.0)
    water = _number(bh.get("gwt_design"), f"{name}: design water level") * k
    drill = _number(bh.get("gwt_drill", bh.get("gwt_design")), f"{name}: drilling water level") * k
    settle = {f"iy-{t}": f"Ishihara & Yoshimine, {SHORT[t]}" for t in SPT_TRIGGERS}
    settle |= {f"iy-{t}*": f"Ishihara & Yoshimine with depth factor, {SHORT[t]}" for t in SPT_TRIGGERS}
    settle["cetin*"] = "Cetin et al. (2009)"
    hole = Hole(name, water, SPT_TRIGGERS, settle)
    rows = []
    for r in bh.get("layers") or []:
        rows.append(dict(depth=_number(r.get("depth"), f"{name}: depth") * k, top=r.get("top"), n=_number(r.get("spt_n"), f"{name}: N"),
                         fc=_number(r.get("fc"), f"{name}: fines content"), gamma=_number(r.get("gamma"), f"{name}: unit weight") * g,
                         use=True, soil=str(r.get("soil_class") or "").strip().upper()))
    for r in bh.get("skipped") or []:  # layers with Analyze = N
        rows.append(dict(depth=_number(r.get("depth"), f"{name}: depth") * k, top=r.get("top"), use=False, soil="", fc=0.0))
    rows.sort(key=lambda r: r["depth"])
    models = {"IB2014": IdrissBoulanger2014(Mw=mw, PGA=pga, CE=energy), "NCEER2001": NCEER2001(Mw=mw, PGA=pga, CE=energy)}
    last = total = weighed = 0.0
    for i, r in enumerate(rows):
        z = r["depth"]
        if z <= last:
            raise InputError(f"{name}: depths must increase from one layer to the next.")
        # Same stresses as the triggering analysis, which does not see the layers marked N
        if r["use"]:
            total += (z - weighed) * r["gamma"]
            weighed = z
        follow = rows[i + 1]["top"] if i + 1 < len(rows) else None
        # A gap between two samples is shared by both
        bottom = 0.5 * (z + max(z, _number(follow, f"{name}: depth") * k)) if follow is not None else z
        layer = Layer(last, bottom)
        hole.layers.append(layer)
        layer.fc = r["fc"]
        if not r["use"]:
            layer.kind = "skipped"
        elif r["soil"].split("-")[0] in CLAYS and r["soil"] != "CL-ML":
            layer.kind = "clay"
        elif z <= water:
            layer.kind = "dry"
        if layer.kind == "dry":
            layer.bottom = min(bottom, water)
        last = layer.bottom
        if layer.kind != "sand":
            continue
        layer.top = max(layer.top, water)
        effective = max(total - 9.81 * (z - water), 0.1)
        for t, model in models.items():
            res = model.analyze_layer(depth=z, N_measured=r["n"], sigma_v_total=total, sigma_v_eff=effective, FC=r["fc"], gwt_drill=drill)
            if res.get("Error"):
                raise InputError(f"{name}: the layer at {gc.show_text(z, 'length', 'imperial' if us else 'metric')} could not be calculated ({res['Error']}).")
            cs, dr = res["N1_60cs"], min(density_spt(res["N1_60cs"]), 1.0)
            layer.fs[t], layer.dr[t] = float(res["FS"]), dr
            layer.strain[f"iy-{t}"] = layer.strain[f"iy-{t}*"] = strain_yoshimine(layer.fs[t], dr)
            layer.gamma[f"iy-{t}"] = gamma_yoshimine(layer.fs[t], dr)
            layer.gamma[f"zhang-{t}"] = gamma_zhang(layer.fs[t], 0.14 * math.sqrt(min(max(cs, 0.0), 42.0)))
            if t == "NCEER2001":
                layer.n1, layer.n1cs = res["N1_60"], cs
                layer.strain["cetin*"] = strain_cetin(res["CSR"], cs, effective, mw)
    return hole


def cpt_hole(bh: Dict[str, Any], pga: float, mw: float, us: bool) -> Hole:
    import pandas as pd

    name = str(bh.get("name") or bh.get("id") or "Sounding")
    k = FT if us else 1.0
    water = _number(bh.get("gwt_design"), f"{name}: design water level") * k
    drill = _number(bh.get("gwt_drill", bh.get("gwt_design")), f"{name}: drilling water level") * k
    params = bh.get("cpt_params") or {}
    rows = bh.get("cpt_data") or bh.get("layers") or []
    df = pd.DataFrame([{c: r.get(c) for c in ("depth", "qc", "fs", "u2")} for r in rows]).apply(pd.to_numeric, errors="coerce")
    df["u2"] = df["u2"].fillna(0.0) * k * 9.81  # head of water to kPa
    df = df.dropna()
    if df.empty:
        raise InputError(f"{name}: no CPT readings.")
    df["depth"] *= k
    scale = TSF if us else (1000.0 if 0 < df["qc"].median() < 200 else 1.0)  # metric files hold MPa or kPa
    df[["qc", "fs"]] *= scale
    settle = {f"zhang-{t}": f"Zhang et al. (2002), {SHORT[t]}" for t in CPT_TRIGGERS}
    settle |= {f"iy-{t}": f"Ishihara & Yoshimine, {SHORT[t]}" for t in CPT_TRIGGERS}
    settle |= {f"iy-{t}*": f"Ishihara & Yoshimine with depth factor, {SHORT[t]}" for t in CPT_TRIGGERS}
    hole = Hole(name, water, CPT_TRIGGERS, settle)
    an = params.get("net_area_ratio")
    an = 0.8 if an in (None, "") else _number(an, f"{name}: net area ratio")
    runs = {"IB2014": calculate_cpt_liquefaction_bi2014, "Youd2001": calculate_cpt_liquefaction_youd2001}
    out = {t: f(df, mw, pga, drill / FT, water / FT, an)[0].to_dict("records") for t, f in runs.items()}
    last = 0.0
    for a, b in zip(out["IB2014"], out["Youd2001"]):
        layer = Layer(last, a["depth"])
        last = a["depth"]
        hole.layers.append(layer)
        if last <= water:
            layer.kind = "dry"
        elif a["Screened_Out"] or b["Screened_Out"]:
            layer.kind = "clay"
        if layer.kind != "sand":
            continue
        layer.top = max(layer.top, water)
        layer.fc = a["Fc_eq"]
        # Blow count from the cone: Jefferies & Davies (1993), UT-21.20 equation 51
        layer.n1 = a["qc1N"] / (8.5 * (1.0 - a["Ic"] / 4.6))
        layer.n1cs = NCEER2001(Mw=mw, PGA=pga).solve_N1_60cs(layer.n1, 100.0, layer.fc)
        for t, r in (("IB2014", a), ("Youd2001", b)):
            q = float(r["qc1Ncs"])
            dr = min(density_cpt(q), 1.0)
            layer.fs[t], layer.dr[t] = float(r["FS"]), dr
            layer.strain[f"zhang-{t}"] = zhang_volumetric_strain(layer.fs[t], q) / 100.0
            layer.strain[f"iy-{t}"] = layer.strain[f"iy-{t}*"] = strain_yoshimine(layer.fs[t], dr)
            layer.gamma[f"iy-{t}"] = gamma_yoshimine(layer.fs[t], dr)
            layer.gamma[f"zhang-{t}"] = gamma_zhang(layer.fs[t], (-85.0 + 76.0 * math.log10(min(max(q, 1.0), 200.0))) / 100.0)
    return hole


# ---------------------------------------------------------------------------
# Site
# ---------------------------------------------------------------------------
class Site:
    def __init__(self, r: Reader, mw: float):
        self.mw = mw
        self.shape = r.choice("shape", "Ground shape", ["level", "slope", "free"], "level")
        self.slope = r.num("slope", "Ground slope S", "coef", 0.0, lo=0.0, hi=30.0) if self.shape != "level" else 0.0
        if self.shape == "slope" and self.slope <= 0:
            raise InputError("Enter the ground slope S in %, or choose level ground.")
        self.face = r.num("face_height", "Height of the free face H", "length", lo=0.1, hi=100.0) if self.shape == "free" else None
        self.distance = r.num("face_distance", "Distance from the toe of the free face L", "length", lo=0.1, hi=5000.0) if self.shape == "free" else None
        self.fault = r.opt("fault_distance", "Distance to the fault R", "distance", lo=0.0, hi=500.0) if self.shape != "level" else None
        self.d50 = r.num("d50", "Mean grain size D50", "coef", 0.2, lo=0.005, hi=20.0) if self.shape != "level" else 0.2
        self.depth = r.opt("ldi_depth", "Depth counted for lateral spreading", "length", lo=0.5, hi=100.0) if self.shape != "level" else None

    def spread(self, hole: Hole, distance: Optional[float] = None, slope: Optional[float] = None) -> Dict[str, float]:
        """Displacement (m) by each method; distance and slope can be changed for the chart."""
        if self.shape == "level":
            return {}
        L = distance or self.distance
        s = self.slope if slope is None else slope
        w = 100.0 * self.face / L if self.face else 0.0
        cases = ([dict(w=w)] if w else []) + ([dict(slope=s)] if s >= 0.1 or not w else [])
        out = {}
        for t in hole.triggers:
            tag = SHORT[t]
            out[f"Zhang et al. (2004), {tag}"] = spread_zhang(hole.ldi(t, limit=self.depth), s, L / self.face if self.face else None)
            if self.fault is None:
                continue
            wet = hole.liquefied(t, 20.0)
            loose = [(x, min(x.bottom, 20.0) - x.top) for x in wet if x.n1 <= 15.0]
            t15 = sum(h for _, h in loose)
            f15 = sum(x.fc * h for x, h in loose) / t15 if t15 else 0.0
            out[f"Youd et al. (2002), {tag}"] = max(spread_youd(self.mw, max(self.fault, 0.5), t15, min(f15, 99.0), self.d50, **c) for c in cases)
            parts = []
            for x in wet:
                n = max(1, math.ceil(x.t))  # sublayers of 1 m at most
                parts += [(x.t / n, x.top + (i + 0.5) * x.t / n, x.n1cs) for i in range(n)]
            out[f"Kramer & Baska (2006), {tag}"] = max(spread_kramer(self.mw, self.fault, parts, **c) for c in cases)
        order = ["Zhang", "Youd", "Kramer"]
        return dict(sorted(out.items(), key=lambda x: order.index(x[0].split()[0])))

    def t15(self, hole: Hole, trigger: str) -> Tuple[float, float, Optional[float]]:
        loose = [x for x in hole.liquefied(trigger, 20.0) if x.n1 <= 15.0]
        t = sum(min(x.bottom, 20.0) - x.top for x in loose)
        return t, (sum(x.fc * (min(x.bottom, 20.0) - x.top) for x in loose) / t if t else 0.0), (loose[0].top if loose else None)


def lpi_class(v: float) -> str:
    return "none" if v <= 0 else "low" if v <= 5 else "high" if v <= 15 else "very high"


def lsn_class(v: float) -> str:
    return "little to none" if v < 10 else "minor" if v < 20 else "moderate to severe" if v < 40 else "major"


def analyse(data: Dict[str, Any]) -> Report:
    r = Reader(data)
    us = gc.is_imperial(r.units)
    rep = Report("liquefaction-effects", "Liquefaction Settlement and Lateral Spreading", r.units)
    pga = r.num("pga", "PGA", "coef", lo=0.01, hi=3.0)
    mw = r.num("mw", "Magnitude Mw", "coef", lo=4.0, hi=9.5)
    kind = str(data.get("test_type") or "SPT").upper()
    site = Site(r, mw)
    risk = r.choice("risk", "Risk Category", ["II", "III", "IV"], "II")
    building = r.choice("stories", "Structure", ["single", "multi"], "multi") + ("_wall" if r.choice("walls", "Concrete or masonry walls", ["no", "yes"], "no") == "yes" else "")
    span = r.num("span", "Distance between footings", "length", 9.144, lo=0.5, hi=200.0)
    use = r.choice("use", "Value used in the checks", ["largest", "average"], "largest")
    allowed = r.opt("allowed", "Allowed total settlement", "settlement", lo=0.0, hi=5000.0)
    boreholes = [b for b in (data.get("boreholes") or []) if isinstance(b, dict)]
    if not boreholes:
        raise InputError("Enter at least one boring or CPT sounding in the Drilling Data table.")
    if len(boreholes) > 40:
        raise InputError("Use 40 borings or fewer at a time.")
    energy = r.num("ce", "Energy ratio", "coef", 0.60, lo=0.3, hi=1.2)
    holes = [spt_hole(b, pga, mw, us, energy) if kind != "CPT" else cpt_hole(b, pga, mw, us) for b in boreholes]
    if not any(h.layers for h in holes):
        raise InputError("The Drilling Data table is empty.")
    pick = max if use == "largest" else (lambda v: sum(v) / len(v))
    for h in holes:
        h.spread = site.spread(h)
        wet = [x for t in h.triggers for x in h.liquefied(t)]
        if site.slope > 0 and wet:
            h.rough = spread_hamada(max(sum(x.t for x in h.liquefied(t)) for t in h.triggers), site.slope)
    total = {id(h): pick([h.settlement(k) for k in h.settle]) for h in holes}
    moved = {id(h): pick(list(h.spread.values())) if h.spread else 0.0 for h in holes}
    worst = max(holes, key=lambda h: total[id(h)])
    far = max(holes, key=lambda h: moved[id(h)])
    one = len(holes) == 1
    limit = SPREAD_LIMIT[rep.units][risk]

    # Checks
    share = 2.0 / 3.0 if one else 0.5
    apart = 0.0 if one else max(total.values()) - min(total.values())
    uneven = max(share * total[id(worst)], apart)
    tilt_name, tilt = TILT_LIMIT[building][0], TILT_LIMIT[building][1][risk]
    of = {"largest": "largest of the methods", "average": "average of the methods"}[use]
    length = lambda v: gc.show_text(v, "length", rep.units)
    rep.check("Differential settlement", 1000 * uneven, 1000 * tilt * span, "settlement", "<=",
              (f"{'2/3' if one else 'One half'} of the total settlement" if share * total[id(worst)] >= apart else "Difference between two borings")
              + f", over {length(span)}; limit {tilt:g} × distance")
    if site.shape == "level":
        rep.check("Lateral spreading", None, None, detail="Level ground without a free face")
    else:
        rep.check("Lateral spreading, shallow foundations", 1000 * moved[id(far)], limit, "settlement", "<=", f"{far.name}, {of}")
    if allowed is not None:
        rep.check("Total settlement", 1000 * total[id(worst)], allowed, "settlement", "<=", f"{worst.name}, {of}; your own limit")
    category = "I or II" if risk == "II" else risk
    rep.rule("Lateral spreading", f"≤ {gc.show_text(limit, 'settlement', rep.units)} for shallow foundations, Risk Category {category}; above it, deep foundations", "ASCE 7-22 §12.13.9, Table 12.13-2", True)
    rep.rule("Differential settlement", f"≤ {tilt:g} × distance: {tilt_name[0].lower() + tilt_name[1:]}, Risk Category {category}", "ASCE 7-22 §12.13.9, Table 12.13-3", True)
    rep.rule("Share of settlement that is uneven", "2/3 of the total with one boring, 1/2 with more", "Los Angeles P/BC 2020-151", False)
    rep.rule("Report contents", "Total and differential settlement, lateral movement and loss of strength from liquefaction (Seismic Design Category D to F)", "IBC 2024 §1803.5.12", True)

    # Warnings
    if building != "single_wall":
        rep.warnings.append(f"The differential settlement limit {tilt:g} for this structure was not read from the code text itself. Check it in ASCE 7-22 Table 12.13-3.")
    if site.shape != "level":
        _range_warnings(rep, site, holes)
    clays = sum(1 for h in holes for x in h.layers if x.kind == "clay")
    if clays and kind != "CPT":
        rep.warnings.append(f"{clays} layer(s) with a clay or organic soil class (CL, CH, MH, OL, OH, PT) are not counted. The triggering table can still list them. Check them for cyclic softening.")
    if not any(h.liquefied(t) for h in holes for t in h.triggers):
        rep.warnings.append("No layer has FS ≤ 1. The small settlement shown comes from layers with FS between 1 and 2.")
    elif site.shape == "level":
        rep.warnings.append("Lateral spreading was not calculated: the ground was entered as level. Choose a slope or a free face if there is a river, channel, basin or cut nearby.")
    ends = [h.name for h in holes if h.sand() and any(x.fs[t] <= 1.0 for t in h.triggers for x in h.layers[-1:] if x.kind == "sand")]
    if ends:
        rep.warnings.append(f"{', '.join(ends)} end(s) in soil that liquefies. The real settlement can be larger.")
    if site.slope > 6:
        rep.warnings.append("The slope is steeper than 6%: these methods do not apply. Check flow failure on the Slope Stability page with the strength of liquefied soil.")

    # Key results
    mm = lambda v: 1000.0 * v
    low, high = min(worst.settlement(k) for k in worst.settle), max(worst.settlement(k) for k in worst.settle)
    rep.value("Settlement used", mm(total[id(worst)]), "settlement", f"{worst.name}, {of}")
    rep.value("Range of the methods", f"{gc.show(mm(low), 'settlement', rep.units)} to {gc.show_text(mm(high), 'settlement', rep.units)}", "text", f"Settlement at {worst.name}")
    if site.shape != "level":
        v = list(far.spread.values())
        rep.value("Lateral movement used", mm(moved[id(far)]), "settlement", f"{far.name}, {of}")
        rep.value("Range of the methods", f"{gc.show(mm(min(v)), 'settlement', rep.units)} to {gc.show_text(mm(max(v)), 'settlement', rep.units)}", "text", f"Lateral movement at {far.name}")
        if far.rough:
            rep.value("Rough estimate, Hamada et al. (1986)", mm(far.rough), "settlement", "Real movement is about 1/2 to 2 times this. Not used in the checks")
        rep.value("LDI by Idriss & Boulanger (2008)", mm(max(far.ldi(t, "iy", site.depth) for t in far.triggers)), "settlement", "Sum of the largest shear strains, to compare with the movement above")
    lsn_key = {t: (f"zhang-{t}" if kind == "CPT" else f"iy-{t}") for t in worst.triggers}
    bad = max(((h, t) for h in holes for t in h.triggers), key=lambda a: a[0].lpi(a[1]))
    rep.value("LPI", bad[0].lpi(bad[1]), "factor", f"{bad[0].name}: {lpi_class(bad[0].lpi(bad[1]))} liquefaction risk")
    bad = max(((h, t) for h in holes for t in h.triggers), key=lambda a: a[0].lsn(lsn_key[a[1]]))
    rep.value("LSN", bad[0].lsn(lsn_key[bad[1]]), "factor", f"{bad[0].name}: {lsn_class(bad[0].lsn(lsn_key[bad[1]]))} damage at the surface")

    # Inputs and tables
    rep.input("Test type", kind, "text")
    rep.input("PGA (g)", pga, "coef")
    rep.input("Magnitude Mw", mw, "factor")
    rep.input("Ground shape", {"level": "Level", "slope": "Sloping ground", "free": "Free face"}[site.shape], "text")
    if site.shape != "level":
        rep.input("Ground slope S (%)", site.slope, "factor")
        if site.face:
            rep.input("Height of the free face H", site.face, "length")
            rep.input("Distance from the toe L", site.distance, "length")
            rep.input("Free-face ratio W = 100·H/L (%)", 100 * site.face / site.distance, "factor")
        rep.input("Distance to the fault R", site.fault if site.fault is not None else "not given", "distance" if site.fault is not None else "text")
        rep.input("Mean grain size D50 (mm)", site.d50, "coef")
    rep.input("Risk Category", category, "text")
    rep.input("Structure", tilt_name, "text")
    rep.input("Distance between footings", span, "length")

    rep.table("Settlement by method", [("Method", "text")] + [(h.name, "settlement") for h in holes],
              [[worst.settle[k]] + [mm(h.settlement(k)) for h in holes] for k in worst.settle])
    if site.shape != "level":
        names = list(far.spread)
        rep.table("Lateral movement by method", [("Method", "text")] + [(h.name, "settlement") for h in holes],
                  [[n] + [mm(h.spread[n]) for h in holes] for n in names], "Movement of the ground surface at the point of interest, without a building or piles.")
        rep.table("Input of the lateral spreading methods",
                  [("Boring", "text"), ("FS by", "text"), ("LDI", "settlement"), ("T15", "length"), ("F15 (%)", "factor"), ("Top of T15", "length")],
                  [[h.name, h.triggers[t], mm(h.ldi(t, limit=site.depth)), *(lambda a: (a[0], a[1], a[2] if a[2] is not None else "-"))(site.t15(h, t))] for h in holes for t in h.triggers],
                  "LDI is the sum of the largest shear strains (Zhang et al.). T15 is the thickness that liquefies with (N1)60 ≤ 15 in the top 20 m, and F15 its fines content.")
    rep.table("Damage indexes", [("Boring", "text"), ("FS by", "text"), ("LPI", "factor"), ("LPI risk", "text"), ("LSN", "factor"), ("LSN surface damage", "text"), ("Depth to first liquefied layer", "length")],
              [[h.name, h.triggers[t], h.lpi(t), lpi_class(h.lpi(t)), h.lsn(lsn_key[t]), lsn_class(h.lsn(lsn_key[t])), c if (c := h.crust(t)) is not None else "-"] for h in holes for t in h.triggers])
    main = {t: (f"zhang-{t}" if kind == "CPT" else f"iy-{t}") for t in worst.triggers}
    for h in holes:
        cols = [("Top", "length"), ("Bottom", "length"), ("Soil", "text"), ("(N1)60", "factor")]
        for t in h.triggers:
            cols += [(f"FS, {SHORT[t][:-3]}", "factor"), (f"εv (%), {SHORT[t][:-3]}", "factor"), (f"γmax (%), {SHORT[t][:-3]}", "factor")]
        cols += [("εv (%), Cetin", "factor")] if kind != "CPT" else []
        words = {"dry": "above water", "clay": "clay, not counted", "skipped": "not analyzed", "sand": "sand or silt"}
        body = []
        for x in h.layers:
            if x.kind != "sand":
                body.append([x.top, x.bottom, words[x.kind]] + ["-"] * (len(cols) - 3))
                continue
            row = [x.top, x.bottom, words["sand"], x.n1]
            for t in h.triggers:
                row += [x.fs[t], 100 * x.strain[main[t]], 100 * x.gamma[f"zhang-{t}"]]
            body.append(row + ([100 * x.strain["cetin*"]] if kind != "CPT" else []))
        rep.table(f"Layers of {h.name}", cols, _thin(body), "Strains by " + ("Zhang et al. (2002, 2004)." if kind == "CPT" else "Ishihara & Yoshimine (εv) and Zhang et al. (γmax)."))

    # Figures
    ranked = sorted(holes, key=lambda h: -total[id(h)])
    for h in ranked[:MAX_FIGURES]:
        _draw_profile(rep, h, main, site)
    if len(holes) > MAX_FIGURES:
        rep.warnings.append(f"Profiles are drawn for the {MAX_FIGURES} borings with the most settlement. The tables hold all of them.")
    _draw_methods(rep, worst, far, site, limit, total[id(worst)], moved[id(far)])
    if site.shape != "level":
        _draw_distance(rep, far, site, limit)

    rep.notes += [
        "Free-field values: level ground surface, no building load. Settlement under a building can be larger because of shear and lost soil (ejecta).",
        "Settlement of dry sand above the water table is not included.",
        "Each blow count stands for its own depth range. A gap between two samples is shared by both.",
        "Layers with FS between 1 and 2 still give a small strain. Nothing is counted at FS ≥ 2.",
        "The factors of safety come from the triggering analysis on this page. (N1)60cs is used for the relative density.",
        "Measured settlements are often between half and twice the calculated value. Lateral movements scatter in the same way.",
    ]
    if kind == "CPT":
        rep.notes.append("For the Youd and the Kramer-Baska methods, the cone resistance was changed to (N1)60 with Jefferies and Davies (1993).")
    rep.refs = ["liq-settlement", "liq-spread-strain", "liq-spread-cases", "liq-index", "liq-limits", "seismic-us"]
    rep.raw = {"settlement": {h.name: {k: h.settlement(k) for k in h.settle} for h in holes}, "spread": {h.name: h.spread for h in holes},
               "used": (total[id(worst)], moved[id(far)]), "uneven": uneven, "holes": holes, "site": site}
    return rep


def _thin(rows: List[List[Any]], most: int = 400) -> List[List[Any]]:
    step = max(1, math.ceil(len(rows) / most))
    return rows[::step]


def _range_warnings(rep: Report, site: Site, holes: List[Hole]) -> None:
    out = []
    if site.face:
        ratio = site.distance / site.face
        if not 4 <= ratio <= 40:
            out.append(f"Zhang et al. (2004) covers L/H from 4 to 40; here it is {ratio:.1f}.")
        w = 100.0 / ratio
        if site.fault is not None and not 1 <= w <= 20:
            out.append(f"Youd et al. (2002) and Kramer & Baska (2006) cover a free-face ratio up to 20% (Youd: from 1%); here it is {w:.1f}%.")
    elif not 0.2 <= site.slope <= 3.5:
        out.append(f"Zhang et al. (2004) covers slopes from 0.2 to 3.5%; here it is {site.slope:g}%.")
    if site.fault is None:
        out.append("The distance to the fault is blank, so the Youd and the Kramer-Baska methods were left out.")
    else:
        if not 6.0 <= site.mw <= 8.0:
            out.append(f"Youd et al. (2002) and Kramer & Baska (2006) cover Mw 6 to 8; here it is {site.mw:g}.")
        got = [site.t15(h, t) for h in holes for t in h.triggers]
        if any(t and not 1.0 <= t <= 15.0 for t, _, _ in got):
            out.append(f"Youd et al. (2002) covers T15 from {gc.show_text(1, 'length', rep.units)} to {gc.show_text(15, 'length', rep.units)}. One of the values is outside.")
        if site.fault < 0.5:
            out.append("Youd et al. (2002): R was taken as 0.5 km (0.3 mi), the smallest distance in the data.")
        if any(v > 6 for h in holes for n, v in h.spread.items() if n.startswith("Youd")):
            out.append(f"Movements above {gc.show_text(6000, 'settlement', rep.units)} are not backed by data. They only say that the movement is large.")
    if site.face and site.depth is None:
        deep = max((x.bottom for h in holes for t in h.triggers for x in h.liquefied(t)), default=0.0)
        if deep > 2 * site.face:
            out.append("Soil deeper than 2H below the ground is counted for Zhang et al. That is on the safe side: soil far below the toe of the free face moves less. Enter a depth to leave it out.")
    rep.warnings += out


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
FIRST, SECOND, THIRD = gc.C_WATER, gc.C_ACTIVE, "#6b5b95"


def _draw_profile(rep: Report, h: Hole, main: Dict[str, str], site: Site) -> None:
    us = rep.units
    u = lambda v: gc.from_si(v, "length", us)
    s = lambda v: gc.from_si(1000 * v, "settlement", us)
    n = 3 if site.shape == "level" else 4
    fig, axes = gc.new_figure(3.3 * n, 6.4, n)
    deep = max(x.bottom for x in h.layers)
    keys = list(zip(h.triggers, (FIRST, SECOND), ("-", (0, (5, 2)))))
    for ax in axes:
        ax.set_ylim(u(deep), 0)
        ax.grid(True, color=gc.GRID, lw=0.7)
        ax.set_axisbelow(True)
        for x in h.layers:
            if x.kind == "clay" and x.t > 0:
                ax.axhspan(u(x.top), u(x.bottom), color=gc.C_CLAY, alpha=0.35, lw=0)
            elif x.kind == "sand" and x.t > 0 and min(x.fs.values()) <= 1.0:
                ax.axhspan(u(x.top), u(x.bottom), color="#fbe3dc", lw=0)
        ax.axhline(u(h.water), color=gc.C_WATER, lw=1, ls=(0, (6, 3)))
    axes[0].set_ylabel(f"Depth ({gc.unit_label('length', us)})")

    line = 1.8 if len(h.layers) < 60 else 0.9  # many CPT readings

    def steps(values):
        xs, ys = [], []
        for x in h.layers:
            v = values(x) if x.kind == "sand" and x.t > 0 else float("nan")
            xs += [v, v]
            ys += [u(x.top), u(x.bottom)]
        return xs, ys

    a = axes[0]
    a.plot(*steps(lambda x: x.n1), color=gc.INK, lw=line)
    a.set_xlim(left=0)
    a.set_xlabel("(N1)60")
    a.set_title("Penetration resistance", fontsize=10, loc="left", fontweight="bold")
    a.text(0.98, u(h.water), "water ", transform=a.get_yaxis_transform(), ha="right", va="bottom", fontsize=8.5, color=gc.C_WATER)
    b = axes[1]
    for t, col, ls in keys:
        b.plot(*steps(lambda x: min(x.fs[t], 2.0)), color=col, lw=line, ls=ls if line > 1 else "-", label=h.triggers[t])
    b.axvline(1.0, color=gc.INK, lw=1)
    b.set_xlim(0, 2.05)
    b.set_xlabel("FS (2 = 2 or more)")
    b.set_title("Factor of safety", fontsize=10, loc="left", fontweight="bold")

    def below(ax, value, shown):
        for t, col, ls in keys:
            ys, xs, run = [u(deep)], [0.0], 0.0
            for x in reversed(h.layers):
                ys.append(u(x.bottom)); xs.append(shown(run))
                if x.kind == "sand" and x.t > 0:
                    run += value(x, t) * x.t
                ys.append(u(x.top)); xs.append(shown(run))
            ys.append(0.0); xs.append(shown(run))
            ax.plot(xs, ys, color=col, lw=2, ls=ls)
        ax.set_xlim(left=0)

    c = axes[2]
    below(c, lambda x, t: x.strain[main[t]], s)
    c.set_xlabel(f"Settlement ({gc.unit_label('settlement', us)})")
    c.set_title("Settlement, summed upward", fontsize=10, loc="left", fontweight="bold")
    if n == 4:
        d = axes[3]
        end = site.depth or 1e9
        below(d, lambda x, t: x.gamma[f"zhang-{t}"] * (max(min(x.bottom, end) - x.top, 0) / x.t), s)
        d.set_xlabel(f"LDI ({gc.unit_label('settlement', us)})")
        d.set_title("Shear strain, summed upward (LDI)", fontsize=10, loc="left", fontweight="bold")
    handles, labels = b.get_legend_handles_labels()
    if line < 1:
        from matplotlib.lines import Line2D
        handles = [Line2D([], [], color=col, lw=2, ls=ls) for _, col, ls in keys]
    fig.tight_layout(rect=(0, 0.05, 1, 1))
    fig.legend(handles, [f"FS by {x}" for x in labels], loc="lower center", ncol=2, frameon=False, fontsize=9)
    rep.figure(f"{h.name}: soil, factor of safety and movement", fig,
               "Red band: FS ≤ 1. " + ("Tan band: clay-like soil, not counted. " if any(x.kind == "clay" and x.t > 0 for x in h.layers) else "")
               + ("Settlement by Zhang et al. (2002)." if main[next(iter(main))].startswith("zhang") else "Settlement by Ishihara & Yoshimine."))


def _bars(ax, names: List[str], values: List[float], used: float, xlabel: str, title: str, limit: Optional[float] = None) -> None:
    y = list(range(len(names)))[::-1]
    ax.barh(y, values, height=0.56, color=FIRST, zorder=2)
    ax.axvline(used, color=SECOND, lw=1.8, ls=(0, (5, 2)), zorder=3, label="Used in the checks")
    top = max([used, *values, 1e-6])
    if limit is not None and limit < 2.5 * top:
        ax.axvline(limit, color=gc.INK, lw=1.6, zorder=3, label="Limit for shallow foundations")
        top = max(top, limit)
    for yy, v in zip(y, values):
        ax.text(v + 0.012 * top, yy, f"{v:,.0f}" if v >= 100 else f"{v:.3g}", va="center", fontsize=8.5, zorder=4, bbox=gc.label_box(alpha=0.9))
    ax.set_yticks(y, names, fontsize=8.5)
    ax.tick_params(axis="y", length=0, colors=gc.INK)
    ax.set_xlim(0, 1.16 * top)
    ax.set_ylim(-0.7, len(names) - 0.3)
    ax.grid(True, axis="x", color=gc.GRID, lw=0.7)
    ax.set_axisbelow(True)
    ax.set_xlabel(xlabel)
    ax.set_title(title, fontsize=10.5, loc="left", fontweight="bold")
    ax.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.4, -0.17), ncol=2)


def _draw_methods(rep: Report, worst: Hole, far: Hole, site: Site, limit: float, settled: float, moved: float) -> None:
    us = rep.units
    s = lambda v: gc.from_si(1000 * v, "settlement", us)
    unit = gc.unit_label("settlement", us)
    two = site.shape != "level"
    fig, ax = gc.new_figure(8.6, 7.4 if two else 3.8)
    fig.clf()
    ax = fig.subplots(2, 1) if two else [fig.subplots()]
    for a in ax:
        gc.style_axes(a)
    _bars(ax[0], [worst.settle[k] for k in worst.settle], [s(worst.settlement(k)) for k in worst.settle], s(settled), f"Settlement ({unit})", f"Settlement at {worst.name}")
    if two:
        _bars(ax[1], list(far.spread), [s(v) for v in far.spread.values()], s(moved), f"Lateral movement ({unit})", f"Lateral movement at {far.name}", gc.from_si(limit, "settlement", us))
    fig.tight_layout()
    rep.figure("Comparison of the methods", fig, "The methods use different test data, so their spread shows how uncertain the estimate is.")


def _draw_distance(rep: Report, h: Hole, site: Site, limit: float) -> None:
    us = rep.units
    u = lambda v: gc.from_si(v, "length", us)
    s = lambda v: gc.from_si(1000 * v, "settlement", us)
    fig, a = gc.new_figure(8.6, 4.8)
    if site.face:
        lo, hi = 4.0 * site.face, max(1.35 * site.distance, 25.0 * site.face)
        at, xs = site.distance, [lo + (hi - lo) * i / 60 for i in range(61)]
        runs = [site.spread(h, distance=x) for x in xs]
        a.set_xlabel(f"Distance from the toe of the free face ({gc.unit_label('length', us)})")
        shown, title = [u(x) for x in xs], "Movement and distance from the free face"
    else:
        hi = max(1.5 * site.slope, 3.5)
        at, xs = site.slope, [0.1 + (hi - 0.1) * i / 60 for i in range(61)]
        runs = [site.spread(h, slope=x) for x in xs]
        a.set_xlabel("Ground slope S (%)")
        shown, title = xs, "Movement and ground slope"
    colors = {"Zhang": FIRST, "Youd": SECOND, "Kramer": THIRD}
    for name in runs[0]:
        a.plot(shown, [s(r[name]) for r in runs], color=colors[name.split()[0]], lw=2, ls="-" if SHORT["IB2014"] in name else (0, (5, 2)), label=name)
    here = u(at) if site.face else at
    a.axvline(here, color=gc.INK, lw=1, ls=(0, (2, 2)))
    a.text(here, 0.98, " this site", transform=a.get_xaxis_transform(), va="top", fontsize=9)
    lim = gc.from_si(limit, "settlement", us)
    a.axhline(lim, color=gc.C_WARN, lw=1.5, label="Limit for shallow foundations")
    a.set_ylim(0, 1.12 * max(lim, max(s(v) for r in runs for v in r.values())))
    a.set_xlim(shown[0], shown[-1])
    a.grid(True, color=gc.GRID, lw=0.7)
    a.set_axisbelow(True)
    a.set_ylabel(f"Lateral movement ({gc.unit_label('settlement', us)})")
    a.set_title(title, fontsize=10.5, loc="left", fontweight="bold")
    a.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.14), ncol=2)
    fig.tight_layout()
    rep.figure(title, fig, f"{h.name}. Solid lines use the FS of Boulanger & Idriss, dashed lines the other triggering method.")
