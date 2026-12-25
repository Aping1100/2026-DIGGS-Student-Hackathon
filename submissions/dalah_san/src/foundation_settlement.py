"""
Settlement of a shallow foundation: immediate settlement (Schmertmann or elastic),
primary consolidation of clay with its time rate, and secondary compression.

analyse(data) -> Report.  All calculations are in kN, m, kPa and years.
References: UFC 3-220-10 (2022, Change 1, 2025) Chapter 5; Steinbrenner (1934) for layered elastic ground.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
from geo_common import GAMMA_W, InputError, Reader, Report

KSF = 47.88025898  # kPa
NU_SAND, NU_CLAY = 0.3, 0.5
T0 = 0.1  # year: Schmertmann's reference time, also "end of construction" here
ELASTIC_DEPTH = 5.0  # x B: deeper soil is not counted in the elastic method (UFC 3-220-10 §5-4.1.1)
STRESS = {"center": "Boussinesq, under the centre", "average": "Boussinesq, average under the footing", "2:1": "2:1 spread"}
IMMEDIATE = {"schmertmann": "Schmertmann", "elastic": "Elastic, layered"}


@dataclass
class Soil:
    code: str
    top: float
    bot: float
    sand: bool
    gamma: float
    n60: Optional[float]
    Es: Optional[float]  # kPa; Eu for clay
    Cc: float = 0.0
    Cr: float = 0.0
    e0: float = 1.0
    ocr: float = 1.0
    cv: Optional[float] = None


@dataclass
class Case:
    B: float
    L: float
    Df: float
    zw: float
    soils: List[Soil]
    life: float
    stress: str
    immediate: str
    drained_bottom: bool
    creep: float  # C_alpha / Cc


# ---------------------------------------------------------------------------
# Stress in the ground
# ---------------------------------------------------------------------------
def corner_factor(a, b, z):
    """Boussinesq vertical stress factor under the corner of an a x b loaded area."""
    r = np.sqrt(a * a + b * b + z * z)
    return (np.arctan2(a * b, z * r) + a * b * z / r * (1 / (a * a + z * z) + 1 / (b * b + z * z))) / (2 * math.pi)


def _points(B: float, L: float, where: str) -> Tuple[np.ndarray, np.ndarray, np.ndarray]:
    """Points of a quarter footing (distance to the two near sides) and their weights."""
    if where == "center":
        return np.array([B / 2]), np.array([L / 2]), np.array([1.0])
    x, w = np.polynomial.legendre.leggauss(8)
    x, w = (x + 1) / 2, w / 2
    X, Y = np.meshgrid(x * B / 2, x * L / 2, indexing="ij")
    return X.ravel(), Y.ravel(), np.outer(w, w).ravel()


def stress_factor(B: float, L: float, z: np.ndarray, method: str) -> np.ndarray:
    """Stress increase / net pressure at depths z below the base."""
    z = np.asarray(z, dtype=float)
    if method == "2:1":
        return B * L / ((B + z) * (L + z))
    out = np.zeros_like(z)
    for x, y, w in zip(*_points(B, L, method)):
        out += w * sum(corner_factor(a, b, z) for a in (x, B - x) for b in (y, L - y))
    return out


def overburden(case_soils: List[Soil], z: np.ndarray, zw: float) -> Tuple[np.ndarray, np.ndarray]:
    """Total and effective vertical stress before the foundation is built."""
    z = np.asarray(z, dtype=float)
    total = np.zeros_like(z)
    for i, s in enumerate(case_soils):
        bot = math.inf if i == len(case_soils) - 1 else s.bot
        total += s.gamma * np.clip(np.minimum(z, bot) - s.top, 0, None)
    return total, total - GAMMA_W * np.clip(z - zw, 0, None)


# ---------------------------------------------------------------------------
# Immediate settlement
# ---------------------------------------------------------------------------
def shape_ratio(B: float, L: float) -> float:
    """0 for a square footing (axisymmetric), 1 for L/B of 10 or more (plane strain)."""
    return min(1.0, max(0.0, (L / B - 1) / 9))


def modulus_from_n(code: str, n60: float, B: float, L: float) -> float:
    """Es (kPa) of sand from SPT N60: UFC 3-220-10 Table 5-3, between the square and strip values."""
    c = code.upper()
    if c.startswith(("GP", "GW")):
        a, b = 30.0, 42.0
    elif c.startswith(("SM", "SC", "ML", "MH", "GM", "GC")):
        a, b = 10.0, 14.0
    else:
        a, b = 17.5, 24.5
    return (a + (b - a) * shape_ratio(B, L)) * n60 * KSF


def influence(z: np.ndarray, B: float, L: float, izp: float) -> np.ndarray:
    """Schmertmann (1978) strain influence factor at depth z below the base."""
    t = shape_ratio(B, L)
    return np.interp(z, [0, B * (0.5 + 0.5 * t), B * (2 + 2 * t)], [0.1 + 0.1 * t, izp, 0.0])


def steinbrenner(b: float, l: float, h: np.ndarray, nu: float) -> np.ndarray:
    """Settlement factor of a corner on an elastic layer of thickness h: s = q (1 - nu^2) / E * factor (in m)."""
    h = np.maximum(np.asarray(h, dtype=float), 1e-9)
    b, l = min(b, l), max(b, l)
    m, n = l / b, h / b
    r = np.sqrt(m * m + n * n + 1)
    f1 = (m * np.log((1 + math.sqrt(m * m + 1)) * np.sqrt(m * m + n * n) / (m * (1 + r))) + np.log((m + math.sqrt(m * m + 1)) * np.sqrt(1 + n * n) / (m + r))) / math.pi
    f2 = n / (2 * math.pi) * np.arctan(m / (n * r))
    return b * (f1 + (1 - 2 * nu) / (1 - nu) * f2)


def elastic_factor(B: float, L: float, h: np.ndarray, nu: float) -> np.ndarray:
    """Average settlement of a flexible B x L area on a layer of thickness h, times E / (q (1 - nu^2))."""
    out = np.zeros_like(np.asarray(h, dtype=float))
    for x, y, w in zip(*_points(B, L, "average")):
        out += w * sum(steinbrenner(a, b, h, nu) for a in (x, B - x) for b in (y, L - y))
    return out


# ---------------------------------------------------------------------------
# Ground below the base, cut into thin slices
# ---------------------------------------------------------------------------
def slices(c: Case) -> Dict[Any, np.ndarray]:
    t = shape_ratio(c.B, c.L)
    marks = {c.Df + c.B * (0.5 + 0.5 * t), c.Df + c.B * (2 + 2 * t), c.Df + ELASTIC_DEPTH * c.B, c.zw}
    edges, layer = [], []
    for i, s in enumerate(c.soils):
        top = max(s.top, c.Df)
        if s.bot <= top + 1e-9:
            continue
        cuts = sorted({top, s.bot, *[m for m in marks if top + 1e-6 < m < s.bot - 1e-6]})
        for a, b in zip(cuts[:-1], cuts[1:]):
            n = min(60, max(12, int(math.ceil((b - a) / (0.08 * c.B)))))
            e = np.linspace(a, b, n + 1)
            edges += list(zip(e[:-1], e[1:]))
            layer += [i] * n
    e = np.array(edges)
    mid = e.mean(axis=1)
    total, eff = overburden(c.soils, mid, c.zw)
    return dict(top=e[:, 0], bot=e[:, 1], z=mid, h=e[:, 1] - e[:, 0], layer=np.array(layer), s0=np.maximum(eff, 0.5),
                sand=np.array([c.soils[i].sand for i in layer]))


def of_layer(c: Case, g: Dict[str, np.ndarray], name: str) -> np.ndarray:
    return np.array([getattr(c.soils[i], name) or 0.0 for i in g["layer"]], dtype=float)


def immediate(c: Case, g: Dict[str, np.ndarray], q: float, base_eff: float, method: str) -> Dict[str, Any]:
    """Immediate settlement (m) of every slice. Clay always uses the elastic method with Eu."""
    s = np.zeros_like(g["z"])
    E = of_layer(c, g, "Es")
    ok = E > 0
    out = dict(C1=None, izp=None, iz=np.zeros_like(s))
    deep = c.Df + ELASTIC_DEPTH * c.B
    for nu, sel in ((NU_SAND, g["sand"]), (NU_CLAY, ~g["sand"])):
        if nu == NU_SAND and method == "schmertmann":
            continue
        use = sel & ok & (g["bot"] <= deep + 1e-6)
        if use.any():
            if nu not in g:  # depends on the geometry only, so it is kept for the next pressure
                g[nu] = elastic_factor(c.B, c.L, g["bot"] - c.Df, nu) - elastic_factor(c.B, c.L, g["top"] - c.Df, nu)
            s[use] = q * (1 - nu * nu) / E[use] * g[nu][use]
    if method == "schmertmann" and q > 0:
        zp = c.Df + c.B * (0.5 + 0.5 * shape_ratio(c.B, c.L))
        szp = max(float(overburden(c.soils, np.array([zp]), c.zw)[1][0]), 1.0)
        izp = 0.5 + 0.1 * math.sqrt(q / szp)
        C1 = max(0.5, 1 - 0.5 * base_eff / q)
        iz = influence(g["z"] - c.Df, c.B, c.L, izp)
        use = g["sand"] & ok
        s[use] = C1 * q * iz[use] / E[use] * g["h"][use]
        out.update(C1=C1, izp=izp, iz=iz)
    out["s"] = s
    return out


# ---------------------------------------------------------------------------
# Consolidation
# ---------------------------------------------------------------------------
def primary(c: Case, g: Dict[str, np.ndarray], dsig: np.ndarray) -> Tuple[np.ndarray, np.ndarray]:
    """Final primary consolidation (m) of every slice, UFC 3-220-10 Eq. 5-12 to 5-14, and the preconsolidation stress."""
    s0, s1, sp = g["s0"], g["s0"] + dsig, g["s0"] * np.maximum(of_layer(c, g, "ocr"), 1.0)
    strain = (of_layer(c, g, "Cr") * np.log10(np.minimum(s1, sp) / s0) + of_layer(c, g, "Cc") * np.log10(np.maximum(s1 / sp, 1.0))) / (1 + of_layer(c, g, "e0"))
    return np.where(g["sand"], 0.0, strain * g["h"]), sp


class Drainage:
    """
    Vertical (1-D) consolidation of one body of clay that may have several layers.
    Finite volumes in depth, solved exactly in time through the eigenvalues, with the
    real distribution of the stress increase as the starting excess pore pressure.
    """

    def __init__(self, h: np.ndarray, cv: np.ndarray, dsig: np.ndarray, final: np.ndarray, top: bool, bottom: bool):
        self.dsig, self.final = dsig, final
        mv = np.maximum(final, 1e-15) / (h * np.maximum(dsig, 1e-9))
        store, half = mv * h, h / (2 * cv * mv)  # half = resistance from the middle of a slice to its face
        n = len(h)
        K = np.zeros((n, n))
        for i in range(n - 1):
            k = 1 / (half[i] + half[i + 1])
            K[i, i] += k
            K[i + 1, i + 1] += k
            K[i, i + 1] -= k
            K[i + 1, i] -= k
        if top:
            K[0, 0] += 1 / half[0]
        if bottom:
            K[-1, -1] += 1 / half[-1]
        root = np.sqrt(store)
        self.rate, V = np.linalg.eigh(K / root[:, None] / root[None, :])
        self.rate = np.maximum(self.rate, 0)
        self.left, self.right = V / root[:, None], V.T @ (root * dsig)
        self.share = (final / np.maximum(dsig, 1e-9)) @ self.left * self.right / max(final.sum(), 1e-15)

    def settled(self, t: float) -> np.ndarray:
        """Settlement (m) of every slice at time t (years)."""
        u = self.left @ (np.exp(-self.rate * t) * self.right)
        return self.final * np.clip(1 - u / np.maximum(self.dsig, 1e-9), 0, 1)

    def degree(self, t: float) -> float:
        return 1 - float(self.share @ np.exp(-self.rate * t))

    def time_for(self, degree: float) -> float:
        lo, hi = 1e-6, 1.0
        while self.degree(hi) < degree and hi < 1e7:
            hi *= 4
        for _ in range(60):
            mid = math.sqrt(lo * hi)
            lo, hi = (mid, hi) if self.degree(mid) < degree else (lo, mid)
        return hi


class Settlement:
    """All parts of the settlement for one net pressure."""

    def __init__(self, c: Case, q: float, g: Optional[Dict[str, np.ndarray]] = None):
        self.c, self.q = c, q
        self.g = g = g or slices(c)
        self.base_total, self.base_eff = (float(v[0]) for v in overburden(c.soils, np.array([c.Df]), c.zw))
        if "factor" not in g:
            g["factor"] = stress_factor(c.B, c.L, g["z"] - c.Df, c.stress)
        self.dsig = q * g["factor"]
        self.now = immediate(c, g, q, self.base_eff, c.immediate)
        self.primary, self.sp = primary(c, g, self.dsig)
        cv = of_layer(c, g, "cv")
        self.bodies = []  # clay layers that touch each other drain together
        idx = np.where(~g["sand"])[0]
        for part in np.split(idx, np.where(np.diff(idx) > 1)[0] + 1) if len(idx) else []:
            last = part[-1] == len(g["z"]) - 1
            if q > 0 and (cv[part] > 0).all():
                d = Drainage(g["h"][part], cv[part], self.dsig[part], self.primary[part], True, c.drained_bottom if last else True)
                self.bodies.append((part, d, d.time_for(0.95)))
            else:
                self.bodies.append((part, None, None))
        cc, cr = of_layer(c, g, "Cc"), of_layer(c, g, "Cr")
        slope = np.where(g["s0"] + self.dsig > self.sp, cc, cr)
        self.creep_rate = np.where(g["sand"], 0.0, c.creep * slope / (1 + of_layer(c, g, "e0")) * g["h"])

    def at(self, t: float) -> Dict[str, np.ndarray]:
        """Parts of the settlement (m) of every slice at time t (years after loading)."""
        c2 = 1 + 0.2 * math.log10(max(t, T0) / T0)
        first = np.where(self.g["sand"], self.now["s"] * c2, self.now["s"])
        cons, sec = np.zeros_like(first), np.zeros_like(first)
        for part, d, tp in self.bodies:
            if d is None:
                cons[part] = self.primary[part]
                continue
            cons[part] = d.settled(t)
            if t > tp:
                sec[part] = self.creep_rate[part] * math.log10(t / tp)
        return dict(immediate=first, consolidation=cons, secondary=sec)

    def total(self, t: float) -> float:
        return float(sum(v.sum() for v in self.at(t).values()))


def pressure_for(c: Case, limit: float, g: Dict[str, np.ndarray], q_max: float = 2000.0) -> Optional[float]:
    """Net pressure (kPa) that gives the allowed settlement at the end of the design life; None if above q_max."""
    if Settlement(c, q_max, g).total(c.life) < limit:
        return None
    lo, hi = 0.0, q_max
    for _ in range(18):
        mid = 0.5 * (lo + hi)
        if Settlement(c, mid, g).total(c.life) < limit:
            lo = mid
        else:
            hi = mid
    return lo


def empirical_sand(q: float, B: float, L: float, n60: float) -> List[Tuple[str, float]]:
    """Settlement (m) of a footing on sand from the mean N60 within a depth B: UFC 3-220-10 Table 5-4."""
    qk, b = q / KSF, B * 3.280839895
    cb = float(np.interp(b, [4, 12], [1.0, 0.8]))
    cs = (1.25 * (L / B) / (L / B + 0.25)) ** 2
    out = [("Burland and Burbridge (1985)", b ** 0.75 * 1.31 / n60 ** 1.4 * qk * cs), ("Terzaghi and Peck (1967)", 6 * qk / n60 * (b / (b + 1)) ** 2)]
    if n60 > 3:
        out.insert(1, ("Meyerhof (1965)", 2.5 * qk / ((n60 - 1.5) * cb)))
    return [(name, inches * 0.0254) for name, inches in out]


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def _read(data: Dict[str, Any]) -> Tuple[Case, Reader]:
    r = Reader(data)
    B = r.num("width", "Footing width B", "length", positive=True, hi=100)
    L = r.num("length", "Footing length L", "length", positive=True, hi=1000)
    B, L = min(B, L), max(B, L)
    Df = r.num("depth", "Foundation depth Df", "length", lo=0, hi=50)
    rows = data.get("layers") or []
    if not rows:
        raise InputError("Enter at least one soil layer.")
    if len(rows) > 40:
        raise InputError("At most 40 soil layers are supported.")
    soils, top = [], 0.0
    for i, row in enumerate(rows, 1):
        lr = Reader(row, r.units)
        name = f"Layer {i}"
        bot = lr.num("bottom", f"{name} bottom depth", "length", positive=True, hi=300)
        if bot <= top + 1e-6:
            raise InputError(f"{name}: the bottom depth must be deeper than the layer above ({gc.show_text(top, 'length', r.units)}).")
        sand = str(row.get("type", "D")).upper() != "U"
        code = str(row.get("code") or f"L{i}")[:20]
        s = Soil(code, top, bot, sand, lr.num("gamma", f"{name} unit weight", "gamma", positive=True, lo=5, hi=30), None, None)
        below = bot > Df + 1e-6  # layers above the base only give weight
        s.Es = lr.opt("modulus", f"{name} modulus", "soil_modulus", positive=True)
        s.Es = s.Es * 1000 if s.Es else None
        if sand:
            s.n60 = lr.opt("n60", f"{name} N60", "count", lo=1, hi=200)
            if below and not s.Es:
                if not s.n60:
                    raise InputError(f"{name} ({code}): enter N60 or the modulus Es.")
                s.Es = modulus_from_n(code, s.n60, B, L)
        elif below:
            s.Cc = lr.num("cc", f"{name} Cc", "coef", lo=0, hi=10)
            s.Cr = lr.num("cr", f"{name} Cr", "coef", lo=0, hi=2)
            s.e0 = lr.num("e0", f"{name} e0", "coef", positive=True, hi=15)
            s.ocr = lr.num("ocr", f"{name} OCR", "factor", 1.0, lo=1, hi=100)
            s.cv = lr.opt("cv", f"{name} cv", "cv", positive=True)
            if s.Cr > s.Cc:
                raise InputError(f"{name} ({code}): Cr must not be larger than Cc.")
        soils.append(s)
        top = bot
    if top <= Df + 0.05:
        raise InputError("The soil layers must reach below the foundation base.")
    zw = r.num("water_depth", "Water table depth", "length", 999.0, lo=0)
    total, eff = overburden(soils, np.array([s.bot for s in soils]), zw)
    if (eff <= 0).any():
        raise InputError("The effective stress in the ground is zero or negative. Check the unit weights and the water table.")
    c = Case(B, L, Df, zw, soils, r.num("design_life", "Design life", "factor", 50.0, lo=0.1, hi=500),
             r.choice("stress_method", "Stress increase", list(STRESS), "center"), r.choice("immediate_method", "Immediate settlement of sand", list(IMMEDIATE), "schmertmann"),
             r.choice("bottom_drainage", "Drainage at the bottom of the profile", ["yes", "no"], "no") == "yes",
             r.num("creep_ratio", "Secondary compression ratio Cα/Cc", "coef", 0.04, lo=0, hi=0.1))
    return c, r


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
def _years(t: float) -> str:
    if t < 1 / 12:
        return f"{t * 365:.0f} days"
    return f"{t * 12:.1f} months" if t < 1 else (f"{t:.1f} years" if t < 100 else f"{t:.0f} years")


def analyse(data: Dict[str, Any]) -> Report:
    c, r = _read(data)
    us = r.units
    f = lambda v, k: gc.show_text(v, k, us)
    P = r.num("load", "Service load at the base", "force", positive=True)
    limit = r.num("allowed", "Allowed total settlement", "settlement", 25.4, positive=True) / 1000
    spacing = r.opt("column_spacing", "Distance to the next column", "length", positive=True)
    rep = Report("foundation-settlement", "Shallow Foundation Settlement", us)
    g = slices(c)
    gross = P / (c.B * c.L)
    q = gross - float(overburden(c.soils, np.array([c.Df]), c.zw)[0][0])
    for label, v, k in (("Footing width B", c.B, "length"), ("Footing length L", c.L, "length"), ("Foundation depth Df", c.Df, "length"), ("Service load at the base", P, "force"),
                        ("Water table depth", c.zw if c.zw < 900 else None, "length"), ("Design life (years)", c.life, "factor")):
        rep.input(label, v, k)
    rep.input("Stress increase", STRESS[c.stress], "text")
    rep.input("Immediate settlement of sand", IMMEDIATE[c.immediate], "text")
    rep.input("Secondary compression ratio Cα/Cc", c.creep, "coef")
    rep.input("Drainage at the bottom of the profile", "Yes" if c.drained_bottom else "No", "text")
    rep.value("Pressure on the soil", gross, "stress", "Service load / footing area")
    rep.value("Net pressure", q, "stress", "Pressure minus the weight of the excavated soil")
    rep.rule("Settlement in the geotechnical report", "Expected total and differential settlement must be reported", "IBC 2024 §1803.6", True)
    rep.rule("Total settlement", f"≤ {f(limit * 1000, 'settlement')} (entered). 1 in is a common limit for footings; the structure decides", "Engineering practice", False)
    rep.refs += ["settlement-stress", "settlement-schmertmann", "settlement-elastic", "settlement-consolidation", "settlement-time", "settlement-limits"]
    rep.notes += ["Use service loads (not factored) and include the footing and the soil on it. For an eccentric load enter the effective size B' and L'.",
                  "The whole load is taken as applied at once. Movement during construction is therefore part of the results.",
                  "Settlement of neighbouring footings, new fill and a lowered water table are not included."]
    if q <= 0:
        rep.warnings.append("The load is not larger than the weight of the excavated soil, so the net pressure is zero or less: no settlement is calculated. Heave and reloading are not checked here.")
        rep.check("Total settlement", 0.0, limit * 1000, "settlement", "<=")
        rep.raw.update(q=q, total=0.0)
        return rep

    s = Settlement(c, q, g)
    end = s.at(c.life)
    parts = {k: float(v.sum()) for k, v in end.items()}
    total = sum(parts.values())
    start = float(s.now["s"].sum())
    clay = ~g["sand"]
    has_clay, has_sand = bool(clay.any()), bool(g["sand"].any())
    rep.check(f"Total settlement after {c.life:g} years", total * 1000, limit * 1000, "settlement", "<=")
    after = total - start
    if spacing:
        share = 1.0 if parts["consolidation"] + parts["secondary"] > 0.1 * total else 0.75
        distortion = share * total / spacing
        rep.checks.append({"label": "Angular distortion to the next column", "value": f"1/{1 / distortion:.0f}" if distortion > 0 else "0", "required": "≤ 1/500",
                           "status": "OK" if distortion <= 1 / 500 + 1e-12 else "NG", "detail": f"Estimated: {share:.0%} of the total settlement over {f(spacing, 'length')}"})
        rep.rule("Angular distortion", "≤ 1/500 between columns", "UFC 3-220-01; UFC 3-220-10 §5-6", False)
        rep.raw["distortion"] = distortion
    rep.value("Immediate settlement", start * 1000, "settlement", "At the end of construction")
    if has_sand:
        rep.value("Creep of the sand", (parts["immediate"] - start) * 1000, "settlement", f"Schmertmann C2 = {1 + 0.2 * math.log10(max(c.life, T0) / T0):.2f} at {c.life:g} years")
    final = float(s.primary.sum())
    if has_clay:
        rep.value("Primary consolidation, final", final * 1000, "settlement", "When all excess pore water has drained")
        rep.value(f"Primary consolidation after {c.life:g} years", parts["consolidation"] * 1000, "settlement", f"{parts['consolidation'] / final:.0%} of the final value" if final > 0 else "")
        rep.value("Secondary compression", parts["secondary"] * 1000, "settlement", f"At {c.life:g} years, after 95% of primary consolidation")
    rep.value("Settlement after construction", after * 1000, "settlement", "The part that the finished building feels")
    allowed_q = pressure_for(c, limit, g)
    rep.value(f"Net pressure for {f(limit * 1000, 'settlement')}", f"above {f(2000, 'stress')}" if allowed_q is None else allowed_q, "text" if allowed_q is None else "stress",
              "Settlement governs the size when this is below the allowable bearing pressure")

    # Warnings
    ratio = float(s.dsig[-1] / g["s0"][-1])
    if ratio > 0.1:
        rep.warnings.append(f"The soil layers stop at {f(c.soils[-1].bot, 'length')}, where the stress increase is still {ratio:.0%} of the existing stress. Deeper soil is not counted. Add layers down to less than 10%, or to rock.")
    for i, so in enumerate(c.soils):
        if so.sand or so.bot <= c.Df:
            continue
        if not so.Es:
            rep.warnings.append(f"Layer {i + 1} ({so.code}): no undrained modulus Eu was entered, so its immediate settlement is not included.")
        if not so.cv:
            rep.warnings.append(f"Layer {i + 1} ({so.code}): no cv was entered. The clay next to it is shown as fully consolidated from the start and secondary compression is left out.")
        if so.ocr <= 1.0 + 1e-9:
            rep.notes.append(f"Layer {i + 1} ({so.code}) is normally consolidated: AASHTO advises against spread footings on such clay without ground improvement.")
    if has_clay:
        rep.notes += ["Time rate uses vertical drainage only. In the field settlement is often faster because water also drains sideways and through thin sand seams.",
                      "Clay directly under the footing is taken as draining at its top. Consolidation is one-dimensional: for stiff, overconsolidated clay under a small footing this is on the safe side."]
    rep.notes.append("Settlement estimates are uncertain. Even the most accurate methods for sand are on the safe side only about half of the time (UFC 3-220-10 §5-4.1.4).")

    # Tables
    times = sorted({t for t in (0.1, 0.5, 1, 2, 5, 10, 25, 50, 100) if t < c.life} | {c.life})
    rows = []
    for t in times:
        a = {k: float(v.sum()) * 1000 for k, v in s.at(t).items()}
        rows.append([f"{t:g}", a["immediate"], a["consolidation"], a["secondary"], sum(a.values())])
    rep.table("Settlement with time", [("Years", "text"), ("Immediate and sand creep", "settlement"), ("Primary consolidation", "settlement"), ("Secondary compression", "settlement"), ("Total", "settlement")], rows)
    rows = []
    for i, so in enumerate(c.soils):
        m = g["layer"] == i
        if not m.any():
            continue
        mid = 0.5 * (g["top"][m][0] + g["bot"][m][-1])
        at = lambda v: float(np.interp(mid, g["z"][m], v[m]))
        rows.append([so.code, g["top"][m][0], so.bot, at(g["s0"]), None if so.sand else at(s.sp), at(s.dsig), so.Es / 1000 if so.Es else None,
                     *[float(end[k][m].sum()) * 1000 for k in ("immediate", "consolidation", "secondary")]])
    rep.table(f"Settlement of each layer after {c.life:g} years",
              [("Layer", "text"), ("From", "length"), ("To", "length"), ("σ'v0", "stress"), ("σ'p", "stress"), ("Δσ", "stress"), ("Es or Eu", "soil_modulus"), ("Immediate and creep", "settlement"), ("Consolidation", "settlement"), ("Secondary", "settlement")],
              rows, "Stresses are at the middle of the layer. Es from N60: UFC 3-220-10 Table 5-3.")
    if s.now["C1"] is not None and has_sand:
        rep.table("Schmertmann factors", [("Factor", "text"), ("Value", "coef")], [["C1, embedment", s.now["C1"]], [f"C2, time at {c.life:g} years", 1 + 0.2 * math.log10(max(c.life, T0) / T0)], ["Izp, largest influence factor", s.now["izp"]]])
    drained = [(p, d, tp) for p, d, tp in s.bodies if d is not None]
    if drained:
        rep.table("Time rate of each clay body", [("From", "length"), ("To", "length"), ("50% after", "text"), ("90% after", "text"), ("Primary consolidation, final", "settlement")],
                  [[g["top"][p][0], g["bot"][p][-1], _years(d.time_for(0.5)), _years(d.time_for(0.9)), float(d.final.sum()) * 1000] for p, d, _ in drained],
                  "Clay layers that touch each other drain as one body.")
    # Comparison of methods
    other = {k: float(immediate(c, g, q, s.base_eff, k)["s"][g["sand"]].sum()) for k in IMMEDIATE}
    near = g["z"] < c.Df + c.B
    n = of_layer(c, g, "n60")
    compare = [(IMMEDIATE[k], v) for k, v in other.items()] if has_sand else []
    if has_sand and g["sand"][near].all() and (n[near] > 0).all() and g["bot"][near][-1] >= c.Df + 0.95 * c.B:
        mean = float((n * g["h"])[near].sum() / g["h"][near].sum())
        compare += empirical_sand(q, c.B, c.L, mean)
        rep.notes.append(f"The empirical methods use the mean N60 = {mean:.0f} within a depth B below the base.")
    if compare:
        rep.table("Immediate settlement by method", [("Method", "text"), ("Settlement", "settlement")], [[k + (" (chosen)" if k == IMMEDIATE[c.immediate] else ""), v * 1000] for k, v in compare],
                  "Sand layers only, without creep. All methods use the net pressure.")
    _draw_ground(rep, c, s, end)
    _draw_time(rep, c, s, limit)
    _draw_pressure(rep, c, s, g, limit, q)
    if compare:
        _draw_methods(rep, c, compare)
    rep.raw.update(q=q, gross=gross, total=total, immediate=start, final=final, allowed_q=allowed_q, compare=dict(compare), C1=s.now["C1"], izp=s.now["izp"], **{f"end_{k}": v for k, v in parts.items()})
    return rep


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_ground(rep: Report, c: Case, s: Settlement, end: Dict[str, np.ndarray]) -> None:
    us, g = rep.units, s.g
    u = lambda v, k="length": gc.from_si(v, k, us)
    f = lambda v, k: gc.show_text(v, k, us)
    bottom = c.soils[-1].bot
    fig, ax = gc.new_figure(12.5, 6.4, 3, (1.1, 1.1, 1.0))
    a = ax[0]
    half = max(1.6 * c.B, 0.35 * bottom)
    for so in c.soils:
        a.fill_between([-u(half), u(half)], u(so.top), u(so.bot), color=gc.C_SAND if so.sand else gc.C_CLAY, lw=0)
        a.plot([-u(half), u(half)], [u(so.bot)] * 2, color="#a08c6c", lw=0.8)
        if so.sand:
            txt = f"N60={so.n60:g}" if so.n60 else (f"Es={f(so.Es / 1000, 'soil_modulus')}" if so.Es else "")
        else:
            txt = f"Cc={so.Cc:g}  OCR={so.ocr:g}" if so.Cc else ""
        a.text(u(half) * 0.97, u(0.5 * (so.top + so.bot)), f"{so.code}  {txt}".strip(), fontsize=8.5, ha="right", va="center", bbox=dict(boxstyle="round,pad=0.15", fc=gc.C_SAND if so.sand else gc.C_CLAY, ec="none"), zorder=6)
    z = np.linspace(0.02 * c.B, bottom - c.Df, 80)
    x = np.linspace(-half, half, 121)
    X, Z = np.meshgrid(x, z)
    F = sum(sx * corner_factor(np.abs(xx), c.L / 2, Z) * 2 for xx, sx in ((X + c.B / 2, np.sign(X + c.B / 2)), (c.B / 2 - X, np.sign(c.B / 2 - X))))
    cs = a.contour(u(1.0) * X, u(1.0) * (Z + c.Df), F, levels=[0.1, 0.2, 0.5, 0.8], colors=gc.C_ACTIVE, linewidths=1.1)
    a.clabel(cs, fmt=lambda v: f"{v:g} q", fontsize=8)
    t = max(0.06 * bottom, 0.12 * c.B)
    a.fill_between([-u(c.B / 2), u(c.B / 2)], u(max(c.Df - t, 0) if c.Df > 0 else -t), u(c.Df), color=gc.C_CONCRETE, ec=gc.INK, lw=1.2, zorder=4)
    a.fill_between([-u(c.B / 12), u(c.B / 12)], -u(0.05 * bottom), u(max(c.Df - t, 0)), color=gc.C_CONCRETE, ec=gc.INK, lw=1.0, zorder=3)
    a.plot([-u(half), u(half)], [0, 0], color=gc.INK, lw=1.6)
    if c.zw < bottom:
        a.plot([-u(half), u(half)], [u(c.zw)] * 2, color=gc.C_WATER, lw=1.6, ls=(0, (6, 3)))
        a.text(-u(half) * 0.97, u(c.zw), f"water {f(c.zw, 'length')}", fontsize=8, va="bottom", bbox=gc.label_box(), zorder=5)
    a.set_xlim(-u(half), u(half))
    a.set_ylim(u(bottom), -0.07 * u(bottom))
    a.set_xlabel(f"Distance from the centre ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    a.set_title("Footing and stress increase", fontsize=10.5, loc="left", fontweight="bold")

    b = ax[1]
    zz, k = u(1.0) * g["z"], u(1.0, "stress")
    b.plot(k * g["s0"], zz, color=gc.C_WATER, lw=1.8, label="Existing σ'v0")
    b.fill_betweenx(zz, k * g["s0"], k * (g["s0"] + s.dsig), color=gc.C_ACTIVE, alpha=0.25, lw=0)
    b.plot(k * (g["s0"] + s.dsig), zz, color=gc.C_ACTIVE, lw=1.8, label="With footing σ'v0 + Δσ")
    if not g["sand"].all():
        b.plot(k * np.where(g["sand"], np.nan, s.sp), zz, color=gc.INK, lw=1.6, ls=(0, (4, 2)), label="Preconsolidation σ'p (clay)")
    b.set_ylim(u(bottom), -0.07 * u(bottom))
    b.set_xlim(left=0)
    b.set_xlabel(f"Vertical effective stress ({gc.unit_label('stress', us)})")
    b.set_title("Stress with depth", fontsize=10.5, loc="left", fontweight="bold")
    b.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.12), ncol=1)

    d = ax[2]
    edge = u(1.0) * np.concatenate([g["top"], g["bot"][-1:]])
    base = np.zeros(len(edge))
    m = gc.from_si(1000.0, "settlement", us)
    for key, colour, name in (("immediate", gc.C_WATER, "Immediate and creep"), ("consolidation", gc.C_ACTIVE, "Consolidation"), ("secondary", "#6a4ce2", "Secondary")):
        if end[key].sum() <= 0:
            continue
        below = m * np.concatenate([np.cumsum(end[key][::-1])[::-1], [0.0]])
        d.fill_betweenx(edge, base, base + below, color=colour, alpha=0.45, lw=0, label=name)
        base = base + below
    d.plot(base, edge, color=gc.INK, lw=1.6)
    d.set_ylim(u(bottom), -0.07 * u(bottom))
    d.set_xlim(left=0)
    d.set_xlabel(f"Settlement at this depth ({gc.unit_label('settlement', us)})")
    d.set_title(f"Where it comes from, {c.life:g} years", fontsize=10.5, loc="left", fontweight="bold")
    d.legend(fontsize=8.5, frameon=False, loc="lower right")
    fig.tight_layout()
    rep.figure("Footing, stresses and settlement with depth", fig, "The orange lines show the stress increase as a share of the net pressure q (Boussinesq, section through the middle of the footing).")


def _draw_time(rep: Report, c: Case, s: Settlement, limit: float) -> None:
    us = rep.units
    m = gc.from_si(1000.0, "settlement", us)
    t = np.geomspace(0.01, max(c.life, 1.0), 90)
    parts = [{k: m * float(v.sum()) for k, v in s.at(x).items()} for x in t]
    fig, a = gc.new_figure(8.6, 4.6)
    base = np.zeros(len(t))
    for key, colour, name in (("immediate", gc.C_WATER, "Immediate and creep"), ("consolidation", gc.C_ACTIVE, "Consolidation"), ("secondary", "#6a4ce2", "Secondary")):
        v = np.array([p[key] for p in parts])
        if v.max() <= 0:
            continue
        a.fill_between(t, base, base + v, color=colour, alpha=0.45, lw=0, label=name)
        base = base + v
    a.plot(t, base, color=gc.INK, lw=2, label="Total")
    a.axhline(m * limit, color=gc.C_WARN, lw=1.4, ls=(0, (5, 3)), label=f"Allowed {gc.show_text(limit * 1000, 'settlement', us)}")
    a.set_xscale("log")
    a.set_xlim(t[0], t[-1])
    a.set_ylim(1.12 * max(base.max(), m * limit), 0)
    a.xaxis.set_major_formatter(lambda v, _: f"{v:g}")
    a.set_xlabel("Time after loading (years, log scale)")
    a.set_ylabel(f"Settlement ({gc.unit_label('settlement', us)})")
    a.grid(True, color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_title(f"Total after {c.life:g} years: {gc.show_text(s.total(c.life) * 1000, 'settlement', us)}", fontsize=10.5, loc="left", fontweight="bold")
    a.legend(fontsize=8.5, frameon=False, loc="upper left", bbox_to_anchor=(1.0, 1.0))
    fig.tight_layout()
    rep.figure("Settlement with time", fig)


def _draw_pressure(rep: Report, c: Case, s: Settlement, g: Dict[str, np.ndarray], limit: float, q: float) -> None:
    us = rep.units
    m, k = gc.from_si(1000.0, "settlement", us), gc.from_si(1.0, "stress", us)
    qs = np.linspace(0, 1.8 * q, 16)[1:]
    runs = [Settlement(c, float(x), g) for x in qs]
    fig, a = gc.new_figure(7.2, 4.4)
    a.plot(k * np.concatenate([[0], qs]), [0] + [m * float(r.now["s"].sum()) for r in runs], color=gc.C_WATER, lw=1.8, label="End of construction")
    a.plot(k * np.concatenate([[0], qs]), [0] + [m * r.total(c.life) for r in runs], color=gc.INK, lw=2, label=f"After {c.life:g} years")
    a.plot([k * q], [m * s.total(c.life)], "o", color=gc.C_ACTIVE, ms=8, zorder=5, label="This footing")
    a.axhline(m * limit, color=gc.C_WARN, lw=1.4, ls=(0, (5, 3)), label=f"Allowed {gc.show_text(limit * 1000, 'settlement', us)}")
    a.set_ylim(a.get_ylim()[1], 0)
    a.set_xlim(left=0)
    a.grid(True, color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel(f"Net pressure ({gc.unit_label('stress', us)})")
    a.set_ylabel(f"Settlement ({gc.unit_label('settlement', us)})")
    a.set_title("Settlement for other pressures", fontsize=10.5, loc="left", fontweight="bold")
    a.legend(fontsize=8.5, frameon=False, loc="lower left")
    fig.tight_layout()
    rep.figure("Settlement against pressure", fig, "Same footing size. Yielding close to bearing failure is not included, so the curve is only valid well below the ultimate capacity.")


def _draw_methods(rep: Report, c: Case, compare: List[Tuple[str, float]]) -> None:
    us = rep.units
    v = [gc.from_si(1000 * x, "settlement", us) for _, x in compare]
    fig, a = gc.new_figure(8.0, 0.7 + 0.5 * len(compare))
    chosen = [n == IMMEDIATE[c.immediate] for n, _ in compare]
    a.barh(range(len(v)), v, height=0.55, color=["#257de0" if x else "#9fc8f8" for x in chosen])
    a.set_yticks(range(len(v)), [n + (" (chosen)" if x else "") for (n, _), x in zip(compare, chosen)])
    a.invert_yaxis()
    for i, x in enumerate(v):
        a.text(x, i, f" {gc.show_text(1000 * compare[i][1], 'settlement', us)}", va="center", fontsize=9)
    a.set_xlim(0, 1.18 * max(v))
    a.set_xlabel(f"Immediate settlement ({gc.unit_label('settlement', us)})")
    fig.tight_layout()
    rep.figure("Immediate settlement by method", fig, "Sand layers only, without creep. The spread shows how uncertain settlement estimates for sand are.")
