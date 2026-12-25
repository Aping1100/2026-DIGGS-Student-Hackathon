"""
Ground anchors, struts, wales and the wall section of a supported excavation.

analyse(data) reads the ground with embedded_wall.read_ground, takes the apparent pressure
envelopes from embedded_wall.apparent_pressure, adds water and surcharge, and then sizes
the supports.  Loads: FHWA GEC-4 §5.2 to §5.4 and Caltrans Trenching and Shoring Manual §8-4.
SI units: m, kN, kPa; depths are positive downwards from the ground surface.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Sequence, Tuple

import numpy as np

import geo_common as gc
import overall_stability as overall
from embedded_wall import apparent_pressure, read_ground
from geo_common import InputError, Reader, Report

E_STEEL, G_STEEL, STEEL_WEIGHT = 200e6, 77.2e6, 77.0  # kPa, kPa, kN/m3
THERMAL = 11.7e-6  # steel, per °C
OMEGA = 1.67  # AISC 360 ASD, compression and bending
FB = 0.55  # allowable bending stress / Fy for walls and wales, GEC-4 §5.4.1
LOAD_FACTOR = 1.6  # earth pressure in strength design of concrete
MIN_OVERBURDEN, MIN_SPACING = 4.5, 1.524  # m: GEC-4 §5.3.7; UFC 3-220-20 p. 345 (5 ft)
MAX_LEVELS = 10

# Ultimate load transfer, kN per metre of bond length: GEC-4 Tables 6 and 8. key: (label, value, rock)
TRANSFER: Dict[str, Tuple[str, float, bool]] = {
    "sg_loose": ("Sand and gravel, loose (N 4-10)", 145, False), "sg_medium": ("Sand and gravel, medium dense (N 11-30)", 220, False),
    "sg_dense": ("Sand and gravel, dense (N 31-50)", 290, False), "s_loose": ("Sand, loose (N 4-10)", 100, False),
    "s_medium": ("Sand, medium dense (N 11-30)", 145, False), "s_dense": ("Sand, dense (N 31-50)", 190, False),
    "sm_loose": ("Sand and silt, loose (N 4-10)", 70, False), "sm_medium": ("Sand and silt, medium dense (N 11-30)", 100, False),
    "sm_dense": ("Sand and silt, dense (N 31-50)", 130, False), "clay_stiff": ("Silt-clay, low plasticity, stiff (N 10-20)", 30, False),
    "clay_hard": ("Silt-clay, low plasticity, hard (N 21-40)", 60, False), "granite": ("Granite or basalt", 730, True),
    "dolomite": ("Dolomitic limestone", 580, True), "limestone": ("Soft limestone", 440, True), "sandstone": ("Sandstone", 440, True),
    "slate": ("Slate and hard shale", 360, True), "shale": ("Soft shale", 150, True),
}
# Ultimate bond stress, kPa: GEC-4 Table 7 (after PTI). (label, low, high, rock)
BOND_STRESS: List[Tuple[str, float, float, bool]] = [
    ("Sand, gravity-grouted", 70, 140, False), ("Fine to medium sand, pressure-grouted", 80, 380, False), ("Silty sand, pressure-grouted", 170, 410, False),
    ("Medium to coarse sand with gravel, medium dense, pressure-grouted", 110, 660, False), ("Clay, gravity-grouted", 30, 70, False),
    ("Stiff clay, medium to high plasticity, pressure-grouted", 30, 100, False), ("Very stiff clay, medium to high plasticity, pressure-grouted", 70, 170, False),
    ("Stiff clay, medium plasticity, pressure-grouted", 100, 250, False), ("Very stiff clay, medium plasticity, pressure-grouted", 140, 350, False),
    ("Granite and basalt", 1700, 3100, True), ("Dolomitic limestone", 1400, 2100, True), ("Soft limestone", 1000, 1400, True),
    ("Slate and hard shale", 800, 1400, True), ("Soft shale", 200, 800, True), ("Sandstone", 800, 1700, True),
]
STRAND = 260.7  # kN, ultimate strength of one 15 mm Grade 270 strand: GEC-4 Table 10
BARS = {"26": 568.0, "32": 835.0, "36": 1055.0, "45": 1779.0, "64": 3461.0}  # Grade 150 bars, kN: GEC-4 Table 9
ENVELOPES = {"auto": "By support type", "braced": "Braced (Terzaghi-Peck)", "anchored": "Anchored (FHWA)", "both": "Larger of both"}
METHODS = {"both": "Larger of both", "tributary": "Tributary area", "hinge": "Hinge"}


# ---------------------------------------------------------------------------
# Support loads and wall moments, per metre of wall
# ---------------------------------------------------------------------------
class Pressure:
    """Pressure over the excavated height, constant inside each short interval."""

    def __init__(self, H: float, supports: Sequence[float], cuts: Sequence[float], fn):
        d = list(supports)
        ends = d + [H]
        mids = [0.5 * (a + b) for a, b in zip(ends[:-1], ends[1:])]
        edges = np.unique(np.concatenate([np.linspace(0, H, 1601), d, mids, [c for c in cuts if 0 < c < H]]))
        self.edges = edges[np.concatenate([[True], np.diff(edges) > 1e-9])]
        self.edges[-1] = H
        self.H, self.d, self.mids = H, d, mids
        self.z, self.h = 0.5 * (self.edges[1:] + self.edges[:-1]), np.diff(self.edges)
        self.p = np.asarray(fn(self.z), float)

    def force(self, a: float, b: float) -> float:
        m = (self.z > a) & (self.z < b)
        return float((self.p * self.h)[m].sum())

    def moment(self, a: float, b: float, about: float) -> float:
        m = (self.z > a) & (self.z < b)
        return float((self.p * self.h * np.abs(self.z - about))[m].sum())

    def solve(self, method: str) -> Dict[str, Any]:
        """Support loads T, base reaction R, shear and moment. method: 'tributary' or 'hinge'."""
        d, H, n = self.d, self.H, len(self.d)
        M1 = self.moment(0, d[0], d[0])
        ends = d + [H]
        top = []  # share of each span that goes to its upper support
        for i in range(n):
            a, b = ends[i], ends[i + 1]
            top.append((self.moment(a, b, b) + (M1 if i == 0 else 0.0)) / (b - a))
        if method == "hinge" or n == 1:  # with one level both methods take moments about the excavation bottom
            low = [self.force(ends[i], ends[i + 1]) - top[i] for i in range(n)]
            T = [(self.force(0, d[0]) if i == 0 else low[i - 1]) + top[i] for i in range(n)]
            R = low[-1]
        else:
            cut = [0.0] + self.mids
            T = [self.force(cut[i], cut[i + 1]) for i in range(n)]
            R = self.force(cut[-1], H)
        V = np.concatenate([[0.0], np.cumsum(self.p * self.h)])
        after = V.copy()
        for t, x in zip(T, d):
            V = V - np.where(self.edges > x + 1e-9, t, 0.0)
            after = after - np.where(self.edges >= x - 1e-9, t, 0.0)
        M = np.concatenate([[0.0], np.cumsum(0.5 * (after[:-1] + V[1:]) * self.h)])  # positive on the soil side
        if method == "hinge" or n == 1:
            spans = [float(-M[(self.edges >= ends[i] - 1e-9) & (self.edges <= ends[i + 1] + 1e-9)].min()) for i in range(n)]
        else:
            spans = [float(self.p[(self.z > ends[i]) & (self.z < ends[i + 1])].max()) * (ends[i + 1] - ends[i]) ** 2 / 10 for i in range(n)]
        return dict(T=T, R=R, M1=M1, spans=[max(s, 0.0) for s in spans], V=V, V_after=after, M=M, Mmax=max([M1, *spans]),
                    Vmax=float(max(np.abs(V).max(), np.abs(after).max())))

    def shear_away(self, s: Dict[str, Any], gap: float) -> float:
        """Largest shear at least `gap` from every support (critical section of a concrete wall)."""
        far = np.all([np.abs(self.edges - x) >= gap for x in self.d], axis=0)
        return float(np.abs(s["V"][far]).max()) if far.any() else s["Vmax"]


# ---------------------------------------------------------------------------
# Steel strut: AISC 360, allowable strength
# ---------------------------------------------------------------------------
class Pipe:
    def __init__(self, D: float, t: float):
        if t >= D / 2:
            raise InputError("The pipe wall is thicker than half of the diameter.")
        d = D - 2 * t
        self.D, self.t = D, t
        self.A = math.pi / 4 * (D * D - d * d)
        self.Ix = self.Iy = math.pi / 64 * (D ** 4 - d ** 4)
        self.S, self.Z = 2 * self.Ix / D, (D ** 3 - d ** 3) / 6
        self.rx = self.ry = math.sqrt(self.Ix / self.A)

    def extra_fe(self, L: float) -> float:
        return math.inf

    def effective_area(self, Fy: float, Fcr: float) -> float:
        ratio = self.D / self.t * Fy / E_STEEL
        if ratio > 0.45:
            raise InputError("The pipe wall is too thin for its diameter (D/t is above 0.45·E/Fy).")
        return self.A if ratio <= 0.11 else (0.038 / ratio + 2 / 3) * self.A

    def bending(self, Fy: float, Lb: float) -> float:
        k = self.D / self.t
        if k <= 0.07 * E_STEEL / Fy:
            return Fy * self.Z
        if k <= 0.31 * E_STEEL / Fy:
            return (0.021 * E_STEEL / k + Fy) * self.S
        return 0.33 * E_STEEL / k * self.S


class WShape:
    """Rolled or welded I section, web vertical; fillets are left out."""

    def __init__(self, d: float, bf: float, tf: float, tw: float):
        hw = d - 2 * tf
        if hw <= 0 or tw >= bf:
            raise InputError("Check the W shape sizes: depth must exceed two flanges, and the flange must be wider than the web.")
        self.d, self.bf, self.tf, self.tw, self.hw = d, bf, tf, tw, hw
        self.A = 2 * bf * tf + hw * tw
        self.Ix = (bf * d ** 3 - (bf - tw) * hw ** 3) / 12
        self.Iy = (2 * tf * bf ** 3 + hw * tw ** 3) / 12
        self.S, self.Z = 2 * self.Ix / d, bf * tf * (d - tf) + tw * hw * hw / 4
        self.rx, self.ry = math.sqrt(self.Ix / self.A), math.sqrt(self.Iy / self.A)
        self.J = (2 * bf * tf ** 3 + (d - tf) * tw ** 3) / 3
        self.ho = d - tf
        self.Cw = self.Iy * self.ho ** 2 / 4

    def extra_fe(self, L: float) -> float:  # torsional buckling, E4
        return (math.pi ** 2 * E_STEEL * self.Cw / L ** 2 + G_STEEL * self.J) / (self.Ix + self.Iy)

    def effective_area(self, Fy: float, Fcr: float) -> float:
        lost = 0.0
        for b, t, limit, c1, c2, count in ((self.bf / 2, self.tf, 0.56, 0.22, 1.49, 4), (self.hw, self.tw, 1.49, 0.18, 1.31, 1)):
            lam, lr = b / t, limit * math.sqrt(E_STEEL / Fy)
            if lam > lr * math.sqrt(Fy / Fcr):
                k = math.sqrt((c2 * lr / lam) ** 2 * Fy / Fcr)
                lost += count * t * (b - min(b, b * (1 - c1 * k) * k))
        return self.A - lost

    def bending(self, Fy: float, Lb: float) -> float:
        root = math.sqrt(E_STEEL / Fy)
        lf, lp, lr = self.bf / (2 * self.tf), 0.38 * root, 1.0 * root
        if self.hw / self.tw > 3.76 * root or lf > lr:
            raise InputError("The flange or web of this W shape is too thin for the bending formulas used here. Choose a heavier shape.")
        Mp, My7 = Fy * self.Z, 0.7 * Fy * self.S
        Mn = Mp if lf <= lp else Mp - (Mp - My7) * (lf - lp) / (lr - lp)
        Lp = 1.76 * self.ry * root
        rts = math.sqrt(math.sqrt(self.Iy * self.Cw) / self.S)
        a = self.J / (self.S * self.ho)
        Lr = 1.95 * rts * E_STEEL / (0.7 * Fy) * math.sqrt(a + math.sqrt(a * a + 6.76 * (0.7 * Fy / E_STEEL) ** 2))
        self.Lp, self.Lr = Lp, Lr
        if Lb > Lr:
            x = (Lb / rts) ** 2
            Mn = min(Mn, math.pi ** 2 * E_STEEL / x * math.sqrt(1 + 0.078 * a * x) * self.S)
        elif Lb > Lp:
            Mn = min(Mn, Mp - (Mp - My7) * (Lb - Lp) / (Lr - Lp))
        return Mn


def compression(sec, Fy: float, Lx: float, Ly: float) -> float:
    """Nominal compressive strength (AISC 360 Chapter E), kN. Pinned ends."""
    slender = max(Lx / sec.rx, Ly / sec.ry)
    Fe = min(math.pi ** 2 * E_STEEL / slender ** 2, sec.extra_fe(Ly))
    Fcr = 0.658 ** (Fy / Fe) * Fy if Fy / Fe <= 2.25 else 0.877 * Fe
    return Fcr * sec.effective_area(Fy, Fcr)


def strut_use(sec, Fy: float, N: float, Lx: float, Ly: float, w: float, e: float) -> Dict[str, float]:
    """Axial force with bending from vertical load w and end eccentricity e: AISC 360 H1-1 with B1."""
    Pa = compression(sec, Fy, Lx, Ly) / OMEGA
    Ma = sec.bending(Fy, Ly) / OMEGA
    euler = math.pi ** 2 * E_STEEL * sec.Ix / Lx ** 2
    M0 = w * Lx ** 2 / 8 + N * e
    room = 1 - 1.6 * N / euler
    if room <= 0:
        return dict(Pa=Pa, Ma=Ma, M=math.inf, use=math.inf)
    M = M0 / room
    r = N / Pa
    return dict(Pa=Pa, Ma=Ma, M=M, use=r + 8 / 9 * M / Ma if r >= 0.2 else r / 2 + M / Ma)


# ---------------------------------------------------------------------------
# Concrete wall strip, 1 m wide: ACI 318 strength design
# ---------------------------------------------------------------------------
def concrete_strip(M: float, V: float, h: float, cover: float, fc: float, fy: float, As: Optional[float]) -> Dict[str, float]:
    """M, V service values per metre; cover to the bar center. Areas in m2/m, strengths in kPa."""
    d = h - cover
    if d <= 0.3 * h:
        raise InputError("The distance to the bar center is too large for this wall thickness.")
    Mu, Vu = LOAD_FACTOR * M, LOAD_FACTOR * V
    b1 = min(0.85, max(0.65, 0.85 - 0.05 * (fc - 27.58e3) / 6.895e3))

    def strength(a_s: float) -> float:
        a = a_s * fy / (0.85 * fc)
        c = a / b1
        if c >= d:
            return 0.0
        et, ey = 0.003 * (d - c) / c, fy / E_STEEL
        phi = min(0.9, max(0.65, 0.65 + 0.25 * (et - ey) / 0.003))
        return phi * a_s * fy * (d - a / 2) if et > ey else 0.0

    inner = d * d - 2 * Mu / (0.9 * 0.85 * fc)
    need = math.inf if inner <= 0 else 0.85 * fc / fy * (d - math.sqrt(inner))
    if math.isfinite(need) and strength(need) < 0.999 * Mu:
        need = math.inf  # the section would crush before the steel yields enough: thicker wall
    least = 0.0018 * h
    used = As if As else max(least, need if math.isfinite(need) else least)
    size = min(1.0, math.sqrt(2 / (1 + d / 0.254)))
    root = math.sqrt(min(fc, 68.95e3) / 6.894757)  # sqrt(f'c) in psi units
    Vn = min(8 * size * (used / d) ** (1 / 3), 5.0) * root * 6.894757 * d
    return dict(d=d, Mu=Mu, Vu=Vu, need=need, least=least, used=used, Mn=strength(used), Vn=0.75 * Vn)


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def _depths(r: Reader, H: float) -> List[float]:
    raw = r.data.get("supports")
    parts = raw if isinstance(raw, (list, tuple)) else str(raw or "").replace(";", ",").replace("\n", ",").split(",")
    parts = [p for p in parts if str(p).strip()]
    if not parts:
        raise InputError("Enter the depth of each support level, for example 2.5, 5.5, 8.")
    if len(parts) > MAX_LEVELS:
        raise InputError(f"At most {MAX_LEVELS} support levels are supported.")
    row = Reader({str(i): (p.strip() if isinstance(p, str) else p) for i, p in enumerate(parts)}, r.units)
    d = [row.num(str(i), f"Support level {i + 1} depth", "length", lo=0) for i in range(len(parts))]
    if any(b - a < 0.3 for a, b in zip(d[:-1], d[1:])):
        raise InputError("List the support depths from top to bottom, at least 0.3 m (1 ft) apart.")
    if H - d[-1] < 0.3:
        raise InputError("The lowest support must be at least 0.3 m (1 ft) above the excavation bottom.")
    return d


def analyse(data: Dict[str, Any]) -> Report:
    pre = Reader(data)
    H = pre.num("de", "Excavation depth", "length", positive=True, hi=100)
    L = pre.num("dl", "Wall length", "length", positive=True, hi=150)
    if L <= H:
        raise InputError("Wall length must be greater than the excavation depth.")
    water = pre.opt("water_depth", "Water depth behind the wall", "length", lo=0)
    level = H if water is None else water
    back = lambda v: gc.from_si(v, "length", pre.units)
    g, r = read_ground({**data, "dw_ret": back(level), "dw_exc": back(max(level, H)), "water_mode": "static-no-seepage", "strips": [],
                        "ka_method": "Rankine", "kp_method": "Rankine"}, supported=True)
    us = r.units
    d = _depths(r, H)
    anchors = r.choice("support", "Support type", ["anchor", "strut"], "anchor") == "anchor"
    s = r.num("spacing", "Horizontal spacing", "length", positive=True, hi=30)
    B = r.opt("width", "Excavation width", "length", positive=True)
    kq = r.opt("surcharge_k", "Surcharge factor K", "coef", lo=0, hi=1)
    env_choice = r.choice("envelope", "Pressure diagram", list(ENVELOPES), "auto")
    method = r.choice("load_method", "Load method", list(METHODS), "both")

    need = overall.read_use(r, "temporary", True)

    rep = Report("support-design", "Anchor and Strut Design", us)

    # -- pressure ----------------------------------------------------------
    ap = apparent_pressure(g, L, B, d[0], d[-1])
    envs = {("braced" if a["name"].startswith("Braced") else "anchored"): a for a in ap["rows"]}
    want = ("anchored" if anchors else "braced") if env_choice == "auto" else env_choice
    keys = list(envs) if want == "both" else [want if want in envs else next(iter(envs))]
    if want != "both" and want not in envs:
        rep.warnings.append("The anchored-wall pressure in this soft clay depends on the excavation width: enter the width. The braced diagram was used."
                            if ap.get("no_width") else "Sand and clay layers have only one diagram, the FHWA method for layered ground. It was used here.")
    if ap["N"] and ap["N"] > 4:
        rep.warnings.append("Soft to medium clay: check basal heave first (Supported Diaphragm Wall Depth tab). If heave governs, support loads can be higher than calculated here.")
    k_layer = [kq if kq is not None else (gc.rankine_ka(ly.phi) if ly.drained else 1.0) for ly in g.layers]
    tops = np.array([ly.top for ly in g.layers])

    def extra(z):
        i = np.clip(np.searchsorted(tops, z, side="right") - 1, 0, len(tops) - 1)
        sandy = np.array([ly.drained for ly in g.layers])[i]
        return np.where(sandy, np.clip(z - level, 0, None) * gc.GAMMA_W, 0.0), g.q * np.array(k_layer)[i] + g.lateral_extra

    solved: Dict[Tuple[str, str], Dict[str, Any]] = {}
    fields: Dict[str, Pressure] = {}
    for key, env in envs.items():
        zs, ps = zip(*env["pts"])
        inside = [(z + 1e-9 * i, v) for i, (z, v) in enumerate(zip(zs, ps))]  # keeps the jump of a rectangular diagram
        fn = lambda z, q=inside: np.interp(z, [a for a, _ in q], [b for _, b in q]) + sum(extra(z))
        fields[key] = Pressure(H, d, [*zs, *tops, level], fn)
        for m in ("tributary", "hinge"):
            solved[key, m] = fields[key].solve(m)
    used = [(k, m) for k in keys for m in (("tributary", "hinge") if method == "both" else (method,))]
    n = len(d)
    T = [max(solved[c]["T"][i] for c in used) for i in range(n)]
    lift = [str(i + 1) for i in range(n) if min(solved[c]["T"][i] for c in used) < 0]
    if lift:
        rep.warnings.append(f"The wall pulls away from support level {', '.join(lift)} because the support above it is deep below the ground surface. Raise the top support or change the depths.")
    T = [max(t, 0.0) for t in T]
    R = max(0.0, *(solved[c]["R"] for c in used))
    M = max(solved[c]["Mmax"] for c in used)
    V = max(solved[c]["Vmax"] for c in used)

    for lab, v, k in (("Excavation depth H", H, "length"), ("Wall length", L, "length"), ("Support type", "Ground anchors" if anchors else "Struts", "text"),
                      ("Horizontal spacing s", s, "length"), ("Surcharge q", g.q, "stress"), ("Pressure diagram", ENVELOPES[env_choice], "text"),
                      ("Load method", METHODS[method], "text")):
        rep.input(lab, v, k)
    rep.input("Support depths", ", ".join(gc.show_text(x, "length", us) for x in d), "text")
    rep.input("Water depth behind the wall", "none above the bottom" if level >= H else level, "text" if level >= H else "length")
    rep.table("Soil layers", [("Layer", "text"), ("Drainage", "text"), ("Top", "length"), ("Bottom", "length"), ("γ", "gamma"), ("φ'", "angle"), ("Su", "stress"), ("Surcharge factor K", "factor")],
              [[ly.code, "D" if ly.drained else "U", ly.top, ly.bot, ly.gamma, ly.phi if ly.drained else "-", "-" if ly.drained else ly.su, k] for ly, k in zip(g.layers, k_layer)])

    name = lambda c: f"{'Braced' if c[0] == 'braced' else 'Anchored'}, {c[1]}"
    for i in range(n):
        rep.value(f"Horizontal load, level {i + 1}", T[i], "force_m", f"At {gc.show_text(d[i], 'length', us)}")
    rep.value("Reaction at the excavation bottom", R, "force_m", "The soil in front of the wall must carry it")
    rep.value("Largest wall moment", M, "moment_m")
    rep.value("Largest wall shear", V, "force_m")
    rep.table("Support loads by diagram and method", [("Level", "text"), ("Depth", "length"), *[(name(c), "force_m") for c in solved], ("Used", "force_m")],
              [[f"{i + 1}", d[i], *[solved[c]["T"][i] for c in solved], T[i]] for i in range(n)] + [["Bottom", H, *[solved[c]["R"] for c in solved], R]],
              note=f"Horizontal, per unit length of wall. Cut in {ap['kind']}. Water and surcharge are included.")
    rep.table("Wall moments by diagram and method", [("Position", "text"), *[(name(c), "moment_m") for c in solved]],
              [["At the top support", *[solved[c]["M1"] for c in solved]]] +
              [[f"Below level {i + 1}", *[solved[c]["spans"][i] for c in solved]] for i in range(n)],
              note="Tributary area: p·l²/10 between supports. Hinge: largest moment where shear is zero.")

    rep.rule("Support loads", "Apparent pressure diagram, plus water and surcharge", "FHWA GEC-4 §5.2; UFC 3-220-20 (2025) §4-8.3", False)
    # -- supports ----------------------------------------------------------
    if anchors:
        geo = _anchors(rep, r, g, H, d, s, T)
    else:
        geo = _struts(rep, r, d, s, T)
    wale = _wale(rep, r, s, T)
    wall = _wall(rep, r, M, V, fields, solved, used, s)

    _draw_section(rep, g, H, L, d, s, level, geo, anchors, envs[keys[0]], fields[keys[0]], extra)
    _draw_loads(rep, d, solved, T, R)
    _draw_wall(rep, H, d, fields, solved, used, wall)
    if anchors:
        _draw_bond(rep, geo)
    else:
        _draw_strut(rep, geo)

    if H < 6.1:
        rep.notes.append("The pressure diagrams come from cuts deeper than about 6 m (20 ft). For a shallower cut compare them with the active pressure.")
    rep.notes += [
        "The diagrams describe the finished excavation. Check each construction stage too: digging below a level before its support is in place, and removing struts, can give higher loads.",
        "Soil on the retained side is level. Loads are service loads, not factored, except in the concrete wall check.",
        "Wall depth, toe kick-out and basal heave are in the Supported Diaphragm Wall Depth tab.",
        "Not designed here: connections, bearing plates, stiffeners, welds, corner struts, lagging, corrosion protection.",
    ]
    if any(not ly.drained for ly in g.layers):
        rep.notes.append("Clay (U) layers use total stress: water pressure is not added in them.")
    if L > g.layers[-1].bot + 1e-6:
        rep.warnings.append("The wall is deeper than the last soil layer; that layer was extended downwards.")
    held = [dict(x=0.0, y=H - x["z"], T=x["load"] / s, free=x["free"], bond=x["bond"], inc=geo["inc"]) for x in geo["rows"]] if anchors else []
    overall.excavation_check(rep, g, L, need, B, held, not anchors, water is not None)
    if held and need:
        rep.notes.append("Overall stability: an anchor counts in full where the slip surface crosses its free length, partly in its bond length, and not at all behind it. The anchor load is not divided by FS.")
    gc.excavation_safety(rep, H)
    rep.refs += ["apparent-pressure", "support-loads", "ground-anchor" if anchors else "strut-design", "wale-wall-section", "osha-excavation"]
    rep.raw.update(T=T, R=R, M=M, V=V, solved=solved, envelopes=envs, supports=geo, wale=wale, wall=wall)
    return rep


# ---------------------------------------------------------------------------
# Ground anchors
# ---------------------------------------------------------------------------
def _anchors(rep: Report, r: Reader, g, H: float, d: List[float], s: float, T: List[float]) -> Dict[str, Any]:
    us = rep.units
    inc = r.num("inclination", "Anchor inclination", "angle", 15, lo=5, hi=45)
    ground = r.choice("bond_ground", "Ground at the bond length", [*TRANSFER, "own_load", "own_stress"], "s_medium")
    hole = r.num("hole", "Drill hole diameter", "settlement", 150, lo=50, hi=1000) / 1000
    if ground == "own_load":
        label, q, rock = "Your own load transfer", r.num("own_transfer", "Ultimate load transfer", "force_m", positive=True), False
    elif ground == "own_stress":
        label, q, rock = "Your own bond stress", r.num("own_bond", "Ultimate bond stress", "stress", positive=True) * math.pi * hole, False
    else:
        label, q, rock = TRANSFER[ground]
    fs = rep.at_least("Bond FS", r.num("bond_fs", "Required FS, bond", "factor", 3.0 if rock else 2.0, lo=1, hi=5), 3.0 if rock else 2.0, "FHWA GEC-4 §5.3.6")
    strand = r.choice("tendon", "Tendon", ["strand", "bar"], "strand") == "strand"
    test = float(r.choice("test_load", "Test load", ["1.33", "1.5"], "1.33"))
    free_in = r.opt("free_length", "Free length", "length", positive=True)
    bond_in = r.opt("bond_length", "Bond length", "length", positive=True)
    limit = r.opt("property_line", "Distance to the property line", "length", positive=True)
    phi = sum((ly.phi if ly.drained else 0.0) * max(0.0, min(ly.bot if ly is not g.layers[-1] else math.inf, H) - ly.top) for ly in g.layers) / H
    plane = r.num("plane_angle", "Failure plane angle", "angle", 45 + phi / 2, lo=30, hi=80)

    i, a = math.radians(inc), math.radians(plane)
    share = min(0.6, 0.8 / test)
    behind = max(H / 5, 1.5)
    least_free = 4.5 if strand else 3.05
    least_bond, most_bond = (3.0, 10.0) if rock else (4.5, 12.0)
    rows = []
    for z, t in zip(d, T):
        load = t * s / math.cos(i)
        to_plane = (H - z) * math.cos(a) / math.sin(a + i)
        need_bond = fs * load / q
        bond = bond_in or max(need_bond, least_bond)
        need_free = max(least_free, to_plane + behind)
        if not rock:
            need_free = max(need_free, (MIN_OVERBURDEN - z) / math.sin(i) - bond / 2)
        free = free_in or need_free
        rows.append(dict(z=z, load=load, vertical=load * math.sin(i), to_plane=to_plane, need_bond=need_bond, bond=bond, need_free=need_free, free=free,
                         cover=z + (free + bond / 2) * math.sin(i), reach=(free + bond) * math.cos(i), fs=q * bond / load if load > 0 else math.inf))
    top = max(x["load"] for x in rows)
    if strand:
        count = r.opt("strands", "Number of strands", "count", lo=1, hi=60)
        count = int(round(count)) if count else min(60, max(1, math.ceil(top / (share * STRAND) - 1e-9)))
        ultimate, tendon = count * STRAND, f"{count} strand{'s' if count > 1 else ''}, 15 mm (0.6 in), Grade 270"
    else:
        size = r.choice("bar", "Bar size", ["auto", *BARS], "auto")
        if size == "auto":
            size = next((k for k, v in BARS.items() if share * v >= top - 1e-9), "64")
        ultimate, tendon = BARS[size], f"{size} mm bar, Grade 150"

    rep.input("Anchor inclination", inc, "angle")
    rep.input("Ground at the bond length", label, "text")
    rep.input("Ultimate load transfer", q, "force_m")
    rep.input("Tendon", tendon, "text")
    rep.input("Failure plane angle from horizontal", plane, "angle")
    if bond_in:
        rep.check("Bond between grout and ground, FS", min(x["fs"] for x in rows), fs, detail=f"{label}: {gc.show_text(q, 'force_m', us)} ultimate")
    rep.check("Bond length, longest", max(x["bond"] for x in rows), most_bond, "length", "<=", ("" if bond_in else "Needed length. ") + "A longer bond adds little load")
    rep.check("Tendon load / allowed load", top / (share * ultimate), 1.0, sense="<=", detail=f"{tendon}; allowed {share * 100:.0f}% of ultimate = {gc.show_text(share * ultimate, 'force', us)}")
    if free_in:
        worst = min(rows, key=lambda x: x["free"] - x["need_free"])
        rep.check("Free length, tightest level", worst["free"], worst["need_free"], "length", detail=f"Level at {gc.show_text(worst['z'], 'length', us)}")
    if not rock:
        rep.check("Soil cover above the bond center", min(x["cover"] for x in rows), MIN_OVERBURDEN, "length")
    rep.check("Horizontal anchor spacing", s, MIN_SPACING, "length", detail="Closer anchors weaken each other")
    if limit:
        rep.check("Anchor reach behind the wall", max(x["reach"] for x in rows), limit - 0.6, "length", "<=", "Stay 0.6 m (2 ft) inside the property line")
    rep.value("Anchor design load, largest", top, "force", f"Along the anchor, one every {gc.show_text(s, 'length', us)}")
    rep.value("Tendon", tendon, "text")
    rep.value("Longest anchor", max(x["free"] + x["bond"] for x in rows), "length", "Free length + bond length")
    rep.value("Test load", test * top, "force", f"{test:g} × design load")
    down = sum(x["vertical"] for x in rows) / s
    rep.value("Downward pull on the wall", down, "force_m", "Sum of all levels, per unit length")
    rep.table("Anchors", [("Level", "text"), ("Depth", "length"), ("Design load", "force"), ("Vertical part", "force"), ("Wall to failure plane", "length"), ("Free length needed", "length"),
                          ("Free length used", "length"), ("Bond length needed", "length"), ("Bond length used", "length"), ("Bond FS", "factor"), ("Reach behind wall", "length")],
              [[str(k + 1), x["z"], x["load"], x["vertical"], x["to_plane"], x["need_free"], x["free"], x["need_bond"], x["bond"], x["fs"], x["reach"]] for k, x in enumerate(rows)],
              note=f"Free length: past the failure plane by H/5 or 1.5 m (5 ft), at least {gc.show_text(least_free, 'length', us)}"
                   + ("" if rock else "; longer where needed for 4.5 m (15 ft) of soil above the bond center") + ".")
    compare = []
    for lab, v, rk in TRANSFER.values():
        if rk == rock:
            compare.append((lab, "GEC-4 Table 8" if rk else "GEC-4 Table 6", v, v))
    for lab, lo, hi, rk in BOND_STRESS:
        if rk == rock:
            compare.append((lab, "GEC-4 Table 7", lo * math.pi * hole, hi * math.pi * hole))
    rep.table("Bond length needed in other ground, for the largest anchor load",
              [("Ground", "text"), ("Source", "text"), ("Load transfer, low", "force_m"), ("Load transfer, high", "force_m"), ("Longest bond", "length"), ("Shortest bond", "length")],
              [[lab, src, lo, hi, fs * top / lo, fs * top / hi] for lab, src, lo, hi in compare],
              note=f"Bond stress × π × {gc.show_text(hole * 1000, 'settlement', us)} hole for Table 7. First estimates only.")
    rep.rule("Anchor bond", f"FS {3 if rock else 2} or more on the ultimate bond", "FHWA GEC-4 §5.3.6", False)
    rep.rule("Tendon", "Design load ≤ 60%, lock-off ≤ 70%, test load ≤ 80% of ultimate strength", "FHWA GEC-4 §5.3.8", False)
    rep.warnings.append("Bond values are for a first design. The bond must be proven on site: test every anchor to 125% to 133% of its design load or more, then lock it off (UFC 3-220-20 §5-5.2).")
    if top > share * (60 * STRAND if strand else BARS["64"]):
        rep.warnings.append("The anchor load is above the largest tendon in the list. Reduce the spacing or add a level.")
    if not rock and any(ly.su < 50 and ly.top < H * 1.5 for ly in g.layers if not ly.drained):
        rep.warnings.append("Soft clay is present. Do not place the bond length in soft clay: anchors creep there.")
    rep.notes += [f"The failure plane starts at the excavation bottom at {plane:.1f}° from horizontal" + (" (45° + average φ'/2)." if r.data.get("plane_angle") in (None, "") else "."),
                  "The wall and its tip must carry the downward pull of the anchors. That is not checked here.",
                  "Permanent anchors need corrosion protection; Class I is usual (UFC 3-220-20 §5-5.2)."]
    return dict(rows=rows, top=top, fs=fs, q=q, label=label, rock=rock, inc=i, plane=a, behind=behind, compare=compare, most=most_bond, share=share, ultimate=ultimate, down=down)


# ---------------------------------------------------------------------------
# Struts
# ---------------------------------------------------------------------------
def _struts(rep: Report, r: Reader, d: List[float], s: float, T: List[float]) -> Dict[str, Any]:
    us = rep.units
    pipe = r.choice("strut_shape", "Strut section", ["pipe", "w"], "pipe") == "pipe"
    mm = lambda k, lab: r.num(k, lab, "settlement", positive=True, hi=3000) / 1000
    sec = Pipe(mm("strut_d", "Strut diameter / depth"), mm("strut_t", "Pipe wall thickness")) if pipe else \
        WShape(mm("strut_d", "Strut diameter / depth"), mm("strut_bf", "Flange width"), mm("strut_tf", "Flange thickness"), mm("strut_tw", "Web thickness"))
    Fy = r.num("strut_fy", "Strut yield stress Fy", "steel", 248, lo=150, hi=700) * 1000
    Lx = r.num("strut_length", "Strut length", "length", positive=True, hi=150)
    Lv = r.num("unbraced_vertical", "Unbraced length, up and down", "length", Lx, positive=True, hi=150)
    Ly = r.num("unbraced_side", "Unbraced length, sideways", "length", Lx, positive=True, hi=150)
    if max(Lv, Ly) > Lx + 1e-9:
        raise InputError("An unbraced length cannot be longer than the strut.")
    skew = math.radians(r.num("strut_angle", "Angle of the strut", "angle", 0, lo=0, hi=60))
    w = sec.A * STEEL_WEIGHT + r.num("strut_load", "Extra vertical load on the strut", "force_m", 0, lo=0)
    e = r.num("eccentricity", "Load eccentricity", "settlement", 0, lo=0, hi=2000) / 1000
    heat = r.num("temperature", "Temperature rise", "temperature", 0, lo=0, hi=60)
    hold = r.num("restraint", "Restraint of the strut ends", "coef", 1.0, lo=0, hi=1)
    Nt = hold * THERMAL * heat * E_STEEL * sec.A
    rows = []
    for z, t in zip(d, T):
        N = t * s / math.cos(skew)
        rows.append(dict(z=z, soil=N, N=N + Nt, **strut_use(sec, Fy, N + Nt, Lv, Ly, w, e)))
    worst = max(rows, key=lambda x: x["use"])
    slender = max(Lv / sec.rx, Ly / sec.ry)
    size = (f"Pipe {gc.show_text(sec.D * 1000, 'settlement', us)} × {gc.show_text(sec.t * 1000, 'settlement', us)}" if pipe else
            f"W shape, depth {gc.show_text(sec.d * 1000, 'settlement', us)}")
    rep.input("Strut section", size, "text")
    rep.input("Strut yield stress Fy", Fy / 1000, "steel")
    rep.input("Strut length", Lx, "length")
    rep.input("Unbraced length, up and down / sideways", f"{gc.show_text(Lv, 'length', us)} / {gc.show_text(Ly, 'length', us)}", "text")
    rep.input("Load eccentricity", e * 1000, "settlement")
    rep.input("Temperature rise", heat, "temperature")
    rep.check("Strut: compression with bending", worst["use"], 1.0, sense="<=", detail=f"Level at {gc.show_text(worst['z'], 'length', us)}: {gc.show_text(worst['N'], 'force', us)} of {gc.show_text(worst['Pa'], 'force', us)} allowed in pure compression")
    rep.check("Strut slenderness L/r", slender, 200, sense="<=", detail="Recommended limit for compression members")
    rep.value("Largest strut load", max(x["N"] for x in rows), "force", f"One strut every {gc.show_text(s, 'length', us)}")
    rep.value("Allowed compression", worst["Pa"], "force", "Nominal strength / 1.67")
    if Nt:
        rep.value("Load from temperature", Nt, "force", "Included in the strut load")
    rep.table("Struts", [("Level", "text"), ("Depth", "length"), ("From the wall", "force"), ("With temperature", "force"), ("Allowed compression", "force"), ("Moment", "moment"), ("Allowed moment", "moment"), ("Use (≤ 1)", "factor")],
              [[str(k + 1), x["z"], x["soil"], x["N"], x["Pa"], x["M"], x["Ma"], x["use"]] for k, x in enumerate(rows)],
              note="Moment from own weight, extra vertical load and eccentricity, enlarged for the axial load.")
    rep.rule("Struts", "Allowable strength: compression, bending and both together", "AISC 360 Chapters E, F and H (ASD)", False)
    rep.notes += ["Strut ends are taken as pinned. Unbraced lengths need real bracing at those points.",
                  "No stress increase for short-term use is taken for struts (Caltrans Trenching and Shoring Manual §6-4)."]
    if not heat:
        rep.warnings.append("No temperature load was entered. Struts in the sun can take a clearly higher load: enter a temperature rise.")
    if not e:
        rep.warnings.append("The strut load is taken at the center of the section. Enter an eccentricity if the wale or its seat can push it off center.")
    if math.degrees(skew) > 1:
        rep.notes.append("Angled struts also push along the wall or upwards at the wale; that force needs its own support.")
    return dict(rows=rows, sec=sec, Fy=Fy, Lv=Lv, Ly=Ly, w=w, e=e, worst=worst, Nt=Nt, length=Lx)


# ---------------------------------------------------------------------------
# Wale and wall
# ---------------------------------------------------------------------------
def _wale(rep: Report, r: Reader, s: float, T: List[float]) -> Optional[Dict[str, float]]:
    if r.choice("wale", "Wale", ["steel", "none"], "none") == "none":
        rep.notes.append("No wale is checked: each support is taken to hold the wall or pile directly. The wall must spread the load between supports.")
        return None
    long = r.choice("wale_spans", "Wale spans", ["continuous", "simple"], "continuous") == "continuous"
    Fy = r.num("wale_fy", "Wale yield stress Fy", "steel", 248, lo=150, hi=700) * 1000
    S = r.opt("wale_s", "Wale section modulus", "section", positive=True)
    Aw = r.opt("wale_aw", "Wale web area", "steel_area", positive=True)
    w = max(T)
    M, V = w * s * s / (10 if long else 8), w * s * (0.6 if long else 0.5)
    need = M / (FB * Fy)
    rep.input("Wale spans", "Three or more" if long else "One or two (simple)", "text")
    rep.input("Wale yield stress Fy", Fy / 1000, "steel")
    rep.check("Wale bending stress / allowed", None if S is None else need / (S * 1e-6), 1.0, sense="<=",
              detail="Enter the section modulus to check it" if S is None else "Allowed stress 0.55·Fy")
    if Aw:
        rep.check("Wale shear stress / allowed", V / (Aw * 1e-4) / (0.4 * Fy), 1.0, sense="<=", detail="Allowed stress 0.4·Fy")
    rep.value("Wale section modulus needed", need * 1e6, "section", f"Moment {gc.show_text(M, 'moment', rep.units)}, shear {gc.show_text(V, 'force', rep.units)}")
    rep.rule("Wale", f"Moment w·s²/{10 if long else 8}, stress ≤ 0.55·Fy", "FHWA GEC-4 §5.4.1, §5.4.3", False)
    return dict(M=M, V=V, need=need)


def _wall(rep: Report, r: Reader, M: float, V: float, fields, solved, used, s: float) -> Dict[str, float]:
    us = rep.units
    kind = r.choice("wall", "Wall", ["sheet", "soldier", "concrete"], "sheet")
    if kind == "concrete":
        h = r.num("wall_thickness", "Wall thickness", "length", positive=True, hi=5)
        cover = r.num("wall_cover", "Wall face to bar center", "settlement", 90, lo=20, hi=500) / 1000
        fc, fy = r.num("wall_fc", "Concrete strength f'c", "steel", 28, lo=15, hi=100) * 1000, r.num("wall_rebar_fy", "Bar yield stress fy", "steel", 420, lo=200, hi=700) * 1000
        As = r.opt("wall_as", "Vertical steel area", "steel_area_run", positive=True)
        away = max(fields[k].shear_away(solved[k, m], h - cover) for k, m in used)
        c = concrete_strip(M, away, h, cover, fc, fy, As * 1e-4 if As else None)
        rep.input("Wall", f"Concrete, {gc.show_text(h, 'length', us)} thick", "text")
        rep.input("f'c / fy", f"{gc.show_text(fc / 1000, 'steel', us)} / {gc.show_text(fy / 1000, 'steel', us)}", "text")
        thin = not math.isfinite(c["need"])
        if thin:
            rep.warnings.append("The wall is too thin for its moment, whatever the steel. Use a thicker wall, or add a support level.")
        rep.check("Concrete wall: Mu / φMn", c["Mu"] / c["Mn"] if c["Mn"] > 0 else math.inf, 1.0, sense="<=",
                  detail=f"With {'your' if As else 'the needed'} vertical steel, {gc.show_text(c['used'] * 1e4, 'steel_area_run', us)} on each face")
        if As:
            rep.check("Vertical steel, minimum", As, c["least"] * 1e4, "steel_area_run", detail="0.0018 × gross area")
        rep.check("Concrete wall: Vu / φVc", c["Vu"] / c["Vn"], 1.0, sense="<=", detail="Without stirrups, at one effective depth from the support")
        if not thin:
            rep.value("Vertical steel needed, each face", max(c["need"], c["least"]) * 1e4, "steel_area_run", "Moment or minimum steel, whichever is larger")
        rep.rule("Concrete wall", "Strength design with load factor 1.6", "ACI 318", False)
        rep.notes.append("Concrete wall: the same steel is assumed on both faces, and all lateral load gets the factor 1.6. Crack width, bar cutoff and joints are not checked.")
        return dict(kind=kind, **c)
    Fy = r.num("wall_fy", "Wall steel yield stress Fy", "steel", 345, lo=150, hi=700) * 1000
    if kind == "sheet":
        S, each, unit = r.opt("wall_s", "Section modulus per unit length", "section_m", positive=True), 1.0, "section_m"
        text = "Sheet pile"
    else:
        each = r.num("pile_spacing", "Soldier pile spacing", "length", s, positive=True, hi=10)
        S, unit = r.opt("pile_s", "Section modulus of one pile", "section", positive=True), "section"
        text = f"Soldier piles every {gc.show_text(each, 'length', us)}"
    need = M * each / (FB * Fy) * 1e6
    rep.input("Wall", text, "text")
    rep.input("Wall steel yield stress Fy", Fy / 1000, "steel")
    rep.check("Wall bending stress / allowed", None if S is None else need / S, 1.0, sense="<=", detail="Enter the section modulus to check it" if S is None else f"{text}; allowed stress 0.55·Fy")
    rep.value("Wall section modulus needed", need, unit, "One pile" if kind == "soldier" else "Per unit length of wall")
    rep.rule("Steel wall", "Bending stress ≤ 0.55·Fy", "FHWA GEC-4 §5.4.1", False)
    rep.notes.append("Steel wall: GEC-4 allows 20% more stress for temporary walls between supports. That increase is not used here.")
    return dict(kind=kind, need=need, allowed=None if S is None else S * 1e-6 * FB * Fy / each)


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_section(rep: Report, g, H: float, L: float, d, s, level, geo, anchors: bool, env, field: Pressure, extra) -> None:
    us = rep.units
    u, f = (lambda v: gc.from_si(v, "length", us)), (lambda v, k: gc.show_text(v, k, us))
    reach = max(x["reach"] for x in geo["rows"]) * 1.08 if anchors else 0.75 * H
    left = 0.35 * H if anchors else 0.75 * H
    deep = max([1.08 * L] + ([1.05 * (x["z"] + (x["free"] + x["bond"]) * math.sin(geo["inc"])) for x in geo["rows"]] if anchors else []))
    fig, ax = gc.new_figure(12.5, 6.2, 2, (1.75, 1))
    a = ax[0]
    for i, ly in enumerate(g.layers):
        bot = deep if i == len(g.layers) - 1 else min(ly.bot, deep)
        if ly.top >= deep:
            break
        col = gc.C_SAND if ly.drained else gc.C_CLAY
        a.fill_between([0, u(reach)], u(ly.top), u(bot), color=col, lw=0)
        if bot > H:
            a.fill_between([-u(left), 0], u(max(ly.top, H)), u(bot), color=col, lw=0)
        if bot < deep:
            a.plot([0, u(reach)], [u(bot)] * 2, color="#a08c6c", lw=0.8)
        a.text(u(reach) * 0.985, u(ly.top) + 0.012 * u(deep), f"{ly.code}  " + (f"φ'={ly.phi:g}°" if ly.drained else f"Su={f(ly.su, 'stress')}"), fontsize=8.5, ha="right", va="top", zorder=6)
    a.plot([0, u(reach)], [0, 0], color=gc.INK, lw=1.6)
    a.plot([-u(left), 0], [u(H)] * 2, color=gc.INK, lw=1.6)
    a.plot([0, 0], [0, u(L)], color=gc.INK, lw=5, solid_capstyle="butt", zorder=5)
    if level < H:
        a.plot([0, u(reach)], [u(level)] * 2, color=gc.C_WATER, lw=1.5, ls=(0, (6, 3)))
        a.text(u(reach) * 0.02, u(level) - 0.006 * u(deep), f"water {f(level, 'length')}", fontsize=8.5, va="bottom", ha="left", bbox=gc.label_box())
    if anchors:
        x1 = H / math.tan(geo["plane"])
        a.plot([0, u(x1)], [u(H), 0], color=gc.C_WARN, lw=1.5, ls=(0, (5, 3)), zorder=4, label="Failure plane")
        for k, x in enumerate(geo["rows"]):
            c, sn = math.cos(geo["inc"]), math.sin(geo["inc"])
            p1, p2 = (x["free"] * c, x["z"] + x["free"] * sn), ((x["free"] + x["bond"]) * c, x["z"] + (x["free"] + x["bond"]) * sn)
            a.plot([0, u(p1[0])], [u(x["z"]), u(p1[1])], color=gc.INK, lw=1.8, zorder=6, label="Free length" if k == 0 else None)
            a.plot([u(p1[0]), u(p2[0])], [u(p1[1]), u(p2[1])], color=gc.C_PASSIVE, lw=6, solid_capstyle="butt", zorder=6, label="Bond length" if k == 0 else None)
            a.text(-0.02 * u(reach), u(x["z"]), f"{f(x['load'], 'force')}", fontsize=8.5, ha="right", va="center", bbox=gc.label_box(), zorder=7)
        a.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.02), ncol=3)
    else:
        for x in geo["rows"]:
            a.plot([-u(left), 0], [u(x["z"])] * 2, color=gc.MUTED, lw=6, solid_capstyle="butt")
            a.text(-u(left) * 0.5, u(x["z"]) - 0.012 * u(deep), f(x["N"], "force"), fontsize=8.5, ha="center", va="bottom", bbox=gc.label_box())
    a.text(-u(left) * 0.96, u(H) + 0.012 * u(deep), f"H = {f(H, 'length')}", fontsize=8.5, va="top")
    a.set_xlim(-u(left), u(reach))
    a.set_ylim(u(deep), -0.05 * u(deep))
    a.set_aspect("equal", adjustable="box")
    a.set_xticks([])
    a.spines["bottom"].set_visible(False)
    a.set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    a.set_title(f"Section, load of one {'anchor' if anchors else 'strut'}", fontsize=10.5, loc="left", fontweight="bold")

    b = ax[1]
    z = field.z
    w, q = extra(z)
    soil = field.p - w - q
    k = gc.from_si(1.0, "stress", us)
    base = np.zeros_like(z)
    for part, col, lab in ((soil, gc.C_ACTIVE, "Soil"), (w, gc.C_WATER, "Water"), (q, gc.MUTED, "Surcharge")):
        if part.max() > 1e-9:
            b.fill_betweenx(u(1.0) * z, k * base, k * (base + part), color=col, alpha=0.45, lw=0, label=lab)
            base = base + part
    b.plot(k * field.p, u(1.0) * z, color=gc.INK, lw=1.8)
    for x in d:
        b.annotate("", (0, u(x)), (-0.13 * k * field.p.max(), u(x)), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1.6))
    b.set_xlim(-0.14 * k * field.p.max(), 1.1 * k * field.p.max())
    b.set_ylim(u(H), 0)
    b.grid(color=gc.GRID, lw=0.8)
    b.set_axisbelow(True)
    b.set_xlabel(f"Pressure ({gc.unit_label('stress', us)})")
    b.set_title(env["name"], fontsize=10.5, loc="left", fontweight="bold")
    b.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.1), ncol=3)
    fig.tight_layout()
    rep.figure("Supports and design pressure", fig, "Pressure diagram: " + env["source"] + ".")


# color = pressure diagram, light or dark = method
CASE_COLORS = {("braced", "tributary"): "#8fc0f2", ("braced", "hinge"): "#1c5fae", ("anchored", "tributary"): "#fab88f", ("anchored", "hinge"): "#c4521a"}


def _case_label(c) -> str:
    return f"{'Braced' if c[0] == 'braced' else 'Anchored'} diagram, {'hinge' if c[1] == 'hinge' else 'tributary area'}"


def _draw_loads(rep: Report, d, solved, T, R) -> None:
    us, n = rep.units, len(d)
    k = gc.from_si(1.0, "force_m", us)
    fig, a = gc.new_figure(9.5, 1.9 + 0.75 * (n + 1))
    y = np.arange(n + 1)
    h = 0.8 / len(solved)
    for j, (c, v) in enumerate(solved.items()):
        a.barh(y - 0.4 + h * (j + 0.5), [k * x for x in [*v["T"], v["R"]]], h * 0.9, color=CASE_COLORS[c], label=_case_label(c))
    for i, v in enumerate([*T, R]):
        a.plot([k * v] * 2, [i - 0.44, i + 0.44], color=gc.INK, lw=2, label="Used" if i == 0 else None)
        a.text(0.995, i, gc.show_text(v, "force_m", us), transform=a.get_yaxis_transform(), fontsize=9.5, ha="right", va="center", fontweight="bold")
    a.set_yticks(y, [f"Level {i + 1}\n{gc.show_text(x, 'length', us)}" for i, x in enumerate(d)] + ["Excavation\nbottom"])
    a.invert_yaxis()
    a.axvline(0, color=gc.INK, lw=1)
    a.set_xlim(min(0, 1.05 * k * min(min(*v["T"], v["R"]) for v in solved.values())), 1.2 * k * max(max(max(v["T"]), v["R"]) for v in solved.values()))
    a.grid(axis="x", color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel(f"Horizontal load ({gc.unit_label('force_m', us)})")
    a.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.45, -0.9 / (1.9 + 0.75 * (n + 1))), ncol=3)
    fig.tight_layout()
    rep.figure("Support loads by method", fig)


def _draw_wall(rep: Report, H, d, fields, solved, used, wall) -> None:
    us = rep.units
    u, kv, km = gc.from_si(1.0, "length", us), gc.from_si(1.0, "force_m", us), gc.from_si(1.0, "moment_m", us)
    fig, ax = gc.new_figure(10.5, 5.2, 2)
    for c in used:
        v, e = solved[c], fields[c[0]].edges
        zz = np.repeat(e, 2)
        ax[0].plot(kv * np.column_stack([v["V"], v["V_after"]]).ravel(), u * zz, color=CASE_COLORS[c], lw=2, label=_case_label(c))
        if c[1] == "hinge" or len(d) == 1:
            ax[1].plot(km * v["M"], u * e, color=CASE_COLORS[c], lw=2, label=_case_label(c))
        else:
            ends = [*d, H]
            top = e <= d[0] + 1e-9
            ax[1].plot(km * v["M"][top], u * e[top], color=CASE_COLORS[c], lw=2)
            for i, m in enumerate(v["spans"]):
                ax[1].plot([-km * m] * 2, [u * ends[i], u * ends[i + 1]], color=CASE_COLORS[c], lw=2, ls=(0, (4, 2)), label=_case_label(c) + ", p·l²/10" if i == 0 else None)
    if wall.get("allowed"):
        for sign in (-1, 1):
            ax[1].axvline(sign * km * wall["allowed"], color=gc.C_WARN, lw=1.5, ls=(0, (5, 3)), label="Allowed moment" if sign == 1 else None)
    for a, lab in ((ax[0], f"Shear ({gc.unit_label('force_m', us)})"), (ax[1], f"Moment ({gc.unit_label('moment_m', us)})")):
        a.axvline(0, color=gc.INK, lw=1)
        for x in d:
            a.axhline(u * x, color=gc.MUTED, lw=0.9, ls=(0, (2, 2)))
        a.set_ylim(u * H, 0)
        a.set_xlabel(lab)
        a.grid(color=gc.GRID, lw=0.8)
        a.set_axisbelow(True)
        a.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.12))
    ax[0].set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    fig.tight_layout()
    rep.figure("Wall shear and moment", fig, "Per unit length of wall. Positive moment: tension on the soil side. Dotted lines: support levels.")


def _draw_bond(rep: Report, geo) -> None:
    us = rep.units
    u = lambda v: gc.from_si(v, "length", us)
    rows = [x for x in geo["compare"]]
    need = [(lab, geo["fs"] * geo["top"] / hi, geo["fs"] * geo["top"] / lo, src) for lab, src, lo, hi in rows]
    cap = 2.5 * geo["most"]
    fig, a = gc.new_figure(10.5, 1.5 + 0.29 * len(need))
    for i, (lab, lo, hi, src) in enumerate(need):
        if lo > cap:
            a.text(u(cap) * 0.99, i, f"more than {gc.show_text(cap, 'length', us)}", fontsize=8.5, ha="right", va="center")
        elif hi - lo < 1e-9:
            a.plot([u(lo)], [i], "o", ms=8, color=gc.C_WATER, zorder=4)
        else:
            a.barh(i, u(min(hi, cap)) - u(lo), 0.42, left=u(lo), color=gc.C_PASSIVE)
    a.plot([], [], "o", ms=8, color=gc.C_WATER, label="Load per length (Table 8)" if geo["rock"] else "Load per length (Table 6)")
    a.barh([0], [0], color=gc.C_PASSIVE, label="Bond stress range (Table 7)")
    a.axvline(u(geo["most"]), color=gc.C_WARN, lw=1.6, ls=(0, (5, 3)), label="Longest useful bond")
    a.axvline(u(geo["fs"] * geo["top"] / geo["q"]), color=gc.INK, lw=1.6, label="Needed with your ground")
    a.set_yticks(range(len(need)), [x[0] for x in need])
    a.set_ylim(len(need) - 0.4, -0.6)
    a.set_xlim(0, u(cap))
    a.grid(axis="x", color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel(f"Bond length needed for {gc.show_text(geo['top'], 'force', us)}, FS {geo['fs']:g} ({gc.unit_label('length', us)})")
    a.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.3, -0.75 / (1.5 + 0.29 * len(need))), ncol=4)
    fig.tight_layout()
    rep.figure("Bond length by type of ground", fig, "Published first-design values, GEC-4 Tables 6 to 8. Field tests decide the final length.")


def _draw_strut(rep: Report, geo) -> None:
    us = rep.units
    u, k = gc.from_si(1.0, "length", us), gc.from_si(1.0, "force", us)
    ratio = geo["Lv"] / geo["Ly"]
    far = max(geo["Lv"], geo["Ly"])
    x = np.linspace(0.05, 1.6, 60) * far
    pure, both = [], []
    for v in x:
        lv, ly = (v, v / ratio) if ratio >= 1 else (v * ratio, v)
        pure.append(compression(geo["sec"], geo["Fy"], lv, ly) / OMEGA)
        lo, hi = 0.0, pure[-1]
        for _ in range(40):  # axial load at which the combined use is 1
            mid = 0.5 * (lo + hi)
            lo, hi = (mid, hi) if strut_use(geo["sec"], geo["Fy"], mid, lv, ly, geo["w"], geo["e"])["use"] <= 1 else (lo, mid)
        both.append(lo)
    fig, a = gc.new_figure(8.6, 4.8)
    a.plot(u * x, k * np.array(pure), color=gc.C_WATER, lw=2, label="Allowed, compression only")
    a.plot(u * x, k * np.array(both), color=gc.C_ACTIVE, lw=2, label="Allowed, with bending")
    for i, row in enumerate(geo["rows"]):
        a.plot([u * far], [k * row["N"]], "o", ms=9, color=gc.INK, mec="white", zorder=5, label="Strut loads, all levels" if i == 0 else None)
    a.set_ylim(0, 1.1 * k * max(max(pure), max(r_["N"] for r_ in geo["rows"])))
    a.set_xlim(0, u * x[-1])
    a.grid(color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel(f"Longer unbraced length ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Load of one strut ({gc.unit_label('force', us)})")
    a.legend(fontsize=9, frameon=True, facecolor="white", edgecolor="none", loc="upper right")
    fig.tight_layout()
    rep.figure("Strut capacity and unbraced length", fig, "Bracing that shortens the unbraced length raises the capacity.")
