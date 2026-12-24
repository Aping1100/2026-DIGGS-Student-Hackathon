"""
Pile foundation: axial compression and uplift, group action, settlement,
negative skin friction (downdrag) and lateral load.

analyse(data) -> Report.  All calculations are in kN, m, kPa.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
from geo_common import GAMMA_W, PA, InputError, Reader, Report

NQ_PHI = list(range(20, 46))
NQ_STAR = [12.4, 13.8, 15.5, 17.9, 21.4, 26, 29.5, 34, 39.7, 46.5, 56.7, 68.2, 81, 96, 115, 143, 168, 194, 231, 276, 346, 420, 525, 650, 780, 930]
ALPHA_X = [0.1, 0.2, 0.3, 0.4, 0.6, 0.8, 1.0, 1.2, 1.4, 1.6, 1.8, 2.0, 2.4, 2.8]
ALPHA_Y = [1.0, 0.92, 0.82, 0.74, 0.62, 0.54, 0.48, 0.42, 0.40, 0.38, 0.36, 0.35, 0.34, 0.34]
LAMBDA_X = [0, 5, 10, 15, 20, 25, 30, 35, 40, 50, 60, 70]
LAMBDA_Y = [0.5, 0.336, 0.245, 0.200, 0.173, 0.150, 0.136, 0.132, 0.127, 0.118, 0.113, 0.110]

INSTALL = {"driven-high": 1.4, "driven-low": 1.2, "bored": 1.0}  # K / Ko
UPLIFT_SAND = 2.0 / 3.0


@dataclass
class Soil:
    code: str
    top: float
    bot: float
    gamma: float
    sand: bool
    phi: float
    su: float
    ocr: float


@dataclass
class Pile:
    shape: str
    install: str
    D: float  # diameter, side, or equivalent width of an H section
    perimeter: float
    tip_area: float
    net_area: float
    inertia: float
    E: float  # kPa
    gamma: float


@dataclass
class Site:
    soils: List[Soil]
    wt: float
    head: float
    clay_method: str
    delta_ratio: float
    K: Optional[float]
    critical: bool = True

    def sigma_eff(self, z):
        z = np.asarray(z, float)
        s = np.zeros_like(z)
        for i, ly in enumerate(self.soils):
            bot = math.inf if i == len(self.soils) - 1 else ly.bot
            s = s + ly.gamma * np.clip(np.minimum(z, bot) - ly.top, 0.0, None)
        return s - GAMMA_W * np.clip(z - self.wt, 0.0, None)

    def soil_at(self, z: float) -> Soil:
        for ly in self.soils:
            if z < ly.bot - 1e-9:
                return ly
        return self.soils[-1]


def nq_star(phi: float) -> float:
    return 0.0 if phi < 1 else gc.interp(phi, [0.0] + NQ_PHI, [1.0] + NQ_STAR)


def alpha_factor(su: float) -> float:
    return gc.interp(su / PA, ALPHA_X, ALPHA_Y)


def lambda_factor(L: float) -> float:
    return gc.interp(L, LAMBDA_X, LAMBDA_Y)


def tip_resistance(site: Site, pile: Pile, z: float) -> Tuple[float, str]:
    ly = site.soil_at(z)
    if not ly.sand:
        return 9 * ly.su * pile.tip_area, f"Clay: 9·Su, Su = {ly.su:.1f} kPa"
    q = float(site.sigma_eff(np.array([z]))[0])
    nq = nq_star(ly.phi)
    unit = q * nq
    limit = 0.5 * PA * nq * math.tan(math.radians(ly.phi))
    how = "limit value governs" if unit > limit else "q'·Nq* governs"
    unit = min(unit, limit)
    if pile.install == "bored":
        unit /= 3.0
        how += "; ÷3 for bored pile"
    return unit * pile.tip_area, f"Sand: Nq* = {nq:.1f}, {how}"


def shaft_profile(site: Site, pile: Pile, L: float, dz: float = 0.05) -> Dict[str, np.ndarray]:
    """Unit shaft friction at the mid-points of thin slices from the pile head to its tip."""
    z0, z1 = site.head, site.head + L
    zc = 15 * pile.D
    cuts = {z0, z1, site.wt, zc}
    for ly in site.soils:
        cuts.update((ly.top, ly.bot))
    pts = sorted(c for c in cuts if z0 <= c <= z1)
    edges = [z0]
    for a, b in zip(pts[:-1], pts[1:]):
        if b - a > 1e-9:
            edges.extend(np.linspace(a, b, max(1, math.ceil((b - a) / dz)) + 1)[1:])
    edges = np.array(edges)
    z, h = 0.5 * (edges[1:] + edges[:-1]), np.diff(edges)
    sv = site.sigma_eff(z)
    svc = site.sigma_eff(np.minimum(z, zc)) if site.critical else sv
    f = np.zeros_like(z)
    layer = np.zeros(len(z), int)
    sand = np.zeros(len(z), bool)
    su = np.zeros_like(z)
    for i, ly in enumerate(site.soils):
        m = (z >= ly.top) & (z < (math.inf if i == len(site.soils) - 1 else ly.bot))
        layer[m], sand[m] = i, ly.sand
        if ly.sand:
            k0 = 1 - math.sin(math.radians(ly.phi))
            k = site.K if site.K is not None else k0 * INSTALL[pile.install]
            f[m] = k * svc[m] * math.tan(math.radians(ly.phi * site.delta_ratio))
        else:
            su[m] = ly.su
            if site.clay_method == "alpha":
                f[m] = alpha_factor(ly.su) * ly.su
            elif site.clay_method == "beta":
                p = math.radians(ly.phi)
                f[m] = (1 - math.sin(p)) * math.tan(p) * math.sqrt(ly.ocr) * sv[m]
    if site.clay_method == "lambda" and (~sand).any():
        m = ~sand
        f[m] = lambda_factor(L) * (float((sv[m] * h[m]).sum() / h[m].sum()) + 2 * float((su[m] * h[m]).sum() / h[m].sum()))
    return dict(z=z, h=h, f=f, layer=layer, sand=sand, su=su, sv=sv, edges=edges)


def capacity(site: Site, pile: Pile, L: float) -> Dict[str, Any]:
    s = shaft_profile(site, pile, L)
    Qs = float((s["f"] * s["h"]).sum() * pile.perimeter)
    Qp, how = tip_resistance(site, pile, site.head + L)
    return dict(Qs=Qs, Qp=Qp, Qu=Qs + Qp, how=how, s=s)


def group_block(site: Site, pile: Pile, L: float, n1: int, n2: int, d: float) -> Dict[str, float]:
    a, b = (n1 - 1) * d + pile.D, (n2 - 1) * d + pile.D
    Lg, Bg = max(a, b), min(a, b)
    s = shaft_profile(site, pile, L)
    unit = np.where(s["sand"], s["f"], s["su"])
    side = float((unit * s["h"]).sum() * 2 * (Lg + Bg))
    tip = site.soil_at(site.head + L)
    nc = min(9.0, 5 * (1 + 0.2 * Bg / Lg) * (1 + 0.2 * L / Bg))
    end = math.nan if tip.sand else Lg * Bg * tip.su * nc
    return dict(Lg=Lg, Bg=Bg, side=side, end=end, nc=nc, total=side + end)


def settlement(Qwp: float, Qws: float, L: float, pile: Pile, Es: float, mu: float, xi: float) -> Tuple[float, float, float]:
    s1 = (Qwp + xi * Qws) * L / (pile.net_area * pile.E)
    s2 = Qwp / pile.tip_area * pile.D / Es * (1 - mu ** 2) * 0.85
    iws = 2 + 0.35 * math.sqrt(L / pile.D)
    s3 = Qws / (pile.perimeter * L) * pile.D / Es * (1 - mu ** 2) * iws
    return s1, s2, s3


def downdrag(site: Site, pile: Pile, L: float, top: float, bottom: float, beta: float, end_bearing: bool) -> Dict[str, float]:
    """Neutral plane and drag force; unit negative friction is beta·σ'v."""
    tip = site.head + L
    top = max(top, site.head)
    z = np.linspace(top, tip, 4001)
    sv = site.sigma_eff(z)
    cum = np.concatenate([[0.0], np.cumsum(0.5 * (sv[1:] + sv[:-1]) * np.diff(z))])
    if end_bearing:
        zn = min(bottom, tip)
    else:  # floating pile: drag above balances friction below
        zn = min(float(np.interp(cum[-1] / 2, cum, z)), bottom)
    return dict(neutral=zn, Qn=float(np.interp(zn, z, cum)) * beta * pile.perimeter)


# ---------------------------------------------------------------------------
# Lateral load
# ---------------------------------------------------------------------------
def _root(fn, lo: float, hi: float) -> float:
    for _ in range(200):
        mid = 0.5 * (lo + hi)
        if fn(mid) > 0:
            hi = mid
        else:
            lo = mid
    return 0.5 * (lo + hi)


def broms(sand: bool, D: float, L: float, e: float, fixed: bool, gamma: float = 0, phi: float = 0, su: float = 0,
          My: Optional[float] = None) -> Dict[str, Any]:
    """Ultimate lateral load by Broms: every possible failure mode, smallest governs."""
    modes: List[Tuple[str, float]] = []
    if sand:
        r = gamma * D * gc.rankine_kp(phi)
        if fixed:
            modes.append(("Short pile: soil fails, pile moves without turning", 1.5 * r * L ** 2))
            if My:
                modes.append(("Intermediate: pile yields at the cap", (My + 0.5 * r * L ** 3) / L))
                modes.append(("Long pile: yields at the cap and below ground", _root(lambda H: H * 2 / 3 * 0.8165 * math.sqrt(H / r) - 2 * My, 0, 1e7)))
        else:
            modes.append(("Short pile: soil fails, pile rotates", 0.5 * r * L ** 3 / (e + L)))
            if My:
                modes.append(("Long pile: yields below ground", _root(lambda H: H * (e + 2 / 3 * 0.8165 * math.sqrt(H / r)) - My, 0, 1e7)))
    else:
        r = 9 * su * D
        free = L - 1.5 * D
        if free <= 0:
            raise InputError("The pile is too short for a lateral check in clay (length must exceed 1.5 diameters).")
        if fixed:
            modes.append(("Short pile: soil fails, pile moves without turning", r * free))
            if My:
                def mid(H):
                    f = H / r
                    return H * (1.5 * D + f / 2) - 2.25 * su * D * (free - f) ** 2 - My
                modes.append(("Intermediate: pile yields at the cap", _root(mid, 0, r * free)))
                modes.append(("Long pile: yields at the cap and below ground", _root(lambda H: H * (1.5 * D + H / r / 2) - 2 * My, 0, 1e7)))
        else:
            def short(H):
                f = H / r
                return H * (e + 1.5 * D + f / 2) - 2.25 * su * D * (free - f) ** 2
            modes.append(("Short pile: soil fails, pile rotates", _root(short, 0, r * free)))
            if My:
                modes.append(("Long pile: yields below ground", _root(lambda H: H * (e + 1.5 * D + H / r / 2) - My, 0, 1e7)))
    name, Hu = min(modes, key=lambda m: m[1])
    return dict(Hu=Hu, mode=name, modes=modes)


def elastic_lateral(EI: float, L: float, H: float, M: float, k, fixed: bool, n: int = 160) -> Dict[str, np.ndarray]:
    """Elastic beam on springs; k(z) in kN/m per metre of pile. Deflection is positive along H."""
    z = L * np.linspace(0, 1, n + 1) ** 1.4  # finer near the head
    K = np.zeros((2 * n + 2, 2 * n + 2))
    for i in range(n):
        h = z[i + 1] - z[i]
        ke = EI / h ** 3 * np.array([[12, 6 * h, -12, 6 * h], [6 * h, 4 * h * h, -6 * h, 2 * h * h],
                                     [-12, -6 * h, 12, -6 * h], [6 * h, 2 * h * h, -6 * h, 4 * h * h]])
        ks = k(0.5 * (z[i] + z[i + 1])) * h / 420 * np.array(
            [[156, 22 * h, 54, -13 * h], [22 * h, 4 * h * h, 13 * h, -3 * h * h],
             [54, 13 * h, 156, -22 * h], [-13 * h, -3 * h * h, -22 * h, 4 * h * h]])
        K[2 * i:2 * i + 4, 2 * i:2 * i + 4] += ke + ks
    F = np.zeros(2 * n + 2)
    F[0], F[1] = H, M
    if fixed:
        keep = np.array([i for i in range(2 * n + 2) if i != 1])
        u = np.zeros(2 * n + 2)
        u[keep] = np.linalg.solve(K[np.ix_(keep, keep)], F[keep])
    else:
        u = np.linalg.solve(K, F)
    y, th = u[0::2], u[1::2]
    mom = np.zeros(n + 1)
    for i in range(n):
        h = z[i + 1] - z[i]
        mom[i] = EI * (-6 * y[i] - 4 * h * th[i] + 6 * y[i + 1] - 2 * h * th[i + 1]) / h ** 2
    return dict(z=z, y=y, M=mom)


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def _read_pile(r: Reader) -> Pile:
    shape = r.choice("shape", "Pile section", ["circular", "square", "pipe", "h"], "circular")
    install = r.choice("install", "Installation", list(INSTALL), "driven-high")
    D = r.num("diameter", "Pile diameter / width", "length", positive=True, hi=5)
    steel = shape in ("pipe", "h")
    E = r.num("modulus", "Pile modulus E", "modulus", 200.0 if steel else 25.0, positive=True) * 1e6
    gamma = 78.5 if steel else 24.0
    if shape == "circular":
        a = math.pi * D * D / 4
        return Pile(shape, install, D, math.pi * D, a, a, math.pi * D ** 4 / 64, E, gamma)
    if shape == "square":
        return Pile(shape, install, D, 4 * D, D * D, D * D, D ** 4 / 12, E, gamma)
    if shape == "pipe":
        t = r.num("thickness", "Pipe wall thickness", "settlement", positive=True) / 1000
        if t >= D / 2:
            raise InputError("Pipe wall thickness must be less than half of the diameter.")
        di = D - 2 * t
        return Pile(shape, install, D, math.pi * D, math.pi * D * D / 4, math.pi * (D * D - di * di) / 4, math.pi * (D ** 4 - di ** 4) / 64, E, gamma)
    bf = r.num("flange", "H-pile flange width", "length", positive=True, hi=2)
    t = r.num("thickness", "H-pile flange/web thickness", "settlement", positive=True) / 1000
    if 2 * t >= D or t >= bf:
        raise InputError("H-pile thickness is too large for its depth and width.")
    web = D - 2 * t
    area = 2 * bf * t + web * t
    inertia = (bf * D ** 3 - (bf - t) * web ** 3) / 12
    return Pile(shape, install, D, 2 * (D + bf), D * bf, area, inertia, E, gamma)


def _read_site(r: Reader, L: float) -> Site:
    method = r.choice("clay_method", "Clay shaft method", ["alpha", "beta", "lambda"], "alpha")
    rows = r.data.get("layers") or []
    if not rows:
        raise InputError("Enter at least one soil layer.")
    if len(rows) > 40:
        raise InputError("At most 40 soil layers are supported.")
    soils, top = [], 0.0
    for i, row in enumerate(rows, 1):
        lr = Reader(row, r.units)
        name = f"Layer {i}"
        bot = lr.num("bottom", f"{name} bottom depth", "length", positive=True)
        if bot <= top + 1e-6:
            raise InputError(f"{name}: the bottom depth must be deeper than the layer above ({gc.show_text(top, 'length', r.units)}).")
        sand = str(row.get("type", "D")).upper() != "U"
        need_phi = sand or method == "beta"
        soils.append(Soil(
            code=str(row.get("code") or f"L{i}")[:20], top=top, bot=bot, sand=sand,
            gamma=lr.num("gamma", f"{name} unit weight", "gamma", positive=True, lo=5, hi=30),
            phi=lr.num("phi", f"{name} φ'" + ("" if sand else " (needed by the β method)"), "angle", lo=1, hi=50) if need_phi else 0.0,
            su=0.0 if sand else lr.num("su", f"{name} Su", "stress", positive=True),
            ocr=1.0 if sand else lr.num("ocr", f"{name} OCR", "factor", 1.0, lo=1, hi=50)))
        top = bot
    return Site(soils, r.num("water_depth", "Water table depth", "length", 999.0, lo=0), r.num("head_depth", "Pile head depth", "length", 0.0, lo=0),
                method, r.num("delta_ratio", "δ/φ' for sand", "coef", 0.7, lo=0.3, hi=1), r.opt("k_sand", "Lateral coefficient K for sand", "coef", lo=0.1, hi=4),
                r.flag("critical_depth", True))


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
def analyse(data: Dict[str, Any]) -> Report:
    r = Reader(data)
    us = r.units
    f = lambda v, k: gc.show_text(v, k, us)
    pile = _read_pile(r)
    L = r.num("length", "Pile length", "length", positive=True, hi=150)
    site = _read_site(r, L)
    fs = r.num("fs", "Required FS", "factor", 3.0, lo=1, hi=6)
    tested = r.flag("load_test")
    transient = r.choice("uplift_type", "Uplift load type", ["sustained", "transient"], "sustained") == "transient"
    fs_up = {(False, False): 3.0, (True, False): 2.0, (False, True): 2.0, (True, True): 1.5}[(tested, transient)]
    Q = r.num("load", "Compression load per pile", "force", 0.0, lo=0)
    T = r.num("uplift", "Uplift load per pile", "force", 0.0, lo=0)
    n1 = int(r.num("n1", "Piles in a row", "count", 1, lo=1, hi=50))
    n2 = int(r.num("n2", "Number of rows", "count", 1, lo=1, hi=50))
    n = n1 * n2
    tip = site.head + L

    rep = Report("pile-foundation", "Pile Foundation", us)
    code = "IBC 2024 §1810.3.3.1"
    fs = rep.at_least("Compression FS", fs, 2.0, code + ".7")
    _code_rules(rep, pile, L, fs, fs_up, tested, transient, r.units)
    c = capacity(site, pile, L)
    Qall = c["Qu"] / fs
    rep.check("Single pile, compression FS", c["Qu"] / Q if Q > 0 else None, fs, detail=f"Qu = {f(c['Qu'], 'force')}" if Q > 0 else "No compression load entered")
    rep.value("Ultimate capacity Qu", c["Qu"], "force", "Shaft + tip")
    rep.value("Shaft resistance Qs", c["Qs"], "force")
    rep.value("Tip resistance Qp", c["Qp"], "force", c["how"] if not gc.is_imperial(us) else c["how"].split(", Su")[0])
    rep.value(f"Allowable load (FS = {fs:g})", Qall, "force", "Per pile")

    # Capacity against length
    lmax = max(1.35 * L, min(site.soils[-1].bot - site.head, 2.5 * L))
    lens = np.linspace(max(0.05 * L, 2 * pile.D), lmax, 90)
    curve = [capacity(site, pile, float(x)) for x in lens]
    qu = np.array([k["Qu"] for k in curve])
    if Q > 0:
        ok = qu / fs >= Q
        if ok[-1]:
            i = len(ok) - 1
            while i > 0 and ok[i - 1]:
                i -= 1
            need = float(lens[i])
            if i > 0:
                lo, hi = float(lens[i - 1]), need
                for _ in range(30):
                    mid = 0.5 * (lo + hi)
                    lo, hi = (lo, mid) if capacity(site, pile, mid)["Qu"] / fs >= Q else (mid, hi)
                need = hi
            rep.value("Pile length needed (single pile)", need, "length", f"For {f(Q, 'force')} at FS = {fs:g}")
            rep.raw["need"] = need
        else:
            rep.warnings.append(f"No pile length up to {f(lmax, 'length')} carries the load at FS = {fs:g}. Use a larger pile or more piles.")

    # Group
    spacing = blk = None
    if n > 1:
        spacing = r.num("spacing", "Pile spacing (centre to centre)", "length", positive=True)
        if spacing < pile.D:
            raise InputError("Pile spacing must be larger than the pile width.")
        blk = group_block(site, pile, L, n1, n2, spacing)
        clay_tip = not math.isnan(blk["total"])
        single_sum = n * c["Qu"]
        Qg = min(single_sum, blk["total"]) if clay_tip else single_sum
        why = "Block failure governs" if clay_tip and blk["total"] < single_sum else "Sum of single piles governs"
        rep.check("Pile group, compression FS", Qg / (n * Q) if Q > 0 else None, fs, detail=why)
        rep.value("Group ultimate capacity", Qg, "force", why)
        rep.value(f"Group allowable load (FS = {fs:g})", Qg / fs, "force", f"{n1} × {n2} = {n} piles")
        rep.value("Group size", f"{f(blk['Lg'], 'length')} × {f(blk['Bg'], 'length')}", "text", f"Spacing {spacing / pile.D:.1f} D")
        rep.table("Pile group", [("Item", "text"), ("Value", "force")],
                  [["Sum of single piles", single_sum], ["Block: sides", blk["side"]], ["Block: base", blk["end"] if clay_tip else "-"], ["Block: total", blk["total"] if clay_tip else "-"]],
                  note=f"Block base factor Nc* = {blk['nc']:.2f}" if clay_tip else "Tip in sand: block failure is not a normal failure mode, so the sum of single piles is used.")
        if spacing < 2.5 * pile.D:
            rep.warnings.append("Pile spacing is below 2.5 diameters. 2.5 to 3.5 diameters is usual.")
        rep.refs.append("pile-group")
        rep.raw.update(group=Qg, block=blk)

    # Uplift
    s = c["s"]
    dry = r.num("seasonal_depth", "Seasonal zone depth", "length", 0.0, lo=0)
    act = s["z"] > dry
    fac = np.where(s["sand"], UPLIFT_SAND, 1.0)
    Tu = float((s["f"] * fac * s["h"] * act).sum() * pile.perimeter)
    wet = max(0.0, tip - max(site.wt, site.head))
    W = pile.net_area * (pile.gamma * L - GAMMA_W * wet)
    Tall = (Tu + W) / fs_up
    if T > 0:
        rep.check("Single pile, uplift FS", (Tu + W) / T, fs_up, detail="(Shaft resistance + pile weight) / uplift; " + ("load test" if tested else "by analysis") + (", wind or earthquake" if transient else ""))
        rep.value(f"Allowable uplift (FS = {fs_up:g})", Tall, "force", f"Includes pile weight {f(W, 'force')}")
        if n > 1:
            unit = np.where(s["sand"], s["f"] * UPLIFT_SAND, s["su"])
            side = float((unit * s["h"] * act).sum() * 2 * (blk["Lg"] + blk["Bg"]))
            sv = float(site.sigma_eff(np.array([tip]))[0] - site.sigma_eff(np.array([site.head]))[0])
            Wb = sv * blk["Lg"] * blk["Bg"]
            Tg = min(n * Tall, 2 / 3 * (Wb + side))
            rep.check("Pile group, allowable uplift / load", Tg / (n * T), 1.0, detail="Smaller of all single piles and 2/3 × (block weight + block side shear), IBC 2024 §1810.3.3.1.6")
            rep.value("Allowable uplift, group", Tg, "force")
    rep.raw.update(Tu=Tu, W=W, Tall=Tall, Qu=c["Qu"], Qs=c["Qs"], Qp=c["Qp"])

    # Downdrag
    dd = None
    if r.flag("downdrag"):
        d_top = r.num("dd_top", "Top of settling soil", "length", 0.0, lo=0)
        d_bot = r.num("dd_bottom", "Bottom of settling soil", "length", positive=True)
        if d_bot <= max(d_top, site.head) or d_top >= tip:
            raise InputError("Downdrag: the settling soil must lie along the pile, with its bottom below its top.")
        beta = r.num("dd_beta", "Downdrag factor β", "coef", 0.25, lo=0.05, hi=0.6)
        eb = r.choice("dd_support", "Pile support", ["end", "friction"], "end") == "end"
        dd = downdrag(site, pile, L, d_top, d_bot, beta, eb)
        below = s["z"] > dd["neutral"]
        res = c["Qp"] + float((s["f"] * s["h"] * below).sum() * pile.perimeter)
        rep.check("With downdrag, compression FS", res / (Q + dd["Qn"]), fs, detail="(Tip + shaft below neutral plane) / (load + drag force)")
        rep.value("Drag force Qn", dd["Qn"], "force", "Add to the pile's structural design load")
        rep.value("Neutral plane depth", dd["neutral"], "length")
        rep.refs.append("pile-downdrag")
        rep.raw["downdrag"] = dd

    # Settlement
    Es = r.opt("soil_modulus", "Soil modulus Es", "steel", positive=True)
    if Es and Q > 0:
        mu = r.num("poisson", "Soil Poisson's ratio", "coef", 0.35, lo=0, hi=0.5)
        xi = r.num("xi", "Shaft load shape factor ξ", "coef", 0.6, lo=0.4, hi=0.8)
        Qwp, Qws = Q * c["Qp"] / c["Qu"], Q * c["Qs"] / c["Qu"]
        s1, s2, s3 = (1000 * v for v in settlement(Qwp, Qws, L, pile, Es * 1000, mu, xi))
        tot = s1 + s2 + s3
        rep.value("Settlement, single pile", tot, "settlement", "Elastic, at the entered load")
        rows = [["Pile shortening", s1], ["Load at the tip", s2], ["Load along the shaft", s3], ["Total, single pile", tot]]
        if n > 1:
            sg = tot * math.sqrt(blk["Bg"] / pile.D)
            rep.value("Settlement, group", sg, "settlement", "Single pile × √(Bg/D)")
            rows.append(["Group", sg])
        rep.table("Elastic settlement", [("Part", "text"), ("Settlement", "settlement")], rows,
                  note=f"Load shared in proportion to capacity: tip {f(Qwp, 'force')}, shaft {f(Qws, 'force')}")
        if any(not ly.sand for ly in site.soils):
            rep.warnings.append("Long-term consolidation of the clay is not included in the settlement.")
        rep.refs.append("pile-settlement")
        rep.raw["settlement"] = tot

    lat = _lateral(rep, r, site, pile, L)
    if lat and n > 1 and spacing < 8 * pile.D:
        rep.warnings.append("IBC 2024 §1810.2.5 requires group effects on lateral behaviour when the spacing in the load direction is less than 8 diameters. They are not included here.")

    # Inputs and tables
    names = {"circular": "Circular, solid", "square": "Square, solid", "pipe": "Steel pipe (plugged)", "h": "Steel H (plugged)"}
    inst = {"driven-high": "Driven, large displacement", "driven-low": "Driven, small displacement", "bored": "Bored / drilled"}
    for lab, v, k in (("Section", names[pile.shape], "text"), ("Installation", inst[pile.install], "text"), ("Width / diameter", pile.D, "length"), ("Length", L, "length"),
                      ("Pile head depth", site.head, "length"), ("Water table depth", site.wt if site.wt < 900 else "None", "length"),
                      ("Clay shaft method", {"alpha": "α", "beta": "β", "lambda": "λ"}[site.clay_method], "text"),
                      ("K for sand", site.K if site.K is not None else f"{INSTALL[pile.install]:g} Ko", "coef"), ("δ/φ' for sand", site.delta_ratio, "coef"),
                      ("Compression load per pile", Q, "force"), ("Uplift load per pile", T, "force"), ("Required FS", fs, "factor")):
        rep.input(lab, v, k)
    rows = []
    for i, ly in enumerate(site.soils):
        m = s["layer"] == i
        if not m.any():
            continue
        h = s["h"][m]
        rows.append([ly.code, "D" if ly.sand else "U", float(h.sum()), ly.gamma, ly.phi or "-", "-" if ly.sand else ly.su,
                     float((s["f"][m] * h).sum() / h.sum()), float((s["f"][m] * h).sum() * pile.perimeter)])
    rep.table("Shaft resistance by layer", [("Layer", "text"), ("Type", "text"), ("Pile length in layer", "length"), ("γ", "gamma"), ("φ'", "angle"), ("Su", "stress"),
              ("Average friction", "stress"), ("Resistance", "force")], rows)
    rep.table("Capacity against pile length", [("Length", "length"), ("Shaft", "force"), ("Tip", "force"), ("Ultimate", "force"), ("Allowable", "force")],
              [[float(lens[i]), curve[i]["Qs"], curve[i]["Qp"], curve[i]["Qu"], curve[i]["Qu"] / fs] for i in range(0, len(lens), 6)])

    bear = site.soil_at(tip)
    if bear.sand and tip - max(bear.top, site.head) < 10 * pile.D:
        rep.warnings.append(f"The pile enters the bearing sand by less than 10 diameters, so the tip resistance may be over-estimated.")
    for a, b in zip(site.soils[:-1], site.soils[1:]):
        if a is bear and bear.sand and not b.sand and a.bot - tip < 3 * pile.D:
            rep.warnings.append("A clay layer lies within 3 diameters below the pile tip. Check for punching into it.")
    if tip > site.soils[-1].bot + 1e-6:
        rep.warnings.append("The pile is longer than the soil profile; the last layer was extended downwards.")
    if pile.install == "bored" and bear.sand:
        rep.notes.append("Bored pile in sand: tip resistance is taken as one third of the driven-pile value.")
    if site.critical and any(ly.sand for ly in site.soils):
        rep.notes.append("Shaft friction in sand is kept constant below 15 diameters.")
    if pile.shape in ("pipe", "h"):
        rep.notes.append("Steel pipe and H piles are treated as plugged: full outside area and outline are used.")
    rep.notes += ["Loads are service loads. Confirm the capacity with a load test or local experience.",
                  "Not checked here: structural strength of the pile, driving stresses, scour and liquefaction."]
    rep.refs = [k for k in rep.refs if k == "ibc-deep-foundation"] + ["pile-tip"] + (["pile-shaft-sand"] if any(ly.sand for ly in site.soils) else []) + (["pile-shaft-clay"] if any(not ly.sand for ly in site.soils) else []) \
        + ["pile-allowable"] + [k for k in rep.refs if k != "ibc-deep-foundation"]

    _draw_axial(rep, site, pile, L, c, lens, curve, fs, Q, dd)
    if n > 1:
        _draw_group(rep, pile, n1, n2, spacing, blk)
    if lat:
        _draw_lateral(rep, lat, L)
    return rep


def _code_rules(rep: Report, pile: Pile, L: float, fs: float, fs_up: float, tested: bool, transient: bool, us: str) -> None:
    code = "IBC 2024 §1810.3.3.1"
    rep.rule("Compression", f"FS {fs:g} used; ultimate capacity ≥ 2 × load", code + ".2 and .7", True)
    rep.rule("Compression without a load test", "FS 3 for driven piles, 3.5 for drilled shafts", "UFC 3-220-20 (2025) Table 6-12", False)
    rep.rule("Uplift", f"FS {fs_up:g}: " + ("load test" if tested else "by analysis") + (", wind or earthquake uplift" if transient else ", sustained uplift"), code + ".5", True)
    rep.refs.append("ibc-deep-foundation")
    low = 3.5 if pile.install == "bored" else 3.0
    if not tested and fs < low:
        rep.warnings.append(f"FS = {fs:g} without a load test is above the IBC minimum but below the {low:g} recommended by UFC 3-220-20 Table 6-12 for this pile type.")
    f = lambda v: gc.show_text(v, "length", us)
    if pile.install == "bored":
        if pile.D < 0.3048 - 1e-6:
            rep.warnings.append(f"IBC 2024 §1810.3.5.2: uncased cast-in-place piles need a diameter of at least 12 in ({f(0.3048)}); cased ones 8 in.")
        if L > 30 * pile.D + 1e-6:
            rep.warnings.append(f"The pile is longer than 30 diameters ({f(30 * pile.D)}). For uncased cast-in-place piles IBC 2024 §1810.3.5.2.2 then needs direct supervision by a registered design professional.")
        rep.notes.append("IBC 2024 §1810.3.3.1.4: for uncased cast-in-place piles, shaft and tip resistance may be counted together, and shaft friction above the code limit used, only when a geotechnical investigation supports it.")
    elif pile.shape in ("circular", "square") and pile.D < 0.2032 - 1e-6:
        rep.warnings.append(f"IBC 2024 §1810.3.5.1: precast concrete piles need a width of at least 8 in ({f(0.2032)}).")
    elif pile.shape == "pipe" and pile.D < 0.2032 - 1e-6:
        rep.warnings.append(f"IBC 2024 §1810.3.5.3.4: steel pipe piles need an outside diameter of at least 8 in ({f(0.2032)}).")


def _lateral(rep: Report, r: Reader, site: Site, pile: Pile, L: float) -> Optional[Dict[str, Any]]:
    H = r.num("lateral", "Lateral load per pile", "force", 0.0, lo=0)
    if H <= 0:
        return None
    us = r.units
    e = r.num("lateral_height", "Lateral load height above ground", "length", 0.0, lo=0)
    fixed = r.choice("head_fixity", "Pile head", ["free", "fixed"], "free") == "fixed"
    My = r.opt("yield_moment", "Pile yield moment My", "moment", positive=True)
    fsl = rep.at_least("Lateral FS", r.num("fs_lateral", "Required lateral FS", "factor", 2.5, lo=1, hi=6), 2.0, "IBC 2024 §1810.3.3.2")
    rep.rule("Lateral load", "Capacity ≥ 2 × load, and load ≤ half of the load that moves the pile 1 in (25 mm) at ground level", "IBC 2024 §1810.3.3.2", True)
    ly = site.soil_at(site.head)
    g_eff = ly.gamma - (GAMMA_W if site.wt <= site.head + 1e-6 else 0.0)
    if site.wt < site.head + 10 * pile.D:
        g_eff = ly.gamma - GAMMA_W  # safe side when water is close to the pile head
    b = broms(ly.sand, pile.D, L, e, fixed, g_eff, ly.phi, ly.su, My)
    rep.check("Lateral load, FS", b["Hu"] / H, fsl, detail=b["mode"])
    rep.value("Ultimate lateral load Hu", b["Hu"], "force", b["mode"])
    rep.table("Lateral load: possible failure modes", [("Mode", "text"), ("Ultimate load", "force")], [[a, v] for a, v in b["modes"]],
              note=f"Soil at the pile head: {ly.code}. The smallest value governs.")
    if not My:
        rep.warnings.append("Lateral check covers soil failure only. Enter the pile yield moment My to check pile bending, which usually governs for long piles.")
    if ly.bot - site.head < 8 * pile.D and ly is not site.soils[-1]:
        rep.warnings.append("The top soil layer is thinner than 8 diameters, but the lateral check uses only this layer.")
    out = dict(H=H, broms=b, el=None)
    ks = r.opt("lateral_modulus", "Soil modulus for lateral load", "nh", positive=True)
    if ks:
        k = (lambda z: ks * z) if ly.sand else (lambda z: ks * pile.D)
        el = elastic_lateral(pile.E * pile.inertia, L, H, 0.0 if fixed else H * e, k, fixed)
        i = int(np.argmax(np.abs(el["M"])))
        y0 = abs(float(el["y"][0]))
        rep.check("Lateral load that moves the pile 1 in / load", 0.0254 / y0 if y0 > 0 else math.inf, 2.0, detail="Elastic movement at ground level grows in proportion to the load")
        rep.value("Pile head movement", 1000 * float(el["y"][0]), "settlement", "Elastic, at ground level")
        rep.value("Largest moment in pile", float(abs(el["M"][i])), "moment", f"At {gc.show_text(float(el['z'][i]), 'length', us)} below the pile head")
        if pile.shape in ("circular", "square"):
            rep.notes.append("Pile head movement uses the uncracked concrete section; cracking makes it larger.")
        out["el"] = el
        rep.raw["head_mm"] = 1000 * float(el["y"][0])
    else:
        rep.warnings.append("Enter the soil modulus for lateral load to check the 1 in (25 mm) movement rule of IBC 2024 §1810.3.3.2. It was not checked.")
    rep.refs.append("pile-lateral")
    rep.raw["broms"] = b
    return out


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_axial(rep: Report, site: Site, pile: Pile, L: float, c: Dict[str, Any], lens, curve, fs: float, Q: float, dd) -> None:
    us = rep.units
    u = lambda v, k: gc.from_si(v, k, us)
    f = lambda v, k: gc.show_text(v, k, us)
    tip = site.head + L
    bottom = site.head + float(lens[-1])
    fig, ax = gc.new_figure(12.5, 6.4, 3, (1.15, 0.8, 1.25))
    a = ax[0]
    for i, ly in enumerate(site.soils):
        if ly.top >= bottom:
            break
        bot = bottom if i == len(site.soils) - 1 else min(ly.bot, bottom)
        a.fill_between([-1, 1], u(ly.top, "length"), u(bot, "length"), color=gc.C_SAND if ly.sand else gc.C_CLAY, lw=0)
        a.plot([-1, 1], [u(bot, "length")] * 2, color="#a08c6c", lw=0.8)
        txt = f"φ'={ly.phi:g}°" if ly.sand else f"Su={f(ly.su, 'stress')}"
        a.text(0.97, u((ly.top + bot) / 2, "length"), f"{ly.code}  {txt}", fontsize=8.5, ha="right", va="center")
    a.plot([-1, 1], [0, 0], color=gc.INK, lw=1.6)
    w = 0.09
    a.fill_between([-w, w], u(site.head, "length"), u(tip, "length"), color=gc.C_CONCRETE, ec=gc.INK, lw=1.2, zorder=4)
    top = -0.06 * u(bottom, "length")
    if Q > 0:
        a.annotate("", (0, u(site.head, "length")), (0, top), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1.8), zorder=5)
        a.text(0.05, top, f"Q = {f(Q, 'force')}", fontsize=9, va="center")
    if site.wt < bottom:
        a.plot([-1, 1], [u(site.wt, "length")] * 2, color=gc.C_WATER, lw=1.6, ls=(0, (6, 3)))
        a.text(-0.97, u(site.wt, "length"), f"water {f(site.wt, 'length')}", fontsize=8, va="bottom", bbox=gc.label_box())
    if dd:
        a.plot([-0.45, 0.45], [u(dd["neutral"], "length")] * 2, color=gc.C_WARN, lw=1.8, zorder=6)
        a.text(-0.97, u(dd["neutral"], "length"), "neutral plane", fontsize=8.5, va="center", bbox=gc.label_box())
    a.text(-w - 0.04, u(tip, "length"), f"tip {f(tip, 'length')}", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    a.text(0, u(tip + 0.03 * L, "length"), f"Qp = {f(c['Qp'], 'force')}", fontsize=8.5, ha="center", va="top", bbox=gc.label_box())
    a.text(-w - 0.04, u(site.head + 0.5 * L, "length"), f"Qs = {f(c['Qs'], 'force')}", fontsize=8.5, ha="right", va="center", bbox=gc.label_box())
    a.set_xlim(-1, 1)
    a.set_ylim(u(bottom, "length"), -0.1 * u(bottom, "length"))
    a.set_xticks([])
    a.spines["bottom"].set_visible(False)
    a.set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    a.set_title("Pile and soil", fontsize=10.5, loc="left", fontweight="bold")

    b = ax[1]
    s = c["s"]
    zz = np.repeat(u(1.0, "length") * s["edges"], 2)[1:-1]
    ff = np.repeat(u(1.0, "stress") * s["f"], 2)
    b.fill_betweenx(zz, 0, ff, color=gc.C_PASSIVE, alpha=0.3, lw=0)
    b.plot(ff, zz, color=gc.C_PASSIVE, lw=1.8)
    b.set_xlabel(f"Shaft friction ({gc.unit_label('stress', us)})")
    b.set_title("Unit shaft friction", fontsize=10.5, loc="left", fontweight="bold")

    d = ax[2]
    z = u(1.0, "length") * (site.head + lens)
    q = u(1.0, "force") * np.array([k["Qu"] for k in curve])
    qs = u(1.0, "force") * np.array([k["Qs"] for k in curve])
    d.plot(qs, z, color=gc.C_PASSIVE, lw=1.8, label="Shaft only")
    d.plot(q, z, color=gc.C_WATER, lw=2, label="Ultimate (shaft + tip)")
    d.plot(q / fs, z, color=gc.C_ACTIVE, lw=2, label=f"Allowable (FS = {fs:g})")
    d.axhline(u(tip, "length"), color=gc.MUTED, lw=1, ls=(0, (4, 3)))
    d.text(d.get_xlim()[1], u(tip, "length"), "pile tip ", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    if Q > 0:
        d.axvline(u(Q, "force"), color=gc.INK, lw=1.2, ls=(0, (2, 2)), label="Load on pile")
    d.set_xlim(left=0)
    d.set_xlabel(f"Capacity ({gc.unit_label('force', us)})")
    d.set_title("Capacity against tip depth", fontsize=10.5, loc="left", fontweight="bold")
    d.legend(fontsize=8.5, frameon=True, framealpha=0.9, edgecolor="none", loc="upper right")
    for x in ax[1:]:
        x.set_xlim(left=0)
        x.set_ylim(a.get_ylim())
        x.grid(axis="x", color=gc.GRID, lw=0.8)
        x.set_axisbelow(True)
    fig.tight_layout()
    rep.figure("Pile capacity", fig)


def _draw_group(rep: Report, pile: Pile, n1: int, n2: int, d: float, blk: Dict[str, float]) -> None:
    from matplotlib.patches import Circle, Rectangle
    us = rep.units
    u = lambda v: gc.from_si(v, "length", us)
    fig, ax = gc.new_figure(6.4, 4.6)
    W, H = (n1 - 1) * d + pile.D, (n2 - 1) * d + pile.D
    ax.add_patch(Rectangle((-u(pile.D / 2), -u(pile.D / 2)), u(W), u(H), fill=False, ec=gc.C_ACTIVE, lw=1.8, ls=(0, (5, 3))))
    for i in range(n1):
        for j in range(n2):
            x, y, w = u(i * d), u(j * d), u(pile.D)
            shape = Circle((x, y), w / 2, fc=gc.C_CONCRETE, ec=gc.INK) if pile.shape in ("circular", "pipe") else Rectangle((x - w / 2, y - w / 2), w, w, fc=gc.C_CONCRETE, ec=gc.INK)
            ax.add_patch(shape)
    m = 0.18 * max(W, H) + pile.D
    ax.set_xlim(-u(pile.D / 2 + m), u(W - pile.D / 2 + m))
    ax.set_ylim(-u(pile.D / 2 + m), u(H - pile.D / 2 + m))
    ax.set_aspect("equal")
    ax.text(u(W / 2 - pile.D / 2), u(H - pile.D / 2 + 0.3 * m), gc.show_text(W, "length", us), ha="center", fontsize=9)
    ax.text(u(W - pile.D / 2 + 0.15 * m), u(H / 2 - pile.D / 2), gc.show_text(H, "length", us), va="center", fontsize=9)
    ax.set_title(f"Group plan: {n1} × {n2}, spacing {gc.show_text(d, 'length', us)}", fontsize=10.5, loc="left", fontweight="bold")
    ax.set_xlabel(gc.unit_label("length", us))
    rep.figure("Pile group plan", fig, "Dashed line: soil block used in the block failure check")


def _draw_lateral(rep: Report, lat: Dict[str, Any], L: float) -> None:
    el = lat["el"]
    if el is None:
        return
    us = rep.units
    z = gc.from_si(1.0, "length", us) * el["z"]
    fig, ax = gc.new_figure(9.0, 5.2, 2)
    y = gc.from_si(1.0, "settlement", us) * 1000 * el["y"]
    m = gc.from_si(1.0, "moment", us) * el["M"]
    for a, v, col, t, k in ((ax[0], y, gc.C_ACTIVE, "Sideways movement", "settlement"), (ax[1], m, gc.C_WATER, "Bending moment", "moment")):
        a.fill_betweenx(z, 0, v, color=col, alpha=0.18, lw=0)
        a.plot(v, z, color=col, lw=2)
        a.axvline(0, color=gc.INK, lw=1)
        a.set_ylim(z[-1], 0)
        a.set_xlabel(f"{t} ({gc.unit_label(k, us)})")
        a.set_title(t, fontsize=10.5, loc="left", fontweight="bold")
        a.grid(axis="x", color=gc.GRID, lw=0.8)
    ax[0].set_ylabel(f"Depth below pile head ({gc.unit_label('length', us)})")
    fig.tight_layout()
    rep.figure("Pile under lateral load", fig, f"At the entered load of {gc.show_text(lat['H'], 'force', us)}")
