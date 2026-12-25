"""
Pile foundation: axial compression and uplift, group action, settlement,
negative skin friction (downdrag) and lateral load.  The p-y analysis is in
pile_lateral.py and the settlement of pile groups in pile_settlement.py.

analyse(data) -> Report.  All calculations are in kN, m, kPa.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
import pile_lateral as py
import pile_settlement as ps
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
    n60: Optional[float] = None
    eps50: Optional[float] = None
    Cc: Optional[float] = None
    Cr: Optional[float] = None
    e0: Optional[float] = None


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

    @property
    def face(self) -> float:
        """Width that pushes against the soil under lateral load (flange width of an H section)."""
        return self.perimeter / 2 - self.D if self.shape == "h" else self.D


@dataclass
class Site:
    soils: List[Soil]
    wt: float
    head: float
    clay_method: str
    delta_ratio: float
    K: Optional[float]
    critical: bool = True
    firm_base: bool = False  # rock below the last layer; otherwise the last layer continues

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
    """Elastic beam on springs; k(z) in kN/m per metre of pile. Deflection is positive along H and
    M is positive when it turns the head the same way as H (a load above the head)."""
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
    F[0], F[1] = H, -M  # rotation is dy/dz with z downwards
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
            ocr=1.0 if sand else lr.num("ocr", f"{name} OCR", "factor", 1.0, lo=1, hi=50),
            n60=lr.opt("n60", f"{name} N60", "count", positive=True, hi=200) if sand else None,
            eps50=None if sand else lr.opt("eps50", f"{name} ε50", "coef", lo=0.0005, hi=0.1),
            Cc=None if sand else lr.opt("Cc", f"{name} Cc", "coef", positive=True, hi=5),
            Cr=None if sand else lr.opt("Cr", f"{name} Cr", "coef", positive=True, hi=2),
            e0=None if sand else lr.opt("e0", f"{name} e0", "coef", positive=True, hi=10)))
        if soils[-1].Cc and soils[-1].Cr and soils[-1].Cr > soils[-1].Cc:
            raise InputError(f"{name}: Cr must not be larger than Cc.")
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
        rep.table("Elastic settlement, single pile", [("Part", "text"), ("Settlement", "settlement")], rows,
                  note=f"Load shared in proportion to capacity: tip {f(Qwp, 'force')}, shaft {f(Qws, 'force')}")
        rep.refs.append("pile-settlement")
        rep.raw["settlement"] = tot
    sink = _group_settlement(rep, r, site, pile, L, n, blk, Q, c, Es * 1000 if Es else None, rep.raw.get("settlement")) if n > 1 and Q > 0 else None

    lat = _lateral(rep, r, site, pile, L, Q, n1, n2, spacing)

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
    if sink:
        _draw_settlement(rep, site, pile, L, blk, c, sink)
    if lat:
        _draw_lateral(rep, lat, site, pile, L)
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


def _group_settlement(rep: Report, r: Reader, site: Site, pile: Pile, L: float, n: int, blk: Dict[str, float], Q: float, c: Dict[str, Any],
                      Es: Optional[float], single: Optional[float]) -> Optional[Dict[str, Any]]:
    """Settlement of the group by every method that the entered data allows."""
    us = r.units
    f = lambda v, k: gc.show_text(v, k, us)
    Qd = r.num("sustained", "Long-term load per pile", "force", Q, positive=True)
    fill = r.num("fill_stress", "New fill or surcharge around the piles", "stress", 0.0, lo=0, hi=1000)
    depth = r.opt("footing_depth", "Equivalent footing depth below the pile head", "length", lo=0, hi=L)
    site.firm_base = r.choice("base", "Below the last layer", ["soil", "firm"], "soil") == "firm"
    if site.firm_base and site.soils[-1].bot < site.head + L - 1e-6:
        raise InputError("The firm base is above the pile tip. Enter soil layers down to the firm base, or let the last layer continue.")
    limit = r.num("settlement_limit", "Allowed group settlement", "settlement", 25.0, positive=True)
    g = ps.group_settlement(site, pile, L, blk["Bg"], blk["Lg"], n, Qd, c["s"], c["Qp"], fill, Es, depth)
    mm = lambda v: "-" if v is None else 1000 * v
    rows, bars = [], []
    rule = g["rule"]
    eq = g.get("footing")
    rows.append(["Equivalent footing", mm(eq and eq["settlement"]), rule["z"], f"{rule['why']}. " + ("Soil plus pile shortening" if eq else "Soil data missing")])
    if eq:
        bars.append(("Equivalent footing", 1000 * eq["settlement"]))
    done = [p for p in g["planes"] if "settlement" in p]
    for p in g["planes"]:
        rows.append([f"Neutral plane, {100 * p['share']:.0f}% of tip resistance used", mm(p.get("settlement")), p["z"], f"Largest force in a pile {f(p['P'], 'force')}" + ("" if "settlement" in p else ". Soil data missing")])
        if "settlement" in p:
            bars.append((f"Neutral plane, {100 * p['share']:.0f}% tip", 1000 * p["settlement"]))
    m = g["meyerhof"]
    if site.soil_at(site.head + L).sand:
        rows.append(["Meyerhof, SPT", mm(m["settlement"]), "-", m["note"]])
        if m["settlement"] is not None:
            bars.append(("Meyerhof, SPT", 1000 * m["settlement"]))
    if single is not None:
        v = single * Qd / Q * math.sqrt(blk["Bg"] / pile.D)
        rows.append(["Vesic, single pile × √(Bg/D)", v, "-", "Elastic only: no consolidation of clay"])
        bars.append(("Vesic, elastic only", v))
    else:
        rows.append(["Vesic, single pile × √(Bg/D)", "-", "-", "Needs the soil modulus Es"])
    rep.table("Settlement of the pile group: methods compared", [("Method", "text"), ("Settlement", "settlement"), ("Footing depth", "length"), ("Basis", "text")], rows,
              note=f"Long-term load {f(Qd, 'force')} per pile, {f(n * Qd, 'force')} in total. Below the footing depth the load spreads 2V:1H down to where it adds less than 10% of the overburden.")
    if g["missing"]:
        rep.warnings.append("Group settlement is not complete. Missing soil data: " + "; ".join(g["missing"]) + ".")
    if bars:
        ends = {"Neutral plane, 0% tip", "Neutral plane, 100% tip"}  # these two show the range
        name, worst = max((b for b in bars if b[0] not in ends), key=lambda b: b[1], default=bars[0])
        rep.check("Pile group, allowed / calculated settlement", limit / worst if worst > 0 else math.inf, 1.0, detail=f"Largest method: {name}, {f(worst, 'settlement')}; allowed {f(limit, 'settlement')}")
        rep.rule("Group settlement", f"{f(limit, 'settlement')} entered; the structure sets the real limit", "Engineering judgement", False)
        low, high = (dict(bars).get(n, 0.0) for n in ("Neutral plane, 0% tip", "Neutral plane, 100% tip"))
        if max(low, high) > limit >= worst:
            rep.warnings.append(f"Group settlement passes with half of the tip resistance, but reaches {f(max(low, high), 'settlement')} if the tips carry {'no load' if low >= high else 'their full resistance'}. Check how much load the tips really take, for example with a load test.")
        rep.raw["group_settlement"] = worst
    if done:
        mid = next((p for p in done if p["share"] == 0.5), done[0])
        rep.value("Settlement, group (neutral plane)", 1000 * mid["settlement"], "settlement", f"Neutral plane at {f(mid['z'], 'length')} depth with half of the tip resistance")
    if eq:
        rep.value("Settlement, group (equivalent footing)", 1000 * eq["settlement"], "settlement", f"Footing at {f(rule['z'], 'length')} depth")
    best = next((p for p in done if p["share"] == 0.5), None)
    if best and best["layers"]:
        rep.table("Compression of the soil below the neutral plane", [("Layer", "text"), ("From", "length"), ("To", "length"), ("Overburden σ'0", "stress"), ("Added stress", "stress"), ("Compression", "settlement")],
                  [[x["code"], x["top"], x["bot"], x["s0"], x["added"], 1000 * x["comp"]] for x in best["layers"]] + [["Pile shortening", "-", "-", "-", "-", 1000 * best["shortening"]]],
                  note="Averages of each layer; the calculation uses thin slices. Half of the tip resistance is used.")
    deep = max([x["reach"] for x in [eq, *done] if x and "reach" in x], default=0.0)
    if not site.firm_base and deep > site.soils[-1].bot + 1e-6:
        rep.warnings.append(f"Group settlement: the load reaches {f(deep, 'length')} depth, below the entered soil. The last layer was taken to continue. Add deeper layers, or choose a firm base if there is rock.")
    rep.notes.append("Group settlement ignores the stiffening effect of the piles on the soil between them, which is on the safe side (UFC 3-220-20 §6-5.8.4). The time that clay needs to settle is in the Foundation Settlement tool.")
    rep.refs.append("pile-group-settlement")
    rep.raw["group_methods"] = g
    return dict(g, bars=bars, limit=limit, Qd=Qd)


def _lateral(rep: Report, r: Reader, site: Site, pile: Pile, L: float, Q: float, n1: int, n2: int, spacing: Optional[float]) -> Optional[Dict[str, Any]]:
    H = r.num("lateral", "Lateral load per pile", "force", 0.0, lo=0)
    if H <= 0:
        return None
    us = r.units
    f = lambda v, k: gc.show_text(v, k, us)
    M0 = r.num("head_moment", "Moment at the pile head", "moment", 0.0, lo=0)
    e = r.num("lateral_height", "Lateral load height above the pile head", "length", 0.0, lo=0) + M0 / H
    fixed = r.choice("head_fixity", "Pile head", ["free", "fixed"], "free") == "fixed"
    My = r.opt("yield_moment", "Pile yield moment My", "moment", positive=True)
    fsl = rep.at_least("Lateral FS", r.num("fs_lateral", "Required lateral FS", "factor", 2.5, lo=1, hi=6), 2.0, "IBC 2024 §1810.3.3.2")
    rep.rule("Lateral load", "Capacity ≥ 2 × load, and load ≤ half of the load that moves the pile 1 in (25 mm) at ground level", "IBC 2024 §1810.3.3.2", True)
    ly = site.soil_at(site.head)
    wet = site.wt < site.head + 10 * pile.D  # safe side when water is close to the pile head
    g_eff = ly.gamma - (GAMMA_W if wet else 0.0)
    b = broms(ly.sand, pile.D, L, e, fixed, g_eff, ly.phi, ly.su, My)
    rep.check("Lateral load, FS (Broms)", b["Hu"] / H, fsl, detail=b["mode"])
    rep.value("Ultimate lateral load Hu", b["Hu"], "force", "Broms. " + b["mode"])
    rep.table("Lateral load: possible failure modes", [("Mode", "text"), ("Ultimate load", "force")], [[a, v] for a, v in b["modes"]],
              note=f"Broms, with the soil at the pile head only: {ly.code}. The smallest value governs.")
    if not My:
        rep.warnings.append("Enter the pile yield moment My to check pile bending, which usually governs for long piles. Without it only soil failure is checked.")
    if ly.bot - site.head < 8 * pile.D and ly is not site.soils[-1]:
        rep.warnings.append("The top soil layer is thinner than 8 diameters, but the Broms check uses only this layer. The p-y analysis uses all layers.")

    # p-y analysis
    width = pile.face
    share = r.num("ei_factor", "Share of the pile stiffness EI used", "coef", 1.0, lo=0.1, hi=1)
    EI = pile.E * pile.inertia * share
    cyclic = r.choice("py_loading", "Lateral loading", ["static", "cyclic"], "static") == "cyclic"
    cycles = r.num("py_cycles", "Number of load cycles", "count", 100, lo=1, hi=1e6) if cyclic else 1
    sand_curve = {"api": py.API, "reese": py.REESE}[r.choice("py_sand", "p-y curve for sand", ["api", "reese"], "api")]
    clay_curve = {"auto": None, "soft": py.SOFT, "stiff": py.STIFF}[r.choice("py_clay", "p-y curve for clay", ["auto", "soft", "stiff"], "auto")]
    layers = [py.Layer(s.top, s.bot, s.sand, s.phi, s.su, s.eps50 or py.usual_eps50(s.su)) for s in site.soils]
    beam = py.Beam(EI, L, Q, fixed, e)
    other_head = py.Beam(EI, L, Q, not fixed, e)
    depth = site.head + beam.z
    spring = lambda curve: py.make_springs(layers, site.sigma_eff, site.wt, width, depth, curve, clay_curve, cyclic, cycles)
    springs = spring(sand_curve)
    y_max = max(0.3 * width, 0.1)

    # rows of the group, counted from the leading row
    factors, per_row, ratio = [1.0], 1, None
    if n1 * n2 > 1:
        along = r.choice("lateral_direction", "Direction of the lateral load", ["x", "y"], "x") == "x"
        method = r.choice("group_factor", "Group p-multipliers", ["aashto", "mokwa"], "aashto")
        count, per_row = (n1, n2) if along else (n2, n1)
        ratio = spacing / width
        factors = [py.row_factor(i + 1, ratio, method) for i in range(count)]
    grouped = min(factors) < 1
    unique = sorted(set(factors) | {1.0}, reverse=True)
    curves = dict(zip(unique, py.responses(beam, springs, unique, y_max)))
    one = curves[1.0]
    rows = [curves[v] for v in factors]
    mean = lambda y: float(np.mean([c.load_at(y) for c in rows]))
    single = py.solve_group([one], [1], H)
    group = py.solve_group(rows, [1] * len(rows), H) if grouped else single
    who = "Pile group" if grouped else "Pile"
    inch = mean(0.0254)
    rep.check("Lateral load that moves the pile head 1 in / load (p-y)", inch / H, 2.0, detail=f"{who}: {f(inch, 'force')} per pile moves the head 1 in (25 mm)" + (", with group effects" if grouped else ""))
    lead = max(rows, key=lambda c: c.factor)
    first = None
    if My:
        if lead.Mmax.max() >= My:
            y_first = float(np.interp(My, lead.Mmax, lead.y0))
            first = mean(y_first)
            rep.check("Lateral load at first yield of the pile / load (p-y)", first / H, fsl, detail=f"My is reached at {f(first, 'force')} per pile")
        else:
            rep.check("Lateral load at first yield of the pile / load (p-y)", mean(y_max) / H, fsl, detail="My is not reached: the soil gives way first")
    out = dict(H=H, broms=b, fixed=fixed, one=one, rows=rows, mean=mean, single=single, group=group, grouped=grouped, factors=factors, springs=springs, el=None, inch=inch, first=first, y_max=y_max, My=My, depth=depth, cyclic=cyclic)

    # movement by other assumptions
    table = []
    add = lambda name, y, m, note: table.append([name, "-" if y is None else 1000 * y, "-" if m is None else m, note])
    label = lambda: "p-y" + (", cyclic load" if cyclic else "")
    fail = "The soil cannot hold this load"
    pick = lambda s: (None, None, fail) if s is None else (s["y_head"], float(s["Mmax"].max()), "")
    if grouped:
        y, m, note = pick(group)
        add(label() + ", pile group", y, m, note or "Same head movement for all piles; largest moment of any row")
    y, m, note = pick(single)
    head = "fixed head" if fixed else "free head"
    add(f"{label()}, single pile, {head}", y, m, note or "Curves chosen in the input")
    y, m, note = pick(py.solve_group(py.responses(other_head, springs, [1.0], y_max), [1], H))
    add(f"{label()}, single pile, {'free' if fixed else 'fixed'} head", y, m, note or "A real cap lies between fixed and free")
    if any(s.sand and s.top < site.head + 10 * width for s in site.soils):
        alt = py.REESE if sand_curve == py.API else py.API
        y, m, note = pick(py.solve_group(py.responses(beam, spring(alt), [1.0], y_max), [1], H))
        add(f"{label()}, single pile, {py.CURVES[alt].split('(')[1][:-1]} sand curves", y, m, note or "The other set of sand curves")
    top = [s for i, s in enumerate(site.soils) if s.top < site.head + 8 * width and (s.bot > site.head + 1e-6 or i == len(site.soils) - 1)]
    long = L >= (14 if ly.sand else 18) * width
    if len(top) == 1 and long and not cyclic:
        clm = py.characteristic_load(ly.sand, width, EI, H, 0.0 if fixed else H * e, fixed, ly.su, g_eff, ly.phi)
        add("Characteristic load method, single pile", clm["y"], None, "Duncan et al. (1994): long pile in one soil")
    elif not cyclic:
        add("Characteristic load method, single pile", None, None, "Needs one soil over the top 8 widths" if long else "Needs a longer pile")
    ks = r.opt("lateral_modulus", "Soil modulus for lateral load", "nh", positive=True)
    if ks:
        k = (lambda z: ks * z) if ly.sand else (lambda z: ks * pile.D)
        el = elastic_lateral(EI, L, H, 0.0 if fixed else H * e, k, fixed)
        out["el"] = el
        rep.raw["head_mm"] = 1000 * float(el["y"][0])
        add("Linear springs, single pile", float(el["y"][0]), float(np.abs(el["M"]).max()), "Uses the entered soil modulus; movement grows in proportion to the load")
    rep.table("Pile head movement: methods compared", [("Method", "text"), ("Head movement", "settlement"), ("Largest moment", "moment"), ("Remark", "text")], table,
              note=f"At {f(H, 'force')} per pile" + (f" acting {f(e, 'length')} above the pile head" if e > 0 and not fixed else "") + ".")

    if group is None:
        rep.warnings.append(f"p-y analysis: the soil cannot hold {f(H, 'force')} per pile, even at a head movement of {f(1000 * y_max, 'settlement')}.")
    else:
        i = int(np.argmax(group["Mmax"]))
        rep.value("Pile head movement (p-y)", 1000 * group["y_head"], "settlement", who + (", with group effects" if grouped else ""))
        rep.value("Largest moment in a pile (p-y)", float(group["Mmax"][i]), "moment", ("At the cap" if group["zmax"][i] < 1e-6 else f"At {f(float(group['zmax'][i]), 'length')} below the pile head") + (" in the leading row" if grouped else ""))
        if grouped:
            rep.table("Pile group under lateral load, by row", [("Row", "text"), ("Piles", "count"), ("p-multiplier", "factor"), ("Load per pile", "force"), ("Largest moment", "moment"), ("Depth of largest moment", "length")],
                      [[f"{j + 1}" + (" (leading)" if j == 0 else ""), per_row, factors[j], float(group["H"][j]), float(group["Mmax"][j]), float(group["zmax"][j])] for j in range(len(rows))],
                      note=f"Spacing in the load direction is {ratio:.1f} pile widths. All rows move the same amount; the leading row takes the most load.")
            rep.notes.append("Lateral load can come from either side, so design every row for the forces of the leading row. Passive pressure on the pile cap is not counted.")
            if ratio < 3 - 1e-6:
                rep.warnings.append("The spacing is below 3 pile widths. The group p-multipliers of 3 widths were used; the real group effect is larger.")
        g = {k: v[i] for k, v in group.items() if isinstance(v, np.ndarray) and v.ndim == 2}
        step = np.unique(np.linspace(0, len(beam.z) - 1, 25).round().astype(int))
        rep.table("Lateral load: values along the pile (p-y)", [("Depth below ground", "length"), ("Movement", "settlement"), ("Moment", "moment"), ("Shear", "force"), ("Soil reaction", "force_m")],
                  [[float(depth[j]), 1000 * float(g["y"][j]), float(g["M"][j]), float(g["V"][j]), float(g["p"][j])] for j in step], note="Leading row" if grouped else "")
    if grouped:
        rep.rule("Group effects under lateral load", "Needed when the spacing in the load direction is below 8 diameters", "IBC 2024 §1810.2.5", True)
        rep.refs.append("pile-group-lateral")

    # curves for use in other programs
    ys = [0.001, 0.0025, 0.005, 0.01, 0.025, 0.05]
    at = [int(np.argmin(np.abs(beam.z - d * width))) for d in (0.5, 1, 2, 4, 6, 10) if d * width <= L]
    vals = springs.p(np.array(ys)[:, None] * np.ones(len(beam.z)))
    rep.table("p-y curves", [("Depth below ground", "length"), ("Curve", "text"), ("Ultimate", "force_m")] + [(f"y = {f(1000 * v, 'settlement')}", "force_m") for v in ys],
              [[float(depth[j]), py.CURVES[int(springs.kind[j])], float(springs.pu[j])] + [float(vals[q, j]) for q in range(len(ys))] for j in dict.fromkeys(at)],
              note="Soil resistance per unit length of a single pile at head movement y" + (f", {cycles:.0f} cycles" if cyclic else ", static load") + ". Multiply by the p-multiplier for a pile in a group.")
    if any(int(k) == py.STIFF for k in springs.kind[beam.z < 10 * width]) and site.wt <= site.head + 1e-6:
        rep.warnings.append("Stiff clay with water at the ground surface: water can enter the gap behind the pile, and the clay then loses much of its strength as it moves. The curves used here are for stiff clay without free water.")
    if any(not s.sand and not s.eps50 for s in site.soils):
        rep.notes.append("p-y curves: ε50 of clay was taken from Su where it was not entered (Caltrans 2026).")
    if len(site.soils) > 1:
        rep.notes.append("p-y curves in layered soil use the equivalent depth of Georgiadis.")
    if pile.shape in ("circular", "square") and share == 1.0:
        rep.notes.append("Pile head movement uses the uncracked concrete section; cracking makes it larger. Enter 0.4 to 0.5 as the share of EI to allow for it (UFC 3-220-20 §6-6.4.3).")
    if pile.shape == "h":
        rep.notes.append("The lateral load acts along the web of the H pile, so the flange width pushes against the soil.")
    rep.refs += ["pile-lateral", "pile-py"]
    rep.raw.update(broms=b, py=dict(single=single, group=group, factors=factors, inch=inch, first=first))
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


def _soil_bands(ax, site: Site, bottom: float, us: str, names: bool = False) -> None:
    u = gc.from_si(1.0, "length", us)
    for i, ly in enumerate(site.soils):
        if ly.top >= bottom:
            break
        bot = bottom if i == len(site.soils) - 1 else min(ly.bot, bottom)
        ax.axhspan(u * ly.top, u * bot, color=gc.C_SAND if ly.sand else gc.C_CLAY, alpha=0.55, lw=0, zorder=0)
        if names:
            ax.text(0.98, u * (ly.top + bot) / 2, ly.code, fontsize=8.5, ha="right", va="center", transform=ax.get_yaxis_transform(), color=gc.MUTED)


def _draw_lateral(rep: Report, lat: Dict[str, Any], site: Site, pile: Pile, L: float) -> None:
    us = rep.units
    U = lambda k: gc.from_si(1.0, k, us)
    f = lambda v, k: gc.show_text(v, k, us)
    grouped, group, single, el = lat["grouped"], lat["group"], lat["single"], lat["el"]
    z = U("length") * lat["depth"]
    if group is not None:
        fig, ax = gc.new_figure(12.5, 5.6, 4)
        i = int(np.argmax(group["Mmax"]))
        active = lat["depth"][np.abs(group["M"][i]) > 0.02 * group["Mmax"][i]]  # leave out the part that does not move
        shown = min(L, max(1.2 * float(active[-1] - site.head), 8 * pile.face)) if len(active) else L
        items = (("y", "settlement", 1000, "Movement"), ("M", "moment", 1, "Bending moment"), ("V", "force", 1, "Shear"), ("p", "force_m", 1, "Soil reaction"))
        for a, (key, kind, scale, title) in zip(ax, items):
            _soil_bands(a, site, site.head + shown, us, names=key == "y")
            v = U(kind) * scale * group[key][i]
            a.fill_betweenx(z, 0, v, color=gc.C_ACTIVE, alpha=0.16, lw=0)
            a.plot(v, z, color=gc.C_ACTIVE, lw=2.2, label="Pile group, leading row" if grouped else "p-y")
            if grouped and single is not None:
                a.plot(U(kind) * scale * single[key][0], z, color=gc.C_WATER, lw=1.8, ls=(0, (6, 3)), label="Single pile, same load")
            if el is not None and key in ("y", "M"):
                a.plot(U(kind) * scale * el[key], U("length") * (site.head + el["z"]), color=gc.MUTED, lw=1.4, ls=(0, (2, 2)), label="Linear springs, single pile")
            a.axvline(0, color=gc.INK, lw=0.9)
            a.set_ylim(U("length") * (site.head + shown), U("length") * site.head)
            a.set_xlabel(f"{title} ({gc.unit_label(kind, us)})")
            a.set_title(title, fontsize=10.5, loc="left", fontweight="bold")
            a.margins(x=0.08)
        ax[0].set_ylabel(f"Depth below ground ({gc.unit_label('length', us)})")
        handles, labels = ax[0].get_legend_handles_labels()
        if len(labels) > 1:
            fig.legend(handles, labels, loc="lower center", ncol=3, fontsize=8.5, frameon=False)
        fig.tight_layout(rect=(0, 0.05 if len(labels) > 1 else 0, 1, 1))
        rep.figure("Pile under lateral load", fig, f"p-y analysis at {f(lat['H'], 'force')} per pile. Head movement {f(1000 * group['y_head'], 'settlement')}")

    fig, ax = gc.new_figure(12.5, 5.0, 2, (1, 1))
    a = ax[0]
    y0 = lat["one"].y0
    H = lat["H"]
    limit = max(0.033, 1.6 * group["y_head"] if group is not None else lat["y_max"])
    limit = min(limit, lat["y_max"])
    grid = np.linspace(0, limit, 160)
    avg = np.array([lat["mean"](y) for y in grid])
    one = np.interp(grid, y0, lat["one"].H)
    mm, kn = 1000 * U("settlement"), U("force")
    a.plot(mm * grid, kn * avg, color=gc.C_ACTIVE, lw=2.2, label="p-y, average pile of the group" if grouped else "p-y")
    if grouped:
        a.plot(mm * grid, kn * one, color=gc.C_WATER, lw=1.8, ls=(0, (6, 3)), label="p-y, single pile")
    top = 1.15 * max(kn * float(max(avg.max(), one.max())), kn * H)
    if el is not None and el["y"][0] > 0:
        a.plot(mm * grid, kn * H * grid / float(el["y"][0]), color=gc.MUTED, lw=1.4, ls=(0, (2, 2)), label="Linear springs, single pile")
    a.axhline(kn * H, color=gc.INK, lw=1)
    a.text(mm * limit, kn * H, f"load {f(H, 'force')} ", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    if limit > 0.0254:
        a.axvline(25.4 * U("settlement"), color=gc.C_WARN, lw=1.2)
        a.text(25.4 * U("settlement"), 0.02 * top, " 1 in (25 mm)", fontsize=8.5, va="bottom", bbox=gc.label_box())
    if group is not None:
        a.plot([mm * group["y_head"]], [kn * H], "o", color=gc.C_ACTIVE, ms=8, mec="white", mew=1.5, zorder=5)
    if lat["first"] and lat["first"] <= avg.max():
        a.plot([mm * float(np.interp(lat["first"], avg, grid))], [kn * lat["first"]], "s", color=gc.C_WARN, ms=8, mec="white", mew=1.5, zorder=5, label="Pile reaches My")
    a.set_xlim(0, mm * limit)
    a.set_ylim(0, top)
    a.set_xlabel(f"Pile head movement ({gc.unit_label('settlement', us)})")
    a.set_ylabel(f"Lateral load per pile ({gc.unit_label('force', us)})")
    a.set_title("Load against head movement", fontsize=10.5, loc="left", fontweight="bold")
    a.grid(color=gc.GRID, lw=0.8)
    a.legend(fontsize=8.5, frameon=False, loc="upper left")

    c = ax[1]
    sp = lat["springs"]
    width = sp.b
    y = np.linspace(0, max(0.03, 0.08 * width), 160)
    vals = sp.p(y[:, None] * np.ones(len(z)))
    picks = list(dict.fromkeys(int(np.argmin(np.abs(lat["depth"] - site.head - d * width))) for d in (1, 2, 4, 6, 10) if d * width <= L))
    shades = ["#9ec5f4", "#6da7ec", "#3987e5", "#256abf", "#104281"]
    ends = []
    for col, j in zip(shades[-len(picks):], picks):
        c.plot(mm * y, U("force_m") * vals[:, j], color=col, lw=2)
        ends.append([U("force_m") * float(vals[-1, j]), f"{f(float(lat['depth'][j]), 'length')}"])
    high = max(v for v, _ in ends)
    ends.sort()
    last = -1.0
    for v, t in ends:  # keep the labels apart
        last = max(v, last + 0.055 * high)
        c.annotate(t, (mm * y[-1], v), (mm * y[-1] * 1.03, last), fontsize=8.5, va="center", annotation_clip=False, arrowprops=dict(arrowstyle="-", color="#c2c2c2", lw=0.8))
    c.set_xlim(0, mm * y[-1] * 1.18)
    c.set_ylim(0, 1.12 * max(high, last))
    c.set_xlabel(f"Movement y ({gc.unit_label('settlement', us)})")
    c.set_ylabel(f"Soil resistance p ({gc.unit_label('force_m', us)})")
    c.set_title("p-y curves of a single pile, by depth", fontsize=10.5, loc="left", fontweight="bold")
    c.grid(color=gc.GRID, lw=0.8)
    fig.tight_layout()
    rep.figure("Lateral load and p-y curves", fig, ("Cyclic" if lat["cyclic"] else "Static") + " load. IBC 2024 allows half of the load that moves the pile 1 in")


def _draw_settlement(rep: Report, site: Site, pile: Pile, L: float, blk: Dict[str, float], c: Dict[str, Any], g: Dict[str, Any]) -> None:
    us = rep.units
    u = gc.from_si(1.0, "length", us)
    kn = gc.from_si(1.0, "force", us)
    f = lambda v, k: gc.show_text(v, k, us)
    head, tip, B = site.head, site.head + L, blk["Bg"]
    eq, rule = g.get("footing"), g["rule"]
    mid = g["planes"][1]
    reach = max([tip] + [x["reach"] for x in (eq, mid) if x and "reach" in x])
    bottom = max(tip + 0.12 * L, min(reach, site.soils[-1].bot, tip + 2.2 * L))
    fig, ax = gc.new_figure(12.5, 5.8, 3, (1.2, 0.95, 1.15))
    a = ax[0]
    _soil_bands(a, site, bottom, us, names=True)
    half = 0.5 * B + 0.5 * (bottom - min(rule["z"], mid["z"])) + 0.15 * B
    half = min(max(half, B), 0.9 * bottom)
    a.set_xlim(-u * half, u * half)
    a.set_ylim(u * bottom, -0.08 * u * bottom)
    k = max(2, min(7, int(round((B - pile.D) / max(pile.D * 2.5, 1e-6))) + 1))
    for x in np.linspace(-(B - pile.D) / 2, (B - pile.D) / 2, k):
        a.fill_between([u * (x - pile.D / 2), u * (x + pile.D / 2)], u * head, u * tip, color=gc.C_CONCRETE, ec=gc.MUTED, lw=0.8, zorder=3)
    a.plot([-u * half, u * half], [0, 0], color=gc.INK, lw=1.5)
    for z0, w, col, name in ((rule["z"], rule["B"], gc.C_WATER, "equivalent footing"), (mid["z"], B, gc.C_ACTIVE, "neutral plane, 50% tip")):
        deep = bottom - z0
        if deep <= 0:
            continue
        a.plot([-u * w / 2, u * w / 2], [u * z0] * 2, color=col, lw=3.2, zorder=5, solid_capstyle="butt", label=f"{name}: {f(z0, 'length')}")
        for s in (-1, 1):
            a.plot([s * u * w / 2, s * u * (w / 2 + deep / 2)], [u * z0, u * bottom], color=col, lw=1.3, ls=(0, (5, 3)), zorder=5)
    if site.wt < bottom:
        a.axhline(u * site.wt, color=gc.C_WATER, lw=1.1, ls=(0, (6, 3)), zorder=1)
    a.set_xlabel(f"Across the group ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    a.set_title("Where the load enters the soil (2V:1H)", fontsize=10.5, loc="left", fontweight="bold")
    a.legend(fontsize=8.2, loc="lower center", bbox_to_anchor=(0.5, -0.32), frameon=False)

    b = ax[1]
    s = c["s"]
    q = np.concatenate([[0.0], np.cumsum(s["f"] * s["h"] * pile.perimeter)])
    z = u * s["edges"]
    b.plot(kn * (g["Qd"] + q), z, color=gc.C_ACTIVE, lw=2, label="Load + drag")
    for share, ls in ((0.0, (0, (2, 2))), (0.5, "-"), (1.0, (0, (6, 3)))):
        b.plot(kn * (share * c["Qp"] + q[-1] - q), z, color=gc.C_WATER, lw=2 if share == 0.5 else 1.4, ls=ls, label=f"Resistance, {100 * share:.0f}% tip")
    for p in g["planes"]:
        b.plot([kn * p["P"]], [u * p["z"]], "o", color=gc.INK, ms=6, mec="white", mew=1.2, zorder=5)
    b.set_ylim(u * bottom, -0.08 * u * bottom)
    b.set_xlim(left=0)
    b.set_xlabel(f"Force in one pile ({gc.unit_label('force', us)})")
    b.set_title("Neutral plane", fontsize=10.5, loc="left", fontweight="bold")
    b.legend(fontsize=8.2, loc="lower center", bbox_to_anchor=(0.5, -0.32), ncol=2, frameon=False)

    d = ax[2]
    names = [n for n, _ in g["bars"]][::-1]
    vals = [gc.from_si(v, "settlement", us) for _, v in g["bars"]][::-1]
    top = max(vals + [gc.from_si(g["limit"], "settlement", us)]) if vals else 1
    d.barh(range(len(vals)), vals, height=0.55, color=gc.C_WATER)
    for i, (n, v) in enumerate(zip(names, [x for _, x in g["bars"]][::-1])):
        d.text(vals[i] + 0.015 * top, i, f(v, "settlement"), fontsize=8.5, va="center", bbox=gc.label_box(), zorder=4)
        d.text(0, i + 0.36, n, fontsize=8.5, va="bottom", zorder=4, bbox=dict(facecolor="white", edgecolor="none", alpha=0.85, pad=0.8))
    lim = gc.from_si(g["limit"], "settlement", us)
    d.axvline(lim, color=gc.C_WARN, lw=1.3, zorder=1)
    d.text(lim, len(vals) - 0.02 + 0.3, " allowed", fontsize=8.5, color=gc.INK, va="bottom")
    d.set_yticks([])
    d.set_ylim(-0.6, len(vals) + 0.6)
    d.set_xlim(0, 1.25 * top)
    d.spines["left"].set_visible(False)
    d.set_xlabel(f"Settlement ({gc.unit_label('settlement', us)})")
    d.set_title("Group settlement by method", fontsize=10.5, loc="left", fontweight="bold")
    fig.tight_layout()
    rep.figure("Settlement of the pile group", fig, f"Long-term load {f(g['Qd'], 'force')} per pile")
