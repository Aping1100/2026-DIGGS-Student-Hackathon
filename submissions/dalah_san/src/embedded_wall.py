"""
Embedded walls in layered ground: earth and water pressures on both faces, and
the two tools that use them.

* cantilever_report(data): cantilever excavation (no support)
* supported_report(data):  supported wall - toe kick-out, basal heave, piping

Safety follows US practice: the factor is applied to the passive side only
(FHWA GEC-4 §5.5; UFC 3-220-20 p. 231-232). Active and water pressures are not factored.

Depths are positive downwards from the ground surface on the retained side.
Pressures are horizontal, in kPa.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field, replace
from typing import Any, Callable, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
import overall_stability as overall
from geo_common import GAMMA_W, InputError, Reader, Report

# Minimum safety factors, see the "wall-safety-us" entry of the knowledge base
FS_PASSIVE, FS_HEAVE, FS_PIPING = 1.5, 1.5, 1.5
KA_METHODS = ["Rankine", "Coulomb", "Caquot-Kerisel"]
AT_REST = "At-rest"  # supported walls only: a cantilever wall moves enough for active pressure
KP_METHODS = ["Caquot-Kerisel", "Rankine", "Coulomb"]
WATER_MODES = ["static-no-seepage", "static-with-seepage", "layered"]


@dataclass
class Layer:
    code: str
    top: float
    bot: float
    gamma: float
    drained: bool
    c: float
    phi: float
    su: float  # kPa, or Su/sigma'v when su_ratio is True
    su_ratio: bool = False
    dw_ret: Optional[float] = None
    dw_exc: Optional[float] = None
    seepage: bool = False


@dataclass
class Ground:
    layers: List[Layer]
    De: float
    dw_ret: float
    dw_exc: float
    water_mode: str = "static-no-seepage"
    ka_method: str = "Rankine"
    kp_method: str = "Rankine"
    delta_a: float = 0.0
    delta_p: float = 0.0
    cw_c: float = 0.0
    cw_su: float = 0.0
    q: float = 0.0
    lateral_extra: float = 0.0  # user-given uniform lateral pressure
    strips: List[Dict[str, float]] = field(default_factory=list)
    min_fluid: float = 0.0  # minimum active pressure in undrained soil above excavation level, kN/m3
    ocr: float = 1.0  # at-rest pressure in sand
    k0_clay: float = 0.6  # at-rest pressure in clay (U) layers, on effective stress
    dz: float = 0.05  # depth step
    allow_tension: bool = False  # only for reproducing textbook net-pressure solutions

    # -- stresses ----------------------------------------------------------
    def sigma_v(self, z, start: float = 0.0):
        """Total overburden at z when the ground surface is at depth `start`."""
        z = np.asarray(z, float)
        s = np.zeros_like(z)
        for i, ly in enumerate(self.layers):
            bot = math.inf if i == len(self.layers) - 1 else ly.bot
            s = s + ly.gamma * np.clip(np.minimum(z, bot) - max(ly.top, start), 0.0, None)
        return s

    def layer_at(self, z: float) -> Layer:
        for ly in self.layers:
            if z < ly.bot - 1e-9:
                return ly
        return self.layers[-1]

    def levels(self, ly: Layer) -> Tuple[float, float]:
        if self.water_mode == "layered":
            return (self.dw_ret if ly.dw_ret is None else ly.dw_ret, self.dw_exc if ly.dw_exc is None else ly.dw_exc)
        return self.dw_ret, self.dw_exc

    def pore(self, ly: Layer, z, L: float):
        """Pore water pressure (retained, excavated) for depths z inside one layer."""
        dr, dx = self.levels(ly)
        ur = np.clip(z - dr, 0.0, None) * GAMMA_W
        ux = np.clip(z - dx, 0.0, None) * GAMMA_W
        dh = dx - dr
        start_r = start_x = None
        if self.water_mode == "static-with-seepage":
            start_r, start_x = dr, max(dx, self.De)
        elif self.water_mode == "layered" and ly.seepage and ly.top < L <= (math.inf if ly is self.layers[-1] else ly.bot + 1e-9):
            # Flow around the toe inside this layer only
            start_r, start_x = max(dr, ly.top), max(dx, self.De, ly.top)
        if start_r is not None and dh > 0 and L > max(start_r, start_x):
            path = (L - start_r) + (L - start_x)
            loss = GAMMA_W * dh / path
            ur = np.clip(ur - loss * np.clip(z - start_r, 0.0, None), 0.0, None)
            ux = ux + loss * np.clip(z - start_x, 0.0, None)
        return ur, ux

    def strip_pressure(self, z):
        """Strip loads parallel to the wall, elastic solution doubled for a stiff wall."""
        out = np.zeros_like(z)
        for s in self.strips:
            d = np.clip(z - s["z"], 1e-6, None)
            a, b = max(s["a"], 1e-6), s["b"]
            t1, t2 = np.arctan(a / d), np.arctan(b / d)
            v = 2 * s["q"] / math.pi * ((t2 - t1) - np.sin(t2 - t1) * np.cos(t2 + t1))
            out = out + np.where(z > s["z"], v, 0.0)
        return out

    # -- pressures ---------------------------------------------------------
    def coefficients(self, ly: Layer) -> Dict[str, float]:
        if ly.drained:
            phi = ly.phi
            ka = gc.at_rest_k0(phi, self.ocr) if self.ka_method == AT_REST else gc.horizontal_ka(phi, self.ka_method, self.delta_a)
            kp = gc.horizontal_kp(phi, self.kp_method, self.delta_p)
            adh = self.cw_c
        else:
            phi, ka, kp, adh = 0.0, 1.0, 1.0, self.cw_su
        wa = 0.0 if self.ka_method == "Rankine" else adh
        wp = 0.0 if self.kp_method == "Rankine" else adh
        kac = 0.0 if self.ka_method == AT_REST else 2 * math.sqrt(ka * (1 + wa))  # cohesion does not reduce at-rest pressure
        return dict(phi=phi, ka=ka, kp=kp, kac=kac, kpc=2 * math.sqrt(kp * (1 + wp)))

    def strength(self, ly: Layer, sv_eff):
        if ly.drained:
            return np.full_like(sv_eff, ly.c)
        return ly.su * np.clip(sv_eff, 0.0, None) if ly.su_ratio else np.full_like(sv_eff, ly.su)

    def pressures(self, L: float, fs: float = 1.0) -> Dict[str, np.ndarray]:
        """
        Arrays over short intervals [z1, z2]; every quantity has shape (2, n) for the
        two ends of each interval, so that jumps at layer boundaries stay sharp.
        fs reduces the passive side: the whole passive soil pressure in drained soil,
        the strength (Su) in undrained soil, where the overburden also contains water.
        """
        cuts = {0.0, self.De, L}
        for ly in self.layers:
            cuts.update((ly.top, ly.bot, *self.levels(ly)))
        cuts.update(s["z"] for s in self.strips)
        pts = sorted(c for c in cuts if 0.0 <= c <= L + 1e-12)
        zs = [pts[0]]
        for a, b in zip(pts[:-1], pts[1:]):
            if b - a < 1e-9:
                continue
            zs.extend(np.linspace(a, b, max(1, math.ceil((b - a) / self.dz)) + 1)[1:])
        zs = np.array(zs)
        z = np.vstack([zs[:-1], zs[1:]])
        mid = z.mean(axis=0)
        keys = ("a_ret", "p_exc", "p_ret", "a_exc", "u_ret", "u_exc", "extra", "sv", "svx")
        out = {k: np.zeros_like(z) for k in keys}
        flooded = GAMMA_W * max(0.0, self.De - self.dw_exc) if self.water_mode != "layered" else 0.0
        for i, ly in enumerate(self.layers):
            last = i == len(self.layers) - 1
            m = (mid >= ly.top) & (mid < (math.inf if last else ly.bot))
            if not m.any():
                continue
            zz = z[:, m]
            sv = self.sigma_v(zz)
            svx = self.sigma_v(zz, self.De) + flooded
            ur, ux = self.pore(ly, zz, L)
            k = self.coefficients(ly)
            below = mid[m] > self.De
            eff_r = np.clip(sv - ur, 0.0, None)
            eff_x = np.clip(svx - ux, 0.0, None)
            sr, sx = self.strength(ly, eff_r), self.strength(ly, eff_x)
            if ly.drained:
                vr, vx, wr, wx = eff_r, eff_x, ur, ux
            else:  # total stress: water is already inside the total overburden
                vr, vx, wr, wx = sv, svx, np.zeros_like(ur), np.zeros_like(ux)
            a_ret = k["ka"] * (vr + self.q) - k["kac"] * sr
            if self.ka_method == AT_REST and not ly.drained:
                a_ret = np.maximum(self.k0_clay * (eff_r + self.q) + ur, a_ret)  # never below active
            a_exc = k["ka"] * vx - k["kac"] * sx
            if not self.allow_tension:
                floor = np.zeros_like(zz)
                if not ly.drained:
                    floor = np.where(below, 0.0, self.min_fluid * zz)
                a_ret = np.maximum(a_ret, floor)
                a_exc = np.maximum(a_exc, 0.0)
            f_v, f_s = (fs, fs) if ly.drained else (1.0, fs)
            out["a_ret"][:, m] = a_ret
            out["p_ret"][:, m] = k["kp"] * vr / f_v + k["kpc"] * sr / f_s
            out["p_exc"][:, m] = np.where(below, k["kp"] * vx / f_v + k["kpc"] * sx / f_s, 0.0)
            out["a_exc"][:, m] = np.where(below, a_exc, 0.0)
            out["u_ret"][:, m] = wr
            # A flooded pit also presses on the wall above excavation level
            pit = np.clip(zz - self.dw_exc, 0, None) * GAMMA_W if flooded else np.zeros_like(zz)
            out["u_exc"][:, m] = np.where(below, wx, pit)
            out["sv"][:, m], out["svx"][:, m] = sv, svx
        out["extra"] = self.strip_pressure(z) + self.lateral_extra
        out["z"], out["h"] = z, z[1] - z[0]
        return out


def _force(p: np.ndarray, h: np.ndarray) -> np.ndarray:
    return 0.5 * (p[0] + p[1]) * h


def _moment_about(p: np.ndarray, z: np.ndarray, h: np.ndarray, z0: float) -> np.ndarray:
    """Integral of p·(z - z0) over each interval (p linear in z)."""
    d1, d2 = z[0] - z0, z[1] - z0
    return h / 6 * (2 * p[0] * d1 + p[0] * d2 + p[1] * d1 + 2 * p[1] * d2)


# ---------------------------------------------------------------------------
# Cantilever wall: full equilibrium with a rotation point near the toe
# ---------------------------------------------------------------------------
def cantilever_state(g: Ground, L: float, fs: float) -> Dict[str, Any]:
    """
    Forces are in equilibrium by choosing the pivot depth; `residual` is the remaining
    moment about the toe (positive: the wall is too short for this fs).
    """
    p = g.pressures(L, fs)
    z, h = p["z"], p["h"]
    net = p["a_ret"] + p["u_ret"] + p["extra"] - p["p_exc"] - p["u_exc"]
    cum = np.concatenate([[0.0], np.cumsum(_force(net, h))])
    nodes = np.concatenate([[z[0, 0]], z[1]])
    after = np.concatenate([net[0], [net[1, -1]]])  # value just below each node
    toe = p["p_ret"][1, -1] + p["u_ret"][1, -1] - p["a_exc"][1, -1] - p["u_exc"][1, -1]
    out = dict(p=p, net=net, nodes=nodes, toe=float(toe), pivot=None, residual=math.inf)
    if cum[-1] > 0:  # resistance in front is smaller than the load even without the pivot
        return out
    F = cum + 0.5 * (after + toe) * (L - nodes)
    F[-1] = cum[-1]
    idx = np.where((F[:-1] > 0) & (F[1:] <= 0) & (nodes[1:] > g.De))[0]
    if not len(idx):
        return out
    i = int(idx[-1])
    t = F[i] / (F[i] - F[i + 1])
    zp = nodes[i] + t * h[i]
    pz = net[0, i] + t * (net[1, i] - net[0, i])
    m = -_moment_about(net, z, h, L)[:i].sum()
    part = np.array([[net[0, i]], [pz]])
    m -= _moment_about(part, np.array([[nodes[i]], [zp]]), np.array([zp - nodes[i]]), L)[0]
    m -= _moment_about(np.array([[pz], [toe]]), np.array([[zp], [L]]), np.array([L - zp]), L)[0]
    out.update(pivot=float(zp), p_pivot=float(pz), residual=float(m), index=i)
    return out


def _bisect(fn, lo: float, hi: float, tol: float = 1e-4) -> float:
    """fn(lo) > 0 >= fn(hi)"""
    for _ in range(80):
        mid = 0.5 * (lo + hi)
        if fn(mid) > 0:
            lo = mid
        else:
            hi = mid
        if hi - lo < tol:
            break
    return hi


def cantilever_length(g: Ground, fs: float) -> Optional[float]:
    """Shortest wall in equilibrium with the passive side divided by fs; None if there is none."""
    De = g.De
    step = max(0.1, 0.05 * De)
    lo = De + 0.02
    if cantilever_state(g, lo, fs)["residual"] <= 0:
        return lo
    L = lo
    while L < De + max(8 * De, 20.0):
        L += step
        if cantilever_state(g, L, fs)["residual"] <= 0:
            return _bisect(lambda x: cantilever_state(g, x, fs)["residual"], L - step, L, 1e-3)
    return None


def cantilever_fs(g: Ground, L: float) -> Optional[float]:
    """Factor on passive resistance that brings a wall of length L to equilibrium."""
    if cantilever_state(g, L, 10.0)["residual"] <= 0:
        return math.inf
    if cantilever_state(g, L, 0.3)["residual"] > 0:
        return None
    return _fs_root(lambda x: cantilever_state(g, L, x)["residual"], 0.3, 10.0)


def _fs_root(resid, lo: float, hi: float) -> float:
    """resid(lo) <= 0 < resid(hi); returns the largest factor that still holds."""
    for _ in range(60):
        mid = 0.5 * (lo + hi)
        if resid(mid) > 0:
            hi = mid
        else:
            lo = mid
        if hi - lo < 5e-4:
            break
    return lo


def shear_moment(s: Dict[str, Any], L: float) -> Dict[str, np.ndarray]:
    """Shear and bending moment along the wall for an equilibrium state."""
    z, h, net = s["p"]["z"], s["p"]["h"], s["net"].copy()
    zp, pz, toe = s["pivot"], s["p_pivot"], s["toe"]
    line = lambda x: pz + (toe - pz) * (x - zp) / (L - zp)
    for end in (0, 1):
        m = z[end] > zp
        net[end, m] = line(z[end, m])
    V = np.concatenate([[0.0], np.cumsum(_force(net, h))])
    dM = V[:-1] * h + h ** 2 / 6 * (2 * net[0] + net[1])
    M = np.concatenate([[0.0], np.cumsum(dM)])
    return dict(z=s["nodes"], V=V, M=M, net=net)


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def read_ground(data: Dict[str, Any], supported: bool) -> Tuple[Ground, Reader]:
    r = Reader(data)
    De = r.num("de", "Excavation depth", "length", positive=True, hi=100)
    su_ratio = r.choice("su_mode", "Su input", ["ratio", "value"], "value") == "ratio"
    total = r.choice("clay_method", "Clay method", ["total_stress", "effective_stress"], "total_stress") == "total_stress"
    rows = data.get("layers") or []
    if not rows:
        raise InputError("Enter at least one soil layer.")
    if len(rows) > 40:
        raise InputError("At most 40 soil layers are supported.")
    layers: List[Layer] = []
    top = 0.0
    mode = r.choice("water_mode", "Water pressure mode", WATER_MODES, "static-no-seepage")
    for i, row in enumerate(rows, 1):
        lr = Reader(row, r.units)
        name = f"Layer {i}"
        bot = lr.num("bottom", f"{name} bottom depth", "length", positive=True)
        if bot <= top + 1e-6:
            raise InputError(f"{name}: the bottom depth must be deeper than the layer above ({gc.show_text(top, 'length', r.units)}).")
        undrained = str(row.get("type", "D")).upper() == "U"
        drained = not (undrained and total)
        su = c = phi = 0.0
        if drained:
            c = lr.num("c", f"{name} c'", "stress", 0.0, lo=0)
            phi = lr.num("phi", f"{name} φ'", "angle", None if undrained else 0.0, lo=0, hi=50)
            if c == 0 and phi == 0:
                raise InputError(f"{name}: enter φ' and/or c'.")
        else:
            su = lr.num("su", f"{name} Su", "coef" if su_ratio else "stress", positive=True)
            if su_ratio and su > 3:
                raise InputError(f"{name}: Su/σ'v = {su:g} is too large for a ratio. Choose 'Su value' if you meant a strength.")
        layers.append(Layer(
            code=str(row.get("code") or f"L{i}")[:20], top=top, bot=bot, gamma=lr.num("gamma", f"{name} unit weight", "gamma", positive=True, lo=5, hi=30),
            drained=drained, c=c, phi=phi, su=su, su_ratio=su_ratio,
            dw_ret=lr.opt("dw_ret", f"{name} retained water level", "length", lo=0) if mode == "layered" else None,
            dw_exc=lr.opt("dw_exc", f"{name} excavation water level", "length", lo=0) if mode == "layered" else None,
            seepage=str(row.get("seepage") or "") in ("H", "seepage"),
        ))
        top = bot
    strips = []
    for i, s in enumerate(data.get("strips") or [], 1):
        sr = Reader(s, r.units)
        a = sr.num("a", f"Strip load {i}: near edge A", "length", lo=0)
        b = sr.num("b", f"Strip load {i}: far edge B", "length", positive=True)
        if b <= a:
            raise InputError(f"Strip load {i}: B must be larger than A.")
        strips.append(dict(z=sr.num("z", f"Strip load {i}: depth Z", "length", 0.0, lo=0), a=a, b=b,
                           q=sr.num("q", f"Strip load {i}: Q", "stress", lo=0)))
    g = Ground(
        layers=layers, De=De,
        dw_ret=r.num("dw_ret", "Retained side water level", "length", lo=0),
        dw_exc=r.num("dw_exc", "Excavation side water level", "length", lo=0),
        water_mode=mode,
        ka_method=r.choice("ka_method", "Ka method", KA_METHODS + ([AT_REST] if supported else []), "Rankine"),
        kp_method=r.choice("kp_method", "Kp method", KP_METHODS, "Caquot-Kerisel"),
        delta_a=r.num("delta_a", "δa/φ'", "coef", 0.0, lo=0, hi=1), delta_p=r.num("delta_p", "δp/φ'", "coef", 0.0, lo=0, hi=1),
        cw_c=r.num("cw_c", "cw/c'", "coef", 0.0, lo=0, hi=1), cw_su=r.num("cw_su", "cw/Su", "coef", 0.0, lo=0, hi=1),
        q=r.num("surcharge_q", "Surcharge q", "stress", 0.0, lo=0),
        lateral_extra=r.num("surcharge_sh", "Lateral surcharge pressure", "stress", 0.0, lo=0),
        strips=strips,
        ocr=r.num("ocr", "Overconsolidation ratio OCR", "coef", 1.0, lo=1, hi=20), k0_clay=r.num("k0_clay", "K0 of clay", "coef", 0.6, lo=0.3, hi=2),
        min_fluid=r.num("min_fluid", "Minimum active pressure", "gamma", 5.0, lo=0, hi=15),
    )
    if g.dw_exc < g.dw_ret:
        raise InputError("The excavation side water level must not be higher than the retained side level.")
    return g, r


def _common_notes(rep: Report, g: Ground, L: float) -> None:
    us = rep.units
    rep.notes += [
        "Results are per unit length of wall, for unfactored (service) loads.",
        "Factor of safety is applied to the passive side only: passive pressure in sand, and Su on the passive side in clay, are divided by FS until the wall is just in equilibrium. Active and water pressures are not factored.",
        "Soil tension is ignored (active pressure is never negative).",
    ]
    if any(not ly.drained for ly in g.layers):
        rep.notes.append("Clay (U) layers use total stress with Su; their water pressure is already inside the total stress.")
        if g.min_fluid > 0:
            rep.notes.append(f"Above excavation level, active pressure in clay is taken as at least {gc.show_text(g.min_fluid, 'gamma', us)} × depth.")
    rep.notes.append("Not checked here: wall deflection and ground settlement.")
    last = g.layers[-1]
    if L > last.bot + 1e-6:
        rep.warnings.append(f"The wall is deeper than the last soil layer ({gc.show_text(last.bot, 'length', us)}); that layer was extended downwards.")
    if g.water_mode != "layered" and g.dw_exc < g.De - 1e-6:
        rep.warnings.append("The excavation side water level is above the excavation bottom, so the pit is treated as flooded. For a dry pit enter a level at or below the excavation depth.")
    if g.water_mode == "layered":
        p = g.pressures(L)
        z = p["z"].mean(axis=0)
        ux = np.zeros_like(z)
        for ly in g.layers:
            m = (z >= ly.top) & (z < ly.bot)
            ux[m] = g.pore(ly, z[m], L)[1]
        if np.any((z > g.De) & (p["svx"].mean(axis=0) < ux)):
            rep.warnings.append("Water pressure below the excavation exceeds the soil weight above it (uplift). Check the Uplift/Sand Boil tab and lower the water level in that layer.")


def _inputs(rep: Report, g: Ground, L: float) -> None:
    for lab, v, k in (("Excavation depth De", g.De, "length"), ("Wall length DL", L, "length"),
                      ("Retained side water level", g.dw_ret, "length"), ("Excavation side water level", g.dw_exc, "length"),
                      ("Water pressure mode", g.water_mode, "text"), ("Ka method", g.ka_method, "text"), ("Kp method", g.kp_method, "text"),
                      ("δa/φ'", g.delta_a, "factor"), ("δp/φ'", g.delta_p, "factor"), ("Surcharge q", g.q, "stress")):
        rep.input(lab, v, k)
    ratio = any(not ly.drained and ly.su_ratio for ly in g.layers)
    rep.table("Soil layers", [("Layer", "text"), ("Drainage", "text"), ("Top", "length"), ("Bottom", "length"), ("γ", "gamma"), ("c'", "stress"),
                              ("φ'", "angle"), ("Su/σ'v" if ratio else "Su", "coef" if ratio else "stress")],
              [[ly.code, "D" if ly.drained else "U", ly.top, ly.bot, ly.gamma, ly.c if ly.drained else "-", ly.phi if ly.drained else "-",
                "-" if ly.drained else ly.su] for ly in g.layers])
    if g.water_mode == "layered":
        rep.table("Water levels used in each layer", [("Layer", "text"), ("Retained side", "length"), ("Excavation side", "length"), ("Seepage around toe", "text")],
                  [[ly.code, *g.levels(ly), "Yes" if ly.seepage else "No"] for ly in g.layers])
    if g.strips:
        rep.table("Strip loads", [("Depth Z", "length"), ("A", "length"), ("B", "length"), ("Q", "stress")],
                  [[s["z"], s["a"], s["b"], s["q"]] for s in g.strips])


def _pressure_table(rep: Report, g: Ground, p: Dict[str, np.ndarray], fs: float) -> None:
    z = p["z"]
    keys = sorted({0.0, g.De, float(z[1, -1]), *[ly.bot for ly in g.layers], *[d for ly in g.layers for d in g.levels(ly)]})
    rows = []
    for a, b in zip(keys[:-1], keys[1:]):
        m = (z[0] >= a - 1e-9) & (z[1] <= b + 1e-9)
        if not m.any():
            continue
        i, j = np.where(m)[0][[0, -1]]
        name = g.layer_at((a + b) / 2).code
        for e, k in ((0, i), (1, j)):
            rows.append([name, z[e, k], p["a_ret"][e, k], p["u_ret"][e, k], p["extra"][e, k], p["p_exc"][e, k], p["u_exc"][e, k]])
    rep.table("Horizontal pressures on the wall", [("Layer", "text"), ("Depth", "length"), ("Active soil", "stress"), ("Water, retained", "stress"),
              ("Strip / lateral load", "stress"), ("Passive soil", "stress"), ("Water, excavated", "stress")], rows,
              note=f"Passive side divided by FS = {fs:.2f}")
    rep.table("Earth pressure coefficients (horizontal)", [("Layer", "text"), ("φ'", "angle"), ("Ka", "coef"), ("Kp", "coef")],
              [[ly.code, k["phi"], k["ka"], k["kp"]] for ly in g.layers for k in [g.coefficients(ly)]],
              note="Before the factor of safety; clay (U) uses total stress")


# ---------------------------------------------------------------------------
# Drawing
# ---------------------------------------------------------------------------
def _draw_ground(ax, g: Ground, L: float, bottom: float, us: str, ds: Optional[float] = None, width: float = 1.0):
    ln = lambda v: gc.from_si(v, "length", us)
    f = lambda v, k: gc.show_text(v, k, us)
    for i, ly in enumerate(g.layers):
        bot = bottom if i == len(g.layers) - 1 else min(ly.bot, bottom)
        if ly.top >= bottom:
            break
        col = gc.C_SAND if ly.drained else gc.C_CLAY
        ax.fill_between([0, width], ln(ly.top), ln(bot), color=col, lw=0)
        if bot > g.De:
            ax.fill_between([-width, 0], ln(max(ly.top, g.De)), ln(bot), color=col, lw=0)
        ax.plot([0, width], [ln(bot)] * 2, color="#a08c6c", lw=0.8)
        if bot > g.De:
            ax.plot([-width, 0], [ln(bot)] * 2, color="#a08c6c", lw=0.8)
        if ly.drained:
            s = f"φ'={ly.phi:g}°" + (f", c'={f(ly.c, 'stress')}" if ly.c else "")
        else:
            s = f"Su/σ'v={ly.su:g}" if ly.su_ratio else f"Su={f(ly.su, 'stress')}"
        if (bot - ly.top) > 0.035 * bottom:
            ax.text(width * 0.97, ln((ly.top + bot) / 2), f"{ly.code}  {s}", fontsize=8.5, ha="right", va="center", color=gc.INK, zorder=6)
    ax.plot([0, width], [0, 0], color=gc.INK, lw=1.6)
    ax.plot([-width, 0], [ln(g.De)] * 2, color=gc.INK, lw=1.6)
    ax.plot([0, 0], [0, ln(L)], color=gc.INK, lw=5, solid_capstyle="butt")
    if g.water_mode == "layered":
        ax.text(-width * 0.97, ln(bottom) * 0.985, "water levels by layer: see table", fontsize=8, va="bottom", bbox=gc.label_box())
    else:
        for x0, x1, d, va in ((0.02 * width, width, g.dw_ret, "bottom"), (-width, -0.02 * width, g.dw_exc, "top")):
            if 0 <= d <= bottom:
                ax.plot([x0, x1], [ln(d)] * 2, color=gc.C_WATER, lw=1.6, ls=(0, (6, 3)))
                pad = (-0.006 if va == "bottom" else 0.01) * ln(bottom)
                ax.text(x0 + 0.03 * width, ln(d) + pad, f"water {f(d, 'length')}", fontsize=8, va=va, bbox=gc.label_box())
    if ds is not None:
        ax.plot([-width, 0], [ln(ds)] * 2, color=gc.MUTED, lw=4)
        ax.text(-width * 0.97, ln(ds) - 0.012 * ln(bottom), f"lowest support {f(ds, 'length')}", fontsize=8.5, va="bottom")
    ax.text(-width * 0.97, ln(g.De) - 0.012 * ln(bottom), f"De = {f(g.De, 'length')}", fontsize=8.5, va="bottom", bbox=gc.label_box())
    ax.text(-0.03, ln(L), f"DL = {f(L, 'length')}", fontsize=8.5, ha="right", va="top", bbox=gc.label_box())
    if g.q > 0:
        for i in range(6):
            x = 0.1 + 0.8 * i / 5 * width
            ax.annotate("", (x, 0), (x, -0.05 * ln(bottom)), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1))
        ax.text(0.5 * width, -0.06 * ln(bottom), f"q = {f(g.q, 'stress')}", fontsize=8.5, ha="center", va="bottom")
    ax.set_xlim(-width, width)
    ax.set_ylim(ln(bottom), -0.1 * ln(bottom))
    ax.set_xticks([])
    ax.spines["bottom"].set_visible(False)
    ax.set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    ax.set_title("Section", fontsize=10.5, loc="left", fontweight="bold")


def _draw_pressures(ax, g: Ground, p: Dict[str, np.ndarray], us: str, title: str, zmin: float = 0.0):
    ln = lambda v: gc.from_si(v, "length", us)
    st = lambda v: gc.from_si(v, "stress", us)
    z = ln(p["z"].T.reshape(-1))
    flat = lambda a: st(a.T.reshape(-1))
    drive_soil = flat(p["a_ret"] + p["extra"])
    drive = drive_soil + flat(p["u_ret"])
    res_soil = flat(p["p_exc"])
    res = res_soil + flat(p["u_exc"])
    ax.fill_betweenx(z, 0, drive_soil, color=gc.C_ACTIVE, alpha=0.4, lw=0, label="Active soil + surcharge")
    ax.fill_betweenx(z, drive_soil, drive, color=gc.C_WATER, alpha=0.4, lw=0, label="Water")
    ax.fill_betweenx(z, -res_soil, 0, color=gc.C_PASSIVE, alpha=0.4, lw=0, label="Passive soil")
    ax.fill_betweenx(z, -res, -res_soil, color=gc.C_WATER, alpha=0.4, lw=0)
    ax.plot(drive, z, color=gc.C_ACTIVE, lw=1.6)
    ax.plot(-res, z, color=gc.C_PASSIVE, lw=1.6)
    ax.axvline(0, color=gc.INK, lw=1.4)
    ax.axhline(ln(g.De), color=gc.MUTED, lw=0.9, ls=(0, (4, 3)))
    ax.set_xlabel(f"Pressure ({gc.unit_label('stress', us)})")
    from matplotlib.ticker import FuncFormatter, MaxNLocator
    ax.xaxis.set_major_locator(MaxNLocator(6))
    ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{abs(v):g}"))
    ax.grid(axis="x", color=gc.GRID, lw=0.8)
    ax.set_axisbelow(True)
    ax.legend(loc="upper left", fontsize=8, frameon=True, framealpha=0.85, edgecolor="none")
    ax.set_title(title, fontsize=10.5, loc="left", fontweight="bold")


# ---------------------------------------------------------------------------
# Earth pressure methods side by side
# ---------------------------------------------------------------------------
PRESSURE_REFS = ["earth-pressure-methods", "rankine", "coulomb", "caquot-kerisel"]


def _compare_methods(rep: Report, g: Ground, L: float, actives: List[str], required: float,
                     fs_of: Callable[[Ground], Optional[float]], need_of: Callable[[Ground], Optional[float]]) -> None:
    """The same wall with every active and passive method; the checks use the method chosen in the form."""
    us = rep.units
    over = g.delta_p > gc.COULOMB_KP_LIMIT and any(ly.drained and ly.phi > 0 for ly in g.layers)
    rows, found = [], []
    for ka in actives:
        for kp in KP_METHODS:
            gr = replace(g, ka_method=ka, kp_method=kp, dz=0.25)
            chosen = (ka, kp) == (g.ka_method, g.kp_method)
            use = ["Chosen"] if chosen else []
            if kp == "Coulomb" and over:
                use.append("not for design: passive too high")
            try:
                fs = fs_of(gr) or 0.0
                need = need_of(gr)
            except InputError:
                rows.append([ka, kp, "-", "-", "-", "no solution"])
                continue
            found.append((ka, kp, fs, need))
            rows.append([ka, kp, fs, "none" if need is None else need, "OK" if fs >= required - 5e-4 else "NG", "; ".join(use)])
    rep.table("Result with each earth pressure method",
              [("Active side", "text"), ("Passive side", "text"), ("FS", "factor"), (f"Wall length needed, FS = {required:g}", "length"), ("Result", "text"), ("Note", "text")],
              rows, note="Lateral stability of the same wall. The checks above use the row marked Chosen.")

    sand = [ly for ly in g.layers if ly.drained and ly.phi > 0]
    if sand:
        def kp_text(ly, method):
            try:
                return gc.horizontal_kp(ly.phi, method, g.delta_p)
            except InputError:
                return "-"
        rep.table("Earth pressure coefficients with each method (horizontal)",
                  [("Layer", "text"), ("φ'", "angle"), *[(f"Ka {m}", "coef") for m in KA_METHODS], ("K0 at rest", "coef"), *[(f"Kp {m}", "coef") for m in KP_METHODS]],
                  [[ly.code, ly.phi, *[gc.horizontal_ka(ly.phi, m, g.delta_a) for m in KA_METHODS], gc.at_rest_k0(ly.phi, g.ocr), *[kp_text(ly, m) for m in KP_METHODS]] for ly in sand],
                  note=f"Sand (D) layers. Wall friction δa/φ' = {g.delta_a:.2f}, δp/φ' = {g.delta_p:.2f}; Rankine ignores wall friction.")

    if g.kp_method == "Coulomb" and over:
        rep.warnings.append("Coulomb passive pressure is too high when δp/φ' is above 0.4. UFC 3-220-20 (2025) asks for the log spiral method: choose Caquot-Kerisel for design.")
    safe = [f for f in found if not (f[1] == "Coulomb" and over) and (f[0] == AT_REST) == (g.ka_method == AT_REST)]
    if safe:
        lo, hi = min(safe, key=lambda f: f[2]), max(safe, key=lambda f: f[2])
        if lo[2] < required - 5e-4 <= hi[2]:
            rep.warnings.append(f"The result depends on the earth pressure method: FS is {lo[2]:.2f} with {lo[0]} active and {lo[1]} passive pressure, below the required {required:g}. See the figure and table that compare the methods.")

    fig, ax = gc.new_figure(11.5, 5.8, 2)
    z_, s_ = (lambda v: gc.from_si(v, "length", us)), (lambda v: gc.from_si(v, "stress", us))
    for a, methods, key, title in ((ax[0], actives, "a_ret", "Active side, soil only"), (ax[1], KP_METHODS, "p_exc", "Passive side, soil only, before FS")):
        for m in methods:
            try:
                p = replace(g, **{"ka_method" if key == "a_ret" else "kp_method": m}).pressures(L)
            except InputError:
                continue
            col, dash = gc.METHOD_STYLE[m]
            keep = np.ones(p["z"].shape[1], bool) if key == "a_ret" else p["z"][0] >= g.De - 1e-9
            a.plot(s_(p[key][:, keep].T.reshape(-1)), z_(p["z"][:, keep].T.reshape(-1)), color=col, ls=dash, lw=2.6 if m in (g.ka_method, g.kp_method) else 1.8,
                   label=m + (" (chosen)" if m == (g.ka_method if key == "a_ret" else g.kp_method) else ""))
        a.axhline(z_(g.De), color=gc.MUTED, lw=0.9, ls=(0, (4, 3)))
        a.text(1.0, z_(g.De), "excavation bottom ", transform=a.get_yaxis_transform(), fontsize=8.5, ha="right", va="bottom", color=gc.MUTED)
        a.set_ylim(z_(L), 0)
        a.set_xlim(left=0)
        a.set_xlabel(f"Pressure ({gc.unit_label('stress', us)})")
        a.grid(color=gc.GRID, lw=0.8)
        a.set_axisbelow(True)
        a.legend(loc="upper right", fontsize=8.5, frameon=True, framealpha=0.9, edgecolor="none")
        a.set_title(title, fontsize=10.5, loc="left", fontweight="bold")
    ax[0].set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    fig.tight_layout()
    note = "Clay (U) layers show total pressure, which includes water." if any(not ly.drained for ly in g.layers) else ""
    rep.figure("Earth pressure by method", fig, note)
    rep.raw["methods"] = found


def apparent_pressure(g: Ground, L: float, B: Optional[float], d1: float, ds: float) -> Dict[str, Any]:
    """
    Apparent (empirical) pressure envelopes over the excavated height, soil only.
    UFC 3-220-20 (2025) Figures 4-51 to 4-53; FHWA GEC-4 §5.2.4 to §5.2.7.
    Each envelope: name, largest pressure p, points (depth, pressure), total load, source.
    """
    H = g.De
    bare = replace(g, q=0.0, strips=[], lateral_extra=0.0, ka_method="Rankine")
    cut = [(ly, min(ly.bot if ly is not g.layers[-1] else math.inf, H) - ly.top) for ly in g.layers if ly.top < H - 1e-9]
    sand = sum(t for ly, t in cut if ly.drained)
    H1, Hn = d1, H - ds  # ground surface to top support; lowest support to excavation bottom
    z = np.linspace(0, H, 401)
    z = 0.5 * (z[1:] + z[:-1])
    out: List[Dict[str, Any]] = []

    def add(name, pts, source):
        total = sum(0.5 * (a[1] + b[1]) * (b[0] - a[0]) for a, b in zip(pts[:-1], pts[1:]))
        out.append(dict(name=name, p=max(v for _, v in pts), pts=pts, total=total, source=source))

    def anchored(name, total, source):
        if Hn >= H - 1e-9 or abs(d1 - ds) < 1e-9:  # one support level
            p = total / (2 * H / 3)
            pts = [(0, 0), (2 * H1 / 3, p), (2 * H1 / 3 + H / 3, p), (H, 0)]
        else:
            p = total / (H - H1 / 3 - Hn / 3)
            pts = [(0, 0), (2 * H1 / 3, p), (H - 2 * Hn / 3, p), (H, 0)]
        add(name, pts, source)

    if sand > H - 1e-6:
        base = g.layer_at(H - 1e-6)
        sv = float(g.sigma_v(np.array([H]))[0]) - float(g.pore(base, np.array([H]), L)[0][0])
        phi = sum(ly.phi * t for ly, t in cut) / H
        p = 0.65 * gc.rankine_ka(phi) * sv
        add("Braced (Terzaghi-Peck)", [(0, 0), (0, p), (H, p), (H, 0)], "UFC Fig. 4-51")
        anchored("Anchored (FHWA)", p * H, "UFC Fig. 4-51; GEC-4 §5.2.4")
        return dict(kind=f"sand, average φ' = {phi:.0f}°", rows=out, N=None)
    if sand < 1e-6:
        gh = float(g.sigma_v(np.array([H]))[0])
        su = 0.0
        for ly, t in cut:
            m = (z >= ly.top) & (z < ly.top + t)
            su += float(g.strength(ly, np.clip(g.sigma_v(z[m]) - g.pore(ly, z[m], L)[0], 0, None)).mean()) * t / H if m.any() else 0.0
        N = gh / su
        if N <= 4:
            p = 0.4 * gh
            add("Braced (Terzaghi-Peck)", [(0, 0), (H / 4, p), (3 * H / 4, p), (H, 0)], "UFC Fig. 4-53, upper value 0.4·γ·H")
            H1_, Hn_ = H1, Hn
            top, low = (2 * H1_ / 3, H - 2 * Hn_ / 3) if abs(d1 - ds) > 1e-9 else (2 * H1_ / 3, 2 * H1_ / 3 + H / 3)
            add("Anchored (FHWA)", [(0, 0), (top, p), (low, p), (H, 0)], "UFC Fig. 4-53; GEC-4 §5.2.5, upper value 0.4·γ·H")
            return dict(kind=f"stiff clay, γ·H/Su = {N:.1f}", rows=out, N=N)
        hv = heave(replace(g, q=0.0, strips=[]), L, B, False)
        m = min(1.0, 0.4 * hv["fs"]) if hv else 1.0
        p = max(1 - 4 * m / N, 0.3) * gh
        soft = lambda v: [(0, 0), (H / 4, v), (H, v), (H, 0)]
        add("Braced (Terzaghi-Peck)", soft(p), f"UFC Fig. 4-52 with m = {m:.2f}; not less than 0.3·γ·H")
        ka = 0.22
        if N > 5.14 and hv:
            if math.isinf(hv["B1"]):
                ka = None
            else:
                ka = max(ka, 1 - 4 / N + 2 * math.sqrt(2) * hv["B1"] / H * (1 - 5.14 * hv["sub"] / gh))
        elif N > 5.14:
            ka = max(ka, 1 - 4 / N)
        if ka is not None:
            add("Anchored (FHWA, Henkel)", soft(ka * gh), "UFC Fig. 4-52; GEC-4 §5.2.6")
        return dict(kind=f"soft to medium clay, γ·H/Su = {N:.1f}", rows=out, N=N, no_width=ka is None)
    p = bare.pressures(L)
    m = p["z"][1] <= H + 1e-9
    active = float(_force(p["a_ret"][:, m], p["h"][m]).sum())
    anchored("Layered ground (FHWA)", 1.3 * active, "GEC-4 §5.2.7: 1.3 × active load")
    return dict(kind="sand and clay layers", rows=out, N=None, layered=True)


def _support_loads(rep: Report, g: Ground, L: float, B: Optional[float], d1: float, ds: float, low_heave: bool) -> None:
    us, H = rep.units, g.De
    ap = apparent_pressure(g, L, B, d1, ds)
    bare = replace(g, q=0.0, strips=[], lateral_extra=0.0)
    lines, rows = {}, []
    for m in KA_METHODS + [AT_REST]:
        p = replace(bare, ka_method=m).pressures(L)
        k = p["z"][1] <= H + 1e-9
        lines[m] = (p["z"][:, k].T.reshape(-1), p["a_ret"][:, k].T.reshape(-1), float(_force(p["a_ret"][:, k], p["h"][k]).sum()))
        rows.append([m, float(p["a_ret"][:, k].max()), lines[m][2], "Theory" if m != AT_REST else "Theory: wall that cannot move"])
    rows += [[a["name"], a["p"], a["total"], a["source"]] for a in ap["rows"]]
    rep.table("Soil load on the wall above the excavation bottom, by method",
              [("Method", "text"), ("Largest pressure", "stress"), ("Total load", "force_m"), ("Basis", "text")], rows,
              note=f"Cut in {ap['kind']}. Soil only: add water pressure in sand, and surcharge. "
                   "Use the apparent pressure diagrams (braced or anchored) for struts, anchors and the wall above the excavation bottom, not for the wall depth.")
    rep.rule("Load on struts and anchors", "Apparent pressure diagram for the soil and support type", "UFC 3-220-20 (2025) §4-8.3; FHWA GEC-4 §5.2", False)
    if ap.get("no_width"):
        rep.warnings.append("The anchored-wall pressure in this soft clay depends on the excavation width. Enter the width to get it.")
    if ap.get("layered") and low_heave:
        rep.warnings.append("The FHWA method for layered ground does not cover failure below the excavation bottom. Basal heave is too low here, so do not use that load.")
    if H < 6.1:
        rep.notes.append("The apparent pressure diagrams come from cuts deeper than about 6 m (20 ft). For a shallower cut compare them with the active pressure.")
    if ap["N"] and ap["N"] <= 4:
        rep.notes.append("Stiff clay: the diagram uses the upper value 0.4·γ·H; 0.2·γ·H is allowed for small movement and a short construction time. For a permanent wall also compare with 0.65·Ka·γ·H² using the drained friction angle (GEC-4 §5.2.5).")

    z_, s_ = (lambda v: gc.from_si(v, "length", us)), (lambda v: gc.from_si(v, "stress", us))
    n = len(ap["rows"])
    fig, ax = gc.new_figure(5.6 * n + (1.2 if n == 1 else 0), 5.0, n)
    axes = list(np.atleast_1d(ax))
    right = 1.12 * max([a["p"] for a in ap["rows"]] + [float(v[1].max()) for v in lines.values()] + [1e-6])
    for a, env in zip(axes, ap["rows"]):
        zz, pp = z_(np.array([q[0] for q in env["pts"]])), s_(np.array([q[1] for q in env["pts"]]))
        a.fill_betweenx(zz, 0, pp, color=gc.C_ACTIVE, alpha=0.28, lw=0)
        a.plot(pp, zz, color=gc.C_ACTIVE, lw=2.4, label="Apparent pressure")
        a.plot(s_(lines["Rankine"][1]), z_(lines["Rankine"][0]), color=gc.INK, lw=1.4, label="Rankine active")
        a.plot(s_(lines[AT_REST][1]), z_(lines[AT_REST][0]), color=gc.MUTED, lw=1.4, ls=(0, (4, 3)), label="At-rest")
        a.text(0.03, 0.03, f"p = {gc.show_text(env['p'], 'stress', us)}\ntotal {gc.show_text(env['total'], 'force_m', us)}", transform=a.transAxes, fontsize=9, va="bottom", bbox=gc.label_box())
        a.set_xlim(0, s_(right))
        a.set_ylim(z_(H), 0)
        a.set_xlabel(f"Pressure ({gc.unit_label('stress', us)})")
        a.grid(color=gc.GRID, lw=0.8)
        a.set_axisbelow(True)
        a.set_title(env["name"], fontsize=10.5, loc="left", fontweight="bold")
        a.legend(loc="upper right", fontsize=8.5, frameon=True, framealpha=0.9, edgecolor="none")
    axes[0].set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    fig.tight_layout()
    rep.figure("Pressure for struts and anchors", fig, "Soil only. Water and surcharge are added separately.")
    rep.raw["apparent"] = ap


# ---------------------------------------------------------------------------
# Tool 1: cantilever excavation
# ---------------------------------------------------------------------------
def cantilever_report(data: Dict[str, Any]) -> Report:
    g, r = read_ground(data, supported=False)
    L = r.num("dl", "Wall length", "length", positive=True, hi=150)
    fs_req = r.num("fs_required", "Required FS", "factor", FS_PASSIVE, lo=1.0, hi=5)
    fso = overall.read_use(r, "temporary", True)
    B = r.opt("width", "Excavation width", "length", positive=True)
    if L <= g.De:
        raise InputError("Wall length must be greater than the excavation depth.")
    us = r.units
    rep = Report("cantilever-excavation", "Cantilever Excavation Wall", us)
    fs_req = rep.at_least("Required FS", fs_req, FS_PASSIVE, "FHWA GEC-4 §5.5.2")
    fs = cantilever_fs(g, L)
    need = cantilever_length(g, fs_req)
    theory = cantilever_length(g, 1.0)
    _basis(rep, g, fs_req, FS_HEAVE)

    rep.check("Lateral stability, FS on passive resistance", 0.0 if fs is None else fs, fs_req,
              detail="Wall cannot reach equilibrium" if fs is None else "Force and moment equilibrium of the whole wall")
    hv = heave(g, L, B, False)
    _heave_check(rep, hv, B, FS_HEAVE)
    pip = _piping(g, L)
    rep.check("Piping at excavation base, FS", pip["fs"] if pip else None, FS_PIPING, detail=(pip["text"] if pip else "No upward seepage through sandy soil"))

    if need is None:
        rep.warnings.append(f"No practical wall length reaches FS = {fs_req:g}. The soil is too weak for a cantilever wall at this depth: add supports or reduce the excavation.")
    else:
        rep.value(f"Wall length needed for FS = {fs_req:g}", need, "length")
        rep.value(f"Embedment needed for FS = {fs_req:g}", need - g.De, "length")
    if theory is not None:
        rep.value("Theoretical embedment (FS = 1.0)", theory - g.De, "length", "Before any safety margin")
        rep.value("Embedment by the '+30%' rule", 1.3 * (theory - g.De), "length", "Common alternative in sand: theoretical × 1.3")
    rep.value("Embedment provided", L - g.De, "length")

    # Wall forces at the required FS (or at the actual FS when the wall is too short for that)
    fs_draw, Ld = (fs_req, need) if need is not None else (fs, L)
    sm = None
    if fs_draw is not None and math.isfinite(fs_draw):
        s = cantilever_state(g, Ld, fs_draw)
        if s["pivot"] is not None:
            sm = shear_moment(s, Ld)
            i = int(np.argmax(np.abs(sm["M"])))
            rep.value("Maximum bending moment", float(abs(sm["M"][i])), "moment_m",
                      f"At depth {gc.show_text(float(sm['z'][i]), 'length', us)}, for FS = {fs_draw:.2f}")
            rep.value("Maximum shear force", float(np.max(np.abs(sm["V"]))), "force_m", f"For FS = {fs_draw:.2f}")
            rep.value("Rotation point depth", s["pivot"], "length")
            rep.raw.update(Mmax=float(abs(sm["M"][i])), zM=float(sm["z"][i]), pivot=s["pivot"])
    if g.De > 6.1:
        rep.warnings.append("Cantilever walls are normally limited to about 6 m (20 ft). Expect large movement; consider supports or anchors.")
    if fs is not None and math.isinf(fs):
        rep.notes.append("The passive resistance could be divided by more than 10 and the wall would still stand.")

    _inputs(rep, g, L)
    fs_tab = fs_draw if fs_draw and math.isfinite(fs_draw) else 1.0
    p = g.pressures(L, fs_tab)
    _pressure_table(rep, g, p, fs_tab)
    _common_notes(rep, g, L)
    rep.refs += ["wall-safety-us", "cantilever-wall", *PRESSURE_REFS]
    if hv:
        rep.refs.append("basal-heave-us")
    if g.q or g.strips:
        rep.refs.append("surcharge")
    rep.refs += ["seepage-wall", "piping", "osha-excavation"]

    bottom = 1.08 * max(L, need or 0)
    fig, ax = gc.new_figure(12.5, 6.4, 3, (1.15, 1.25, 0.9))
    _draw_ground(ax[0], g, L, bottom, us)
    if need is not None and abs(need - L) > 0.05:
        ax[0].plot([0, 0], [0, gc.from_si(need, "length", us)], color=gc.C_WARN if need > L else gc.C_PASSIVE, lw=1.6, ls=(0, (3, 2)), zorder=5)
        ax[0].text(0.04, gc.from_si(need, "length", us), f"needed {gc.show_text(need, 'length', us)}", fontsize=8.5, va="center", bbox=gc.label_box())
    _draw_pressures(ax[1], g, p, us, f"Pressures (passive side ÷ {fs_tab:.2f})")
    if sm is not None:
        zz = gc.from_si(1.0, "length", us) * sm["z"]
        mm = gc.from_si(1.0, "moment_m", us) * np.abs(sm["M"])
        ax[2].fill_betweenx(zz, 0, mm, color=gc.C_WATER, alpha=0.18, lw=0)
        ax[2].plot(mm, zz, color=gc.C_WATER, lw=2)
        i = int(np.argmax(mm))
        ax[2].plot([mm[i]], [zz[i]], "o", ms=7, color=gc.C_WATER, mec="white", mew=1.5)
        ax[2].text(mm[i] * 0.5, zz[i], f"max {gc.show_text(float(abs(sm['M'][i])), 'moment_m', us)}", fontsize=8.5, ha="center", va="bottom", bbox=gc.label_box())
        ax[2].set_xlim(0, mm[i] * 1.12 if mm[i] > 0 else 1)
    ax[2].axhline(gc.from_si(g.De, "length", us), color=gc.MUTED, lw=0.9, ls=(0, (4, 3)))
    ax[2].set_xlabel(f"Moment ({gc.unit_label('moment_m', us)})")
    ax[2].grid(axis="x", color=gc.GRID, lw=0.8)
    ax[2].set_title("Bending moment", fontsize=10.5, loc="left", fontweight="bold")
    for a in ax[1:]:
        a.set_ylim(ax[0].get_ylim())
    fig.tight_layout()
    rep.figure("Section, wall pressures and bending moment", fig)
    _compare_methods(rep, g, L, KA_METHODS, fs_req, lambda x: cantilever_fs(x, L), lambda x: cantilever_length(x, fs_req))
    if hv and not hv["keyed"]:
        _heave_table(rep, g, hv)
        rep.figure("Basal heave in clay", _draw_heave(g, L, B, hv, us), "Orange: soil weight and surcharge that push down. Red: surface where the clay resists.")
    overall.excavation_check(rep, g, L, fso, B)
    rep.raw.update(fs=fs, need=need, theory=theory, L=L, heave=hv)
    return rep


def _piping(g: Ground, L: float) -> Optional[Dict[str, Any]]:
    base = g.layer_at(g.De + 1e-6)
    dr, dx = g.levels(base)
    dx = max(dx, g.De)
    dh = dx - dr
    if not base.drained or dh <= 1e-6 or L <= dx:
        return None
    # Only the sandy soil directly below the base carries the seepage
    end = L
    for ly in g.layers:
        if ly.top >= g.De and not ly.drained:
            end = min(end, ly.top)
            break
    if end < L - 1e-6:
        return None  # a clay layer cuts the flow path: uplift, not piping
    D = L - dx
    sv = float(g.sigma_v(np.array([L]), dx)[0])
    fs = 2 * (sv - GAMMA_W * D) / (GAMMA_W * dh)
    return dict(fs=fs, D=D, dh=dh, text="2·γ'·D / (γw·Δh)")


# ---------------------------------------------------------------------------
# Tool 2: supported wall
# ---------------------------------------------------------------------------
def kickout(g: Ground, L: float, ds: float, fs: float, Ms: float = 0.0) -> Dict[str, float]:
    p = g.pressures(L, fs)
    z, h = p["z"], p["h"]
    m = z[0] >= ds - 1e-9
    zz, hh = z[:, m], h[m]
    mom = lambda a: float(_moment_about(a[:, m], zz, hh, ds).sum())
    frc = lambda a: float(_force(a[:, m], hh).sum())
    water = p["u_ret"] - p["u_exc"]
    return dict(Pa=frc(p["a_ret"]), Ma=mom(p["a_ret"]), Pe=frc(p["extra"]), Me=mom(p["extra"]), Pw=frc(water), Mw=mom(water),
                Pp=frc(p["p_exc"]), Mp=mom(p["p_exc"]), Ms=Ms)


def _drive_resist(k: Dict[str, float]) -> Tuple[float, float]:
    d = k["Ma"] + k["Me"] + max(k["Mw"], 0.0)
    return d, k["Mp"] + k["Ms"] + max(-k["Mw"], 0.0)


def kickout_fs(g: Ground, L: float, ds: float, Ms: float) -> Optional[float]:
    def resid(fs):
        d, r_ = _drive_resist(kickout(g, L, ds, fs, Ms))
        return d - r_
    if resid(10.0) <= 0:
        return math.inf
    if resid(0.3) > 0:
        return None
    return _fs_root(resid, 0.3, 10.0)


def heave(g: Ground, L: float, B: Optional[float], stiff: bool) -> Optional[Dict[str, float]]:
    """
    Basal heave of a cut in clay, UFC 3-220-20 (2025) Figure 2-7 (b) flexible and (c) very stiff wall.
    B None means a very wide cut: the side shear then has no effect.
    """
    if g.layer_at(g.De + 1e-6).drained:
        return None

    def clay_below(z0: float) -> float:
        """Thickness of clay (without a sand break) below z0."""
        bottom = z0
        for i, ly in enumerate(g.layers):
            last = i == len(g.layers) - 1
            if (math.inf if last else ly.bot) <= z0 + 1e-9:
                continue
            if ly.drained:
                break
            bottom = math.inf if last else ly.bot
        return bottom - z0

    def total_su(z0: float, z1: float) -> float:
        """Integral of Su over depth; sand counts as zero. A ratio Su/σ'v uses the stress before excavation."""
        if z1 <= z0:
            return 0.0
        z = np.linspace(z0, z1, 401)
        z = 0.5 * (z[1:] + z[:-1])
        out = np.zeros_like(z)
        for i, ly in enumerate(g.layers):
            m = (z >= ly.top) & (z < (math.inf if i == len(g.layers) - 1 else ly.bot))
            if m.any() and not ly.drained:
                out[m] = g.strength(ly, np.clip(g.sigma_v(z[m]) - g.pore(ly, z[m], 1e6)[0], 0, None))
        return float(out.mean() * (z1 - z0))

    # The wall embedment helps only when the toe is still in the clay
    clay = clay_below(g.De)
    keyed = stiff and clay <= L - g.De + 1e-6  # the clay cannot flow under the toe
    toe = L if stiff and not keyed else g.De
    T = clay - (toe - g.De)
    B1 = min(T, 0.7 * B) if B else T
    depth = B1 if math.isfinite(B1) else max(g.De, 1.0)  # depth over which Su is averaged
    sub = total_su(toe, toe + depth) / depth
    suh = total_su(0.0, g.De)
    sud = (1 + g.cw_su) * total_su(g.De, toe)
    load = float(g.sigma_v(np.array([g.De]))[0]) + g.q
    for s in g.strips:
        if s["z"] < g.De and math.isfinite(B1):
            load += s["q"] * max(0.0, min(s["b"], B1) - min(s["a"], B1)) / B1
        elif s["z"] < g.De:
            load += s["q"]
    side = (suh + sud) / B1 if math.isfinite(B1) else 0.0
    return dict(fs=math.inf if keyed else (5.7 * sub + side) / load, keyed=keyed, B1=B1, sub=sub, suh=suh, sud=sud, load=load, toe=toe, stiff=toe > g.De)


def _heave_check(rep: Report, hv: Optional[Dict[str, float]], B: Optional[float], required: float) -> None:
    detail = "The excavation bottom is not in clay"
    if hv:
        detail = "Very stiff wall: embedment counted" if hv["stiff"] else "Wall embedment not counted"
        if hv["keyed"]:
            detail = "The very stiff wall passes through the clay into sand, so the clay cannot flow under it"
            rep.warnings.append("Heave is stopped by the wall reaching the sand below the clay. Check the wall bending for the clay pushing on its embedded part.")
        elif not B:
            detail += "; no width given, so a very wide cut is assumed (safe side)"
    rep.check("Basal heave in clay, FS", hv["fs"] if hv else None, required, detail=detail)


def _basis(rep: Report, g: Ground, fs: float, fsh: float) -> None:
    rep.rule("Passive resistance", f"FS {fs:g} on the passive side (GEC-4: 1.5; UFC: 2 to 3 in sand, 1.5 to 2 in clay)", "FHWA GEC-4 §5.5.2; UFC 3-220-20 (2025) p. 231-232", False)
    rep.rule("Basal heave in clay", f"FS {fsh:g} (temporary 1.5, permanent 2.5)", "FHWA GEC-4 §5.8.2; UFC 3-220-20 (2025) Fig. 2-7", False)
    rep.rule("Piping in sand", f"FS {FS_PIPING:g} (range 1.5 to 2)", "UFC 3-220-10 (2022, Change 1, 2025) §6-5.2.2", False)
    rep.notes.append("IBC gives no safety factor for embedded walls and shoring, so FHWA and Department of Defense (UFC) values are used.")
    gc.excavation_safety(rep, g.De)
    if g.De > 1.829:
        rep.notes.append("Earthquake pressure is not included. A permanent wall in Seismic Design Category D, E or F holding more than 6 ft needs it (IBC 2024 §1803.5.12).")


def _needed(fn, De: float, step: float = 1.0) -> Optional[float]:
    """Shortest wall length for which fn(L) >= 0 and stays there."""
    hi = De + max(6 * De, 20.0)
    grid = np.arange(De + 0.25, hi, max(0.25, De / 40) * step)
    ok = [fn(float(x)) >= 0 for x in grid]
    if not ok[-1]:
        return None
    i = len(ok) - 1
    while i > 0 and ok[i - 1]:
        i -= 1
    if i == 0:
        return float(grid[0])
    lo, up = float(grid[i - 1]), float(grid[i])
    for _ in range(12):
        if up - lo < 2e-3:
            break
        mid = 0.5 * (lo + up)
        lo, up = (lo, mid) if fn(mid) >= 0 else (mid, up)
    return up


def supported_report(data: Dict[str, Any]) -> Report:
    g, r = read_ground(data, supported=True)
    L = r.num("dl", "Wall length", "length", positive=True, hi=150)
    ds = r.num("ds", "Lowest support depth", "length", lo=0)
    Ms = r.num("ms", "Allowable wall moment Ms", "moment_m", 0.0, lo=0)
    dtop = r.opt("d1", "Top support depth", "length", lo=0)
    fss = r.num("fss_required", "Required FS, lateral", "factor", FS_PASSIVE, lo=1, hi=5)
    fsh = r.num("fsh_required", "Required FS, heave", "factor", FS_HEAVE, lo=1, hi=5)
    fso = overall.read_use(r, "temporary", True)
    B = r.opt("width", "Excavation width", "length", positive=True)
    stiff = r.choice("wall_type", "Wall type", ["stiff", "flexible"], "stiff") == "stiff"
    if L <= g.De:
        raise InputError("Wall length must be greater than the excavation depth.")
    if ds >= g.De:
        raise InputError("The lowest support must be above the excavation bottom.")
    if dtop is not None and dtop > ds + 1e-9:
        raise InputError("The top support must not be deeper than the lowest support.")
    us = r.units

    rep = Report("supported-wall", "Supported Diaphragm Wall Depth", us)
    fss = rep.at_least("Lateral FS", fss, FS_PASSIVE, "FHWA GEC-4 §5.5.2")
    fsh = rep.at_least("Heave FS", fsh, FS_HEAVE, "FHWA GEC-4 §5.8.2")
    _basis(rep, g, fss, fsh)
    fs = kickout_fs(g, L, ds, Ms)
    k1 = kickout(g, L, ds, 1.0, Ms)
    d1, r1 = _drive_resist(k1)
    hv = heave(g, L, B, stiff)
    pip = _piping(g, L)

    rep.check("Toe kick-out, FS on passive resistance", 0.0 if fs is None else fs, fss,
                    detail="Moments about the lowest support" if fs is not None else "Toe cannot be held in equilibrium")
    _heave_check(rep, hv, B, fsh)
    rep.check("Piping at excavation base, FS", pip["fs"] if pip else None, FS_PIPING, detail=pip["text"] if pip else "No upward seepage through sandy soil")

    def kick_need(gr: Ground) -> Optional[float]:
        def spare(x):
            d, rr = _drive_resist(kickout(gr, x, ds, fss, Ms))
            return rr - d
        return _needed(spare, g.De, 1.0 if gr.dz <= 0.05 else 3.0)

    need_k = kick_need(g)
    need_h = _needed(lambda x: heave(g, x, B, stiff)["fs"] - fsh, g.De) if hv and stiff else None
    if need_k:
        rep.value(f"Wall length needed: kick-out (FS = {fss:g})", need_k, "length")
    else:
        rep.warnings.append(f"No practical wall length reaches kick-out FS = {fss:g}.")
    if hv and not stiff and hv["fs"] < fsh:
        rep.warnings.append("A longer flexible wall does not help against basal heave: improve the soil, narrow the cut or use a very stiff wall.")
    if hv and stiff:
        if need_h:
            rep.value(f"Wall length needed: basal heave (FS = {fsh:g})", need_h, "length")
        else:
            rep.warnings.append(f"No practical wall length reaches basal heave FS = {fsh:g}. Improve the soil below the excavation, or use a stiffer wall or a narrower cut.")
    if need_k and (need_h or not hv or not stiff):
        rep.value("Governing wall length", max(need_k, need_h or 0.0), "length", "Larger of the lengths above")
    rep.value("Wall length provided", L, "length", f"DL/De = {L / g.De:.2f}")
    rep.value("Kick-out FS as a moment ratio", r1 / d1 if d1 > 0 else math.inf, "factor", "Full strength: resisting / driving moment")

    _inputs(rep, g, L)
    if dtop is not None:
        rep.input("Top support depth", dtop, "length")
    rep.input("Lowest support depth Ds", ds, "length")
    rep.input("Wall moment counted, Ms", Ms, "moment_m")
    rep.input("Wall type for heave", "Very stiff (concrete)" if stiff else "Flexible (sheet pile)", "text")
    if B:
        rep.input("Excavation width", B, "length")

    fs_tab = fs if fs is not None and math.isfinite(fs) else 1.0
    kt = kickout(g, L, ds, fs_tab, Ms)
    for title, k, f_ in (("Kick-out: moments about the lowest support, full strength", k1, 1.0),
                         ("Kick-out: moments about the lowest support, at equilibrium", kt, fs_tab)):
        rep.table(title, [("Pressure below the lowest support", "text"), ("Force", "force_m"), ("Arm", "length"), ("Moment", "moment_m")],
                  [[n, k[a], abs(k[m] / k[a]) if abs(k[a]) > 1e-9 else 0.0, k[m]] for n, a, m in (
                      ("Active soil pressure", "Pa", "Ma"), ("Strip / lateral load", "Pe", "Me"), ("Net water pressure", "Pw", "Mw"), ("Passive soil pressure", "Pp", "Mp"))]
                  + [["Wall moment Ms", "", "", k["Ms"]]], note=f"Passive side divided by {f_:.2f}")
    if hv and not hv["keyed"]:
        _heave_table(rep, g, hv)
    p = g.pressures(L, fs_tab)
    _pressure_table(rep, g, p, fs_tab)
    _common_notes(rep, g, L)
    rep.notes.append("Struts or anchors above the lowest support are assumed strong enough; their loads are not designed here.")
    if Ms > 0:
        rep.warnings.append("Ms is counted as extra resistance. Use the allowable moment of the wall section, not its ultimate strength.")
    rep.refs += ["wall-safety-us", "toe-kickout"]
    if hv:
        rep.refs.append("basal-heave-us")
    rep.refs += [*PRESSURE_REFS, "at-rest", "apparent-pressure"]
    if g.q or g.strips:
        rep.refs.append("surcharge")
    rep.refs += ["seepage-wall", "piping", "osha-excavation"]

    bottom = 1.06 * L
    fig, ax = gc.new_figure(11.5, 6.4, 2, (1.0, 1.15))
    _draw_ground(ax[0], g, L, bottom, us, ds)
    _draw_pressures(ax[1], g, p, us, f"Pressures (passive side ÷ {fs_tab:.2f})")
    ax[1].axhline(gc.from_si(ds, "length", us), color=gc.MUTED, lw=1.6)
    ax[1].text(ax[1].get_xlim()[1], gc.from_si(ds, "length", us), "lowest support ", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    ax[1].set_ylim(ax[0].get_ylim())
    fig.tight_layout()
    rep.figure("Section and wall pressures", fig)
    _compare_methods(rep, g, L, KA_METHODS + [AT_REST], fss, lambda x: kickout_fs(x, L, ds, Ms), kick_need)
    _support_loads(rep, g, L, B, ds if dtop is None else dtop, ds, bool(hv) and hv["fs"] < fsh)
    if hv and not hv["keyed"]:
        rep.figure("Basal heave in clay", _draw_heave(g, L, B, hv, us, ds), "Orange: soil weight and surcharge that push down. Red: surface where the clay resists.")
    overall.excavation_check(rep, g, L, fso, B, struts=True)
    rep.raw.update(fs=fs, ratio=r1 / d1 if d1 > 0 else math.inf, heave=hv, piping=pip, need_k=need_k, need_h=need_h, kick=k1)
    return rep


def _heave_table(rep: Report, g: Ground, hv: Dict[str, float]) -> None:
    rep.table("Basal heave in clay", [("Item", "text"), ("Value", "text")], [
        ["Width of the moving block B1", gc.show_text(hv["B1"], "length", rep.units) if math.isfinite(hv["B1"]) else "Very wide cut"],
        ["Average Su below the wall or cut", gc.show_text(hv["sub"], "stress", rep.units)],
        ["Side shear above the cut, Su·H", gc.show_text(hv["suh"], "force_m", rep.units)],
        ["Shear along the embedded wall, (1+α)·Su·D", gc.show_text(hv["sud"], "force_m", rep.units)],
        ["Soil weight and surcharge at the cut level", gc.show_text(hv["load"], "stress", rep.units)],
        ["FS", f"{hv['fs']:.2f}"],
    ], note="FS = [5.7·Su,b·B1 + Su,h·H + (1+α)·Su,d·D] / [(γ·H + q)·B1]; the last resisting term is for a very stiff wall only.")


def _draw_heave(g: Ground, L: float, B: Optional[float], hv: Dict[str, float], us: str, ds: Optional[float] = None):
    ln = lambda v: gc.from_si(v, "length", us)
    wide = not math.isfinite(hv["B1"])
    B1 = g.De if wide else hv["B1"]
    toe = hv["toe"]
    fig, ax = gc.new_figure(9.6, 6.2)
    _draw_ground(ax, g, L, 1.06 * max(L, toe + B1), us, ds, width=ln(max(1.7 * B1, 0.5 * L)))
    ax.fill_between([0, ln(B1)], 0, ln(g.De), color=gc.C_ACTIVE, alpha=0.28, lw=0)
    th = np.linspace(0, 0.75 * math.pi, 120)
    ax.plot(ln(B1 * np.cos(th)), ln(toe + B1 * np.sin(th)), color=gc.C_WARN, lw=2.4)
    ax.plot([ln(-0.7071 * B1), 0], [ln(toe + 0.7071 * B1), ln(toe)], color=gc.C_WARN, lw=1.6, ls=(0, (4, 3)))
    ax.plot([ln(B1)] * 2, [0, ln(toe)], color=gc.C_WARN, lw=2.4)
    ax.text(ln(B1 / 2), ln(g.De * (0.68 if g.dw_ret > 0.9 * g.De or g.dw_ret < 0.4 * g.De else 0.3)), "soil weight + surcharge\n(driving)", fontsize=9, ha="center", va="center", bbox=gc.label_box())
    ax.text(ln(B1 / 2), ln(toe), "very wide cut" if wide else f"B1 = {gc.show_text(B1, 'length', us)}", fontsize=9, ha="center", va="center", bbox=gc.label_box())
    ax.set_aspect("equal", adjustable="datalim" if B1 < 0.3 * L else "box")
    ax.set_title(f"Basal heave FS = {hv['fs']:.2f}" + (", very stiff wall" if hv["stiff"] else ", embedment not counted"), fontsize=11, loc="left", fontweight="bold")
    return fig
