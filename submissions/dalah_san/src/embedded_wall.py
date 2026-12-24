"""
Embedded walls in layered ground: earth and water pressures on both faces, and
the two tools that use them.

* cantilever_report(data): cantilever excavation (no support)
* supported_report(data):  supported wall - toe kick-out, basal heave, piping

Depths are positive downwards from the ground surface on the retained side.
Pressures are horizontal, in kPa.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
from geo_common import GAMMA_W, InputError, Reader, Report

KA_METHODS = ["Rankine", "Coulomb"]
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
    def coefficients(self, ly: Layer, fs: float) -> Dict[str, float]:
        if ly.drained:
            phi = math.degrees(math.atan(math.tan(math.radians(ly.phi)) / fs))
            ka = gc.horizontal_ka(phi, self.ka_method, self.delta_a)
            kp = gc.horizontal_kp(phi, self.kp_method, self.delta_p)
            adh = self.cw_c
        else:
            phi, ka, kp, adh = 0.0, 1.0, 1.0, self.cw_su
        wa = 0.0 if self.ka_method == "Rankine" else adh
        wp = 0.0 if self.kp_method == "Rankine" else adh
        return dict(phi=phi, ka=ka, kp=kp, kac=2 * math.sqrt(ka * (1 + wa)), kpc=2 * math.sqrt(kp * (1 + wp)))

    def strength(self, ly: Layer, sv_eff, fs: float):
        if ly.drained:
            return np.full_like(sv_eff, ly.c / fs)
        su = ly.su * np.clip(sv_eff, 0.0, None) if ly.su_ratio else np.full_like(sv_eff, ly.su)
        return su / fs

    def pressures(self, L: float, fs: float = 1.0, dz: float = 0.05) -> Dict[str, np.ndarray]:
        """
        Arrays over short intervals [z1, z2]; every quantity has shape (2, n) for the
        two ends of each interval, so that jumps at layer boundaries stay sharp.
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
            zs.extend(np.linspace(a, b, max(1, math.ceil((b - a) / dz)) + 1)[1:])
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
            k = self.coefficients(ly, fs)
            below = mid[m] > self.De
            eff_r = np.clip(sv - ur, 0.0, None)
            eff_x = np.clip(svx - ux, 0.0, None)
            sr, sx = self.strength(ly, eff_r, fs), self.strength(ly, eff_x, fs)
            if ly.drained:
                vr, vx, wr, wx = eff_r, eff_x, ur, ux
            else:  # total stress: water is already inside the total overburden
                vr, vx, wr, wx = sv, svx, np.zeros_like(ur), np.zeros_like(ux)
            a_ret = k["ka"] * (vr + self.q) - k["kac"] * sr
            a_exc = k["ka"] * vx - k["kac"] * sx
            if not self.allow_tension:
                floor = np.zeros_like(zz)
                if not ly.drained:
                    floor = np.where(below, 0.0, self.min_fluid * zz)
                a_ret = np.maximum(a_ret, floor)
                a_exc = np.maximum(a_exc, 0.0)
            out["a_ret"][:, m] = a_ret
            out["p_ret"][:, m] = k["kp"] * vr + k["kpc"] * sr
            out["p_exc"][:, m] = np.where(below, k["kp"] * vx + k["kpc"] * sx, 0.0)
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
    """Shortest wall in equilibrium with strengths divided by fs; None if there is none."""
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
    """Factor on strength that brings a wall of length L to equilibrium."""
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
        ka_method=r.choice("ka_method", "Ka method", KA_METHODS, "Rankine"),
        kp_method=r.choice("kp_method", "Kp method", KP_METHODS, "Caquot-Kerisel"),
        delta_a=r.num("delta_a", "δa/φ'", "coef", 0.0, lo=0, hi=1), delta_p=r.num("delta_p", "δp/φ'", "coef", 0.0, lo=0, hi=1),
        cw_c=r.num("cw_c", "cw/c'", "coef", 0.0, lo=0, hi=1), cw_su=r.num("cw_su", "cw/Su", "coef", 0.0, lo=0, hi=1),
        q=r.num("surcharge_q", "Surcharge q", "stress", 0.0, lo=0),
        lateral_extra=r.num("surcharge_sh", "Lateral surcharge pressure", "stress", 0.0, lo=0),
        strips=strips,
        min_fluid=r.num("min_fluid", "Minimum active pressure", "gamma", 5.0, lo=0, hi=15),
    )
    if g.dw_exc < g.dw_ret:
        raise InputError("The excavation side water level must not be higher than the retained side level.")
    return g, r


def _common_notes(rep: Report, g: Ground, L: float) -> None:
    us = rep.units
    rep.notes += [
        "Results are per unit length of wall, for unfactored (service) loads.",
        "Factor of safety is applied to soil strength: tanφ', c' and Su are divided by FS until the wall is just in equilibrium.",
        "Soil tension is ignored (active pressure is never negative).",
    ]
    if any(not ly.drained for ly in g.layers):
        rep.notes.append("Clay (U) layers use total stress with Su; their water pressure is already inside the total stress.")
        if g.min_fluid > 0:
            rep.notes.append(f"Above excavation level, active pressure in clay is taken as at least {gc.show_text(g.min_fluid, 'gamma', us)} × depth.")
    rep.notes.append("Not checked here: wall deflection, ground settlement and overall slope stability.")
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
              note=f"Soil strengths divided by FS = {fs:.2f}")
    rep.table("Earth pressure coefficients (horizontal)", [("Layer", "text"), ("Mobilised φ'", "angle"), ("Ka", "coef"), ("Kp", "coef")],
              [[ly.code, k["phi"], k["ka"], k["kp"]] for ly in g.layers for k in [g.coefficients(ly, fs)]],
              note=f"Soil strengths divided by FS = {fs:.2f}")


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
# Tool 1: cantilever excavation
# ---------------------------------------------------------------------------
def cantilever_report(data: Dict[str, Any]) -> Report:
    g, r = read_ground(data, supported=False)
    L = r.num("dl", "Wall length", "length", positive=True, hi=150)
    fs_req = r.num("fs_required", "Required FS", "factor", 1.2, lo=1.0, hi=5)
    if L <= g.De:
        raise InputError("Wall length must be greater than the excavation depth.")
    fs = cantilever_fs(g, L)
    need = cantilever_length(g, fs_req)
    theory = cantilever_length(g, 1.0)
    us = r.units

    rep = Report("cantilever-excavation", "Cantilever Excavation Wall", us)
    rep.check("Lateral stability, FS on soil strength", 0.0 if fs is None else fs, fs_req,
              detail="Wall cannot reach equilibrium" if fs is None else "Force and moment equilibrium of the whole wall")
    pip = _piping(g, L)
    rep.check("Piping at excavation base, FS", pip["fs"] if pip else None, 1.5, detail=(pip["text"] if pip else "No upward seepage through sandy soil"))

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
        rep.notes.append("The strength could be divided by more than 10 and the wall would still stand.")

    _inputs(rep, g, L)
    fs_tab = fs_draw if fs_draw and math.isfinite(fs_draw) else 1.0
    p = g.pressures(L, fs_tab)
    _pressure_table(rep, g, p, fs_tab)
    _common_notes(rep, g, L)
    rep.refs += ["cantilever-wall", "rankine"]
    if "Coulomb" in (g.ka_method, g.kp_method):
        rep.refs.append("coulomb")
    if g.kp_method == "Caquot-Kerisel":
        rep.refs.append("caquot-kerisel")
    if g.q or g.strips:
        rep.refs.append("surcharge")
    rep.refs += ["seepage-wall", "piping"]

    bottom = 1.08 * max(L, need or 0)
    fig, ax = gc.new_figure(12.5, 6.4, 3, (1.15, 1.25, 0.9))
    _draw_ground(ax[0], g, L, bottom, us)
    if need is not None and abs(need - L) > 0.05:
        ax[0].plot([0, 0], [0, gc.from_si(need, "length", us)], color=gc.C_WARN if need > L else gc.C_PASSIVE, lw=1.6, ls=(0, (3, 2)), zorder=5)
        ax[0].text(0.04, gc.from_si(need, "length", us), f"needed {gc.show_text(need, 'length', us)}", fontsize=8.5, va="center", bbox=gc.label_box())
    _draw_pressures(ax[1], g, p, us, f"Pressures (strength / {fs_tab:.2f})")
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
    rep.raw.update(fs=fs, need=need, theory=theory, L=L)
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


def heave_circle(g: Ground, L: float, ds: float, Ms: float = 0.0, n: int = 720) -> Dict[str, Any]:
    """Slip circle centred at the lowest support, radius to the wall toe."""
    X = L - ds
    soil = float(g.sigma_v(np.array([g.De]))[0])
    Md = (soil + g.q) * X * X / 2
    for s in g.strips:
        a, b = min(s["a"], X), min(s["b"], X)
        if s["z"] < g.De:
            Md += s["q"] * (b * b - a * a) / 2
    alpha = math.acos(min(1.0, (g.De - ds) / X))
    rows, total, clay = [], 0.0, False
    flooded = GAMMA_W * max(0.0, g.De - g.dw_exc) if g.water_mode != "layered" else 0.0
    for side, end in (("Retained", math.pi / 2), ("Excavated", alpha)):
        th = (np.arange(n) + 0.5) * end / n
        z = ds + X * np.cos(th)
        dl = X * end / n
        sv = g.sigma_v(z, 0.0 if side == "Retained" else g.De) + (flooded if side == "Excavated" else 0.0)
        tau = np.zeros(n)
        names = np.empty(n, dtype=object)
        for i, ly in enumerate(g.layers):
            m = (z >= ly.top) & (z < (math.inf if i == len(g.layers) - 1 else ly.bot))
            if not m.any():
                continue
            ur, ux = g.pore(ly, z[m], L)
            eff = np.clip(sv[m] - (ur if side == "Retained" else ux), 0.0, None)
            if ly.drained:
                k0 = 1 - math.sin(math.radians(ly.phi))
                sn = eff * (np.cos(th[m]) ** 2 + k0 * np.sin(th[m]) ** 2)
                tau[m] = ly.c + sn * math.tan(math.radians(ly.phi))
            else:
                tau[m] = g.strength(ly, eff, 1.0)
                clay = True
            length = float(m.sum() * dl)
            rows.append([side, ly.code, "D" if ly.drained else "U", length, float(tau[m].mean()), float(tau[m].sum() * dl * X)])
        total += float(tau.sum() * dl * X)
    return dict(X=X, alpha=alpha, Md=Md, Mr=total, Ms=Ms, fs=(total + Ms) / Md, rows=rows, clay=clay, soil=soil)


def heave_chang(g: Ground, B: float, length: Optional[float]) -> Optional[Dict[str, float]]:
    base = g.layer_at(g.De + 1e-6)
    if base.drained:
        return None
    T = 0.0
    for ly in g.layers:
        if ly.bot > g.De and ly.top >= base.top - 1e-9:
            if ly.drained:
                break
            T = (math.inf if ly is g.layers[-1] else ly.bot) - g.De
    B1 = min(T, B / math.sqrt(2))

    def mean_su(a, b, start):
        z = np.linspace(a, b, 201)
        z = 0.5 * (z[1:] + z[:-1])
        out = np.zeros_like(z)
        for i, ly in enumerate(g.layers):
            m = (z >= ly.top) & (z < (math.inf if i == len(g.layers) - 1 else ly.bot))
            if m.any() and not ly.drained:
                ur, _ = g.pore(ly, z[m], 1e6)
                out[m] = g.strength(ly, np.clip(g.sigma_v(z[m], start) - ur, 0, None), 1.0)
        return float(out.mean())

    cb, side = mean_su(g.De, g.De + B1, 0.0), mean_su(0.0, g.De, 0.0)
    ratio = math.sqrt(2) * B1 / length if length else 0.0
    q = float(g.sigma_v(np.array([g.De]))[0]) + g.q
    return dict(fs=(5.14 * cb * (1 + 0.2 * ratio) + side * g.De / B1) / q, B1=B1, cb=cb, side=side)


def _needed(fn, De: float, L0: float) -> Optional[float]:
    """Shortest wall length for which fn(L) >= 0 and stays there."""
    hi = De + max(6 * De, 20.0)
    grid = np.arange(De + 0.25, hi, max(0.25, De / 40))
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
        mid = 0.5 * (lo + up)
        lo, up = (lo, mid) if fn(mid) >= 0 else (mid, up)
    return up


def supported_report(data: Dict[str, Any]) -> Report:
    g, r = read_ground(data, supported=True)
    L = r.num("dl", "Wall length", "length", positive=True, hi=150)
    ds = r.num("ds", "Lowest support depth", "length", lo=0)
    Ms = r.num("ms", "Allowable wall moment Ms", "moment_m", 0.0, lo=0)
    fss = r.num("fss_required", "Required FS, lateral", "factor", 1.2, lo=1, hi=5)
    fsh = r.num("fsh_required", "Required FS, heave", "factor", 1.2, lo=1, hi=5)
    B = r.opt("width", "Excavation width", "length", positive=True)
    Bl = r.opt("length", "Excavation length", "length", positive=True)
    if L <= g.De:
        raise InputError("Wall length must be greater than the excavation depth.")
    if ds >= g.De:
        raise InputError("The lowest support must be above the excavation bottom.")
    us = r.units

    fs = kickout_fs(g, L, ds, Ms)
    k1 = kickout(g, L, ds, 1.0, Ms)
    d1, r1 = _drive_resist(k1)
    hv = heave_circle(g, L, ds, Ms)
    pip = _piping(g, L)
    chang = heave_chang(g, B, max(Bl, B) if Bl else None) if B else None

    rep = Report("supported-wall", "Supported Diaphragm Wall Depth", us)
    ok1 = rep.check("Toe kick-out, FS on soil strength", 0.0 if fs is None else fs, fss,
                    detail="Moments about the lowest support" if fs is not None else "Toe cannot be held in equilibrium")
    ok2 = rep.check("Basal heave (slip circle), FS", hv["fs"] if hv["clay"] else None, fsh,
                    detail="Circle centred at the lowest support, through the wall toe" if hv["clay"] else "No clay (U) layer on the slip circle")
    if B:
        rep.check("Basal heave (bearing method), FS", chang["fs"] if chang else None, 1.5,
                  detail="Ignores the wall embedment (safe side)" if chang else "Excavation bottom is not in clay")
    rep.check("Piping at excavation base, FS", pip["fs"] if pip else None, 1.5, detail=pip["text"] if pip else "No upward seepage through sandy soil")

    def kick_ok(x):
        d, rr = _drive_resist(kickout(g, x, ds, fss, Ms))
        return rr - d

    need_k = _needed(kick_ok, g.De, L)
    need_h = _needed(lambda x: (lambda h: h["fs"] - fsh if h["clay"] else 1.0)(heave_circle(g, x, ds, Ms, 180)), g.De, L)
    if need_k:
        rep.value(f"Wall length needed: kick-out (FS = {fss:g})", need_k, "length")
    else:
        rep.warnings.append(f"No practical wall length reaches kick-out FS = {fss:g}.")
    if hv["clay"]:
        if need_h:
            rep.value(f"Wall length needed: basal heave (FS = {fsh:g})", need_h, "length")
        else:
            rep.warnings.append(f"No practical wall length reaches basal heave FS = {fsh:g}. Improve the soil below the excavation or lower the last support.")
    if need_k and (need_h or not hv["clay"]):
        rep.value("Governing wall length", max(need_k, need_h if hv["clay"] else 0.0), "length", "Larger of the lengths above")
    rep.value("Wall length provided", L, "length", f"DL/De = {L / g.De:.2f}")
    rep.value("Kick-out FS as a moment ratio", r1 / d1 if d1 > 0 else math.inf, "factor", "Full strength: resisting / driving moment")

    _inputs(rep, g, L)
    rep.input("Lowest support depth Ds", ds, "length")
    rep.input("Wall moment counted, Ms", Ms, "moment_m")
    if B:
        rep.input("Excavation width", B, "length")

    fs_tab = fs if fs is not None and math.isfinite(fs) else 1.0
    kt = kickout(g, L, ds, fs_tab, Ms)
    for title, k, f_ in (("Kick-out: moments about the lowest support, full strength", k1, 1.0),
                         ("Kick-out: moments about the lowest support, at equilibrium", kt, fs_tab)):
        rep.table(title, [("Pressure below the lowest support", "text"), ("Force", "force_m"), ("Arm", "length"), ("Moment", "moment_m")],
                  [[n, k[a], abs(k[m] / k[a]) if abs(k[a]) > 1e-9 else 0.0, k[m]] for n, a, m in (
                      ("Active soil pressure", "Pa", "Ma"), ("Strip / lateral load", "Pe", "Me"), ("Net water pressure", "Pw", "Mw"), ("Passive soil pressure", "Pp", "Mp"))]
                  + [["Wall moment Ms", "", "", k["Ms"]]], note=f"Soil strengths divided by {f_:.2f}")
    rep.table("Basal heave: strength along the slip circle", [("Side", "text"), ("Layer", "text"), ("Drainage", "text"), ("Arc length", "length"),
              ("Average strength", "stress"), ("Resisting moment", "moment_m")], hv["rows"],
              note=(f"Radius {gc.show_text(hv['X'], 'length', us)}; driving moment {gc.show_text(hv['Md'], 'moment_m', us)}; "
                    f"resisting moment {gc.show_text(hv['Mr'] + Ms, 'moment_m', us)}"))
    p = g.pressures(L, fs_tab)
    _pressure_table(rep, g, p, fs_tab)
    _common_notes(rep, g, L)
    rep.notes.append("Struts or anchors above the lowest support are assumed strong enough; their loads are not designed here.")
    if Ms > 0:
        rep.warnings.append("Ms is counted as extra resistance. Use the allowable moment of the wall section, not its ultimate strength.")
    rep.refs += ["toe-kickout", "basal-heave-circle"]
    if B:
        rep.refs.append("basal-heave-chang")
    rep.refs.append("rankine")
    if "Coulomb" in (g.ka_method, g.kp_method):
        rep.refs.append("coulomb")
    if g.kp_method == "Caquot-Kerisel":
        rep.refs.append("caquot-kerisel")
    if g.q or g.strips:
        rep.refs.append("surcharge")
    rep.refs += ["seepage-wall", "piping"]

    bottom = 1.06 * L
    fig, ax = gc.new_figure(11.5, 6.4, 2, (1.0, 1.15))
    _draw_ground(ax[0], g, L, bottom, us, ds)
    _draw_pressures(ax[1], g, p, us, f"Pressures (strength / {fs_tab:.2f})")
    ax[1].axhline(gc.from_si(ds, "length", us), color=gc.MUTED, lw=1.6)
    ax[1].text(ax[1].get_xlim()[1], gc.from_si(ds, "length", us), "lowest support ", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    ax[1].set_ylim(ax[0].get_ylim())
    fig.tight_layout()
    rep.figure("Section and wall pressures", fig)
    rep.figure("Basal heave slip circle", _draw_circle(g, L, ds, hv, us),
               "" if hv["clay"] else "No clay on the circle, so this check does not govern.")
    rep.raw.update(fs=fs, ratio=r1 / d1 if d1 > 0 else math.inf, heave=hv, chang=chang, piping=pip, need_k=need_k, need_h=need_h, kick=k1)
    return rep


def _draw_circle(g: Ground, L: float, ds: float, hv: Dict[str, Any], us: str):
    ln = lambda v: gc.from_si(v, "length", us)
    X = hv["X"]
    bottom = L + 0.12 * X
    fig, ax = gc.new_figure(9.6, 6.2)
    _draw_ground(ax, g, L, bottom, us, ds, width=ln(1.55 * X))
    th = np.linspace(-hv["alpha"], math.pi / 2, 200)
    ax.plot(ln(X * np.sin(th)), ln(ds + X * np.cos(th)), color=gc.C_WARN, lw=2.4)
    ax.fill_between([0, ln(X)], 0, ln(g.De), color=gc.C_ACTIVE, alpha=0.28, lw=0)
    ax.plot([ln(X)] * 2, [0, ln(ds)], color=gc.C_WARN, lw=1.4, ls=(0, (4, 3)))
    ax.plot([0], [ln(ds)], "o", ms=8, color=gc.C_WARN, mec="white", mew=1.5, zorder=6)
    ax.text(ln(X / 2), ln(g.De * 0.12), "soil weight + surcharge\n(driving)", fontsize=9, ha="center", va="top", bbox=gc.label_box())
    ax.annotate("", (ln(X * 0.707), ln(ds + X * 0.707)), (0, ln(ds)), arrowprops=dict(arrowstyle="-|>", color=gc.C_WARN, lw=1.2))
    ax.text(ln(X * 0.36), ln(ds + X * 0.36), f"X = {gc.show_text(X, 'length', us)}", fontsize=9, ha="center", bbox=gc.label_box())
    ax.set_aspect("equal")
    ax.set_title(f"Basal heave FS = {hv['fs']:.2f}", fontsize=11, loc="left", fontweight="bold")
    return fig
