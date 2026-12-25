"""
Mechanically stabilized earth (MSE) wall: external, internal and overall stability in LRFD.

* External: sliding, eccentricity and bearing of the reinforced block, three Strength I load cases and Service I.
* Internal, each reinforcement layer: rupture and pullout.  The tension is found by up to four methods, side by side:
  Coherent Gravity (steel), Simplified (all), Simplified Stiffness (geosynthetics) and a planar limit equilibrium check.
* Overall stability: slip surfaces that pass behind and below the block (slope_stability.py).
* Earthquake: thrust from trial wedges, inertia of the block, sliding displacement, extra tension in the layers.

Source of the equations: FHWA-HIF-24-002 (2023), which follows AASHTO LRFD (2020).  Moments are taken about the
bottom of the face.  SI units: m, kN, kPa; all forces are per meter of wall unless noted.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
import slope_stability as ss
from geo_common import InputError, Reader, Report

FT, KSF, INCH, MIL = 0.3048, 47.88025898, 0.0254, 0.0254e-3
PATM = 2.11 * KSF  # atmospheric pressure in the stiffness method
HREF = 20 * FT  # depth where the lateral stress ratio becomes constant
SOURCE = "FHWA-HIF-24-002; AASHTO LRFD (2020)"

KINDS = {"strip": "Steel strips", "grid": "Steel grids (bar mat, welded wire)", "geogrid": "Geogrid or geotextile"}
METHODS = {"cgm": "Coherent Gravity", "simplified": "Simplified", "stiffness": "Simplified Stiffness"}
COLORS = {"cgm": "#257de0", "simplified": "#f47230", "stiffness": "#00b894"}
USES = {"strip": ["cgm", "simplified"], "grid": ["cgm", "simplified"], "geogrid": ["simplified", "stiffness"]}
RATIO = {"strip": (1.7, 1.2), "grid": (2.5, 1.2), "geogrid": (1.0, 1.0)}  # lateral stress ratio Kr/Ka at the top and from 20 ft
# Load factors: vertical earth, horizontal earth, live load
CASES = {"Strength I, minimum vertical": (1.00, 0.90), "Strength I, maximum": (1.35, 1.50), "Strength I, critical": (1.00, 1.50), "Service I": (1.0, 1.0)}
LIVE, PHI_BEARING, PHI_SLIDING = 1.75, 0.65, 1.0


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def _each(r: Reader, key: str, label: str, kind: str, n: int, default: Optional[float] = None) -> List[float]:
    v = ss._list(r, key, label, kind, positive=True) or ([default] if default else [])
    if len(v) not in (1, n):
        raise InputError(f"{label}: enter one value, or one for each of the {n} layers.")
    return v * n if len(v) == 1 else v


def _read(data: Dict[str, Any]) -> Dict[str, Any]:
    r = Reader(data)
    f = lambda v, k="length": gc.show_text(v, k, r.units)
    p: Dict[str, Any] = {"units": r.units}
    p["H"] = H = r.num("height", "Wall height H", "length", positive=True, hi=45)
    p["L"] = r.num("length", "Reinforcement length L", "length", positive=True, hi=100)
    p["D"] = r.num("embedment", "Embedment D", "length", 0.6, lo=0, hi=0.6 * H)
    p["beta"] = r.num("back_slope", "Slope above the wall", "angle", 0, lo=0, hi=40)
    rise = r.opt("slope_rise", "Height of the slope above the wall", "length", positive=True) if p["beta"] else None
    p["q"] = r.num("live_load", "Traffic or live load q", "stress", 0, lo=0, hi=200)
    for k, name, g, a in (("r", "Reinforced fill", 19.6, 34), ("b", "Retained soil", 18.9, 30), ("f", "Foundation soil", 18.9, 30)):
        p["g" + k] = r.num("gamma_" + k, f"{name} unit weight", "gamma", g, lo=10, hi=26)
        p["p" + k] = r.num("phi_" + k, f"{name} friction angle", "angle", a, lo=0 if k == "f" else 15, hi=45)
    p["gs"] = (r.opt("gamma_s", "Soil in the slope, unit weight", "gamma", lo=10, hi=26) if p["beta"] else None) or p["gr"]
    p["cf"] = r.num("c_f", "Foundation cohesion c or Su", "stress", 0, lo=0)
    if p["pf"] <= 0 and p["cf"] <= 0:
        raise InputError("The foundation soil needs a friction angle, or c = Su with a friction angle of 0.")
    p["dw"] = r.opt("water_depth", "Water table below the base", "length", lo=0)
    p["firm"] = r.opt("firm_depth", "Depth to firm ground below the base", "length", positive=True)
    p["critical"] = r.choice("supports", "The wall supports a structure", ["no", "yes"], "no") == "yes"
    p["rock"] = r.choice("foundation", "Foundation", ["soil", "rock"], "soil") == "rock"

    # -- slope above the wall: endless, or broken at a crest
    tan = math.tan(math.radians(p["beta"]))
    if p["beta"] >= p["pb"] - 1e-9:
        raise InputError("The slope above the wall must be flatter than the friction angle of the retained soil.")
    if tan == 0:
        p["Xs"], p["rise"], p["notional"] = 0.0, 0.0, 0.0
    else:
        endless = rise is None or rise >= 2 * H * tan
        p["rise"] = math.inf if rise is None else rise
        p["Xs"] = p["rise"] / tan
        p["notional"] = p["beta"] if endless else math.degrees(math.atan(rise / (2 * H)))
    p["tan"] = tan
    p["S"] = min(p["L"] * tan, p["rise"])

    # -- reinforcement
    p["kind"] = kind = r.choice("reinforcement", "Reinforcement", list(KINDS), "strip")
    if r.choice("layer_mode", "Layers", ["even", "list"], "even") == "even":
        z1, sv = r.num("first_depth", "Depth of the first layer", "length", positive=True), r.num("spacing", "Vertical spacing", "length", lo=0.1, hi=3)
        z = [z1 + i * sv for i in range(200) if z1 + i * sv < H - 0.05]
    else:
        z = ss._list(r, "depths", "Layer depth", "length", positive=True)
    if len(z) < 2 or any(b <= a for a, b in zip(z[:-1], z[1:])) or z[-1] >= H:
        raise InputError("Enter at least two layers, from the top down, all above the bottom of the wall.")
    if len(z) > 60:
        raise InputError("At most 60 layers are supported.")
    n = len(z)
    p["z"] = np.array(z)
    mid = [0.0, *[(a + b) / 2 for a, b in zip(z[:-1], z[1:])], H]
    p["Sv"] = np.diff(mid)
    p["life"] = r.num("design_life", "Design life", "count", 75, lo=1, hi=120)
    if kind == "geogrid":
        p["Tult"] = np.array(_each(r, "t_ult", "Ultimate strength Tult", "force_m", n))
        p["RF"] = [r.num(k, name, "factor", d, lo=1, hi=10) for k, name, d in (("rf_id", "Installation damage RFID", 1.1), ("rf_cr", "Creep RFCR", 2.6), ("rf_d", "Durability RFD", 1.1))]
        p["Rc"] = np.full(n, r.num("coverage", "Coverage ratio Rc", "coef", 1.0, lo=0.1, hi=1))
        p["Ci"] = r.num("interaction", "Pullout friction factor Ci", "coef", 2 / 3, lo=0.1, hi=1)
        p["J"] = r.opt("stiffness", "Stiffness at 2% strain J", "force_m", positive=True)
        p["facing"] = r.num("facing_factor", "Facing stiffness factor", "coef", 1.0, lo=0.3, hi=1)
        p["stiff_face"] = r.choice("face_type", "Facing", ["stiff", "flexible"], "stiff") == "stiff"
        p["Tal"] = p["Tult"] / math.prod(p["RF"])
        p["what"] = f"Tult = {f(p['Tult'][0], 'force_m')}, reduction {math.prod(p['RF']):.2f}, coverage {p['Rc'][0]:g}"
    else:
        p["Sh"] = np.array(_each(r, "horizontal_spacing", "Horizontal spacing", "length", n))
        p["Fy"] = r.num("fy", "Yield stress Fy", "steel", 414, positive=True) * 1000
        zinc, first, later, steel = 3.4 * MIL, 0.58 * MIL, 0.16 * MIL, 0.47 * MIL
        gone = 2 + (zinc - 2 * first) / later  # years until the zinc is used up
        p["loss"] = loss = max(0.0, p["life"] - gone) * steel
        if kind == "strip":
            b, t = r.num("strip_width", "Strip width", "settlement", 50.8, positive=True) / 1000, r.num("strip_thickness", "Strip thickness", "settlement", 3.97, positive=True) / 1000
            if t <= 2 * loss:
                raise InputError(f"The strip is thinner than the steel lost to corrosion in {p['life']:g} years.")
            area = b * (t - 2 * loss)
            p["what"] = f"{f(b * 1000, 'settlement')} x {f(t * 1000, 'settlement')}, Fy = {f(p['Fy'] / 1000, 'steel')}"
        else:
            count = r.num("wires", "Longitudinal wires in one mat", "count", 4, lo=1, hi=40)
            d = r.num("wire_diameter", "Longitudinal wire diameter", "settlement", 9.5, positive=True) / 1000
            p["t"], p["St"] = r.num("cross_diameter", "Cross wire diameter", "settlement", 9.5, positive=True) / 1000, r.num("cross_spacing", "Cross wire spacing", "length", 0.3, positive=True)
            b = r.num("mat_width", "Mat width", "length", 0.6, positive=True)
            if d <= 2 * loss:
                raise InputError(f"The wire is thinner than the steel lost to corrosion in {p['life']:g} years.")
            area = count * math.pi / 4 * (d - 2 * loss) ** 2
            p["what"] = f"{count:g} wires of {f(d * 1000, 'settlement')}, cross wires {f(p['t'] * 1000, 'settlement')} at {f(p['St'])}, mat {f(b)} wide"
        if b > p["Sh"].min() + 1e-9:
            raise InputError("The horizontal spacing must be at least the width of one strip or mat.")
        p["b"], p["area"] = b, area
        p["Rc"] = b / p["Sh"]
        p["Tal"] = p["Fy"] * area / b * np.ones(n)  # per width of reinforcement
    p["method"] = r.choice("method", "Method for the checks", ["simplified", "cgm", "stiffness", "largest"], "simplified")
    if p["method"] not in USES[kind] + ["largest"]:
        raise InputError(f"The {METHODS[p['method']]} Method does not apply to {'geosynthetics' if kind == 'geogrid' else 'steel reinforcement'}. Choose another method.")
    if kind == "geogrid" and p["J"] is None and p["method"] == "stiffness":
        raise InputError("The Simplified Stiffness Method needs the stiffness J at 2% strain.")
    # -- earthquake
    p["As"] = r.num("pga", "Peak ground acceleration with site effect", "coef", 0, lo=0, hi=1.2)
    p["S1"] = r.num("sd1", "One-second acceleration with site effect", "coef", p["As"], lo=0, hi=3)
    p["r"] = 0.5 if r.choice("seismic_movement", "Movement in an earthquake", ["none", "some"], "some") == "some" else 1.0
    p["geq"] = r.num("gamma_eq", "Share of the live load in an earthquake", "coef", 0.5, lo=0, hi=1)
    p["dmax"] = r.num("allowed_movement", "Allowed sliding movement", "settlement", 50.8, positive=True)
    return p


# ---------------------------------------------------------------------------
# External stability
# ---------------------------------------------------------------------------
def slope_height(p, x):
    """Height of the ground above the top of the wall, x behind the face."""
    return np.minimum(np.asarray(x, float) * p["tan"], p["rise"]) if p["tan"] else np.zeros_like(np.asarray(x, float))


def loads(p, z: float) -> Dict[str, float]:
    """Nominal loads on the part of the block above depth z, with arms from the face and from depth z."""
    L, S, Xs = p["L"], p["S"], min(p["Xs"], p["L"])
    h = z + S
    d = 2 / 3 * p["pb"]
    ka = gc.coulomb_ka(p["pb"], d, p["notional"])
    c, s = math.cos(math.radians(d)), math.sin(math.radians(d))
    F1, F2 = 0.5 * ka * p["gb"] * h * h, ka * p["q"] * h
    setback = Xs if math.isfinite(p["rise"]) else 0.0  # traffic stays on the level part behind the slope
    out = dict(ka=ka, h=h, V1=p["gr"] * z * L, a1=L / 2, V2=p["q"] * (L - setback), a2=(L + setback) / 2,
               V3=0.5 * p["gs"] * S * (2 * L - Xs), a3=(3 * L * L - Xs * Xs) / (6 * L - 3 * Xs),
               F1V=F1 * s, F1H=F1 * c, F2V=F2 * s, F2H=F2 * c)
    return out


def nominal_bearing(p, width: float) -> float:
    """Bearing resistance of the block on level ground, without its embedment."""
    nc, _, ng = gc.bearing_factors(p["pf"])
    wet = 1.0 if p["dw"] is None else 0.5 + 0.5 * min(1.0, p["dw"] / (1.5 * p["L"]))
    return p["cf"] * nc + 0.5 * p["gf"] * max(width, 0) * ng * wet


def _friction(p, live: bool = False) -> Tuple[float, str]:
    t = {"reinforced fill": math.tan(math.radians(p["pr"])), "foundation soil": math.tan(math.radians(p["pf"]))}
    if p["kind"] == "geogrid":
        t["fill over geosynthetic"] = 2 / 3 * t["reinforced fill"] if p["Rc"][0] > 0.99 else t["reinforced fill"]
    if p["pf"] <= 0:
        return 0.0, "foundation soil"
    k = min(t, key=t.get)
    return t[k], k


def external(p) -> Dict[str, Dict[str, float]]:
    w, L, H = loads(p, p["H"]), p["L"], p["H"]
    mu, where = _friction(p)
    out = {}
    for name, (ev, eh) in CASES.items():
        ls = 1.0 if name == "Service I" else LIVE
        push = eh * w["F1H"] + ls * w["F2H"]
        N = ev * (w["V1"] + w["V3"]) + eh * w["F1V"] + ls * w["F2V"]
        hold = N * mu + (p["cf"] * L if p["pf"] <= 0 else 0.0)
        over = eh * w["F1H"] * w["h"] / 3 + ls * w["F2H"] * w["h"] / 2
        keep = ev * (w["V1"] * w["a1"] + w["V3"] * w["a3"]) + (eh * w["F1V"] + ls * w["F2V"]) * L
        e = L / 2 - (keep - over) / N
        Nb = N + ls * w["V2"]
        eb = max(0.0, L / 2 - (keep + ls * w["V2"] * w["a2"] - over) / Nb)
        width = L - 2 * eb
        stress = Nb / width if width > 0.05 * L else math.inf
        qn = nominal_bearing(p, width)
        out[name] = dict(ev=ev, eh=eh, ls=ls, push=push, N=N, hold=hold, sliding=PHI_SLIDING * hold / push, e=e, eb=eb, width=width, stress=stress, qn=qn,
                         bearing=PHI_BEARING * qn / stress, over=over, keep=keep)
    out["loads"], out["mu"], out["where"] = w, mu, where
    return out


# ---------------------------------------------------------------------------
# Internal stability
# ---------------------------------------------------------------------------
def active_ka(p) -> float:
    return gc.rankine_ka(p["pr"])


def cgm_vertical(p, z: float, live: bool = True) -> Tuple[float, float]:
    """Factored vertical stress at depth z of the Coherent Gravity Method, on the reduced width L - 2e."""
    w, L = loads(p, z), p["L"]
    V2 = w["V2"] if live else 0.0
    F2V = w["F2V"]
    total = w["V1"] + w["V3"] + w["F1V"] + V2 + F2V
    turn = w["F1H"] * w["h"] / 3 + w["F2H"] * w["h"] / 2 - w["V3"] * (w["a3"] - L / 2) - (w["F1V"] + F2V) * L / 2 - V2 * (w["a2"] - L / 2)
    e = max(0.0, turn / total)
    if L - 2 * e < 0.1 * L:
        raise InputError("The reinforcement is too short: the load leaves the base of the block. Enter a longer length.")
    return (1.35 * (w["V1"] + w["V3"] + w["F1V"]) + (LIVE * (V2 + F2V) if live else 0)) / (L - 2 * e), e


def top_shift(p) -> float:
    """Height above the wall top where the failure surface of steel reinforcement meets the slope (S1)."""
    if not p["tan"]:
        return 0.0
    return min(p["tan"] * 0.3 * p["H"] / (1 - 0.3 * p["tan"]), p["rise"])


def tension(p, method: str, live: bool = True, ev: float = 1.35, ls: float = LIVE) -> np.ndarray:
    """Factored tension per meter of wall in every layer."""
    z, Sv, ka = p["z"], p["Sv"], active_ka(p)
    q = p["q"] if live else 0.0
    if method == "cgm":
        depth = z + top_shift(p)
        ko = 1 - math.sin(math.radians(p["pr"]))
        k = np.where(depth < HREF, ko - (ko - ka) * depth / HREF, ka)
        return k * np.array([cgm_vertical(p, v, live)[0] for v in z]) * Sv
    if method == "simplified":
        a, b = RATIO[p["kind"]]
        k = np.where(z < HREF, a - (a - b) * z / HREF, b) * ka
        cover = min(0.5 * 0.7 * p["H"] * p["tan"], p["rise"]) if p["tan"] else 0.0
        return k * ev * (p["gr"] * z + p["gs"] * cover + q) * Sv
    H = p["H"]
    zb = 0.32 * (H / FT) ** 1.2 * FT
    dt = np.where(z < zb, 0.12 + 0.88 * z / zb, 1.0)
    local = p["Rc"] * p["J"] / Sv
    whole = float((p["Rc"] * p["J"]).sum() / H)
    phi = p["facing"] * 0.16 * (whole / PATM) ** 0.26 * (local / whole) ** 0.5
    cover = float(np.mean(slope_height(p, np.linspace(0, p["L"], 201))))
    return Sv * (ev * H * p["gr"] * dt + ev * p["gs"] * HREF / H * cover + ls * q) * ka * phi


def lengths(p) -> Tuple[np.ndarray, np.ndarray]:
    """Length in the active zone and in the resistant zone."""
    z, H = p["z"], p["H"]
    if p["kind"] == "geogrid":
        la = (H - z) / math.tan(math.radians(45 + p["pr"] / 2))
    else:
        s1 = top_shift(p)
        h1 = H + s1
        la = np.where(z + s1 <= h1 / 2, 0.3 * h1, 0.6 * (H - z))
    return la, p["L"] - la


def pullout_factor(p) -> np.ndarray:
    z, t = p["z"] + (top_shift(p) if p["kind"] != "geogrid" else 0.0), math.tan(math.radians(p["pr"]))
    if p["kind"] == "geogrid":
        return np.full(len(z), p["Ci"] * t)
    a, b = (2.0, t) if p["kind"] == "strip" else (20 * p["t"] / p["St"], 10 * p["t"] / p["St"])
    return np.where(z < HREF, a - (a - b) * z / HREF, b)


def pullout(p) -> np.ndarray:
    """Nominal pullout resistance per meter of wall, from the soil weight only."""
    _, le = lengths(p)
    ground = np.array([float(np.mean(slope_height(p, np.linspace(p["L"] - max(v, 0.0), p["L"], 101)))) for v in le])
    return 2 * pullout_factor(p) * (p["gr"] * p["z"] + p["gs"] * ground) * p["Rc"] * np.maximum(le, 0)


def factors(p, method: str) -> Dict[str, float]:
    if p["kind"] == "geogrid":
        return dict(rupture=0.80 if method == "stiffness" else 0.90, pullout=0.70 if method == "stiffness" else 0.90, rupture_eq=1.0, pullout_eq=1.0)
    single = p["kind"] == "strip"
    return dict(rupture=0.75 if single else 0.65, pullout=0.90, rupture_eq=1.0 if single else 0.85, pullout_eq=1.0)


def internal(p, method: str) -> Dict[str, np.ndarray]:
    t, tp, f = tension(p, method), tension(p, method, live=False), factors(p, method)
    la, le = lengths(p)
    pr = pullout(p)
    out = dict(T=t, Tp=tp, La=la, Le=le, Pr=pr, rupture=f["rupture"] * p["Tal"] * p["Rc"] / t, pullout=f["pullout"] * pr / tp)
    if method == "stiffness":
        out["strain"] = tension(p, method, ev=1.2, ls=1.0) / (p["Rc"] * p["J"])
    return out


def planar_total(p) -> Tuple[Optional[float], float]:
    """Largest total tension that keeps a planar wedge through the toe at FS 1.5 on the soil strength (limit equilibrium)."""
    phi = math.degrees(math.atan(math.tan(math.radians(p["pr"])) / 1.5))
    if not math.isfinite(p["rise"]) and phi <= p["beta"]:
        return None, 0.0  # an endless slope steeper than the reduced friction angle has no finite wedge
    return wedge(dict(p, gb=p["gr"]), 0.0, p["H"], phi, 0.0, 0.0, p["q"])


# ---------------------------------------------------------------------------
# Earthquake
# ---------------------------------------------------------------------------
def wedge(p, x0: float, z: float, phi: float, delta: float, kh: float, q: float) -> Tuple[float, float]:
    """Largest thrust of the soil behind a vertical plane at x0 on depth z below the wall top, over planar surfaces; and the angle."""
    a = np.radians(np.linspace(phi * 0.3 + 1, 89.5, 1200))
    f, d = math.radians(phi), math.radians(delta)
    h = z + float(slope_height(p, x0))
    t = np.tan(a)
    # where the surface comes out: on the slope, or on the level ground behind the crest
    top = np.full_like(a, z + (p["rise"] if p["tan"] else 0.0))
    if p["tan"]:
        on = t > p["tan"] + 1e-6
        x = np.where(on, h / np.where(on, t - p["tan"], 1.0), np.inf)
        level = x0 + x > p["Xs"]
        top = top if math.isfinite(p["rise"]) else np.full_like(a, h)
        x = np.where(level, top / t if math.isfinite(p["rise"]) else np.inf, x)
    else:
        x, level = h / t, np.ones_like(a, bool)
    ok = np.isfinite(x) & (x > 0)
    x = np.where(ok, x, 1.0)
    # area below the ground and above the surface
    flat = np.clip(x0 + x - p["Xs"], 0.0, x) if p["tan"] else x
    run = x - flat
    if p["tan"]:
        up = np.where(level, 0.5 * (h + top) * run + top * flat, 0.5 * (h + h + p["tan"] * x) * x)
        up = np.where(level & (x0 >= p["Xs"]), h * x, up)
    else:
        up = h * x
    W = p["gb"] * (up - 0.5 * x * x * t) + q * (flat if math.isfinite(p["rise"]) else x)
    P = W * (np.sin(a - f) + kh * np.cos(a - f)) / np.cos(a - f - d)
    P = np.where(ok & (np.cos(a - f - d) > 0.02), P, -np.inf)
    i = int(np.argmax(P))
    if kh and (i == 0 or not math.isfinite(P[i]) or phi - (p["beta"] if not math.isfinite(p["rise"]) else 0) - math.degrees(math.atan(kh)) < 0):
        raise InputError(f"The slope behind the wall is not stable with kh = {kh:.2f}: no finite earth pressure exists. Flatten the slope, enter its real height, or lower the earthquake input.")
    return max(float(P[i]), 0.0), math.degrees(a[i])


def seismic_forces(p, kh: float) -> Dict[str, float]:
    H, L = p["H"], p["L"]
    d = min(p["pr"], p["pb"])
    P, angle = wedge(p, L, H, p["pb"], d, kh, p["geq"] * p["q"])
    w = loads(p, H)
    W = w["V1"] + w["V3"]
    ph, pv, inertia = P * math.cos(math.radians(d)), P * math.sin(math.radians(d)), 0.5 * kh * W
    mu, _ = _friction(p)
    hold = (W + pv) * mu + (p["cf"] * L if p["pf"] <= 0 else 0.0)
    ybar = (w["V1"] * H / 2 + w["V3"] * (H + p["S"] / 3)) / W
    over = ph * w["h"] / 3 + inertia * ybar
    live = p["geq"] * w["V2"]
    e = L / 2 - (w["V1"] * w["a1"] + w["V3"] * w["a3"] + pv * L - over) / (W + pv)
    N = W + pv + live
    eb = max(0.0, L / 2 - (w["V1"] * w["a1"] + w["V3"] * w["a3"] + pv * L + live * w["a2"] - over) / N)
    width = L - 2 * eb
    stress = N / width if width > 0.05 * L else math.inf
    return dict(kh=kh, P=P, angle=angle, ph=ph, pv=pv, inertia=inertia, push=ph + inertia, hold=hold, sliding=hold / (ph + inertia), e=e, stress=stress,
                bearing=nominal_bearing(p, width) / stress, W=W)


def newmark(ky: float, kh0: float, pgv: float, rock: bool) -> float:
    """Sliding movement in m; ky/kh0 is the yield ratio and pgv the peak ground velocity in in/s."""
    x = min(max(ky / kh0, 0.01), 1.0)
    if x >= 1:
        return 0.0
    a = (-1.31, -0.93, 4.52, -0.46, 1.12) if rock else (-1.51, -0.74, 3.27, -0.80, 1.59)
    return 10 ** (a[0] + a[1] * math.log10(x) + a[2] * math.log10(1 - x) + a[3] * math.log10(kh0) + a[4] * math.log10(pgv)) * INCH


def height_factor(H: float, sd1: float, kh0: float) -> float:
    """Averages the acceleration over the height of the wall (NCHRP Report 611)."""
    h = min(H / FT, 60)
    return min(1.0, 1 + 0.01 * h * (0.5 * sd1 / kh0 - 1)) if h > 20 else 1.0


def seismic(p, results) -> Optional[Dict[str, Any]]:
    if not p["As"]:
        return None
    kh0 = p["As"] * (1.2 if p["rock"] else 1.0)
    alpha = height_factor(p["H"], p["S1"], kh0)
    full = alpha * kh0
    kh = p["r"] * full
    out: Dict[str, Any] = dict(kh0=kh0, alpha=alpha, full=full, ext=seismic_forces(p, kh), pgv=38 * max(p["S1"], 1e-3))

    def ratio(k):
        try:
            return seismic_forces(p, k)["sliding"]
        except InputError:
            return 0.0
    lo, hi = 0.0, full
    if ratio(1e-6) <= 1:
        ky = 0.0
    elif ratio(full) >= 1:
        ky = full
    else:
        for _ in range(30):
            mid = 0.5 * (lo + hi)
            lo, hi = (mid, hi) if ratio(mid) > 1 else (lo, mid)
        ky = lo
    out["ky"], out["move"] = ky, newmark(ky, full, out["pgv"], p["rock"]) if ky < full else 0.0
    # -- extra tension from the inertia of the active zone; the block moves with the full average acceleration
    la, le = lengths(p)
    H = p["H"]
    if p["kind"] == "geogrid":
        area, top = 0.5 * H * H / math.tan(math.radians(45 + p["pr"] / 2)), H / math.tan(math.radians(45 + p["pr"] / 2))
    else:
        h1 = H + top_shift(p)
        half = h1 / 2 - top_shift(p)  # depth of the bend below the wall top
        area, top = 0.3 * h1 * half + 0.5 * 0.3 * h1 * (H - half), 0.3 * h1
    ground = float(np.mean(slope_height(p, np.linspace(0, top, 101)))) * top
    Pi = kh * (p["gr"] * area + p["gs"] * ground)
    n = len(p["z"])
    extra = np.full(n, Pi / n) if p["kind"] == "geogrid" else Pi * np.maximum(le, 0) / max(np.maximum(le, 0).sum(), 1e-9)
    out.update(Pi=Pi, extra=extra)
    for m, v in results.items():
        f = factors(p, m)
        T = v["Tp"]
        if p["kind"] == "geogrid":
            creep = p["RF"][1]
            v["rupture_eq"] = f["rupture_eq"] * p["Tult"] * p["Rc"] / ((T * creep + extra) * p["RF"][0] * p["RF"][2])
        else:
            v["rupture_eq"] = f["rupture_eq"] * p["Tal"] * p["Rc"] / (T + extra)
        v["pullout_eq"] = f["pullout_eq"] * 0.8 * v["Pr"] / (T + extra)
    return out


# ---------------------------------------------------------------------------
# Overall stability
# ---------------------------------------------------------------------------
def overall_section(p, kh: float = 0.0) -> ss.Section:
    """The block is kept whole: slip surfaces pass below its base and behind its back."""
    H, D, L = p["H"], p["D"], p["L"]
    Hf = H - D
    deep = min(p["firm"] or 1.5 * H, 1.5 * H)
    drained = p["pf"] > 0
    layers = [ss.Layer("Retained", True, 0, H, p["gb"], p["pb"], 0.0, 0.0),
              ss.Layer("Foundation", drained, H, H + deep, p["gf"], p["pf"], p["cf"] if drained else 0.0, 0.0 if drained else p["cf"])]
    far = 4 * H + 2 * (H + deep)
    if p["tan"]:
        run = min(p["Xs"], far - 1)
        gx, gy = np.array([-far, 0.0, ss.STEP, run, far]), np.array([0.0, 0.0, Hf, Hf + run * p["tan"], Hf + run * p["tan"]])
    else:
        gx, gy = np.array([-far, 0.0, ss.STEP, far]), np.array([0.0, 0.0, Hf, Hf])
    s = ss.Section("wall", gx, gy, Hf, ss.STEP, layers, -(D + deep), [(-1e-4, -D), (L, -D)], kh=kh, min_depth=0.1 * H)
    if p["dw"] is not None:
        y = -D - p["dw"]
        s.wx, s.wy = np.array([-1e6, 1e6]), np.array([y, y])
    if p["q"]:
        s.q = p["q"] if not kh else p["geq"] * p["q"]
        s.q_from, s.q_to = (p["Xs"] if math.isfinite(p["rise"]) else 0.0), 1e9
    return s


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
def analyse(data: Dict[str, Any]) -> Report:
    p = _read(data)
    us = p["units"]
    f = lambda v, k="length": gc.show_text(v, k, us)
    rep = Report("mse-wall", "MSE Wall (Mechanically Stabilized Earth)", us)
    ext = external(p)
    methods = [m for m in USES[p["kind"]] if m != "stiffness" or p["J"]]
    res = {m: internal(p, m) for m in methods}
    eq = seismic(p, res)
    main = {k: (np.minimum if k in ("rupture", "pullout", "rupture_eq", "pullout_eq") else np.maximum).reduce([v[k] for v in res.values()])
            for k in ("T", "Tp", "Le", "La", "Pr", "rupture", "pullout") + (("rupture_eq", "pullout_eq") if eq else ())} if p["method"] == "largest" else res[p["method"]]
    by = "Largest of the methods" if p["method"] == "largest" else METHODS[p["method"]] + " Method"
    F, crit, own = ss.critical_circle(overall_section(p))
    need = 1.5 if p["critical"] else 1.3

    strength = [c for c in CASES if c != "Service I"]
    worst = lambda key, pick=min: pick(strength, key=lambda c: ext[c][key])
    L, H = p["L"], p["H"]
    c = worst("sliding")
    rep.check("Sliding, capacity/demand", ext[c]["sliding"], 1.0, detail=f"{c}; friction of the {ext['where']}" + ("" if p["pf"] > 0 else ", base adhesion Su"))
    c = worst("e", max)
    lim = (0.45 if p["rock"] else 1 / 3) * L
    rep.check("Eccentricity e", max(ext[c]["e"], 0), lim, "length", "<=", f"{c}; limit {'0.45 L on rock' if p['rock'] else 'L/3 on soil'}")
    c = worst("bearing")
    rep.check("Bearing, capacity/demand", ext[c]["bearing"], 1.0, detail=f"{c}; {f(ext[c]['stress'], 'stress')} on the effective width")
    i = int(np.argmin(main["rupture"]))
    rep.check("Reinforcement strength, capacity/demand", main["rupture"][i], 1.0, detail=f"Layer {i + 1} at {f(p['z'][i])}; {by}")
    j = int(np.argmin(main["pullout"]))
    rep.check("Pullout, capacity/demand", main["pullout"][j], 1.0, detail=f"Layer {j + 1} at {f(p['z'][j])}; {by}")
    rep.check("Length behind the failure surface", float(main["Le"].min()), 3 * FT, "length", detail="Shortest layer")
    rep.check("Overall stability, FS", F, need, detail=f"{ss.METHODS[own][0]}; slip surface below and behind the block")
    if "stiffness" in res:
        rep.check("Service strain of the geosynthetic (%)", 100 * float(res["stiffness"]["strain"].max()), 2.0 if p["stiff_face"] else 2.5, "factor", "<=", "Simplified Stiffness Method, soil failure limit state")
    rep.check("Reinforcement length L", L, max(0.7 * H, 8 * FT), "length", detail="0.7 H, and not less than 8 ft (2.4 m)")
    rep.check("Embedment D", p["D"], max(H / 20, 2 * FT) if not p["rock"] else 0.0, "length", detail="H/20 for level ground in front, and not less than 2 ft (0.6 m); frost and scour may need more" if not p["rock"] else "Rock at the surface")
    rep.check("Largest vertical spacing", float(np.diff(p["z"]).max()), 32 * INCH, "length", "<=", "32 in")

    Fe = None
    if eq:
        x = eq["ext"]
        rep.check("Seismic sliding, capacity/demand", x["sliding"], 1.0, detail=f"kh = {x['kh']:.3f}")
        if p["r"] < 1 or x["sliding"] < 1:
            rep.check("Sliding movement in the earthquake", eq["move"] * 1000, p["dmax"], "settlement", "<=", f"Yield coefficient ky = {eq['ky']:.3f}")
        rep.check("Seismic eccentricity e", max(x["e"], 0), (1 / 3 + p["geq"] * (0.4 - 1 / 3)) * L, "length", "<=", "Resultant within the middle 2/3 to 8/10 of the base")
        rep.check("Seismic bearing, capacity/demand", x["bearing"], 1.0)
        rep.check("Seismic reinforcement strength, capacity/demand", float(main["rupture_eq"].min()), 1.0, detail=by)
        rep.check("Seismic pullout, capacity/demand", float(main["pullout_eq"].min()), 1.0, detail=f"{by}; friction reduced to 80%")
        try:
            Fe, *_ = ss.critical_circle(overall_section(p, x["kh"]))
            rep.check("Seismic overall stability, FS", Fe, 1.1, detail=f"kh = {x['kh']:.3f}")
        except InputError:
            rep.warnings.append("Overall stability with the earthquake load could not be solved. Check it on the Slope Stability page.")

    _values(rep, p, ext, res, main, eq)
    _tables(rep, p, ext, res, eq)
    _inputs(rep, p)
    _notes(rep, p, ext, res, main, eq, need)
    _draw_section(rep, p, ext, main, crit, F, i)
    _draw_layers(rep, p, res)
    _draw_methods(rep, p, res)
    rep.raw.update(external=ext, methods=res, seismic=eq, FS=F, FS_seismic=Fe, main=main, p=p)
    return rep


def _values(rep, p, ext, res, main, eq) -> None:
    us = p["units"]
    w, s = ext["loads"], ext["Service I"]
    rep.value("Active coefficient of the retained soil Kab", w["ka"], "coef", "Coulomb, wall friction 2/3 φ'b")
    rep.value("Thrust behind the block, horizontal", w["F1H"] + w["F2H"], "force_m", "Service loads")
    rep.value("Bearing pressure, service", s["stress"], "stress", "Use it for the settlement of the block")
    rep.value("Effective width, service", s["width"], "length")
    rep.value("Active coefficient of the fill Ka", active_ka(p), "coef")
    k = int(np.argmax(main["T"]))
    rep.value("Largest tension Tmax", float(main["T"][k]), "force_m", f"Factored, layer {k + 1}")
    rep.value("Reinforcement strength per width, long-term", float(p["Tal"].min()), "force_m", "Nominal, at the end of the design life")
    if p["kind"] != "geogrid":
        rep.value("Steel lost to corrosion, each side", p["loss"] * 1000, "settlement", f"After the zinc is gone; {p['life']:g} years")
    T, a = planar_total(p)
    if T is not None:
        rep.value("Total tension, limit equilibrium", T, "force_m", f"Planar wedge at {a:.0f}°, FS 1.5 on the soil strength, load factor 1.0")
    if eq:
        rep.value("Average seismic coefficient", eq["full"], "coef", f"Height factor {eq['alpha']:.2f}")
        rep.value("Yield coefficient ky, sliding", eq["ky"], "coef", "Not lower than the average coefficient: no sliding" if eq["ky"] >= eq["full"] else "Sliding starts here")
        rep.value("Seismic thrust PAE", eq["ext"]["P"], "force_m", "Static and earthquake together")
        rep.value("Inertia of the active zone Pi", eq["Pi"], "force_m")


def _tables(rep, p, ext, res, eq) -> None:
    rep.table("External stability by load case",
              [("Load case", "text"), ("γ vertical", "factor"), ("γ horizontal", "factor"), ("γ live", "factor"), ("Sliding force", "force_m"), ("Sliding resistance", "force_m"),
               ("Sliding CDR", "factor"), ("e", "length"), ("Bearing pressure", "stress"), ("Factored bearing resistance", "stress"), ("Bearing CDR", "factor")],
              [[n, c["ev"], c["eh"], c["ls"], c["push"], c["hold"], c["sliding"], c["e"], c["stress"], PHI_BEARING * c["qn"], c["bearing"]] for n, c in ((k, ext[k]) for k in CASES)],
              note="CDR = factored resistance / factored load. Traffic counts on top of the block for bearing only. Service I is shown for settlement; its CDR is not a check.")
    w = ext["loads"]
    rows = [["Reinforced fill V1", w["V1"], "-", w["a1"]], ["Soil in the slope V3", w["V3"], "-", w["a3"]], ["Traffic load on the block V2", w["V2"], "-", w["a2"]],
            ["Earth thrust F1", w["F1V"], w["F1H"], w["h"] / 3], ["Thrust from traffic F2", w["F2V"], w["F2H"], w["h"] / 2]]
    rep.table("Loads on the block, not factored", [("Load", "text"), ("Vertical", "force_m"), ("Horizontal", "force_m"), ("Arm", "length")], [r for r in rows if r[1] > 1e-9],
              note="Arm: from the face for V1 to V3, above the base for F1 and F2. The vertical parts of F1 and F2 act at the back of the block.")
    for m, v in res.items():
        cols = [("Layer", "count"), ("Depth", "length"), ("Sv", "length"), ("Tmax", "force_m"), ("Strength CDR", "factor"), ("La", "length"), ("Le", "length"), ("Tmax without live load", "force_m"),
                ("Pullout resistance", "force_m"), ("Pullout CDR", "factor")]
        extra = []
        if m == "stiffness":
            cols.append(("Service strain %", "factor"))
            extra.append(100 * v["strain"])
        if eq:
            cols += [("Seismic Tmd", "force_m"), ("Seismic strength CDR", "factor"), ("Seismic pullout CDR", "factor")]
            extra += [eq["extra"], v["rupture_eq"], v["pullout_eq"]]
        ph = factors(p, m)
        rep.table(f"Reinforcement layers, {METHODS[m]} Method", cols,
                  [[k + 1, p["z"][k], p["Sv"][k], v["T"][k], v["rupture"][k], v["La"][k], v["Le"][k], v["Tp"][k], v["Pr"][k], v["pullout"][k], *[e[k] for e in extra]] for k in range(len(p["z"]))],
                  note=f"Per unit length of wall. Resistance factors: strength {ph['rupture']:.2f}, pullout {ph['pullout']:.2f}. Pullout resistance is nominal.")
    T, _ = planar_total(p)
    rows = [[METHODS[m] + " Method", float(tension(p, m).sum()), float(v["T"].max()), float(v["rupture"].min()), float(v["pullout"].min()), "Checks" if p["method"] in (m, "largest") else "Comparison"] for m, v in res.items()]
    rep.table("Tension by method", [("Method", "text"), ("Sum of Tmax", "force_m"), ("Largest Tmax", "force_m"), ("Lowest strength CDR", "factor"), ("Lowest pullout CDR", "factor"), ("Used for", "text")],
              rows + ([["Limit equilibrium, planar wedge", T, "-", "-", "-", "Comparison"]] if T is not None else []), note="Limit equilibrium: load factor 1.0 and FS 1.5 on tan φ'. The other rows are factored.")
    if eq:
        x = eq["ext"]
        rep.table("Earthquake, external", [("Item", "text"), ("Value", "text")], [
            ["Peak ground acceleration at the site, kh0", f"{eq['kh0']:.3f}"], ["Height factor α", f"{eq['alpha']:.3f}"], ["kh used", f"{x['kh']:.3f}"],
            ["Thrust PAE", gc.show_text(x["P"], "force_m", p["units"])], ["Angle of the critical wedge", f"{x['angle']:.0f}°"], ["Inertia of the block, 0.5 kh W", gc.show_text(x["inertia"], "force_m", p["units"])],
            ["Peak ground velocity", f"{eq['pgv']:.1f} in/s"], ["Yield coefficient ky", f"{eq['ky']:.3f}"], ["Sliding movement", gc.show_text(eq["move"] * 1000, "settlement", p["units"])]])


def _inputs(rep, p) -> None:
    us = p["units"]
    f = lambda v, k="length": gc.show_text(v, k, us)
    for lab, k, kind in (("Wall height H, from the leveling pad", "H", "length"), ("Reinforcement length L", "L", "length"), ("Embedment D", "D", "length"), ("Traffic or live load q", "q", "stress")):
        rep.input(lab, p[k], kind)
    if p["tan"]:
        rep.input("Slope above the wall", f"{p['beta']:.1f}°, " + ("no crest" if not math.isfinite(p["rise"]) else f"{f(p['rise'])} high"), "text")
    for k, n in (("r", "Reinforced fill"), ("b", "Retained soil"), ("f", "Foundation soil")):
        rep.input(n, f"γ = {f(p['g' + k], 'gamma')}, φ' = {p['p' + k]:g}°" + (f", c = {f(p['cf'], 'stress')}" if k == "f" and p["cf"] else ""), "text")
    rep.input("Water table below the base", "None" if p["dw"] is None else f(p["dw"]), "text")
    rep.input("Reinforcement", f"{KINDS[p['kind']]}: {p['what']}", "text")
    if p["kind"] != "geogrid":
        rep.input("Horizontal spacing", f(p["Sh"][0]) if np.ptp(p["Sh"]) < 1e-9 else ", ".join(str(gc.show(v, "length", us)) for v in p["Sh"]) + " " + gc.unit_label("length", us), "text")
    rep.input("Layer depths", ", ".join(str(gc.show(v, "length", us)) for v in p["z"]) + " " + gc.unit_label("length", us), "text")
    rep.input("Design life", f"{p['life']:g} years", "text")
    if p["As"]:
        rep.input("Peak ground acceleration / one-second acceleration", f"{p['As']:g} g / {p['S1']:g} g", "text")


def _notes(rep, p, ext, res, main, eq, need) -> None:
    f = lambda v, k="length": gc.show_text(v, k, p["units"])
    rep.rule("Load and resistance factors", "Strength I: earth weight 1.00 to 1.35, earth pressure 0.90 to 1.50, live load 1.75; sliding 1.0, bearing 0.65", "AASHTO LRFD (2020) §3.4.1, §11.5.7; FHWA-HIF-24-002 §4.4", True)
    rep.rule("Eccentricity", "Within the middle two-thirds on soil, nine-tenths on rock", "AASHTO LRFD (2020) §11.6.3.3; FHWA-HIF-24-002 §4.4.8", True)
    ph = factors(p, "simplified" if p["method"] == "largest" else p["method"])
    rep.rule("Reinforcement", f"Resistance factors: strength {ph['rupture']:.2f}, pullout {ph['pullout']:.2f}", "AASHTO LRFD (2020) Table 11.5.7-1; FHWA-HIF-24-002 §4.4.9", True)
    rep.rule("Size of the wall", "L at least 0.7 H and 8 ft; embedment at least H/20 and 2 ft; layers at most 32 in apart; 3 ft behind the failure surface", "FHWA-HIF-24-002 §2, §4.4", True)
    rep.rule("Overall stability", f"FS ≥ {need:g} ({'resistance factor 0.65, the wall supports a structure' if p['critical'] else 'resistance factor 0.75'})", "AASHTO LRFD (2020) §11.6.3.7", True)
    if eq:
        rep.rule("Earthquake", "Extreme Event I: load factor 1.0 on earthquake loads, resistance factor 1.0 for sliding and bearing", "AASHTO LRFD (2020) §11.10.7; FHWA-HIF-24-002 §6.1", True)
        rep.rule("Overall stability in an earthquake", "FS ≥ 1.1 with the reduced kh", "FHWA GEC-4 §5.10.3.1; Caltrans (January 2026) uses 1/3 of the peak ground acceleration", False)
    else:
        rep.warnings.append("No earthquake load was entered. AASHTO lets most MSE walls skip it in Seismic Zones 1 to 3 when the site-adjusted peak acceleration is 0.4 g or less and the soil does not liquefy or lose strength.")
    if p["pr"] > 34:
        rep.warnings.append("The friction angle of the reinforced fill is above 34°. Use more than 34° only with shear tests on the actual fill (40° at most).")
    if p["pf"] <= 0 and ext["Strength I, maximum"]["stress"] > 3 * p["cf"]:
        rep.warnings.append("The bearing pressure is above 3·Su of the clay below: the soft soil can be squeezed out sideways (FHWA-HIF-24-002 §4.4.8).")
    if p["q"] and p["tan"] and not math.isfinite(p["rise"]):
        rep.warnings.append("Traffic was placed on an endless slope, over its whole length. If the slope ends at a road, enter the slope height.")
    top = float(p["z"][0])
    if top > 0.8:
        rep.warnings.append(f"The first layer is {f(top)} below the top. It carries a large part of the face: check the top panel.")
    if p["kind"] == "geogrid" and p["J"] is None:
        rep.warnings.append("Without the stiffness J, only the Simplified Method was run. Enter J at 2% strain (1,000 h) to compare the Simplified Stiffness Method.")
    if p["kind"] == "geogrid" and "stiffness" in res:
        rep.notes.append("The Simplified Stiffness Method gives less tension than the Simplified Method because it was fitted to measured walls. The facing factor 1.0 is on the safe side.")
    rep.notes += [
        "All loads and strengths are per unit length of wall. H is measured from the leveling pad, so it includes the embedment.",
        "Thrust behind the block: Coulomb with wall friction 2/3 of φ' of the retained soil. The soil in front of the wall is not counted.",
        "The fill is free-draining: no water pressure inside or behind the block. If water can stand there, add a drain or design for it.",
        "Steel: zinc coating 3.4 mil. Loss each side: zinc 0.58 mil per year for 2 years, then 0.16; steel 0.47 mil per year after that. This holds only for fill that meets the AASHTO electrochemical limits (pH 5 to 10, resistivity 3,000 ohm-cm or more).",
        "The connection to the facing must carry the full Tmax. The connection, the facing panels, traffic barriers and settlement are not checked here.",
        "Compound slip surfaces that cut through some of the layers are not searched. Check them for sloping ground, surcharges, tiered walls and soft foundations.",
        "Overall stability uses unfactored loads, with the block kept whole. The slip circle was searched by Bishop, then checked by Spencer.",
    ]
    if eq:
        rep.notes.append("Earthquake: the thrust comes from trial wedges with wall friction equal to φ', at a third of the height. Half of the inertia of the block is added. Sliding movement follows Anderson and others (NCHRP Report 611), an average value.")
        rep.notes.append("Tension in the earthquake = factored static tension (vertical load factor 1.35) without live load + the inertia of the active zone. Resistance factor for geosynthetics 1.0; AASHTO allows 1.2.")
    rep.refs += ["mse-external", "mse-internal", "mse-reinforcement"] + (["mse-seismic"] if eq else []) + ["slope-methods", "slope-required-fs"]


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_section(rep, p, ext, main, crit, F, worst) -> None:
    us = p["units"]
    f = lambda v, k="length": gc.show_text(v, k, us)
    X = lambda v: gc.from_si(v, "length", us)
    H, L, D = p["H"], p["L"], p["D"]
    fig, a = gc.new_figure(9.6, 6.4)
    cx, cy = crit.x[0], crit.y[0] + D
    left, right = min(-0.55 * H, cx.min() - 0.08 * H), min(max(L + 0.9 * H, cx.max() + 0.12 * H), 3.2 * H)
    bottom = min(-0.4 * H, cy.min() - 0.08 * H)
    xs = np.linspace(0, right, 200)
    top = H + slope_height(p, xs)
    a.fill_between([X(left), X(right)], X(bottom), 0, color=gc.C_CLAY, lw=0)
    a.fill_between([X(left), 0], 0, X(D), color=gc.C_CLAY, lw=0)
    a.fill_between(X(xs), 0, X(top), color=gc.C_SAND, lw=0)
    a.fill([0, X(L), X(L), 0], [0, 0, X(H), X(H)], color="#ecd6a0", lw=0)
    a.plot(X(xs), X(top), color=gc.INK, lw=1.4)
    a.plot([X(left), 0], [X(D)] * 2, color=gc.INK, lw=1.4)
    a.fill([0, X(-0.02 * H), X(-0.02 * H), 0], [0, 0, X(H), X(H)], color=gc.C_CONCRETE, ec=gc.INK, lw=1)
    for k, z in enumerate(p["z"]):
        bad = min(main["rupture"][k], main["pullout"][k]) < 1 - 1e-9
        a.plot([0, X(L)], [X(H - z)] * 2, color=gc.C_WARN if bad else "#3c4654", lw=1.9 if bad else 1.3)
    if p["kind"] == "geogrid":
        line = [(0, 0), (H / math.tan(math.radians(45 + p["pr"] / 2)), H)]
    else:
        s1 = top_shift(p)
        h1 = H + s1
        line = [(0, 0), (0.3 * h1, h1 / 2), (0.3 * h1, h1)]
    a.plot([X(x) for x, _ in line], [X(y) for _, y in line], color=gc.C_ACTIVE, lw=2, ls=(0, (5, 3)), label="Failure surface inside the block")
    a.plot(X(cx), X(cy), color=gc.C_WARN, lw=2, label=f"Critical slip circle, FS {F:.2f}")
    w = ext["loads"]
    y = (w["F1H"] * w["h"] / 3 + w["F2H"] * w["h"] / 2) / (w["F1H"] + w["F2H"])
    a.annotate("", (X(L), X(y)), (X(L + 0.42 * H), X(y + 0.42 * H * math.tan(math.radians(2 / 3 * p["pb"])))), arrowprops=dict(arrowstyle="-|>", color=gc.C_ACTIVE, lw=2.4))
    a.text(X(L + 0.42 * H), X(y + 0.18 * H), f"F horizontal = {f(w['F1H'] + w['F2H'], 'force_m')}", fontsize=9, ha="center", va="bottom", bbox=gc.label_box())
    sv = ext["Service I"]
    if math.isfinite(sv["stress"]):
        d = 0.11 * H
        a.fill([0, X(sv["width"]), X(sv["width"]), 0], [0, 0, X(-d), X(-d)], color=gc.C_PASSIVE, alpha=0.45, lw=0)
        a.text(X(sv["width"] / 2), X(-d / 2), f"{f(sv['stress'], 'stress')} service", fontsize=9, ha="center", va="center", bbox=gc.label_box())
    if p["q"]:
        x0 = p["Xs"] if math.isfinite(p["rise"]) and p["tan"] else 0
        for x in np.linspace(x0 + 0.03 * H, max(right - 0.05 * H, x0 + 0.1 * H), 9):
            yy = H + float(slope_height(p, x))
            a.annotate("", (X(x), X(yy)), (X(x), X(yy + 0.08 * H)), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1))
        a.text(X((x0 + right) / 2), X(H + float(slope_height(p, right)) + 0.1 * H), f"q = {f(p['q'], 'stress')}", fontsize=9, ha="center", va="bottom")
    dim = dict(arrowstyle="<|-|>", color=gc.MUTED, lw=1)
    a.annotate("", (X(-0.16 * H), 0), (X(-0.16 * H), X(H)), arrowprops=dim)
    a.text(X(-0.16 * H), X(0.55 * H), f"H = {f(H)}", fontsize=9, rotation=90, ha="center", va="center", bbox=gc.label_box())
    a.text(X(L / 2), X(H * 0.985), f"L = {f(L)}", fontsize=9, ha="center", va="top", bbox=gc.label_box())
    if right < 2.4 * H:
        a.text(X(L * 0.97), X(0.06 * H), f"Fill: γ {f(p['gr'], 'gamma')}, φ' {p['pr']:g}°", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    a.text(X(right - 0.02 * H), X(0.02 * H), f"Retained: γ {f(p['gb'], 'gamma')}, φ' {p['pb']:g}°", fontsize=8.5, ha="right", va="bottom", bbox=gc.label_box())
    a.set_aspect("equal")
    a.set_xlim(X(left), X(right))
    a.set_ylim(X(bottom), X(H + float(slope_height(p, right)) + (0.2 if p["q"] else 0.06) * H))
    a.set_xlabel(f"Distance from the face ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Height above the base ({gc.unit_label('length', us)})")
    fig.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.02), ncol=2)
    rep.figure("Wall section, loads and slip surfaces", fig, "Red layers fail a strength or pullout check. The slip circle is for overall stability.")


def _draw_layers(rep, p, res) -> None:
    us = p["units"]
    X = lambda v, k: gc.from_si(np.asarray(v, float), k, us)
    fig, ax = gc.new_figure(10.6, 4.9, 3)
    z = X(p["z"], "length")
    for m, v in res.items():
        for a, k, kind in ((ax[0], "T", "force_m"), (ax[1], "rupture", "factor"), (ax[2], "pullout", "factor")):
            a.plot(X(v[k], kind), z, "-o", color=COLORS[m], lw=1.8, ms=4.5, label=METHODS[m])
    cap = float(np.max([v["T"].max() for v in res.values()]))
    for a, t in zip(ax, (f"Tension Tmax ({gc.unit_label('force_m', us)})", "Strength, capacity/demand", "Pullout, capacity/demand")):
        a.set_title(t, fontsize=10.5, loc="left", fontweight="bold")
        a.set_ylim(X(p["H"], "length"), 0)
        a.grid(color=gc.GRID, lw=0.8)
        a.set_axisbelow(True)
    ax[0].set_xlim(0, float(X(cap, "force_m")) * 1.12)
    for a, k in ((ax[1], "rupture"), (ax[2], "pullout")):
        a.axvline(1, color=gc.C_WARN, lw=1.6, ls=(0, (4, 3)), label="Required 1.0")
        hi = max(float(v[k].max()) for v in res.values())
        a.set_xlim(0, min(max(hi * 1.08, 1.5), 8))
    ax[0].set_ylabel(f"Depth below the top ({gc.unit_label('length', us)})")
    h, lab = ax[1].get_legend_handles_labels()
    fig.legend(h, lab, fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.03), ncol=4)
    fig.tight_layout()
    rep.figure("Tension and safety of each layer", fig, "Factored values. A point left of the dashed line fails.")


def _draw_methods(rep, p, res) -> None:
    us = p["units"]
    T, _ = planar_total(p)
    rows = [(METHODS[m], float(v["T"].sum()), COLORS[m]) for m, v in res.items()] + [("Limit equilibrium, FS 1.5\n(load factor 1.0)", T, "#9aa3ad")] * (T is not None)
    fig, a = gc.new_figure(9.2, 0.6 * len(rows) + 1.2)
    vals = [gc.from_si(r[1], "force_m", us) for r in rows]
    a.barh(range(len(rows)), vals, 0.58, color=[r[2] for r in rows])
    for i, v in enumerate(vals):
        a.text(v, i, f" {v:.1f}", va="center", fontsize=9)
    a.set_yticks(range(len(rows)), [r[0] for r in rows])
    a.invert_yaxis()
    a.set_xlim(0, 1.15 * max(vals))
    a.grid(axis="x", color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel(f"Sum of the tension of all layers ({gc.unit_label('force_m', us)})")
    fig.tight_layout()
    rep.figure("Total reinforcement tension by method", fig)
