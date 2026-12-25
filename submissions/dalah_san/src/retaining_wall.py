"""
Cantilever (T-shaped) retaining wall: overturning, sliding, eccentricity, bearing.

Earth pressure on the vertical plane through the heel by Rankine (default), Coulomb,
Caquot-Kerisel, at-rest, or IBC Table 1610.1; optional surcharge, water behind the
wall and Mononobe-Okabe earthquake case.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Tuple

import geo_common as gc
import overall_stability as overall
import slope_stability as ss
from geo_common import GAMMA_W, InputError, Reader, Report


# IBC 2024 §1807.2.3: sliding and overturning, with 0.7 x nominal earthquake load
IBC_STATIC, IBC_SEISMIC, EQ_FACTOR = 1.5, 1.1, 0.7
# IBC 2024 Table 1610.1: lateral soil load, psf per foot of depth (active, at-rest), moist soil
IBC_SOIL = {
    "GW": (30, 60), "GP": (30, 60), "GM": (40, 60), "GC": (45, 60), "SW": (30, 60), "SP": (30, 60), "SM": (45, 60),
    "SM-SC": (45, 100), "SC": (60, 100), "ML": (45, 100), "ML-CL": (60, 100), "CL": (60, 100),
}
PSF_PER_FT = 0.1570875  # kPa per m
METHODS = ["Rankine", "Coulomb", "Caquot-Kerisel", "At-rest", "IBC active", "IBC at-rest"]
LEVEL_ONLY = METHODS[2:]
SDC_HEIGHT = 1.829  # m (6 ft), §1803.5.12 and §1807.2.2


def _read(data: Dict[str, Any]) -> Dict[str, Any]:
    r = Reader(data)
    p = {
        "units": r.units,
        "H": r.num("stem_height", "Stem height", "length", positive=True, hi=30),
        "t_top": r.num("stem_top", "Stem top thickness", "length", positive=True),
        "t_bot": r.num("stem_bottom", "Stem bottom thickness", "length", positive=True),
        "t_base": r.num("base_thickness", "Base thickness", "length", positive=True),
        "toe": r.num("toe", "Toe length", "length", lo=0),
        "heel": r.num("heel", "Heel length", "length", lo=0),
        "D": r.num("embedment", "Embedment depth", "length", lo=0),
        "alpha": r.num("backfill_slope", "Backfill slope", "angle", 0.0, lo=0, hi=45),
        "q": r.num("surcharge", "Surcharge", "stress", 0.0, lo=0),
        "zw": r.opt("water_depth", "Water depth behind the wall", "length", lo=0),
        "gc": r.num("gamma_c", "Concrete unit weight", "gamma", 23.58, positive=True),
        "g1": r.num("gamma1", "Backfill unit weight", "gamma", positive=True),
        "gs1": r.opt("gamma1_sat", "Backfill saturated unit weight", "gamma", positive=True),
        "phi1": r.num("phi1", "Backfill friction angle", "angle", lo=1, hi=50),
        "g2": r.num("gamma2", "Foundation soil unit weight", "gamma", positive=True),
        "phi2": r.num("phi2", "Foundation soil friction angle", "angle", lo=0, hi=50),
        "c2": r.num("c2", "Foundation soil cohesion", "stress", 0.0, lo=0),
        "k1": r.num("k1", "Base friction factor k1", "coef", 2 / 3, lo=0, hi=1),
        "k2": r.num("k2", "Base adhesion factor k2", "coef", 2 / 3, lo=0, hi=1),
        "passive": r.num("passive_fraction", "Passive resistance used", "coef", 0.0, lo=0, hi=1),
        "kh": r.num("kh", "Horizontal seismic coefficient kh", "coef", 0.0, lo=0, hi=0.6),
        "kv": r.num("kv", "Vertical seismic coefficient kv", "coef", 0.0, lo=-0.3, hi=0.3),
        "inertia": r.flag("wall_inertia", True),
        "FSo": r.num("fs_overturning", "Required FS, overturning", "factor", IBC_STATIC, positive=True),
        "FSs": r.num("fs_sliding", "Required FS, sliding", "factor", IBC_STATIC, positive=True),
        "FSb": r.num("fs_bearing", "Required FS, bearing", "factor", 3.0, positive=True),
        "method": r.choice("pressure_method", "Earth pressure method", METHODS, "Rankine"),
        "delta": r.num("delta_ratio", "Wall friction δ/φ'", "coef", 2 / 3, lo=0, hi=1),
        "ocr": r.num("ocr", "Overconsolidation ratio OCR", "coef", 1.0, lo=1, hi=20),
        "soil": r.choice("soil_class", "Backfill soil class", ["", *IBC_SOIL], ""),
        "firm": r.opt("firm_depth", "Firm ground below the base", "length", positive=True),
        "overall": overall.read_use(r, "permanent"),
        "rock": r.choice("foundation", "Foundation type", ["soil", "rock"], "soil") == "rock",
    }
    if p["t_bot"] < p["t_top"]:
        raise InputError("Stem bottom thickness must not be smaller than the top thickness.")
    if p["alpha"] >= p["phi1"]:
        raise InputError("Backfill slope must be flatter than the backfill friction angle.")
    if p["c2"] == 0 and p["phi2"] == 0:
        raise InputError("Foundation soil needs a friction angle or a cohesion.")
    p["B"] = p["toe"] + p["t_bot"] + p["heel"]
    # Height of the vertical plane through the heel, from the base underside to the ground
    p["Hp"] = p["H"] + p["t_base"] + p["heel"] * math.tan(math.radians(p["alpha"]))
    p["water"] = p["zw"] is not None and p["zw"] < p["H"] + p["t_base"]
    if p["water"]:
        if p["alpha"] > 0:
            raise InputError("Water behind the wall can only be combined with a level backfill (slope 0).")
        if p["gs1"] is None:
            p["gs1"] = p["g1"]
    return p


def _weights(p: Dict[str, Any]) -> List[Tuple[str, float, float, str]]:
    """(name, weight kN/m, arm from toe m, group) - front face tapered, back face vertical."""
    H, tt, tb = p["H"], p["t_top"], p["t_bot"]
    x_back = p["toe"] + tb
    w = [("Stem, rectangular part", p["gc"] * tt * H, x_back - tt / 2, "concrete")]
    if tb > tt:
        w.append(("Stem, tapered part", p["gc"] * 0.5 * (tb - tt) * H, p["toe"] + (tb - tt) * 2 / 3, "concrete"))
    w.append(("Base slab", p["gc"] * p["B"] * p["t_base"], p["B"] / 2, "concrete"))
    if p["heel"] > 0:
        xh = x_back + p["heel"] / 2
        if p["water"]:
            dry = min(p["zw"], H)
            w.append(("Soil on heel above water", p["g1"] * dry * p["heel"], xh, "soil"))
            if H > dry:
                w.append(("Soil on heel below water", p["gs1"] * (H - dry) * p["heel"], xh, "soil"))
        else:
            w.append(("Soil on heel", p["g1"] * H * p["heel"], xh, "soil"))
        rise = p["heel"] * math.tan(math.radians(p["alpha"]))
        if rise > 0:
            w.append(("Soil wedge under slope", p["g1"] * 0.5 * rise * p["heel"], x_back + p["heel"] * 2 / 3, "soil"))
    return w


def coefficient(p: Dict[str, Any], method: str) -> Tuple[float, float]:
    """(K, slope of the thrust in degrees). Except for Rankine, K is the horizontal part only."""
    phi = p["phi1"]
    if method == "Rankine":
        return gc.rankine_ka(phi, p["alpha"]), p["alpha"]
    if method in LEVEL_ONLY and p["alpha"] > 0:
        raise InputError(f"{method} pressure is only available for a level backfill (slope 0). Use Rankine or Coulomb.")
    if method == "Coulomb":
        d = phi * p["delta"]
        return gc.coulomb_ka(phi, d, p["alpha"]) * math.cos(math.radians(d)), 0.0
    if method == "Caquot-Kerisel":
        return gc.horizontal_ka(phi, method, p["delta"]), 0.0
    if method == "At-rest":
        return gc.at_rest_k0(phi, p["ocr"]), 0.0
    if not p["soil"]:
        raise InputError("Choose the backfill soil class to use IBC Table 1610.1.")
    return IBC_SOIL[p["soil"]][method == "IBC at-rest"] * PSF_PER_FT / p["g1"], 0.0


def _lateral(p: Dict[str, Any], ka: float, incl: float) -> List[Tuple[str, float, float, float]]:
    """(name, horizontal kN/m, vertical kN/m, height above base underside m)"""
    H, a = p["Hp"], math.radians(incl)
    out = []
    if p["water"]:
        z1, hw = p["zw"], H - p["zw"]
        s1 = ka * p["g1"] * z1
        s2 = ka * (p["gs1"] - GAMMA_W) * hw
        out += [
            ("Soil above water", 0.5 * s1 * z1, 0.0, hw + z1 / 3),
            ("Soil below water, constant part", s1 * hw, 0.0, hw / 2),
            ("Soil below water, triangular part", 0.5 * s2 * hw, 0.0, hw / 3),
            ("Water", 0.5 * GAMMA_W * hw ** 2, 0.0, hw / 3),
        ]
        out = [o for o in out if o[1] > 1e-9]
    else:
        pa = 0.5 * ka * p["g1"] * H ** 2
        out.append(("Active earth pressure", pa * math.cos(a), pa * math.sin(a), H / 3))
    if p["q"] > 0:
        ps = ka * p["q"] * H
        out.append(("Surcharge", ps * math.cos(a), ps * math.sin(a), H / 2))
    return out


def _bearing(p: Dict[str, Any], e: float, V: float, Hh: float) -> Dict[str, float]:
    phi, B1 = p["phi2"], p["B"] - 2 * abs(e)
    nc, nq, ng = gc.bearing_factors(phi)
    t, s = math.tan(math.radians(phi)), math.sin(math.radians(phi))
    if B1 <= 0:
        return dict(qu=0.0, Bp=max(B1, 0.0), Nc=nc, Nq=nq, Ng=ng, psi=0.0, Fcd=1, Fqd=1, Fci=0, Fqi=0, Fgi=0)
    fqd = 1 + 2 * t * (1 - s) ** 2 * p["D"] / B1
    fcd = fqd - (1 - fqd) / (nc * t) if phi > 0 else 1 + 0.4 * p["D"] / B1
    psi = math.degrees(math.atan2(Hh, V))
    fci = max(0.0, 1 - psi / 90) ** 2
    fgi = max(0.0, 1 - psi / phi) ** 2 if phi > 0 else 0.0
    qu = p["c2"] * nc * fcd * fci + p["g2"] * p["D"] * nq * fqd * fci + 0.5 * p["g2"] * B1 * ng * fgi
    return dict(qu=qu, Bp=B1, Nc=nc, Nq=nq, Ng=ng, psi=psi, Fcd=fcd, Fqd=fqd, Fci=fci, Fqi=fci, Fgi=fgi)


def _case(p: Dict[str, Any], weights, lateral, uplift: Tuple[float, float], seismic: bool) -> Dict[str, Any]:
    B = p["B"]
    W = sum(w[1] for w in weights)
    Mw = sum(w[1] * w[2] for w in weights)
    kv = EQ_FACTOR * p["kv"] if seismic else 0.0
    Ph = sum(f[1] for f in lateral)
    Pv = sum(f[2] for f in lateral)
    Mo = sum(f[1] * f[3] for f in lateral) + uplift[0] * uplift[1]
    MR = Mw * (1 - kv) + Pv * B
    V = W * (1 - kv) + Pv - uplift[0]
    kp = gc.rankine_kp(p["phi2"])
    Pp = 0.5 * kp * p["g2"] * p["D"] ** 2 + 2 * p["c2"] * math.sqrt(kp) * p["D"]
    if V <= 0:
        raise InputError("Water uplift is larger than the weight of the wall and soil. Lower the water level or enlarge the wall.")
    base = V * math.tan(math.radians(p["k1"] * p["phi2"])) + p["k2"] * p["c2"] * B

    def pressures(V_, M_) -> Tuple[float, float, float, float]:
        e = B / 2 - M_ / V_
        if abs(e) >= B / 2:
            return e, math.inf, 0.0, 0.0
        if abs(e) <= B / 6 + 1e-12:
            return e, V_ / B * (1 + 6 * e / B), V_ / B * (1 - 6 * e / B), B
        length = 3 * (B / 2 - abs(e))
        peak = 2 * V_ / length
        return (e, peak, 0.0, length) if e > 0 else (e, 0.0, peak, length)

    e, qt, qh, contact = pressures(V, MR - Mo)
    b = _bearing(p, e, V, Ph)
    # Live surcharge above the heel pushes down as well: take the worse bearing result
    if p["q"] > 0 and p["heel"] > 0 and not seismic:
        dV = p["q"] * p["heel"]
        e2, qt2, qh2, c2 = pressures(V + dV, MR - Mo + dV * (B - p["heel"] / 2))
        b2 = _bearing(p, e2, V + dV, Ph)
        if b2["qu"] / max(qt2, qh2) < b["qu"] / max(qt, qh):
            b, bearing_q = b2, max(qt2, qh2)
        else:
            bearing_q = max(qt, qh)
    else:
        bearing_q = max(qt, qh)
    return dict(V=V, W=W, MR=MR, Mo=Mo, Ph=Ph, Pv=Pv, Pp=Pp, base=base, e=e, qtoe=qt, qheel=qh, contact=contact,
                FSo=MR / Mo if Mo > 0 else math.inf,
                FSs=(base + p["passive"] * Pp) / Ph if Ph > 0 else math.inf,
                FSs_no=base / Ph if Ph > 0 else math.inf, FSs_full=(base + Pp) / Ph if Ph > 0 else math.inf,
                FSb=b["qu"] / bearing_q if bearing_q > 0 else math.inf, qmax=bearing_q, **{"b_" + k: v for k, v in b.items()})


def analyse(data: Dict[str, Any]) -> Report:
    p = _read(data)
    main = _solve(p, p["method"])
    others = {}
    for m in METHODS:
        try:
            others[m] = main if m == p["method"] else _solve(p, m)
        except InputError:
            continue
    rep = _report(p, main, others)
    rep.raw.update(ka=main["ka"], kae=main["kae"], static=main["st"], seismic=main["se"], B=p["B"], Hp=p["Hp"], methods=others)
    return rep


def _solve(p: Dict[str, Any], method: str) -> Dict[str, Any]:
    """Static and earthquake results with one earth pressure method."""
    ka, incl = coefficient(p, method)
    weights, lateral = _weights(p), _lateral(p, ka, incl)
    if p["water"]:
        # Linear uplift: full head under the heel, zero at the toe
        hw = p["Hp"] - p["zw"]
        uplift = (0.5 * GAMMA_W * hw * p["B"], p["B"] * 2 / 3)
    else:
        uplift = (0.0, 0.0)
    st = _case(p, weights, lateral, uplift, False)
    if p["q"] > 0:
        # IBC 2024 §1807.2.3 also asks for the case with the variable load set to zero
        bare = _case(p, weights, [f for f in lateral if f[0] != "Surcharge"], uplift, False)
        st["FSo"], st["FSs"] = min(st["FSo"], bare["FSo"]), min(st["FSs"], bare["FSs"])

    se: Optional[Dict[str, Any]] = None
    kae = None
    if p["kh"] > 0:
        kae = gc.mononobe_okabe_ka(p["phi1"], p["alpha"], p["alpha"], p["kh"], p["kv"])
        a = math.radians(p["alpha"])
        # Increment uses the total unit weight of the soil actually behind the wall
        g = p["g1"]
        if p["water"]:
            g = (p["g1"] * p["zw"] + p["gs1"] * (p["Hp"] - p["zw"])) / p["Hp"]
        dP = EQ_FACTOR * max(0.0, 0.5 * g * p["Hp"] ** 2 * (kae * (1 - p["kv"]) - gc.rankine_ka(p["phi1"], p["alpha"])))
        lat = list(lateral)
        lat.append(("0.7 × seismic increment ΔPae", dP * math.cos(a), dP * math.sin(a), 0.6 * p["Hp"]))
        if p["inertia"]:
            W = sum(w[1] for w in weights)
            lat.append(("0.7 × inertia of wall and heel soil", EQ_FACTOR * p["kh"] * W, 0.0, _centroid_height(p, weights)))
        se = _case(p, weights, lat, uplift, True)
        se["lateral"] = lat
    return dict(ka=ka, incl=incl, kae=kae, weights=weights, lateral=lateral, uplift=uplift, st=st, se=se)


def _centroid_height(p: Dict[str, Any], weights) -> float:
    H, b = p["H"], p["t_base"]
    y = {
        "Stem, rectangular part": b + H / 2, "Stem, tapered part": b + H / 3, "Base slab": b / 2, "Soil on heel": b + H / 2,
        "Soil wedge under slope": b + H + (p["Hp"] - H - b) / 3,
    }
    if p["water"]:
        dry = min(p["zw"], H)
        y["Soil on heel above water"] = b + H - dry / 2
        y["Soil on heel below water"] = b + (H - dry) / 2
    return sum(w[1] * y[w[0]] for w in weights) / sum(w[1] for w in weights)


def _compare(rep: Report, p, others, limit: float) -> None:
    us = p["units"]
    rows, bars = [], []
    for m, r in others.items():
        s, e = r["st"], r["se"]
        ok = s["FSo"] >= p["FSo"] - 5e-4 and s["FSs"] >= p["FSs"] - 5e-4 and abs(s["e"]) <= limit + 1e-9 and s["FSb"] >= p["FSb"] - 5e-4
        if e:
            ok = ok and e["FSo"] >= IBC_SEISMIC - 5e-4 and e["FSs"] >= IBC_SEISMIC - 5e-4 and abs(e["e"]) <= p["B"] / 2 and e["FSb"] >= 0.75 * p["FSb"] - 5e-4
        rows.append([m, r["ka"] * math.cos(math.radians(r["incl"])), s["Ph"], s["FSo"], s["FSs"], s["FSb"], s["e"],
                     "OK" if ok else "NG", "Chosen" if m == p["method"] else ""])
        bars.append((m, s["Ph"], min(s["FSs"], 99.0)))
    rep.table("Result with each earth pressure method",
              [("Method", "text"), ("K (horizontal)", "coef"), ("Horizontal thrust", "force_m"), ("Overturning FS", "factor"), ("Sliding FS", "factor"),
               ("Bearing FS", "factor"), ("e", "length"), ("Result", "text"), ("Note", "text")], rows,
              note=f"Same wall, static values. The checks above use the row marked Chosen. Coulomb and Caquot-Kerisel use wall friction δ/φ' = {p['delta']:.2f}; "
                   "the upward friction on the wall is not counted (safe side).")
    fig, ax = gc.new_figure(10.5, 0.55 * len(bars) + 1.5, 2)
    y = list(range(len(bars)))[::-1]
    for a, vals, title, fmt in ((ax[0], [gc.from_si(b[1], "force_m", us) for b in bars], f"Horizontal thrust ({gc.unit_label('force_m', us)})", "{:.1f}"),
                                (ax[1], [b[2] for b in bars], "Sliding FS", "{:.2f}")):
        a.barh(y, vals, height=0.55, color=[gc.C_WATER if b[0] == p["method"] else "#9dc8f7" for b in bars])
        for yi, v in zip(y, vals):
            a.text(v, yi, " " + fmt.format(v), va="center", fontsize=9)
        a.set_yticks(y)
        a.set_yticklabels([b[0] + (" (chosen)" if b[0] == p["method"] else "") for b in bars] if a is ax[0] else [""] * len(bars))
        a.tick_params(axis="y", length=0)
        a.set_xlim(0, 1.18 * max(vals + [p["FSs"] if a is ax[1] else 0]))
        a.set_title(title, fontsize=10.5, loc="left", fontweight="bold")
        a.grid(axis="x", color=gc.GRID, lw=0.8)
        a.set_axisbelow(True)
    ax[1].axvline(p["FSs"], color=gc.C_WARN, lw=1.6, ls=(0, (4, 3)))
    ax[1].text(p["FSs"], len(bars) - 0.52, f" required {p['FSs']:g}", fontsize=8.5, va="bottom", color=gc.INK)
    ax[1].set_ylim(-0.6, len(bars) - 0.1)
    ax[0].set_ylim(-0.6, len(bars) - 0.1)
    fig.tight_layout()
    rep.figure("Result by earth pressure method", fig)


def _report(p, main, others) -> Report:
    ka, incl, kae, weights, lateral, uplift, st, se = (main[k] for k in ("ka", "incl", "kae", "weights", "lateral", "uplift", "st", "se"))
    rep = Report("retaining-wall", "Cantilever Retaining Wall Stability", p["units"])
    lim = p["B"] / (4 if p["rock"] else 6)
    lim_txt = "B/4 on rock" if p["rock"] else "B/6 on soil"

    code = "IBC 2024 §1807.2.3"
    p["FSo"] = rep.at_least("Overturning FS", p["FSo"], IBC_STATIC, code)
    p["FSs"] = rep.at_least("Sliding FS", p["FSs"], IBC_STATIC, code)
    rep.rule("Sliding and overturning", "FS ≥ 1.5; ASCE 7 load combinations do not apply", code, True)
    rep.rule("Sliding and overturning with earthquake", "FS ≥ 1.1 with 0.7 × earthquake load and 1.0 × other loads", code, True)
    rep.rule("Lateral soil load", "Active pressure if the wall can move at the top, at-rest pressure if it cannot. For structures below grade, Table 1610.1 is the minimum unless a geotechnical investigation gives other values",
             "IBC 2024 §1610.1", True)
    if p["soil"] and p["alpha"] == 0 and p["method"] not in ("IBC active", "IBC at-rest"):
        need, have = IBC_SOIL[p["soil"]][p["method"] == "At-rest"] * PSF_PER_FT, ka * p["g1"]
        if have < need - 1e-6:
            rep.warnings.append(f"{p['method']} gives {gc.show_text(have, 'gamma', p['units'])} of lateral load per unit depth, less than {gc.show_text(need, 'gamma', p['units'])} in IBC 2024 Table 1610.1 for {p['soil']}. "
                                "For a structure below grade, use the table unless a geotechnical investigation supports the lower value.")
    rep.rule("Eccentricity", f"Resultant within {lim_txt}", "USACE EM 1110-2-2502; UFC 3-220-20 (2025)", False)
    rep.rule("Bearing capacity", "FS 3 (UFC: 2.5 to 3)", "UFC 3-220-20 (2025) §4-5.1.4; USACE EM 1110-2-2502", False)
    if se:
        rep.rule("Bearing capacity with earthquake", "75% of the static FS (one-third increase); the geotechnical report must allow it", "Common practice; IBC gives no FS", False)
    elif p["Hp"] > SDC_HEIGHT:
        rep.warnings.append("No earthquake load was entered. In Seismic Design Category D, E or F, IBC 2024 §1803.5.12 and §1807.2.2 require seismic earth pressure "
                            "on walls holding more than 6 ft (1.83 m) of backfill. Enter kh in that case.")

    rep.check("Overturning, FS", st["FSo"], p["FSo"], detail="Resisting moment / overturning moment about the toe")
    rep.check("Sliding, FS", st["FSs"], p["FSs"], detail=(
        "Base friction only" if p["passive"] == 0 else f"Base friction + {p['passive']:.0%} of passive resistance"))
    rep.check("Eccentricity e", abs(st["e"]), lim, "length", "<=", f"Limit {lim_txt}")
    rep.check("Bearing capacity, FS", st["FSb"], p["FSb"], detail="Ultimate bearing capacity / largest base pressure")
    if se:
        rep.check("Seismic overturning, FS", se["FSo"], IBC_SEISMIC, detail="With 0.7 × earthquake load")
        rep.check("Seismic sliding, FS", se["FSs"], IBC_SEISMIC, detail="With 0.7 × earthquake load")
        rep.check("Seismic eccentricity e", abs(se["e"]), p["B"] / 2, "length", "<=", "Resultant must stay within the base")
        rep.check("Seismic bearing capacity, FS", se["FSb"], 0.75 * p["FSb"], detail="Required = 75% of the static value")

    rep.value("Base width B", p["B"], "length")
    rep.value("Earth pressure coefficient K", ka, "coef", f"{p['method']}, on the vertical plane at the heel")
    if kae is not None:
        rep.value("Seismic coefficient Kae", kae, "coef", "Mononobe-Okabe")
    rep.value("Horizontal thrust", st["Ph"], "force_m")
    rep.value("Net vertical load ΣV", st["V"], "force_m")
    rep.value("Base pressure at toe", st["qtoe"], "stress")
    rep.value("Base pressure at heel", st["qheel"], "stress")
    rep.value("Ultimate bearing capacity qu", st["b_qu"], "stress")
    # Stem design actions, unfactored: pressure on the stem only (above the base slab)
    H, a = p["H"], math.radians(incl)
    if p["water"]:
        z = min(p["zw"], H)
        h = H - z
        s1 = ka * p["g1"] * z
        s2 = (ka * (p["gs1"] - GAMMA_W) + GAMMA_W) * h
        V = 0.5 * s1 * z + s1 * h + 0.5 * s2 * h
        M = 0.5 * s1 * z * (h + z / 3) + s1 * h * h / 2 + 0.5 * s2 * h * h / 3
    else:
        V = 0.5 * ka * p["g1"] * H ** 2 * math.cos(a)
        M = V * H / 3
    Vq = ka * p["q"] * H * math.cos(a)
    rep.value("Stem shear at base slab", V + Vq, "force_m", "Unfactored, static")
    rep.value("Stem moment at base slab", M + Vq * H / 2, "moment_m", "Unfactored, static")
    rep.value("Sliding FS without / with full passive", f"{st['FSs_no']:.2f} / {st['FSs_full']:.2f}", "text")

    for lab, key, kind in (
        ("Stem height", "H", "length"), ("Stem top thickness", "t_top", "length"), ("Stem bottom thickness", "t_bot", "length"),
        ("Base thickness", "t_base", "length"), ("Toe length", "toe", "length"), ("Heel length", "heel", "length"),
        ("Embedment depth", "D", "length"), ("Backfill slope", "alpha", "angle"), ("Surcharge", "q", "stress"),
        ("Concrete unit weight", "gc", "gamma"), ("Backfill unit weight", "g1", "gamma"), ("Backfill friction angle", "phi1", "angle"),
        ("Foundation unit weight", "g2", "gamma"), ("Foundation friction angle", "phi2", "angle"), ("Foundation cohesion", "c2", "stress"),
        ("k1 (base friction)", "k1", "coef"), ("k2 (base adhesion)", "k2", "coef"), ("Passive fraction used", "passive", "factor"),
        ("kh", "kh", "coef"), ("kv", "kv", "coef"),
    ):
        rep.input(lab, p[key], kind)
    if p["water"]:
        rep.input("Water depth from top of wall", p["zw"], "length")
        rep.input("Backfill saturated unit weight", p["gs1"], "gamma")
    rep.input("Earth pressure method", p["method"], "text")
    rep.input("Wall friction δ/φ' (Coulomb, Caquot-Kerisel)", p["delta"], "factor")
    if p["soil"]:
        rep.input("Backfill soil class (IBC Table 1610.1)", p["soil"], "text")

    rep.table("Vertical loads and resisting moment about the toe",
              [("Part", "text"), ("Weight", "force_m"), ("Arm", "length"), ("Moment", "moment_m")],
              [[w[0], w[1], w[2], w[1] * w[2]] for w in weights]
              + ([["Vertical part of earth pressure", st["Pv"], p["B"], st["Pv"] * p["B"]]] if st["Pv"] > 0 else [])
              + [["Total", st["W"] + st["Pv"], "", st["MR"]]])

    def lateral_table(title, lat, up, total):
        rows = [[f[0], f[1], f[3], f[1] * f[3]] for f in lat]
        if up[0] > 0:
            rows.append(["Water uplift under the base (vertical)", up[0], up[1], up[0] * up[1]])
        rep.table(title, [("Load", "text"), ("Force", "force_m"), ("Arm", "length"), ("Moment", "moment_m")],
                  rows + [["Total overturning", "", "", total]])

    lateral_table("Horizontal loads and overturning moment", lateral, uplift, st["Mo"])
    if se:
        lateral_table("Seismic case: loads and overturning moment", se["lateral"], uplift, se["Mo"])
    rep.table("Bearing capacity", [("Item", "text"), ("Value", "coef")],
              [["Nc", st["b_Nc"]], ["Nq", st["b_Nq"]], ["Nγ", st["b_Ng"]], ["Fcd", st["b_Fcd"]], ["Fqd", st["b_Fqd"]],
               ["Fci = Fqi", st["b_Fci"]], ["Fγi", st["b_Fgi"]], ["Load inclination ψ (°)", st["b_psi"]]],
              note=f"Effective width B' = {gc.show_text(st['b_Bp'], 'length', p['units'])}")

    if abs(st["e"]) > p["B"] / 6:
        rep.warnings.append("The resultant is outside the middle third, so part of the base has no contact pressure.")
    if p["passive"] > 0:
        rep.warnings.append("Passive resistance is counted. Use it only if the soil in front of the toe cannot be removed or eroded.")
    rep.notes += [
        "Results are per unit length of wall. Loads are unfactored (service).",
        "Not checked here: settlement and reinforcement design.",
        "The soil on top of the toe is ignored (safe side).",
    ]
    if not p["water"]:
        rep.notes.append("The backfill is assumed to be drained: no water pressure behind the wall.")
    else:
        rep.notes.append("Water uplift is assumed to fall linearly from the heel to zero at the toe.")
    if p["q"] > 0:
        rep.notes.append("The surcharge pushes on the wall but is not counted as a stabilising weight. Cases with and without it were checked, and the earthquake case includes it.")
    rep.refs += ["ibc-retaining-wall", "ibc-lateral-load", "earth-pressure-methods", "rankine", "coulomb", "caquot-kerisel", "at-rest", "wall-stability", "wall-bearing"]
    if p["q"] > 0:
        rep.refs.append("surcharge")
    if se:
        rep.refs.append("seismic-mo")
    rep.figure("Wall section, loads and base pressure", _draw(p, ka, lateral, st),
               "Orange: active side. Green: base pressure. Blue: water.")
    _compare(rep, p, others, lim)
    _overall(rep, p)
    return rep


def _overall(rep: Report, p) -> None:
    """Slip surfaces below the base.  The front face of the stem is x = 0."""
    if p["rock"]:
        rep.check("Overall stability, FS", None, None, detail="Base on rock: joints in the rock decide, not a slip surface in soil")
        return
    whole, H = p["H"] + p["t_base"], p["H"] + p["t_base"] - p["D"]
    if H <= 0.05 * whole:
        rep.check("Overall stability, FS", None, None, detail="The soil in front is as high as the wall")
        return
    deep = min(p["firm"] or 1.5 * whole, 1.5 * whole)
    clay = p["phi2"] == 0
    wet = p["water"]
    split = p["zw"] if wet and p["zw"] > 0 else 0.0
    layers = [ss.Layer("Backfill", True, 0.0, split, p["g1"], p["phi1"], 0.0, 0.0)] if split else []
    layers.append(ss.Layer("Backfill, wet" if wet else "Backfill", True, split, whole, p["gs1"] if wet else p["g1"], p["phi1"], 0.0, 0.0))
    layers.append(ss.Layer("Foundation", not clay, whole, whole + deep, p["g2"], p["phi2"], 0.0 if clay else p["c2"], p["c2"] if clay else 0.0))
    # behind the wall at the entered depth; in front at the base, as for the uplift
    water = (p["zw"], max(p["zw"], whole)) if p["zw"] is not None else None
    s = overall.wall_section(H, p["D"], layers, whole + deep, p["toe"], p["t_bot"] + p["heel"], p["alpha"], water, p["q"])
    overall.add(rep, s, dict(D=p["D"], front=p["toe"], heel=p["t_bot"] + p["heel"]), p["overall"], p["kh"])
    rep.notes.append(f"Overall stability: the foundation soil goes down to {gc.show_text(deep, 'length', p['units'])} below the base"
                     + ("." if p["firm"] and p["firm"] <= deep + 1e-9 else ", 1.5 times the wall height. Enter the depth of firm ground if it is shallower. Weak layers farther down need the Slope Stability page."))
    if p["zw"] is None:
        rep.notes.append("Overall stability: no groundwater was entered. Enter its depth below the top of the wall, also when it is below the base.")


def _draw(p, ka, lateral, st):
    us = p["units"]
    f = lambda v, k: gc.show_text(v, k, us)
    L = lambda v: gc.from_si(v, "length", us)
    H, tb, B = p["H"], p["t_base"], p["B"]
    top = H + tb
    xh = p["toe"] + p["t_bot"]
    tan_a = math.tan(math.radians(p["alpha"]))
    fig, ax = gc.new_figure(9.6, 6.6)
    right = B + 1.0 * p["Hp"] * 0.62
    left = -0.45 * B - 0.4
    ax.fill_between([L(xh), L(right)], [0, 0], [L(top), L(top + (right - xh) * tan_a)], color=gc.C_SAND, lw=0)
    ax.fill_between([L(left), L(0)], [0, 0], [L(p["D"])] * 2, color=gc.C_CLAY, lw=0)
    ax.fill_between([L(left), L(right)], [L(-0.52 * p["Hp"])] * 2, [0, 0], color=gc.C_CLAY, lw=0)
    if p["toe"] > 0 and p["D"] > tb:
        ax.fill_between([0, L(p["toe"])], [L(tb)] * 2, [L(p["D"])] * 2, color=gc.C_CLAY, lw=0)
    stem = [(p["toe"], tb), (xh, tb), (xh, top), (xh - p["t_top"], top)]
    ax.fill([L(x) for x, _ in stem], [L(y) for _, y in stem], color=gc.C_CONCRETE, ec=gc.INK, lw=1.2)
    ax.fill([0, L(B), L(B), 0], [0, 0, L(tb), L(tb)], color=gc.C_CONCRETE, ec=gc.INK, lw=1.2)
    ax.plot([L(xh), L(right)], [L(top), L(top + (right - xh) * tan_a)], color=gc.INK, lw=1.4)
    ax.plot([L(left), L(p["toe"]) if p["D"] > tb else 0], [L(p["D"])] * 2, color=gc.INK, lw=1.4)
    ax.plot([L(B)] * 2, [0, L(p["Hp"])], color=gc.MUTED, lw=1, ls=(0, (4, 3)))

    # Active pressure (soil + surcharge) and water on the heel plane
    hp = p["Hp"]
    ys = [hp, hp - p["zw"], 0.0] if p["water"] else [hp, 0.0]

    def soil(y):
        z = hp - y
        if p["water"] and z > p["zw"]:
            return ka * (p["g1"] * p["zw"] + (p["gs1"] - GAMMA_W) * (z - p["zw"]) + p["q"])
        return ka * (p["g1"] * z + p["q"])

    peak = max(soil(0) + (GAMMA_W * (hp - p["zw"]) if p["water"] else 0), 1e-6)
    sc = 0.42 * hp / peak
    xs = [B + soil(y) * sc for y in ys]
    ax.fill_betweenx([L(y) for y in ys], L(B), [L(x) for x in xs], color=gc.C_ACTIVE, alpha=0.38, lw=0)
    ax.plot([L(x) for x in xs], [L(y) for y in ys], color=gc.C_ACTIVE, lw=2)
    ax.text(L(xs[-1]), L(0.05 * hp), " " + f(soil(0), "stress"), color=gc.INK, fontsize=9, va="bottom", bbox=gc.label_box())
    if p["water"]:
        w = [B + (soil(y) + max(0.0, GAMMA_W * (hp - y - p["zw"]))) * sc for y in ys]
        ax.fill_betweenx([L(y) for y in ys], [L(x) for x in xs], [L(x) for x in w], color=gc.C_WATER, alpha=0.35, lw=0)
        ax.plot([L(B), L(right)], [L(hp - p["zw"])] * 2, color=gc.C_WATER, lw=1.6, ls=(0, (6, 3)))
        ax.text(L(right), L(hp - p["zw"]), "water  ", color=gc.INK, fontsize=9, ha="right", va="bottom")
    if p["q"] > 0:
        for i in range(8):
            x = xh + 0.05 * hp + (right - xh - 0.1 * hp) * i / 7
            y = top + (x - xh) * tan_a
            ax.annotate("", (L(x), L(y)), (L(x), L(y + 0.09 * hp)), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1))
        ax.text(L((xh + right) / 2), L(top + ((right - xh) / 2) * tan_a + 0.11 * hp), f"q = {f(p['q'], 'stress')}", fontsize=9.5, ha="center", va="bottom")
    ybar = sum(l[1] * l[3] for l in lateral) / max(st["Ph"], 1e-9)
    ax.annotate("", (L(B), L(ybar)), (L(B + 0.52 * hp), L(ybar)), arrowprops=dict(arrowstyle="-|>", color=gc.C_ACTIVE, lw=2.4))
    ax.text(L(B + 0.5 * hp), L(ybar + 0.02 * hp), f"Ph = {f(st['Ph'], 'force_m')}", fontsize=10, fontweight="bold", ha="right", va="bottom", bbox=gc.label_box())

    # Base pressure
    if math.isfinite(st["qtoe"]):
        sb = 0.24 * hp / max(st["qtoe"], st["qheel"], 1e-6)
        if st["contact"] >= B - 1e-9:
            bx, bq = [0, B], [st["qtoe"], st["qheel"]]
        elif st["qtoe"] > 0:
            bx, bq = [0, st["contact"]], [st["qtoe"], 0]
        else:
            bx, bq = [B - st["contact"], B], [0, st["qheel"]]
        ax.fill_between([L(x) for x in bx], [0, 0], [L(-v * sb) for v in bq], color=gc.C_PASSIVE, alpha=0.45, lw=0)
        ax.plot([L(x) for x in bx], [L(-v * sb) for v in bq], color=gc.C_PASSIVE, lw=2)
        ax.text(L(0), L(-0.27 * hp), f"toe {f(st['qtoe'], 'stress')}", fontsize=9, ha="center", va="top", bbox=gc.label_box())
        ax.text(L(B), L(-0.27 * hp), f"heel {f(st['qheel'], 'stress')}", fontsize=9, ha="center", va="top", bbox=gc.label_box())
        xr = B / 2 - st["e"]
        ax.annotate("", (L(xr), 0), (L(xr), L(-0.2 * hp)), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1.8))
        ax.text(L(xr), L(-0.33 * hp), f"R, e = {f(st['e'], 'length')}", fontsize=9, ha="center", va="top", bbox=gc.label_box())

    # Dimensions
    def dim(x0, y0, x1, y1, text, **kw):
        ax.annotate("", (L(x0), L(y0)), (L(x1), L(y1)), arrowprops=dict(arrowstyle="<|-|>", color=gc.MUTED, lw=1))
        ax.text(L((x0 + x1) / 2), L((y0 + y1) / 2), text, fontsize=9, color=gc.INK, ha="center", va="center", bbox=gc.label_box(), **kw)

    dim(left * 0.5, tb, left * 0.5, top, f"{f(H, 'length')}", rotation=90)
    ax.text(L(B / 2), L(tb / 2), f"B = {f(B, 'length')}", fontsize=9.5, ha="center", va="center")
    ax.text(L(left * 0.97), L(-0.05 * hp), f"D = {f(p['D'], 'length')}", fontsize=9, va="center")
    ax.text(L((xh + B) / 2), L(tb + H * 0.72), f"γ = {f(p['g1'], 'gamma')}\nφ = {f(p['phi1'], 'angle')}", fontsize=9, ha="center", bbox=gc.label_box())
    ax.text(L(right), L(-0.5 * hp), f"foundation: γ = {f(p['g2'], 'gamma')}, φ = {f(p['phi2'], 'angle')}, c = {f(p['c2'], 'stress')} ", fontsize=9, ha="right", va="bottom", bbox=gc.label_box())
    ax.set_aspect("equal")
    ax.set_xlim(L(left), L(right))
    ax.set_ylim(L(-0.52 * hp), L(max(hp, top + (right - xh) * tan_a) + (0.22 if p["q"] else 0.05) * hp))
    ax.set_xlabel(f"Distance from toe ({gc.unit_label('length', us)})")
    ax.set_ylabel(f"Height above base ({gc.unit_label('length', us)})")
    ax.set_title(f"FS: overturning {st['FSo']:.2f}   sliding {st['FSs']:.2f}   bearing {st['FSb']:.2f}", fontsize=11, loc="left", fontweight="bold")
    return fig
