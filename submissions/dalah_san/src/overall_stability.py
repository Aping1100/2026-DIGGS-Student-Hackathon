"""
Overall (global) stability of a wall: the wall and the soil behind it slide together on a surface below the wall.

Used by the cantilever retaining wall, the cantilever excavation, the supported wall and the anchor / strut design.
The ground comes from the entries of each tool; the search and the five methods come from slope_stability.py.
SI units; x = 0 is the front face of the wall, y = 0 the ground in front of it.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Sequence, Tuple

import numpy as np

import geo_common as gc
import slope_stability as ss
from geo_common import InputError, Reader, Report

REQUIRED = {"permanent": 1.5, "temporary": 1.3}


def read_use(r: Reader, default: str, skip: bool = False) -> Optional[float]:
    """Required FS from the choice of the user, or None when the check is switched off."""
    return REQUIRED.get(r.choice("overall", "Overall stability", [*REQUIRED] + (["skip"] if skip else []), default))


def wall_section(H: float, D: float, layers: Sequence[ss.Layer], floor: float, front: float = 0.0, heel: float = 0.0, slope: float = 0.0,
                 water: Optional[Tuple[float, float]] = None, q: float = 0.0, strips: Sequence[Tuple[float, float, float]] = (),
                 anchors: Sequence[Dict[str, float]] = (), kh: float = 0.0) -> ss.Section:
    """
    H: height above the ground in front, D: depth of the wall bottom below it.  Layers and floor are depths below the crest.
    water: depth below the crest behind the wall and in front of it.
    """
    far = 4 * H + 2 * floor
    gx, gy = np.array([-far, 0.0, ss.STEP, far]), np.array([0.0, 0.0, H, H + far * math.tan(math.radians(slope))])
    s = ss.Section("wall", gx, gy, H, ss.STEP, list(layers), H - floor, [(-front - 1e-4, -D), (heel + 2e-4, -D)],
                   q=q, q_from=0.0, q_to=1e9, strips=list(strips), kh=kh, anchors=list(anchors), min_depth=0.1 * H)
    if water:
        behind, ahead = H - water[0], H - water[1]
        s.wx, s.wy, s.pool_to = np.array([-1e6, 0.0, ss.STEP, 1e6]), np.array([ahead, ahead, behind, behind]), 0.0
    return s


def soil_layers(g, depth: float) -> List[ss.Layer]:
    """Layers of an excavation tool.  Su given as a ratio grows with depth, so those layers are cut into thinner ones."""
    out = []
    for i, ly in enumerate(g.layers):
        bot = max(ly.bot, depth) if i == len(g.layers) - 1 else ly.bot
        if ly.drained or not ly.su_ratio:
            out.append(ss.Layer(ly.code, ly.drained, ly.top, bot, ly.gamma, ly.phi, ly.c, ly.su))
            continue
        cuts = np.linspace(ly.top, bot, max(2, min(12, math.ceil((bot - ly.top) / 1.5) + 1)))
        mid = 0.5 * (cuts[1:] + cuts[:-1])
        su = ly.su * np.maximum(g.sigma_v(mid) - gc.GAMMA_W * np.maximum(mid - g.dw_ret, 0), 1.0)
        out += [ss.Layer(ly.code if j == 0 else "", False, float(a), float(b), ly.gamma, 0.0, 0.0, float(v)) for j, (a, b, v) in enumerate(zip(cuts[:-1], cuts[1:], su))]
    return out


def excavation_check(rep: Report, g, L: float, need: Optional[float], B: Optional[float] = None, anchors: Sequence[Dict[str, float]] = (), struts: bool = False, water: bool = True) -> None:
    """Overall stability of an embedded wall: the slip surface passes below the wall tip."""
    if need is None:
        rep.check("Overall stability, FS", None, None, detail="Switched off by the user")
        return
    H, last = g.De, g.layers[-1].bot
    floor = last if last >= L + 0.25 * H else L + 0.5 * H
    s = wall_section(H, L - H, soil_layers(g, floor), floor, water=(g.dw_ret, g.dw_exc) if water else None, q=g.q,
                     strips=[(x["q"], x["a"], x["b"]) for x in g.strips], anchors=anchors)
    crit = add(rep, s, dict(D=L - H, front=0.0, heel=0.0), need)
    if floor > last + 1e-6:
        rep.notes.append("Overall stability: the last soil layer was extended below the wall tip.")
    if g.water_mode == "layered":
        rep.notes.append("Overall stability uses the general water levels, not the levels of each layer.")
    if any(ly.su_ratio and not ly.drained for ly in g.layers):
        rep.notes.append("Overall stability: Su from the ratio uses the effective stress before the excavation.")
    if g.strips and any(x["z"] > 0 for x in g.strips):
        rep.notes.append("Overall stability: buried strip loads are placed at the ground surface.")
    if struts:
        rep.notes.append("Overall stability: supports are not counted, because their type is not known here or they are struts. Anchors that reach behind the slip surface raise FS (Anchors and Struts tab). "
                         "For struts between two walls of a narrow cut, basal heave usually governs.")
    if crit is not None and B and -float(crit.x[0, 0]) > B:
        rep.notes.append("Overall stability: the slip surface ends beyond the opposite wall, so the real FS is higher than shown.")


def add(rep: Report, s: ss.Section, info: Dict[str, Any], need: float, kh: float = 0.0) -> Optional[ss.Slices]:
    """Search, five methods, checks, table, figures and sources."""
    info = dict(info, polyline=True)
    label = "Overall stability"
    try:
        case = ss._solve_case(s, None, info)
        F, by = ss._decide(case, "auto")
    except InputError:
        rep.check(f"{label}, FS", None, None, detail="No slip surface below the wall was found")
        rep.warnings.append("Overall stability: no slip surface below the wall could be solved. Check it on the Slope Stability page with your own section.")
        return None
    name = lambda m: "Spencer, polyline surface" if m == "line" else ss.METHODS[m][0]
    rep.check(f"{label}, FS", F, need, detail=f"{name(by)}; slip surface below the wall")
    eq = None
    if kh:
        try:
            eq = ss._solve_case(ss._with_kh(s, kh), None, info)
            Fe, bye = ss._decide(eq, "auto")
            rep.check(f"Seismic overall stability, FS", Fe, 1.1, detail=f"kh = {kh:g}; {name(bye)}")
            rep.raw["overall_fs_seismic"] = Fe
        except InputError:
            eq = None
            rep.check("Seismic overall stability, FS", 0.0, 1.1, detail=f"kh = {kh:g}; no slip surface could be solved")
            rep.warnings.append("Overall stability with the earthquake load could not be solved: the ground may be unstable by itself at this kh.")
    crit = case["line"] if by == "line" else case["own"][by]
    if s.anchors:
        rep.value("Anchor load that counts for overall stability", float(crit.anchor[0]), "force_m", f"Of {gc.show_text(sum(a['T'] for a in s.anchors), 'force_m', rep.units)} installed")
    ss.method_table(rep, case, eq, "Overall stability: FS by method")
    ss.finish(crit)
    before = len(rep.warnings), len(rep.notes)
    ss._judge(rep, s, info, case, crit, by, need)
    for items, n in zip((rep.warnings, rep.notes), before):
        items[n:] = [f"{label}: {t[0].lower()}{t[1:]}" if t.startswith(("The ", "A ", "There ")) else f"{label}: {t}" for t in items[n:]]
    ss._draw_section(rep, s, info, case, crit, by, F, "Overall stability: critical slip surface")
    ss._draw_methods(rep, case, eq, need, 1.1 if eq else None, "Overall stability: factor of safety by method")
    rep.rule(label, f"FS ≥ {need:g} ({'permanent or critical' if need >= 1.5 else 'temporary, not critical'})", "UFC 3-220-20 (2025) §4-5.1.5; FHWA GEC-4 §5.8.3", False)
    if kh:
        rep.rule(f"{label} in an earthquake", "FS ≥ 1.1 with kh, usually half of the peak ground acceleration", "FHWA GEC-4 §5.10.3.1", False)
    rep.notes.append("Overall stability: the wall and the soil behind it slide as one body on a surface below the wall. The wall is given the weight of the soil. FS divides the soil strength, loads are not factored.")
    rep.refs += [x for x in ("slope-methods", "slope-search", "slope-required-fs") if x not in rep.refs]
    rep.raw.update(overall_fs=F, overall_by=by, overall=case)
    return crit
