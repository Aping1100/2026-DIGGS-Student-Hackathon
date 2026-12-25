"""
Soil nail wall after FHWA GEC-7 (FHWA-NHI-14-007, 2015).

* Overall stability with the nail forces on the slip surface: planar wedge, two-part wedge, Bishop, Spencer and
  Morgenstern-Price, side by side; every construction stage; sliding of the nailed block; basal heave.
* The force a nail can give at the slip surface is the smallest of: pullout behind it, bar strength, and
  facing strength plus pullout in front of it.  Each is divided by its own safety factor first.
* Bar, facing in bending, punching shear and headed studs.
* Movement of the wall; earthquake load with yield coefficient and permanent movement.

Slices and the slip circle search come from slope_stability.py.  SI units: m, kN, kPa.
"""

from __future__ import annotations

import math
from dataclasses import replace
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
import slope_stability as ss
from geo_common import InputError, Reader, Report
from mse_wall import height_factor, newmark

FT, INCH, KIP, PSI, FT2, IN2 = 0.3048, 0.0254, 4.4482216, 6.8947573, 0.09290304, 6.4516e-4
SOURCE = "FHWA-NHI-14-007 (GEC-7)"

METHODS = {"wedge": ("Planar wedge", "#9aa3ad"), "two": ("Two-part wedge", "#f47230"), "bishop": ("Bishop simplified", "#257de0"),
           "spencer": ("Spencer", "#00b894"), "mp": ("Morgenstern-Price", "#9c36b5")}
BARS = {"6": 0.44, "7": 0.60, "8": 0.79, "9": 1.00, "10": 1.27, "11": 1.56, "14": 2.25}  # in2, ASTM A615
STEEL = {"60": 60, "75": 75, "95": 95, "150": 120}  # yield stress, ksi; Grade 150 bars yield at 80% of their strength
# Safety factors: pullout, bar, facing bending, punching, studs A307, studs A325 (GEC-7 Table 5.1)
FS = {False: dict(pullout=2.0, bar=1.8, strong=2.0, bending=1.5, punching=1.5, A307=2.0, A325=1.7),
      True: dict(pullout=1.5, bar=1.35, strong=1.5, bending=1.1, punching=1.1, A307=1.5, A325=1.3)}
PHI = {False: dict(pullout=0.65, bar=0.75, strong=0.65, bending=0.90, punching=0.90, A307=0.70, A325=0.80),
       True: dict(pullout=0.65, bar=0.75, strong=0.65, bending=0.90, punching=0.90, A307=0.65, A325=0.75)}
LOAD = {False: 1.35, True: 1.0}
MOVE = {"stiff": (1 / 1000, 0.8, "Weathered rock and stiff soil"), "sand": (1 / 500, 1.25, "Sandy soil"), "fine": (1 / 333, 1.5, "Fine-grained soil")}


def reductions(basis: str, quake: bool) -> Dict[str, float]:
    """Strength divided by this number may be used against the unfactored load."""
    lrfd = {k: LOAD[quake] / v for k, v in PHI[quake].items()}
    if basis == "both":
        return {k: max(v, lrfd[k]) for k, v in FS[quake].items()}
    return dict(FS[quake]) if basis == "asd" else lrfd


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def _read(data: Dict[str, Any]) -> Dict[str, Any]:
    r = Reader(data)
    us = r.units
    f = lambda v, k="length": gc.show_text(v, k, us)
    p: Dict[str, Any] = {"units": us}
    p["H"] = H = r.num("height", "Wall height H", "length", positive=True, hi=40)
    p["alpha"] = r.num("batter", "Face batter from the vertical", "angle", 0, lo=0, hi=30)
    p["beta"] = r.num("back_slope", "Slope above the wall", "angle", 0, lo=0, hi=40)
    rise = r.opt("slope_rise", "Height of the slope above the wall", "length", positive=True) if p["beta"] else None
    p["rise"] = 0.0 if not p["beta"] else math.inf if rise is None else rise
    p["q"] = r.num("surcharge_q", "Surcharge q", "stress", 0, lo=0, hi=500)
    p["q_from"] = r.num("surcharge_from", "Distance to the surcharge", "length", 0, lo=0)
    p["q_width"] = r.opt("surcharge_width", "Surcharge width", "length", positive=True)
    p["layers"] = layers = ss._layers(r)
    rows = [x for x in data["layers"] if isinstance(x, dict)]
    p["bond"] = np.array([Reader(x, us).num("bond", f"Layer {i} bond strength", "stress", positive=True, hi=3000) for i, x in enumerate(rows, 1)])
    if layers[-1].bot < 1.1 * H:
        raise InputError(f"The soil layers must reach below the wall: at least {f(1.1 * H)} below the top.")
    p["dw"] = r.opt("water_depth", "Water depth behind the wall", "length", lo=0)

    # -- nails
    if r.choice("nail_mode", "Nail rows", ["even", "list"], "even") == "even":
        z1, sv = r.num("first_depth", "Depth of the first row", "length", positive=True), r.num("vertical_spacing", "Vertical spacing", "length", lo=0.3, hi=4)
        z = [z1 + i * sv for i in range(60) if z1 + i * sv < H - 0.15]
    else:
        z = ss._list(r, "depths", "Row depth", "length", positive=True)
    if not z or any(b <= a for a, b in zip(z[:-1], z[1:])) or z[-1] >= H:
        raise InputError("Enter the nail rows from the top down, all above the bottom of the wall.")
    if len(z) > 25:
        raise InputError("At most 25 rows of nails are supported.")
    p["z"], n = np.array(z), len(z)
    mid = [0.0, *[(a + b) / 2 for a, b in zip(z[:-1], z[1:])], H]
    p["Sv"] = np.diff(mid)
    p["Svn"] = float(np.diff(z).max()) if n > 1 else H - z[0]  # spacing used for the facing
    L = ss._list(r, "lengths", "Nail length", "length", positive=True)
    if len(L) not in (1, n):
        raise InputError(f"Nail length: enter one value, or one for each of the {n} rows.")
    p["L"] = np.array(L * n if len(L) == 1 else L)
    p["Sh"] = r.num("horizontal_spacing", "Horizontal spacing", "length", positive=True, hi=4)
    p["inc"] = r.num("inclination", "Nail inclination", "angle", 15, lo=0, hi=35)
    p["dia"] = r.num("hole", "Drill hole diameter", "settlement", 152.4, positive=True) / 1000
    p["grade"] = r.choice("grade", "Bar grade", list(STEEL), "75")
    p["size"] = r.choice("bar", "Bar size", [*BARS, "other"], "8")
    p["As"] = (r.num("bar_area", "Bar area", "steel_area", positive=True) * 1e-4) if p["size"] == "other" else BARS[p["size"]] * IN2
    p["Rt"] = p["As"] * STEEL[p["grade"]] * 1000 * PSI
    p["over"] = r.num("overcut", "Cut below a row before its nails are placed", "length", 0.6, lo=0, hi=2)

    # -- facing
    p["fc"] = r.num("fc", "Concrete strength f'c", "steel", 27.6, lo=15, hi=70) * 1000
    p["fym"] = r.num("fy_mesh", "Yield stress of mesh and facing bars", "steel", 414, positive=True) * 1000
    p["hi"] = r.num("initial_thickness", "Initial facing thickness", "settlement", 101.6, lo=70, hi=400) / 1000
    p["mesh"] = r.num("mesh_area", "Mesh area, each way", "steel_area_run", 1.23, positive=True) * 1e-4
    p["head"] = r.num("head_bars", "Added bars at each nail head, area each way", "steel_area", 4.0, lo=0) * 1e-4
    p["plate"] = r.num("plate_width", "Bearing plate width", "settlement", 228.6, positive=True) / 1000
    p["tp"] = r.num("plate_thickness", "Bearing plate thickness", "settlement", 25.4, positive=True) / 1000
    p["final"] = r.choice("final_facing", "Final facing", ["yes", "no"], "yes") == "yes"
    if p["final"]:
        p["hf"] = r.num("final_thickness", "Final facing thickness", "settlement", 203.2, lo=100, hi=600) / 1000
        p["bars"] = r.num("final_area", "Final facing bars, each way", "steel_area_run", 4.23, positive=True) * 1e-4
        p["stud"] = r.choice("stud_steel", "Stud steel", ["A307", "A325"], "A307")
        p["ns"] = r.num("studs", "Studs at each nail", "count", 4, lo=2, hi=12)
        p["ds"] = r.num("stud_diameter", "Stud diameter", "settlement", 12.7, positive=True) / 1000
        p["ls"] = r.num("stud_length", "Stud length", "settlement", 104.8, positive=True) / 1000
        p["ss"] = r.num("stud_spacing", "Stud spacing", "settlement", 152.4, positive=True) / 1000
        p["dh"] = r.num("stud_head", "Stud head diameter", "settlement", 25.4, positive=True) / 1000
        p["th"] = r.num("stud_head_thickness", "Stud head thickness", "settlement", 7.9, positive=True) / 1000
        p["fys"] = {"A307": 60, "A325": 81}[p["stud"]] * 1000 * PSI
        if p["dh"] <= p["ds"]:
            raise InputError("The stud head must be wider than the stud.")

    p["basis"] = r.choice("basis", "Safety format", ["both", "asd", "lrfd"], "both")
    p["critical"] = r.choice("critical", "Critical structure", ["yes", "no"], "yes") == "yes"
    p["use"] = r.choice("method", "Method for the overall check", ["lowest", *METHODS], "lowest")
    p["temporary"] = r.choice("use", "Use", ["permanent", "temporary"], "permanent") == "temporary"
    p["move"] = r.choice("ground", "Ground for the movement estimate", list(MOVE), "sand")
    # -- earthquake
    p["As0"] = r.num("pga", "Peak ground acceleration with site effect", "coef", 0, lo=0, hi=1.2)
    p["S1"] = r.num("sd1", "One-second acceleration with site effect", "coef", p["As0"], lo=0, hi=3)
    p["r"] = 0.5 if r.choice("seismic_movement", "Movement in an earthquake", ["none", "some"], "some") == "some" else 1.0
    p["rock"] = r.choice("site", "Site class", ["soil", "rock"], "soil") == "rock"
    p["dmax"] = r.num("allowed_movement", "Allowed movement", "settlement", 50.8, positive=True)
    p["face"] = facing(p)
    return p


# ---------------------------------------------------------------------------
# Facing and nail strength
# ---------------------------------------------------------------------------
def _bending(p, h: float, mid_a: float, head_a: Tuple[float, float], cf: float) -> Tuple[float, float]:
    """Nail head load that bends the facing, for vertical and horizontal strips (GEC-7 Eq. 6.13 to 6.17)."""
    def m(a):  # moment resistance per width, steel at mid-depth
        return a * p["fym"] * (h / 2 - a * p["fym"] / (1.7 * p["fc"]))
    sh, sv = p["Sh"], p["Svn"]
    return cf * 8 * (m(mid_a) + m(head_a[0])) * sh / sv, cf * 8 * (m(mid_a) + m(head_a[1])) * sv / sh


def _cone(p, d: float, h: float) -> float:
    """Punching strength of the cone below the plate or the stud heads: 0.58 sqrt(f'c) pi D h in kip, ft and psi."""
    return 0.58 * math.sqrt(p["fc"] / PSI) * math.pi * (d / FT) * (h / FT) * KIP


def facing(p) -> Dict[str, Dict[str, float]]:
    head = (p["mesh"] + p["head"] / p["Sh"], p["mesh"] + p["head"] / p["Svn"])
    cf = float(np.interp(p["hi"] / INCH, [4, 6, 8], [2.0, 1.5, 1.0]))
    v, h = _bending(p, p["hi"], p["mesh"], head, cf)
    out = {"initial": dict(bending=min(v, h), vertical=v, horizontal=h, punching=_cone(p, p["plate"] + p["hi"], p["hi"]), cf=cf, cone=p["plate"] + p["hi"], hc=p["hi"])}
    if p["final"]:
        v, h = _bending(p, p["hf"], p["bars"], (p["bars"],) * 2, 1.0)
        hc = p["ls"] + p["tp"] - p["th"]
        d = min(p["ss"] + hc, 2 * hc)
        out["final"] = dict(bending=min(v, h), vertical=v, horizontal=h, punching=_cone(p, d, hc), cf=1.0, cone=d, hc=hc,
                            studs=p["ns"] * math.pi / 4 * p["ds"] ** 2 * p["fys"])
    return out


def head_allowable(p, red: Dict[str, float], which: str) -> float:
    f = p["face"][which]
    out = [f["bending"] / red["bending"], f["punching"] / red["punching"]]
    if "studs" in f:
        out.append(f["studs"] / red[p["stud"]])
    return min(out)


def bond_line(p, i: int) -> Tuple[np.ndarray, np.ndarray]:
    """Pullout resistance summed from the head of nail i, at points along it, kN per nail."""
    s = np.linspace(0, p["L"][i], 121)
    depth = p["z"][i] + 0.5 * (s[1:] + s[:-1]) * math.sin(math.radians(p["inc"]))
    k = np.minimum(np.searchsorted([ly.bot for ly in p["layers"]], depth), len(p["layers"]) - 1)
    return s, np.concatenate([[0.0], np.cumsum(math.pi * p["dia"] * p["bond"][k] * np.diff(s))])


def nail_curve(p, i: int, red: Dict[str, float], which: str) -> Dict[str, np.ndarray]:
    """Largest force nail i can give where the slip surface crosses it, and what limits it."""
    s, r = bond_line(p, i)
    behind = (r[-1] - r) / red["pullout"]
    bar = np.full_like(s, p["Rt"] / red["strong" if p["grade"] in ("95", "150") else "bar"])
    front = head_allowable(p, red, which) + r / red["pullout"]
    return dict(s=s, behind=behind, bar=bar, front=front, T=np.minimum(np.minimum(behind, bar), front), bond=r)


# ---------------------------------------------------------------------------
# Section and searches
# ---------------------------------------------------------------------------
def section(p, height: float, nails: int, red: Dict[str, float], which: str, kh: float = 0.0, load: bool = True) -> ss.Section:
    """The wall cut down to `height` below its top, with the first `nails` rows in place."""
    H = height
    layers = [replace(ly) for ly in p["layers"]]
    limit = layers[-1].bot
    run = max(H * math.tan(math.radians(p["alpha"])), ss.STEP)
    far = 4 * p["H"] + 2 * limit
    tan = math.tan(math.radians(p["beta"]))
    if tan and math.isfinite(p["rise"]):
        gx, gy = [-far, 0, run, run + p["rise"] / tan, run + p["rise"] / tan + far], [0, 0, H, H + p["rise"], H + p["rise"]]
    else:
        gx, gy = [-far, 0, run, run + far], [0, 0, H, H + far * tan]
    s = ss.Section("wall", np.array(gx, float), np.array(gy, float), H, run, layers, H - min(limit, 2.2 * p["H"] + 0.0) if limit > H else -0.3 * H, [], kh=kh, min_depth=0.1 * H)
    if p["dw"] is not None:
        y = H - p["dw"]
        s.wx, s.wy = np.array([-1e6, 0.0, ss.STEP, 1e6]), np.array([min(y, 0.0)] * 2 + [y, y])
    if load and p["q"]:
        s.q, s.q_from = p["q"], run + p["q_from"]
        s.q_to = s.q_from + p["q_width"] if p["q_width"] else 1e9
    t = math.tan(math.radians(p["alpha"]))
    for i in range(nails):
        c = nail_curve(p, i, red, which)
        y = H - p["z"][i]
        s.anchors.append(dict(x=y * t, y=y, inc=math.radians(p["inc"]), pull=lambda far, a=c["s"], b=c["T"] / p["Sh"]: np.interp(far, a, b, right=0.0)))
    return s


def _force(sl: ss.Slices) -> np.ndarray:
    """FS from the forces alone; the side forces are inclined at the mobilized friction angle (wedge methods)."""
    tan = (sl.t * sl.L).sum(axis=1) / sl.L.sum(axis=1)
    f = np.ones_like(sl.x)

    def held(F):  # the mass is held at this FS, so the real FS is higher
        return sl._march(F, tan / F, f)[3] > 0
    # the first root from above; lower ones belong to surfaces that turn too sharply for the force polygon
    grid = np.geomspace(20, 0.3, 13)
    lo, hi, done = np.full(len(sl.x), 0.2), np.full(len(sl.x), 20.0), np.zeros(len(sl.x), bool)
    for F in grid:
        up = held(np.full(len(sl.x), F)) & ~done
        lo = np.where(up, F, lo)
        done |= up
        hi = np.where(done, hi, F)
        if done.all():
            break
    for _ in range(8):
        F = np.sqrt(lo * hi)
        up = held(F)
        lo, hi = np.where(up, F, lo), np.where(up, hi, F)
    F = np.sqrt(lo * hi)
    N = sl._march(F, tan / F, f)[1]
    # every straight part must press on the soil below it; cohesion may leave tension in single slices near the top
    upper = sl.sin > sl.sin.max(axis=1, keepdims=True) - 1e-6
    push = ((N * upper).sum(axis=1) > 0) & ((N * ~upper).sum(axis=1) > -1e-6)
    return np.where(sl.ok & done & push & (F < 19), F, ss.BAD)


def _wedges(s: ss.Section, v: np.ndarray, n: int = 12) -> ss.Slices:
    """Surfaces from the toe: v = distance to the bend, base angle, distance from the bend to the top; bend 0 = one plane."""
    x1, a1, dx = v[:, 0], v[:, 1], v[:, 2]
    y1 = x1 * np.tan(a1)
    x2 = np.maximum(x1 + dx, s.crest + 0.02 * s.H)
    y2 = s.ground(x2)
    px, py = np.stack([np.zeros(len(v)), x1, x2], axis=1), np.stack([np.zeros(len(v)), y1, y2], axis=1)
    ok = (y1 >= s.floor) & (y1 < s.ground(x1) - 1e-3) & ((y2 - y1) * x1 > y1 * (x2 - x1) - 1e-9) & (y2 - y1 < 11 * (x2 - x1))
    return ss._lines(s, px, py, n, ok)


def wedge_search(s: ss.Section, two: bool) -> Tuple[float, np.ndarray]:
    H, R = s.H, np.radians
    if two:
        grid = np.meshgrid(H * np.linspace(0.08, 1.7, 11), R(np.linspace(-10, 48, 10)), H * np.linspace(0.05, 1.6, 9), indexing="ij")
        v, step = np.stack([g.ravel() for g in grid], axis=1), np.array([0.12 * H, R(5), 0.13 * H])
    else:  # one plane: the bend sits on the line
        w = s.crest + H * np.linspace(0.05, 2.2, 60)
        v, step = _plane(s, w), np.array([0.02 * H])
    F = _force(_wedges(s, v))
    if F.min() >= ss.BAD:
        return ss.BAD, v[0]
    if not two:
        i = int(np.argmin(F))
        w = np.linspace(w[max(i - 1, 0)], w[min(i + 1, len(w) - 1)], 41)
        v = _plane(s, w)
        F = _force(_wedges(s, v))
        return float(F.min()), v[int(np.argmin(F))]
    seeds = ss._pick(v, F, 4, 1.5 * step)
    offs = np.stack([g.ravel() for g in np.meshgrid(*[np.array([-1.0, 0.0, 1.0])] * 3, indexing="ij")], axis=1)
    best = np.full(len(seeds), ss.BAD)
    for _ in range(9):
        q = (seeds[:, None] + offs[None] * step).reshape(-1, 3)
        q[:, 0], q[:, 2] = np.maximum(q[:, 0], 0.03 * H), np.maximum(q[:, 2], 0.02 * H)
        F = _force(_wedges(s, q)).reshape(len(seeds), -1)
        i = np.argmin(F, axis=1)
        k = np.arange(len(seeds))
        better = F[k, i] < best
        best = np.minimum(best, F[k, i])
        seeds = np.where(better[:, None], q.reshape(len(seeds), -1, 3)[k, i], seeds)
        step = step * 0.65
    j = int(np.argmin(best))
    return float(best[j]), seeds[j]


def _plane(s: ss.Section, x2: np.ndarray) -> np.ndarray:
    a = np.arctan2(s.ground(x2), x2)
    x1 = 0.5 * x2
    return np.stack([x1, a - 1e-9, x2 - x1], axis=1)


def _final(s: ss.Section, v: np.ndarray) -> Tuple[float, ss.Slices]:
    """The wedge found by a search, with fine slices; at the limit of the tension check the slices of the search decide."""
    for n in (ss.N_FINAL, 30, 12):
        sl = _wedges(s, v[None], n)
        F = float(_force(sl)[0])
        if F < ss.BAD:
            break
    return F, sl


def solve(s: ss.Section) -> Dict[str, Dict[str, Any]]:
    """Lowest FS and its surface by every method."""
    found = ss.find(s, ("bishop", "spencer", "mp"), polyline=False)
    out = {}
    for m in ("bishop", "spencer", "mp"):
        sl = ss._circles(s, found["circles"][m][None], ss.N_FINAL)
        F = float(sl.solve(m)[0])
        if F < ss.BAD:
            out[m] = dict(F=F, sl=sl)
    for m, two in (("wedge", False), ("two", True)):
        F, v = wedge_search(s, two)
        if F < ss.BAD:
            out[m] = dict(zip(("F", "sl"), _final(s, v)))
    if "bishop" in out:  # on a steep shallow circle Bishop can be far off; Spencer then has no solution
        out["bishop"]["sure"] = float(out["bishop"]["sl"].solve("spencer")[0]) < ss.BAD
    return out


def quick(s: ss.Section) -> Tuple[float, ss.Slices, str]:
    """Lowest FS from circles (Spencer) and two-part wedges, for the stages and the earthquake."""
    F, sl, by = ss.BAD, None, ""
    p, B, step, box = ss.coarse(s)
    if (B < ss.BAD).any():
        near = ss._pick(p, B, 40, 0.4 * step)
        G = ss._circles(s, near, ss.N_SEARCH).rigorous()[0]
        if G.min() < ss.BAD:
            _, best = ss.refine(s, "spencer", near[np.argsort(G)[:2]], 0.6 * step, box, 7)
            sl = ss._circles(s, best[None], ss.N_FINAL)
            F, by = float(sl.solve("spencer")[0]), METHODS["spencer"][0]
    G, v = wedge_search(s, True)
    if G < F:
        (F, sl), by = _final(s, v), METHODS["two"][0]
    if sl is None or F >= ss.BAD:
        raise InputError("No slip surface was found. Check the geometry and the soil values.")
    return F, sl, by


def crossings(p, s: ss.Section, sl: ss.Slices) -> List[Optional[float]]:
    """Distance from the head of every nail to the slip surface."""
    out = []
    for a in s.anchors:
        x, y = sl.x[0], sl.y[0]
        over = a["y"] - (x - a["x"]) * math.tan(a["inc"]) - y
        k = np.nonzero((x[1:] > a["x"]) & (over[1:] <= 0) & (over[:-1] > 0))[0]
        if not len(k):
            out.append(None)
            continue
        j = int(k[0])
        f = over[j] / (over[j] - over[j + 1])
        out.append(max(0.0, float((x[j] + f * (x[j + 1] - x[j]) - a["x"]) / math.cos(a["inc"]))))
    return out


def stages(p, red) -> List[Dict[str, Any]]:
    """Each cut stands before its own row of nails is in; the initial facing carries the rows above."""
    out = []
    n = len(p["z"])
    for k in range(n + 1):
        d = min(p["z"][k] + p["over"], p["H"]) if k < n else p["H"]
        if k == n and out and out[-1]["depth"] > p["H"] - 1e-6:
            pass  # last row still missing at full depth was the stage before
        s = section(p, d, k, red, "initial", load=False)
        try:
            F, sl, m = quick(s)
        except InputError:
            continue
        out.append(dict(depth=d, nails=k, F=F, sl=sl, by=m))
    return out


# ---------------------------------------------------------------------------
# Sliding, basal heave, tension, movement
# ---------------------------------------------------------------------------
def sliding(p, kh: float = 0.0) -> Dict[str, float]:
    """The nailed block on its base against the thrust behind it (GEC-7 §5.7.3)."""
    H = p["H"]
    s = section(p, H, 0, reductions("asd", False), "initial", kh=0.0)
    BL = float(p["L"][-1] * math.cos(math.radians(p["inc"])))
    top = float(s.ground(BL))
    eq = p["beta"] if not math.isfinite(p["rise"]) else math.degrees(math.atan(min(p["rise"], 2 * H * math.tan(math.radians(p["beta"]))) / (2 * H))) if p["beta"] else 0.0
    a = np.radians(np.linspace(15, 88, 220))
    x2 = BL + top / np.maximum(np.tan(a), 1e-6)
    for _ in range(40):
        x2 = BL + s.ground(x2) / np.tan(a)
    ok = x2 < s.gx[-1]
    px, py = np.stack([np.full_like(a, BL), 0.5 * (BL + x2), x2], axis=1), np.stack([np.zeros_like(a), 0.5 * s.ground(x2), s.ground(x2)], axis=1)
    s.kh = kh
    sl = ss._lines(s, px[ok], py[ok], 60, True)
    lam = math.tan(math.radians(eq))
    # side forces grow by b in every slice (constant inclination), so the thrust on the block is minus their sum
    _, N, S, res, _, _ = sl._march(np.ones(len(sl.x)), np.full(len(sl.x), lam), np.ones_like(sl.x))
    i = int(np.argmax(-res))
    Pa = max(float(-res[i]), 1e-6)
    x, y = np.array([[0.0, BL]]), np.zeros((1, 2))
    base = ss.Slices(s, *ss.line_edges(s, x, y - 1e-6, 40), np.zeros(1), np.zeros(1), np.ones(1, bool))
    W = float(base.V.sum()) - float((s.q * np.maximum(0, np.minimum(base.x[0, 1:], s.q_to) - np.maximum(base.x[0, :-1], s.q_from))).sum()) if s.q else float(base.V.sum())
    U = float((base.u * base.L).sum())
    tan, c = float((base.t * base.b).sum() / BL), float((base.c * base.b).sum() / BL)
    down = Pa * lam
    Rs = c * BL + (W - U + down) * tan
    push = Pa + kh * W
    return dict(FS=min(Rs / push, 20.0),  # 20: hardly any thrust, because cohesion holds the soil behind the block
                Pa=Pa, W=W, Rs=Rs, BL=BL, H1=top, angle=float(math.degrees(a[ok][i])), eq=eq, c=c, tan=tan, push=push)


def heave(p) -> Optional[Dict[str, float]]:
    below = [ly for ly in p["layers"] if ly.bot > p["H"] + 0.02 * p["H"]]
    ly = below[0]
    if ly.drained:
        return None
    s = section(p, p["H"], 0, reductions("asd", False), "initial")
    load = float(s.weight(p["H"]) - s.weight(0.0)) + p["q"]
    return dict(FS=5.14 * ly.su / load, su=ly.su, load=load)


def tensions(p, s: ss.Section, sl: ss.Slices, red) -> Dict[str, Any]:
    """Tension of every row: from the slip surface, and from measurements on real walls."""
    lf = crossings(p, s, sl)
    cv = [nail_curve(p, i, red, "final" if p["final"] else "initial") for i in range(len(p["z"]))]
    T = [0.0 if x is None else float(np.interp(x, c["s"], c["T"], right=0.0)) for x, c in zip(lf, cv)]
    why = []
    for x, c, t in zip(lf, cv, T):
        parts = {} if x is None else {k: float(np.interp(x, c["s"], c[k])) for k in ("behind", "bar", "front")}
        why.append("Not crossed" if x is None or x >= c["s"][-1] else {"behind": "Pullout", "bar": "Bar", "front": "Facing"}[min(parts, key=parts.get)])
    # mean soil values over the height of the wall
    H = p["H"]
    part = [(max(0.0, min(ly.bot, H) - min(ly.top, H)), ly) for ly in p["layers"]]
    gamma = sum(t * ly.gamma for t, ly in part) / H
    ka = sum(t * (gc.rankine_ka(ly.phi) if ly.drained and ly.phi > 0 else 1 / 3) for t, ly in part) / H
    load = ka * (gamma * H + p["q"]) * p["Sv"] * p["Sh"]
    z = p["z"]
    mean = np.where(z <= 2 * H / 3, 0.75, 0.375) * load
    high = np.where(z <= 2 * H / 3, 1.1, 0.55) * load
    lim = np.where(np.arange(len(z)) == 0, 0.65, 0.325) * load
    return dict(cross=lf, slip=np.array(T), why=why, curves=cv, mean=mean, high=high, briaud=lim, ka=ka, gamma=gamma)


def head_load(p, T: float) -> float:
    s = max(p["Sh"], p["Svn"]) / FT
    return T * min(1.0, max(0.6, 0.6 + 0.057 * (s - 3)))


def movement(p) -> Dict[str, float]:
    k, c, name = MOVE[p["move"]]
    return dict(top=k * p["H"], reach=c * (1 - math.tan(math.radians(p["alpha"]))) * p["H"], name=name)


def seismic(p) -> Optional[Dict[str, Any]]:
    if not p["As0"]:
        return None
    red = reductions(p["basis"], True)
    kh0 = p["As0"] * (1.2 if p["rock"] else 1.0)
    alpha = height_factor(p["H"], p["S1"], kh0)
    full, kh = alpha * kh0, alpha * kh0 * p["r"]
    which = "final" if p["final"] else "initial"
    build = lambda k: section(p, p["H"], len(p["z"]), red, which, kh=k, load=False)
    s = build(kh)
    F, sl, by = quick(s)
    # the yield coefficient on the surfaces that are critical without and with the earthquake load
    base = build(0.0)
    grid, F0, step, _ = ss.coarse(base)
    near = ss._pick(grid, F0, 60, 0.01 * step)
    near = near[ss._circles(base, near, ss.N_SEARCH).rigorous()[0] < ss.BAD]
    bends = np.array([wedge_search(build(k), True)[1] for k in (0.0, full)])

    def lowest(k):
        sk = build(k)
        c = float(ss._circles(sk, near, ss.N_SEARCH).bishop(10).min()) if len(near) else ss.BAD
        return min(c, float(_force(_wedges(sk, bends, 40)).min()))
    lo, hi = 0.0, 1.5 * max(full, 0.2)
    if lowest(0.0) <= 1:
        ky = 0.0
    elif lowest(hi) > 1:
        ky = hi
    else:
        for _ in range(12):
            mid = 0.5 * (lo + hi)
            lo, hi = (mid, hi) if lowest(mid) > 1 else (lo, mid)
        ky = lo
    pgv = 38 * max(p["S1"], 1e-3)
    out = dict(kh0=kh0, alpha=alpha, full=full, kh=kh, F=F, sl=sl, by=by,
               ky=ky, pgv=pgv, move=newmark(ky, full, pgv, p["rock"]) if ky < full else 0.0, slide=sliding(p, kh))
    return out


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
def analyse(data: Dict[str, Any]) -> Report:
    p = _read(data)
    us = p["units"]
    f = lambda v, k="length": gc.show_text(v, k, us)
    rep = Report("soil-nail-wall", "Soil Nail Wall", us)
    red = reductions(p["basis"], False)
    which = "final" if p["final"] else "initial"
    s = section(p, p["H"], len(p["z"]), red, which)
    got = solve(s)
    names = [m for m in METHODS if m in got]
    decides = [m for m in names if m != "wedge" and got[m].get("sure", True)] or names
    by = min(decides, key=lambda m: got[m]["F"]) if p["use"] == "lowest" else p["use"]
    if by not in got:
        raise InputError(f"{METHODS[by][0]} found no slip surface. Choose another method.")
    F, crit = got[by]["F"], got[by]["sl"]
    steps = stages(p, red)
    ten = tensions(p, s, crit, red)
    slide, heav, eq = sliding(p), heave(p), seismic(p)
    need = 1.5 if p["critical"] and not p["temporary"] else 1.35
    need_stage = 1.33 if p["critical"] else 1.25

    # Nail tension for the bar and the facing: the larger of the slip surface force and the average of measured walls
    demand = np.maximum(ten["slip"], ten["mean"])
    k = int(np.argmax(demand))
    To = head_load(p, float(demand[k]))
    from_ = f"row {k + 1}, " + ("force at the slip surface" if ten["slip"][k] >= ten["mean"][k] else "average of measured walls")
    cap = lambda R, key: R / red[key] * (1 + 1e-9)
    bar = "strong" if p["grade"] in ("95", "150") else "bar"

    rep.check("Overall stability, FS", F, need, detail=f"{METHODS[by][0]}; final wall with surcharge")
    worst = min(steps, key=lambda v: v["F"]) if steps else None
    if worst:
        rep.check("Construction stages, lowest FS", worst["F"], need_stage, detail=f"Cut to {f(worst['depth'])} with {worst['nails']} row{'s' if worst['nails'] != 1 else ''} in place")
    rep.check("Sliding of the nailed block, FS", slide["FS"], 1.5, detail=f"Base {f(slide['BL'])} wide" + ("; no thrust to speak of, shown as 20" if slide["FS"] >= 20 else ""))
    if heav:
        rep.check("Basal heave, FS", heav["FS"], 2.0 if p["temporary"] else 2.5, detail="5.14 Su / (γH + q), wide excavation")
    rep.check("Nail bar, capacity/demand", cap(p["Rt"], bar) / demand[k], 1.0, detail=f"Tmax = {f(float(demand[k]), 'force')}: {from_}")
    faces = [("initial", "Initial facing")] + ([("final", "Final facing")] if p["final"] else [])
    for key, name in faces:
        c = p["face"][key]
        rep.check(f"{name} in bending, capacity/demand", cap(c["bending"], "bending") / To, 1.0, detail=f"Head load To = {f(To, 'force')}")
        rep.check(f"{name} in punching, capacity/demand", cap(c["punching"], "punching") / To, 1.0)
    if p["final"]:
        rep.check("Headed studs, capacity/demand", cap(p["face"]["final"]["studs"], p["stud"]) / To, 1.0, detail=f"{p['ns']:g} studs, {p['stud']}")
        rep.check("Stud head area / shaft area", (p["dh"] / p["ds"]) ** 2, 2.5, detail="Concrete below the stud heads")
        rep.check("Stud head thickness", p["th"] * 1000, 500 * (p["dh"] - p["ds"]), "settlement", detail="Half of head minus shaft diameter")
    if eq:
        rep.check("Seismic overall stability, FS", eq["F"], 1.1, detail=f"{eq['by']}; kh = {eq['kh']:.3f}, no surcharge")
        rep.check("Seismic sliding, FS", eq["slide"]["FS"], 1.1, detail="Full inertia of the block")
        rep.check("Movement in the earthquake", eq["move"] * 1000, p["dmax"], "settlement", "<=", f"Yield coefficient ky = {eq['ky']:.3f}")

    mv = movement(p)
    rep.value("Critical nail tension Tmax", float(demand[k]), "force", from_.capitalize())
    rep.value("Nail head load To", To, "force", f"{To / demand[k]:.2f} Tmax")
    rep.value("Pullout strength of one nail", float(max(c["bond"][-1] for c in ten["curves"])), "force", "Nominal, whole length")
    rep.value("Bar strength", p["Rt"], "force", f"Yield, {f(STEEL[p['grade']] * PSI, 'steel')}")
    rep.value("Thrust behind the block", slide["Pa"], "force_m", f"Wedge at {slide['angle']:.0f}°")
    rep.value("Movement at the top, each way", mv["top"] * 1000, "settlement", f"{mv['name']}; horizontal and vertical are about equal")
    rep.value("Ground affected behind the wall", mv["reach"], "length")
    if eq:
        rep.value("Average seismic coefficient", eq["full"], "coef", f"Height factor {eq['alpha']:.2f}")
        rep.value("Yield coefficient ky", eq["ky"], "coef")

    _tables(rep, p, got, names, by, steps, ten, demand, red, slide, heav, eq, need, need_stage)
    _inputs(rep, p)
    _notes(rep, p, red, need, need_stage, ten, heav, eq, mv)
    _draw_section(rep, p, s, got, by, ten, demand)
    _draw_nails(rep, p, ten)
    _draw_methods(rep, got, names, steps, need, need_stage)
    rep.raw.update(FS={m: got[m]["F"] for m in names}, by=by, stages=steps, tension=ten, To=To, sliding=slide, heave=heav, seismic=eq, face=p["face"], p=p, red=red)
    return rep


def _tables(rep, p, got, names, by, steps, ten, demand, red, slide, heav, eq, need, need_stage) -> None:
    us = p["units"]
    rep.table("Overall stability by method", [("Method", "text"), ("FS", "factor"), ("Nail force on the surface", "force_m"), ("Surface reaches behind the crest", "length"), ("Used for", "text")],
              [[METHODS[m][0], got[m]["F"], float(got[m]["sl"].anchor[0]), float(got[m]["sl"].x[0, -1] - got[m]["sl"].s.crest), "Check" if m == by else "Comparison"] for m in names],
              note="Each method finds its own critical surface. The planar wedge is simple but often gives a higher FS, so it is not used for the check unless you choose it.")
    rep.table("Construction stages", [("Stage", "count"), ("Cut depth", "length"), ("Nail rows in place", "count"), ("FS", "factor"), ("Method", "text")],
              [[i + 1, v["depth"], v["nails"], v["F"], v["by"]] for i, v in enumerate(steps)], note=f"Without surcharge, with the initial facing. Required FS {need_stage:g}. The next row of nails is not yet in place when the cut is made.")
    L = lambda x: "-" if x is None else x
    rep.table("Nail forces", [("Row", "count"), ("Depth", "length"), ("Length", "length"), ("Distance to the slip surface", "length"), ("Length behind it", "length"), ("Force at the slip surface", "force"), ("Limited by", "text"),
                              ("Average of measured walls", "force"), ("Upper range of measured walls", "force"), ("Briaud and Lim", "force"), ("Design tension", "force")],
              [[i + 1, p["z"][i], p["L"][i], L(ten["cross"][i]), 0.0 if ten["cross"][i] is None else max(0.0, p["L"][i] - ten["cross"][i]), ten["slip"][i], ten["why"][i], ten["mean"][i], ten["high"][i], ten["briaud"][i], demand[i]]
               for i in range(len(p["z"]))],
              note="Per nail, not factored. Force at the slip surface: the largest force the nail may give, after its safety factors. Measured walls: 0.75 Ka γ H Sv Sh in the upper two-thirds, half of that below.")
    rows = []
    for key, name in (("initial", "Initial facing"), ("final", "Final facing")):
        c = p["face"].get(key)
        if c:
            rows += [[f"{name}, bending", c["bending"], red["bending"], c["bending"] / red["bending"]], [f"{name}, punching", c["punching"], red["punching"], c["punching"] / red["punching"]]]
            if "studs" in c:
                rows.append(["Headed studs", c["studs"], red[p["stud"]], c["studs"] / red[p["stud"]]])
    key = "strong" if p["grade"] in ("95", "150") else "bar"
    rows.append(["Nail bar", p["Rt"], red[key], p["Rt"] / red[key]])
    rep.table("Strength of the bar and the facing", [("Part", "text"), ("Nominal strength", "force"), ("Safety factor", "factor"), ("Allowable load", "force")], rows,
              note=f"Pullout safety factor {red['pullout']:.2f}. " + {"both": "The larger of the ASD factor and the LRFD ratio (load factor / resistance factor) is used.", "asd": "ASD factors.", "lrfd": "LRFD: load factor 1.35 / resistance factor."}[p["basis"]])
    rows = [["Thrust behind the block Pa", gc.show_text(slide["Pa"], "force_m", us)], ["Weight of the block", gc.show_text(slide["W"], "force_m", us)], ["Resistance at the base", gc.show_text(slide["Rs"], "force_m", us)],
            ["FS against sliding", f"{slide['FS']:.2f}"]]
    if heav:
        rows += [["Su below the base", gc.show_text(heav["su"], "stress", us)], ["Load at the base level", gc.show_text(heav["load"], "stress", us)], ["FS against basal heave", f"{heav['FS']:.2f}"]]
    rep.table("Sliding" + (" and basal heave" if heav else ""), [("Item", "text"), ("Value", "text")], rows)
    if eq:
        rep.table("Earthquake", [("Item", "text"), ("Value", "text")], [
            ["Peak ground acceleration at the site", f"{eq['kh0']:.3f}"], ["Height factor α", f"{eq['alpha']:.3f}"], ["kh used", f"{eq['kh']:.3f}"], ["Yield coefficient ky", f"{eq['ky']:.3f}"],
            ["Peak ground velocity", f"{eq['pgv']:.1f} in/s"], ["Permanent movement", gc.show_text(eq["move"] * 1000, "settlement", us)], ["FS against sliding", f"{eq['slide']['FS']:.2f}"]])


def _inputs(rep, p) -> None:
    us = p["units"]
    f = lambda v, k="length": gc.show_text(v, k, us)
    many = lambda a: f(a[0]) if np.ptp(a) < 1e-9 else ", ".join(str(gc.show(v, "length", us)) for v in a) + " " + gc.unit_label("length", us)
    rep.input("Wall height H", p["H"], "length")
    rep.input("Face batter", p["alpha"], "angle")
    if p["beta"]:
        rep.input("Slope above the wall", f"{p['beta']:.1f}°, " + ("no crest" if not math.isfinite(p["rise"]) else f"{f(p['rise'])} high"), "text")
    if p["q"]:
        rep.input("Surcharge", f"{f(p['q'], 'stress')}, from {f(p['q_from'])} behind the crest, " + (f"{f(p['q_width'])} wide" if p["q_width"] else "no end"), "text")
    for ly, b in zip(p["layers"], p["bond"]):
        rep.input(ly.code, f"{f(ly.top)} to {f(ly.bot)}: γ = {f(ly.gamma, 'gamma')}, " + (f"φ' = {ly.phi:g}°, c' = {f(ly.c, 'stress')}" if ly.drained else f"Su = {f(ly.su, 'stress')}") + f", bond {f(b, 'stress')}", "text")
    rep.input("Water depth behind the wall", "None" if p["dw"] is None else f(p["dw"]), "text")
    rep.input("Nail row depths", many(p["z"]) if len(p["z"]) > 1 else f(p["z"][0]), "text")
    rep.input("Nail length", many(p["L"]), "text")
    rep.input("Horizontal spacing / inclination", f"{f(p['Sh'])} / {p['inc']:g}°", "text")
    rep.input("Drill hole / bar", f"{f(p['dia'] * 1000, 'settlement')} / " + (f"No. {p['size']}" if p["size"] != "other" else f(p["As"] * 1e4, "steel_area")) + f", Grade {p['grade']}", "text")
    rep.input("Initial facing", f"{f(p['hi'] * 1000, 'settlement')}, mesh {f(p['mesh'] * 1e4, 'steel_area_run')}, added bars at the heads {f(p['head'] * 1e4, 'steel_area')}, plate {f(p['plate'] * 1000, 'settlement')} wide", "text")
    if p["final"]:
        rep.input("Final facing", f"{f(p['hf'] * 1000, 'settlement')}, bars {f(p['bars'] * 1e4, 'steel_area_run')} each way", "text")
        rep.input("Headed studs", f"{p['ns']:g} studs, {f(p['ds'] * 1000, 'settlement')} by {f(p['ls'] * 1000, 'settlement')}, {f(p['ss'] * 1000, 'settlement')} apart, {p['stud']}", "text")
    rep.input("Concrete f'c / facing steel fy", f"{f(p['fc'] / 1000, 'steel')} / {f(p['fym'] / 1000, 'steel')}", "text")
    if p["As0"]:
        rep.input("Peak ground acceleration / one-second acceleration", f"{p['As0']:g} g / {p['S1']:g} g", "text")


def _notes(rep, p, red, need, need_stage, ten, heav, eq, mv) -> None:
    f = lambda v, k="length": gc.show_text(v, k, p["units"])
    H, z, L = p["H"], p["z"], p["L"]
    rep.rule("Overall stability", f"FS ≥ {need:g}; during construction ≥ {need_stage:g}", "FHWA GEC-7 (2015) Table 5.1", False)
    rep.rule("Nail bar, pullout and facing", f"Safety factors: pullout {red['pullout']:.2f}, bar {red['strong' if p['grade'] in ('95', '150') else 'bar']:.2f}, facing {red['bending']:.2f}", "FHWA GEC-7 (2015) Tables 5.1 and 5.2; AASHTO LRFD (2020) §11.12", True)
    rep.rule("Nail tests", "Verification tests before production, and proof tests on at least 5% of the nails", "FHWA GEC-7 (2015) §9", False)
    if eq:
        rep.rule("Earthquake", "FS ≥ 1.1 with the reduced kh; seismic safety factors for the nails", "FHWA GEC-7 (2015) Table 5.1; NCHRP Report 611", False)
    else:
        rep.warnings.append("No earthquake load was entered. GEC-7 lets it be skipped when the site-adjusted peak acceleration is 0.4 g or less and the soil does not liquefy or lose strength.")
    gc.excavation_safety(rep, H)
    sv = np.diff(z)
    if max(p["Sh"], sv.max() if len(sv) else 0) > 6.5 * FT + 1e-6 or (len(sv) and p["Sh"] * sv.max() > 42 * FT2):
        rep.warnings.append("The nails are far apart. Usual limits are 4 to 6.5 ft (1.2 to 2 m) each way, and at most 42 sq ft (3.9 m²) per nail.")
    if min(p["Sh"], sv.min() if len(sv) else 9) < 3.5 * FT - 1e-6:
        rep.warnings.append("The nails are closer than 3.5 ft (1.1 m): drill holes may cross and the nails share the same soil.")
    if not 1.9 * FT < z[0] < 3.6 * FT:
        rep.warnings.append(f"The first row is {f(z[0])} below the top. The usual depth is 2 to 3.5 ft (0.6 to 1.1 m).")
    if H - z[-1] > 3.1 * FT:
        rep.warnings.append(f"The last row is {f(H - z[-1])} above the base. The usual height is 2 to 3 ft (0.6 to 0.9 m).")
    if not 10 <= p["inc"] <= 20:
        rep.warnings.append("The nail inclination is outside 10° to 20°. Flatter holes do not hold grout; steeper nails work less.")
    if L.min() < 0.5 * H or L.max() > 1.2 * H:
        rep.warnings.append("The nail length is outside the usual range of 0.5 H to 1.2 H.")
    if p["mesh"] / (p["hi"] / 2) < 0.24 * math.sqrt(p["fc"] / PSI) / (p["fym"] / PSI / 1000) / 100 * 0.95:
        rep.warnings.append("The mesh of the initial facing is below the minimum steel ratio of GEC-7 (0.24 √f'c / fy in percent, with f'c in psi and fy in ksi).")
    if p["plate"] < 8 * INCH - 1e-6 or p["tp"] < 0.75 * INCH - 1e-6:
        rep.warnings.append("The bearing plate is smaller than the usual minimum of 8 x 8 x 3/4 in.")
    if p["final"] and p["hf"] - (p["ls"] + p["tp"]) < 2 * INCH - 1e-6:
        rep.warnings.append("The final facing leaves less than 2 in (50 mm) of cover over the stud heads.")
    if p["dw"] is not None and p["dw"] < H:
        rep.warnings.append("Groundwater stands behind the wall. Soil nail walls need drained ground: lower the water below the base, or show that the drains hold it down. The full water level was used, without drains.")
    if any(not ly.drained and ly.top < H for ly in p["layers"]):
        rep.warnings.append("Undrained strength was used for a permanent wall face. Check the long-term case with φ' and c' as well; soft or creeping clay is not suited to soil nails.")
    if any(ly.drained and ly.c < 1 and ly.top < H for ly in p["layers"]):
        rep.warnings.append("Soil without cohesion may not stand open in the cut. Each lift must stand 1 to 2 days without support, or needs a berm or flash shotcrete.")
    if heav and heav["su"] < 0.15 * heav["load"]:
        rep.warnings.append("The clay below the base is weak for this height (Su below 0.15 γH). Basal heave governs.")
    if mv["top"] > 0.005 * H:
        rep.warnings.append("The expected movement is more than 0.5% of the wall height.")
    rep.notes += [
        "The nail force is applied where the slip surface crosses the nail, and the FS is on the soil strength (as in the FHWA program SNAP-2). Each method searches its own critical surface.",
        "Force of a nail = the smallest of: pullout behind the slip surface, bar strength, and facing strength plus pullout in front of the surface.",
        "The bond strength is the ultimate value from grout to soil. It must be confirmed by load tests on site.",
        "Design tension for the bar and the facing: the larger of the force at the slip surface and the average of measured walls. Lower nails usually show a large force at the slip surface, upper nails carry more in service.",
        "Head load To = Tmax [0.6 + 0.057 (S - 3)], S = larger spacing in ft.",
        "The movement estimate holds for L/H of 0.7 or more and an overall FS of 1.5 or more.",
        "Corrosion protection, drainage strips, frost and the splice of the facing are not checked here.",
    ]
    if eq:
        rep.notes.append("Earthquake: no surcharge, same soil strength as the static case. The movement follows Anderson and others (NCHRP Report 611), an average value.")
    rep.refs += ["nail-overall", "nail-force", "nail-facing"] + (["nail-heave"] if heav else []) + ["nail-movement", "slope-methods"] + (["mse-seismic"] if eq else [])


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_section(rep, p, s, got, by, ten, demand) -> None:
    us = p["units"]
    f = lambda v, k="length": gc.show_text(v, k, us)
    X = lambda v: gc.from_si(v, "length", us)
    H = p["H"]
    fig, a = gc.new_figure(9.6, 6.2)
    reach = max(float(got[m]["sl"].x[0, -1]) for m in got if m in METHODS)
    nail_end = max(p["L"]) * math.cos(math.radians(p["inc"]))
    left, right = -0.6 * H, min(max(reach + 0.2 * H, nail_end + 0.3 * H), 3.2 * H)
    low = min(float(got[m]["sl"].y[0].min()) for m in got if m in METHODS)
    bottom = min(-0.25 * H, max(low - 0.08 * H, -1.2 * H))
    xs = np.unique(np.concatenate([np.linspace(left, right, 300), s.gx]))
    xs = xs[(xs >= left) & (xs <= right)]
    g = s.ground(xs)
    for ly in p["layers"]:
        hi_, lo_ = (g if ly.top == 0 else np.minimum(g, H - ly.top)), np.minimum(g, H - ly.bot if ly is not p["layers"][-1] else -9e9)
        a.fill_between(X(xs), X(np.maximum(lo_, bottom)), X(np.maximum(hi_, bottom)), color=gc.C_SAND if ly.drained else gc.C_CLAY, lw=0.6, ec="#b9a27c")
        mid = 0.5 * (min(H - ly.top, H) + max(H - ly.bot, bottom))
        if mid > bottom:
            text = f"{ly.code}: " + (f"φ' {ly.phi:g}°" + (f", c' {f(ly.c, 'stress')}" if ly.c else "") if ly.drained else f"Su {f(ly.su, 'stress')}")
            a.text(X(right - 0.02 * H), X(mid), text, fontsize=8.5, ha="right", va="center", bbox=gc.label_box())
    a.plot(X(xs), X(g), color=gc.INK, lw=1.5)
    if p["dw"] is not None and H - p["dw"] > bottom:
        a.plot([0, X(right)], [X(H - p["dw"])] * 2, color=gc.C_WATER, lw=1.4, ls=(0, (6, 3)))
    ci, si, t = math.cos(math.radians(p["inc"])), math.sin(math.radians(p["inc"])), math.tan(math.radians(p["alpha"]))
    a.plot([0, X(H * t)], [0, X(H)], color=gc.C_CONCRETE, lw=7, solid_capstyle="butt")
    for i, z in enumerate(p["z"]):
        y0 = H - z
        x0 = y0 * t
        a.plot([X(x0), X(x0 + p["L"][i] * ci)], [X(y0), X(y0 - p["L"][i] * si)], color="#3c4654", lw=2)
        d = ten["cross"][i]
        if d is not None and d < p["L"][i]:
            a.plot(X(x0 + d * ci), X(y0 - d * si), "o", ms=5.5, mfc="white", mec=gc.C_WARN, mew=1.6, zorder=6)
        a.text(X(x0 - 0.05 * H), X(y0), f(float(ten["slip"][i]), "force"), fontsize=8.5, ha="right", va="center", bbox=gc.label_box())
    for m in METHODS:
        if m in got:
            sl = got[m]["sl"]
            a.plot(X(sl.x[0]), X(sl.y[0]), color=gc.C_WARN if m == by else METHODS[m][1], lw=2.6 if m == by else 1.4, ls="-" if m == by else (0, (5, 3)), zorder=5 if m == by else 4, label=f"{METHODS[m][0]}, FS {got[m]['F']:.2f}")
    if p["q"]:
        x1 = min(right - 0.03 * H, s.q_to)
        for x in np.linspace(s.q_from, x1, 8):
            y = float(s.ground(x))
            a.annotate("", (X(x), X(y)), (X(x), X(y + 0.09 * H)), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1))
        a.text(X((s.q_from + x1) / 2), X(float(s.ground(x1)) + 0.11 * H), f"q = {f(p['q'], 'stress')}", fontsize=9, ha="center", va="bottom")
    a.annotate("", (X(-0.38 * H), 0), (X(-0.38 * H), X(H)), arrowprops=dict(arrowstyle="<|-|>", color=gc.MUTED, lw=1))
    a.text(X(-0.38 * H), X(0.5 * H), f"H = {f(H)}", fontsize=9, rotation=90, ha="center", va="center", bbox=gc.label_box())
    a.set_aspect("equal")
    a.set_xlim(X(left), X(right))
    a.set_ylim(X(bottom), X(float(s.ground(right)) + (0.22 if p["q"] else 0.07) * H))
    a.set_xlabel(f"Distance from the toe ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Height above the base ({gc.unit_label('length', us)})")
    fig.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.02), ncol=3)
    rep.figure("Wall section, nails and critical slip surfaces", fig, "Labels at the face: force of each nail at the critical slip surface (red line). Circles mark where the surface crosses the nails.")


def _draw_nails(rep, p, ten) -> None:
    us = p["units"]
    X = lambda v, k: gc.from_si(np.asarray(v, float), k, us)
    fig, (a, b) = gc.new_figure(10.6, 4.7, 2)
    colors = ["#257de0", "#f47230", "#00b894", "#9c36b5", "#c2255c", "#5c7080"]
    n = len(p["z"])
    show = sorted(set(np.linspace(0, n - 1, min(n, 5)).round().astype(int)))
    first = ten["curves"][0]["T"]
    same = np.ptp(p["L"]) < 1e-9 and all(np.allclose(cv["T"], first) for cv in ten["curves"])
    if same:
        a.plot(X(ten["curves"][0]["s"], "length"), X(first, "force"), color=gc.MUTED, lw=2, label="All rows")
    for c, i in zip(colors, show):
        cv = ten["curves"][i]
        if not same:
            a.plot(X(cv["s"], "length"), X(cv["T"], "force"), color=c, lw=2, label=f"Row {i + 1}")
        d = ten["cross"][i]
        if d is not None and d < p["L"][i]:
            a.plot(X(d, "length"), X(ten["slip"][i], "force"), "o", ms=7, mfc="white", mec=c, mew=2, zorder=5, label=f"Row {i + 1}" if same else None)
    a.set_title("Force each nail can give", fontsize=10.5, loc="left", fontweight="bold")
    a.set_xlabel(f"Distance from the nail head ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Allowable force ({gc.unit_label('force', us)})")
    a.set_xlim(0)
    a.set_ylim(0)
    a.legend(fontsize=8.5, frameon=False)
    z = X(p["z"], "length")
    for key, name, c, st in (("slip", "At the slip surface", gc.C_WARN, "-o"), ("mean", "Average of measured walls", "#257de0", "-o"), ("high", "Upper range of measured walls", "#257de0", "--"), ("briaud", "Briaud and Lim", "#00b894", "-s")):
        b.plot(X(ten[key], "force"), z, st, color=c, lw=1.8, ms=4.5, label=name)
    b.set_title("Tension by method", fontsize=10.5, loc="left", fontweight="bold")
    b.set_ylim(X(p["H"], "length"), 0)
    b.set_xlim(0)
    b.set_xlabel(f"Tension per nail ({gc.unit_label('force', us)})")
    b.set_ylabel(f"Depth below the top ({gc.unit_label('length', us)})")
    h, lab = b.get_legend_handles_labels()
    fig.legend(h, lab, fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.02), ncol=4)
    for x in (a, b):
        x.grid(color=gc.GRID, lw=0.8)
        x.set_axisbelow(True)
    fig.tight_layout()
    rep.figure("Nail forces", fig, "Left: circles mark the critical slip surface. The force drops toward the end of the nail, where too little length is left behind the surface.")


def _draw_methods(rep, got, names, steps, need, need_stage) -> None:
    fig, (a, b) = gc.new_figure(10.6, 3.6, 2)
    order = sorted(names, key=lambda m: got[m]["F"])
    vals = [got[m]["F"] for m in order]
    a.barh(range(len(order)), vals, 0.6, color=[METHODS[m][1] for m in order])
    for i, v in enumerate(vals):
        a.text(v, i, f" {v:.2f}", va="center", fontsize=9)
    a.set_yticks(range(len(order)), [METHODS[m][0] for m in order])
    a.invert_yaxis()
    a.set_title("Final wall, FS by method", fontsize=10.5, loc="left", fontweight="bold")
    F = [v["F"] for v in steps]
    b.barh(range(len(F)), F, 0.6, color="#8a7fd0")
    for i, v in enumerate(F):
        b.text(v, i, f" {v:.2f}", va="center", fontsize=9)
    b.set_yticks(range(len(F)), [f"Stage {i + 1}" for i in range(len(F))])
    b.invert_yaxis()
    b.set_title("Construction stages, FS", fontsize=10.5, loc="left", fontweight="bold")
    for x, v, r in ((a, vals, need), (b, F or [1], need_stage)):
        x.axvline(r, color=gc.C_WARN, lw=1.6, ls=(0, (4, 3)))
        x.text(r, 1.01, f"{r:g}", transform=x.get_xaxis_transform(), color=gc.C_WARN, fontsize=8.5, ha="center", va="bottom")
        x.set_xlim(0, 1.15 * max(max(v), r))
        x.grid(axis="x", color=gc.GRID, lw=0.8)
        x.set_axisbelow(True)
    fig.tight_layout()
    rep.figure("Safety factors", fig, "Red dashed line: required value.")
