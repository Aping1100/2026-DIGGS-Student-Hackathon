"""
Slope and overall (global) stability by the limit equilibrium method of slices.

* Ground: a simple slope, a wall or supported cut (the slip surface passes below the wall), or your own section.
* Methods: Ordinary (Fellenius), Bishop simplified, Janbu simplified (corrected), Spencer, Morgenstern-Price (half-sine).
* Slip surfaces: a search over circles, cut off at the firm layer.  With a thin weak layer, polylines that
  follow it are searched too.  One circle can also be entered by hand.
* Loads: surcharge, water table, standing water, ru, tension crack, ground anchors, seismic coefficient kh.

Coordinates: x grows uphill, y upwards, toe at (0, 0).  The mass slides towards -x.  All arrays are
(surfaces, slices), so that thousands of surfaces are solved together.  SI units.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

import numpy as np

import geo_common as gc
from geo_common import GAMMA_W, InputError, Reader, Report

METHODS = {
    "ordinary": ("Ordinary (Fellenius)", "Moment only; no forces between slices. Usually low.", "#9aa3ad"),
    "bishop": ("Bishop simplified", "Moment and vertical forces; horizontal forces between slices.", "#257de0"),
    "janbu": ("Janbu simplified, corrected", "Horizontal and vertical forces, with Janbu's correction factor.", "#f47230"),
    "spencer": ("Spencer", "All equilibrium conditions; parallel forces between slices.", "#00b894"),
    "mp": ("Morgenstern-Price", "All equilibrium conditions; half-sine side force function.", "#6a4ce2"),
}
DECIDES = ("bishop", "spencer", "mp")
STEP = 1e-6  # width used for a vertical wall face, m
BAD = 1e6
MAX_TURN = math.radians(62)  # largest change of direction at a corner of a polyline surface


# ---------------------------------------------------------------------------
# Ground model
# ---------------------------------------------------------------------------
@dataclass
class Layer:
    code: str
    drained: bool
    top: float  # depths below the crest
    bot: float
    gamma: float
    phi: float
    c: float
    su: float


@dataclass
class Section:
    kind: str
    gx: np.ndarray
    gy: np.ndarray
    H: float
    crest: float
    layers: List[Layer]
    floor: float  # lowest elevation of a slip surface
    under: List[Tuple[float, float]] = field(default_factory=list)  # wall corners the surface must pass below
    wx: Optional[np.ndarray] = None
    wy: Optional[np.ndarray] = None
    pool_to: float = -math.inf  # the water line may stand above the ground up to this x
    ru: float = 0.0
    q: float = 0.0
    q_from: float = 0.0
    q_to: float = 0.0
    kh: float = 0.0
    crack: float = 0.0
    crack_water: bool = False
    anchors: List[Dict[str, float]] = field(default_factory=list)
    min_depth: float = 0.0

    def __post_init__(self) -> None:
        # layer data by elevation, from the bottom up
        up = self.layers[::-1]
        self.edges = np.array([self.H - ly.top for ly in up[:-1]])
        self.c = np.array([ly.c if ly.drained else ly.su for ly in up])
        self.t = np.array([math.tan(math.radians(ly.phi)) if ly.drained else 0.0 for ly in up])
        self.eff = np.array([ly.drained for ly in up])
        lo, hi = min(self.floor, self.gy.min()) - 1.0, self.gy.max() + 1.0
        self.sy = np.array([lo, *[e for e in self.edges if lo < e < hi], hi])
        g = np.array([ly.gamma for ly in up])
        mid = 0.5 * (self.sy[1:] + self.sy[:-1])
        self.sw = np.concatenate([[0.0], np.cumsum(g[np.searchsorted(self.edges, mid)] * np.diff(self.sy))])

        # thin layers clearly weaker than the one above them, as (bottom, top) elevations
        self.weak = []
        for i, ly in enumerate(self.layers[1:], 1):
            up, y0, y1 = self.layers[i - 1], max(self.H - ly.bot, self.floor), self.H - ly.top
            if y1 <= self.floor or y1 - y0 > 0.3 * self.H:  # circles do well in a thick layer
                continue
            sig = ly.gamma * 0.5 * (ly.top + min(ly.bot, self.H - self.floor)) * 0.6
            power = [(v.c + sig * math.tan(math.radians(v.phi))) if v.drained else v.su for v in (up, ly)]
            if power[1] < 0.85 * power[0]:
                self.weak.append((y0, y1))

    def ground(self, x):
        return np.interp(x, self.gx, self.gy)

    def water(self, x):
        y = np.interp(x, self.wx, self.wy)
        return np.where(x <= self.pool_to, y, np.minimum(y, self.ground(x)))

    def weight(self, y):
        return np.interp(y, self.sy, self.sw)


# ---------------------------------------------------------------------------
# Slip surfaces -> slices
# ---------------------------------------------------------------------------
def circle_edges(s: Section, xl, xr, w, n: int):
    """
    Circles from the ground at xl to the ground (or crack bottom) at xr.  w = 0 is the flattest circle that
    stays below the ground and the wall corners, w = 1 the deepest one.  Returns x, y of the slice edges, center, valid.
    """
    yl, yr = s.ground(xl), s.ground(xr) - s.crack
    dx, dy = xr - xl, yr - yl
    ok = dx > 1e-3 * s.H
    dx = np.where(ok, dx, 1.0)
    h = 0.5 * np.hypot(dx, dy)
    chord = np.arctan2(dy, dx)
    mx, my, nx, ny = 0.5 * (xl + xr), 0.5 * (yl + yr), -np.sin(chord), np.cos(chord)
    least = np.full_like(xl, math.radians(3.0))
    corners = [*zip(s.gx[1:-1], s.gy[1:-1])] + s.under
    for qx, qy in corners:
        px, py = qx - mx, qy - my
        v = px * nx + py * ny
        inside = (qx > xl + 1e-9) & (qx < xr - 1e-9) & (v < -1e-9)
        t = (px * px + py * py - h * h) / (2 * np.where(inside, v, -1.0))
        least = np.where(inside, np.maximum(least, np.arctan2(h, t)), least)
    most = np.minimum(math.radians(85) - chord, chord + math.radians(55))
    ok = ok & (most > least)
    half = least + np.clip(w, 0, 1) * np.maximum(most - least, 0)
    t = h / np.tan(np.where(ok, half, 1.0))
    cx, cy, R = mx + t * nx, my + t * ny, np.hypot(h, t)
    x = _edges(s, xl, xr, n)
    y = cy[:, None] - np.sqrt(np.maximum(R[:, None] ** 2 - (x - cx[:, None]) ** 2, 0.0))
    y[:, 0], y[:, -1] = yl, yr
    return x, np.maximum(y, s.floor), cx, cy, R, ok & (yr > s.floor) & (yl >= s.floor)


def _edges(s: Section, xl, xr, n: int, extra: Optional[np.ndarray] = None):
    grid = xl[:, None] + (xr - xl)[:, None] * np.linspace(0, 1, n + 1)[None, :]
    fixed = np.clip(np.broadcast_to(s.gx[1:-1], (len(xl), len(s.gx) - 2)), xl[:, None], xr[:, None])
    parts = [grid, fixed] + ([extra] if extra is not None else [])
    return np.sort(np.concatenate(parts, axis=1), axis=1)


def line_edges(s: Section, px, py, n: int):
    """Polylines with vertices px, py (surfaces, vertices)."""
    x = _edges(s, px[:, 0], px[:, -1], n, px[:, 1:-1])
    i = np.clip((x[:, :, None] >= px[:, None, :]).sum(axis=2) - 1, 0, px.shape[1] - 2)
    x0, x1 = np.take_along_axis(px, i, 1), np.take_along_axis(px, i + 1, 1)
    y0, y1 = np.take_along_axis(py, i, 1), np.take_along_axis(py, i + 1, 1)
    return x, y0 + (y1 - y0) * (x - x0) / np.maximum(x1 - x0, 1e-9)


class Slices:
    """Weights, water, loads and strengths of every slice, for a batch of surfaces."""

    free = False  # a surface of straight parts, not a circle

    def __init__(self, s: Section, x, y, cx, cy, ok):
        self.s, self.x, self.y, self.cx, self.cy = s, x, y, cx, cy
        x0, x1 = x[:, :-1], x[:, 1:]
        b, dy = x1 - x0, y[:, 1:] - y[:, :-1]
        L = np.hypot(b, dy)
        thin = L < 1e-7
        self.b, self.L = b, L
        self.cos, self.sin = np.where(thin, 1.0, b / np.maximum(L, 1e-12)), np.where(thin, 0.0, dy / np.maximum(L, 1e-12))
        xm, ym = 0.5 * (x0 + x1), 0.5 * (y[:, 1:] + y[:, :-1])
        yg = s.ground(xm)
        self.xm, self.ym, self.yg = xm, ym, yg
        self.depth = yg - ym
        W = b * (s.weight(yg) - s.weight(ym))
        q = s.q * np.maximum(0, np.minimum(x1, s.q_to) - np.maximum(x0, s.q_from)) if s.q else 0.0
        k = np.searchsorted(s.edges, ym)
        self.layer = k
        self.c, self.t = s.c[k], s.t[k]
        u = np.zeros_like(W)
        V, P, yp = W + q, np.zeros_like(W), ym
        if s.wx is not None:
            yw = s.water(xm)
            u = GAMMA_W * np.maximum(0.0, yw - ym)
            pool = np.maximum(0.0, yw - yg)
            if pool.max() > 0:
                V = V + GAMMA_W * pool * b
                yw0 = s.water(x0)
                d0, d1 = np.maximum(0, yw0 - s.ground(x0)), np.maximum(0, yw0 - s.ground(x1))
                P = GAMMA_W * 0.5 * (d0 ** 2 - d1 ** 2)
                two = d0 ** 2 - d1 ** 2
                yp = yw0 - np.where(np.abs(two) > 1e-9, 2 / 3 * (d0 ** 3 - d1 ** 3) / np.where(np.abs(two) > 1e-9, two, 1.0), 0.5 * (d0 + d1))
        elif s.ru:
            u = s.ru * W / np.maximum(b, 1e-12)
        self.u = np.where(s.eff[k], u, 0.0)
        self.kW, self.yk = s.kh * W, 0.5 * (yg + ym)
        self.W, self.V, self.P, self.yp = W, V, P, yp
        # horizontal force on each slice, towards -x, and the moment of all loads about the center (counterclockwise)
        self.H = self.kW - P
        mom = -(xm - cx[:, None]) * V + (self.yk - cy[:, None]) * self.kW - (yp - cy[:, None]) * P
        self.anchor = np.zeros(len(x))
        if s.anchors:
            self._anchors(mom, x, y)
        self.M = mom.sum(axis=1)
        zc = s.crack
        self.Pc = 0.5 * GAMMA_W * zc * zc if s.crack_water else 0.0
        if self.Pc:
            self.M = self.M + (y[:, -1] + zc / 3 - cy) * self.Pc
        self.aN = (xm - cx[:, None]) * self.cos + (ym - cy[:, None]) * self.sin
        self.aS = (xm - cx[:, None]) * self.sin - (ym - cy[:, None]) * self.cos
        self.drive = np.maximum(np.abs(self.V * self.sin).sum(axis=1) + np.abs(self.H).sum(axis=1), 1e-9)
        self.ok = ok & (self.depth.min(axis=1) > -1e-3 * s.H) & (self.depth.max(axis=1) >= s.min_depth)

    def _anchors(self, mom, x, y) -> None:
        """Full load where the surface crosses the free length, a share of it in the bond length, nothing behind (GEC-4 §5.8.3.2)."""
        rows = np.arange(len(x))
        self.V, self.H = self.V.copy(), self.H.copy()
        for a in self.s.anchors:
            ci, si = math.cos(a["inc"]), math.sin(a["inc"])
            over = (a["y"] - (x - a["x"]) * math.tan(a["inc"])) - y  # > 0: the anchor is above the slip surface
            cross = (x[:, 1:] > a["x"]) & (over[:, 1:] <= 0) & (over[:, :-1] > 0)
            j = np.argmax(cross, axis=1)
            hit = cross[rows, j]
            o0, o1 = over[rows, j], over[rows, j + 1]
            f = np.where(hit, o0 / np.where(hit, o0 - o1, 1.0), 0.0)
            xc = x[rows, j] + f * (x[rows, j + 1] - x[rows, j])
            hit &= xc > a["x"]
            far = (xc - a["x"]) / ci
            T = np.where(hit, a["pull"](far) if "pull" in a else a["T"] * np.clip((a["free"] + a["bond"] - far) / a["bond"], 0, 1), 0.0)  # soil nails bring their own function
            yc = a["y"] - (xc - a["x"]) * math.tan(a["inc"])
            self.V[rows, j] += T * si
            self.H[rows, j] -= T * ci
            mom[rows, j] += -(xc - self.cx) * T * si - (yc - self.cy) * T * ci
            self.anchor += T

    # -- methods -----------------------------------------------------------
    def _simple(self, F):
        """Normal force with horizontal side forces (Bishop, Janbu)."""
        F = F[:, None]
        C = self.cos + self.t * self.sin / F
        s0 = (self.c - self.u * self.t) * self.L / F
        return (self.V - s0 * self.sin) / np.maximum(C, np.where(self.t > 0, 0.2, 0.02)), C

    def _safe(self, C):
        """A small C gives a false normal force.  It only matters where the strength depends on that force."""
        return np.where(self.t > 0, C, 1.0).min(axis=1) > (0.2 if C.shape[1] < 60 else 0.1)

    def _strength(self, N):
        return self.c * self.L + (N - self.u * self.L) * self.t

    def ordinary(self):
        N = self.V * self.cos - self.H * self.sin
        S = self.c * self.L + np.maximum(N - self.u * self.L, 0) * self.t
        return self._ratio((S * self.aS).sum(axis=1), -(self.M + (N * self.aN).sum(axis=1)))

    def _ratio(self, top, bottom):
        fine = self.ok & (bottom > 1e-6 * self.drive * np.maximum(np.abs(self.aS).max(axis=1), 1e-9)) & (top > 0)
        return np.where(fine, top / np.where(fine, bottom, 1.0), BAD)

    def bishop(self, steps: int = 12):
        F = np.clip(self.ordinary(), 0.3, 20)
        for _ in range(steps):
            N, C = self._simple(F)
            F = np.clip(self._ratio((self._strength(N) * self.aS).sum(axis=1), -(self.M + (N * self.aN).sum(axis=1))), 0.05, BAD)
        return np.where(self._safe(C) & self.ok, F, BAD)

    def janbu(self, steps: int = 15, corrected: bool = True):
        F = np.clip(self.ordinary(), 0.3, 20)
        Hx = self.H.sum(axis=1) + self.Pc
        for _ in range(steps):
            N, C = self._simple(F)
            top, bottom = (self._strength(N) * self.cos).sum(axis=1), (N * self.sin).sum(axis=1) + Hx
            fine = self.ok & (bottom > 1e-6 * self.drive) & (top > 0)
            F = np.clip(np.where(fine, top / np.where(fine, bottom, 1.0), BAD), 0.05, BAD)
        F = np.where(self._safe(C), F, BAD)
        return np.where(F < BAD, F * self.janbu_factor(), F) if corrected else F

    def janbu_factor(self):
        x, y = self.x, self.y
        dx, dy = x[:, -1] - x[:, 0], y[:, -1] - y[:, 0]
        chord = np.maximum(np.hypot(dx, dy), 1e-9)
        d = np.max(((x - x[:, :1]) * dy[:, None] - (y - y[:, :1]) * dx[:, None]) / chord[:, None], axis=1)
        L = self.L
        frictional = (L * (self.t > 0)).sum(axis=1) > 0.02 * L.sum(axis=1)
        cohesive = (L * (self.c > 0)).sum(axis=1) > 0.02 * L.sum(axis=1)
        b1 = np.where(~frictional, 0.69, np.where(cohesive, 0.5, 0.31))
        r = d / chord
        return 1 + b1 * (r - 1.4 * r * r)

    def _march(self, F, lam, f):
        """
        Side forces E, base normal N and both residuals for given F and side force ratio.  Vertical and
        horizontal equilibrium of a slice give E(right) = a·E(left) + b, so all slices are solved at once.
        """
        F, lam = F[:, None], lam[:, None]
        fl, fr = f[:, :-1], f[:, 1:]
        s0 = (self.c - self.u * self.t) * self.L / F
        A, C = self.sin - self.t * self.cos / F, self.cos + self.t * self.sin / F
        G = C + lam * fr * A
        G = np.where(np.abs(G) < 0.05, 0.05, G)
        B0, D0 = s0 * self.cos - self.H, s0 * self.sin - self.V
        a = 1 - A * lam * (fr - fl) / G
        b = B0 - A * (lam * fr * B0 - D0) / G
        p = np.cumprod(np.maximum(a, 0.05), axis=1)
        E = p * np.cumsum(b / p, axis=1)
        left = np.concatenate([np.zeros((len(E), 1)), E[:, :-1]], axis=1)
        N = (lam * fr * (B0 + left) - D0 - lam * fl * left) / G
        S = s0 + N * self.t / F
        moment = self.M + (N * self.aN).sum(axis=1) + (S * self.aS).sum(axis=1)
        return E, N, S, E[:, -1] - self.Pc, moment, G

    def rigorous(self, half_sine: bool = False, start: Optional[np.ndarray] = None, lam0=None, steps: int = 12, full: bool = False):
        """Spencer (constant side force ratio) or Morgenstern-Price (half-sine): Newton iteration on F and lambda."""
        if half_sine:
            f = np.sin(np.pi * (self.x - self.x[:, :1]) / np.maximum(self.x[:, -1:] - self.x[:, :1], 1e-9))
        else:
            f = np.ones_like(self.x)
        F = np.clip(self.bishop(6) if start is None else start, 0.2, 15.0)
        lam = np.full(len(F), 0.25) if lam0 is None else np.array(lam0, float)
        arm = np.maximum(np.abs(self.aS).max(axis=1), 1e-9)
        for _ in range(steps):
            *_, rf, rm, _ = self._march(F, lam, f)
            rf, rm = rf / self.drive, rm / (self.drive * arm)
            hF, hl = 1e-4 * F, 1e-4
            *_, f1, m1, _ = self._march(F + hF, lam, f)
            *_, f2, m2, _ = self._march(F, lam + hl, f)
            a, b = (f1 / self.drive - rf) / hF, (f2 / self.drive - rf) / hl
            c, d = (m1 / (self.drive * arm) - rm) / hF, (m2 / (self.drive * arm) - rm) / hl
            det = a * d - b * c
            det = np.where(np.abs(det) < 1e-12, 1e-12, det)
            dF, dl = np.nan_to_num(-(d * rf - b * rm) / det), np.nan_to_num(-(a * rm - c * rf) / det)
            F = np.clip(F + np.clip(dF, -0.35 * F, 0.5 * F), 0.05, 60.0)
            lam = np.clip(lam + np.clip(dl, -0.4, 0.4), -2.0, 2.0)
        E, N, S, rf, rm, G = self._march(F, lam, f)
        good = (np.abs(rf) < 2e-4 * self.drive) & (np.abs(rm) < 2e-4 * self.drive * arm) & (G.min(axis=1) > 0.051) & self.ok & (np.abs(lam) < 1.99)
        circle = np.abs(self.aN).max(axis=1) < 1e-3 * arm
        ref = self.bishop(12)
        if not self.free:  # on a circle a true solution is close to Bishop; other roots of the equations are false
            good &= (F > 0.8 * ref) & (F < 1.25 * ref)
        # Undrained soil on the whole circle: the moment equation alone gives FS, whatever the side forces are
        clay = self.ok & ~good & (self.t.max(axis=1) == 0) & circle
        if clay.any():
            F = np.where(clay, ref, F)
        lam = np.where(good, lam, math.nan if full else 0.25)
        F = np.where(good | clay, F, BAD)
        return (F, lam, E, N, S, f) if full else (F, lam)

    def solve(self, method: str, **kw):
        if method in ("spencer", "mp"):
            return self.settle(method == "mp")[0] if len(self.x) == 1 else self.rigorous(method == "mp", **kw)[0]
        return getattr(self, method)()

    def settle(self, half_sine: bool = False):
        """One surface: try several starting points until the iteration converges."""
        for lam0 in (0.25, 0.0, 0.6, -0.2, 1.0):
            got = self.rigorous(half_sine, lam0=np.full(len(self.x), lam0), steps=25, full=True)
            if got[0][0] < BAD and math.isfinite(got[1][0]):
                break
        return got

    def thrust_line(self, E, lam, f, i: int = 0):
        """Height of the side forces, from the moments on each slice about the middle of its base."""
        yE, out = self.y[i, 0], [self.y[i, 0]]
        e = np.concatenate([[0.0], E[i]])
        for j in range(E.shape[1]):
            x0, x1, xm, ym = self.x[i, j], self.x[i, j + 1], self.xm[i, j], self.ym[i, j]
            m = -(yE - ym) * e[j] + (x0 - xm) * lam[i] * f[i, j] * e[j] - (x1 - xm) * lam[i] * f[i, j + 1] * e[j + 1]
            m += (self.yk[i, j] - ym) * self.kW[i, j] - (self.yp[i, j] - ym) * self.P[i, j]
            yE = ym - m / e[j + 1] if e[j + 1] > 0.02 * max(E[i].max(), 1e-9) else math.nan
            out.append(yE)
            if math.isnan(yE):
                yE = self.y[i, j + 1] + (self.yg[i, j] - self.ym[i, j]) / 3
        return np.array(out)


# ---------------------------------------------------------------------------
# Search
# ---------------------------------------------------------------------------
N_SEARCH, N_FINAL = 30, 120


def _bounds(s: Section, wide: float = 1.0) -> Tuple[float, float, float, float]:
    under = max(0.0, -s.floor)
    front = min([0.0] + [q[0] for q in s.under])
    back = max([s.crest] + [q[0] for q in s.under])
    xl0 = max(s.gx[0], front - wide * (1.2 * s.H + 1.6 * under))
    xr1 = min(s.gx[-1], back + wide * (1.6 * s.H + 1.6 * under + s.crack))
    if s.kind == "wall":
        return xl0, front - (1e-3 if s.under else 0.0), back + 2 * STEP + 1e-3, xr1  # without a buried base the surface may start at the toe
    top = s.crest - 0.35 * (s.crest - s.gx[0]) if s.kind == "points" else 0.6 * s.crest
    return xl0, max(top, 1e-3), 0.3 * s.crest, xr1


def _circles(s: Section, p, n: int) -> Slices:
    x, y, cx, cy, R, ok = circle_edges(s, p[:, 0], p[:, 1], p[:, 2], n)
    sl = Slices(s, x, y, cx, cy, ok)
    sl.R = R
    return sl


def _pick(p, F, k: int, gap) -> np.ndarray:
    """The k lowest surfaces that are not neighbours of each other."""
    out: List[int] = []
    for i in np.argsort(F)[:400]:
        if F[i] >= BAD:
            break
        if all(np.any(np.abs(p[i] - p[j]) > gap) for j in out):
            out.append(int(i))
        if len(out) == k:
            break
    return p[out]


def coarse(s: Section, wide: float = 1.0):
    a, b, c, d = _bounds(s, wide)
    # closer together near the toe and the crest
    left = np.concatenate([a + (min(0.0, b) - a) * np.linspace(0, 1, 11) ** 0.7, np.linspace(0, b, 6)[1:]]) if b > 0 else a + (b - a) * np.linspace(0, 1, 13) ** 0.7
    right = np.concatenate([np.linspace(c, s.crest, 5)[:-1], s.crest + (d - s.crest) * np.linspace(0, 1, 13) ** 1.4]) if c < s.crest else c + (d - c) * np.linspace(0, 1, 15) ** 1.4
    depth = np.linspace(0, 1, 10)
    p = np.stack([v.ravel() for v in np.meshgrid(left, right, depth, indexing="ij")], axis=1)
    p = p[p[:, 1] - p[:, 0] > 0.05 * s.H]
    return p, _circles(s, p, N_SEARCH).bishop(8), np.array([(b - a) / 10, (d - c) / 10, 0.12]), (a, b, c, d)


def refine(s: Section, method: str, seeds, step, box, rounds: int = 9) -> Tuple[float, np.ndarray]:
    a, b, c, d = box
    offs = np.stack([v.ravel() for v in np.meshgrid(*[np.array([-1.0, 0.0, 1.0])] * 3, indexing="ij")], axis=1)
    p, step = np.atleast_2d(seeds).copy(), np.array(step, float)
    best = np.full(len(p), BAD)
    for k in range(rounds):
        q = (p[:, None, :] + offs[None] * step).reshape(-1, 3)
        q[:, 0], q[:, 1], q[:, 2] = np.clip(q[:, 0], a, b), np.clip(q[:, 1], c, d), np.clip(q[:, 2], 0, 1)
        F = _circles(s, q, N_SEARCH).solve(method).reshape(len(p), -1)
        i = np.argmin(F, axis=1)
        moved = F[np.arange(len(p)), i] < best - 1e-6
        best = np.minimum(best, F[np.arange(len(p)), i])
        p = np.where(moved[:, None], q.reshape(len(p), -1, 3)[np.arange(len(p)), i], p)
        step = step * (0.72 if k < 2 else 0.6)
    j = int(np.argmin(best))
    return float(best[j]), p[j]


def _smooth(s: Section, px, py, radius: float):
    """
    Convex, not too steep at the ends, and rounded: a mass cannot slide around a sharp corner without shearing
    itself.  Only a weak layer may have sharp corners; elsewhere the bend is no tighter than 0.6 times the critical circle.
    """
    dx, dy = np.diff(px, axis=1), np.diff(py, axis=1)
    g = dy / np.maximum(dx, 1e-9)
    size = np.hypot(dx, dy)
    turn = np.diff(np.arctan(g), axis=1)
    limit = 0.5 * (size[:, 1:] + size[:, :-1]) / (0.6 * radius)
    for lo, hi in s.weak:
        limit = np.where((py[:, 1:-1] > lo - 2e-3) & (py[:, 1:-1] < hi + 2e-3), MAX_TURN, limit)
    return (dx.min(axis=1) > 1e-3) & (turn.min(axis=1) > -1e-6) & ((turn - np.minimum(limit, MAX_TURN)).max(axis=1) < 1e-3) & (g[:, 0] > -1.2) & (g[:, -1] < 6.0)


def _line_ok(s: Section, px, py, radius: float):
    ok = _smooth(s, px, py, radius) & (py.min(axis=1) >= s.floor - 1e-9)
    for qx, qy in s.under:
        y = np.array([np.interp(qx, a, b) if a[0] < qx < a[-1] else BAD for a, b in zip(px, py)])
        ok &= y <= qy + 1e-6
    return ok


def _lines(s: Section, px, py, n: int, ok) -> Slices:
    x, y = line_edges(s, px, py, n)
    cx = 0.5 * (px[:, 0] + px[:, -1]) - 0.3 * (py[:, -1] - py[:, 0])
    cy = np.maximum(py[:, 0], py[:, -1]) + 0.8 * (px[:, -1] - px[:, 0])
    sl = Slices(s, x, y, cx, cy, np.broadcast_to(ok, len(px)))
    sl.free = True
    return sl


def _blocks(s: Section, box) -> Tuple[np.ndarray, np.ndarray]:
    """Three-part surfaces along the bottom of each weak layer."""
    a, b, c, d = box
    px, py = [], []
    levels = [lo + 1e-4 if lo > s.floor else s.floor for lo, hi in s.weak if lo < 0.8 * s.H]
    for y0 in levels:
        for x1 in np.linspace(a, max(b, 0.7 * s.crest), 9):
            for x2 in np.linspace(max(x1 + 0.3 * s.H, 0.2 * s.crest), d, 9):
                for toe in (0.35, 0.7):
                    for top in (1.0, 1.8):
                        # exit in front, entry behind: intersect the inclined parts with the ground
                        gl = s.ground(x1)
                        if gl <= y0 + 1e-6:
                            continue
                        xl = x1 - (gl - y0) / toe
                        for _ in range(4):
                            xl = x1 - (s.ground(xl) - y0) / toe
                        xr = x2
                        for _ in range(12):
                            xr = x2 + (s.ground(xr) - s.crack - y0) / top
                        if xl < s.gx[0] or xr > s.gx[-1] or xr <= x2 or xl >= x1:
                            continue
                        px.append([xl, x1, x2, xr])
                        py.append([s.ground(xl), y0, y0, s.ground(xr) - s.crack])
    return np.array(px).reshape(-1, 4), np.array(py).reshape(-1, 4)


def _resample(px, py, m: int):
    """m vertices: keep the corners of the surface and split its longest parts."""
    x, y = list(px), list(py)
    while len(x) < m:
        i = int(np.argmax(np.hypot(np.diff(x), np.diff(y))))
        x.insert(i + 1, 0.5 * (x[i] + x[i + 1]))
        y.insert(i + 1, 0.5 * (y[i] + y[i + 1]))
    return np.array(x), np.array(y)


def polyline_search(s: Section, circle, box, rounds: int = 60, pop: int = 90, m: int = 9):
    """Lowest Spencer FS over convex polylines: starts from the critical circle and from blocks along the layers."""
    x, y, _, _, R, _ = circle_edges(s, *[np.array([v]) for v in circle], 400)
    R = float(R[0])
    along = np.concatenate([[0], np.cumsum(np.hypot(np.diff(x[0]), np.diff(y[0])))])
    at = np.interp(np.linspace(0, along[-1], m), along, x[0])
    for qx, _ in s.under:  # a vertex at each wall corner
        at[1 + int(np.argmin(np.abs(at[1:-1] - qx)))] = qx
    at = np.sort(at)
    yy = np.interp(at, x[0], y[0])
    yy[1:-1] -= 1e-5
    starts = [(at, yy)]
    bx, by = _blocks(s, box)
    if len(bx):
        sl = _lines(s, bx, by, N_SEARCH, _line_ok(s, bx, by, R))
        F = sl.janbu(8)
        keep = np.argsort(F)[:60]
        F2 = _lines(s, bx[keep], by[keep], N_SEARCH, _line_ok(s, bx[keep], by[keep], R)).rigorous(start=np.clip(F[keep], 0.3, 15))[0]
        for i in np.argsort(F2)[:2]:
            if F2[i] < BAD:
                starts.append(_resample(bx[keep[i]], by[keep[i]], m))
    rng = np.random.default_rng(7)  # same input, same answer
    P = np.array([v[0] for v in starts]), np.array([v[1] for v in starts])
    F, lam = _lines(s, *P, N_SEARCH, _line_ok(s, *P, R)).rigorous()
    if F.min() >= BAD:
        return None
    keep = 6
    for k in range(rounds):
        size = s.H * 0.22 * 0.93 ** k + 0.002 * s.H
        par = rng.integers(0, len(F), pop)
        px, py = P[0][par].copy(), P[1][par].copy()
        rows = np.arange(pop)
        for turn in range(1 + int(k % 3 == 2)):
            v = rng.integers(0, m, pop)
            px[rows, v] += rng.normal(0, size, pop)
            py[rows, v] += rng.normal(0, 0.6 * size, pop) * (rng.random(pop) < 0.8)
        px[:, 0], px[:, -1] = np.clip(px[:, 0], s.gx[0], None), np.clip(px[:, -1], None, s.gx[-1])
        if s.kind == "wall":
            px[:, 0], px[:, -1] = np.minimum(px[:, 0], box[1]), np.maximum(px[:, -1], box[2])
        py = np.maximum(py, s.floor)
        py[:, 0], py[:, -1] = s.ground(px[:, 0]), s.ground(px[:, -1]) - s.crack
        ok = _line_ok(s, px, py, R)
        if not ok.any():
            continue
        px, py, par = px[ok], py[ok], par[ok]
        f, l = _lines(s, px, py, N_SEARCH, np.ones(len(px), bool)).rigorous(start=np.minimum(F[par], 15), lam0=lam[par], steps=5)
        F, lam = np.concatenate([F, f]), np.concatenate([lam, l])
        P = np.concatenate([P[0], px]), np.concatenate([P[1], py])
        i = np.argsort(F)[:keep]
        F, lam, P = F[i], lam[i], (P[0][i], P[1][i])
    return P[0][0], P[1][0]


def find(s: Section, methods: Sequence[str], polyline: bool = True) -> Dict[str, Any]:
    """Lowest FS by each method, each on its own critical circle."""
    p, F, step, box = coarse(s)
    if not (F < BAD).any():
        raise InputError("No slip surface with a sliding tendency was found. Check the geometry, the soil layers and the depth limits.")
    seeds = _pick(p, F, 5, 1.5 * step)
    out: Dict[str, Any] = {"grid": (p, F), "box": box, "circles": {}}
    first, best = refine(s, "bishop", seeds, step, box)
    near = np.vstack([best[None], seeds[:2]])
    for m in methods:
        if m == "bishop":
            out["circles"][m] = best
        else:
            v, q = refine(s, m, near, 0.5 * step, box, 8)
            out["circles"][m] = q if v < BAD else best
    # every method tries the circles found by the others, on fine slices: a circle that just touches a strong layer changes there
    found = np.array(list(out["circles"].values()))
    batch = _circles(s, found, N_FINAL)
    for m in methods:
        F = batch.solve(m)
        if F.min() < F[list(out["circles"]).index(m)] - 1e-6:
            out["circles"][m] = found[int(np.argmin(F))]
    if polyline and s.weak:
        line = polyline_search(s, out["circles"].get("spencer", best), box)
        if line is not None:
            out["line"] = line
    return out


def critical_circle(s: Section) -> Tuple[float, Slices, str]:
    """Lowest FS by Bishop, with Spencer on the same circle; a quick search for the wall tools."""
    p, F, step, box = coarse(s)
    if not (F < BAD).any():
        raise InputError("No slip surface was found for overall stability. Check the geometry and the soil values.")
    _, best = refine(s, "bishop", _pick(p, F, 4, 1.5 * step), step, box)
    for n in (N_FINAL, N_SEARCH):  # a circle at the limit of a method may solve only with the slices of the search
        sl = _circles(s, best[None], n)
        fs = {m: float(sl.solve(m)[0]) for m in ("bishop", "spencer")}
        m = min(fs, key=fs.get)
        if fs[m] < BAD:
            return fs[m], sl, m
    raise InputError("No slip surface was found for overall stability. Check the geometry and the soil values.")


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------
def _list(r: Reader, key: str, label: str, kind: str, **kw) -> List[float]:
    raw = r.data.get(key)
    parts = raw if isinstance(raw, (list, tuple)) else str("" if raw is None else raw).replace(";", ",").replace("\n", ",").split(",")
    parts = [p for p in parts if str(p).strip()]
    if len(parts) > 40:
        raise InputError(f"{label}: at most 40 values.")
    row = Reader({str(i): (p.strip() if isinstance(p, str) else p) for i, p in enumerate(parts)}, r.units)
    return [row.num(str(i), f"{label}, value {i + 1}", kind, **kw) for i in range(len(parts))]


def _layers(r: Reader) -> List[Layer]:
    rows = [x for x in (r.data.get("layers") or []) if isinstance(x, dict)]
    if not rows:
        raise InputError("Enter at least one soil layer.")
    out, top = [], 0.0
    for i, row in enumerate(rows, 1):
        q = Reader(row, r.units)
        n = f"Layer {i}"
        drained = str(row.get("type") or "D").strip().upper() != "U"
        bot = q.num("bottom", f"{n} bottom depth", "length", positive=True)
        if bot <= top:
            raise InputError(f"{n}: the bottom depth must be greater than that of the layer above.")
        gamma = q.num("gamma", f"{n} unit weight", "gamma", lo=8, hi=30)
        phi = q.num("phi", f"{n} friction angle", "angle", 0, lo=0, hi=50) if drained else 0.0
        c = q.num("c", f"{n} cohesion c'", "stress", 0, lo=0) if drained else 0.0
        su = 0.0 if drained else q.num("su", f"{n} Su", "stress", positive=True)
        if drained and phi <= 0 and c <= 0:
            raise InputError(f"{n}: enter φ' or c'.")
        out.append(Layer(str(row.get("code") or n)[:12], drained, top, bot, gamma, phi, c, su))
        top = bot
    return out


def _section(r: Reader, rep: Report) -> Tuple[Section, Dict[str, Any]]:
    us = r.units
    f = lambda v, k="length": gc.show_text(v, k, us)
    kind = r.choice("geometry", "Ground", ["slope", "wall", "points"], "slope")
    layers = _layers(r)
    info: Dict[str, Any] = {}
    under: List[Tuple[float, float]] = []
    if kind == "points":
        x, y = _list(r, "ground_x", "Ground x", "length"), _list(r, "ground_y", "Ground elevation", "length")
        if len(x) != len(y) or len(x) < 3:
            raise InputError("Enter the same number of x values and elevations for the ground, at least 3 points.")
        if any(b < a - 1e-9 for a, b in zip(x[:-1], x[1:])):
            raise InputError("List the ground points from left to right.")
        if y[-1] <= y[0]:
            raise InputError("The high side must be on the right: list the ground points from the toe to the crest.")
        for i in range(1, len(x)):  # a vertical face becomes a very steep one
            if x[i] <= x[i - 1]:
                x[i] = x[i - 1] + STEP
        x, y = np.array(x), np.array(y)
        H = float(y.max() - y.min())
        base = float(y.min())
        info["shift"] = (0.0, base)
        y = y - base
        crest = float(x[int(np.argmax(y >= y.max() - 1e-6))])
        origin = float(x[max(0, int(np.argmax(y > y[0] + 0.02 * H)) - 1)])
        info["shift"] = (origin, base)
        x, crest = x - origin, crest - origin
        rep.input("Ground points", ", ".join(f"({gc.show(a + origin, 'length', us)}, {gc.show(b + base, 'length', us)})" for a, b in zip(x, y)), "text")
        pad = 4 * H + 2 * (layers[-1].bot)
        gx, gy = np.concatenate([[x[0] - pad], x, [x[-1] + pad]]), np.concatenate([[y[0]], y, [y[-1]]])
        back = 0.0
    else:
        H = r.num("height", "Height H", "length", positive=True, hi=200)
        back = r.num("back_slope", "Ground slope behind the crest", "angle", 0, lo=0, hi=40)
        far = 4 * H + 2 * layers[-1].bot
        rep.input("Height H", H, "length")
        if kind == "slope":
            ratio = r.num("slope_ratio", "Slope, horizontal to 1 vertical", "factor", 2, lo=0.05, hi=20)
            crest = ratio * H
            gx, gy = np.array([-far, 0.0, crest, crest + far]), np.array([0.0, 0.0, H, H + far * math.tan(math.radians(back))])
            rep.input("Slope", f"{ratio:g}H : 1V ({math.degrees(math.atan(1 / ratio)):.1f}°)", "text")
            info["beta"] = math.atan(1 / ratio)
        else:
            D = r.num("wall_depth", "Depth of the wall bottom below the ground in front", "length", lo=0)
            front, heel = r.num("base_front", "Base in front of the wall face", "length", 0, lo=0), r.num("base_back", "Base behind the wall face", "length", 0, lo=0)
            crest = STEP
            gx, gy = np.array([-far, 0.0, STEP, far]), np.array([0.0, 0.0, H, H + far * math.tan(math.radians(back))])
            under = [(-front - 1e-4, -D), (heel + 2e-4, -D)]
            info.update(D=D, front=front, heel=heel)
            rep.input("Wall bottom below the ground in front", D, "length")
            if front or heel:
                rep.input("Wall base in front of / behind the face", f"{f(front)} / {f(heel)}", "text")
        if back:
            rep.input("Ground slope behind the crest", back, "angle")
    limit = r.num("limit_depth", "Depth limit of the slip surface", "length", layers[-1].bot, positive=True)
    if limit > layers[-1].bot + 1e-6:
        rep.warnings.append("The depth limit is below the last soil layer; that layer was extended downwards.")
    need = H + (info.get("D") or 0.0)
    if limit < need - 1e-6:
        raise InputError(f"The soil layers and the depth limit must reach at least {f(need)} below the crest.")
    if kind == "wall" and limit < need + 0.02 * H:
        raise InputError("Enter soil layers below the wall bottom: the slip surface passes under the wall.")

    s = Section(kind, gx, gy, H, crest, layers, H - limit, under)
    # -- water
    water = r.choice("water", "Water", ["none", "levels", "points", "ru"], "none")
    if water == "ru":
        s.ru = r.num("ru", "Pore pressure ratio ru", "coef", lo=0, hi=0.9)
        rep.input("Pore pressure ratio ru", s.ru, "coef")
    elif water == "points":
        x, y = _list(r, "water_x", "Water x", "length"), _list(r, "water_y", "Water elevation", "length")
        if len(x) != len(y) or len(x) < 2 or any(b <= a for a, b in zip(x[:-1], x[1:])):
            raise InputError("Enter the same number of x values and elevations for the water line, from left to right, at least 2 points.")
        dx, dy = info.get("shift", (0.0, 0.0))
        s.wx, s.wy, s.pool_to = np.array(x) - dx, np.array(y) - dy, math.inf
        rep.input("Water line", f"{len(x)} points", "text")
    elif water == "levels":
        dw = r.num("water_depth", "Water depth behind the crest", "length", lo=0)
        front = r.num("water_front", "Water depth in front of the toe", "length", 0)
        lo = -front
        if lo > H - dw + 1e-9:
            raise InputError("The water in front must not be higher than the water behind.")
        face = float(np.interp(lo, gy[1:3], gx[1:3])) if lo > 0 and kind != "points" else 0.0
        if kind == "points":
            up = np.nonzero(s.gy >= max(lo, s.gy[1]) + 1e-9)[0]
            j = int(up[0]) if len(up) else 1
            face = float(np.interp(max(lo, 0), s.gy[j - 1:j + 1], s.gx[j - 1:j + 1])) if lo > 0 else 0.0
        if kind == "wall":
            s.wx, s.wy, s.pool_to = np.array([-1e6, 0.0, STEP, 1e6]), np.array([lo, lo, H - dw, H - dw]), 0.0
        else:
            at = s.crest + r.num("water_distance", "Distance of that level behind the crest", "length", H, lo=0)
            s.wx, s.wy, s.pool_to = np.array([-1e6, face, max(at, face + STEP), 1e6]), np.array([lo, lo, H - dw, H - dw]), face
        rep.input("Water depth behind the crest / in front of the toe", f"{f(dw)} / {f(front)}", "text")
        info["pool"] = max(lo, 0.0)
    if s.wx is None and not s.ru:
        rep.input("Water", "None", "text")
    # -- loads
    s.q = r.num("surcharge_q", "Surcharge q", "stress", 0, lo=0)
    if s.q:
        a = r.num("surcharge_from", "Distance from the crest to the surcharge", "length", 0, lo=0)
        w = r.opt("surcharge_width", "Surcharge width", "length", positive=True)
        s.q_from, s.q_to = s.crest + a, s.crest + a + w if w else 1e9
        rep.input("Surcharge q", s.q, "stress")
        rep.input("Surcharge position", f"From {f(a)} behind the crest, " + (f"{f(w)} wide" if w else "no end"), "text")
    s.crack = r.num("crack_depth", "Tension crack depth", "length", 0, lo=0, hi=0.6 * H)
    s.crack_water = s.crack > 0 and r.choice("crack_water", "Water in the crack", ["no", "yes"], "no") == "yes"
    if s.crack:
        rep.input("Tension crack", f"{f(s.crack)} deep, {'full of water' if s.crack_water else 'dry'}", "text")
    s.min_depth = r.num("min_depth", "Smallest slip depth", "length", 0.1 * H, lo=0, hi=H)
    _read_anchors(r, rep, s)
    return s, info


def _read_anchors(r: Reader, rep: Report, s: Section) -> None:
    if r.choice("anchors", "Ground anchors", ["none", "yes"], "none") == "none":
        return
    d = _list(r, "anchor_depths", "Anchor depth", "length", lo=0)
    if not d:
        raise InputError("Enter the depth of each anchor level below the crest, for example 2, 5, 8.")
    if len(d) > 12:
        raise InputError("At most 12 anchor levels are supported.")
    if max(d) > s.H - 0.1:
        raise InputError("The anchors must be above the toe.")

    def each(key, label, kind):
        v = _list(r, key, label, kind, positive=True)
        if len(v) not in (1, len(d)):
            raise InputError(f"{label}: enter one value, or one for each of the {len(d)} levels.")
        return v * len(d) if len(v) == 1 else v

    load, free, bond = each("anchor_load", "Anchor design load", "force"), each("anchor_free", "Free length", "length"), each("anchor_bond", "Bond length", "length")
    inc = math.radians(r.num("anchor_inclination", "Anchor inclination", "angle", 15, lo=0, hi=60))
    gap = r.num("anchor_spacing", "Horizontal anchor spacing", "length", positive=True)
    on = np.nonzero(np.diff(s.gy) > 0)[0]
    for z, P, lf, lb in zip(d, load, free, bond):
        y = s.H - z
        j = next((i for i in on if s.gy[i] <= y <= s.gy[i + 1]), on[0])
        x = float(s.gx[j] + (y - s.gy[j]) / (s.gy[j + 1] - s.gy[j]) * (s.gx[j + 1] - s.gx[j]))
        s.anchors.append(dict(x=x, y=y, T=P / gap, free=lf, bond=lb, inc=inc, P=P, z=z))
    show = lambda v, k: ", ".join(str(gc.show(a, k, r.units)) for a in v) + " " + gc.unit_label(k, r.units)
    rep.input("Anchor depths below the crest", show(d, "length"), "text")
    rep.input("Anchor design loads", show(load, "force"), "text")
    rep.input("Free / bond lengths", f"{show(free, 'length')} / {show(bond, 'length')}", "text")
    rep.input("Anchor spacing / inclination", f"{gc.show_text(gap, 'length', r.units)} / {math.degrees(inc):g}°", "text")


# ---------------------------------------------------------------------------
# Analysis
# ---------------------------------------------------------------------------
def _with_kh(s: Section, kh: float) -> Section:
    from dataclasses import replace

    return replace(s, kh=kh)


def _solve_case(s: Section, r: Reader, info: Dict[str, Any]) -> Dict[str, Any]:
    """Search (or one circle), then every method on fine slices."""
    out: Dict[str, Any] = {"s": s, "fs": {}, "own": {}}
    if info.get("circle"):
        xc, yc, R = info["circle"]
        sl = one_circle(s, xc, yc, R, N_FINAL)
        out["crit"], out["search"] = sl, None
        for m in METHODS:
            v = float(sl.solve(m)[0])
            out["fs"][m] = v if v < BAD else math.nan
            out["own"][m] = sl
    else:
        got = find(s, list(METHODS), info["polyline"])
        out["search"] = got
        for m, p in got["circles"].items():
            sl = _circles(s, p[None], N_FINAL)
            v = float(sl.solve(m)[0])
            out["fs"][m], out["own"][m] = (v if v < BAD else math.nan), sl
        out["crit"] = out["own"]["spencer" if math.isfinite(out["fs"]["spencer"]) else "bishop"]
        if "line" in got:
            sl = _lines(s, got["line"][0][None], got["line"][1][None], N_FINAL, True)
            v = float(sl.solve("spencer")[0])
            if v < BAD:
                out["line"], out["line_fs"] = sl, v
    out["same"] = {m: float(out["crit"].solve(m)[0]) for m in METHODS}
    return out


def one_circle(s: Section, xc: float, yc: float, R: float, n: int) -> Slices:
    x = np.linspace(max(xc - R, s.gx[0]) + 1e-6, min(xc + R, s.gx[-1]) - 1e-6, 4001)
    y = yc - np.sqrt(np.maximum(R * R - (x - xc) ** 2, 0))
    inside = np.nonzero((y < s.ground(x) - 1e-9) & (y < yc))[0]
    if len(inside) < 3:
        raise InputError("This circle does not cut the ground. Check its center and radius (x from the toe, elevation from the toe).")
    # the part under the slope: the longest run below the ground
    runs = np.split(inside, np.nonzero(np.diff(inside) > 1)[0] + 1)
    run = max(runs, key=len)
    below = lambda v: s.ground(v) - (yc - math.sqrt(max(R * R - (v - xc) ** 2, 0)))

    def end(a, b):  # a outside, b inside
        for _ in range(50):
            m = 0.5 * (a + b)
            a, b = (a, m) if below(m) > 0 else (m, b)
        return b

    xl = end(x[run[0] - 1], x[run[0]]) if run[0] else x[0]
    xr = end(x[run[-1] + 1], x[run[-1]]) if run[-1] + 1 < len(x) else x[-1]
    if s.crack:
        deep = [v for v in np.linspace(xl, xr, 2001) if below(v) >= s.crack]
        if not deep:
            raise InputError("The tension crack is deeper than this circle.")
        xr = float(deep[-1])
    e = _edges(s, np.array([xl]), np.array([xr]), n)
    yy = np.maximum(yc - np.sqrt(np.maximum(R * R - (e - xc) ** 2, 0)), s.floor)
    sl = Slices(s, e, yy, np.array([xc]), np.array([yc]), np.array([True]))
    sl.ok = np.array([True])
    sl.R = np.array([R])
    return sl


def _decide(case, choice: str) -> Tuple[float, str]:
    fs = case["fs"]
    if choice != "auto":
        if not math.isfinite(fs[choice]):
            raise InputError(f"{METHODS[choice][0]} has no solution for the critical surface. Choose another method.")
        return fs[choice], choice
    have = {m: fs[m] for m in DECIDES if math.isfinite(fs[m])}
    if not have:
        raise InputError("No method converged on the critical surface. Check the input, or add a tension crack.")
    m = min(have, key=have.get)
    v = have[m]
    if case.get("line_fs", BAD) < v:
        return case["line_fs"], "line"
    return v, m


def yield_kh(s: Section, case) -> float:
    """kh that brings the lowest Spencer FS to 1.0, searching a new critical circle for each kh."""
    seeds = np.vstack([case["search"]["circles"]["spencer"][None], case["search"]["circles"]["bishop"][None]])
    box = case["search"]["box"]
    step = np.array([(box[1] - box[0]) / 14, (box[3] - box[2]) / 14, 0.1])
    lo, f_lo, hi = 0.0, case["fs"]["spencer"], None
    if not f_lo > 1:
        return 0.0
    k = 0.1
    for _ in range(9):
        v, p = refine(_with_kh(s, k), "spencer", seeds, step, box, 6)
        seeds = np.vstack([seeds[:1], p[None]])
        if v > 1:
            lo, f_lo = k, v
            k = 0.5 * (lo + hi[0]) if hi and hi[0] - lo > 0.1 else (lo + (hi[0] - lo) * (f_lo - 1) / (f_lo - hi[1]) if hi else k * 2)
        else:
            hi = (k, v)
            k = lo + (hi[0] - lo) * (f_lo - 1) / max(f_lo - v, 1e-9)
        if k > 1.5:
            return 1.5
        if abs(v - 1) < 0.004:
            return lo if v > 1 else hi[0]
    return k


def analyse(data: Dict[str, Any]) -> Report:
    r = Reader(data)
    us = r.units
    rep = Report("slope-stability", "Slope and Overall Stability", us)
    f = lambda v, k="length": gc.show_text(v, k, us)
    s, info = _section(r, rep)
    choice = r.choice("method", "Deciding method", ["auto", *METHODS], "auto")
    surface = r.choice("surface", "Slip surface", ["search", "own"], "search")
    info["polyline"] = surface == "search"
    if surface == "own":
        dx, dy = info.get("shift", (0.0, 0.0))
        info["circle"] = (r.num("circle_x", "Circle center x", "length") - dx, r.num("circle_y", "Circle center elevation", "length") - dy, r.num("circle_r", "Circle radius", "length", positive=True))
    cond = r.choice("condition", "Condition", ["permanent", "temporary", "own"], "permanent")
    need = {"permanent": 1.5, "temporary": 1.3}.get(cond) or r.num("fs_required", "Required FS", "factor", 1.5, lo=1, hi=5)
    kh = r.num("kh", "Seismic coefficient kh", "coef", 0, lo=0, hi=0.6)
    fs_eq = r.num("fs_seismic", "Required seismic FS", "factor", 1.1, lo=1, hi=3) if kh else None

    for ly in s.layers:
        text = f"φ' = {ly.phi:g}°, c' = {f(ly.c, 'stress')}" if ly.drained else f"Su = {f(ly.su, 'stress')}"
        rep.input(f"Layer {ly.code}, {f(ly.top)} to {f(ly.bot)}", f"{'Drained' if ly.drained else 'Undrained'}, γ = {f(ly.gamma, 'gamma')}, {text}", "text")
    rep.input("Depth limit of the slip surface, below the crest", s.H - s.floor, "length")

    case = _solve_case(s, r, info)
    F, by = _decide(case, choice)
    name = "Spencer, polyline surface" if by == "line" else METHODS[by][0]
    what = "Overall stability" if s.kind == "wall" else "Slope stability"
    rep.check(f"{what}, FS", F, need, detail=f"{name}; lowest of the methods that count" if choice == "auto" else name)
    eq = None
    if kh:
        eq = _solve_case(_with_kh(s, kh), r, info)
        Fe, bye = _decide(eq, choice)
        rep.check(f"{what} in an earthquake, FS", Fe, fs_eq, detail=f"kh = {kh:g}; {'Spencer, polyline surface' if bye == 'line' else METHODS[bye][0]}")
        rep.input("Seismic coefficient kh", kh, "coef")
        if surface != "own":
            ky = yield_kh(s, case)
            rep.raw["ky"] = ky
            rep.value("Yield coefficient ky", f"{'≥ ' if ky >= 1.5 else ''}{ky:.3f}", "text", "The kh that brings FS down to 1.0 (Spencer, circles)")
        rep.raw.update(FS_seismic=Fe, seismic=eq)

    crit = case["line"] if by == "line" else case["own"][by]
    _values(rep, s, info, case, crit, by)
    _tables(rep, s, case, eq, crit)
    _judge(rep, s, info, case, crit, by, need)

    _draw_section(rep, s, info, case, crit, by, F)
    _draw_methods(rep, case, eq, need, fs_eq)
    _draw_base(rep, s, crit)

    rep.rule("Slope, long-term", "FS ≥ 1.5", "UFC 3-220-10 §7-8, Table 7-2 (USACE, dams)", False) if cond == "permanent" else rep.rule(
        "Temporary or end of construction", "FS ≥ 1.3", "UFC 3-220-10 Table 7-2; FHWA GEC-4 §5.8.3", False) if cond == "temporary" else rep.rule("Required FS", f"FS ≥ {need:g}", "Your own value", False)
    if s.kind == "wall":
        rep.rule("Overall stability of walls", "Check slip surfaces under the wall and behind the anchors; FS 1.3, or 1.5 where critical", "UFC 3-220-20 (2025) §4-5.1.5; FHWA GEC-4 §5.8.3", False)
    if kh:
        rep.rule("Earthquake", "kh = half of the peak ground acceleration, FS ≥ 1.1", "FHWA GEC-4 §5.10.3.1", False)
        rep.notes.append("Caltrans (December 2025) uses kh = 1/3 of the peak ground acceleration with FS 1.1, or 1/2 with FS 1.0, and a displacement analysis where 5 in of movement is not acceptable.")
    rep.notes += [
        "The FS values 1.5 and 1.3 come from guidance for dams and anchored walls. IBC 2024 gives no FS for slopes: the city or county often does.",
        "Drained (D) layers use c', φ' and water pressure. Undrained (U) layers use Su, without water pressure. Check the short-term and the long-term case separately.",
        "The slip surface is as wide as the slope is long (plane strain). FS divides the strength of all layers by the same value.",
        "Water pressure is taken from the depth below the water line (piezometric line). Seepage upwards or downwards changes it.",
        "Not covered: rapid drawdown, liquefied soil, progressive failure in brittle clay, rock joints, reinforcement other than anchors.",
        "UFC 3-220-10 §7-6.7: check the final result with a second program on the same slip surface. The two should agree within about 1%.",
    ]
    rep.notes.append("A thin weak layer was found, so surfaces of straight parts were searched as well as circles." if s.weak and surface == "search"
                     else "Slip surfaces are circles, cut off at the depth limit. Surfaces of straight parts are searched only where a thin layer is clearly weaker than the one above.")
    if s.kind == "wall":
        rep.notes.append("This is overall stability only: the slip surface passes below the wall. Toe kick-out, basal heave, bending and supports of the wall are checked on the Deep Excavation and Retaining Wall pages. The wall itself is given the weight of the soil.")
    if s.anchors:
        rep.notes.append("Anchors: full design load where the slip surface crosses the free length, a proportional share in the bond length, none behind it. The load is not divided by FS.")
    rep.refs += ["slope-methods", "slope-search", "slope-water-earthquake", "slope-required-fs"] + (["ground-anchor"] if s.anchors else [])
    rep.raw.update(FS=F, by=by, case=case, section=s, crit=crit)
    return rep


def _values(rep: Report, s: Section, info, case, crit: Slices, by: str) -> None:
    dx, dy = info.get("shift", (0.0, 0.0))
    us = rep.units
    f = lambda v, k="length": gc.show_text(v, k, us)
    if by != "line":
        rep.value("Critical circle, center (x, elevation)", f"{gc.show(float(crit.cx[0]) + dx, 'length', us)}, {f(float(crit.cy[0]) + dy)}", "text", "From the toe" if s.kind != "points" else "In your coordinates")
        rep.value("Critical circle, radius", float(crit.R[0]), "length")
    rep.value("Slip surface starts / ends at", f"{gc.show(float(crit.x[0, 0]) + dx, 'length', us)} / {f(float(crit.x[0, -1]) + dx)}", "text", "x from the toe" if s.kind != "points" else "x in your coordinates")
    rep.value("Greatest depth of the sliding mass", float(crit.depth.max()), "length")
    rep.value("Weight of the sliding mass", float(crit.W.sum()), "force_m")
    if "line_fs" in case:
        rep.value("FS, polyline surface", case["line_fs"], "factor", "Spencer; can follow a weak layer")
    if s.anchors:
        rep.value("Anchor load that counts", float(crit.anchor[0]), "force_m", f"Of {f(sum(a['T'] for a in s.anchors), 'force_m')} installed")
    if s.kind == "slope":
        face = [ly for ly in s.layers if ly.top < s.H - 1e-9 and ly.drained]
        if face:
            z, b = max(s.min_depth, 0.05), info["beta"]
            rows = []
            for ly in face:
                coh = ly.c / (ly.gamma * z * math.sin(b) * math.cos(b))
                t = math.tan(math.radians(ly.phi)) / math.tan(b)
                rows.append([ly.code, coh + t, coh + t * max(0.0, 1 - GAMMA_W / ly.gamma)])
            rep.table("Shallow slide along the face", [("Layer", "text"), ("FS, dry", "factor"), ("FS, seepage along the face", "factor")], rows,
                      note=f"Infinite slope, slide {f(z)} deep, drained layers on the face.")
            info["face"] = rows


def _tables(rep: Report, s: Section, case, eq, crit: Slices) -> None:
    cols = [("Method", "text"), ("FS, own critical circle", "factor"), ("FS, same circle for all", "factor")] + ([("FS with kh, own circle", "factor")] if eq else []) + [("What it satisfies", "text")]
    rows = []
    clean = lambda v: v if math.isfinite(v) and v < BAD else "no solution"
    for m, (name, text, _) in METHODS.items():
        rows.append([name, clean(case["fs"][m]), clean(case["same"][m])] + ([clean(eq["fs"][m])] if eq else []) + [text])
    if "line_fs" in case:
        rows.append(["Spencer, polyline", case["line_fs"], "-"] + ([eq.get("line_fs", "-")] if eq else []) + ["All equilibrium conditions; surface of straight parts."])
    rep.table("FS by method", cols, rows, note="The same circle is the critical one of Spencer. Bishop, Spencer and Morgenstern-Price should be close to each other.")
    F, lam, E, N, S, fx = crit.settle()
    if F[0] >= BAD or not math.isfinite(lam[0]):
        return
    crit.final = dict(F=float(F[0]), lam=float(lam[0]), E=E[0], N=N[0], S=S[0], f=fx)
    j = np.unique(np.linspace(0, crit.b.shape[1] - 1, 30).astype(int))
    names = [ly.code for ly in s.layers[::-1]]
    rep.table("Slices of the critical surface (Spencer)",
              [("x", "length"), ("Width", "length"), ("Layer", "text"), ("Base angle", "angle"), ("Weight", "force_m"), ("Water pressure", "stress"), ("Base normal", "force_m"), ("Base shear", "force_m"), ("Side force, uphill side", "force_m")],
              [[crit.xm[0, i], crit.b[0, i], names[crit.layer[0, i]], math.degrees(math.atan2(crit.sin[0, i], crit.cos[0, i])), crit.W[0, i], crit.u[0, i], N[0, i], S[0, i], E[0, i]] for i in j if crit.b[0, i] > 1e-4],
              note=f"{len(j)} of {crit.b.shape[1]} slices. x from the toe. Forces per unit length of slope.")


def _judge(rep: Report, s: Section, info, case, crit: Slices, by: str, need: float) -> None:
    final = getattr(crit, "final", None)
    f = lambda v, k="length": gc.show_text(v, k, rep.units)
    if final is None:
        rep.warnings.append("Spencer did not converge on the critical surface, so the forces between slices could not be checked.")
    else:
        if final["E"].min() < -0.02 * max(final["E"].max(), 1e-9):
            rep.warnings.append("There is tension between slices near the crest. Enter a tension crack to remove it (UFC 3-220-10 §7-6.7).")
        eff = final["N"] - crit.u[0] * crit.L[0]
        if (eff[crit.t[0] > 0] < -1e-6).sum() > 0.05 * len(eff):
            rep.warnings.append("The effective pressure is negative on part of the slip surface. Check the water line and the cohesion.")
    if case["search"]:
        a, b, c, d = case["search"]["box"]
        at = crit.x[0, -1]
        if at > d - 0.02 * (d - c) or crit.x[0, 0] < a + 0.02 * (b - a):
            rep.warnings.append("The critical surface reaches the edge of the searched area. A longer surface may have a lower FS.")
    if crit.y[0].min() < s.floor + 1e-3 * s.H and s.floor > -90:
        rep.notes.append(f"The critical surface touches the depth limit, {f(s.H - s.floor)} below the crest. If the soil there is not firm, add deeper layers.")
    if by == "line" and case["line_fs"] < 0.95 * min(case["fs"][m] for m in DECIDES if math.isfinite(case["fs"][m])):
        rep.warnings.append("A surface of straight parts is clearly more critical than a circle: a weak layer controls. Check its strength with care.")
    have = [case["fs"][m] for m in DECIDES if math.isfinite(case["fs"][m])]
    if len(have) > 1 and max(have) > 1.08 * min(have):
        rep.warnings.append("Bishop, Spencer and Morgenstern-Price differ by more than 8%. Look at the critical surface of each before relying on one of them.")
    low = [x for x in info.get("face", []) if x[1] < need]
    if low:
        rep.warnings.append("Shallow slide along the face: FS is " + ", ".join(f"{x[1]:.2f} dry and {x[2]:.2f} with seepage in {x[0]}" for x in low) + f". Slides shallower than {f(s.min_depth)} are left out of the search.")
    if s.kind == "slope" and info["beta"] > math.radians(53) and s.crack == 0 and any(not ly.drained or ly.c > 0 for ly in s.layers if ly.top < s.H):
        rep.warnings.append("Steep cut in cohesive soil without a tension crack: FS may be too high.")


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_section(rep: Report, s: Section, info, case, crit: Slices, by: str, F: float) -> None:
    us = rep.units
    k = gc.from_si(1.0, "length", us)
    dx, dy = info.get("shift", (0.0, 0.0))
    X, Y = (lambda v: k * (np.asarray(v) + dx)), (lambda v: k * (np.asarray(v) + dy))
    shown = [crit] + ([case["line"]] if "line" in case else [])
    ends = [a["x"] + (a["free"] + a["bond"]) * math.cos(a["inc"]) for a in s.anchors]
    x0 = min([-0.6 * s.H] + [float(c.x[0, 0]) - 0.25 * s.H for c in shown])
    x1 = max([s.crest + 0.8 * s.H] + [float(c.x[0, -1]) + 0.35 * s.H for c in shown] + [e + 0.1 * s.H for e in ends])
    low = min([-0.3 * s.H] + [float(c.y.min()) - 0.12 * s.H for c in shown] + [q[1] - 0.15 * s.H for q in s.under])
    low = max(low, s.floor - 0.12 * s.H)
    top = float(max(s.ground(np.array([x1, s.crest])))) + 0.18 * s.H
    top += 0.06 * (top - low) if s.q else 0
    fig, a = gc.new_figure(11, max(3.6, min(8.0, 10.2 * (top - low) / (x1 - x0) + 1.1)))
    xs = np.unique(np.concatenate([np.linspace(x0, x1, 400), s.gx[(s.gx > x0) & (s.gx < x1)]]))
    g = s.ground(xs)
    for i, ly in enumerate(s.layers):
        hi = top + 1 if i == 0 else s.H - ly.top
        lo = low - 1 if i == len(s.layers) - 1 else s.H - ly.bot
        a.fill_between(X(xs), Y(np.minimum(g, lo)), Y(np.minimum(g, hi)), color=gc.C_SAND if ly.drained else gc.C_CLAY, lw=0)
        if low < lo < s.gy.max():
            a.plot(X(xs), Y(np.where(g >= lo - 1e-9, lo, np.nan)), color="#a08c6c", lw=0.8)
        mid = min(hi, float(g[-1])) - 0.02 * s.H
        if mid > low + 0.06 * s.H:
            text = (f"φ'={ly.phi:g}°" + (f", c'={gc.show_text(ly.c, 'stress', us)}" if ly.c else "")) if ly.drained else f"Su={gc.show_text(ly.su, 'stress', us)}"
            thin = hi - lo < 0.07 * (top - low)
            a.text(X(x1 - 0.01 * (x1 - x0)), Y(0.5 * (hi + lo) if thin else mid), f"{ly.code}  {text}", fontsize=8.5, ha="right", va="center" if thin else "top", zorder=9, bbox=gc.label_box(alpha=0.6))
    if s.floor > low:
        a.fill_between(X([x0, x1]), Y(low - 1), Y(s.floor), color="#8b8f96", lw=0, alpha=0.55, zorder=3)
        a.text(X(x0 + 0.01 * (x1 - x0)), Y(s.floor - 0.015 * s.H), "depth limit", fontsize=8.5, va="top", zorder=8)
    if case["search"]:  # the lowest circles of the search, as a band around the critical one
        p, Fg = case["search"]["grid"]
        near = np.argsort(Fg)[:25]
        near = near[Fg[near] < 1.25 * Fg[near[0]]]
        cx, cy, *_ = circle_edges(s, p[near, 0], p[near, 1], p[near, 2], 60)
        for i in range(len(near)):
            a.plot(X(cx[i]), Y(cy[i]), color=gc.MUTED, lw=0.7, alpha=0.45, zorder=4, label="Other low circles" if i == 0 else None)
    c = crit
    a.fill_between(X(c.x[0]), Y(c.y[0]), Y(s.ground(c.x[0])), color=gc.C_WARN, alpha=0.16, lw=0, zorder=4)
    for j in np.linspace(0, c.x.shape[1] - 1, 26).astype(int)[1:-1]:
        a.plot(X([c.x[0, j]] * 2), Y([c.y[0, j], s.ground(c.x[0, j])]), color=gc.C_WARN, lw=0.5, alpha=0.6, zorder=4)
    a.plot(X(c.x[0]), Y(c.y[0]), color=gc.C_WARN, lw=2.6, zorder=6, label=f"Critical surface, FS {F:.2f}")
    if s.crack:
        a.plot(X([c.x[0, -1]] * 2), Y([c.y[0, -1], c.y[0, -1] + s.crack]), color=gc.C_WARN, lw=2.6, ls=(0, (2, 1.5)), zorder=6, label="Tension crack")
    if by == "line":
        o = case["own"]["spencer"]
        a.plot(X(o.x[0]), Y(o.y[0]), color=gc.INK, lw=1.5, ls=(0, (5, 3)), zorder=6, label=f"Critical circle, FS {case['fs']['spencer']:.2f}")
    elif "line" in case:
        o = case["line"]
        a.plot(X(o.x[0]), Y(o.y[0]), color=gc.INK, lw=1.5, ls=(0, (5, 3)), zorder=6, label=f"Polyline surface, FS {case['line_fs']:.2f}")
    final = getattr(c, "final", None)
    if final:
        t = c.thrust_line(final["E"][None], np.array([final["lam"]]), final["f"])
        gr = s.ground(c.x[0])
        t = np.where((t > c.y[0] - 0.1 * s.H) & (t < gr + 0.1 * s.H), t, np.nan)
        a.plot(X(c.x[0, 3:-3]), Y(t[3:-3]), color="#6a4ce2", lw=1.4, ls=(0, (1.5, 1.5)), zorder=6, label="Line of thrust")
    if s.wx is not None:
        w = s.water(xs)
        a.plot(X(xs), Y(w), color=gc.C_WATER, lw=1.7, ls=(0, (6, 3)), zorder=5, label="Water line")
        a.fill_between(X(xs), Y(g), Y(np.maximum(w, g)), color=gc.C_WATER, alpha=0.25, lw=0)
    a.plot(X(xs), Y(g), color=gc.INK, lw=1.8, zorder=7)
    if s.kind == "wall":
        D = info["D"]
        a.plot(X([0, 0]), Y([-D, s.H]), color=gc.INK, lw=5, solid_capstyle="butt", zorder=8)
        if info["front"] + info["heel"] > 0:
            a.plot(X([-info["front"], info["heel"]]), Y([-D, -D]), color=gc.INK, lw=5, solid_capstyle="butt", zorder=8)
    for i, q in enumerate(s.anchors):
        ci, si = math.cos(q["inc"]), math.sin(q["inc"])
        m, e = q["free"], q["free"] + q["bond"]
        a.plot(X([q["x"], q["x"] + m * ci]), Y([q["y"], q["y"] - m * si]), color=gc.INK, lw=1.5, zorder=7, label="Anchor, free length" if i == 0 else None)
        a.plot(X([q["x"] + m * ci, q["x"] + e * ci]), Y([q["y"] - m * si, q["y"] - e * si]), color=gc.C_PASSIVE, lw=5, solid_capstyle="butt", zorder=7, label="Bond length" if i == 0 else None)
    if s.q:
        for v in np.arange(max(s.q_from, x0), min(s.q_to, x1 - 0.02 * (x1 - x0)) + 1e-9, max(0.045 * (x1 - x0), 1e-3)):
            a.annotate("", (X(v), Y(float(s.ground(v)))), (X(v), Y(float(s.ground(v)) + 0.05 * (top - low))), arrowprops=dict(arrowstyle="-|>", color=gc.INK, lw=1), zorder=7)
        a.text(X(max(s.q_from, x0)), Y(float(s.ground(s.q_from)) + 0.055 * (top - low)), f"q = {gc.show_text(s.q, 'stress', us)}", fontsize=8.5, va="bottom")
    if s.kh:
        a.text(0.01, 0.97, f"kh = {s.kh:g}", transform=a.transAxes, fontsize=9, va="top")
    a.set_xlim(X(x0), X(x1))
    a.set_ylim(Y(low), Y(top))
    a.set_aspect("equal", adjustable="box")
    a.set_xlabel(f"Distance from the toe ({gc.unit_label('length', us)})" if s.kind != "points" else f"x ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Elevation ({gc.unit_label('length', us)})")
    fig.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.03), ncol=4)
    fig.tight_layout()
    rep.figure("Critical slip surface", fig, "The line of thrust shows where the side forces act. It should stay inside the sliding mass.")


def _draw_methods(rep: Report, case, eq, need: float, need_eq: Optional[float]) -> None:
    rows = [(METHODS[m][0], case["fs"][m], eq["fs"][m] if eq else None, METHODS[m][2]) for m in METHODS]
    if "line_fs" in case:
        rows.append(("Spencer, polyline", case["line_fs"], eq.get("line_fs", math.nan) if eq else None, "#007a5e"))
    fig, a = gc.new_figure(9.5, 1.5 + (0.62 if eq else 0.42) * len(rows))
    h = 0.36 if eq else 0.6
    top = max([v for x in rows for v in x[1:3] if v is not None and math.isfinite(v)] + [need])
    for i, (name, v, e, col) in enumerate(rows):
        for val, off, alpha, tag in ((v, -h / 2 - 0.02 if eq else 0, 1, ""), (e, h / 2 + 0.02, 0.5, " with kh")):
            if val is None:
                continue
            if math.isfinite(val):
                a.barh(i + off, val, h, color=col, alpha=alpha)
            a.text((val if math.isfinite(val) else 0) + 0.012 * top, i + off, (f"{val:.2f}" if math.isfinite(val) else "no solution") + tag, fontsize=9, va="center")
    a.axvline(need, color=gc.C_WARN, lw=1.7, ls=(0, (5, 3)), label=f"Required FS {need:g}")
    if need_eq:
        a.axvline(need_eq, color=gc.INK, lw=1.4, ls=(0, (2, 2)), label=f"Required FS {need_eq:g} with kh")
    a.set_yticks(range(len(rows)), [x[0] for x in rows])
    a.invert_yaxis()
    a.set_xlim(0, 1.16 * top)
    a.grid(axis="x", color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel("Factor of safety, each method on its own critical surface")
    fig.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.03), ncol=2)
    fig.tight_layout()
    rep.figure("Factor of safety by method", fig)


def _draw_base(rep: Report, s: Section, crit: Slices) -> None:
    final = getattr(crit, "final", None)
    if final is None:
        return
    us = rep.units
    kx, ks = gc.from_si(1.0, "length", us), gc.from_si(1.0, "stress", us)
    ok = crit.b[0] > 1e-4
    x, L = kx * crit.xm[0, ok], crit.L[0, ok]
    n, sh = final["N"][ok] / L, final["S"][ok] / L
    fig, a = gc.new_figure(9.5, 4.3)
    a.plot(x, ks * (n - crit.u[0, ok]), color=gc.INK, lw=1.8, label="Normal pressure, effective" if s.wx is not None or s.ru else "Normal pressure")
    if crit.u[0].max() > 0:
        a.plot(x, ks * crit.u[0, ok], color=gc.C_WATER, lw=1.8, ls=(0, (6, 3)), label="Water pressure")
    a.plot(x, ks * final["F"] * sh, color=gc.C_PASSIVE, lw=2, label="Shear strength")
    a.plot(x, ks * sh, color=gc.C_ACTIVE, lw=2, label="Shear stress")
    a.fill_between(x, ks * sh, ks * final["F"] * sh, color=gc.C_PASSIVE, alpha=0.13, lw=0)
    a.axhline(0, color=gc.INK, lw=0.8)
    a.grid(color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel(f"Distance from the toe ({gc.unit_label('length', us)})")
    a.set_ylabel(f"Pressure on the slip surface ({gc.unit_label('stress', us)})")
    fig.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, 0.03), ncol=4)
    fig.tight_layout()
    rep.figure("Pressure and shear along the slip surface", fig, f"Spencer, FS {final['F']:.2f}. Strength divided by FS gives the shear stress.")
