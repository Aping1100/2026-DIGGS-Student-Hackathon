"""
Laterally loaded piles with nonlinear p-y springs (single piles and rows of a group).

The pile is an elastic beam-column held by one nonlinear spring per node.  Head movement is
prescribed and the load is found from it, so the solution also follows piles that are close to
failure.  Many cases are solved together as one stack of small matrices.

Curves: Matlock (1970) soft clay, Reese and Welch (1975) stiff clay without free water,
API sand and Reese et al. (1974) sand.  Units: kN, m, kPa.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional, Sequence, Tuple

import numpy as np

import geo_common as gc

PCI = 271.4471  # kN/m3
SOFT, STIFF, API, REESE = 0, 1, 2, 3
CURVES = {SOFT: "Soft clay (Matlock)", STIFF: "Stiff clay, no free water (Reese and Welch)", API: "Sand (API)", REESE: "Sand (Reese)"}
SOFT_LIMIT = 47.88  # kPa = 1,000 psf; Caltrans takes the stiff clay curves from here
J = {SOFT: 0.5, STIFF: 0.5}

# Reese et al. (1974) sand: factors against depth / width, read from FHWA/RD-85/106 Figs. 3.22 and 3.23
_X = [0, 0.5, 1, 1.5, 2, 2.5, 3, 3.5, 4, 5]
_A = {False: [2.88, 2.50, 2.13, 1.76, 1.48, 1.24, 1.07, 0.95, 0.90, 0.88], True: [0.70, 0.91, 1.07, 1.10, 1.03, 0.98, 0.95, 0.92, 0.90, 0.88]}
_B = {False: [2.20, 1.88, 1.57, 1.28, 1.06, 0.88, 0.72, 0.60, 0.54, 0.50], True: [0.50, 0.70, 0.83, 0.87, 0.84, 0.78, 0.70, 0.62, 0.58, 0.55]}

# AASHTO group factors by row for spacing 3, 5 and 6 pile widths (UFC 3-220-20 Table 6-38)
AASHTO = [(0.80, 1.0, 1.0), (0.40, 0.85, 1.0), (0.30, 0.70, 1.0)]
MOKWA = [(0.06, 0.64), (0.11, 0.34), (0.14, 0.16), (0.16, 0.04)]


def usual_eps50(su: float) -> float:
    """Strain at half of the strength when it was not measured (Caltrans 2026, Table 4)."""
    for limit, e in ((SOFT_LIMIT / 2, 0.02), (SOFT_LIMIT, 0.01), (2 * SOFT_LIMIT, 0.007), (4 * SOFT_LIMIT, 0.005)):
        if su < limit:
            return e
    return 0.004


def sand_k(phi: float, wet: bool) -> float:
    """Initial modulus factor k in kN/m3 (Caltrans 2026, Fig. 1)."""
    p = min(phi, 45.0)
    k = 0.0166 * p ** 3 - 1.5526 * p ** 2 + 58.43 * p - 769.18 if wet else 0.4168 * p ** 2 - 8.1254 * p - 83.664
    return max(k, 10.0) * PCI


def sand_factors(phi: float) -> Tuple[float, float, float]:
    """C1, C2, C3: ultimate resistance is the smaller of (C1·x + C2·b)·σ' and C3·b·σ'."""
    p = math.radians(phi)
    a, b = p / 2, math.radians(45) + p / 2
    kp, k0 = math.tan(b) ** 2, 0.4
    c1 = math.tan(b) * (kp * math.tan(a) + k0 * (math.tan(p) * math.sin(b) * (1 / math.cos(a) + 1) - math.tan(a)))
    return c1, kp - 1 / kp, kp ** 2 * (kp + k0 * math.tan(p)) - 1 / kp


def row_factor(row: int, ratio: float, method: str = "aashto") -> float:
    """p-multiplier of a row (1 = leading row) for a spacing / width ratio in the load direction."""
    ratio = max(ratio, 3.0)
    if method == "mokwa":
        a, b = MOKWA[min(row, 4) - 1]
        return min(1.0, a * ratio + b)
    return gc.interp(ratio, [3, 5, 6], AASHTO[min(row, 3) - 1])


@dataclass
class Layer:
    top: float
    bot: float
    sand: bool
    phi: float
    su: float
    eps50: float


@dataclass
class Springs:
    """p-y curves at the nodes; p in kN per metre of pile, y in m."""
    b: float
    kind: np.ndarray
    pu: np.ndarray
    y50: np.ndarray  # clay
    k: np.ndarray  # sand, initial slope k·z in kN/m2
    x: np.ndarray  # depth, or equivalent depth in layered ground
    xr: np.ndarray  # soft clay under cyclic load
    cyclic: bool
    cycles: float
    pm: np.ndarray = field(default=None)  # sand (Reese): resistance at y = b/60

    def p(self, y: np.ndarray) -> np.ndarray:
        """Resistance for |y|; the last axis runs over the nodes."""
        y = np.abs(y)
        out = np.zeros(np.broadcast(y, self.pu).shape)
        m = self.kind == SOFT
        if m.any():
            r = y[..., m] / self.y50[m]
            q = 0.5 * np.cbrt(r)
            if self.cyclic:
                end = 0.72 * np.minimum(1.0, self.x[m] / self.xr[m])
                q = np.where(r <= 3, np.minimum(q, 0.72), np.where(r >= 15, end, 0.72 + (end - 0.72) * (r - 3) / 12))
            out[..., m] = np.minimum(q, 1.0) * self.pu[m]
        m = self.kind == STIFF
        if m.any():
            c = 16.0 + (9.6 * math.log10(self.cycles) if self.cyclic else 0.0)
            out[..., m] = np.minimum(1.0, (y[..., m] / (c * self.y50[m])) ** 0.25) * self.pu[m]
        m = self.kind == API
        if m.any():
            pu = np.maximum(self.pu[m], 1e-9)
            out[..., m] = pu * np.tanh(self.k[m] * y[..., m] / pu)
        m = self.kind == REESE
        if m.any():
            pu, pm, v = np.maximum(self.pu[m], 1e-9), np.maximum(self.pm[m], 1e-9), y[..., m]
            ym, yu = self.b / 60, 3 * self.b / 80
            slope = (pu - pm) / (yu - ym)
            curve = np.where(v < ym, pm * (np.minimum(v, ym) / ym) ** (slope * ym / pm), np.minimum(pu, pm + slope * (v - ym)))
            out[..., m] = np.minimum(self.k[m] * v, curve)
        return out


def _ultimate(ly: Layer, kind: int, b: float, x: np.ndarray, sv: np.ndarray, cyclic: bool) -> np.ndarray:
    if not ly.sand:
        return np.minimum(3 * ly.su + sv + J[kind] * ly.su * x / b, 9 * ly.su) * b
    c1, c2, c3 = sand_factors(ly.phi)
    ps = np.minimum(c1 * x + c2 * b, c3 * b) * sv
    if kind == API:
        return ps * (np.full_like(x, 0.9) if cyclic else np.maximum(3.0 - 0.8 * x / b, 0.9))
    return ps * np.interp(x / b, _X, _A[cyclic])


def make_springs(layers: Sequence[Layer], sigma, water: float, b: float, z: np.ndarray, sand_curve: int = API, clay_curve: Optional[int] = None,
                 cyclic: bool = False, cycles: float = 100.0) -> Springs:
    """Springs at depths z below the ground surface; sigma(z) is the effective overburden.

    In layered ground the depth used by the curves is Georgiadis's equivalent depth: the depth at
    which the layer alone would give the same total resistance as the soil above it."""
    n = len(z)
    kind, pu, y50 = np.zeros(n, int), np.zeros(n), np.ones(n)
    k, xe, xr, pm = np.zeros(n), np.zeros(n), np.ones(n), np.zeros(n)
    total = 0.0  # force that the soil above can resist
    for i, ly in enumerate(layers):
        kd = sand_curve if ly.sand else (clay_curve if clay_curve is not None else (SOFT if ly.su < SOFT_LIMIT else STIFF))
        g = float(sigma(np.array([ly.top + 0.02]))[0] - sigma(np.array([ly.top]))[0]) / 0.02
        h = 0.0
        if total > 0:
            grid = np.linspace(0, 8 * ly.top + 20 * b, 3000)
            q = _ultimate(ly, kd, b, grid, g * grid, cyclic)
            cum = np.concatenate([[0.0], np.cumsum(0.5 * (q[1:] + q[:-1]) * np.diff(grid))])
            h = float(np.interp(total, cum, grid))
        s0 = float(sigma(np.array([ly.top]))[0])
        at = lambda d: (h + d - ly.top, g * h + sigma(d) - s0)
        last = i == len(layers) - 1
        m = (z >= ly.top - 1e-9) & ((z < ly.bot - 1e-9) | last)
        if m.any():
            x, sv = at(z[m])
            kind[m], xe[m], pu[m] = kd, x, _ultimate(ly, kd, b, x, sv, cyclic)
            if ly.sand:
                k[m] = np.where(z[m] > water, sand_k(ly.phi, True), sand_k(ly.phi, False)) * z[m]
                if kd == REESE:
                    pm[m] = pu[m] * np.interp(x / b, _X, _B[cyclic]) / np.interp(x / b, _X, _A[cyclic])
            else:
                y50[m] = 2.5 * ly.eps50 * b
                gx = np.where(x > 1e-6, sv / np.maximum(x, 1e-6), g)
                xr[m] = np.maximum(6 * ly.su * b / (gx * b + J[kd] * ly.su), 2.5 * b)
        if not last:
            d = np.linspace(ly.top, ly.bot, 200)
            q = _ultimate(ly, kd, b, *at(d), cyclic)
            total += float((0.5 * (q[1:] + q[:-1]) * np.diff(d)).sum())
    return Springs(b, kind, pu, y50, k, xe, xr, cyclic, cycles, pm)


class Beam:
    """Elastic beam-column with the rotations condensed out."""

    def __init__(self, EI: float, L: float, axial: float, fixed: bool, arm: float, n: int = 72):
        self.EI, self.L, self.fixed, self.arm = EI, L, fixed, 0.0 if fixed else arm
        self.z = z = L * np.linspace(0, 1, n + 1) ** 1.35
        h = np.diff(z)
        self.trib = np.concatenate([[h[0] / 2], 0.5 * (h[1:] + h[:-1]), [h[-1] / 2]])
        N = n + 1
        K = np.zeros((2 * N, 2 * N))  # deflections first, then rotations
        for i, d in enumerate(h):
            ke = EI / d ** 3 * np.array([[12, 6 * d, -12, 6 * d], [6 * d, 4 * d * d, -6 * d, 2 * d * d], [-12, -6 * d, 12, -6 * d], [6 * d, 2 * d * d, -6 * d, 4 * d * d]])
            kg = axial / (30 * d) * np.array([[36, 3 * d, -36, 3 * d], [3 * d, 4 * d * d, -3 * d, -d * d], [-36, -3 * d, 36, -3 * d], [3 * d, -d * d, -3 * d, 4 * d * d]])
            at = [i, N + i, i + 1, N + i + 1]
            K[np.ix_(at, at)] += ke - kg
        rot = np.arange(N + 1 if fixed else N, 2 * N)
        self.back = -np.linalg.solve(K[np.ix_(rot, rot)], K[np.ix_(rot, np.arange(N))])  # rotations from deflections
        self.K = K[:N, :N] + K[:N, rot] @ self.back
        unit = np.zeros(N)
        unit[0] = 1.0
        self.turn = np.zeros(len(rot))  # rotations from the head moment alone, per unit load
        if self.arm:
            m = np.zeros(len(rot))
            m[0] = -self.arm  # a load above the head turns it towards the load
            self.turn = np.linalg.solve(K[np.ix_(rot, rot)], m)
            unit = unit - K[:N, rot] @ self.turn
        self.unit = unit

    def push(self, springs: Springs, y0: np.ndarray, factor: np.ndarray, start: Optional[np.ndarray] = None, tol: float = 2e-4) -> Dict[str, np.ndarray]:
        """Loads that move the head by y0; factor is the p-multiplier of each case."""
        y0, factor = np.broadcast_arrays(np.asarray(y0, float).ravel(), np.asarray(factor, float).ravel())
        c, N = len(y0), len(self.z)
        floor = 1e-5 * springs.b
        y = start if start is not None else y0[:, None] * np.exp(-self.z / (4 * springs.b))
        A = np.empty((c, N, N))
        idx = np.arange(N)
        H = np.zeros(c)
        for _ in range(60):
            v = np.maximum(np.abs(y), floor)
            ks = springs.p(v) / v * factor[:, None] * self.trib
            A[:] = self.K
            A[:, idx, idx] += ks
            u = np.linalg.solve(A, np.broadcast_to(self.unit, (c, N))[..., None])[..., 0]
            H1 = y0 / u[:, 0]
            new = u * H1[:, None]
            change = float(np.max(np.abs(H1 - H) / np.maximum(np.abs(H1), 1e-9)))
            move = float(np.max(np.abs(new - y).max(axis=1) / y0))
            y, H = y + 1.4 * (new - y), H1  # the curves are flat, so a longer step converges faster
            if change < tol and move < 20 * tol:
                y = new
                break
        th = y @ self.back.T + H[:, None] * self.turn
        if self.fixed:
            th = np.concatenate([np.zeros((c, 1)), th], axis=1)
        d = np.diff(self.z)
        M = np.zeros((c, N))
        M[:, :-1] = self.EI * (-6 * y[:, :-1] - 4 * d * th[:, :-1] + 6 * y[:, 1:] - 2 * d * th[:, 1:]) / d ** 2
        p = ks / self.trib * y
        shear = H[:, None] - np.cumsum(p * self.trib, axis=1) + 0.5 * p * self.trib
        i = np.argmax(np.abs(M), axis=1)
        return dict(H=H, y0=y0, y=y, th=th, M=M, V=shear, p=p, Mmax=np.abs(M[np.arange(c), i]), zmax=self.z[i])


@dataclass
class Response:
    """Load - head movement curve of one pile or row, and how to reach any point of it."""
    beam: Beam
    springs: Springs
    factor: float
    y0: np.ndarray
    H: np.ndarray
    Mmax: np.ndarray

    def load_at(self, y: float) -> float:
        return float(np.interp(y, self.y0, self.H))


def responses(beam: Beam, springs: Springs, factors: Sequence[float], y_max: float, points: int = 22) -> List[Response]:
    y0 = y_max * np.geomspace(0.002, 1, points)
    f = np.asarray(factors, float)
    r = beam.push(springs, np.tile(y0, len(f)), np.repeat(f, points))
    zero = lambda a: np.concatenate([[0.0], a])
    return [Response(beam, springs, float(v), zero(y0), zero(r["H"][i * points:(i + 1) * points]), zero(r["Mmax"][i * points:(i + 1) * points])) for i, v in enumerate(f)]


def solve_group(rows: List[Response], shares: Sequence[float], load: float) -> Optional[Dict[str, Any]]:
    """Common head movement when the rows together carry `load` per pile; None if they cannot."""
    w = np.asarray(shares, float) / float(np.sum(shares))
    grid = rows[0].y0
    total = sum(a * r.H for a, r in zip(w, rows))
    if total.max() < load:
        return None
    i = int(np.argmax(total >= load))
    lo, hi, flo, fhi = grid[i - 1], grid[i], total[i - 1], total[i]
    f = np.array([r.factor for r in rows])
    beam, springs = rows[0].beam, rows[0].springs
    out = None
    for _ in range(12):  # false position on the head movement
        y = lo + (load - flo) * (hi - lo) / (fhi - flo) if fhi > flo else 0.5 * (lo + hi)
        y = min(max(y, lo + 0.02 * (hi - lo)), hi - 0.02 * (hi - lo))
        out = beam.push(springs, np.full(len(f), y), f, None if out is None else out["y"] * y / out["y0"][:, None])
        t = float((w * out["H"]).sum())
        if abs(t - load) < 5e-4 * load:
            break
        if t < load:
            lo, flo = y, t
        else:
            hi, fhi = y, t
    out["y_head"] = float(out["y0"][0])
    return out


def characteristic_load(sand: bool, D: float, EI: float, V: float, M: float, fixed: bool, su: float = 0.0, gamma: float = 0.0, phi: float = 0.0, factor: float = 1.0) -> Dict[str, float]:
    """Characteristic Load Method (Duncan et al. 1994), UFC 3-220-20 Tables 6-34 and 6-36: head movement."""
    I_circ = math.pi * D ** 4 / 64
    e_ri = EI / I_circ  # Ep·RI
    if sand:
        s = gamma * D * phi * gc.rankine_kp(phi) * factor / e_ri
        Pc, Mc = 1.57 * D ** 2 * e_ri * s ** 0.57, 1.33 * D ** 3 * e_ri * s ** 0.40
        a, n = (28.8, 1.5) if fixed else (119.0, 1.523)
        am, nm = 36.0, 1.308
    else:
        s = su * factor / e_ri
        Pc, Mc = 7.34 * D ** 2 * e_ri * s ** 0.68, 3.86 * D ** 3 * e_ri * s ** 0.46
        a, n = (14.0, 1.846) if fixed else (50.0, 1.822)
        am, nm = 21.0, 1.412
    fp, fm = (lambda P: a * (P / Pc) ** n), (lambda T: am * (T / Mc) ** nm)
    y = fp(V)
    if M > 0 and not fixed:
        Pm = Pc * (fm(M) / a) ** (1 / n)
        Mp = Mc * (y / am) ** (1 / nm)
        y = 0.5 * (fp(V + Pm) + fm(M + Mp))
    return dict(y=y * D, Pc=Pc, Mc=Mc)
