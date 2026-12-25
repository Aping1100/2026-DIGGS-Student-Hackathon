"""
Settlement of pile groups: equivalent footing and neutral plane methods (UFC 3-220-20 §6-5.8.4),
and Meyerhof's SPT method for sand (§6-5.8.2).  Units: kN, m, kPa.
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

from foundation_settlement import modulus_from_n
from geo_common import PA

NU_SAND = 0.3
SOFT_SU = 47.88  # kPa; "soft" clay above a firm layer in the equivalent footing rules
STRESS_LIMIT = 0.10  # soil is counted down to where the load adds 10% of the overburden


def neutral_plane(profile: Dict[str, np.ndarray], perimeter: float, Qd: float, Qp: float, head: float) -> Tuple[float, float]:
    """Depth below ground where load plus drag equals the resistance below, and the pile force there."""
    q = profile["f"] * profile["h"] * perimeter
    down = np.concatenate([[0.0], np.cumsum(q)])
    gap = Qd + down - (Qp + down[-1] - down)  # grows with depth
    z = profile["edges"]
    if gap[0] >= 0:
        return head, Qd
    if gap[-1] <= 0:
        return float(z[-1]), Qd + float(down[-1])
    i = int(np.argmax(gap > 0))
    t = -gap[i - 1] / (gap[i] - gap[i - 1])
    zn = float(z[i - 1] + t * (z[i] - z[i - 1]))
    return zn, Qd + float(np.interp(zn, z, down))


def footing_rule(site, L: float) -> Tuple[float, float, str]:
    """z1 and z2 below the pile head from UFC 3-220-20 Table 6-32, chosen from the soil profile."""
    head, tip = site.head, site.head + L
    along = [s for i, s in enumerate(site.soils) if s.top < tip - 1e-6 and (s.bot > head + 1e-6 or i == len(site.soils) - 1)]
    below = [s for s in site.soils if s.bot > tip + 1e-6]
    soft = lambda s: not s.sand and s.su < SOFT_SU
    zs = 0.0
    k = 0
    while k < len(along) and soft(along[k]):
        zs = min(along[k].bot, tip) - head
        k += 1
    rest = along[k:]
    if zs > 0 and rest:
        zb = L - zs
        if any(soft(s) for s in below if s.top > tip - 1e-6):
            return zs, 0.0, "Soft clay over a strong layer with soft clay below: top of the strong layer"
        return zs + 2 * zb / 3, 0.0, "Soft clay over firmer soil: 2/3 of the length in the firmer soil"
    if all(s.sand for s in along) or all(not s.sand for s in along):
        return 2 * L / 3, 0.0, ("Sand" if along[0].sand else "Clay") + " along the whole pile: 2/3 of the pile length"
    split = [i for i in range(1, len(along)) if along[i].sand != along[i - 1].sand]
    if along[0].sand and len(split) == 1:
        return 2 * L / 3, 2 * L / 9, "Sand over clay: starts to spread at 2/3 of the pile length"
    return 0.0, 2 * L / 3, "Layered sand and clay: spreads from the pile head to 2/3 of the pile length"


def profile_end(site, z0: float, Q: float, B: float, L: float) -> float:
    """Depth where the soil stops being compressed: the firm base, or where the load has faded away."""
    end = site.soils[-1].bot
    if site.firm_base:
        return end
    d = 1.0
    while Q / ((B + d) * (L + d)) > STRESS_LIMIT * float(site.sigma_eff(np.array([z0 + d]))[0]) and d < 500:
        d *= 1.3
    return max(end, z0 + d)


def missing_data(site, top: float, bottom: float, Es: Optional[float]) -> List[str]:
    """Layers between two depths that cannot be compressed because a value is missing."""
    out = []
    for s in site.soils:
        last = s is site.soils[-1] and not site.firm_base
        if (s.bot <= top + 1e-6 and not last) or s.top >= bottom - 1e-6:
            continue
        if s.sand and not (s.n60 or Es):
            out.append(f"{s.code}: N60 (or the soil modulus Es)")
        elif not s.sand and (s.Cc is None or s.e0 is None or (s.Cr is None and s.ocr > 1)):
            out.append(f"{s.code}: " + ", ".join(n for n, v in (("Cc", s.Cc), ("Cr", s.Cr if s.ocr > 1 else 0), ("e0", s.e0)) if v is None))
    return out


def footing_settlement(site, z0: float, B: float, L: float, Q: float, fill: float = 0.0, Es: Optional[float] = None, dz: float = 0.1) -> Dict[str, Any]:
    """Compression of the soil below an equivalent footing at depth z0; the load spreads 2V:1H."""
    bottom = profile_end(site, z0, Q, B, L)
    if z0 >= bottom - 1e-6:
        return dict(total=0.0, layers=[], reach=z0, cut=False, depths=np.array([z0]), stress=np.array([Q / (B * L)]))
    cuts = sorted({z0, bottom, *(s.bot for s in site.soils if z0 < s.bot < bottom), *([site.wt] if z0 < site.wt < bottom else [])})
    edges = [z0]
    for a, b in zip(cuts[:-1], cuts[1:]):
        edges.extend(np.linspace(a, b, max(1, math.ceil((b - a) / dz)) + 1)[1:])
    edges = np.array(edges)
    z, h = 0.5 * (edges[1:] + edges[:-1]), np.diff(edges)
    s0 = site.sigma_eff(z)
    piles = Q / ((B + z - z0) * (L + z - z0))
    small = piles < STRESS_LIMIT * s0
    n = int(np.argmax(small)) if small.any() else len(z)
    n = max(n, 1)
    z, h, s0, piles = z[:n], h[:n], s0[:n], piles[:n]
    s1 = s0 + piles + fill
    comp = np.zeros(n)
    rows = []
    for i, ly in enumerate(site.soils):
        m = (z >= ly.top) & (z < (math.inf if i == len(site.soils) - 1 else ly.bot))
        if not m.any():
            continue
        if ly.sand:
            E = modulus_from_n(ly.code, ly.n60, B, L) if ly.n60 else Es
            comp[m] = h[m] * (1 + NU_SAND) * (1 - 2 * NU_SAND) / (E * (1 - NU_SAND)) * (s1[m] - s0[m])
        else:
            sp = ly.ocr * s0[m]
            r = (ly.Cr or 0.0) / (1 + ly.e0)
            c = ly.Cc / (1 + ly.e0)
            comp[m] = h[m] * (r * np.log10(np.minimum(s1[m], sp) / s0[m]) + c * np.log10(np.maximum(s1[m], sp) / sp))
        rows.append(dict(code=ly.code, sand=ly.sand, top=float(z[m][0] - h[m][0] / 2), bot=float(z[m][-1] + h[m][-1] / 2), s0=float(s0[m].mean()), added=float((s1[m] - s0[m]).mean()), comp=float(comp[m].sum())))
    return dict(total=float(comp.sum()), layers=rows, reach=float(z[-1] + h[-1] / 2), cut=not small.any(), depths=z, stress=piles)


def meyerhof(site, tip: float, Q: float, B: float, L: float, length: float) -> Tuple[Optional[float], str]:
    """Meyerhof (1976) for groups in sand: settlement in m, or the reason why it does not apply."""
    ly = site.soil_at(tip)
    if not ly.sand:
        return None, "Needs a pile tip in sand"
    if any(not s.sand and s.top < tip + 2 * B and s.bot > tip for s in site.soils):
        return None, "Not valid with clay below the pile tips"
    zone = [(max(s.top, tip), min(s.bot if s is not site.soils[-1] else math.inf, tip + B), s) for s in site.soils]
    zone = [(a, b, s) for a, b, s in zone if b > a + 1e-9]
    if any(not s.n60 for _, _, s in zone):
        return None, "Needs N60 of the sand below the tips"
    n = 0.0
    for a, b, s in zone:
        n += (b - a) * s.n60 * min(1.7, math.sqrt(PA / float(site.sigma_eff(np.array([(a + b) / 2]))[0])))
    n /= B
    ft, ksf = 3.280839895, 47.88025898
    inch = Q / (B * L) / ksf * math.sqrt(B * ft) * max(1 - length / (12 * B), 0.5) / n
    silty = ly.code.upper().startswith(("SM", "SC", "ML"))
    return inch * 0.0254 * (2 if silty else 1), f"Average N1,60 = {n:.0f}" + ("; doubled for silty sand" if silty else "")


def group_settlement(site, pile, L: float, B: float, W: float, count: int, Qd: float, profile: Dict[str, np.ndarray], Qp: float,
                     fill: float = 0.0, Es: Optional[float] = None, typed_depth: Optional[float] = None) -> Dict[str, Any]:
    """Every method that the entered data allows.  B ≤ W are the outside dimensions of the group."""
    Q, EA = count * Qd, pile.E * pile.net_area
    out: Dict[str, Any] = dict(missing=[])
    z1, z2, why = footing_rule(site, L) if typed_depth is None else (min(typed_depth, L), 0.0, "Entered depth")
    z_eq = site.head + z1 + z2
    gaps = missing_data(site, z_eq, profile_end(site, z_eq, Q, B, W), Es)
    out["rule"] = dict(z=z_eq, z1=z1, z2=z2, B=B + z2 / 2, W=W + z2 / 2, why=why)
    if not gaps:
        s = footing_settlement(site, z_eq, B + z2 / 2, W + z2 / 2, Q, fill, Es)
        short = Qd * (z1 + z2 / 2) / EA
        out["footing"] = dict(s, shortening=short, settlement=s["total"] + short)
    planes = []
    for share in (0.0, 0.5, 1.0):
        zn, Pn = neutral_plane(profile, pile.perimeter, Qd, share * Qp, site.head)
        q = np.concatenate([[0.0], np.cumsum(profile["f"] * profile["h"] * pile.perimeter)])
        grid = np.linspace(site.head, zn, 200)
        force = Qd + np.interp(grid, profile["edges"], q)
        short = float((0.5 * (force[1:] + force[:-1]) * np.diff(grid)).sum()) / EA
        p = dict(share=share, z=zn, P=Pn, shortening=short)
        need = missing_data(site, zn, profile_end(site, zn, Q, B, W), Es)
        if need:
            gaps = gaps + need
        else:
            s = footing_settlement(site, zn, B, W, Q, fill, Es)
            p.update(s, settlement=s["total"] + short)
        planes.append(p)
    out["planes"] = planes
    out["missing"] = list(dict.fromkeys(gaps))
    m, note = meyerhof(site, site.head + L, Q, B, W, L)
    out["meyerhof"] = dict(settlement=m, note=note)
    return out
