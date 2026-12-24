"""
Soil layers for the design tools from one DIGGS borehole.

DIGGS files usually hold the soil class, sometimes a unit weight, and SPT N, but no
strength. φ' and Su are then estimated from N and marked as estimates:
  sand  φ' = 27.1 + 0.3·N1,60 - 0.00054·N1,60²   UFC 3-220-10 (2022, Change 1, 2025) Eq. 8-5
  clay  Su = 6·N kPa (125 psf per blow), not above 200 kPa   lower values of UFC 3-220-10 Table 8-10
Clay without SPT stays empty. Pocket penetrometer readings (Su = qu/2) are offered, and used only
when the user asks: the sample files label them psi, although the values fit the tsf scale.
Output is in SI units: m, kN/m³, kPa, degrees.
"""

from __future__ import annotations

import math
import mmap
import os
import re
from functools import lru_cache
from typing import Any, Dict, List, Optional, Tuple

CLAY = {"CL", "CH", "ML", "MH", "OL", "OH", "SC", "PT"}
TYPICAL_GAMMA = {  # t/m³
    "CL": 1.9, "CH": 1.8, "ML": 1.85, "MH": 1.75, "OL": 1.6, "OH": 1.65, "PT": 1.2, "SM": 1.9, "SC": 1.95, "SP": 1.7, "SW": 1.8,
    "GP": 1.75, "GW": 1.85, "GM": 1.9, "GC": 1.95,
}
G, FT = 9.80665, 0.3048
PHI_NO_N = 30.0  # sand without SPT
TO_KPA = {"tsf": 95.7605, "tonf/ft2": 95.7605, "kg/cm2": 98.0665, "ksf": 47.8803, "psi": 6.89476, "kpa": 1.0, "mpa": 1000.0}


def _num(v: Any) -> Optional[float]:
    try:
        x = float(v)
    except (TypeError, ValueError):
        return None
    return x if math.isfinite(x) else None


def phi_from_n(n: float, sigma_v: float) -> float:
    """N is taken as N60. The overburden correction uses total stress, which gives the lower φ'."""
    n1 = min(n * min(1.7, math.sqrt(101.325 / max(sigma_v, 1.0))), 60.0)
    return round(27.1 + 0.3 * n1 - 0.00054 * n1 ** 2, 1)


def su_from_n(n: float) -> float:
    return round(min(6.0 * n, 200.0), 1)


@lru_cache(maxsize=4)
def _pocket_pen(xml_path: str, mtime: float) -> Tuple[Dict[str, List[Tuple[float, float]]], str]:
    found, units = {}, set()
    with open(xml_path, "rb") as f, mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ) as mm:
        for m in re.finditer(rb"<propertyName>\s*Pocket Pen\w*\s*</propertyName>", mm):
            start, end = mm.rfind(b"<Test ", 0, m.start()), mm.find(b"</Test>", m.end())
            block = mm[start:end].decode("utf-8", "replace") if 0 <= start < end else ""
            loc = re.search(r'samplingFeatureRef[^>]*href=["\']#?([^"\']+)', block)
            depth = re.search(r"<gml:pos(?:List)?[^>]*>\s*([-\d.]+)", block)
            value = re.search(r"<dataValues[^>]*>\s*([\d.]+)", block)
            unit = re.search(r"<uom>\s*([^<\s]+)", block)
            z, v = _num(depth and depth.group(1)), _num(value and value.group(1))
            if loc and z is not None and v is not None:
                found.setdefault(loc.group(1).replace("Location_", ""), []).append((z, v))
                units.add(unit.group(1).lower() if unit else "")
    return found, units.pop() if len(units) == 1 else ""


def pocket_pen(xml_path: str, location_id: str) -> Tuple[List[Tuple[float, float]], str, bool]:
    """[(depth in the file's unit, qu in kPa)], the unit used, and True if that is not the unit in the file."""
    found, unit = _pocket_pen(xml_path, os.path.getmtime(xml_path))
    values = found.get(str(location_id).replace("Location_", ""), [])
    top = max((v for rows in found.values() for _, v in rows), default=0)
    doubtful = unit not in TO_KPA or (unit == "psi" and top <= 5)  # the usual instrument ends at 4.5 tsf
    if doubtful:
        unit = "tsf"
    return [(z, v * TO_KPA[unit]) for z, v in values], unit, doubtful


def design_layers(dataset: Dict[str, Any], pen=None, use_pen: bool = False) -> Dict[str, Any]:
    """`dataset` comes from diggs_db.get_borehole_dataset_from_db, `pen` from pocket_pen()."""
    uom = str((dataset.get("location") or {}).get("total_depth_uom") or "ft").strip().lower()
    f = 1.0 if uom in ("m", "metre", "meter", "metres", "meters") else FT
    raw = []
    for r in dataset.get("layers") or []:
        a, b = _num(r.get("depth_from")), _num(r.get("depth_to"))
        code = str(r.get("soil_class") or "").strip().upper()
        if a is None or b is None or b <= a or not code:
            continue
        gamma = _num(r.get("unit_weight_tf_m3"))
        raw.append(dict(code=code[:20], top=a * f, bottom=b * f, gamma=gamma if gamma and 0.9 < gamma < 3 else None))
    raw.sort(key=lambda r: (r["top"], r["bottom"]))

    merged: List[Dict[str, Any]] = []
    for r in raw:
        start = merged[-1]["bottom"] if merged else 0.0  # gaps and overlaps: the next layer starts where the last one ends
        if r["bottom"] <= start + 0.01:
            continue
        t = r["bottom"] - start
        if merged and merged[-1]["code"] == r["code"]:
            m = merged[-1]
            m["bottom"] = r["bottom"]
        else:
            m = dict(code=r["code"], top=start, bottom=r["bottom"], g=0.0, gt=0.0)
            merged.append(m)
        if r["gamma"]:
            m["g"] += r["gamma"] * t
            m["gt"] += t

    spt = []
    for s in dataset.get("spt_raw") or []:
        a, b, n = _num(s.get("depth_from")), _num(s.get("depth_to")), _num(s.get("spt_n"))
        if a is not None and n is not None and n >= 0:
            spt.append(((a + (a if b is None else b)) / 2 * f, n))

    out, sigma, notes = [], 0.0, []
    guessed_gamma, no_n, blank, from_pen = [], [], [], []
    readings, pen_unit, doubtful = pen or ([], "tsf", False)
    for i, m in enumerate(merged, 1):
        base = m["code"].replace("/", "-").split("-")[0]
        clay = base in CLAY or m["code"].startswith("CL")
        gamma = (m["g"] / m["gt"] if m["gt"] else TYPICAL_GAMMA.get(base, 1.85)) * G
        if not m["gt"]:
            guessed_gamma.append(i)
        ns = [n for z, n in spt if m["top"] <= z < m["bottom"]]
        n = sum(ns) / len(ns) if ns else None
        mid = sigma + gamma * (m["bottom"] - m["top"]) / 2
        sigma += gamma * (m["bottom"] - m["top"])
        phi = su = None
        if clay:
            su = su_from_n(n) if n else None
            if su is None:
                qu = [q for z, q in readings if m["top"] <= z * f < m["bottom"]]
                su_pen = round(min(sum(qu) / len(qu) / 2, 200.0), 1) if qu else 0
                if su_pen > 0:
                    from_pen.append(i)
                if su_pen > 0 and use_pen:
                    su = su_pen
                else:
                    blank.append(i)
        elif n is None:
            phi = PHI_NO_N
            no_n.append(i)
        else:
            phi = phi_from_n(n, mid)
        out.append(dict(code=m["code"], type="U" if clay else "D", top=round(m["top"], 4), bottom=round(m["bottom"], 4), gamma=round(gamma, 2),
                        phi=phi, su=su, n=None if n is None else round(n, 1)))

    names = lambda ids: ("layer " if len(ids) == 1 else "layers ") + ", ".join(map(str, ids))
    if out:
        notes.append("DIGGS gives no strength here: φ' and Su are estimates from SPT N (UFC 3-220-10 Eq. 8-5 and Table 8-10). Check them against lab tests.")
    if no_n:
        notes.append(f"No SPT in {names(no_n)}: φ' = {PHI_NO_N:g}° was entered as a placeholder.")
    if blank:
        notes.append(f"No usable SPT in clay {names(blank)}: enter Su before you run the analysis.")
    offer = ""
    if from_pen:
        why = "The file says psi, but the readings stop at 4.5, the top of the usual tsf scale" if doubtful else ""
        if use_pen:
            notes.append(f"Su in {names(from_pen)} is the average pocket penetrometer reading divided by 2, read as {pen_unit}. "
                         + (why + ". If they really are psi, Su is about 14 times lower: please check. " if why else "") + "This is a rough field test.")
        else:
            offer = f"Fill Su in {names(from_pen)} from the pocket penetrometer (read as {pen_unit})"
            notes.append(f"The file has pocket penetrometer readings in clay {names(from_pen)}. " + (why + ", so check the unit before you use them." if why else "You can use them for Su."))
    if guessed_gamma:
        notes.append(f"Typical unit weight used in {names(guessed_gamma)}.")
    return dict(name=dataset.get("borehole_name"), layers=out, notes=notes, pocket_pen=offer)
