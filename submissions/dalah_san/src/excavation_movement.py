"""
Wall movement and ground settlement next to a supported excavation, and the damage
they may do to a neighboring building.

analyse(data) -> Report.  All calculations are in kN, m and kPa.
Main reference: UFC 3-220-20 (2025) §2-4.4, after Clough and O'Rourke (1990) and Boscardin and Cording (1989).
"""

from __future__ import annotations

import math
from typing import Any, Dict, List, Optional, Tuple

import numpy as np

import geo_common as gc
from geo_common import InputError, Reader, Report

SOILS = {"sand": "Sand or residual soil", "stiff": "Stiff to hard clay", "soft": "Soft to medium clay"}
TYPICAL = {"sand": (0.002, 0.0015), "stiff": (0.002, 0.0015)}  # wall movement / H, settlement / H (Table 2-8)
UPPER = {"sand": (0.005, 0.003), "stiff": (0.005, 0.003)}  # Figure 2-9(b), Table 2-8
SETTLEMENT_RATIO = 0.75  # settlement / wall movement when only the wall movement is known

# Largest principal strain (x 0.001) at the top of each class, read from Figure 2-14, and the class names
LIMITS = [0.5, 0.75, 1.6, 3.2]
CLASSES = ["Negligible", "Very slight", "Slight", "Moderate to severe", "Severe to very severe"]
CLASS_KEYS = {"negligible": 0, "very_slight": 1, "slight": 2, "moderate": 3}
# Deep beam method: limiting tensile strain (%) of Burland (1995)
BEAM_LIMITS = [0.05, 0.075, 0.15, 0.3]
BEAM_CLASSES = ["Negligible", "Very slight", "Slight", "Moderate", "Severe to very severe"]

# Figure 2-13 read off the page: wall movement / H (%) against normalized wall stiffness, for each basal heave FS
CHART = {
    0.9: ([72, 80, 90, 100, 125, 155, 200, 300, 400, 700, 1000, 2000, 3000], [3.0, 2.49, 2.18, 1.97, 1.71, 1.56, 1.45, 1.32, 1.24, 1.13, 1.09, 1.03, 1.00]),
    1.0: ([51, 55, 63, 70, 80, 90, 100, 120, 150, 200, 300, 400, 700, 1000, 2000, 3000], [3.0, 2.66, 2.25, 2.0, 1.77, 1.63, 1.54, 1.43, 1.29, 1.19, 1.08, 1.02, 0.94, 0.91, 0.86, 0.84]),
    1.1: ([17.6, 25, 32, 40, 63, 90, 100, 200, 300, 400, 700, 1000, 2000, 3000], [3.0, 2.45, 2.09, 1.81, 1.38, 1.16, 1.11, 0.89, 0.81, 0.76, 0.68, 0.65, 0.59, 0.56]),
    1.4: ([10, 13, 16, 20, 25, 40, 63, 100, 200, 300, 500, 1000, 2000, 3000], [1.95, 1.66, 1.48, 1.32, 1.19, 0.97, 0.82, 0.70, 0.57, 0.51, 0.45, 0.39, 0.33, 0.31]),
    2.0: ([10, 13, 16, 20, 25, 40, 63, 100, 200, 300, 500, 1000, 2000, 3000], [0.85, 0.76, 0.70, 0.64, 0.59, 0.51, 0.44, 0.39, 0.34, 0.31, 0.28, 0.25, 0.22, 0.21]),
    3.0: ([10, 13, 16, 20, 25, 40, 63, 100, 200, 300, 500, 1000, 2000, 3000], [0.39, 0.36, 0.34, 0.32, 0.31, 0.28, 0.26, 0.24, 0.22, 0.21, 0.19, 0.18, 0.17, 0.16]),
}


# ---------------------------------------------------------------------------
# Movements
# ---------------------------------------------------------------------------
def chart_movement(stiffness: float, fs: float) -> float:
    """Largest wall movement / H from Figure 2-13 (soft to medium clay). Between curves: logarithmic in FS."""
    x = math.log10(min(max(stiffness, 10), 3000))
    keys = sorted(CHART)
    y = [math.log(np.interp(x, np.log10(CHART[k][0]), CHART[k][1])) for k in keys]
    return math.exp(np.interp(math.log(min(max(fs, keys[0]), keys[-1])), np.log(keys), y)) / 100


def heave_fs(su: float, gamma: float, H: float, q: float, B: Optional[float], firm: Optional[float]) -> float:
    """Basal heave FS of a flexible wall in uniform clay, Figure 2-7(b) and Figure 2-16. Blank width = very wide cut."""
    b1 = min([v for v in (0.7 * B if B else None, firm) if v] or [math.inf])
    return (5.7 * su + su * H / b1) / (gamma * H + q)


def soft_settlement(fs: float) -> float:
    """Largest settlement / H in soft to medium clay: 2% below FS 1.5, 1% from FS 2 (§2-4.4.2), linear between."""
    return float(np.interp(fs, [1.5, 2.0], [0.02, 0.01]))


def profile(d: np.ndarray, H: float, soil: str, concave: bool = False) -> np.ndarray:
    """Movement at distance d behind the wall / largest movement: Eq. 2-5 and 2-6, or the concave trough of Hsieh and Ou."""
    r = np.asarray(d, dtype=float) / H
    if concave:
        return np.interp(r, [0, 0.5, 2, 4], [0.5, 1, 0.1, 0])
    if soil == "soft":
        return np.interp(r, [0, 0.75, 1.5], [1, 1, 0])
    return np.clip(1 - r / (2 if soil == "sand" else 3), 0, None)


# ---------------------------------------------------------------------------
# Building
# ---------------------------------------------------------------------------
def principal_strain(beta, eps):
    """Largest tensile strain from angular distortion and horizontal strain (Mohr circle). It reproduces the curves of Figure 2-14."""
    return 0.5 * eps + 0.5 * np.sqrt(eps * eps + beta * beta)


def class_of(value: float, limits: List[float]) -> int:
    return int(np.searchsorted(limits, value * (1 - 1e-9)))


class Ground:
    """Movement profiles for one pair of largest movements (m)."""

    def __init__(self, H: float, soil: str, concave: bool, dh: float, dv: float):
        self.H, self.soil, self.concave, self.dh, self.dv = H, soil, concave, dh, dv

    def settlement(self, d):
        return self.dv * profile(d, self.H, self.soil, self.concave)

    def horizontal(self, d):
        return self.dh * profile(d, self.H, self.soil)

    def building(self, a: float, length: float, bay: float) -> Dict[str, float]:
        """Worst angular distortion and horizontal strain of any bay between a and a + length."""
        x = np.linspace(a, a + length - bay, 201) if length - bay > 1e-9 else np.array([a])
        beta = np.abs(self.settlement(x) - self.settlement(x + bay)) / bay
        eps = np.clip((self.horizontal(x) - self.horizontal(x + bay)) / bay, 0, None)
        strain = principal_strain(beta, eps)
        i = int(np.argmax(strain))
        return dict(beta=float(beta.max()), strain=float(strain[i]), at=float(x[i]), beta_i=float(beta[i]), eps_i=float(eps[i]))

    def deep_beam(self, a: float, length: float, height: float) -> Dict[str, Any]:
        """Burland and Wroth: the building as a weightless elastic beam bent to the ground, E/G = 2.6."""
        x = np.linspace(0, length, 401)
        s = self.settlement(a + x)
        off = s - (s[0] + (s[-1] - s[0]) * x / length)
        eps = max(0.0, float(self.horizontal(a) - self.horizontal(a + length)) / length)
        out = []
        for name, delta, t, I in (("Sagging", off.max(), height / 2, height ** 3 / 12), ("Hogging", -off.min(), height, height ** 3 / 3)):
            ratio = max(float(delta), 0.0) / length
            bend = ratio / (length / (12 * t) + 3 * I * 2.6 / (2 * t * length * height))
            shear = ratio / (1 + height * length ** 2 / (18 * I * 2.6))
            out.append((name, ratio, bend + eps, 0.35 * eps + math.sqrt((0.65 * eps) ** 2 + shear ** 2)))
        name, ratio, bend, diag = max(out, key=lambda r: max(r[2], r[3]))
        return dict(shape=name if ratio > 1e-9 else "No bending", ratio=ratio, eps=eps, strain=max(bend, diag))


# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
def _slope(v: float) -> str:
    return f"1/{1 / v:.0f}" if v > 1e-7 else "0"


def analyse(data: Dict[str, Any]) -> Report:
    r = Reader(data)
    us = r.units
    f = lambda v, k: gc.show_text(v, k, us)
    mm = lambda v: gc.show_text(v * 1000, "settlement", us)
    H = r.num("depth", "Excavation depth H", "length", positive=True, hi=100)
    soil = r.choice("soil", "Soil group", list(SOILS), "sand")
    case = r.choice("case", "Movement level", ["typical", "upper"], "typical")
    gamma = r.num("gamma", "Soil unit weight", "gamma", 19.0, lo=5, hi=30)
    h = r.num("support_spacing", "Average vertical spacing of supports", "length", positive=True, hi=30)
    wall = r.choice("wall_type", "Wall type", ["concrete", "steel"], "concrete")
    E = (r.num("modulus", "Wall modulus E", "modulus", 25.0 if wall == "concrete" else 200.0, positive=True)) * 1e6
    if wall == "concrete":
        thick = r.num("thickness", "Wall thickness", "length", positive=True, hi=5)
        I = thick ** 3 / 12
    else:
        thick, I = None, r.num("inertia", "Moment of inertia per unit length", "inertia_run", positive=True) * 1e-8
    K = E * I / (gamma * h ** 4)
    own_h = r.opt("own_wall_movement", "Your own wall movement", "settlement", positive=True)
    own_v = r.opt("own_settlement", "Your own largest settlement", "settlement", positive=True)
    concave = r.choice("profile", "Settlement profile", ["ufc", "concave"], "ufc") == "concave"
    a = r.num("distance", "Distance from the wall to the building", "length", lo=0, hi=1000)
    length = r.num("building_length", "Building length away from the wall", "length", positive=True, hi=1000)
    bay = r.opt("bay", "Bay length", "length", positive=True) or length
    height = r.opt("building_height", "Building height", "length", positive=True, hi=500)
    beta_lim = 1 / r.num("distortion_limit", "Allowed angular distortion 1/N", "factor", 500.0, lo=50, hi=10000)
    allowed = CLASS_KEYS[r.choice("damage_limit", "Highest acceptable damage", list(CLASS_KEYS), "slight")]
    if bay > length + 1e-9:
        raise InputError("The bay length must not be longer than the building.")

    rep = Report("excavation-movement", "Excavation Movement and Adjacent Building", us)
    for label, v, k in (("Excavation depth H", H, "length"), ("Soil group", SOILS[soil], "text"), ("Soil unit weight", gamma, "gamma"), ("Average support spacing h", h, "length"),
                        ("Wall thickness", thick, "length"), ("Wall modulus E", E / 1e6, "modulus"), ("Distance from the wall to the building", a, "length"), ("Building length away from the wall", length, "length"),
                        ("Bay length used", bay, "length"), ("Building height", height, "length")):
        if v is not None:
            rep.input(label, v, k)
    rep.input("Settlement profile", "Concave trough (Hsieh and Ou)" if concave else "UFC 3-220-20", "text")
    rep.refs += ["excavation-movement", "excavation-profile", "excavation-damage"] + (["excavation-deep-beam"] if height else [])

    fs = None
    if soil == "soft":
        fs = r.opt("heave_fs", "Basal heave factor of safety", "factor", positive=True, hi=100)
        given = fs is not None
        if not given:
            su = r.num("su", "Undrained strength Su", "stress", positive=True)
            fs = heave_fs(su, gamma, H, r.num("surcharge", "Surcharge", "stress", 0.0, lo=0), r.opt("width", "Excavation width B", "length", positive=True), r.opt("firm_depth", "Depth from the base to firm soil", "length", positive=True))
            rep.input("Undrained strength Su", su, "stress")
        rep.check("Basal heave", fs, 1.5, "factor", ">=", "Entered" if given else "Flexible wall in uniform clay, UFC 3-220-20 Figure 2-7(b)")
        rep.rule("Basal heave", "FS ≥ 1.5", "UFC 3-220-20 §2-4.3", False)
        est = [("Average (chart, basal heave and wall stiffness)", chart_movement(K, fs), soft_settlement(fs)), ("Upper end of the case records", max(chart_movement(K, fs), 0.02), 0.02)]
        if fs < 0.9:
            rep.warnings.append(f"The basal heave FS is {fs:.2f}, below the range of the chart (0.9). The base is close to failure and movements cannot be estimated: improve the support first.")
        if not 10 <= K <= 3000:
            rep.warnings.append(f"The normalized wall stiffness {K:.0f} is outside the chart (10 to 3000). The value at the edge of the chart is used.")
        if est[0][1] >= 0.0299:
            rep.warnings.append("The wall movement is at the top of the chart: 3% of H or more.")
    else:
        est = [("Average of the case records", *TYPICAL[soil]), ("Upper end of the case records", *UPPER[soil])]
    base = est[1 if case == "upper" else 0]
    dh, dv = base[1] * H, base[2] * H
    source_h = source_v = base[0]
    if own_h:
        dh, source_h = own_h / 1000, "Entered"
        dv, source_v = SETTLEMENT_RATIO * dh, "75% of the entered wall movement"
    if own_v:
        dv, source_v = own_v / 1000, "Entered"
    g = Ground(H, soil, concave, dh, dv)
    b = g.building(a, length, bay)
    front, back = a, a + length
    dclass = class_of(b["strain"] * 1000, LIMITS)

    rep.checks.append({"label": "Angular distortion of the building", "value": _slope(b["beta"]), "required": f"≤ {_slope(beta_lim)}", "status": "OK" if b["beta"] <= beta_lim * (1 + 1e-9) else "NG", "detail": "Tilt is not taken off, which is on the safe side"})
    rep.checks.append({"label": "Building damage class", "value": CLASSES[dclass], "required": f"{CLASSES[allowed]} or better", "status": "OK" if dclass <= allowed else "NG", "detail": f"Largest tensile strain {b['strain'] * 1000:.2f} × 10⁻³"})
    rep.rule("Protect neighboring property", "Excavation must not remove support from a neighboring foundation unless it is underpinned or protected", "IBC 2024 §1804.1", True)
    rep.rule("Angular distortion", f"≤ {_slope(beta_lim)} (entered). 1/500 is the limit for new buildings", "UFC 3-220-01", False)
    rep.rule("Damage class", f"{CLASSES[allowed]} or better (entered)", "UFC 3-220-20 Figure 2-14", False)

    rep.value("Largest wall movement", dh * 1000, "settlement", f"{dh / H:.2%} of H. {source_h}")
    rep.value("Largest ground settlement", dv * 1000, "settlement", f"{dv / H:.2%} of H. {source_v}")
    rep.value("Normalized wall stiffness", K, "factor", "EI/(γ·h⁴): above 200 is stiff, below 50 is flexible")
    rep.value("Settlement at the front of the building", float(g.settlement(front)) * 1000, "settlement")
    rep.value("Settlement at the back of the building", float(g.settlement(back)) * 1000, "settlement")
    rep.value("Horizontal strain in the worst bay", f"{b['eps_i'] * 1000:.2f} × 10⁻³", "text", f"Bay starts {f(b['at'], 'length')} from the wall")
    factor = min(beta_lim / b["beta"] if b["beta"] > 0 else math.inf, LIMITS[allowed] / 1000 / b["strain"] if b["strain"] > 0 else math.inf)
    if math.isfinite(factor):
        rep.value("Wall movement at which the building limits are reached", factor * dh * 1000, "settlement", "Same ratio of settlement to wall movement. Use it to set alert levels for monitoring")
    beam = None
    if height:
        beam = g.deep_beam(a, length, height)
        rep.value("Damage class, deep beam method", BEAM_CLASSES[class_of(beam["strain"] * 100, BEAM_LIMITS)], "text", f"Second opinion: {beam['shape'].lower()}, deflection ratio {_slope(beam['ratio'])}, tensile strain {beam['strain'] * 100:.3f}%")

    extent = H * (4 if concave else {"sand": 2, "stiff": 3, "soft": 1.5}[soil])
    if a >= extent:
        rep.notes.append(f"The building is outside the zone of movement, which ends {f(extent, 'length')} from the wall.")
    if bay > length * 0.999 and back > extent > front + 1e-9 or (bay > length * 0.999 and soil == "soft" and front < 0.75 * H < back):
        rep.warnings.append("The ground slope changes below the building. The whole length was taken as one bay, which averages the slope: enter the distance between columns or cross walls as the bay length for a sharper check.")
    if soil != "soft" and max(dh, dv) > 0.0051 * H:
        rep.warnings.append("The movement is larger than 0.5% of H, beyond the usual records for this soil.")
    rep.notes += ["These are empirical estimates for good workmanship. Lowered groundwater, loss of soil through the wall, late supports and wall installation can add movement and are not included.",
                  "Buildings on shallow foundations are assumed to follow the ground. Their weight and stiffness are not considered.",
                  "The damage chart was made for masonry bearing walls. Frames, heritage buildings, pipes and tunnels need their own limits.",
                  "For final design of a sensitive case use a staged soil-structure analysis and enter its wall movement here, then check with monitoring."]

    marks = sorted({0.0, 0.5 * H, 0.75 * H, H, 1.5 * H, 2 * H, 3 * H, front, back})
    names = {front: "Front of building", back: "Back of building", 0.0: "Wall"}
    rep.table("Ground movement behind the wall", [("Point", "text"), ("Distance", "length"), ("Settlement", "settlement"), ("Horizontal", "settlement")],
              [[names.get(d, f"{d / H:g} H"), d, float(g.settlement(d)) * 1000, float(g.horizontal(d)) * 1000] for d in marks])
    ways = [(n, x * H, y * H) for n, x, y in est]
    if own_h or own_v:
        ways.append(("Used here (entered)", dh, dv))
    rows = []
    for n, x, y in ways:
        w = Ground(H, soil, concave, x, y).building(a, length, bay)
        rows.append([n, x * 1000, y * 1000, _slope(w["beta"]), CLASSES[class_of(w["strain"] * 1000, LIMITS)]])
    alt = Ground(H, soil, not concave, dh, dv).building(a, length, bay)
    rows.append([f"Used movements with the {'UFC' if concave else 'concave'} profile", dh * 1000, dv * 1000, _slope(alt["beta"]), CLASSES[class_of(alt["strain"] * 1000, LIMITS)]])
    rep.table("Comparison of estimates", [("Estimate", "text"), ("Wall movement", "settlement"), ("Settlement", "settlement"), ("Angular distortion", "text"), ("Damage class", "text")], rows)

    _draw_section(rep, g, a, length, height, extent)
    _draw_damage(rep, g, b, a, length, bay, allowed)
    if soil == "soft":
        _draw_chart(rep, K, fs, dh / H)
    rep.raw.update(dh=dh, dv=dv, K=K, fs=fs, beta=b["beta"], strain=b["strain"], eps=b["eps_i"], damage=CLASSES[dclass], beam=beam, factor=factor,
                   front=(float(g.settlement(front)), float(g.horizontal(front))), back=(float(g.settlement(back)), float(g.horizontal(back))))
    return rep


# ---------------------------------------------------------------------------
# Figures
# ---------------------------------------------------------------------------
def _draw_section(rep: Report, g: Ground, a: float, length: float, height: Optional[float], extent: float) -> None:
    us, H = rep.units, g.H
    u = lambda v: gc.from_si(v, "length", us)
    m = lambda v: gc.from_si(1000 * v, "settlement", us)
    far = max(1.15 * extent, 1.12 * (a + length), 1.6 * H)
    left, tall = 0.45 * H, height or 0.6 * H
    shown = min(tall, 1.1 * H)
    big = 0.28 * H / max(g.dv, g.dh)  # drawing scale of the movements
    fig, ax = gc.new_figure(11.5, 8.2, 1)
    fig.clf()
    ax = fig.subplots(2, 1, gridspec_kw=dict(height_ratios=(1.25, 1)), sharex=True)
    s = ax[0]
    x = np.linspace(0, far, 400)
    ground = big * g.settlement(x)
    s.fill_between(u(1.0) * x, u(1.0) * ground, u(1.6 * H), color=gc.C_SAND if g.soil == "sand" else gc.C_CLAY, lw=0)
    s.fill_between([-u(left), 0], u(H), u(1.6 * H), color=gc.C_SAND if g.soil == "sand" else gc.C_CLAY, lw=0)
    in_front = -big * g.dh * (1.0 if g.soil == "soft" else 0.35)
    s.plot([-u(left), u(in_front)], [u(H)] * 2, color=gc.INK, lw=1.6)
    s.plot([0, u(far)], [0, 0], color=gc.MUTED, lw=1, ls=(0, (4, 3)))
    s.plot(u(1.0) * x, u(1.0) * ground, color=gc.C_ACTIVE, lw=2.2)
    z = np.linspace(0, 1.45 * H, 120)
    bulge = np.interp(z / H, [0, 0.3, 0.7, 1.0, 1.25, 1.45], [0.35, 0.7, 0.98, 1.0, 0.5, 0.15]) if g.soil == "soft" else np.interp(z / H, [0, 0.5, 1.0, 1.45], [1.0, 0.75, 0.35, 0.0])
    s.plot([0, 0], [0, u(1.45 * H)], color=gc.MUTED, lw=1, ls=(0, (4, 3)))
    wall = -u(1.0) * big * g.dh * bulge
    deep = z >= ground[0]
    s.fill_betweenx(u(1.0) * z[deep], wall[deep], 0, color=gc.C_SAND if g.soil == "sand" else gc.C_CLAY, lw=0)
    s.plot(wall, u(1.0) * z, color=gc.C_WATER, lw=3.2)
    front, back = big * float(g.settlement(a)), big * float(g.settlement(a + length))
    s.fill([u(a), u(a + length), u(a + length), u(a)], [u(front), u(back), u(back - shown), u(front - shown)], color=gc.C_CONCRETE, ec=gc.INK, lw=1.3, zorder=3)
    s.text(u(a + length / 2), u(0.5 * (front + back) - shown / 2), "Building", ha="center", va="center", fontsize=9.5, zorder=4)
    s.text(-u(left * 0.94), u(H * 1.42), f"H = {gc.show_text(H, 'length', us)}", fontsize=9)
    s.text(-u(left * 0.94), -u(0.07 * H), f"wall {gc.show_text(1000 * g.dh, 'settlement', us)}", fontsize=9, color=gc.INK)
    s.set_ylim(u(1.6 * H), -u(max(shown * 1.1, 0.25 * H)))
    s.set_xlim(-u(left), u(far))
    s.yaxis.set_major_formatter(lambda v, _: f"{v:g}" if v >= 0 else "")
    for axis in ax:
        axis.spines[["top", "right"]].set_visible(False)
    s.set_ylabel(f"Depth ({gc.unit_label('length', us)})")
    s.set_title("Movements drawn much larger than real", fontsize=10.5, loc="left", fontweight="bold")
    p = ax[1]
    p.axvspan(u(a), u(a + length), color=gc.C_CONCRETE, alpha=0.45, lw=0)
    p.text(u(a + length / 2), 0.03, "building", transform=p.get_xaxis_transform(), ha="center", fontsize=9)
    p.plot(u(1.0) * x, m(1.0) * g.settlement(x), color=gc.C_ACTIVE, lw=2.2, label="Settlement, used")
    p.plot(u(1.0) * x, m(1.0) * g.horizontal(x), color=gc.C_WATER, lw=2, label="Horizontal, toward the wall")
    other = Ground(H, g.soil, not g.concave, g.dh, g.dv)
    p.plot(u(1.0) * x, m(1.0) * other.settlement(x), color=gc.C_ACTIVE, lw=1.3, ls=(0, (4, 3)), label=f"Settlement, {'UFC' if g.concave else 'concave'} profile")
    p.set_ylim(1.15 * m(max(g.dv, g.dh)), 0)
    p.grid(True, color=gc.GRID, lw=0.8)
    p.set_axisbelow(True)
    p.set_xlabel(f"Distance from the wall ({gc.unit_label('length', us)})")
    p.set_ylabel(f"Movement ({gc.unit_label('settlement', us)})")
    p.legend(fontsize=9, frameon=True, facecolor="white", edgecolor="none", loc="lower right")
    fig.tight_layout()
    rep.figure("Excavation, ground movement and building", fig, "The wall shape is schematic: only its largest movement is estimated.")


def _draw_damage(rep: Report, g: Ground, b: Dict[str, float], a: float, length: float, bay: float, allowed: int) -> None:
    us = rep.units
    u = lambda v: gc.from_si(v, "length", us)
    fig, ax = gc.new_figure(12, 4.9, 2, (1, 1.15))
    shades = ["#dff1e4", "#eef3cf", "#fbe9b8", "#f8cfae", "#eeb1ab"]
    c = ax[0]
    top_b = max(8.0, 1.25e3 * b["beta_i"])
    top_e = max(5.0, 1.25e3 * b["eps_i"])
    B, E = np.meshgrid(np.linspace(0, top_b, 220), np.linspace(0, top_e, 220))
    P = principal_strain(B, E)
    c.contourf(B, E, P, levels=[0, *LIMITS, 1e6], colors=shades)
    c.contour(B, E, P, levels=LIMITS, colors=gc.INK, linewidths=1.0)
    for name, bx, ey in (("Slight", 1.55, 0.72), ("Moderate to severe", 3.5, 1.0), ("Severe to very severe", 0.7 * top_b, 0.55 * top_e)):
        if top_b < 11 or name.startswith("Severe"):
            c.text(bx, ey, name, fontsize=8.5, ha="center", va="center")
    c.plot([1e3 * b["beta_i"]], [1e3 * b["eps_i"]], "o", ms=10, color=gc.C_ACTIVE, mec=gc.INK, zorder=5, label="This building, worst bay")
    c.set_xlim(0, top_b)
    c.set_ylim(0, top_e)
    c.set_xlabel("Angular distortion (× 0.001)")
    c.set_ylabel("Horizontal strain (× 0.001)")
    c.set_title(CLASSES[class_of(b["strain"] * 1000, LIMITS)] + " damage", fontsize=10.5, loc="left", fontweight="bold")
    c.legend(fontsize=8.5, frameon=True, facecolor="white", edgecolor="none", loc="upper right")
    d = ax[1]
    far = max(1.4 * a, 3.2 * g.H)
    xs = np.linspace(0, far, 90)
    strain = np.array([1e3 * g.building(float(x), length, bay)["strain"] for x in xs])
    top = 1.2 * max(strain.max(), 1e3 * b["strain"], LIMITS[allowed])
    edges = [0, *LIMITS, max(top, 9)]
    for lo, hi, col, name in zip(edges[:-1], edges[1:], shades, CLASSES):
        if lo < top:
            d.axhspan(lo, min(hi, top), color=col, lw=0)
            if min(hi, top) - lo > 0.055 * top:
                d.text(u(far) * 0.985, 0.5 * (lo + min(hi, top)), name, ha="right", va="center", fontsize=8.5, zorder=4, bbox=dict(boxstyle="round,pad=0.15", fc=col, ec="none"))
    d.plot(u(1.0) * xs, strain, color=gc.INK, lw=2, label="Same building at other distances")
    d.plot([u(a)], [1e3 * b["strain"]], "o", ms=10, color=gc.C_ACTIVE, mec=gc.INK, zorder=5, label="This building")
    d.axhline(LIMITS[allowed], color=gc.C_WARN, lw=1.5, ls=(0, (5, 3)), label="Accepted limit")
    d.set_xlim(0, u(far))
    d.set_ylim(0, top)
    d.set_xlabel(f"Distance from the wall to the building ({gc.unit_label('length', us)})")
    d.set_ylabel("Largest tensile strain (× 0.001)")
    d.set_title("Effect of distance", fontsize=10.5, loc="left", fontweight="bold")
    d.legend(fontsize=8.5, frameon=False, loc="upper center", bbox_to_anchor=(0.5, -0.16), ncol=3)
    fig.tight_layout()
    rep.figure("Building damage", fig, "Damage classes after Boscardin and Cording (1989), as given in UFC 3-220-20 Figure 2-14.")


def _draw_chart(rep: Report, K: float, fs: float, used: float) -> None:
    fig, a = gc.new_figure(7.8, 4.8)
    for k, (x, y) in CHART.items():
        a.plot(x, y, color=gc.C_WATER, lw=1.6)
        a.text(x[-1] * 1.07, y[-1] + {2.0: 0.02, 3.0: -0.05}.get(k, 0), f"FS {k:.1f}", fontsize=8.5, va="center")
    at = min(max(K, 10), 3000)
    a.plot([at], [100 * chart_movement(K, fs)], "o", ms=10, color=gc.C_ACTIVE, mec=gc.INK, zorder=5, label=f"This wall, basal heave FS {fs:.2f}")
    if abs(used - chart_movement(K, fs)) > 1e-6:
        a.axhline(100 * used, color=gc.C_WARN, lw=1.4, ls=(0, (5, 3)), label="Movement used")
    a.set_xscale("log")
    a.set_xlim(10, 6000)
    a.set_ylim(0, 3)
    a.xaxis.set_major_formatter(lambda v, _: f"{v:g}")
    a.grid(True, color=gc.GRID, lw=0.8)
    a.set_axisbelow(True)
    a.set_xlabel("Normalized wall stiffness EI/(γ·h⁴), log scale")
    a.set_ylabel("Largest wall movement (% of H)")
    a.legend(fontsize=9, frameon=True, facecolor="white", edgecolor="none", loc="upper right")
    fig.tight_layout()
    rep.figure("Wall movement in soft to medium clay", fig, "Curves read from UFC 3-220-20 Figure 2-13 (Clough and others).")
