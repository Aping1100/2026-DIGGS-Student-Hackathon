"""Checks of the design tools against published worked examples and closed-form answers.

Run from submissions/dalah_san:  python -m unittest discover tests
Expected numbers are the answers printed in the cited books. Only inputs and answers are used here.
"""
import io
import math
import re
import sys
import unittest
from unittest import mock
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import numpy as np
import openpyxl
from flask import Flask

import diggs_layers
import embedded_wall as ew
import excavation_movement as em
import foundation_settlement as fs
import geo_common as gc
import liquefaction as lq
import liquefaction_effects as le
import mse_wall as mw
import pile_foundation as pf
import pile_lateral as pl
import pile_settlement as ps
import retaining_wall as rw
import shallow_foundation as sf
import overall_stability as overall
import slope_stability as ss
import soil_nail as sn
import support_design as sd
import usgs_mw
from routes import diggs_routes, usgs_routes
from routes.design_routes import design_bp

FT, PSF, KIP = 0.3048, 0.0478803, 4.44822


def sand(top, bottom, gamma, phi):
    return ew.Layer("S", top, bottom, gamma, True, 0, phi, 0)


def clay(top, bottom, gamma, su):
    return ew.Layer("C", top, bottom, gamma, False, 0, 0, su)


def square(D):
    return pf.Pile("square", "driven-high", D, 4 * D, D * D, D * D, D ** 4 / 12, 21e6, 24)


def circle(D):
    A = math.pi * D * D / 4
    return pf.Pile("circular", "driven-high", D, math.pi * D, A, A, math.pi * D ** 4 / 64, 21e6, 24)


class Base(unittest.TestCase):
    def near(self, value, expected, percent):
        self.assertLess(abs(value - expected), abs(expected) * percent / 100, f"{value} is not within {percent}% of {expected}")


class RetainingWall(Base):
    def test_das_example_13_1(self):
        st = rw.analyse(dict(stem_height=6, stem_top=.5, stem_bottom=.7, base_thickness=.7, toe=.7, heel=2.6, embedment=1.5,
                            backfill_slope=10, gamma_c=23.58, gamma1=18, phi1=30, gamma2=19, phi2=20, c2=40, passive_fraction=1)).raw["static"]
        for key, expected in dict(FSo=2.98, FSs=2.73, e=0.406, qtoe=189.2, qheel=45.99, FSb=3.02).items():
            with self.subTest(key):
                self.near(st[key], expected, 1)


class EmbeddedWall(Base):
    def cantilever(self, ground, D, M, percent):
        L = ew.cantilever_length(ground, 1.0)
        self.near(L - ground.De, D, percent)
        if M:
            sm = ew.shear_moment(ew.cantilever_state(ground, L, 1.0), L)
            self.near(max(abs(sm["M"])), M, percent)

    def test_das_14_1_sand_with_water(self):
        self.cantilever(ew.Ground([sand(0, 2, 15.9, 32), sand(2, 30, 19.33, 32)], 5, 2, 2), 5.46, 209.39, 2)

    def test_das_14_4_wall_in_clay(self):
        # Submerged unit weights stand in for the book's effective overburden
        g = ew.Ground([sand(0, 2, 15.9, 32), sand(2, 5, 9.52, 32), clay(5, 30, 9.52, 47)], 5, 99, 99, allow_tension=True)
        self.cantilever(g, 2.13, 103.59, 1)

    def test_das_14_6_clay_no_water(self):
        g = ew.Ground([sand(0, 6, 16, 30), clay(6, 40, 17, 95)], 6, 99, 99, allow_tension=True)
        self.cantilever(g, 2.1, 208.23, 3)

    def test_kickout_closed_form(self):
        g = ew.Ground([sand(0, 50, 18, 30)], 10, 99, 99)
        k = ew.kickout(g, 15, 7, 1)
        self.near(k["Ma"], 18 / 3 * ((15 ** 3 - 7 ** 3) / 3 - 7 * (15 ** 2 - 7 ** 2) / 2), .1)
        self.near(k["Mp"], 3 * 18 * (5 ** 3 / 3 + 3 * 5 ** 2 / 2), .1)

    def test_passive_side_only_is_factored(self):
        g = ew.Ground([sand(0, 50, 18, 30)], 10, 99, 99)
        full, half = ew.kickout(g, 15, 7, 1), ew.kickout(g, 15, 7, 2)
        self.near(half["Ma"], full["Ma"], .001)
        self.near(half["Mp"], full["Mp"] / 2, .001)
        self.near(ew.kickout_fs(g, 15, 7, 0), full["Mp"] / full["Ma"], .1)

    def test_heave_ufc_figure_2_7(self):
        g = ew.Ground([clay(0, 50, 17, 50)], 10, 99, 99, q=10, cw_su=.5)
        B1, load = .7 * 12, 17 * 10 + 10
        self.near(ew.heave(g, 16, 12, False)["fs"], (5.7 * 50 * B1 + 50 * 10) / (load * B1), .1)
        self.near(ew.heave(g, 16, 12, True)["fs"], (5.7 * 50 * B1 + 50 * 10 + 1.5 * 50 * 6) / (load * B1), .1)
        self.near(ew.heave(g, 16, None, True)["fs"], 5.7 * 50 / load, .1)

    def test_heave_with_sand_below_the_clay(self):
        g = ew.Ground([clay(0, 14, 17, 50), sand(14, 50, 19, 34)], 10, 99, 99)
        self.assertEqual(ew.heave(g, 12, 30, True)["B1"], 2)
        self.assertEqual(ew.heave(g, 12, 30, False)["B1"], 4)
        self.assertTrue(math.isinf(ew.heave(g, 16, 30, True)["fs"]))
        self.assertIsNone(ew.heave(ew.Ground([sand(0, 50, 18, 30)], 10, 99, 99), 16, 30, True))


class EarthPressure(Base):
    WALL = dict(de=12, dl=26, ds=9.5, d1=2, dw_ret=30, dw_exc=30, width=20, delta_a=1 / 3, delta_p=1 / 2, cw_c=2 / 3, cw_su=2 / 3)

    def test_log_spiral_against_ufc_table_4_2(self):
        for phi, ka, kp in ((30, 0.31, 6.5), (35, 0.26, 10.5), (40, 0.22, 18), (45, 0.19, 35)):  # delta = phi
            with self.subTest(phi):
                self.near(gc.log_spiral_ka(phi, 1), ka, 5.5)
                self.near(gc.log_spiral_kp(phi, 1), kp, 6)
        self.near(gc.log_spiral_ka(30, 0), 1 / 3, 1)
        self.near(gc.log_spiral_kp(30, 0), 3, 0.1)

    def test_at_rest(self):
        self.near(gc.at_rest_k0(30), 0.5, 0.01)
        self.near(gc.at_rest_k0(30, 4), 1.0, 0.01)

    def envelopes(self, layers):
        rep = ew.supported_report(dict(self.WALL, layers=layers))
        table = next(t for t in rep.tables if t["title"].startswith("Soil load on the wall"))
        return {r[0]: r for r in table["rows"]}, table["note"]

    def test_apparent_pressure(self):
        # hand values: sand 0.65*Ka*gamma*H, stiff clay 0.4*gamma*H
        rows, _ = self.envelopes([dict(code="SM", type="D", bottom=60, gamma=18, c=0, phi=30)])
        self.near(float(rows["Braced (Terzaghi-Peck)"][1]), 0.65 / 3 * 18 * 12, 0.5)
        self.near(float(rows["Braced (Terzaghi-Peck)"][2]), float(rows["Anchored (FHWA)"][2]), 0.5)
        rows, note = self.envelopes([dict(code="CL", type="U", bottom=60, gamma=18, su=90)])
        self.assertIn("stiff clay", note)
        self.near(float(rows["Anchored (FHWA)"][1]), 0.4 * 18 * 12, 0.5)
        rows, _ = self.envelopes([dict(code="CL", type="U", bottom=60, gamma=18, su=45)])
        self.near(float(rows["Anchored (FHWA, Henkel)"][1]), 0.22 * 18 * 12, 0.5)  # 4 < N < 5.14

    def test_every_method_changes_the_retaining_wall(self):
        fs = {}
        for m in rw.METHODS:
            fs[m] = rw.analyse(dict(stem_height=6, stem_top=.5, stem_bottom=.7, base_thickness=.7, toe=.7, heel=3.2, embedment=1.5, backfill_slope=0, gamma_c=23.6,
                                    gamma1=18, phi1=30, gamma2=19, phi2=20, c2=40, surcharge=10, pressure_method=m, soil_class="SM")).raw["static"]["FSs"]
        self.assertGreater(fs["Rankine"], fs["At-rest"])
        self.assertGreater(fs["Rankine"], fs["IBC active"])
        self.assertGreater(fs["IBC active"], fs["IBC at-rest"])


class Diggs(Base):
    DATA = dict(borehole_name="B-1", location=dict(total_depth_uom="ft"), spt_raw=[dict(depth_from=5, depth_to=6.5, spt_n=20), dict(depth_from=22, depth_to=24, spt_n=10)],
                layers=[dict(depth_from=0, depth_to=10, soil_class="SM", unit_weight_tf_m3=1.9), dict(depth_from=10, depth_to=20, soil_class="SM"),
                        dict(depth_from=20, depth_to=30, soil_class="CL"), dict(depth_from=30, depth_to=40, soil_class="CH")])

    def test_layers_are_si_and_estimates_are_marked(self):
        r = diggs_layers.design_layers(self.DATA)
        sm, cl, ch = r["layers"]
        self.near(sm["bottom"], 6.096, 0.01)
        self.near(sm["gamma"], 1.9 * 9.80665, 0.1)
        self.near(cl["su"], 60, 0.1)  # 6 kPa per blow
        n1 = 20 * math.sqrt(101.325 / (sm["gamma"] * 3.048))
        self.near(sm["phi"], 27.1 + 0.3 * n1 - 0.00054 * n1 ** 2, 0.5)
        self.assertIsNone(ch["su"])
        text = " ".join(r["notes"])
        self.assertIn("clay layer 3", text)
        self.assertIn("estimates", text)

    def test_pocket_penetrometer_only_when_asked(self):
        pen = ([(32, 2 * 95.7605), (36, 95.7605)], "tsf", True)
        r = diggs_layers.design_layers(self.DATA, pen)
        self.assertIsNone(r["layers"][2]["su"])
        self.assertIn("layer 3", r["pocket_pen"])
        r = diggs_layers.design_layers(self.DATA, pen, True)
        self.near(r["layers"][2]["su"], 1.5 * 95.7605 / 2, 0.1)
        self.near(r["layers"][1]["su"], 60, 0.1)  # SPT keeps priority
        self.assertIn("14 times lower", " ".join(r["notes"]))

    def test_upload_import_and_other_visitors_files(self):
        app = Flask(__name__)
        app.register_blueprint(diggs_routes.diggs_bp)
        client = app.test_client()
        source = Path(__file__).resolve().parents[3] / "data" / "DIGGS_Student_Hackathon_small.XML"
        if not source.exists():
            self.skipTest("sample file not here")
        done = client.post("/api/diggs/upload-xml", data={"file": (io.BytesIO(source.read_bytes()), "my site.xml")}).get_json()
        name = done["data"]["filename"]
        folder = Path(diggs_routes.__file__).resolve().parents[1] / ".diggs_cache"
        try:
            client.post("/api/diggs/clear-uploads")  # another visitor opens an old copy of the page
            listed = lambda q: [f["name"] for f in client.get("/api/diggs/list-xml" + q).get_json()["data"]["files"]]
            self.assertIn(name, listed("?mine=" + name))
            self.assertNotIn(name, listed(""))
            holes = client.get("/api/diggs/borehole-names?xml_file=" + name).get_json()["data"]["boreholes"]
            self.assertTrue(holes)
            got = client.post("/api/diggs/soil-layers", json=dict(xml_file=name, feature_id=holes[0]["id"])).get_json()
            self.assertTrue(got["data"]["layers"])
        finally:
            (folder / "uploads" / name).unlink(missing_ok=True)
            (folder / name).with_suffix(".db").unlink(missing_ok=True)

    def test_wrong_files_give_a_message(self):
        app = Flask(__name__)
        app.register_blueprint(diggs_routes.diggs_bp)
        client = app.test_client()
        for body, word in ((b"<a><b></a>", "not valid XML"), (b"<a><b/></a>", "No borehole")):
            res = client.post("/api/diggs/upload-xml", data={"file": (io.BytesIO(body), "x.xml")})
            self.assertEqual(res.status_code, 400)
            self.assertIn(word, res.get_json()["message"])
        self.assertEqual(client.get("/api/diggs/borehole-names?xml_file=upload_gone.xml").status_code, 404)


class Pile(Base):
    def test_das_9_1_tip_in_sand(self):
        s = pf.Site([pf.Soil("S", 0, 50, 18, True, 35, 0, 1)], 999, 0, "alpha", .8, 1.3)
        self.near(pf.tip_resistance(s, square(.407), 20)[0], 829, 1)

    def test_das_9_5_shaft_in_sand(self):
        s = pf.Site([pf.Soil("S", 0, 50, 18, True, 35, 0, 1)], 999, 0, "alpha", .8, 1.3)
        self.near(pf.capacity(s, square(.407), 20)["Qs"], 2094, 1)

    def test_das_9_13_settlement(self):
        p = pf.Pile("circular", "driven-high", .356, 1.168, .1045, .1045, 1, 21e6, 24)
        self.near(sum(pf.settlement(152, 350, 21, p, 25000, .35, .62)) * 1000, 19.69, 1)

    def test_das_9_19_drag_from_fill(self):
        s = pf.Site([pf.Soil("F", 0, 2, 16, True, 32, 0, 1), pf.Soil("S", 2, 40, 17, True, 30, 0, 1)], 999, 0, "beta", .8, None)
        beta = (1 - math.sin(math.radians(32))) * math.tan(math.radians(.6 * 32))
        self.near(pf.downdrag(s, circle(.305), 20, 0, 2, beta, True)["Qn"], 5.02, 1)

    def test_das_9_20_neutral_plane(self):
        s = pf.Site([pf.Soil("F", 0, 2, 16.5, True, 30, 0, 1), pf.Soil("C", 2, 40, 17.2, False, 0, 30, 1)], 2, 0, "beta", .8, None)
        beta = (1 - math.sin(math.radians(34))) * math.tan(math.radians(.6 * 34))
        d = pf.downdrag(s, circle(.305), 20, 2, 20, beta, False)
        self.near(d["neutral"] - 2, 11.75, 1)
        self.near(d["Qn"], 140.75, 1)

    def test_das_9_21_group(self):
        s = pf.Site([pf.Soil("C", 0, 15 * FT, 18, False, 0, 1050 * PSF, 1), pf.Soil("C", 15 * FT, 200 * FT, 18, False, 0, 1775 * PSF, 1)], 99, 0, "alpha", .8, None)
        p = square(14 / 12 * FT)
        self.near(12 * pf.capacity(s, p, 60 * FT)["Qu"] / KIP, 3141.9, 3)
        self.near(pf.group_block(s, p, 60 * FT, 3, 4, 35 / 12 * FT)["total"] / KIP, 4313, 2)

    def test_broms_short_pile_in_clay(self):
        D = 42 / 12
        self.near(pf.broms(False, D, 30, 2.5, False, su=2, My=None)["Hu"] / (2 * D * D), 18, 2)


class PileLateral(Base):
    """p-y analysis against closed-form answers and the load tests in FHWA/RD-85/106, Chapter 9."""

    IN, LBIN2 = 0.0254, 4.4482216e-3 * 0.0254 ** 2

    def linear(self, k, b=.5):
        s = mock.Mock(b=b)
        s.p = lambda y: k * np.abs(y)
        return s

    def test_beam_with_constant_springs(self):
        EI, k = 5e4, 1e4
        b = (k / 4 / EI) ** .25
        for fixed, arm, y in ((False, 0, 2 * b / k), (False, 1.5, 2 * b / k * (1 + 1.5 * b)), (True, 1.5, b / k)):
            beam = pl.Beam(EI, 25, 0, fixed, arm)
            r = beam.push(self.linear(k), [.01], [1.0])
            self.near(.01 / r["H"][0], y, 1)
            self.near(r["V"][0][-1] / r["H"][0] + 1, 1, .1)

    def test_axial_load_makes_the_pile_softer(self):
        load = [pl.Beam(5e4, 25, Q, False, 0).push(self.linear(1e4), [.01], [1.0])["H"][0] for Q in (0, 2000)]
        self.assertLess(load[1], load[0])

    def test_elastic_springs_turn_with_the_moment(self):
        # Hetenyi: a load above the head moves the head more, not less
        EI, k, H = 5e4, 1e4, 50
        b = (k / 4 / EI) ** .25
        for e in (0, 1, 2):
            self.near(pf.elastic_lateral(EI, 25, H, H * e, lambda z: k, False)["y"][0], 2 * H * b / k * (1 + e * b), 1)

    def solve(self, length, D, EI, layers, gamma, arm, load, water=0, y_max=8, **kw):
        beam = pl.Beam(EI * self.LBIN2, length * FT, 0, False, arm * FT)
        springs = pl.make_springs(layers, lambda z: np.asarray(z, float) * gamma * .1570875, water, D * FT, beam.z, **kw)
        r = pl.solve_group(pl.responses(beam, springs, [1.0], y_max * self.IN), [1], load * KIP)
        return r["y_head"] / self.IN, r["Mmax"][0] / KIP / self.IN * 1000

    def clay(self, su, eps):
        return [pl.Layer(0, 100, False, 0, su * PSF, eps)]

    def test_sabine_soft_clay(self):  # Fig. 9.34b, computed curve
        for load, y in ((10, .97), (15, 2.1), (20, 4.0)):
            self.near(self.solve(36, 12.75 / 12, 10.9e9, self.clay(300, .007), 35, 1, load)[0], y, 12)

    def test_lake_austin_moment(self):  # Fig. 9.33, static
        self.near(self.solve(42, 12.75 / 12, 10.9e9, self.clay(800, .012), 50, .25, 16, clay_curve=pl.SOFT)[1], 8.0e5, 6)

    def test_mustang_island_sand(self):  # Figs. 9.50b and 9.51, computed and measured
        sand = [pl.Layer(0, 100, True, 39, 0, 0)]
        for load, y, m in ((20, .22, 1.13e6), (40, .62, 2.6e6), (60, 1.17, 4.35e6)):
            got = self.solve(69, 2, 5.68e10, sand, 66, 1, load, sand_curve=pl.REESE)
            self.near(got[0], y, 10)
            self.near(got[1], m, 6)

    def test_stiff_clay_example_with_cycles(self):  # Section 6.5 and Fig. 6.13
        y, m = self.solve(60, 2, 7.39e10, self.clay(1000, .01), 110, 3.02e7 / 35000 / 12, 35, 999, 30, clay_curve=pl.STIFF, cyclic=True, cycles=1000)
        self.near(y, 16.8, 6)
        self.near(m, 3.17e7, 3)

    def test_sand_factors_and_k(self):
        for phi, s1, s2, s3 in ((30, 2.66667, 1.9117, 28.74513), (40, 4.38147, 4.62396, 104.14818)):  # Table 3.11
            c1, c2, c3 = pl.sand_factors(phi)
            self.near(c2, s1, .1), self.near(c1, s2, .1), self.near(c3, s3, .1)
        self.near(pl.sand_k(35, True) / pl.PCI, 85, 2)
        self.near(pl.sand_k(35, False) / pl.PCI, 142, 2)

    def test_stiff_clay_curve_table_6_2(self):
        # FHWA Table 6.2: p at the surface, 24 in and 96 in for a static movement of 0.6 and 9.6 in
        z = np.array([0, 24, 96]) * self.IN
        s = pl.make_springs(self.clay(1000, .01), lambda v: np.asarray(v, float) * 110 * .1570875, 999, 2 * FT, z, clay_curve=pl.STIFF)
        for y, want in ((.6, (250, 310, 490)), (9.6, (500, 620, 980))):
            for got, w in zip(s.p(np.full(3, y * self.IN)) / KIP * self.IN * 1000, want):
                self.near(got, w, 1)

    def test_splitting_a_layer_changes_nothing(self):
        z = np.linspace(0, 20, 60)
        sig = lambda v: np.asarray(v, float) * 9
        for sand in (True, False):
            one = pl.make_springs([pl.Layer(0, 30, sand, 34, 30, .01)], sig, 0, .8, z)
            two = pl.make_springs([pl.Layer(0, 3, sand, 34, 30, .01), pl.Layer(3, 30, sand, 34, 30, .01)], sig, 0, .8, z)
            np.testing.assert_allclose(two.pu, one.pu, rtol=.02, atol=.5)

    def test_group_factors(self):  # UFC 3-220-20 Tables 6-38 and B-32
        self.assertEqual([pl.row_factor(i, 3) for i in (1, 2, 3, 7)], [.8, .4, .3, .3])
        self.near(pl.row_factor(2, 4), .625, .1)
        self.assertEqual(pl.row_factor(4, 6.5), 1)
        self.near(sum(pl.row_factor(i, 3, "mokwa") for i in range(1, 8)) / 7, .593, .2)

    def test_characteristic_load(self):  # UFC 3-220-20 Example B-6: Pc = 265 kips, Mc = 45,457 in-kips
        EI = 4000 * 12 ** 4 / 12 * 1000 * self.LBIN2
        c = pl.characteristic_load(False, FT, EI, 5 * KIP, 0, False, 500 * PSF, factor=.593)
        self.near(c["Pc"] / KIP, 265, 1)
        self.near(c["Mc"] / KIP / self.IN, 45457, 1)

    def test_group_moves_more_and_the_leading_row_carries_more(self):
        rep = pf.analyse(dict(diameter=.6, length=15, n1=3, n2=2, spacing=1.8, lateral=40, layers=LAYERS))
        g, one = rep.raw["py"]["group"], rep.raw["py"]["single"]
        self.assertGreater(g["y_head"], one["y_head"])
        self.assertGreater(g["H"][0], g["H"][2])
        self.near(g["H"].mean(), 40, .2)
        side = pf.analyse(dict(diameter=.6, length=15, n1=3, n2=2, spacing=1.8, lateral=40, lateral_direction="y", layers=LAYERS))
        self.assertEqual(len(side.raw["py"]["factors"]), 2)

    def test_overload_is_reported(self):
        rep = pf.analyse(dict(diameter=.4, length=6, lateral=5000, layers=LAYERS))
        self.assertIsNone(rep.raw["py"]["group"])
        self.assertFalse(rep.passed)


class PileGroupSettlement(Base):
    def test_ufc_b5_neutral_plane(self):
        # 49 square 12 in piles, 65 ft; shaft load transfer 2, 2.9 and 6 kip/ft; tip 27 kips
        edges = np.linspace(0, 65, 651)
        mid = .5 * (edges[1:] + edges[:-1])
        f = np.where(mid < 40, 2, np.where(mid < 50, 2.9, 6)) * KIP / FT
        prof = dict(edges=edges * FT, f=f, h=np.diff(edges) * FT)
        for share, depth, force in ((0, 48, 120), (.5, 50, 126), (1, 52, 133)):
            z, P = ps.neutral_plane(prof, 1, 40 * KIP, share * 27 * KIP, 0)
            self.near(z / FT + 8, depth, 1.5)
            self.near(P / KIP, force, 1.5)

    def test_ufc_b5_consolidation(self):
        pcf = .1570875
        tops, mids = [42, 43, 45, 47, 51, 55, 61, 67, 75, 83, 91], [1737.5, 1820, 1930, 2095, 2315, 2590, 2920, 3305, 3745, 4185]
        soils = [pf.Soil("soft", 0, 40 * FT, 102.45 * pcf, False, 0, 24, 1), pf.Soil("stiff", 40 * FT, 42 * FT, 117.45 * pcf, False, 0, 140, 1, e0=0, Cc=.1, Cr=.01)]
        soils += [pf.Soil("stiff", a * FT, b * FT, 117.45 * pcf, False, 0, 140, (s + 5000) / s, e0=0, Cc=.1, Cr=.01) for a, b, s in zip(tops[:-1], tops[1:], mids)]
        site = pf.Site(soils, 0, 0, "alpha", .7, None, firm_base=True)
        r = ps.footing_settlement(site, 42 * FT, 18 * FT, 18 * FT, 1976 * KIP, 960 * PSF)
        self.near(r["total"] / FT, .15, 5)

    def test_das_9_23_group_consolidation(self):
        clay = lambda top, bot, g, cc, e0: pf.Soil("C", top, bot, g, False, 0, 50, 1, Cc=cc, e0=e0)
        soils = [pf.Soil("S", 0, 2, 16.2, True, 30, 0, 1), clay(2, 18, 18, .3, .82), clay(18, 22, 18.9, .2, .7), clay(22, 24, 19, .25, .75)]
        site = pf.Site(soils, 2, 1, "alpha", .7, None, firm_base=True)
        r = ps.footing_settlement(site, 11, 2.2, 3.3, 2000)
        # the book uses one slice per layer, which misses the high stress near the footing
        self.assertGreater(r["total"], .1835)
        self.near(r["layers"][0]["s0"], 134.8, 1)
        coarse = ps.footing_settlement(site, 11, 2.2, 3.3, 2000, dz=99)
        self.near(coarse["layers"][0]["comp"], .1624, 1)

    def test_table_6_32(self):
        sand, soft, firm = (lambda a, b: pf.Soil("S", a, b, 18, True, 32, 0, 1)), (lambda a, b: pf.Soil("C", a, b, 17, False, 0, 20, 1)), (lambda a, b: pf.Soil("C", a, b, 18, False, 0, 100, 1))
        site = lambda *s: pf.Site(list(s), 2, 0, "alpha", .7, None)
        for s, z1, z2 in ((site(sand(0, 40)), 12, 0), (site(firm(0, 40)), 12, 0), (site(soft(0, 6), firm(6, 40)), 14, 0), (site(soft(0, 6), sand(6, 20), soft(20, 30)), 6, 0),
                          (site(sand(0, 10), firm(10, 40)), 12, 4), (site(firm(0, 5), sand(5, 10), firm(10, 40)), 0, 12)):
            a, b, _ = ps.footing_rule(s, 18)
            self.near(a + 1, z1 + 1, .1), self.near(b + 1, z2 + 1, .1)

    def test_meyerhof(self):
        site = pf.Site([pf.Soil("SP", 0, 60, 20, True, 34, 0, 1, n60=20)], 999, 0, "alpha", .7, None)
        s, _ = ps.meyerhof(site, 15, 6000, 3, 3, 15)
        q, n = 6000 / 9 / 47.88026, 20 * math.sqrt(100 / (20 * 16.5))
        self.near(s / .0254, q * math.sqrt(3 / FT) * max(1 - 15 / 36, .5) / n, .1)

    def test_last_layer_continues_unless_the_base_is_firm(self):
        clay = lambda bot: [pf.Soil("C", 0, bot, 18, False, 0, 50, 1, Cc=.3, e0=.9)]
        got = [ps.footing_settlement(pf.Site(clay(b), 0, 0, "alpha", .7, None, firm_base=firm), 12, 5, 5, 4000)["total"] for b, firm in ((13, False), (60, False), (13, True))]
        self.near(got[0], got[1], 1)
        self.assertLess(got[2], .5 * got[0])

    def test_missing_data_is_named(self):
        rep = pf.analyse(dict(diameter=.6, length=15, load=200, n1=2, n2=2, spacing=1.8, layers=LAYERS))
        self.assertTrue(any("Missing soil data" in w for w in rep.warnings))


class UsCodes(Base):
    """Minimum values of IBC 2024 and the USGS ASCE 7-22 service."""

    wall = dict(stem_height=6, stem_top=.5, stem_bottom=.7, base_thickness=.7, toe=.7, heel=3.2, embedment=1.5, gamma1=18, phi1=30, gamma2=19, phi2=20, c2=40)

    def required(self, report, label):
        return next(c["required"] for c in report.checks if c["label"] == label)

    def test_retaining_wall_minimums_cannot_be_lowered(self):
        rep = rw.analyse(dict(self.wall, fs_sliding=1.2, fs_overturning=1.0, kh=.2))
        for label, value in {"Sliding, FS": "1.5", "Overturning, FS": "1.5", "Seismic sliding, FS": "1.1", "Seismic overturning, FS": "1.1"}.items():
            self.assertIn(value, self.required(rep, label))
        self.assertEqual(sum("was entered" in w for w in rep.warnings), 2)

    def test_retaining_wall_uses_70_percent_of_the_earthquake_load(self):
        rep = rw.analyse(dict(self.wall, kh=.2, surcharge=10))
        raw, Hp = rep.raw, rep.raw["Hp"]
        W = raw["static"]["W"]
        dP = .5 * 18 * Hp ** 2 * (raw["kae"] - raw["ka"])
        self.near(raw["seismic"]["Ph"], raw["static"]["Ph"] + .7 * (dP + .2 * W), .1)

    def test_pile_uplift_factors(self):
        for tested, kind, fs in ((False, "sustained", "3"), (True, "sustained", "2"), (False, "transient", "2"), (True, "transient", "1.5")):
            rep = pf.analyse(dict(diameter=.8, length=15, uplift=300, load_test=tested, uplift_type=kind, layers=LAYERS))
            self.assertIn(fs, self.required(rep, "Single pile, uplift FS"))

    def test_pile_group_uplift_and_lateral_movement(self):
        rep = pf.analyse(dict(diameter=.8, length=15, uplift=300, n1=2, n2=2, spacing=2, lateral=50, lateral_modulus=8000, fs=1.5, layers=LAYERS))
        labels = [c["label"] for c in rep.checks]
        self.assertIn("Pile group, allowable uplift / load", labels)
        self.assertIn("Lateral load that moves the pile head 1 in / load (p-y)", labels)
        self.assertTrue(any("§1810.2.5" in b["source"] for b in rep.basis))
        self.assertTrue(any("Compression FS" in w for w in rep.warnings))

    def test_wall_minimum_and_osha_depth(self):
        rep = ew.supported_report(dict(de=8, dl=18, ds=6, dw_ret=3, dw_exc=8, fss_required=1.2, layers=LAYERS))
        self.assertIn("1.5", self.required(rep, "Toe kick-out, FS on passive resistance"))
        self.assertTrue(any("20 ft" in w for w in rep.warnings))

    def test_asd_combinations(self):
        zero = dict.fromkeys(("Vx", "Vy", "Pz", "Mx", "My"), 0.0)
        loads = {"D": dict(zero, Pz=100), "L": zero, "W": dict(zero, Vx=5), "E": zero}
        found = [c["factors"] for c in sf._default_load_combinations(loads)]
        self.assertIn(dict(D=.6, L=0, W=-.6, E=0), found)
        self.assertEqual(len(found), 8)
        self.assertEqual(len(sf._default_load_combinations()), 14)

    def test_usgs_reads_pgam_not_pga(self):
        reply = mock.Mock(status_code=200)
        reply.json.return_value = {"response": {"data": {"pgauh": 1.0, "pga": 0.819, "pgam": 0.901, "sds": 1.2, "sd1": 1.1, "tl": 12, "sdc": "D"}}}
        app = Flask(__name__)
        app.register_blueprint(usgs_routes.usgs_bp)
        with mock.patch.object(usgs_mw.requests, "get", return_value=reply) as get, mock.patch.object(usgs_routes, "get_usgs_deaggregation_mw", return_value=None):
            data = app.test_client().post("/api/usgs/seismic", json=dict(latitude=37.7, longitude=-122.4, siteClass="CD")).get_json()["data"]
        self.assertEqual((data["pgaM"], data["tL"], data["sdc"]), (0.901, 12, "D"))
        self.assertTrue(get.call_args[0][0].startswith("https://earthquake.usgs.gov/ws/building-codes/asce7-22/"))

    def test_usgs_redirects_stay_on_https(self):
        moved = mock.Mock(status_code=302, headers={"Location": "http://earthquake.usgs.gov/ws/nshmp/conus-2018.R1/x?imt=PGA"})
        done = mock.Mock(status_code=200, headers={})
        with mock.patch.object(usgs_mw.requests, "get", side_effect=[moved, done]) as get:
            self.assertIs(usgs_mw.usgs_get("https://earthquake.usgs.gov/ws/nshmp/conus-2018/x"), done)
        self.assertEqual(get.call_args[0][0], "https://earthquake.usgs.gov/ws/nshmp/conus-2018.R1/x?imt=PGA")


LAYERS = [dict(code="SF", type="D", bottom=2, gamma=18, c=0, phi=28), dict(code="CL", type="U", bottom=9, gamma=18, su=60),
          dict(code="SM", type="D", bottom=30, gamma=19, c=0, phi=32)]
CASES = {
    "slope-stability": dict(geometry="slope", height=10, slope_ratio=2, water="levels", water_depth=4, surcharge_q=10, surcharge_from=1, kh=0.1,
                            layers=[dict(code="CL", type="D", bottom=6, gamma=19, phi=28, c=8), dict(code="SM", type="D", bottom=25, gamma=19.5, phi=32, c=3)]),
    "retaining-wall": dict(stem_height=6, stem_top=.5, stem_bottom=.7, base_thickness=.7, toe=.7, heel=3.2, embedment=1.5, gamma1=18, phi1=30, gamma2=19, phi2=20, c2=40),
    "mse-wall": dict(height=8, length=6, live_load=12, first_depth=.4, spacing=.75, horizontal_spacing="0.75", pga=.2, sd1=.2),
    "soil-nail-wall": dict(height=6, surcharge_q=10, first_depth=.75, vertical_spacing=1.5, horizontal_spacing=1.5, lengths="6", pga=.2, sd1=.2, layers=[
        dict(code="SM", type="D", bottom=4, gamma=19, phi=32, c=8, bond=100), dict(code="CL", type="U", bottom=15, gamma=19, su=80, bond=50)]),
    "pile-foundation": dict(diameter=.8, length=15, load=500, n1=2, n2=2, spacing=2.4, lateral=50, yield_moment=700, lateral_modulus=8000, soil_modulus=30, py_loading="cyclic", layers=[dict(ly, n60=20, Cc=.3, Cr=.04, e0=.9) for ly in LAYERS]),
    "cantilever-excavation": dict(de=4, dl=14, dw_ret=3, dw_exc=4, layers=LAYERS),
    "supported-wall": dict(de=8, dl=18, ds=6, dw_ret=3, dw_exc=8, layers=LAYERS),
    "support-design": dict(de=10, dl=14, supports="2, 5, 8", spacing=2.5, width=20, surcharge_q=10, water_depth=4, wale="steel", wale_s=1500, wall_s=2000,
                           layers=[dict(code="SM", type="D", bottom=6, gamma=18, phi=30), dict(code="SP", type="D", bottom=20, gamma=19, phi=34)]),
    "excavation-movement": dict(depth=10, support_spacing=3, thickness=.8, soil="soft", su=40, gamma=18, width=20, distance=5, building_length=15, bay=5, building_height=12),
    "liquefaction-effects": dict(test_type="SPT", pga=.35, mw=7, shape="free", slope=1, face_height=3, face_distance=30, fault_distance=10, allowed=100,
        boreholes=[dict(name="BH-1", gwt_drill=3, gwt_design=1.5, skipped=[dict(top=6, depth=7)], layers=[
            dict(top=0, depth=1.5, spt_n=6, fc=10, gamma=18, soil_class="SM"), dict(top=1.5, depth=4, spt_n=7, fc=15, gamma=18.5, soil_class="SM"),
            dict(top=4, depth=6, spt_n=9, fc=8, gamma=19, soil_class="SP"), dict(top=7, depth=9, spt_n=4, fc=90, gamma=17.5, soil_class="CL"),
            dict(top=10, depth=12, spt_n=20, fc=5, gamma=19.5, soil_class="SP")])]),
    "foundation-settlement": dict(width=2.5, length=3, depth=1.5, load=900, water_depth=2, column_spacing=8, layers=[
        dict(code="SM", type="D", bottom=4, gamma=18.5, n60=18),
        dict(code="CL", type="U", bottom=8, gamma=18, modulus=20, cc=.25, cr=.04, e0=.85, ocr=2, cv=3),
        dict(code="SP", type="D", bottom=18, gamma=19.5, n60=30)]),
}


class ExcavationMovement(Base):
    IMPERIAL = dict(unit_system="imperial", depth=30, support_spacing=10, thickness=1, gamma=127, distance=15, building_length=30, distortion_limit=200)

    def test_stiff_clay_ufc_figure_2_15(self):
        r = em.analyse(dict(self.IMPERIAL, soil="stiff")).raw
        for value, expected in zip((r["dh"], r["dv"], *r["front"], *r["back"]), (.72, .54, .45, .60, .27, .36)):
            self.near(value / .0254, expected, .5)
        self.near(r["beta"], .0005, .5)
        self.near(r["eps"], .00067, 1)
        self.assertEqual(r["damage"], "Very slight")

    def test_soft_clay_ufc_figure_2_16(self):
        self.near(em.heave_fs(730 * PSF, 127 / 6.36588, 30 * FT, 0, 60 * FT, None), 1.23, .5)
        self.near(em.chart_movement(70, 1.2), .011, 2)
        r = em.analyse(dict(self.IMPERIAL, soil="soft", su=.73, width=60, own_wall_movement=.33 * 12, own_settlement=.6 * 12)).raw
        self.near(r["beta"], .02, .5)
        self.near(r["eps"], .011, .5)  # the book prints 0.22 ft instead of 0.33 ft in the last line, hence 0.0073 there
        self.assertEqual(r["damage"], "Severe to very severe")

    def test_strain_reproduces_the_damage_chart(self):
        self.near(em.principal_strain(4.0, 2.0), 3.2, 2)  # a point on the upper curve of Figure 2-14
        self.near(em.principal_strain(6.5, 0.0), 3.2, 2)

    def test_deep_beam_matches_beam_theory(self):
        E, L, H = 1.0, 12.0, 8.0
        I, G = H ** 3 / 3, E / 2.6  # hogging, load 1 at mid-span
        ratio = L ** 3 / (48 * E * I) * (1 + 18 * E * I / (L * L * H * G)) / L
        self.near(ratio / (L / (12 * H) + 3 * I * 2.6 / (2 * H * L * H)), L * H / (4 * E * I), .01)
        self.near(ratio / (1 + H * L * L / (18 * I * 2.6)), 3 / (8 * H * G), .01)

    def test_building_outside_the_zone(self):
        r = em.analyse(dict(CASES["excavation-movement"], soil="sand", distance=25)).raw
        self.assertEqual((r["beta"], r["strain"], r["damage"]), (0, 0, "Negligible"))


class SupportDesign(Base):
    # FHWA GEC-4 Appendix A, Example 1
    GEC4 = dict(de=10, dl=12.5, supports="2.5, 6.25", spacing=2.5, surcharge_q=11, inclination=15, bond_ground="sm_medium", load_method="tributary",
                wall="soldier", wall_fy=345, layers=[dict(code="SM", type="D", bottom=20, gamma=18, phi=33)])
    STRUT = dict(support="strut", strut_d=610, strut_t=12.7, strut_length=20)

    def test_anchored_wall_gec4_appendix_a(self):
        r = sd.analyse(self.GEC4).raw
        for value, expected in zip((*r["T"], r["R"], r["M"]), (168, 172, 37, 76)):
            self.near(value, expected, 1)
        rows = r["supports"]["rows"]
        self.near(rows[0]["load"], 435, .5)
        self.near(rows[1]["load"], 445, .5)
        self.near(rows[1]["need_bond"], 8.9, .5)
        self.near(r["supports"]["ultimate"], 782, .1)  # three strands
        self.near(r["wall"]["need"], 1001, .5)

    def test_hinge_method_caltrans_example_8_2(self):
        p = sd.Pressure(50, [10, 20, 30, 40], [20 / 3, 130 / 3], lambda z: np.interp(z, [0, 20 / 3, 130 / 3, 50], [0, 1453 * 8, 1453 * 8, 0]))
        s = p.solve("hinge")
        for value, expected in zip((*s["T"][:3], s["M1"]), (163567, 88267, 116240, 279729)):
            self.near(value, expected, .1)
        self.near(1 + s["M"][-1] / s["M1"], 1, .01)  # no moment left at the bottom

    def test_loads_balance(self):
        for data in (CASES["support-design"], dict(CASES["support-design"], supports="4"), dict(CASES["support-design"], layers=LAYERS)):
            r = sd.analyse(data).raw
            totals = {c: sum(v["T"]) + v["R"] for c, v in r["solved"].items()}
            for env in {c[0] for c in totals}:
                self.near(totals[env, "hinge"], totals[env, "tributary"], .01)

    def test_steel_against_the_aisc_manual(self):
        inch, ksi, kip = .0254, 6894.757, KIP
        column = sd.WShape(14.7 * inch, 14.7 * inch, 1.03 * inch, .645 * inch)  # W14x132, 30 ft: 594 kip; fillets are left out here
        self.near(sd.compression(column, 50 * ksi, 30 * FT, 30 * FT) / sd.OMEGA / kip, 594, 1)
        beam = sd.WShape(18 * inch, 7.5 * inch, .57 * inch, .355 * inch)  # W18x50
        self.near(beam.bending(50 * ksi, .1) * .73756, 421, 1.5)
        self.near(beam.Lp / FT, 5.83, 1)
        self.near(beam.Lr / FT, 16.9, 1)

    def test_strut_buckling_is_euler_when_slender(self):
        pipe = sd.Pipe(.2, .01)
        L = 180 * pipe.rx
        self.near(sd.compression(pipe, 345e3, L, L), .877 * math.pi ** 2 * sd.E_STEEL * pipe.Ix / L ** 2, .01)
        self.near(sd.strut_use(pipe, 345e3, 100, 3, 3, 0, 0)["use"] * 2, 100 / (sd.compression(pipe, 345e3, 3, 3) / sd.OMEGA), .01)

    def test_concrete_strip(self):
        c = sd.concrete_strip(300, 200, .8, .1, 28e3, 420e3, None)
        a = c["need"] * 420e3 / (.85 * 28e3)
        self.near(.9 * c["need"] * 420e3 * (.7 - a / 2), 1.6 * 300, .01)
        self.assertEqual(sd.concrete_strip(5000, 200, .8, .1, 28e3, 420e3, None)["need"], math.inf)

    def test_struts_and_temperature(self):
        cold, hot = (sd.analyse(dict(CASES["support-design"], **self.STRUT, temperature=t)).raw["supports"] for t in (0, 20))
        self.near(hot["Nt"], 11.7e-6 * 20 * 200e6 * hot["sec"].A, .01)
        self.near(hot["worst"]["N"] - cold["worst"]["N"], hot["Nt"], .01)

    def test_low_safety_factor_is_raised_for_rock(self):
        r = sd.analyse(dict(CASES["support-design"], bond_ground="granite", bond_fs=2))
        self.assertEqual(r.raw["supports"]["fs"], 3)
        self.assertTrue(any("Bond FS" in w for w in r.warnings))

    def test_wrong_depths_are_explained(self):
        for depths in ("", "5, 2", "2, x", "2, 12"):
            with self.assertRaises(gc.InputError):
                sd.analyse(dict(CASES["support-design"], supports=depths))


class SlopeStability(Base):
    FT, PSF, PCF = 0.3048, 0.04788026, 0.1570875

    def fs(self, **data):
        return ss.analyse(data).raw

    def test_fredlund_krahn_1977(self):
        ft = self.FT
        soil = dict(geometry="slope", height=40 * ft, slope_ratio=2, limit_depth=80 * ft, layers=[dict(code="S", type="D", bottom=100 * ft, gamma=120 * self.PCF, phi=20, c=600 * self.PSF)],
                    surface="own", circle_x=20 * ft, circle_y=70 * ft, circle_r=80 * ft)
        dry, wet = self.fs(**soil), self.fs(**soil, water="ru", ru=0.25)
        for r, expected in ((dry, dict(ordinary=1.928, bishop=2.080, spencer=2.073, mp=2.076)), (wet, dict(ordinary=1.607, bishop=1.766, spencer=1.761, mp=1.764))):
            for method, value in expected.items():
                self.near(r["case"]["fs"][method], value, 0.5)

    def test_acads_benchmark_1a(self):
        r = self.fs(geometry="slope", height=10, slope_ratio=2, limit_depth=15, layers=[dict(code="S", type="D", bottom=15, gamma=20, phi=19.6, c=3)])
        self.near(r["case"]["fs"]["bishop"], 0.987, 0.5)
        self.near(r["case"]["fs"]["spencer"], 0.986, 0.5)

    def test_undrained_slopes_give_taylor_numbers(self):
        for angle, number in ((60, 0.191), (53, 0.181), (75, 0.219)):
            r = self.fs(geometry="slope", height=10, slope_ratio=1 / math.tan(math.radians(angle)), limit_depth=30, layers=[dict(code="C", type="U", bottom=30, gamma=18, su=40)])
            self.near(40 / (r["case"]["fs"]["bishop"] * 18 * 10), number, 1)

    def test_water_lowers_fs_and_standing_water_helps(self):
        base = dict(CASES["slope-stability"], kh=0, surcharge_q=0)
        dry, wet, pool = (self.fs(**dict(base, **w))["FS"] for w in (dict(water="none"), dict(water_depth=2), dict(water_depth=2, water_front=-6)))
        self.assertLess(wet, dry)
        self.assertLess(wet, pool)

    def test_thin_weak_layer_needs_a_surface_of_straight_parts(self):
        layers = [dict(code="CL", type="D", bottom=11, gamma=19, phi=26, c=8), dict(code="weak", type="U", bottom=11.5, gamma=18, su=15), dict(code="SP", type="D", bottom=20, gamma=20, phi=36)]
        r = self.fs(geometry="slope", height=10, slope_ratio=2, layers=layers)
        self.assertEqual(r["by"], "line")
        self.assertLess(r["FS"], 0.9 * r["case"]["fs"]["spencer"])

    def test_yield_coefficient_gives_fs_one(self):
        r = self.fs(**CASES["slope-stability"])
        self.assertLess(r["FS_seismic"], r["FS"])
        again = self.fs(**dict(CASES["slope-stability"], kh=r["ky"]))
        self.near(again["seismic"]["fs"]["spencer"], 1, 1)

    def test_bad_input_is_refused(self):
        for change in (dict(height=0), dict(slope_ratio=-1), dict(layers=[]), dict(anchors="yes", anchor_depths="2, 4", anchor_load="100, 200, 300", anchor_free="5", anchor_bond="5", anchor_spacing=2)):
            with self.assertRaises(gc.InputError):
                ss.analyse(dict(CASES["slope-stability"], **change))


class OverallStability(Base):
    """Walls: slip surfaces below the wall, from the entries of each wall tool."""
    SAND = [ss.Layer("SM", True, 0, 30, 18, 33, 0, 0)]
    ANCHORS = dict(de=10, dl=12.5, supports="2.5, 6.25", spacing=2.5, inclination=15, free_length=6, bond_length=8, layers=[dict(code="SM", type="D", bottom=30, gamma=18, phi=33)])

    @staticmethod
    def required(rep, label):
        return next(c["required"] for c in rep.checks if c["label"] == label)

    def solve(self, *a, info, kh=0.0, **k):
        rep = gc.Report("x", "x", "metric")
        overall.add(rep, overall.wall_section(*a, **k), info, 1.3, kh)
        return rep.raw

    def test_same_result_as_the_former_wall_option_of_the_slope_page(self):
        self.near(self.solve(10, 2.5, self.SAND, 30, info=dict(D=2.5, front=0, heel=0))["overall_fs"], 1.6233, .1)
        r = self.solve(10, 2.5, self.SAND, 30, 1, 4, 10, (4, 11), 10, info=dict(D=2.5, front=1, heel=4), kh=.1)
        self.near(r["overall_fs"], 1.1509, .1)
        self.near(r["overall_fs_seismic"], 0.9759, .1)

    def test_strip_load_equals_a_limited_surcharge_and_lowers_fs(self):
        info = dict(D=2.5, front=0, heel=0)
        none, all_over = (self.solve(10, 2.5, self.SAND, 30, q=q, info=info)["overall_fs"] for q in (0, 40))
        strip = self.solve(10, 2.5, self.SAND, 30, strips=[(40, 0, 500)], info=info)["overall_fs"]
        self.near(strip, all_over, .01)
        self.assertLess(all_over, none)

    def test_anchors_count_and_struts_do_not(self):
        fs = lambda **k: sd.analyse(dict(self.ANCHORS, **k)).raw["overall_fs"]
        short, long = fs(), fs(free_length=14)
        strut = fs(support="strut", strut_d=610, strut_t=12.7, strut_fy=248, strut_length=20)
        self.near(strut, 1.6233, .1)
        self.assertGreater(long, strut + .1)
        self.assertGreaterEqual(long, short)

    def test_excavation_tools_use_their_own_ground(self):
        for tool in (ew.cantilever_report, ew.supported_report):
            data = dict(de=8, dl=18, ds=6, dw_ret=3, dw_exc=8, layers=LAYERS)
            plain, loaded = tool(data), tool(dict(data, surcharge_q=50, overall="permanent"))
            self.assertLess(loaded.raw["overall_fs"], plain.raw["overall_fs"])
            self.assertIn("1.3", self.required(plain, "Overall stability, FS"))
            self.assertIn("1.5", self.required(loaded, "Overall stability, FS"))
            off = tool(dict(data, overall="skip"))
            self.assertNotIn("overall_fs", off.raw)
            self.assertEqual(len(plain.figures), len(off.figures) + 2)
        same = [t(data).raw["overall_fs"] for t in (ew.cantilever_report, ew.supported_report)]
        self.near(*same, .01)

    def test_strength_ratio_grows_with_depth_and_short_layers_are_extended(self):
        layers = [dict(code="CL", type="U", bottom=12, gamma=18, su=.3)]
        rep = ew.cantilever_report(dict(de=4, dl=12, dw_ret=2, dw_exc=4, su_mode="ratio", layers=layers))
        su = [ly.su for ly in rep.raw["overall"]["s"].layers]
        self.assertEqual(su, sorted(su))
        self.assertGreater(len(su), 5)
        self.assertTrue(any("extended below the wall tip" in n for n in rep.notes))

    def test_retaining_wall(self):
        wall = CASES["retaining-wall"]
        dry, wet, quake = (rw.analyse(dict(wall, **k)) for k in ({}, dict(water_depth=2, gamma1_sat=20), dict(kh=.2)))
        self.assertLess(wet.raw["overall_fs"], dry.raw["overall_fs"])
        self.assertLess(quake.raw["overall_fs_seismic"], dry.raw["overall_fs"])
        self.assertIn("1.1", self.required(quake, "Seismic overall stability, FS"))
        shallow = rw.analyse(dict(wall, firm_depth=.5, phi2=0, c2=60)).raw["overall_fs"]
        self.assertGreater(shallow, rw.analyse(dict(wall, phi2=0, c2=60)).raw["overall_fs"] - .01)
        rock = rw.analyse(dict(wall, foundation="rock"))
        self.assertEqual(next(c["status"] for c in rock.checks if c["label"] == "Overall stability, FS"), "N/A")
        self.assertTrue(rw.analyse(dict(wall, embedment=7)).checks)

    def test_slope_page_sends_walls_to_their_own_pages(self):
        with self.assertRaisesRegex(gc.InputError, "Retaining Wall"):
            ss.analyse(dict(CASES["slope-stability"], geometry="wall"))


class MseWall(Base):
    """FHWA-HIF-24-002 (2023), Appendix C, Examples C1 and C2."""
    KF, KSF = KIP / FT, 47.88026
    C1 = dict(unit_system="imperial", height=30, length=21, embedment=2, live_load=.25, gamma_r=125, phi_r=34, gamma_b=120, phi_b=30, gamma_f=120, phi_f=30,
              layer_mode="list", depths="2.25,3.75,6.25,8.75,11.25,13.75,16.25,18.75,21.25,23.75,26.25,28.75", reinforcement="strip", strip_width=2, strip_thickness=.15625,
              fy=60, horizontal_spacing="2.5,2.5,2.5,2.5,2.5,2.5,2.5,2.5,2.5,1.6667,1.6667,1.6667")
    C2 = dict(C1, length=27, back_slope=26.56, live_load=0, gamma_s=125)

    def test_example_c1_external(self):
        p = mw._read(self.C1)
        e = mw.external(p)
        self.near(e["loads"]["ka"], .297, .3)
        for case, sliding in zip(mw.CASES, (2.85, 2.54, 1.94)):
            self.near(e[case]["sliding"], sliding, .5)

    def test_example_c1_steel_and_geogrid(self):
        cgm = mw.internal(mw._read(self.C1), "cgm")
        for got, book in zip(cgm["rupture"][2:9], (2.44, 1.99, 1.71, 1.51, 1.37, 1.27, 1.15)):
            self.near(got, book, 1)
        geogrid = dict(self.C1, reinforcement="geogrid", t_ult="12.5", rf_id=1.1, rf_cr=2.6, rf_d=1.1, coverage=.8, interaction=.8, stiffness=73.53)
        self.near(mw.internal(mw._read(geogrid), "stiffness")["strain"].max(), .017, 5)
        self.assertGreater(mw.internal(mw._read(geogrid), "simplified")["T"].max(), mw.internal(mw._read(geogrid), "stiffness")["T"].max())

    def test_example_c2_slope_above_the_wall(self):
        p = mw._read(self.C2)
        e = mw.external(p)
        low = min(mw.CASES, key=lambda c: e[c]["sliding"])
        self.near(e[low]["sliding"], 1.06, .7)
        self.near(max(e[c]["eb"] for c in mw.CASES) / FT, 4.54, .5)
        self.near(max(e[c]["stress"] for c in mw.CASES) / self.KSF, 9.764, .3)

    def test_wedges_equal_the_closed_forms(self):
        p = mw._read(dict(self.C1, live_load=0))
        H, t = p["H"], math.tan(math.radians(34)) / 1.5
        plane = max(p["gr"] * H * H * (math.sin(a) - t * math.cos(a)) / (2 * math.tan(a) * (t * math.sin(a) + math.cos(a))) for a in np.linspace(.5, 1.5, 4000))
        self.near(mw.planar_total(p)[0], plane, .05)
        for beta, kh in ((0, 0), (0, .2), (20, .08)):
            q = mw._read(dict(self.C1, live_load=0, back_slope=beta))
            h = q["H"] + q["S"]
            self.near(mw.wedge(q, q["L"], q["H"], 30, 20, kh, 0)[0], .5 * q["gb"] * h * h * gc.mononobe_okabe_ka(30, 20, beta, kh, 0), .05)


class SoilNail(Base):
    """FHWA GEC-7 (2015): Appendix C for nails and facing, closed-form wedges for stability."""
    EX = dict(unit_system="imperial", height=25, surcharge_q=.15, surcharge_width=25, layers=[dict(code="SM", type="D", bottom=50, gamma=125, phi=32, c=.1, bond=14.5 * .144)], nail_mode="even", first_depth=3,
              vertical_spacing=5, horizontal_spacing=5, lengths="18", inclination=15, hole=6, bar="7", grade="75", overcut=2, initial_thickness=4, fc=4, fy_mesh=60, mesh_area=.058,
              head_bars=.62, plate_width=9, plate_thickness=1, final_thickness=8, final_area=.2, studs=4, stud_diameter=.5, stud_length=4.125, stud_spacing=6, stud_head=1,
              stud_head_thickness=.31, basis="asd")

    @classmethod
    def setUpClass(cls):
        cls.p = sn._read(cls.EX)
        cls.red = sn.reductions("asd", False)

    def test_facing_and_nail_strengths(self):
        f = sn.facing(self.p)
        self.near(f["initial"]["bending"] / KIP, 36.26, 1)
        self.near(f["initial"]["punching"] / KIP, 41.62, 1)
        self.near(f["final"]["punching"] / KIP, 37.11, 1)
        self.near(f["final"]["studs"] / KIP, 47.13, 1)
        self.near(self.p["Rt"] / KIP, 45, 1)
        nail = sn.nail_curve(self.p, 0, self.red, "final")
        self.near(nail["T"].max() / KIP, 25, 1)  # bar / 1.8
        self.near(nail["bond"][-1] / KIP, math.pi * .5 * 14.5 * .144 * 18, .1)
        self.near(sn.head_load(self.p, 1), .6 + .057 * 2, .1)

    def test_cut_without_nails_equals_the_planar_solution(self):
        lo, hi = .5, 3.0  # Hc = 4 c / gamma x tan(45 + phi/2) with c and tan(phi) divided by FS
        for _ in range(50):
            F = (lo + hi) / 2
            phi = math.atan(math.tan(math.radians(32)) / F)
            lo, hi = (F, hi) if 4 * 100 / F / 125 * math.tan(math.pi / 4 + phi / 2) > 5 else (lo, F)
        s = sn.section(self.p, 5 * FT, 0, self.red, "final", load=False)
        self.near(sn.wedge_search(s, False)[0], F, 1)

    def test_nailed_wedge_equals_equation_5_9(self):
        """One plane with every nail force summed, against FS from force equilibrium along and across the plane."""
        H, c, phi, g = self.p["H"], 100 * PSF, math.radians(32), 125 / 6.365880354
        s = sn.section(self.p, H, 5, self.red, "final", load=False)
        for deg in (45, 52, 60):
            a = math.radians(deg)
            along = across = 0.0
            for i in range(5):
                x = (H - self.p["z"][i]) / (math.tan(a) + math.tan(math.radians(15)))  # where the nail meets the plane
                nail = sn.nail_curve(self.p, i, self.red, "final")
                T = np.interp(x / math.cos(math.radians(15)), nail["s"], nail["T"], right=0) / self.p["Sh"]
                along, across = along + T * math.cos(a + math.radians(15)), across + T * math.sin(a + math.radians(15))
            W = g * H * H / (2 * math.tan(a))
            FS = (c * H / math.sin(a) + (W * math.cos(a) + across) * math.tan(phi)) / (W * math.sin(a) - along)
            self.near(sn._force(sn._wedges(s, sn._plane(s, np.array([H / math.tan(a)])), 200))[0], FS, 1.5)

    def test_methods_agree_and_stronger_ground_helps(self):
        w = sn.analyse(self.EX).raw
        self.assertLess(max(w["FS"].values()) / min(w["FS"].values()), 1.06)
        T = w["tension"]
        self.near(sum(T["slip"]) / KIP, 3.2 + 7.2 + 12.5 + 19 + 24.7, 10)  # GEC-7 Appendix C
        more = dict(self.EX, layers=[dict(self.EX["layers"][0], c=.25)])
        self.assertGreater(min(sn.analyse(more).raw["FS"].values()), 1.15 * min(w["FS"].values()))

    def test_soft_clay_below_and_bad_input(self):
        clay = dict(self.EX, layers=[dict(self.EX["layers"][0], bottom=25), dict(code="CH", type="U", bottom=60, gamma=105, su=.6, bond=.7)])
        p = sn._read(clay)
        self.assertEqual(sn.sliding(sn._read(dict(self.EX, layers=[dict(self.EX["layers"][0], type="U", su=2)])))["FS"], 20)  # clay that holds itself
        self.near(sn.heave(p)["FS"], 5.14 * .6 / (.125 * 25 + .15), 1)
        with self.assertRaises(gc.InputError):
            sn._read(dict(self.EX, layers=[dict(self.EX["layers"][0], bottom=20)]))


class FoundationSettlement(Base):
    def test_consolidation_ufc_figure_5_13(self):
        soil = fs.Soil("CL", 0, 10, False, 18, None, None, .2, .015, 1e-12, 3500 / 3000)  # Cc/(1 + e0) = 0.2, Cr/(1 + e0) = 0.015
        case = fs.Case(1, 1, 0, 999, [soil], 50, "center", "elastic", False, .04)
        ground = dict(s0=np.array([3000.0]), layer=np.array([0]), sand=np.array([False]), h=np.array([10.0]))
        self.near(fs.primary(case, ground, np.array([1000.0]))[0][0] * 12, 1.5, 2)

    def test_time_rate_matches_terzaghi(self):
        n = 100
        h, one = np.full(n, 10 / n), np.ones(n)
        for top, drain in ((True, 5), (False, 10)):
            d = fs.Drainage(h, 2 * one, 50 * one, .01 * h, top, True)
            for degree, tv in ((.5, .197), (.9, .848)):
                self.near(d.time_for(degree) * 2 / drain ** 2, tv, .5)

    def test_layered_time_rate_ufc_figure_5_23(self):
        n = 40  # the book converts the layers with sqrt(cv); mv proportional to 1/sqrt(cv) makes that exact
        h = np.repeat([12 / n, 8 / n, 16 / n], n)
        cv = np.repeat([.05, 1.5, .9], n)
        self.near(fs.Drainage(h, cv, np.ones(3 * n), h / np.sqrt(cv) * 1e-4, True, True).degree(365), .56, 2)

    def test_elastic_factors(self):
        deep = np.array([1e5])
        self.near(fs.elastic_factor(1, 1, deep, .5)[0] * .75, .71, 1)  # UFC 3-220-10 Figure 5-6
        self.near(4 * fs.steinbrenner(.5, .5, deep, .3)[0], 1.122, .2)  # center of a flexible square
        self.near(fs.corner_factor(1.0, 1.0, 1.0), .1752, .1)

    def test_schmertmann_by_hand(self):
        r = fs.analyse(dict(width=2, length=2, depth=1, load=800, water_depth=10, design_life=.1,
                            layers=[dict(code="SP", type="D", bottom=20, gamma=18, modulus=20)])).raw
        izp, c1 = .5 + .1 * math.sqrt(182 / 36), 1 - .5 * 18 / 182
        self.near(r["total"], c1 * 182 / 20000 * ((.1 + izp) / 2 + izp / 2 * 3), .1)

    def test_no_settlement_below_the_excavated_weight(self):
        r = fs.analyse(dict(CASES["foundation-settlement"], load=100))
        self.assertEqual(r.raw["total"], 0)
        self.assertTrue(r.warnings)

    def test_allowed_pressure_gives_the_allowed_settlement(self):
        data = dict(CASES["foundation-settlement"], allowed=20)
        r = fs.analyse(data).raw
        again = fs.analyse(dict(data, load=(r["allowed_q"] + r["gross"] - r["q"]) * 7.5)).raw
        self.near(again["total"], .020, .2)

    def test_missing_clay_values_are_named(self):
        data = dict(CASES["foundation-settlement"])
        data["layers"] = [dict(data["layers"][0]), dict(data["layers"][1], cc=""), data["layers"][2]]
        with self.assertRaisesRegex(gc.InputError, "Layer 2 Cc"):
            fs.analyse(data)


class ShallowFoundation(Base):
    def capacity(self, method, **kw):
        data = dict(bearing_method=method, Df=1, Lx=2, Ly=2, ecx=0, ecy=0, Dw=50, load_D=dict(Pz=100),
                    layers=[dict(z_top=0, z_bot=40, gamma_t=18, drainage_type="D", c_prime=0, phi_prime=30, Su=0)])
        return sf.run_shallow_foundation_analysis({**data, **kw})["bearing_rows"][0]

    def test_terzaghi_factors(self):
        for phi, nc, nq in [(0, 5.7, 1.0), (20, 17.69, 7.44), (30, 37.16, 22.46), (40, 95.66, 81.27)]:  # printed table
            a = sf.get_bearing_capacity_factors(phi, "Terzaghi1943")
            self.near(a[0], nc, 0.1), self.near(a[1], nq, 0.1)

    def test_each_method_uses_its_own_factors(self):
        """Square footing 2 m wide, 1 m deep, phi = 30: ultimate pressure checked with an independent program (kPa)."""
        kp, sin30, tan30 = 3.0, 0.5, math.tan(math.radians(30))
        nq = 18.4011
        self.near(self.capacity("Meyerhof1963")["quf"], 18 * nq * (1 + .1 * kp) * (1 + .1 * kp ** .5 * .5) + 18 * 15.668 * (1 + .1 * kp) * (1 + .1 * kp ** .5 * .5), 0.1)
        dq = 1 + 2 * tan30 * (1 - sin30) ** 2 * .5
        self.near(self.capacity("Hansen1970")["quf"], 18 * nq * (1 + sin30) * dq + 18 * 15.070 * .6, 0.1)
        self.near(self.capacity("Vesic1973")["quf"], 18 * nq * (1 + tan30) * dq + 18 * 22.402 * .6, 0.1)

    def test_horizontal_load_lowers_the_capacity(self):
        for method in ("Meyerhof1963", "Hansen1970", "Vesic1973", "TWN112"):
            one = self.capacity(method, load_D=dict(Pz=100, Vx=15))["quf"]
            both = self.capacity(method, load_D=dict(Pz=100, Vx=15, Vy=15))["quf"]
            self.assertLess(both, one)
            self.assertLess(one, self.capacity(method)["quf"])


class Liquefaction(Base):
    def cpt(self, method, mw, water=2.0):
        depth = [0.5 * i for i in range(1, 25)]
        rows = lq.pd.DataFrame(dict(depth=depth, qc=[6000.0] * 24, fs=[30.0] * 24, u2=[0.0] * 24))
        return method(rows, mw, 0.3, water / FT, water / FT)

    def test_strain_curves_join(self):
        for fs, q in [(0.6, 147), (0.7, 110), (0.8, 80)]:
            self.near(lq.zhang_volumetric_strain(fs, q - 1e-6), lq.zhang_volumetric_strain(fs, q + 1e-6), 2)
        self.near(lq.zhang_volumetric_strain(0.5, 100), 102 * 100 ** -0.82, 0.01)
        self.assertEqual(lq.zhang_volumetric_strain(2.0, 100), 0)

    def test_larger_earthquakes_lower_the_resistance(self):
        for method in (lq.calculate_cpt_liquefaction_youd2001, lq.calculate_cpt_liquefaction_bi2014):
            fs = [self.cpt(method, mw)[0]["CRR"].dropna().iloc[-1] for mw in (6.5, 7.5, 8.5)]
            self.assertTrue(fs[0] > fs[1] > fs[2], fs)

    def test_cpt_scaling_of_boulanger_and_idriss(self):
        row = self.cpt(lq.calculate_cpt_liquefaction_bi2014, 6.5)[0].iloc[-1]
        self.near(row["MSF"], 1 + (0.09 + (row["qc1Ncs"] / 180) ** 3) * (8.64 * math.exp(-6.5 / 4) - 1.325), 0.01)
        self.near(row["Fc_eq"], 80 * row["Ic"] - 137, 0.01)
        self.near(row["FS"], row["CRR"] / row["CSR"], 0.01)

    def test_dry_soil_does_not_liquefy(self):
        for method in (lq.calculate_cpt_liquefaction_youd2001, lq.calculate_cpt_liquefaction_bi2014):
            out, total = self.cpt(method, 7.5, water=6.0)
            dry = out[out["depth"] <= 6.0]
            self.assertTrue((dry["Settlement_m"] == 0).all() and dry["FS"].isna().all())
            self.assertGreater(total, 0)
        for model in (lq.NCEER2001(7.5, 0.4), lq.IdrissBoulanger2014(7.5, 0.4)):
            self.assertIn("above water", model.analyze_layer(1, 5, 18, 18, 5)["Liquefy"])
            self.assertEqual(model.analyze_layer(4, 5, 72, 52, 5)["Liquefy"], "Yes")


class LiquefactionEffects(Base):
    BASE = CASES["liquefaction-effects"]

    def cpt(self, **kw):
        rows = [dict(depth=.1 * i, qc=5000 + 20 * i, fs=30, u2=max(.1 * i - 2, 0)) for i in range(1, 101)]
        return dict(self.BASE, test_type="CPT", boreholes=[dict(name="CPT-1", gwt_drill=1.95, gwt_design=1.95, cpt_data=rows)], **kw)

    def test_strains(self):
        # Zhang et al. (2004): points on the printed curves, and halfway between two of them
        for fs, dr, percent in [(1, .5, 4.22), (.5, .4, 51.2), (.9, .4, 28.5), (.6, .9, 6.2), (1, .55, 3.9), (.5, .95, 3.1)]:
            self.near(100 * le.gamma_zhang(fs, dr), percent, .1)
        self.assertEqual(le.gamma_zhang(2, .5), 0)
        # Hand calculation with (N1)60cs = 12: Dr = 0.511, F = 0.867
        dr = le.density_spt(12)
        self.near(le.strain_yoshimine(1.2, dr), 1.5 * .2785 * .01117, .2)
        self.near(le.strain_yoshimine(.8, dr), 1.5 * .2785 * .08, .2)
        self.near(le.gamma_yoshimine(.8, dr), .3803, .1)
        self.assertEqual(le.strain_yoshimine(2, dr), 0)
        strains = [le.strain_cetin(.2, n, 80, 7.5) for n in (6, 12, 20, 30)]
        self.assertEqual(strains, sorted(strains, reverse=True))
        self.assertTrue(.01 < strains[0] < .05)

    def test_spreading_equations(self):
        """Worked out separately: M 7, R 10 km, T15 5 m, F15 10%, D50 0.3 mm."""
        self.near(le.spread_youd(7, 10, 5, 10, .3, slope=1), 1.406, .1)
        self.near(le.spread_youd(7, 10, 5, 10, .3, w=10), 1.738, .1)
        parts = [(2, 3, 8), (2, 5, 12)]
        self.near(le.spread_kramer(7, 10, parts, slope=2), 2.086, .1)
        self.near(le.spread_kramer(7, 10, parts, w=10), 1.631, .1)
        self.near(le.spread_zhang(.5, 1, None), .6, 1e-6)
        self.near(le.spread_zhang(.5, 1, 10), .4755, .1)
        self.assertEqual(le.spread_kramer(6, 200, parts, slope=.1), 0)

    def test_indexes_of_a_uniform_layer(self):
        hole = le.Hole("x", 0, {"t": "t"}, {"k": "k"})
        layer = le.Layer(2, 6)
        layer.fs["t"], layer.strain["k"], layer.gamma["zhang-t"] = .5, .02, .3
        hole.layers.append(layer)
        self.near(hole.lpi("t"), .5 * (40 - .25 * 32), 1e-9)
        self.near(hole.lsn("k"), 20 * math.log(3), 1e-9)
        self.near(hole.settlement("k"), .08, 1e-9)
        self.near(hole.ldi("t", limit=5), .9, 1e-9)

    def test_layers(self):
        layers = le.analyse(self.BASE).raw["holes"][0].layers
        self.assertEqual([(x.kind, round(x.top, 2), round(x.bottom, 2)) for x in layers],
                         [("dry", 0, 1.5), ("sand", 1.5, 4), ("sand", 4, 6), ("skipped", 6, 7), ("clay", 7, 9.5), ("sand", 9.5, 12)])

    def test_same_factor_of_safety_as_the_triggering_page(self):
        from app import app
        for data in (self.BASE, self.cpt()):
            with self.subTest(data["test_type"]):
                res = app.test_client().post("/calculate", json=dict(data, unit_system="metric", methods=["IB2014", "NCEER2001"], cpt_methods=["IB2014", "Youd2001"], gwt_design=1.5))
                got = res.get_json()["results"]["boreholes"][0]
                hole = le.analyse(data).raw["holes"][0]
                if data["test_type"] == "SPT":
                    for t in hole.triggers:
                        self.near(hole.layers[1].fs[t], got["results_by_method"][t][1]["FS"], 1e-6)
                else:
                    self.near(hole.sand()[-1].fs["IB2014"], got["results"][-1]["FS"], 1e-6)

    def test_cpt_settlement_is_the_one_of_the_triggering_page(self):
        data = self.cpt()
        rows = lq.pd.DataFrame(data["boreholes"][0]["cpt_data"])
        rows["u2"] *= 9.81
        total = lq.calculate_cpt_liquefaction_bi2014(rows, 7, .35, 1.95 / FT, 1.95 / FT)[1]
        self.near(le.analyse(data).raw["settlement"]["CPT-1"]["zhang-IB2014"], total, 1)  # the first slice is cut at the water level

    def test_units_do_not_change_the_result(self):
        bh = self.BASE["boreholes"][0]
        ft = lambda r: dict(r, top=r["top"] / FT, depth=r["depth"] / FT, **({"gamma": r["gamma"] / .157087} if "gamma" in r else {}))
        us = dict(self.BASE, unit_system="imperial", face_height=3 / FT, face_distance=30 / FT, fault_distance=10 / 1.609344, allowed=100 / 25.4,
                  boreholes=[dict(bh, gwt_drill=3 / FT, gwt_design=1.5 / FT, layers=[ft(r) for r in bh["layers"]], skipped=[ft(r) for r in bh["skipped"]])])
        a, b = le.analyse(self.BASE).raw["used"], le.analyse(us).raw["used"]
        self.near(a[0], b[0], .001)
        self.near(a[1], b[1], .001)

    def test_shapes_and_messages(self):
        level = le.analyse(dict(self.BASE, shape="level"))
        self.assertEqual(level.checks[1]["status"], "N/A")
        near, far = (le.analyse(dict(self.BASE, face_distance=L)).raw["used"][1] for L in (15, 60))
        self.assertGreater(near, far)
        self.assertEqual(len(le.analyse(dict(self.BASE, fault_distance="")).raw["holes"][0].spread), 2)
        for change, word in ((dict(shape="slope", slope=0), "slope"), (dict(boreholes=[]), "Drilling Data"), (dict(face_height=""), "free face")):
            with self.assertRaises(gc.InputError) as e:
                le.analyse(dict(self.BASE, **change))
            self.assertIn(word, str(e.exception))

    def test_blow_counts_use_the_water_level_of_the_drilling(self):
        """N was measured with the water at 4 m, not at the design level of 1 m: a higher stress, so a lower corrected N."""
        for model in (lq.NCEER2001(7, .3), lq.IdrissBoulanger2014(7, .3)):
            total, design = 5 * 19, 5 * 19 - 4 * 9.81
            a, b = (model.analyze_layer(5, 10, total, design, 5, gwt_drill=w) for w in (None, 4))
            self.assertLess(b["N1_60cs"], a["N1_60cs"])
            self.assertEqual(a["CSR"], b["CSR"])
        self.near(lq.stress_at_test(5, 95, 1, 4), 95 - 9.81, 1e-9)


class LiquefactionExcel(Base):
    def test_excel_shows_the_us_values_that_were_entered(self):
        from app import app
        layers = [dict(depth=10, spt_n=8, fc=10, gamma=115), dict(depth=30, spt_n=18, fc=8, gamma=120)]
        r = app.test_client().post("/api/export-excel", json=dict(
            test_type="SPT", pga=.35, mw=7, unit_system="imperial", methods=["IB2014"], gwt_drill=5, gwt_design=5, layers=layers,
            boreholes=[dict(name="B", gwt_drill=5, gwt_design=5, layers=layers)]))
        rows = [list(x) for x in openpyxl.load_workbook(io.BytesIO(r.data))["Results (I&B 2014)"].iter_rows(values_only=True)]
        head = next(x for x in rows if "gamma" in x)
        last = dict(zip(head, next(x for x in rows if 18 in x)))
        for key, value in (("Depth", 30), ("depth", 30), ("gamma", 120), ("sigma_v", (10 * 115 + 20 * 120) / 2000)):
            self.near(last[key], value, .1)

    def test_pga_and_magnitude_have_no_default(self):
        from app import app
        http = app.test_client()
        data = dict(test_type="SPT", pga=.35, mw=7, unit_system="imperial", methods=["IB2014"], gwt_drill=5, gwt_design=5,
                    layers=[dict(depth=10, spt_n=8, fc=10, gamma=115)])
        for key, values in dict(pga=(None, "", 0, -.2, 45, "NaN"), mw=(None, "", 0, 3, 12, "NaN")).items():
            for value in values:
                for url in ("/calculate", "/api/export-excel"):
                    with self.subTest(key=key, value=value, url=url):
                        r = http.post(url, json=dict(data, **{key: value}))
                        self.assertEqual(r.status_code, 400)
                        self.assertIn("PGA" if key == "pga" else "Mw", r.get_json()["message"])
        self.assertEqual(gc.seismic_inputs(dict(pga="0.45", mw=7.5)), [.45, 7.5])

    def test_more_shaking_lowers_the_factor_of_safety(self):
        from app import app
        fs = []
        for pga in (.2, .4):
            r = app.test_client().post("/calculate", json=dict(
                test_type="SPT", pga=pga, mw=7.5, unit_system="metric", methods=["IB2014", "NCEER2001"], gwt_drill=1, gwt_design=1,
                boreholes=[dict(name="B", gwt_drill=1, gwt_design=1, layers=[dict(depth=6, spt_n=10, fc=10, gamma=18)])])).get_json()
            fs.append([x[0]["FS"] for x in r["results"]["boreholes"][0]["results_by_method"].values()])
        for low, high in zip(*fs):
            self.near(low / high, 2, 3)  # CSR is proportional to PGA; FS is given with two decimals

    def test_us_units_give_the_same_factor_of_safety(self):
        from app import app
        http = app.test_client()
        rows = [(1.5, 6, 12, 17.3), (4.5, 7, 20, 18), (9, 18, 8, 18.8), (12, 25, 5, 19)]
        si = [dict(depth=d, spt_n=n, fc=f, gamma=g) for d, n, f, g in rows]
        us = [dict(r, depth=r["depth"] / FT, gamma=r["gamma"] / .157087) for r in si]
        for hole in (True, False):
            fs = []
            for units, layers, k in (("metric", si, 1), ("imperial", us, FT)):
                data = dict(test_type="SPT", pga=.35, mw=7, unit_system=units, methods=["IB2014", "NCEER2001"], layers=layers, gwt_drill=3 / k, gwt_design=1 / k)
                if hole:
                    data["boreholes"] = [dict(name="B", gwt_drill=3 / k, gwt_design=1 / k, layers=layers)]
                r = http.post("/calculate", json=data).get_json()["results"]
                r = r["boreholes"][0]["results_by_method"] if hole else r.get("results_by_method", r)
                fs.append([x["FS"] for m in ("IB2014", "NCEER2001") for x in r[m]])
                self.near(r["IB2014"][2]["Depth"], 9 / k, .1)  # shown in the units of the user
            self.assertEqual(len(fs[0]), 8)
            for a, b in zip(*fs):
                self.near(a, b, 2)

    def test_export_with_dry_layers(self):
        from app import app
        base = dict(unit_system="metric", pga=.3, mw=7.5, gwt_drill=2, gwt_design=2)
        spt = dict(base, test_type="SPT", methods=["NCEER2001", "IB2014"],
                   layers=[dict(depth=z, spt_n=6 + z, fc=10, gamma=18, soil_type="SM") for z in (1, 3, 5, 8)])
        cpt = dict(base, test_type="CPT", layers=[dict(depth=.5 * i, qc=6, fs=.03, u2=0) for i in range(1, 20)])
        for data in (spt, cpt):
            with self.subTest(data["test_type"]):
                r = app.test_client().post("/api/export-excel", json=data)
                self.assertEqual(r.status_code, 200, r.data[:200])
                cells = [str(c.value) for s in openpyxl.load_workbook(io.BytesIO(r.data)) for row in s.iter_rows() for c in row]
                self.assertTrue(any("above water table" in c for c in cells))
                self.assertFalse(any(c.lower() in ("nan", "inf", "99") or c.startswith("#") for c in cells))


class Api(Base):
    @classmethod
    def setUpClass(cls):
        app = Flask(__name__)
        app.register_blueprint(design_bp)
        cls.http = app.test_client()

    def test_page_and_excel_show_the_same_figures(self):
        for tool, data in CASES.items():
            with self.subTest(tool):
                page = self.http.post(f"/api/design/{tool}/calculate", json=data)
                self.assertEqual(page.status_code, 200, page.get_json())
                figures = page.get_json()["figures"]
                self.assertTrue(figures and all(f["image"].startswith("data:image/png") for f in figures))
                book = openpyxl.load_workbook(io.BytesIO(self.http.post(f"/api/design/{tool}/export-excel", json=data).data))
                self.assertEqual(sum(len(s._images) for s in book), len(figures))

    def test_bad_input_gives_a_message(self):
        r = self.http.post("/api/design/cantilever-excavation/calculate", json=dict(CASES["cantilever-excavation"], dl=2))
        self.assertEqual(r.status_code, 400)
        self.assertIn("excavation depth", r.get_json()["message"])

    def test_typeset_formulas_match_the_plain_ones(self):
        entries = self.http.get("/api/kb").get_json()["entries"]
        self.assertTrue(any(e.get("tex") for e in entries))
        for e in entries:
            for plain, tex in zip(e["formulas"], e.get("tex") or [None] * len(e["formulas"]), strict=True):
                if tex:
                    with self.subTest(plain):
                        self.assertEqual(tex.count("{"), tex.count("}"))
                        self.assertNotIn("/", tex.replace("kN/m", "").replace("\\text{", ""))  # fractions are stacked
                        self.assertEqual(re.findall(r"\d+\.\d+", plain), re.findall(r"\d+\.\d+", tex))

    def test_both_themes_are_readable(self):
        """Text colours need a contrast of at least 4.5:1 on their page colours (WCAG AA)."""
        src = Path(__file__).resolve().parents[1] / "src"
        base = (src / "static/css/style.css").read_text(encoding="utf-8").split("}")[0]
        dark_css, light_css = (src / "static/css/theme.css").read_text(encoding="utf-8").split("}")[:2]

        def colours(css):
            return dict(re.findall(r"--([\w-]+):\s*(#[0-9a-fA-F]{6})", css))

        def luminance(c):
            v = [int(c[i:i + 2], 16) / 255 for i in (1, 3, 5)]
            v = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in v]
            return 0.2126 * v[0] + 0.7152 * v[1] + 0.0722 * v[2]

        names = ["text-heading", "text-body", "text-primary", "text-secondary", "primary-color",
                 "c-info", "c-warn", "c-violet", "c-good", "c-danger", "c-tab", "c-placeholder"]
        for theme, css, pages in [("dark", {**colours(base), **colours(dark_css)}, ["#1a1f2c", "#3d2b1f"]),
                                  ("light", colours(light_css), ["#ffffff", "#f1f5f3", "#e7f1ed", "#dcebe5"])]:
            for name in names:
                for page in pages:
                    with self.subTest(theme=theme, colour=name, page=page):
                        hi, lo = sorted([luminance(css[name]), luminance(page)], reverse=True)
                        self.assertGreaterEqual((hi + 0.05) / (lo + 0.05), 4.5)

    def test_website_text_is_english(self):
        src = Path(__file__).resolve().parents[1] / "src"
        self.assertIn('<html lang="en"', (src / "templates/index.html").read_text(encoding="utf-8"))
        files = [src / "templates/index.html", *(src / "static/js").glob("*.js"), *(src / "knowledge").glob("*.json"), *src.glob("*.py"), *(src / "routes").glob("*.py")]
        for f in files:
            with self.subTest(f.name):
                self.assertNotRegex(f.read_text(encoding="utf-8"), r"[\u3400-\u9fff]")

    def test_every_knowledge_entry_names_its_source(self):
        entries = self.http.get("/api/kb").get_json()["entries"]
        self.assertGreaterEqual(len(entries), 20)
        self.assertTrue(all(e.get("sources") for e in entries))
        self.assertNotIn("Taiwan", str(entries))


if __name__ == "__main__":
    unittest.main()
