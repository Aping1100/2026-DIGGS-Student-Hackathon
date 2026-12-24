"""Checks of the design tools against published worked examples and closed-form answers.

Run from submissions/dalah_san:  python -m unittest discover tests
Expected numbers are the answers printed in the cited books. Only inputs and answers are used here.
"""
import io
import math
import sys
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))

import openpyxl
from flask import Flask

import embedded_wall as ew
import pile_foundation as pf
import retaining_wall as rw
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

    def test_heave_closed_form(self):
        g = ew.Ground([clay(0, 50, 17, 50)], 10, 99, 99, q=10)
        X = 16 - 8
        expected = 50 * X * X * (math.pi / 2 + math.acos(2 / X)) / ((17 * 10 + 10) * X * X / 2)
        self.near(ew.heave_circle(g, 16, 8)["fs"], expected, .1)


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


LAYERS = [dict(code="SF", type="D", bottom=2, gamma=18, c=0, phi=28), dict(code="CL", type="U", bottom=9, gamma=18, su=60),
          dict(code="SM", type="D", bottom=30, gamma=19, c=0, phi=32)]
CASES = {
    "retaining-wall": dict(stem_height=6, stem_top=.5, stem_bottom=.7, base_thickness=.7, toe=.7, heel=3.2, embedment=1.5, gamma1=18, phi1=30, gamma2=19, phi2=20, c2=40),
    "pile-foundation": dict(diameter=.8, length=15, load=500, n1=2, n2=2, spacing=2.4, lateral=50, yield_moment=700, lateral_modulus=8000, layers=LAYERS),
    "cantilever-excavation": dict(de=4, dl=14, dw_ret=3, dw_exc=4, layers=LAYERS),
    "supported-wall": dict(de=8, dl=18, ds=6, dw_ret=3, dw_exc=8, layers=LAYERS),
}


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

    def test_every_knowledge_entry_names_its_source(self):
        entries = self.http.get("/api/kb").get_json()["entries"]
        self.assertGreaterEqual(len(entries), 20)
        self.assertTrue(all(e.get("sources") for e in entries))


if __name__ == "__main__":
    unittest.main()
