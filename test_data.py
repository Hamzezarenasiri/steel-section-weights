"""Checks on the published files (standard library only): python -m unittest"""
import csv, json, math, unittest
from pathlib import Path

from build import area_i, area_l

DATA = Path(__file__).parent / "data"


def load(f):
    with open(DATA / f"{f}.csv", encoding="utf-8-sig") as h:
        return [{k: v if k in ("designation", "market_name_fa") else float(v) for k, v in r.items()} for r in csv.DictReader(h)]


class Weights(unittest.TestCase):
    def near(self, r, area_mm2, tol):
        got, want = r["kg_per_m"], area_mm2 * 7850 / 1e6
        self.assertLessEqual(abs(got - want), tol * want, f"{r['designation']}: {got} vs {want:.3f} kg/m")

    def test_i_sections_from_geometry(self):
        for f in ("ipe", "hea", "heb", "hem"):
            for r in load(f):
                self.near(r, area_i(r["h_mm"], r["b_mm"], r["tw_mm"], r["tf_mm"], r["r_mm"]), 0.005)

    def test_angles_from_geometry(self):
        for r in load("angle"):
            self.near(r, area_l(r["h_mm"], r["t_mm"], r["r_mm"]), 0.005)

    def test_all_from_area(self):
        for f in ("ipe", "hea", "heb", "hem", "upn", "angle", "rebar", "box", "pipe", "flat"):
            for r in load(f):  # tables give two or three digits, so small sections differ by their rounding only
                self.assertLessEqual(abs(r["kg_per_m"] - r["area_cm2"] * 0.785), 0.006 * r["kg_per_m"] + 0.0006, r["designation"])

    def test_plate(self):
        for r in load("plate"):
            self.assertAlmostEqual(r["kg_per_m2"], r["t_mm"] * 7.85, delta=0.0006)

    def test_rebar_from_diameter(self):
        for r in load("rebar"):
            d = float(r["designation"].lstrip("D"))
            self.near(r, math.pi * d * d / 4, 0.003)

    def test_box_against_supplier_table(self):
        """Murray Steel Products, cold formed SHS to EN 10219, kg/m (three significant digits)."""
        pub = {("80x80", 5): 11.3, ("100x100", 4): 11.7, ("100x100", 5): 14.4, ("100x100", 6): 17.0, ("120x120", 5): 17.5, ("120x120", 6): 20.7, ("120x120", 8): 26.4,
               ("150x150", 5): 22.3, ("150x150", 6): 26.4, ("150x150", 8): 33.9, ("200x200", 5): 30.1, ("200x200", 6): 35.8, ("200x200", 8): 46.5, ("200x200", 10): 57.0}
        seen = 0
        for r in load("box"):
            k = (r["designation"].split()[1], r["t_mm"])
            if k in pub:
                seen += 1
                self.assertLessEqual(abs(r["kg_per_m"] / pub[k] - 1), 0.004, r["designation"])
        self.assertEqual(seen, len(pub))

    def test_unique_and_same_in_json(self):
        for p in sorted(DATA.glob("*.csv")):
            rows = load(p.stem)
            names = [r["designation"] for r in rows]
            self.assertEqual(len(names), len(set(names)), p.stem)
            self.assertEqual(rows, json.loads(p.with_suffix(".json").read_text(encoding="utf-8"))["rows"])


if __name__ == "__main__":
    unittest.main()
