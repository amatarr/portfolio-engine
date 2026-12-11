from datetime import date
import unittest

from vol_calculator import vol_surface as vs

TODAY = date(2026, 12, 7)
HEADER = ["Corn IV Feed", 0.0] + [n for n, _ in vs.NODES]


def _row(label, ivs):
    return ["", label] + [ivs.get(n, "") for n, _ in vs.NODES]


SKEW = {n: 0.15 + 0.10 * abs(d - 0.5) for n, d in vs.NODES}  # 15% ATM, 19.5% at the 5-delta wings


class ReadTests(unittest.TestCase):
    def test_option_month_labels(self):
        self.assertEqual(vs.parse_option_month("C_2027_01"), ("Corn", 1, 2027))
        self.assertEqual(vs.parse_option_month("S_2028_11"), ("Soybean", 11, 2028))
        self.assertIsNone(vs.parse_option_month("ZCEH27"))
        self.assertIsNone(vs.parse_option_month("C_2027_13"))

    def test_tables_are_read_under_their_header(self):
        grid = [
            ["Corn", "price", "", "Corn IV Feed"],
            ["ZCEH27", 464.75] + HEADER[1:],
            ["ZCEK27", 474.25, "C_2027_01"] + [SKEW[n] for n, _ in vs.NODES],
            ["", "", "C_2028_12"] + [""] * len(vs.NODES),
        ]
        # The CQG columns sit left of the table: shift the header to line up.
        grid[1] = ["ZCEH27", 464.75, 0.0] + [n for n, _ in vs.NODES]
        rows = vs.read_tables(grid)
        self.assertEqual([r["option_month"] for r in rows], ["C_2027_01", "C_2028_12"])
        self.assertAlmostEqual(rows[0]["ivs"]["ATM"], 0.15)
        self.assertEqual(len(rows[0]["ivs"]), 19)
        self.assertEqual(rows[1]["ivs"], {})

    def test_errors_and_zeros_are_skipped(self):
        grid = [HEADER, _row("S_2027_01", {"ATM": 0.12, "25P": "#N/A", "25C": 0, "5C": -2146826246})]
        self.assertEqual(vs.read_tables(grid)[0]["ivs"], {"ATM": 0.12})


class SurfaceTests(unittest.TestCase):
    def setUp(self):
        rows = [
            {"option_month": "C_2027_01", "ivs": SKEW},
            {"option_month": "C_2027_03", "ivs": {"ATM": 0.17, "25P": 0.18, "25C": 0.175}},
            {"option_month": "C_2027_04", "ivs": {n: v for n, v in SKEW.items() if n != "ATM"}},
            {"option_month": "C_2027_05", "ivs": {n: v for n, v in SKEW.items() if n != "ATM"}},  # ATM blank
            {"option_month": "C_2026_12", "ivs": SKEW},   # expired 20 Nov 2026
            {"option_month": "C_2028_12", "ivs": {}},     # empty month
        ]
        self.surfaces = vs.build_surfaces(rows, TODAY)

    def test_months_map_to_futures_and_expiries(self):
        self.assertEqual(
            [s["option_month"] for s in self.surfaces], ["C_2027_01", "C_2027_03", "C_2027_04", "C_2027_05"]
        )
        jan = self.surfaces[0]
        self.assertEqual((jan["underlying"], jan["expiry"], jan["days"]), ("ZCH27", date(2026, 12, 24), 17))

    def test_atm_iv_is_the_standard_months_atm_cell_only(self):
        # ZCH27: the March options, not the nearer January serial (0.15).
        self.assertAlmostEqual(vs.atm_iv_for(self.surfaces, "ZCH27"), 0.17)
        self.assertEqual(vs.standard_surface(self.surfaces, "ZCH27")["option_month"], "C_2027_03")
        # ZCK27: May's ATM cell is blank -- no fallback to the April serial.
        self.assertIsNone(vs.atm_iv_for(self.surfaces, "ZCK27"))
        self.assertIsNone(vs.atm_iv_for(self.surfaces, "ZCZ26"))
        self.assertIsNone(vs.atm_iv_for(self.surfaces, "ZCZ28"))

    def test_node_strikes_read_back_their_own_iv(self):
        jan, f = self.surfaces[0], 465.0
        for node, delta in vs.NODES:
            strike = vs.strike_at_delta(f, delta, jan["ivs"][node], jan["days"])
            self.assertAlmostEqual(vs.iv_at_strike(jan, f, strike), jan["ivs"][node], 6)

    def test_between_nodes_the_strike_matches_its_delta(self):
        jan, f = self.surfaces[0], 465.0
        for strike in (445, 455, 465, 475, 485):
            iv = vs.iv_at_strike(jan, f, strike)
            delta = vs.call_delta(f, strike, iv, jan["days"])
            lo = max(d for _, d in vs.NODES if d <= delta + 1e-9)
            hi = min(d for _, d in vs.NODES if d >= delta - 1e-9)
            v = {d: jan["ivs"][n] for n, d in vs.NODES}
            expected = v[lo] if hi == lo else v[lo] + (v[hi] - v[lo]) * (delta - lo) / (hi - lo)
            self.assertAlmostEqual(iv, expected, 6)
        self.assertGreater(vs.iv_at_strike(jan, f, 445), vs.iv_at_strike(jan, f, 465))

    def test_nothing_is_filled_past_the_table(self):
        jan, march, f = self.surfaces[0], self.surfaces[1], 465.0
        self.assertIsNone(vs.iv_at_strike(jan, f, 300))   # past 5P
        self.assertIsNone(vs.iv_at_strike(jan, f, 700))   # past 5C
        # March has only 25P, ATM, 25C: between them it reads, next to the blanks it doesn't.
        atm_strike = vs.strike_at_delta(f, 0.5, 0.17, march["days"])
        self.assertAlmostEqual(vs.iv_at_strike(march, f, atm_strike), 0.17, 6)
        self.assertIsNone(vs.iv_at_strike(march, f, atm_strike + 3))

    def test_leg_uses_its_own_option_month(self):
        march = vs.surface_for_leg(self.surfaces, "ZCH27", expiry_date=date(2027, 2, 19))
        self.assertEqual(march["option_month"], "C_2027_03")
        self.assertEqual(vs.surface_for_leg(self.surfaces, "ZCH27", days=20)["option_month"], "C_2027_01")


if __name__ == "__main__":
    unittest.main()
