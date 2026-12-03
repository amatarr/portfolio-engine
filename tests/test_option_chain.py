from datetime import date, datetime, timezone
import unittest

from vol_calculator import option_chain as oc
from vol_calculator.contracts import _option_expiry_for_named_month
from vol_calculator.pricing import AmericanOptionPricer

RATE = 0.038


def _quotes(futures_price, days, vol_at, strikes, half_spread=0.125, shift=0.0):
    """Two-sided quotes priced with our own pricer (option prices taken at futures_price + shift)."""

    quotes = []
    for strike in strikes:
        for kind in ("call", "put"):
            price = AmericanOptionPricer(futures_price + shift, strike, RATE, vol_at(strike), days, kind).price()
            quotes.append({"strike": strike, "kind": kind, "bid": price - half_spread, "ask": price + half_spread})
    return quotes


class CodeTests(unittest.TestCase):
    def test_option_codes_parse(self):
        self.assertEqual(
            oc.parse_option_code("/C450A27"),
            {"commodity": "Corn", "strike": 450.0, "kind": "call", "month": 1, "year": 2027},
        )
        put = oc.parse_option_code("/S1100X27")
        self.assertEqual((put["commodity"], put["kind"], put["month"]), ("Soybean", "put", 12))
        self.assertIsNone(oc.parse_option_code("/CH27"))

    def test_futures_and_chains(self):
        self.assertEqual(oc.futures_contract("/WH27"), "ZWH27")
        self.assertIsNone(oc.futures_contract("/C450A27"))
        self.assertEqual(oc.parse_chain("0#/SF27+"), {"commodity": "Soybean", "month": 1, "year": 2027})

    def test_serial_options_sit_on_the_next_listed_future(self):
        self.assertEqual(oc.underlying_future("Corn", 1, 2027), "/CH27")
        self.assertEqual(oc.underlying_future("Corn", 6, 2027), "/CN27")
        self.assertEqual(oc.underlying_future("Soybean", 1, 2027), "/SF27")
        self.assertEqual(oc.underlying_future("Soybean", 12, 2027), "/SF28")

    def test_option_codes_cover_the_grid_around_the_price(self):
        codes = oc.option_codes("Corn", 1, 2027, 462, width=0.05)
        self.assertEqual(codes[:2], ["/C440A27", "/C440M27"])
        self.assertEqual(codes[-1], "/C485M27")


class ExpiryTests(unittest.TestCase):
    def test_holiday_fridays_move_to_the_day_before(self):
        self.assertEqual(_option_expiry_for_named_month(2027, 1), date(2026, 12, 24))  # not Christmas
        self.assertEqual(_option_expiry_for_named_month(2027, 4), date(2027, 3, 25))   # not Good Friday
        self.assertEqual(_option_expiry_for_named_month(2027, 2), date(2027, 1, 22))   # unchanged


class ImpliedVolTests(unittest.TestCase):
    def test_round_trip(self):
        for kind, strike in (("call", 470), ("put", 450), ("call", 455)):
            price = AmericanOptionPricer(462, strike, RATE, 0.17, 30, kind).price()
            self.assertAlmostEqual(oc.implied_vol(price, 462, strike, 30, RATE, kind), 0.17, places=4)

    def test_price_at_or_below_intrinsic_has_no_vol(self):
        self.assertIsNone(oc.implied_vol(10.0, 470, 460, 30, RATE, "call"))

    def test_quote_filters(self):
        self.assertEqual(oc.quote_mid(5.0, 5.25), 5.125)
        self.assertIsNone(oc.quote_mid(0.0, 5.25))      # one-sided
        self.assertIsNone(oc.quote_mid(5.0, 7.5))       # too wide
        self.assertIsNone(oc.quote_mid(0.0, 0.125))     # too small to mean anything


class SmileTests(unittest.TestCase):
    def test_flat_vol_comes_back_flat(self):
        quotes = _quotes(462, 30, lambda k: 0.16, range(430, 500, 5), half_spread=0.0)
        points = oc.smile(quotes, 462, 30, RATE)
        self.assertGreater(len(points), 10)
        for p in points:
            self.assertAlmostEqual(p["iv"], 0.16, places=3)

    def test_parity_recovers_the_futures_price_of_the_option_quotes(self):
        quotes = _quotes(462, 30, lambda k: 0.16, range(440, 490, 5), half_spread=0.0, shift=0.75)
        self.assertAlmostEqual(oc.implied_forward(quotes, 462, 30, RATE), 462.75, delta=0.05)

    def test_atm_iv_follows_the_live_price(self):
        points = [{"strike": 450, "iv": 0.15, "side": "put"}, {"strike": 460, "iv": 0.16, "side": "call"}]
        self.assertAlmostEqual(oc.iv_at(points, 455), 0.155)
        self.assertAlmostEqual(oc.iv_at(points, 458), 0.158)
        self.assertIsNone(oc.iv_at(points, 470))

    def test_build_smiles_from_pushed_rows(self):
        today = date(2026, 12, 3)
        days = (date(2026, 12, 24) - today).days
        now = datetime(2026, 12, 3, 15, tzinfo=timezone.utc).isoformat()
        rows = []
        for q in _quotes(462, days, lambda k: 0.15 + 0.0005 * abs(k - 462), range(440, 490, 5)):
            code = f"/C{q['strike']}{'A' if q['kind'] == 'call' else 'M'}27"
            rows.append({
                "code": code, "chain": "0#/CF27+", "bid": q["bid"], "ask": q["ask"],
                "fut_code": "/CH27", "fut_bid": 462.0, "fut_ask": 462.0, "fut_last": 462.0, "updated_at": now,
            })
        smiles = oc.build_smiles(rows, RATE, today)
        self.assertEqual(len(smiles), 1)
        s = smiles[0]
        self.assertEqual((s["underlying"], s["expiry"], s["days"]), ("ZCH27", date(2026, 12, 24), days))
        iv, picked = oc.atm_iv_for(smiles, "ZCH27", 462)
        self.assertIs(picked, s)
        self.assertAlmostEqual(iv, 0.15, delta=0.005)
        self.assertEqual(oc.atm_iv_for(smiles, "ZCK27", 470), (None, None))


if __name__ == "__main__":
    unittest.main()
