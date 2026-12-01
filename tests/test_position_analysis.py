import copy
from datetime import date
import unittest

from vol_calculator import (
    AmericanOption,
    Future,
    GreekEngine,
    Market,
    Portfolio,
    Structure,
    position_analysis_groups,
)


class PositionAnalysisTests(unittest.TestCase):
    def test_positions_are_sorted_by_strike_ascending(self):
        portfolio = Portfolio()
        portfolio.add(AmericanOption(1, 450, 60, "call", 0.25, "ZCZ26"))
        portfolio.add(AmericanOption(1, 400, 60, "put", 0.25, "ZCZ26"))
        portfolio.add(AmericanOption(1, 425, 60, "call", 0.25, "ZCZ26"))

        group = position_analysis_groups(portfolio)[0]

        self.assertEqual(
            [position["key"][2] for position in group["positions"]],
            [400, 425, 450],
        )

    def test_groups_netted_instruments_by_commodity_and_tenor(self):
        portfolio = Portfolio()
        portfolio.add(Future(2, "ZCZ26"))
        portfolio.add(Structure([
            AmericanOption(
                2, 450, 60, "call", 0.25, "ZCZ26",
                option_month="Nov 2026", expiry_date=date(2026, 10, 23),
            ),
            AmericanOption(
                -1, 450, 60, "call", 0.35, "ZCZ26",
                option_month="Nov 2026", expiry_date=date(2026, 10, 23),
            ),
        ], name="Call spread"))
        portfolio.add(AmericanOption(
            1, 440, 30, "put", 0.20, "ZCZ26",
            option_month="Oct 2026", expiry_date=date(2026, 9, 25),
        ))
        portfolio.add(Future(1, "ZWH27"))

        corn_groups = [
            group for group in position_analysis_groups(portfolio)
            if group["commodity"] == "Corn"
        ]

        self.assertEqual(len(corn_groups), 3)
        futures = next(group for group in corn_groups if group["expiry_days"] is None)
        self.assertEqual(futures["positions"][0]["quantity"], 2)
        self.assertEqual(futures["positions"][0]["unit_portfolio"].positions[0].quantity, 1)

        calls = next(group for group in corn_groups if group["expiry_days"] == 60)
        net_call = calls["positions"][0]
        self.assertEqual(net_call["quantity"], 1)
        self.assertEqual(
            [leg.quantity for leg in net_call["portfolio"].positions], [2, -1]
        )
        self.assertEqual(net_call["unit_portfolio"].positions[0].quantity, 1)
        self.assertAlmostEqual(
            net_call["unit_portfolio"].positions[0].volatility,
            0.25 + 0.10 / 3,
        )

    def test_zero_net_position_keeps_incremental_instrument_available(self):
        portfolio = Portfolio()
        portfolio.add(AmericanOption(
            1, 450, 60, "call", 0.25, "ZCZ26",
            expiry_date=date(2026, 10, 23),
        ))
        portfolio.add(AmericanOption(
            -1, 450, 60, "call", 0.25, "ZCZ26",
            expiry_date=date(2026, 10, 23),
        ))

        position = position_analysis_groups(portfolio)[0]["positions"][0]

        self.assertEqual(position["quantity"], 0)
        self.assertEqual(len(position["portfolio"].positions), 2)
        self.assertEqual(position["unit_portfolio"].positions[0].quantity, 1)

    def test_net_and_incremental_greeks_use_the_selected_quantity_scale(self):
        portfolio = Portfolio()
        portfolio.add(Future(3, "ZCZ26"))
        position = position_analysis_groups(portfolio)[0]["positions"][0]
        market = Market(futures_prices={"ZCZ26": 432.0})

        net_report = GreekEngine.report_dollars(
            position["portfolio"], market, contract="ZCZ26"
        )
        incremental_report = GreekEngine.report_dollars(
            position["unit_portfolio"], market, contract="ZCZ26"
        )

        self.assertAlmostEqual(
            net_report["Delta (contracts)"],
            3 * incremental_report["Delta (contracts)"],
        )

    def test_signed_incremental_quantity_scales_greeks(self):
        portfolio = Portfolio()
        portfolio.add(Future(1, "ZCZ26"))
        position = position_analysis_groups(portfolio)[0]["positions"][0]
        market = Market(futures_prices={"ZCZ26": 432.0})
        one_contract_delta = GreekEngine.report_dollars(
            position["unit_portfolio"], market, contract="ZCZ26"
        )["Delta (contracts)"]

        for quantity in (100, -50):
            sized_portfolio = copy.deepcopy(position["unit_portfolio"])
            sized_portfolio.positions[0].quantity = quantity
            sized_delta = GreekEngine.report_dollars(
                sized_portfolio, market, contract="ZCZ26"
            )["Delta (contracts)"]
            self.assertAlmostEqual(sized_delta, quantity * one_contract_delta)


if __name__ == "__main__":
    unittest.main()
