import unittest
from datetime import date

from vol_calculator import portfolio_csv_download_filename


class PortfolioDownloadFilenameTests(unittest.TestCase):
    def test_named_saved_portfolio_includes_name_and_iso_download_date(self):
        filename = portfolio_csv_download_filename(
            {"name": "December Risk", "owner": "Brad"},
            date(2026, 12, 2),
        )

        self.assertEqual(filename, "December Risk_2026-12-02.csv")

    def test_unnamed_or_uploaded_book_uses_portfolio_base_name(self):
        for book_source in (
            {"name": None, "owner": None},
            {"name": "uploaded book", "owner": "CSV file"},
            {"name": "daily positions", "owner": "Daily Prop"},
        ):
            with self.subTest(book_source=book_source):
                filename = portfolio_csv_download_filename(
                    book_source,
                    date(2026, 12, 2),
                )
                self.assertEqual(filename, "Portfolio_2026-12-02.csv")

    def test_saved_name_is_sanitized_for_filesystem_use(self):
        filename = portfolio_csv_download_filename(
            {"name": r"Q4/puts: short?", "owner": "Brad"},
            date(2026, 12, 2),
        )

        self.assertEqual(filename, "Q4_puts_ short__2026-12-02.csv")

    def test_empty_sanitized_name_uses_portfolio_fallback(self):
        filename = portfolio_csv_download_filename(
            {"name": "///", "owner": "Brad"},
            date(2026, 12, 2),
        )

        self.assertEqual(filename, "Portfolio_2026-12-02.csv")


if __name__ == "__main__":
    unittest.main()
