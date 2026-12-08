"""
Reads live CQGXL quotes off NEW_Live_Quotes_prototype.xls (via
xlwings/COM) and pushes them to Supabase, so the deployed Streamlit app --
which can't see this machine's Excel -- can read live-ish prices instead.
The same sheet's corn and soybean IV-by-delta tables (Brad's LSEG vol
surface, see vol_calculator/vol_surface.py) go to the VolSurface table.

Two people can run this at once: a row Brad pushed in the last
FRESH_SECONDS is left alone by anyone else, so his prices win while he is
live and the others take over when he stops.

The watchlist keeps itself current: once a day (and at start-up) the
next CONTRACTS_PER_COMMODITY contracts still trading are written into
the Quotes sheet as CQGXLContractData formulas, so an expired contract
drops off and the next listed month takes its place. The workbook is
created if it doesn't exist yet. Supabase keeps an expired contract's
last row; the app hides it except to price a position still held on it.

Run this in a loop (Start Live Quotes.bat) while Excel/CQGXL is open.
Needs supabase_url and supabase_service_key in .streamlit/secrets.toml.

    py push_quotes_supabase.py                         # push every 5 s
    py push_quotes_supabase.py --dry-run --once        # roll + read, no Supabase
    py push_quotes_supabase.py --dry-run --once --today 2026-12-15

The VolSurface table is created once by supabase_vol_surface.sql.
"""

import argparse
import datetime
import os
import json
import time
import tomllib

import xlwings as xw

from vol_calculator.contracts import active_contracts
from vol_calculator.cqg_quotes import _convert_cqg_symbol, to_cqg_symbol
from vol_calculator.vol_surface import parse_option_month, read_tables

WORKBOOK_PATH = "NEW_Live_Quotes_prototype.xls"
SHEET_NAME = "Quotes"
TABLE_NAME = "Quotes"
SURFACE_TABLE = "VolSurface"
SURFACE_SNAPSHOT_PATH = "_vol_surface_snapshot.json"

# Whose rows win when more than one machine pushes: a row one of these
# names pushed less than FRESH_SECONDS ago is not overwritten by anyone else.
PRIORITY_SOURCES = ("Brad",)
FRESH_SECONDS = 30
PUSH_INTERVAL_SECONDS = 5
CONTRACTS_PER_COMMODITY = 6
XLS_FILE_FORMAT = 56  # Excel 97-2003 workbook

# "Pushed by" cell on the Quotes sheet: the name typed next to the label
# goes out with every price (the Quotes table's source column), and the
# app shows it as "Live Quotes (<name>)".
PUSHED_BY_LABEL_CELL = "D1"
PUSHED_BY_CELL = "E1"

# One named block per commodity on the Quotes sheet: a symbol column and
# a price column, one row per contract.
WATCHLIST_NAMES = {
    "Corn": "Watchlist_Corn",
    "Soybean": "Watchlist_Soybean",
    "SRW Wheat": "Watchlist_Wheat",
}


def _load_secrets():
    with open(".streamlit/secrets.toml", "rb") as f:
        return tomllib.load(f)


def open_workbook():
    """The open Live_Quotes.xls (opening or creating it as needed)."""

    path = os.path.abspath(WORKBOOK_PATH)
    if os.path.exists(path):
        return xw.Book(path)

    app = xw.apps.active if xw.apps.count else xw.App()
    wb = app.books.add()
    wb.sheets[0].name = SHEET_NAME
    _save(wb, path)
    return wb


def _save(wb, path=None):
    alerts = wb.app.display_alerts
    wb.app.display_alerts = False  # no .xls compatibility prompt
    try:
        if path:
            wb.api.SaveAs(path, XLS_FILE_FORMAT)
        else:
            wb.api.Save()
    finally:
        wb.app.display_alerts = alerts


def sync_watchlists(wb, today):
    """
    Writes today's contracts into the Quotes sheet, rewriting a row only
    when its contract changed, and keeps each Watchlist_* name on its
    block. Returns the number of rows rewritten.
    """

    try:
        sheet = wb.sheets[SHEET_NAME]
    except Exception:
        sheet = wb.sheets.add(SHEET_NAME)

    changed = 0
    for i, (commodity, name) in enumerate(WATCHLIST_NAMES.items()):
        top = 1 + i * (CONTRACTS_PER_COMMODITY + 2)
        if sheet.range((top, 1)).value != commodity:
            sheet.range((top, 1)).value = commodity
            sheet.range((top, 2)).value = "price"

        for row, contract in enumerate(active_contracts(commodity, CONTRACTS_PER_COMMODITY, today), top + 1):
            symbol = to_cqg_symbol(contract)
            if sheet.range((row, 1)).value != symbol:
                sheet.range((row, 1)).value = symbol
                sheet.range((row, 2)).formula = f'=CQGXLContractData("{symbol}", "Close")'
                changed += 1

        block = sheet.range((top + 1, 1), (top + CONTRACTS_PER_COMMODITY, 2))
        wb.names.add(name, f"='{SHEET_NAME}'!{block.address}")

    if sheet.range(PUSHED_BY_LABEL_CELL).value != "Pushed by":
        sheet.range(PUSHED_BY_LABEL_CELL).value = "Pushed by"
        changed += 1

    if changed:
        _save(wb)
    return changed


def read_live_quotes(wb):
    """
    The live CQGXL watchlist -- [{"commodity", "contract", "price"}, ...].
    Skips a cell showing text (e.g. "Disconnected from server.") or an
    error instead of a number.
    """

    quotes = []
    for commodity, name in WATCHLIST_NAMES.items():
        try:
            rng = wb.names[name].refers_to_range
        except Exception:
            continue

        for symbol, price, *_ in rng.options(ndim=2).value:
            if not symbol or price is None:
                continue
            try:
                price = float(price)
            except (TypeError, ValueError):
                continue
            quotes.append({
                "commodity": commodity,
                "contract": _convert_cqg_symbol(str(symbol)),
                "price": price,
            })

    return quotes


def read_pushed_by(wb):
    """The name in the "Pushed by" cell, or None when it's blank."""

    try:
        value = wb.sheets[SHEET_NAME].range(PUSHED_BY_CELL).value
    except Exception:
        return None
    name = str(value).strip() if value is not None else ""
    return name[:40] or None


def read_vol_surface(wb):
    """
    The IV-by-delta rows on the Quotes sheet -- [{"option_month",
    "commodity", "ivs": {node: iv}}] -- an empty month with ivs {}.
    """

    grid = wb.sheets[SHEET_NAME].used_range.options(ndim=2).value
    rows = []
    for row in read_tables(grid):
        commodity, _, _ = parse_option_month(row["option_month"])
        rows.append({"option_month": row["option_month"], "commodity": commodity, "ivs": row["ivs"]})
    return rows


def write_surface_snapshot(rows, pushed_by, now):
    """Local copy of the last surface read, for the app run on this machine."""

    payload = {
        "updated_at": now,
        "rows": [dict(row, updated_at=now, source=pushed_by) for row in rows],
    }
    tmp = SURFACE_SNAPSHOT_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f)
    os.replace(tmp, SURFACE_SNAPSHOT_PATH)


def _held_by_priority(client, table, key, pushed_by):
    """Keys of the rows a priority pusher (not us) refreshed in the last FRESH_SECONDS."""

    if pushed_by in PRIORITY_SOURCES:
        return set()
    try:
        rows = client.table(table).select(f"{key},source,updated_at").execute().data
    except Exception:
        return set()
    now = datetime.datetime.now(datetime.timezone.utc)
    held = set()
    for row in rows:
        if row.get("source") not in PRIORITY_SOURCES:
            continue
        try:
            age = (now - datetime.datetime.fromisoformat(row["updated_at"])).total_seconds()
        except (TypeError, ValueError):
            continue
        if age < FRESH_SECONDS:
            held.add(row[key])
    return held


_surface_table = True  # False once Supabase says there is no VolSurface table


def push_surface(client, rows, pushed_by, now):
    """Upserts the surface rows not held by a priority pusher; returns how many went out."""

    global _surface_table

    if not rows or not _surface_table:
        return 0
    held = _held_by_priority(client, SURFACE_TABLE, "option_month", pushed_by)
    out = [dict(row, updated_at=now, source=pushed_by) for row in rows if row["option_month"] not in held]
    if not out:
        return 0
    try:
        client.table(SURFACE_TABLE).upsert(out, on_conflict="option_month").execute()
    except Exception as e:
        if SURFACE_TABLE not in str(e):
            raise
        _surface_table = False
        print(
            f"No {SURFACE_TABLE} table in Supabase yet, so the IV surface is not pushed (prices still are). "
            "Run supabase_vol_surface.sql in the Supabase SQL Editor, then restart this window."
        )
        return 0
    return len(out)


_source_column = True  # False once Supabase says the Quotes table has no source column


def push_once(client, quotes, pushed_by=None):

    global _source_column

    if not quotes:
        return 0

    now = datetime.datetime.now(datetime.timezone.utc).isoformat()

    held = _held_by_priority(client, TABLE_NAME, "contract", pushed_by)
    rows = [
        {"contract": q["contract"], "price": q["price"], "updated_at": now}
        for q in quotes
        if q["contract"] not in held
    ]
    if not rows:
        return 0
    if _source_column:
        for row in rows:
            row["source"] = pushed_by

    # One network round-trip for every contract instead of one per
    # contract -- at a short poll interval, 18 sequential calls (~100ms
    # each) was eating a meaningful chunk of the cycle budget on its own.
    try:
        client.table(TABLE_NAME).upsert(rows, on_conflict="contract").execute()
    except Exception as e:
        if not _source_column or "source" not in str(e):
            raise
        # Prices keep flowing without the name until the column exists.
        _source_column = False
        print(
            f'The {TABLE_NAME} table has no source column, so the "Pushed by" name is not sent. Run in the '
            f'Supabase SQL Editor: alter table "{TABLE_NAME}" add column if not exists source text;'
            " -- then restart this window."
        )
        for row in rows:
            row.pop("source")
        client.table(TABLE_NAME).upsert(rows, on_conflict="contract").execute()

    return len(rows)


def main():

    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--dry-run", action="store_true", help="roll and read the watchlist, but don't touch Supabase")
    parser.add_argument("--once", action="store_true", help="run one cycle and exit")
    parser.add_argument("--today", type=datetime.date.fromisoformat, help="pretend it's this date (YYYY-MM-DD), to test a roll")
    args = parser.parse_args()

    client = None
    if not args.dry_run:
        from supabase import create_client

        secrets = _load_secrets()
        client = create_client(secrets["supabase_url"], secrets["supabase_service_key"])

    print(f"Pushing live CQGXL quotes to Supabase every {PUSH_INTERVAL_SECONDS}s. Ctrl+C to stop.")

    synced_for = None
    while True:
        try:
            today = args.today or datetime.date.today()
            wb = open_workbook()
            if synced_for != today:
                changed = sync_watchlists(wb, today)
                print(f"Watchlist for {today}: {changed} row(s) rolled")
                synced_for = today

            quotes = read_live_quotes(wb)
            pushed_by = read_pushed_by(wb)
            try:
                surface = read_vol_surface(wb)
            except Exception as e:
                # Prices still go out when the IV tables can't be read.
                print(f"IV tables not read this cycle: {type(e).__name__}: {e}")
                surface = []
            now = datetime.datetime.now(datetime.timezone.utc).isoformat()
            write_surface_snapshot(surface, pushed_by, now)
            filled = sum(1 for row in surface if row["ivs"])
            if not quotes:
                print(
                    f"No prices on {WORKBOOK_PATH} yet (cells show #N/A?) -- with more than one Excel "
                    "window open, open it in the one where CQGXL is connected."
                )
            if client is None:
                for q in quotes:
                    print(f"  {q['commodity']:<10} {q['contract']}  {q['price']}")
                for row in surface:
                    atm = row["ivs"].get("ATM")
                    print(f"  {row['option_month']:<10} {len(row['ivs']):>2} node(s)  ATM {atm * 100:.2f}%" if atm
                          else f"  {row['option_month']:<10} {len(row['ivs']):>2} node(s)")
                print(
                    f"Read {len(quotes)} quote(s) and {filled}/{len(surface)} IV month(s), pushed by "
                    f"{pushed_by or '(blank)'} (dry run, nothing pushed)"
                )
            else:
                n = push_once(client, quotes, pushed_by)
                m = push_surface(client, surface, pushed_by, now)
                held = len(quotes) - n
                print(
                    (f"Pushed {n} quote(s) as {pushed_by or '(no name)'}" if _source_column else f"Pushed {n} quote(s)")
                    + (f", {m} IV month(s)" if _surface_table else "")
                    + (f" -- {held} left to {'/'.join(PRIORITY_SOURCES)} (pushing live)" if held else "")
                )
        except Exception as e:
            # Keep the loop alive through transient COM/network errors --
            # one bad cycle shouldn't stop future ones from refreshing.
            print(f"Cycle failed, will retry next interval: {type(e).__name__}: {e}")

        if args.once:
            break
        time.sleep(PUSH_INTERVAL_SECONDS)


if __name__ == "__main__":
    main()
