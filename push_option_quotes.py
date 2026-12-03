"""
Reads LSEG Workspace option prices off "Option Feed Prototype.xlsx" (via
xlwings/COM) and pushes them to the Supabase OptionQuotes table, where the
app turns them into implied vols (see vol_calculator/option_chain.py).

The workbook has one sheet per commodity (Corn_Prices, Soy_Prices,
Wheat_Prices). Column B lists the commodity's option chains (an RDP.Data
formula on 0#C+, 0#S+, 0#W+); this script streams the nearest N_CHAINS of
them. Workspace caps how many instruments Excel can stream, so instead of
whole chains each block streams only the chain's futures plus the calls and
puts on the strike grid within +/-WIDTH of the futures price: the script
writes those codes into the block's code column (AN onwards) and points the
block's RDP.Data formula at them. It re-picks the strikes when the futures
moves more than RESELECT_MOVE from where they were centred, or the chain
list rolls to a new expiry.

Open the workbook yourself in an Excel where the LSEG tab is signed in --
this script only attaches to it (an Excel it starts isn't signed in).
Every cycle also writes _option_quotes_snapshot.json, which the app reads
locally when Supabase has no OptionQuotes table yet.

    py push_option_quotes.py                  # push every 30 s
    py push_option_quotes.py --dry-run --once # read once, snapshot only
"""

import argparse
import datetime
import json
import math
import time
import tomllib

import xlwings as xw

from vol_calculator.option_chain import (
    option_codes,
    parse_chain,
    parse_option_code,
    underlying_future,
)

WORKBOOK_NAME = "Option Feed Prototype.xlsx"
TABLE_NAME = "OptionQuotes"
SNAPSHOT_PATH = "_option_quotes_snapshot.json"
PUSH_INTERVAL_SECONDS = 30
SHEETS = {"Corn": "Corn_Prices", "Soybean": "Soy_Prices", "SRW Wheat": "Wheat_Prices"}
N_UNDERLYINGS = 3        # futures per commodity that get an ATM IV (nearest expiry on each)
MAX_BLOCKS = 4           # blocks laid out on each sheet; unused ones are switched off
WIDTH = 0.08
RESELECT_MOVE = 0.03
FIELDS = "CF_BID;CF_ASK;CF_LAST;CF_CLOSE"
BLOCK_WIDTH = 8          # code, bid, ask, last, close, mid, gap (+ formula column)
FIRST_BLOCK_COL = 4      # D: the RDP.Data formula; E..I its output; J the Excel mid
CODE_COL = 40            # AN: the codes each block streams (one column per block)
CLEAR_ROWS = 600
LIMIT_RETRY_SECONDS = 300
_limit_retry = {}        # (sheet, block) -> last time its formula was re-entered


def _number(value):
    try:
        value = float(value)
    except (TypeError, ValueError):
        return None
    return value if math.isfinite(value) else None


def find_workbook():
    for app in xw.apps:
        for book in app.books:
            if book.name.lower() == WORKBOOK_NAME.lower():
                return book
    return None


def _block_cols(i):
    c0 = FIRST_BLOCK_COL + i * BLOCK_WIDTH
    return c0, CODE_COL + i


def read_block(sheet, i):
    """[(code, bid, ask, last, close), ...] as Workspace shows them."""

    c0, _ = _block_cols(i)
    values = sheet.range((4, c0 + 1), (CLEAR_ROWS, c0 + 5)).value
    return [tuple(r) for r in values if isinstance(r[0], str) and r[0].strip()]


def read_codes(sheet, i):
    _, code_col = _block_cols(i)
    values = sheet.range((3, code_col), (CLEAR_ROWS, code_col)).value
    return [v.strip() for v in values if isinstance(v, str) and v.strip()]


def write_block(sheet, i, codes):
    """Point block i at codes: clear its old output, write the codes, rewrite the formula."""

    c0, code_col = _block_cols(i)
    sheet.range((3, c0 + 1), (CLEAR_ROWS, c0 + 5)).clear_contents()
    sheet.range((3, code_col), (CLEAR_ROWS, code_col)).clear_contents()
    sheet.range((2, code_col)).value = f"Codes {i + 1}"
    sheet.range((3, code_col), (2 + len(codes), code_col)).value = [[c] for c in codes]
    col = xw.utils.col_name(code_col)
    out = xw.utils.col_name(c0 + 1)
    sheet.range((3, c0)).formula = (
        f'=RDP.Data(${col}$3:${col}${2 + len(codes)},"{FIELDS}","CH=Fd RH=IN",{out}3)'
    )


def clear_block(sheet, i):
    """Switch block i off (no formula, no codes), freeing its Workspace subscriptions."""

    c0, code_col = _block_cols(i)
    if not sheet.range((3, c0)).formula and not sheet.range((3, code_col)).value:
        return False
    sheet.range((3, c0)).clear_contents()
    sheet.range((2, c0 + 1)).clear_contents()
    sheet.range((3, c0 + 1), (CLEAR_ROWS, c0 + 5)).clear_contents()
    sheet.range((2, code_col), (CLEAR_ROWS, code_col)).clear_contents()
    return True


def retry_if_limited(sheet, i, block):
    """
    Instruments refused with "Real-time subscription limit reached." stay
    refused until their formula is entered again -- do that every few
    minutes, in case room has freed up.
    """

    if not any(isinstance(v, str) and "limit" in v.lower() for r in block for v in r[1:]):
        return False
    key = (sheet.name, i)
    if time.time() - _limit_retry.get(key, 0) < LIMIT_RETRY_SECONDS:
        return True
    _limit_retry[key] = time.time()
    c0, _ = _block_cols(i)
    sheet.range((3, c0)).formula = sheet.range((3, c0)).formula
    return True


def nearest_chains(commodity, chains):
    """The nearest option chain on each of the first N_UNDERLYINGS futures, in order."""

    picked = {}
    for chain in chains:
        info = parse_chain(chain)
        fut = underlying_future(commodity, info["month"], info["year"])
        if fut not in picked:
            picked[fut] = chain
    return list(picked.values())[:N_UNDERLYINGS]


def futures_price(rows, fut_code):
    for code, bid, ask, last, _close in rows:
        if code.lstrip("/") == fut_code.lstrip("/"):
            bid, ask, last = _number(bid), _number(ask), _number(last)
            if bid and ask and ask >= bid > 0:
                return (bid + ask) / 2, (bid, ask, last)
            return last, (bid, ask, last)
    return None, (None, None, None)


def _centre(codes):
    strikes = [p["strike"] for p in map(parse_option_code, codes) if p]
    return (min(strikes) + max(strikes)) / 2 if strikes else None


def _stale_list(codes, expected):
    """The streamed list is for another option month, or another WIDTH (a few strikes of rounding is fine)."""

    return not expected or expected[0][-3:] != codes[-1][-3:] or abs(len(codes) - 1 - len(expected)) > 4


def sync_and_read(book, now, pushed_by, log):
    """Keep every block on the right codes; return the rows ready to push."""

    rows = []
    for commodity, sheet_name in SHEETS.items():
        try:
            sheet = book.sheets[sheet_name]
        except Exception:
            log(f"  {sheet_name}: sheet missing")
            continue
        chains = nearest_chains(commodity, [c for c in sheet.range("B3:B40").value if parse_chain(c)])
        if not chains:
            log(f"  {sheet_name}: no option chains yet (LSEG tab signed in?)")
            continue
        for i in range(len(chains), MAX_BLOCKS):
            if clear_block(sheet, i):
                log(f"  {sheet_name}: block {i + 1} switched off")

        for i, chain in enumerate(chains):
            chain_info = parse_chain(chain)
            fut_code = underlying_future(commodity, chain_info["month"], chain_info["year"])
            block = read_block(sheet, i)
            codes = read_codes(sheet, i)
            price, (fut_bid, fut_ask, fut_last) = futures_price(block, fut_code)

            centre = _centre(codes) if codes and codes[0] == fut_code else None
            if price is None:
                wanted = [fut_code]
            elif centre is None or abs(price - centre) / centre > RESELECT_MOVE \
                    or _stale_list(codes, option_codes(commodity, chain_info["month"], chain_info["year"], centre, WIDTH)):
                wanted = [fut_code] + option_codes(commodity, chain_info["month"], chain_info["year"], price, WIDTH)
            else:
                wanted = codes

            if wanted != codes or price is None:
                if wanted == codes:
                    log(f"  {chain}: waiting for the {fut_code} price")
                    continue
                write_block(sheet, i, wanted)
                c0, _ = _block_cols(i)
                sheet.range((2, c0 + 1)).value = f"Chain {chain} on {fut_code}"
                log(f"  {chain}: now streaming {fut_code} + {len(wanted) - 1} options"
                    + (f" around {price:.2f}" if price else " (waiting for the futures price)"))
                continue

            limited = retry_if_limited(sheet, i, block)
            n = 0
            for code, bid, ask, last, close in block:
                parsed = parse_option_code(code)
                if not parsed:
                    continue
                bid, ask, last, close = map(_number, (bid, ask, last, close))
                if bid is None and ask is None and last is None:
                    continue
                rows.append({
                    "code": code.strip(), "commodity": commodity, "chain": chain,
                    "strike": parsed["strike"], "kind": parsed["kind"],
                    "bid": bid, "ask": ask, "last": last, "close": close,
                    "fut_code": fut_code, "fut_bid": fut_bid, "fut_ask": fut_ask, "fut_last": fut_last,
                    "updated_at": now, "source": pushed_by,
                })
                n += 1
            log(f"  {chain}: {fut_code} {price:.2f}, {n} option quotes"
                + (" -- some refused: Workspace subscription limit" if limited else ""))
    return rows


def _load_secrets():
    with open(".streamlit/secrets.toml", "rb") as f:
        return tomllib.load(f)


def main():

    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--dry-run", action="store_true", help="read and write the local snapshot only")
    parser.add_argument("--once", action="store_true", help="run one cycle and exit")
    parser.add_argument("--by", help="your name, shown with the quotes")
    args = parser.parse_args()

    client = None
    if not args.dry_run:
        from supabase import create_client

        secrets = _load_secrets()
        client = create_client(secrets["supabase_url"], secrets["supabase_service_key"])

    print(f"Pushing LSEG option prices every {PUSH_INTERVAL_SECONDS}s. Ctrl+C to stop.")
    hinted = False
    while True:
        try:
            book = find_workbook()
            if book is None:
                print(f"{WORKBOOK_NAME} isn't open -- open it in the Excel where the LSEG tab is signed in.")
            else:
                now = datetime.datetime.now(datetime.timezone.utc).isoformat()
                rows = sync_and_read(book, now, args.by, print)
                with open(SNAPSHOT_PATH, "w", encoding="utf-8") as f:
                    json.dump({"updated_at": now, "rows": rows}, f)
                if client is not None and rows:
                    try:
                        client.table(TABLE_NAME).upsert(rows, on_conflict="code").execute()
                        print(f"Pushed {len(rows)} option quote(s)")
                        hinted = False
                    except Exception as e:
                        # Keep trying every cycle (a network blip must not stop the feed for good).
                        print(f"Push failed, will retry next interval: {type(e).__name__}: {e}")
                        if not hinted and ("OptionQuotes" in str(e) or "relation" in str(e)):
                            hinted = True
                            print("If the OptionQuotes table doesn't exist yet, run supabase_option_quotes.sql "
                                  "in the Supabase SQL Editor. The local snapshot keeps updating meanwhile.")
                else:
                    print(f"Read {len(rows)} option quote(s) (snapshot {SNAPSHOT_PATH})")
        except Exception as e:
            print(f"Cycle failed, will retry next interval: {type(e).__name__}: {e}")

        if args.once:
            break
        time.sleep(PUSH_INTERVAL_SECONDS)


if __name__ == "__main__":
    main()
