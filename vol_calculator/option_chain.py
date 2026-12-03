"""
Market implied vol from LSEG Workspace option prices.

push_option_quotes.py sends bid/ask for the strikes near the money of the
nearest option expiries, each row carrying the price of its chain's own
futures contract from the same (delayed) LSEG snapshot. Here each strike's
implied vol is solved with the app's own American pricer (Barone-Adesi-
Whaley), against that snapshot futures price -- never the live CQG price,
which would mismatch delayed option quotes by a cent or more (~1 vol point
at the money). The resulting smile is then read at the LIVE futures price,
so the ATM IV follows the futures as it moves (sticky strike).

LSEG codes: option "/C450A27" = root C (corn; S soybeans, W SRW wheat),
strike 450 c/bu, month letter A-L calls Jan-Dec / M-X puts Jan-Dec, year
27; futures "/CH27"; option chain "0#/CF27+" = the January 2027 options.
"""

import math
import re
from datetime import date

from scipy.optimize import brentq

from .contracts import COMMODITIES, _CME_MONTH_TO_NUMBER, _option_expiry_for_named_month
from .pricing import AmericanOptionPricer

LSEG_ROOTS = {"C": "Corn", "S": "Soybean", "W": "SRW Wheat"}
ROOT_FOR_COMMODITY = {v: k for k, v in LSEG_ROOTS.items()}
STRIKE_STEP = {"Corn": 5, "SRW Wheat": 5, "Soybean": 10}

_OPTION_RE = re.compile(r"^/?([CSW])(\d+(?:\.\d+)?)([A-X])(\d\d)$")
_FUTURE_RE = re.compile(r"^/?([CSW])([FGHJKMNQUVXZ])(\d\d)$")
_CHAIN_RE = re.compile(r"^0#/?([CSW])([FGHJKMNQUVXZ])(\d\d)\+$")
_NUMBER_TO_MONTH_CODE = {n: c for c, n in _CME_MONTH_TO_NUMBER.items()}

# Quote filters: both sides quoted, spread at most this wide (cents, or a
# share of the mid for bigger premiums), and a premium worth at least two
# ticks -- tiny premiums give meaningless vols.
MAX_SPREAD_CENTS = 1.0
MAX_SPREAD_SHARE = 0.25
MIN_PREMIUM = 0.25
# Within this share of the futures price, the call and put vols are averaged
# (their futures-price errors cancel); further out only the OTM side is used.
ATM_BAND = 0.02
# A point more than this many vol points off its neighbours' median is noise.
OUTLIER_VOL_POINTS = 3.0


def parse_option_code(code):
    """'/C450A27' -> {"commodity", "strike", "kind", "month", "year"}, or None."""

    m = _OPTION_RE.match(str(code or "").strip())
    if not m:
        return None
    root, strike, letter, yy = m.groups()
    index = ord(letter) - ord("A")
    return {
        "commodity": LSEG_ROOTS[root],
        "strike": float(strike),
        "kind": "call" if index < 12 else "put",
        "month": index % 12 + 1,
        "year": 2000 + int(yy),
    }


def futures_contract(code):
    """LSEG futures '/CH27' -> the app's contract code 'ZCH27', or None."""

    m = _FUTURE_RE.match(str(code or "").strip())
    if not m:
        return None
    root, month, yy = m.groups()
    return f"{COMMODITIES[LSEG_ROOTS[root]]['symbol']}{month}{yy}"


def parse_chain(chain):
    """'0#/CF27+' -> {"commodity", "month", "year"} of the option month, or None."""

    m = _CHAIN_RE.match(str(chain or "").strip())
    if not m:
        return None
    root, month, yy = m.groups()
    return {"commodity": LSEG_ROOTS[root], "month": _CME_MONTH_TO_NUMBER[month], "year": 2000 + int(yy)}


def underlying_future(commodity, month, year):
    """
    The listed futures an option month is priced on: the same month when
    it is listed, else the next listed one (a serial option) -- e.g. corn
    January/February 2027 options -> March 2027 futures. LSEG code, '/CH27'.
    """

    listed = sorted(_CME_MONTH_TO_NUMBER[m] for m in COMMODITIES[commodity]["months"])
    later = [m for m in listed if m >= month]
    fut_month, fut_year = (later[0], year) if later else (listed[0], year + 1)
    return f"/{ROOT_FOR_COMMODITY[commodity]}{_NUMBER_TO_MONTH_CODE[fut_month]}{fut_year % 100:02d}"


def option_codes(commodity, month, year, futures_price, width=0.12):
    """
    LSEG call and put codes for the strikes on the commodity's grid within
    +/- width of the futures price (strikes LSEG doesn't list just come back
    empty from Workspace).
    """

    root = ROOT_FOR_COMMODITY[commodity]
    step = STRIKE_STEP[commodity]
    low = math.ceil(futures_price * (1 - width) / step) * step
    high = math.floor(futures_price * (1 + width) / step) * step
    call = chr(ord("A") + month - 1)
    put = chr(ord("M") + month - 1)
    codes = []
    for strike in range(int(low), int(high) + 1, step):
        codes += [f"/{root}{strike}{call}{year % 100:02d}", f"/{root}{strike}{put}{year % 100:02d}"]
    return codes


def option_expiry(month, year):
    return _option_expiry_for_named_month(year, month)


def quote_mid(bid, ask):
    """(bid + ask) / 2 for a usable two-sided quote, else None."""

    if bid is None or ask is None or bid <= 0 or ask < bid:
        return None
    mid = (bid + ask) / 2
    if mid < MIN_PREMIUM or ask - bid > max(MAX_SPREAD_CENTS, MAX_SPREAD_SHARE * mid):
        return None
    return mid


def implied_vol(price, futures_price, strike, days, rate, kind):
    """Vol (decimal) at which the app's American pricer returns price, or None."""

    if price is None or days <= 0:
        return None
    intrinsic = max(futures_price - strike, 0.0) if kind == "call" else max(strike - futures_price, 0.0)
    if price <= intrinsic + 1e-4:
        return None

    def gap(vol):
        return AmericanOptionPricer(futures_price, strike, rate, vol, days, kind).price() - price

    try:
        return brentq(gap, 0.005, 3.0, xtol=1e-5)
    except ValueError:  # price outside what any vol in range can produce
        return None


def implied_forward(quotes, futures_price, days, rate):
    """
    The futures price the option quotes themselves imply, from put-call
    parity at the strikes near the money: K + (call - put) * e^(rT), the
    median over strikes with both sides quoted. Corrects a futures quote
    taken a moment apart from the option quotes (calls rich and puts cheap,
    or the reverse, at every strike). None when no strike has both sides
    or the answer is implausibly far from futures_price.
    """

    by_strike = {}
    for q in quotes:
        by_strike.setdefault(q["strike"], {})[q["kind"]] = quote_mid(q.get("bid"), q.get("ask"))
    growth = math.exp(rate * days / 365)
    forwards = sorted(
        strike + (mids["call"] - mids["put"]) * growth
        for strike, mids in by_strike.items()
        if abs(strike - futures_price) <= ATM_BAND * futures_price and mids.get("call") and mids.get("put")
    )
    if not forwards:
        return None
    n = len(forwards)
    forward = forwards[n // 2] if n % 2 else (forwards[n // 2 - 1] + forwards[n // 2]) / 2
    return forward if abs(forward - futures_price) <= 0.01 * futures_price else None


def smile(quotes, futures_price, days, rate):
    """
    Implied vol by strike from [{"strike", "kind", "bid", "ask"}, ...]:
    OTM side only (puts below the futures price, calls above), call and put
    averaged within ATM_BAND, outliers dropped. Returns
    [{"strike", "iv", "side"}, ...] sorted by strike, iv in decimal.
    """

    by_strike = {}
    for q in quotes:
        by_strike.setdefault(q["strike"], {})[q["kind"]] = quote_mid(q.get("bid"), q.get("ask"))

    points = []
    for strike in sorted(by_strike):
        mids = by_strike[strike]
        ivs = {
            kind: implied_vol(mids.get(kind), futures_price, strike, days, rate, kind)
            for kind in ("call", "put")
        }
        if abs(strike - futures_price) <= ATM_BAND * futures_price and ivs["call"] and ivs["put"]:
            iv, side = (ivs["call"] + ivs["put"]) / 2, "call+put"
        else:
            side = "call" if strike >= futures_price else "put"
            iv = ivs[side]
            if iv is None and abs(strike - futures_price) <= ATM_BAND * futures_price:
                side = "put" if side == "call" else "call"
                iv = ivs[side]
        if iv is not None:
            points.append({"strike": strike, "iv": iv, "side": side})

    kept = []
    for i, p in enumerate(points):
        neighbours = sorted(q["iv"] for q in points[max(0, i - 2): i] + points[i + 1: i + 3])
        if neighbours:
            median = neighbours[len(neighbours) // 2] if len(neighbours) % 2 else (
                neighbours[len(neighbours) // 2 - 1] + neighbours[len(neighbours) // 2]) / 2
            if abs(p["iv"] - median) * 100 > OUTLIER_VOL_POINTS:
                continue
        kept.append(p)
    return kept


def iv_at(points, price):
    """The smile read at price, interpolated linearly between strikes; None outside it."""

    if not points:
        return None
    for left, right in zip(points, points[1:]):
        if left["strike"] <= price <= right["strike"]:
            w = (price - left["strike"]) / (right["strike"] - left["strike"])
            return left["iv"] + w * (right["iv"] - left["iv"])
    if len(points) == 1 and abs(points[0]["strike"] - price) < 1e-9:
        return points[0]["iv"]
    return None


def _number(value):
    try:
        value = float(value)
    except (TypeError, ValueError):
        return None
    return value if math.isfinite(value) else None


def build_smiles(rows, rate, today=None):
    """
    One smile per option chain from the pushed rows ({"code", "chain",
    "bid", "ask", "fut_code", "fut_bid", "fut_ask", "fut_last",
    "updated_at"}). Expired chains and chains without a futures price are
    skipped. Nearest expiry first.
    """

    today = today or date.today()
    chains = {}
    for row in rows:
        chains.setdefault(row.get("chain"), []).append(row)

    smiles = []
    for chain, chain_rows in chains.items():
        quotes, month = [], None
        for row in chain_rows:
            parsed = parse_option_code(row.get("code"))
            if not parsed:
                continue
            month = month or parsed
            quotes.append({
                "strike": parsed["strike"], "kind": parsed["kind"],
                "bid": _number(row.get("bid")), "ask": _number(row.get("ask")),
            })
        if not quotes:
            continue

        first = chain_rows[0]
        fut_bid, fut_ask = _number(first.get("fut_bid")), _number(first.get("fut_ask"))
        futures_price = (fut_bid + fut_ask) / 2 if fut_bid and fut_ask and fut_ask >= fut_bid > 0 \
            else _number(first.get("fut_last"))
        underlying = futures_contract(first.get("fut_code"))
        expiry = option_expiry(month["month"], month["year"])
        days = (expiry - today).days
        if not futures_price or not underlying or days <= 0:
            continue

        forward = implied_forward(quotes, futures_price, days, rate)
        smiles.append({
            "chain": chain,
            "commodity": month["commodity"],
            "underlying": underlying,
            "option_month": date(month["year"], month["month"], 1).strftime("%b %Y"),
            "expiry": expiry,
            "days": days,
            "futures_price": futures_price,
            "implied_forward": forward,
            "updated_at": max((r.get("updated_at") or "" for r in chain_rows), default=""),
            "points": smile(quotes, forward or futures_price, days, rate),
        })

    return sorted(smiles, key=lambda s: (s["commodity"], s["days"]))


def atm_iv_for(smiles, contract, price):
    """
    (iv, smile) for a futures contract: its nearest-expiry smile read at
    the given (live) futures price, or (None, None).
    """

    candidates = sorted((s for s in smiles if s["underlying"] == contract and s["points"]), key=lambda s: s["days"])
    if not candidates:
        return None, None
    return iv_at(candidates[0]["points"], price), candidates[0]
