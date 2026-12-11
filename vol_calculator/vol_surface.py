"""
Market implied vol from the IV-by-delta tables on the Live Quotes workbook.

The "Corn IV Feed" and "Soybean IV Feed" tables on the Quotes sheet hold
one row per option month ("C_2027_01" = corn January 2027 options) and one
column per delta node: 5P, 10P ... 45P, ATM, 45C ... 5C -- the vol (decimal)
at the strike whose option has that delta. They are linked to Brad's
Corn_Vol / Soybean_Vol workbooks (LSEG mid IVs), and are only meaningful
while the market is open.

Every node is put on one axis, the call delta: a 25-delta put sits where
the call delta is 0.75 (call delta - put delta = 1), ATM at 0.50, a
25-delta call at 0.25. A strike's IV is read off that axis at the strike's
own call delta (Black-76, undiscounted: N(d1)); because the delta itself
depends on the vol, the two are solved together. Nothing is filled in
that the table doesn't have: a strike is only read between two
neighbouring nodes that both have a value, never past the 5-delta ends,
and the ATM IV is only the ATM cell itself.
"""

import math
import re
from datetime import date

from scipy.optimize import brentq
from scipy.stats import norm

from .contracts import _CME_MONTH_TO_NUMBER, COMMODITIES
from .option_chain import futures_contract, option_expiry, underlying_future

# Table header -> call delta.
NODES = (
    [(f"{d}P", 1 - d / 100) for d in range(5, 50, 5)]
    + [("ATM", 0.5)]
    + [(f"{d}C", d / 100) for d in range(45, 0, -5)]
)
NODE_DELTA = dict(NODES)

# "C_2027_01" -> corn, January 2027. Wheat ("W_...") is read too if a
# wheat table is ever added.
_ROOTS = {"C": "Corn", "S": "Soybean", "W": "SRW Wheat"}
_MONTH_RE = re.compile(r"^\s*([CSW])_(\d{4})_(\d{1,2})\s*$")


def parse_option_month(label):
    """'C_2027_01' -> ("Corn", 1, 2027), or None."""

    m = _MONTH_RE.match(str(label or ""))
    if not m:
        return None
    root, year, month = m.groups()
    month = int(month)
    if not 1 <= month <= 12:
        return None
    return _ROOTS[root], month, int(year)


def _number(value):
    try:
        value = float(value)
    except (TypeError, ValueError):
        return None
    return value if math.isfinite(value) and value > 0 else None


def read_tables(grid):
    """
    Every IV-by-delta row on a sheet, from its values as a 2-D list:
    [{"option_month", "ivs": {node: iv}}]. A row is any row with an
    option-month label ("C_2027_01"); its nodes come from the nearest
    header row above it (the row holding "ATM"). Blank or non-number
    cells are left out, so an empty month comes back with no ivs.
    """

    rows, header = [], None
    for line in grid:
        cells = [str(v).strip() if isinstance(v, str) else v for v in (line or [])]
        if "ATM" in cells:
            header = {i: v for i, v in enumerate(cells) if v in NODE_DELTA}
            continue
        label_at = next((i for i, v in enumerate(cells) if parse_option_month(v)), None)
        if label_at is None or header is None:
            continue
        ivs = {}
        for i, node in header.items():
            if i > label_at and i < len(cells):
                iv = _number(cells[i])
                if iv is not None:
                    ivs[node] = iv
        rows.append({"option_month": cells[label_at], "ivs": ivs})
    return rows


def build_surfaces(rows, today=None):
    """
    The pushed rows (option_month, ivs, updated_at) by option month,
    nearest expiry first: [{"option_month", "commodity", "underlying",
    "label", "expiry", "days", "updated_at", "source", "ivs": {node: iv},
    "atm"}]. "atm" is the ATM cell, None when it is blank. Months already
    expired and months with no value at all are left out.
    """

    today = today or date.today()
    surfaces = []
    for row in rows:
        parsed = parse_option_month(row.get("option_month"))
        if not parsed:
            continue
        commodity, month, year = parsed
        ivs = {node: _number(v) for node, v in (row.get("ivs") or {}).items() if node in NODE_DELTA}
        ivs = {node: iv for node, iv in ivs.items() if iv is not None}
        expiry = option_expiry(month, year)
        if not ivs or expiry < today:
            continue
        surfaces.append({
            "option_month": row["option_month"],
            "commodity": commodity,
            "month": month,
            "underlying": futures_contract(underlying_future(commodity, month, year)),
            "label": f"{commodity} {date(year, month, 1):%b %Y}",
            "expiry": expiry,
            "days": max((expiry - today).days, 1),
            "updated_at": row.get("updated_at"),
            "source": row.get("source"),
            "ivs": ivs,
            "atm": ivs.get("ATM"),
        })
    return sorted(surfaces, key=lambda s: (list(COMMODITIES).index(s["commodity"]), s["expiry"]))


def call_delta(futures_price, strike, vol, days):
    """Black-76 call delta, undiscounted: N(d1)."""

    t = max(days, 1) / 365
    d1 = (math.log(futures_price / strike) + 0.5 * vol * vol * t) / (vol * math.sqrt(t))
    return norm.cdf(d1)


def strike_at_delta(futures_price, delta, vol, days):
    """The strike whose call delta is `delta` at this vol (inverse of call_delta)."""

    t = max(days, 1) / 365
    return futures_price * math.exp(0.5 * vol * vol * t - norm.ppf(delta) * vol * math.sqrt(t))


def iv_at_strike(surface, futures_price, strike):
    """
    The vol (decimal) at a strike, or None. Each pair of neighbouring
    nodes that both have a value covers the strikes between their own
    strikes; along it delta and vol move together in a straight line, and
    the point whose strike is this strike gives the vol. A strike outside
    every such pair (past the 5-delta ends, or next to a blank cell) gets
    None.
    """

    if not surface or not futures_price or not strike or futures_price <= 0 or strike <= 0:
        return None
    ivs, days = surface["ivs"], surface["days"]

    for node, iv in ivs.items():
        if abs(strike_at_delta(futures_price, NODE_DELTA[node], iv, days) - strike) < 1e-6:
            return iv

    for (n0, d0), (n1, d1) in zip(NODES, NODES[1:]):
        if n0 not in ivs or n1 not in ivs:
            continue
        v0, v1 = ivs[n0], ivs[n1]

        def gap(t):
            vol = v0 + t * (v1 - v0)
            return strike_at_delta(futures_price, d0 + t * (d1 - d0), vol, days) - strike

        g0, g1 = gap(0.0), gap(1.0)
        if g0 == 0:
            return v0
        if g1 == 0:
            return v1
        if g0 * g1 < 0:
            t = brentq(gap, 0.0, 1.0, xtol=1e-9)
            return v0 + t * (v1 - v0)
    return None


def surfaces_for(surfaces, contract):
    """The contract's option months with data, nearest expiry first."""

    return sorted((s for s in surfaces if s["underlying"] == contract), key=lambda s: s["expiry"])


def standard_surface(surfaces, contract):
    """
    The contract's standard option month -- the one with its own month
    letter (ZCH27 -> March options), never a serial -- or None when that
    month has expired or isn't in the table.
    """

    try:
        month = _CME_MONTH_TO_NUMBER[str(contract)[-3]]
    except (KeyError, IndexError):
        return None
    return next((s for s in surfaces_for(surfaces, contract) if s["month"] == month), None)


def atm_iv_for(surfaces, contract):
    """ATM IV (decimal): the ATM cell of the contract's standard option month, or None."""

    surface = standard_surface(surfaces, contract)
    return surface["atm"] if surface else None


def surface_for_leg(surfaces, contract, expiry_date=None, days=None):
    """The contract's option month whose expiry is closest to the leg's, or None."""

    candidates = surfaces_for(surfaces, contract)
    if not candidates:
        return None
    if expiry_date is not None:
        return min(candidates, key=lambda s: abs((s["expiry"] - expiry_date).days))
    if days is not None:
        return min(candidates, key=lambda s: abs(s["days"] - days))
    return candidates[0]
