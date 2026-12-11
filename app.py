import copy
import importlib
import io
import logging
import math
import re
import tempfile
from datetime import date, datetime, timedelta, timezone
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st

from vol_calculator import (
    Market,
    Portfolio,
    Future,
    AmericanOption,
    Structure,
    GreekEngine,
    call_spread,
    put_spread,
    straddle,
    strangle,
    butterfly,
    collar,
    calendar_spread,
    spot_ladder,
    spot_ladder_by_underlying,
    vol_ladder,
    vol_ladder_by_underlying,
    decay_ladder,
    decay_ladder_by_underlying,
    commodity_spot_ladder,
    commodity_vol_ladder,
    commodity_decay_ladder,
    report_by_tenor,
    report_by_tenor_groups,
    position_analysis_groups,
    risk_instrument_key as _risk_instrument_key,
    breakevens_quadratic,
    breakevens_numerical,
    breakeven_curve,
    breakeven_roots,
    gamma_theta_breakeven,
    portfolio_for_contract,
    strike_map,
    spot_vol_surface,
    stress_report,
    payoff_curves,
    portfolio_to_csv,
    portfolio_from_csv,
    portfolio_csv_download_filename,
    fetch_latest_sofr,
    COMMODITIES,
    approx_option_expiry_days,
    import_bushel_positions,
    import_cqg_quotes,
    compute_model_price,
    daily_prop_as_of_date,
    option_expiry_candidates,
    first_notice_date,
    last_trading_date,
    is_expired_contract,
)
from vol_calculator import charts, vol_surface

if not hasattr(charts, "delta_smile_chart"):
    charts = importlib.reload(charts)
    if not hasattr(charts, "delta_smile_chart"):
        raise ImportError(f"{charts.__file__} does not define delta_smile_chart")

logger = logging.getLogger(__name__)

st.set_page_config(page_title="Vol Calculator", layout="wide")

st.markdown(
    """
    <style>
    div[data-testid="stNumberInput"] { max-width: 170px; }
    div[data-testid="stTextInput"] { max-width: 240px; }
    div[data-testid="stSelectbox"] { max-width: 240px; }

    .st-key-add_leg_btn button {
        background-color: #2e7d32; color: white; border-color: #1b5e20;
    }
    .st-key-add_leg_btn button:hover {
        background-color: #388e3c; border-color: #1b5e20; color: white;
    }
    .st-key-clear_btn button {
        background-color: #c62828; color: white; border-color: #8e0000;
    }
    .st-key-clear_btn button:hover {
        background-color: #d32f2f; border-color: #8e0000; color: white;
    }
    .st-key-file_btn_load button, .st-key-file_btn_download button, .st-key-file_btn_import button {
        background-color: #000000; color: white; border-color: #000000;
    }
    .st-key-file_btn_load button:hover, .st-key-file_btn_download button:hover, .st-key-file_btn_import button:hover {
        background-color: #262626; border-color: #000000; color: white;
    }
    .st-key-daily_prop_upload_box {
        background-color: #fff9c4; border-radius: 8px; padding: 0.5rem 0.75rem;
    }
    .st-key-cqg_quotes_box {
        background-color: #cfe8fc; border-radius: 8px; padding: 0.35rem 0.5rem;
        width: fit-content; max-width: 100%;
    }
    .st-key-current_positions_section {
        margin-left: auto;
        margin-right: auto;
    }
    .st-key-login_card [data-testid="stTextInput"] {
        max-width: 100%;
    }
    .st-key-login_card [data-testid="stTextInput"] input {
        background-color: #ffffff;
        border: 1px solid #8994a5;
    }
    .st-key-login_card [data-testid="stTextInput"] input:focus {
        border-color: #1f4e79;
        box-shadow: 0 0 0 1px #1f4e79;
    }
    .st-key-login_submit button {
        width: 100%;
        background-color: #1f4e79;
        color: #ffffff;
        border-color: #173a5a;
    }
    .st-key-login_submit button:hover {
        background-color: #173a5a;
        color: #ffffff;
        border-color: #102b43;
    }
    </style>
    """,
    unsafe_allow_html=True,
)


@st.cache_data(ttl=4 * 60 * 60)
def _cached_sofr():
    return fetch_latest_sofr()


_CQG_QUOTES_PATH = "CQG LINKS SHEET_.xlsx"
_SUPABASE_QUOTES_TABLE = "Quotes"


@st.cache_data(ttl=4)
def _fetch_supabase_quotes(url, anon_key):

    from supabase import create_client

    client = create_client(url, anon_key)
    resp = client.table(_SUPABASE_QUOTES_TABLE).select("*").execute()

    return [
        {
            "commodity": _commodity_from_contract(row["contract"]),
            "contract": row["contract"],
            "price": row["price"],
            "updated_at": row.get("updated_at"),
            "source": row.get("source"),
        }
        for row in resp.data
    ]


def _refresh_greek_quotes():
    _fetch_supabase_quotes.clear()


def _load_live_quotes(include_expired=False):
    """
    Prefers Supabase (fed by push_quotes_supabase.py reading live CQGXL
    cells off the open workbook) -- works both locally and on the
    deployed app, since it's a normal outbound read, not a local file.
    Falls back to the local CQGXL export file (local-only), then to
    empty if neither is available. Contracts past their last trading day
    are left out unless include_expired, which still prices a position
    held on one with its last quote.
    """

    supabase_url = st.secrets.get("supabase_url")
    supabase_anon_key = st.secrets.get("supabase_anon_key")

    quotes = []
    if supabase_url and supabase_anon_key:
        try:
            quotes = _fetch_supabase_quotes(supabase_url, supabase_anon_key)
        except Exception:
            quotes = []

    if not quotes:
        try:
            quotes = import_cqg_quotes(_CQG_QUOTES_PATH)
        except FileNotFoundError:
            quotes = []

    # A row whose contract isn't a contract code (e.g. a price pushed
    # into the contract column) has no last trading day: never a quote.
    quotes = [q for q in quotes if last_trading_date(str(q["contract"])) is not None]
    if include_expired:
        return quotes
    return [q for q in quotes if not is_expired_contract(q["contract"])]


_VOL_SURFACE_TABLE = "VolSurface"
_VOL_SURFACE_SNAPSHOT_PATH = "_vol_surface_snapshot.json"


@st.cache_data(ttl=30)
def _fetch_vol_surface(url, anon_key):

    from supabase import create_client

    resp = create_client(url, anon_key).table(_VOL_SURFACE_TABLE).select("*").execute()
    return resp.data


@st.cache_data(ttl=30)
def _read_vol_surface_snapshot():
    import json

    with open(_VOL_SURFACE_SNAPSHOT_PATH, encoding="utf-8") as f:
        return json.load(f).get("rows", [])


def _vol_surfaces():
    """
    Market IV by delta per option month (the IV tables on the Live Quotes
    workbook, pushed by push_quotes_supabase.py): the Supabase VolSurface
    table, else (locally) the pusher's snapshot file, else nothing.
    Nearest expiry first; see vol_calculator/vol_surface.py.
    """

    rows = []
    url, key = st.secrets.get("supabase_url"), st.secrets.get("supabase_anon_key")
    if url and key:
        try:
            rows = _fetch_vol_surface(url, key)
        except Exception:
            rows = []
    if not rows:
        try:
            rows = _read_vol_surface_snapshot()
        except (OSError, ValueError):
            rows = []
    try:
        return vol_surface.build_surfaces(rows, date.today())
    except Exception:
        logger.exception("Vol surface failed")
        return []


def _atm_iv(contract, surfaces=None):
    """Market ATM IV (decimal) of the contract's standard option month (ZCH27 -> March), or None."""

    return vol_surface.atm_iv_for(_vol_surfaces() if surfaces is None else surfaces, contract)


def _atm_gamma_theta_breakeven(contract, market, surfaces):
    """
    The market's gamma/theta breakeven (¢/day) for a contract: an
    at-the-money straddle on its standard option month, priced at the ATM IV
    with our own pricer, through the same sqrt(2|Theta|/|Gamma|) as the
    book's. None without an ATM IV.
    """

    surface = vol_surface.standard_surface(surfaces, contract)
    if surface is None or surface["atm"] is None:
        return None
    price = market.price_for(contract)
    straddle = Portfolio()
    for kind in ("call", "put"):
        straddle.add(AmericanOption(1, price, surface["days"], kind, surface["atm"], contract=contract))
    return gamma_theta_breakeven(straddle, market, contract)["move"]


def _market_vol_at_strikes(legs, price, surfaces):
    """
    Market IV at each leg's own strike (its option month on the delta
    table, read at the current futures price), weighted by |quantity| like
    Current Vol, avg. None when any leg's strike has no market vol (no
    month, past the 5-delta ends or next to a blank cell): an average of
    only some legs would not be the book's.
    """

    total = weight = 0.0
    for leg in legs:
        surface = vol_surface.surface_for_leg(surfaces, leg.contract, leg.expiry_date, leg.expiry_days)
        iv = vol_surface.iv_at_strike(surface, price, leg.strike)
        if iv is None:
            return None
        total += abs(leg.quantity) * iv
        weight += abs(leg.quantity)
    return total / weight if weight else None


def _require_password():

    if st.session_state.get("authenticated"):
        return

    configured_password = st.secrets.get("app_password")

    if not configured_password:
        st.warning(
            "No app password is configured -- running unlocked. Set "
            "`app_password` in Streamlit secrets (Settings > Secrets in "
            "Streamlit Cloud, or .streamlit/secrets.toml locally) to require "
            "a login."
        )
        st.session_state.authenticated = True
        return

    _, login_column, _ = st.columns([1, 1.25, 1])
    with login_column:
        with st.container(key="login_card", border=True):
            with st.form("login_form"):
                st.title("Vol Calculator")
                password = st.text_input("Password", type="password", key="login_password")

                with st.container(key="login_submit"):
                    submitted = st.form_submit_button("Enter")
                if submitted:
                    if password == configured_password:
                        st.session_state.authenticated = True
                        st.rerun()
                    else:
                        st.error("Incorrect password.")

    if not st.session_state.get("authenticated"):
        st.stop()


_require_password()


LEG_BUILDERS = {
    "Future": {
        "defaults": {"quantity": -1.0},
        "build": lambda **kw: Future(**kw),
    },
    "American Option": {
        "defaults": {
            "quantity": 1.0, "strike": 530.0, "expiry_days": 64,
            "option_type": "call", "volatility": 0.20,
        },
        "build": lambda **kw: AmericanOption(**kw),
    },
    "Call Spread": {
        "defaults": {
            "quantity": 1.0, "k_long": 520.0, "k_short": 560.0,
            "expiry_days": 64, "vol_long": 0.22, "vol_short": 0.20,
        },
        "build": lambda **kw: call_spread(**kw),
        "leg_lines": [
            ("Long", {"strike": "k_long", "vol": "vol_long"}),
            ("Short", {"strike": "k_short", "vol": "vol_short"}),
        ],
    },
    "Put Spread": {
        "defaults": {
            "quantity": 1.0, "k_long": 540.0, "k_short": 500.0,
            "expiry_days": 64, "vol_long": 0.23, "vol_short": 0.25,
        },
        "build": lambda **kw: put_spread(**kw),
        "leg_lines": [
            ("Long", {"strike": "k_long", "vol": "vol_long"}),
            ("Short", {"strike": "k_short", "vol": "vol_short"}),
        ],
    },
    "Straddle": {
        "defaults": {
            "quantity": 1.0, "strike": 528.75, "expiry_days": 64,
            "vol_call": 0.21, "vol_put": 0.215,
        },
        "build": lambda **kw: straddle(**kw),
        "leg_lines": [
            ("Call", {"vol": "vol_call"}),
            ("Put", {"vol": "vol_put"}),
        ],
    },
    "Strangle": {
        "defaults": {
            "quantity": 1.0, "k_put": 500.0, "k_call": 560.0,
            "expiry_days": 64, "vol_put": 0.24, "vol_call": 0.20,
        },
        "build": lambda **kw: strangle(**kw),
        "leg_lines": [
            ("Put", {"strike": "k_put", "vol": "vol_put"}),
            ("Call", {"strike": "k_call", "vol": "vol_call"}),
        ],
    },
    "Butterfly": {
        "defaults": {
            "quantity": 1.0, "k1": 500.0, "k2": 530.0, "k3": 560.0,
            "expiry_days": 64, "option_type": "call",
            "vol1": 0.24, "vol2": 0.21, "vol3": 0.19,
        },
        "build": lambda **kw: butterfly(**kw),
        "leg_lines": [
            ("Lower", {"strike": "k1", "vol": "vol1"}),
            ("Middle", {"strike": "k2", "vol": "vol2"}),
            ("Upper", {"strike": "k3", "vol": "vol3"}),
        ],
    },
    "Collar": {
        "defaults": {
            "put_qty": 1.0, "call_qty": -1.0, "k_put": 500.0, "k_call": 560.0,
            "expiry_days": 64, "vol_put": 0.24, "vol_call": 0.19,
        },
        "build": lambda **kw: collar(**kw),
        "leg_lines": [
            ("Put", {"quantity": "put_qty", "strike": "k_put", "vol": "vol_put"}),
            ("Call", {"quantity": "call_qty", "strike": "k_call", "vol": "vol_call"}),
        ],
    },
    "Calendar Spread": {
        "defaults": {
            "quantity": 1.0, "strike": 530.0, "far_strike": None, "near_expiry_days": 30,
            "far_expiry_days": 90, "option_type": "call",
            "vol_near": 0.20, "vol_far": 0.22,
        },
        "build": lambda **kw: calendar_spread(**kw, buy_near=True),
        "leg_lines": [
            ("Near", {"strike": "strike", "expiry": "near_expiry_days", "vol": "vol_near"}),
            ("Far", {"strike": "far_strike", "expiry": "far_expiry_days", "vol": "vol_far"}),
        ],
    },
}


def _render_field(container, name, default):
    label = "Quantity" if name == "quantity" else name

    if name == "option_type":
        options = ["call", "put"]
        return container.selectbox(name, options, index=options.index(default))

    if "days" in name:
        return int(container.number_input(name, value=int(default), step=1))

    if "vol" in name:
        pct = container.number_input(
            f"{name} (%)", value=float(default) * 100, step=0.1, format="%.2f"
        )
        return pct / 100

    return container.number_input(label, value=float(default), step=1.0)


def _render_structure_fields(leg_type, spec, shared_defaults, underlyings, line_expiry_defaults):
    """
    The Add Leg box for a structure: fields shared by every leg on one line,
    then one line per leg with its own Entry Price. underlyings is either
    {None: (contract, price)} for one shared underlying or {leg label:
    (contract, price)} per leg. Returns the builder's kwargs and each leg's
    entered price, in the structure's own leg order.
    """

    kwargs = {}
    defaults = spec["defaults"]
    line_fields = {field for _, fields in spec["leg_lines"] for field in fields.values()}
    shared_fields = [field for field in defaults if field not in line_fields]

    def _underlying_input(col, contract, price, label_visibility="visible"):
        # Read-only: always the contract's live price. The price is in the
        # key so the field follows live quote updates.
        col.number_input(
            "Underlying", value=float(price), disabled=True, label_visibility=label_visibility,
            key=f"underlying_display_{leg_type}_{contract}_{price}",
        )

    shared_underlying = underlyings.get(None)
    shared_cols = st.columns(len(shared_fields) + (1 if shared_underlying else 0))
    col_iter = iter(shared_cols)

    if shared_underlying:
        _underlying_input(next(col_iter), *shared_underlying)

    for field in shared_fields:
        col = next(col_iter)
        default = shared_defaults.get(field, defaults[field])
        key = f"leg_{leg_type}_{field}"
        if field == "option_type":
            options = ["call", "put"]
            kwargs[field] = col.selectbox("Call/Put", options, index=options.index(default), key=key)
        elif field == "expiry_days":
            # The default is in the key so picking another suggested expiry updates it.
            kwargs[field] = int(col.number_input("Expiry (d)", value=int(default), step=1, key=f"{key}_{default}"))
        else:
            kwargs[field] = col.number_input(field.capitalize(), value=float(default), step=1.0, key=key)

    per_leg_underlying = any(label in underlyings for label, _ in spec["leg_lines"])
    leg_entries = []

    for line_index, (leg_label, fields) in enumerate(spec["leg_lines"]):
        # Column titles show on the first line only, so the lines read like a table.
        label_visibility = "visible" if line_index == 0 else "collapsed"
        n_fields = len(fields) + 1 + (1 if per_leg_underlying else 0)
        cols = iter(st.columns([0.6] + [1] * n_fields, vertical_alignment="bottom"))

        next(cols).markdown(f"**{leg_label}**")

        if leg_label in underlyings:
            _underlying_input(next(cols), *underlyings[leg_label], label_visibility=label_visibility)

        for kind, field in fields.items():
            col = next(cols)
            default = defaults[field]
            key = f"leg_{leg_type}_{field}"
            if kind == "quantity":
                kwargs[field] = col.number_input(
                    "Quantity", value=float(default), step=1.0, key=key, label_visibility=label_visibility,
                )
            elif kind == "strike" and default is None:
                # Optional: left blank, this leg uses the first leg's strike.
                kwargs[field] = col.number_input(
                    "Strike", value=None, step=1.0, placeholder="= near", key=key, label_visibility=label_visibility,
                )
            elif kind == "strike":
                kwargs[field] = col.number_input(
                    "Strike", value=float(default), step=1.0, key=key, label_visibility=label_visibility,
                )
            elif kind == "expiry":
                expiry = line_expiry_defaults.get(field, default)
                kwargs[field] = int(col.number_input(
                    "Expiry (d)", value=int(expiry), step=1, key=f"{key}_{expiry}", label_visibility=label_visibility,
                ))
            else:
                kwargs[field] = col.number_input(
                    "Vol (%)", value=float(default) * 100, step=0.1, format="%.2f",
                    key=key, label_visibility=label_visibility,
                ) / 100

        # Blank is filled with the leg's own TheoV when it's added, using
        # the strike and vol actually submitted.
        leg_entries.append(next(cols).number_input(
            "Entry Price", value=None, step=0.25, placeholder="TheoV",
            key=f"leg_{leg_type}_{leg_label}_entry", label_visibility=label_visibility,
        ))

    return kwargs, leg_entries


def _leg_label(pos):

    if isinstance(pos, Structure):
        return pos.name or "Structure"

    return repr(pos)


def _structure_kind(name):

    if not name:
        return "Structure"

    kind = name.split("(")[0]
    return re.sub(r"(?<!^)(?=[A-Z])", " ", kind)


def _leg_row(
    leg, position_index, structure, contract, stored_price, market,
    future_entry_price=None, leg_index=0,
):
    """
    stored_price is whatever meta["settlement_price"] holds -- for a
    Future that is its Underlying Price; for an Option it's the Entry
    Price. Futures track their Entry Price separately.
    """

    if isinstance(leg, Future):
        try:
            underlying_price = market.price_for(contract)
        except (KeyError, ValueError):
            underlying_price = stored_price

        entry_price = future_entry_price if future_entry_price is not None else stored_price
        # Days to the CBOT last trading day; display only, a future's value doesn't depend on time.
        last_trade = last_trading_date(contract)
        days_left = (last_trade - date.today()).days if last_trade else None

        return {
            "#": position_index, "_Leg": leg_index, "Contract": contract,
            "Entry Price": entry_price,
            "Structure": structure, "Type": "Future",
            "Quantity": leg.quantity, "Strike": None, "Expiry (d)": days_left,
            "First Notice": first_notice_date(contract),
            "Entry Vol (%)": None, "Current Vol (%)": None,
            "Reference Price": None,
            "Underlying Price": underlying_price, "TheoV": underlying_price,
            "Expired": days_left is not None and days_left < 0,
        }

    # Underlying Price/TheoV are always recomputed live from the
    # current market, never copied from Entry Price -- that's the whole
    # point of distinguishing them.
    try:
        underlying_price = market.price_for(contract)
    except (KeyError, ValueError):
        underlying_price = None

    mark_to_market = compute_model_price(leg, {"contract": contract}, market)

    # No recorded Entry Price (e.g. a Daily Prop row with a blank
    # settlement, or a manual leg added before this existed) -- Mark to
    # Market is the best available stand-in, not a blank cell.
    entry_price = leg.entry_price if leg.entry_price is not None else stored_price
    if entry_price is None:
        entry_price = mark_to_market

    days_left = _days_to_expiry(leg)

    return {
        "#": position_index, "_Leg": leg_index, "Contract": contract, "Entry Price": entry_price,
        "Structure": structure,
        "Type": "Call" if leg.option_type == "call" else "Put",
        "Quantity": leg.quantity, "Strike": leg.strike,
        "Expiry (d)": days_left, "First Notice": None,
        "Entry Vol (%)": leg.entry_volatility * 100,
        "Current Vol (%)": leg.volatility * 100,
        "Reference Price": leg.reference_price,
        "Underlying Price": underlying_price, "TheoV": mark_to_market,
        "Expired": days_left < 0,
    }


def _positions_table_for_commodity(portfolio, meta, commodity, market):
    """Routes settlement and entry prices to their corresponding position columns."""

    rows = []

    for i, pos in enumerate(portfolio.positions):

        if meta[i].get("commodity") != commodity:
            continue

        contract = meta[i].get("contract") or "-"
        stored_price = meta[i].get("settlement_price")
        future_entry_price = meta[i].get("entry_price")

        if isinstance(pos, Structure):
            structure = _structure_kind(pos.name)
            rows.extend(
                _leg_row(leg, i, structure, leg.contract or contract, stored_price, market, leg_index=leg_index)
                for leg_index, leg in enumerate(pos.legs)
            )
        else:
            rows.append(_leg_row(
                pos, i, "-", contract, stored_price, market,
                future_entry_price=future_entry_price,
            ))

    return pd.DataFrame(rows)


def _position_contract(pos):
    """A position's contract; a structure spanning two contracts (e.g. a Dec/Mar calendar) reports its first leg's."""

    if pos.contract:
        return pos.contract
    if isinstance(pos, Structure) and pos.legs:
        return pos.legs[0].contract
    return None


def _position_leg(position, leg_index):
    return position.legs[leg_index] if isinstance(position, Structure) else position


def _weighted_average(rows, column):
    weighted_values = [
        (float(row[column]), abs(float(row["Quantity"])))
        for row in rows
        if pd.notna(row[column]) and pd.notna(row["Quantity"])
        and float(row["Quantity"]) != 0
    ]
    total_weight = sum(weight for _, weight in weighted_values)
    if not total_weight:
        return None
    return sum(value * weight for value, weight in weighted_values) / total_weight


def _set_risk_instrument_volatility(portfolio, position_meta, risk_key, volatility):
    changed = False
    for position_index, position in enumerate(portfolio.positions):
        candidate_legs = (
            enumerate(position.legs)
            if isinstance(position, Structure)
            else [(0, position)]
        )
        for _, candidate_leg in candidate_legs:
            contract = (
                candidate_leg.contract
                or position_meta[position_index].get("contract")
            )
            if (
                isinstance(candidate_leg, AmericanOption)
                and _risk_instrument_key(candidate_leg, contract) == risk_key
                and candidate_leg.volatility != volatility
            ):
                candidate_leg.volatility = volatility
                changed = True
    return changed


def _meta_for_loaded(portfolio, saved_meta):

    return [
        {
            "commodity": _commodity_from_contract(_position_contract(pos)),
            "contract": _position_contract(pos),
            "vol_pct": None,
            **saved_meta[i],
        }
        for i, pos in enumerate(portfolio.positions)
    ]


def _commodities_present(meta):

    seen = []
    for m in meta:
        c = m.get("commodity", "Unknown")
        if c not in seen:
            seen.append(c)
    return seen


def _default_portfolio():
    return Portfolio()


_AUTOSAVE_PATH = "_autosave_portfolio.csv"


def _option_legs(portfolio):

    for pos in portfolio.positions:
        for leg in (pos.legs if isinstance(pos, Structure) else [pos]):
            if isinstance(leg, AmericanOption):
                yield leg


def _days_to_expiry(leg):
    return (leg.expiry_date - date.today()).days if leg.expiry_date else leg.expiry_days


def _sync_expiries(portfolio):
    """
    Option expiries are kept as calendar dates, so Expiry (d) counts down
    by itself day to day. A leg without a date yet (added just now, or
    saved before dates existed) gets today + its days. Pricing keeps the
    engine's 1-day floor, so an expired leg is still priced until removed.
    Returns True when anything changed.
    """

    changed = False
    for leg in _option_legs(portfolio):
        if leg.expiry_date is None:
            leg.expiry_date = date.today() + timedelta(days=int(leg.expiry_days))
            changed = True
        days = max(_days_to_expiry(leg), 1)
        if days != leg.expiry_days:
            leg.expiry_days = days
            changed = True
    return changed


_SAVED_PORTFOLIOS_TABLE = "saved_portfolios"
_AUTOSAVE_NAME = "__autosave__"


def _current_user():
    return (st.session_state.get("app_user") or "").strip()


def _book_source():
    """
    Where the book on screen came from: {"name", "owner", "edited"} -- the
    saved portfolio or file last loaded (or saved), its owner or file kind,
    and whether positions changed since. name is None for a new or
    unnamed book. Mirrored in the URL (?book=...) so a refresh keeps it.
    """

    if "book_source" not in st.session_state:
        st.session_state.book_source = {
            "name": st.query_params.get("book") or None,
            "owner": st.query_params.get("book_by") or None,
            "edited": st.query_params.get("book_edited") == "1",
        }
    return st.session_state.book_source


def _set_book_source(name=None, owner=None, edited=False):

    st.session_state.book_source = {"name": name, "owner": owner, "edited": edited}
    for key, value in (("book", name), ("book_by", owner), ("book_edited", "1" if edited else None)):
        if value:
            st.query_params[key] = value
        elif key in st.query_params:
            del st.query_params[key]


def _mark_book_edited():
    source = _book_source()
    if source["name"] and not source["edited"]:
        _set_book_source(source["name"], source["owner"], edited=True)


def _render_book_label():
    """The "Portfolio: <name> (<owner>)" line above Current Positions."""

    source = _book_source()
    clean = lambda text: re.sub(r"[\\`*_\[\]<>#:$]", "", str(text))
    if source["name"]:
        owner = f" ({clean(source['owner'])})" if source["owner"] else ""
        edited = " :orange-badge[edited since loaded]" if source["edited"] else ""
        st.markdown(f"**Portfolio:** :blue-badge[{clean(source['name'])}{owner}]{edited}")
    elif st.session_state.portfolio.positions:
        st.markdown("**Portfolio:** :gray-badge[Unnamed (not saved under a name)]")
    else:
        st.markdown("**Portfolio:** :gray-badge[New (unsaved)]")


@st.cache_resource
def _supabase_client(url, anon_key):

    from supabase import create_client

    return create_client(url, anon_key)


def _store_table():

    client = _supabase_client(st.secrets["supabase_url"], st.secrets["supabase_anon_key"])
    return client.table(_SAVED_PORTFOLIOS_TABLE)


def _store_available():
    """
    Online saving needs the Supabase secrets and the saved_portfolios table
    (supabase_saved_portfolios.sql). After a failure this session falls
    back to the local file instead of retrying on every change.
    """

    return bool(
        st.secrets.get("supabase_url") and st.secrets.get("supabase_anon_key")
        and not st.session_state.get("store_down")
    )


def _portfolio_csv_text(portfolio, meta):

    buffer = io.StringIO()
    portfolio_to_csv(portfolio, buffer, position_meta=meta)
    return buffer.getvalue()


def _store_save(user, name, portfolio, meta):
    """Upserts one saved portfolio. Returns False (and stops trying this session) on failure."""

    try:
        _store_table().upsert(
            {
                "user_name": user, "name": name,
                "csv": _portfolio_csv_text(portfolio, meta),
                "updated_at": datetime.now(timezone.utc).isoformat(),
            },
            on_conflict="user_name,name",
        ).execute()
        return True
    except Exception:
        logger.exception("PORTFOLIO_STORE_SAVE_FAILED")
        st.session_state.store_down = True
        return False


def _store_load(user, name):
    """(portfolio, meta) for a saved portfolio, or None if there's no such save. Raises on connection errors."""

    rows = _store_table().select("csv").eq("user_name", user).eq("name", name).limit(1).execute().data
    if not rows:
        return None
    portfolio, saved_meta = portfolio_from_csv(io.StringIO(rows[0]["csv"]), return_meta=True)
    return portfolio, _meta_for_loaded(portfolio, saved_meta)


def _store_list(user=None):
    """Named saves (not autosaves), newest first; one user's, or everyone's when user is None."""

    query = _store_table().select("user_name,name,updated_at").neq("name", _AUTOSAVE_NAME)
    if user:
        query = query.eq("user_name", user)
    return query.order("updated_at", desc=True).execute().data


def _store_delete(user, name):
    _store_table().delete().eq("user_name", user).eq("name", name).execute()


def _switch_user():
    """User changed at the top: remember it in the URL and switch to that user's own book."""

    user = _current_user()
    if user:
        st.query_params["user"] = user
    elif "user" in st.query_params:
        del st.query_params["user"]

    if _store_available():
        st.session_state.portfolio, st.session_state.position_meta = _load_autosaved_portfolio()
        st.session_state.position_remove_selection.clear()
        st.session_state.setdefault("position_expanded_groups", set()).clear()
        _set_book_source()  # that user's autosave: which saved book it was isn't recorded


_TEAM_USERS = ["Anthony", "Brad", "Marc"]
_OTHER_USER = "Other..."


def _on_user_choice():
    """User picked from the list: switch straight away (Other waits for a typed name)."""

    choice = st.session_state.app_user_choice
    name = st.session_state.get("app_user_other", "").strip() if choice == _OTHER_USER else choice
    if choice == _OTHER_USER and not name:
        return
    st.session_state.app_user = name
    _switch_user()


def _on_user_other():
    st.session_state.app_user = st.session_state.app_user_other.strip()
    _switch_user()


def _store_exists(user, name):
    rows = _store_table().select("name").eq("user_name", user).eq("name", name).limit(1).execute().data
    return bool(rows)


def _autosave_portfolio():
    """
    Saves the current portfolio so an accidental browser refresh (which
    resets st.session_state) doesn't lose it -- online under the user's
    name when a user is set and Supabase is reachable, so each user keeps
    their own book; otherwise to the local file. Overwritten on every change.
    """
    _sync_expiries(st.session_state.portfolio)
    user = _current_user()
    if user and _store_available() and _store_save(
        user, _AUTOSAVE_NAME, st.session_state.portfolio, st.session_state.position_meta,
    ):
        logger.warning(
            "PORTFOLIO_AUTOSAVE_SUCCEEDED user=%s position_count=%d",
            user,
            len(st.session_state.portfolio.positions),
        )
        return
    try:
        portfolio_to_csv(
            st.session_state.portfolio, _AUTOSAVE_PATH,
            position_meta=st.session_state.position_meta,
        )
        logger.warning(
            "PORTFOLIO_AUTOSAVE_SUCCEEDED position_count=%d",
            len(st.session_state.portfolio.positions),
        )
    except Exception:
        logger.exception("PORTFOLIO_AUTOSAVE_FAILED")


def _handle_position_editor_change(editor_key, editor_row_map):
    """Apply data-editor changes against the position rows used to render it."""

    editor_state = st.session_state.get(editor_key, {})
    edited_rows = editor_state.get("edited_rows", {})
    safe_edits = {
        row_index: {
            field: values[field]
            for field in (
                "Quantity", "Entry Price", "Reference Price", "Current Vol (%)",
                "Underlying Price", "Remove",
            )
            if field in values
        }
        for row_index, values in edited_rows.items()
    }
    logger.warning("POSITION_EDITOR_EVENT key=%s edits=%r", editor_key, safe_edits)

    selected_positions = st.session_state.setdefault("position_remove_selection", set())
    changed_positions = False
    changed_market = False
    for edited_row_index, values in edited_rows.items():
        try:
            row_index = int(edited_row_index)
        except (TypeError, ValueError):
            logger.warning(
                "POSITION_EDITOR_INVALID_ROW key=%s row_index=%r",
                editor_key,
                edited_row_index,
            )
            continue
        if row_index < 0 or row_index >= len(editor_row_map):
            logger.warning(
                "POSITION_EDITOR_ROW_OUT_OF_RANGE key=%s row_index=%d row_count=%d",
                editor_key,
                row_index,
                len(editor_row_map),
            )
            continue

        position_index, leg_index, contract = editor_row_map[row_index]
        if "Remove" in values:
            if values["Remove"]:
                selected_positions.add(position_index)
            else:
                selected_positions.discard(position_index)

        position = st.session_state.portfolio.positions[position_index]
        leg = _position_leg(position, leg_index)
        if "Quantity" in values:
            try:
                quantity = float(values["Quantity"])
            except (TypeError, ValueError):
                quantity = None
            if quantity is None or not math.isfinite(quantity):
                logger.warning(
                    "POSITION_QUANTITY_INVALID position_index=%d leg_index=%d value=%r",
                    position_index,
                    leg_index,
                    values["Quantity"],
                )
            elif quantity != leg.quantity:
                logger.warning(
                    "POSITION_QUANTITY_COMPARE editor_key=%s row_index=%d "
                    "position_index=%d leg_index=%d returned=%s current=%s",
                    editor_key,
                    row_index,
                    position_index,
                    leg_index,
                    quantity,
                    leg.quantity,
                )
                previous_quantity = leg.quantity
                logger.warning(
                    "POSITION_QUANTITY_UPDATE position_index=%d leg_index=%d "
                    "previous=%s returned=%s",
                    position_index,
                    leg_index,
                    previous_quantity,
                    quantity,
                )
                leg.quantity = int(quantity) if quantity.is_integer() else quantity
                logger.warning(
                    "POSITION_QUANTITY_ASSIGNED position_index=%d leg_index=%d "
                    "previous=%s quantity=%s",
                    position_index,
                    leg_index,
                    previous_quantity,
                    leg.quantity,
                )
                changed_positions = True

        if "Entry Price" in values:
            try:
                entry_price = float(values["Entry Price"])
            except (TypeError, ValueError):
                entry_price = None
            if entry_price is None or not math.isfinite(entry_price):
                logger.warning(
                    "POSITION_ENTRY_PRICE_INVALID position_index=%d leg_index=%d value=%r",
                    position_index,
                    leg_index,
                    values["Entry Price"],
                )
            else:
                meta = st.session_state.position_meta[position_index]
                if isinstance(leg, Future):
                    if meta.get("entry_price") != entry_price:
                        meta["entry_price"] = entry_price
                        changed_positions = True
                elif isinstance(leg, AmericanOption):
                    if leg.entry_price != entry_price:
                        leg.entry_price = entry_price
                        changed_positions = True
                    if not isinstance(position, Structure) and meta.get("settlement_price") != entry_price:
                        meta["settlement_price"] = entry_price
                        changed_positions = True

        if "Reference Price" in values:
            if not isinstance(leg, AmericanOption):
                if values["Reference Price"] is not None:
                    logger.warning(
                        "POSITION_REFERENCE_PRICE_IGNORED position_index=%d leg_index=%d value=%r",
                        position_index,
                        leg_index,
                        values["Reference Price"],
                    )
            else:
                raw_reference_price = values["Reference Price"]
                valid_reference_price = True
                if raw_reference_price in (None, ""):
                    reference_price = None
                else:
                    try:
                        reference_price = float(raw_reference_price)
                    except (TypeError, ValueError):
                        reference_price = None
                        valid_reference_price = False
                    if reference_price is not None and not math.isfinite(reference_price):
                        valid_reference_price = False

                if not valid_reference_price:
                    logger.warning(
                        "POSITION_REFERENCE_PRICE_INVALID position_index=%d leg_index=%d value=%r",
                        position_index,
                        leg_index,
                        raw_reference_price,
                    )
                elif leg.reference_price != reference_price:
                    leg.reference_price = reference_price
                    changed_positions = True

        if "Current Vol (%)" in values:
            if not isinstance(leg, AmericanOption):
                logger.warning(
                    "POSITION_CURRENT_VOL_IGNORED position_index=%d leg_index=%d value=%r",
                    position_index,
                    leg_index,
                    values["Current Vol (%)"],
                )
            else:
                try:
                    current_vol = float(values["Current Vol (%)"])
                except (TypeError, ValueError):
                    current_vol = None
                if current_vol is None or not math.isfinite(current_vol) or current_vol <= 0:
                    logger.warning(
                        "POSITION_CURRENT_VOL_INVALID position_index=%d leg_index=%d value=%r",
                        position_index,
                        leg_index,
                        values["Current Vol (%)"],
                    )
                else:
                    risk_key = _risk_instrument_key(leg, contract)
                    changed_positions |= _set_risk_instrument_volatility(
                        st.session_state.portfolio,
                        st.session_state.position_meta,
                        risk_key,
                        current_vol / 100,
                    )

        if "Underlying Price" in values:
            try:
                underlying_price = float(values["Underlying Price"])
            except (TypeError, ValueError):
                underlying_price = None
            if (
                underlying_price is None
                or not math.isfinite(underlying_price)
                or not contract
                or contract == "-"
            ):
                logger.warning(
                    "POSITION_UNDERLYING_PRICE_INVALID contract=%s value=%r",
                    contract,
                    values["Underlying Price"],
                )
            elif st.session_state.market.futures_prices.get(contract) != underlying_price:
                st.session_state.market.futures_prices[contract] = underlying_price
                live_quote_price = st.session_state.get("live_quote_prices", {}).get(contract)
                if live_quote_price is not None:
                    st.session_state.setdefault("position_price_overrides", {})[contract] = {
                        "price": underlying_price,
                        "feed_price": float(live_quote_price),
                    }
                changed_market = True

    if changed_positions:
        _autosave_portfolio()
        _mark_book_edited()
    if changed_positions or changed_market:
        st.rerun(scope="app")


def _load_autosaved_portfolio():
    """The user's own online autosave when a user is set and Supabase is reachable, else the local file."""

    user = _current_user()
    if user and _store_available():
        try:
            loaded = _store_load(user, _AUTOSAVE_NAME)
            return loaded if loaded is not None else (_default_portfolio(), [])
        except Exception:
            logger.exception("PORTFOLIO_STORE_LOAD_FAILED")
            st.session_state.store_down = True

    try:
        portfolio, saved_meta = portfolio_from_csv(_AUTOSAVE_PATH, return_meta=True)
    except FileNotFoundError:
        return _default_portfolio(), []

    return portfolio, _meta_for_loaded(portfolio, saved_meta)


def _commodity_from_contract(contract, fallback="Unknown"):

    if not contract:
        return fallback

    for name, info in COMMODITIES.items():
        if contract.startswith(info["symbol"]):
            return name

    return fallback


def _download_df_button(df, label, filename):
    st.download_button(label, data=df.to_csv().encode("utf-8"), file_name=filename, mime="text/csv")


def _red_if_negative(v):
    return "color: #d32f2f" if pd.api.types.is_number(v) and v < 0 else ""


def _fmt_number(v, decimals=4):
    """Up to `decimals` places, trailing zeros dropped; blanks read "None" like the unstyled tables did."""

    if v is None or (pd.api.types.is_number(v) and pd.isna(v)):
        return "None"
    if pd.api.types.is_number(v):
        return f"{v:.{decimals}f}".rstrip("0").rstrip(".")
    return str(v)


# Monetary ladder values are converted to $K for display and CSV export.
PRICE_LADDER_LABELS = {
    "Futures Price": "Futures Price (¢/bu)",
    "PnL": "PnL ($K)",
    "Portfolio Value": "Portfolio Value ($K)",
    "Delta": "Delta (contracts)",
    "Gamma": "Gamma (ΔDelta/1¢)",
    "Theta": "Theta ($K/1 day)",
    "Rho": "Rho ($K/0.1% rate move)",
    "Vega": "Vega ($K/1 vol pt)",
    "Volga": "Volga ($K/1 vol pt²)",
    "Vanna-V": "Vanna-V (change in Vega [$K/vol pt] per 1¢)",
}
VOL_LADDER_LABELS = {
    **{k: v for k, v in PRICE_LADDER_LABELS.items() if k not in ("Futures Price", "Vanna-V")},
    "Vanna-D": "Vanna-D (ΔDelta/1 vol pt)",
}


DECAY_LADDER_LABELS = {
    k: v for k, v in PRICE_LADDER_LABELS.items()
    if k not in ("Futures Price", "Volga", "Vanna-V")
}


def _comparison_labels(labels):
    return {
        key: value for key, value in labels.items()
        if key not in ("PnL", "Portfolio Value")
    }


PRICE_COMPARISON_LABELS = _comparison_labels(PRICE_LADDER_LABELS)
VOL_COMPARISON_LABELS = _comparison_labels(VOL_LADDER_LABELS)
DECAY_COMPARISON_LABELS = _comparison_labels(DECAY_LADDER_LABELS)


def _signed(suffix):
    return lambda m: f"{m:+g}{suffix}" if m else f"0{suffix}"


def _transposed_ladder(ladder, move_col, labels, column_label):
    """Moves become columns and visible metrics become rows, labelled with units."""

    display_labels = {
        key: value for key, value in labels.items()
        if key not in ("PnL", "Portfolio Value")
    }
    table = ladder.set_index(move_col)[list(display_labels)].rename(columns=display_labels).T
    table.columns = [column_label(m) for m in table.columns]
    table.index.name = "Greek"
    return table


def _ladder_money_in_thousands(ladder, market):
    """Convert monetary ladder values and monetary Greeks from engine units to $K."""

    scaled = ladder.copy()
    money_fields = [
        "PnL", "Portfolio Value", "Theta", "Rho", "Vega", "Volga", "Vanna-V",
    ]
    factor = market.contract_multiplier / 1000
    available_money_fields = [field for field in money_fields if field in scaled.columns]
    scaled[available_money_fields] = scaled[available_money_fields] * factor
    return scaled


def _prices_as_of_caption():
    """When this tab's numbers were computed -- tabs recompute when opened, not on every live tick."""

    try:
        tz = ZoneInfo(st.context.timezone) if st.context.timezone else timezone.utc
    except Exception:
        tz = timezone.utc
    st.caption(f"Prices as of {datetime.now(tz):%H:%M:%S}")


def _show_ladder(table, price_label=None):

    other_rows = [r for r in table.index if r != price_label]
    styler = (
        table.style
        .format(lambda v: f"{v:.3f}")
        .map(_red_if_negative, subset=pd.IndexSlice[other_rows, :])
    )
    if price_label:
        styler = styler.format(lambda v: f"{v:.2f}", subset=pd.IndexSlice[[price_label], :])

    st.dataframe(styler, width="content", height=36 * (len(table) + 1) + 3)


def _format_last_updated(dt):
    """
    Seconds/minutes while recent, hours+minutes once past an hour,
    "Yesterday at HH:MM" for a 1-2 day gap, and the exact date beyond
    that -- so a stale feed reads as increasingly alarming instead of
    just a climbing raw second count.
    """

    seconds = int((datetime.now(timezone.utc) - dt).total_seconds())

    if seconds < 60:
        return f"{seconds}s ago"

    if seconds < 3600:
        return f"{seconds // 60}m ago"

    if seconds < 86400:
        hours, minutes = divmod(seconds // 60, 60)
        return f"{hours}h {minutes}m ago"

    if seconds < 2 * 86400:
        return f"Yesterday at {dt.strftime('%H:%M UTC')}"

    return dt.strftime("%Y-%m-%d %H:%M:%S UTC")


def _live_quote_contracts_by_commodity(live_quotes):
    """
    Groups ONLY what's actually in live_quotes (the Supabase/CQGXL feed)
    by commodity -- for the Quotes box alone, which must never show a
    contract that only exists because it was imported or added by hand
    (e.g. a far-dated Daily Prop contract CQGXL doesn't quote).
    """

    contracts_by_commodity = {name: [] for name in COMMODITIES.keys()}

    for q in live_quotes:
        if q["commodity"] in contracts_by_commodity:
            contracts_by_commodity[q["commodity"]].append(q["contract"])

    return contracts_by_commodity


def _build_contracts_by_commodity(live_quotes):
    """
    Groups known contracts by commodity -- live quotes first, then any
    contract already tracked in Market that the live feed doesn't cover
    (e.g. manually added earlier), so it doesn't silently disappear. Used
    for the Add Leg dropdown and other places that need every contract
    in play, not just the live-quoted ones -- NOT for the Quotes box
    itself, which uses _live_quote_contracts_by_commodity instead.
    """

    contracts_by_commodity = {name: [] for name in COMMODITIES.keys()}

    for q in live_quotes:
        if q["commodity"] in contracts_by_commodity:
            contracts_by_commodity[q["commodity"]].append(q["contract"])

    for code in st.session_state.market.futures_prices.keys():
        comm = _commodity_from_contract(code, fallback=None)
        if comm in contracts_by_commodity and code not in contracts_by_commodity[comm]:
            contracts_by_commodity[comm].append(code)

    return contracts_by_commodity


@st.fragment(run_every="10s")
def _render_quotes_box():
    """
    Polls the live quotes source every 10s independently of the rest of
    the page -- a fragment rerun only re-executes this function, not the
    whole script, so the Add Leg form/other widgets don't reset while
    this ticks. Writes straight into st.session_state.market.futures_
    prices, same as a normal full rerun would.
    """

    live_quotes = _load_live_quotes()
    quote_price_lookup = {q["contract"]: q["price"] for q in live_quotes}
    st.session_state.live_quote_prices = quote_price_lookup.copy()
    position_price_overrides = st.session_state.setdefault("position_price_overrides", {})
    contracts_by_commodity = _live_quote_contracts_by_commodity(live_quotes)

    with st.container(key="cqg_quotes_box", border=True):

        if not any(contracts_by_commodity.values()):
            st.caption("No contracts yet -- add a leg below to start one.")
            return

        # Named after whoever pushed the newest prices (the pusher's
        # "Pushed by" cell, sent as the Quotes table's source column).
        label = "Live Quotes"
        newest = max(
            (q for q in live_quotes if q.get("updated_at")), key=lambda q: q["updated_at"], default=None,
        )
        source = re.sub(r"[\\`*_\[\]<>#]", "", str((newest or {}).get("source") or "")).strip()
        if source:
            label += f" ({source})"
        if newest:
            try:
                updated = _format_last_updated(datetime.fromisoformat(newest["updated_at"]))
            except ValueError:
                updated = newest["updated_at"]
            st.caption(f"**{label}** · Last updated: {updated}")
        else:
            st.caption(f"**{label}**")

        comm_cols = st.columns(len(contracts_by_commodity), gap="small")
        surfaces = _vol_surfaces()

        def _price_for(code):
            # This box always shows the live feed, regardless of whether
            # the contract's calc price is pinned to a Daily Prop CSV
            # settlement -- the pin only affects the Positions table/
            # engine, never what's displayed here.
            return quote_price_lookup.get(
                code, st.session_state.market.futures_prices.get(code, 528.75)
            )

        for comm_col, (comm, codes) in zip(comm_cols, contracts_by_commodity.items()):
            with comm_col:
                st.markdown(f"**{comm.upper()}**")

                if not codes:
                    st.caption("-")
                    continue

                # One compact editable table per commodity. Keep it within
                # its column and size it to show every contract row without
                # an internal scrollbar. ATM IV: the ATM column of the
                # contract's standard option month (ZCH27 -> March, not a serial), in %.
                prices = [float(_price_for(code)) for code in codes]
                atm_ivs = []
                for code in codes:
                    iv = _atm_iv(code, surfaces)
                    atm_ivs.append(round(iv * 100, 2) if iv is not None else None)
                quotes_df = pd.DataFrame({"Contract": codes, "Price": prices, "ATM IV": atm_ivs})

                # A data_editor only uses its data as the default when first
                # created -- folding the prices into the key makes a live
                # tick show up instead of the first value sticking.
                price_signature = "_".join(f"{p:.4f}" for p in prices) + "_" + "_".join(str(v) for v in atm_ivs)
                row_height = 22
                edited_df = st.data_editor(
                    quotes_df,
                    hide_index=True,
                    width=230,
                    height=row_height * len(codes) + 42,
                    row_height=row_height,
                    disabled=["Contract", "ATM IV"],
                    key=f"quotes_editor_{comm}_{price_signature}",
                    column_config={
                        "Contract": st.column_config.TextColumn("Contract", width=72),
                        "Price": st.column_config.NumberColumn("Price", format="%.2f", step=0.25, width=72),
                        "ATM IV": st.column_config.NumberColumn("ATM IV", format="%.2f", width=64),
                    },
                )

                for code, edited_price in zip(edited_df["Contract"], edited_df["Price"]):
                    if code in st.session_state.csv_locked_contracts:
                        # Pinned contract: this box is informational only
                        # for it, never writes back into the engine's price.
                        continue
                    if code not in quote_price_lookup:
                        # No live quote for this contract -- leave its
                        # engine price exactly as-is rather than writing
                        # back the displayed fallback value every rerun.
                        continue
                    override = position_price_overrides.get(code)
                    feed_price = float(quote_price_lookup[code])
                    if override is not None:
                        edited_price = float(edited_price)
                        if edited_price == feed_price and feed_price == override["feed_price"]:
                            st.session_state.market.futures_prices[code] = override["price"]
                            continue
                        del position_price_overrides[code]
                    st.session_state.market.futures_prices[code] = float(edited_price)


def _render_vol_smile():
    """The market IV table (by delta) as a chart, a few option months at a time, and as numbers."""

    with st.expander("Vol smile (market implied vol by delta)", expanded=False):
        surfaces = _vol_surfaces()
        if not surfaces:
            st.caption(
                "No market IV yet. Run Start Live Quotes with NEW_Live_Quotes_prototype.xls open, and "
                "Corn_Vol / Soybean_Vol open so its IV tables fill (market hours only)."
            )
            return

        labels = {f"{s['label']} ({s['underlying']}, exp {s['expiry']:%d %b %Y})": s for s in surfaces}
        # Nearest month to start; a month that expired or left the table since it was picked drops out.
        kept = [c for c in st.session_state.get("vol_smile_months") or [] if c in labels]
        if kept != st.session_state.get("vol_smile_months") or not kept:
            st.session_state["vol_smile_months"] = kept or list(labels)[:1]
        chosen = st.multiselect(
            "Option months", list(labels), key="vol_smile_months",
            label_visibility="collapsed", placeholder="Choose option months",
        )
        picked = [labels[c] for c in chosen]
        if not picked:
            st.caption("Choose one or more option months.")
            return

        st.altair_chart(charts.delta_smile_chart(picked, vol_surface.NODES), width="stretch")
        nodes = [n for n, _ in vol_surface.NODES]
        st.dataframe(
            pd.DataFrame(
                {n: [f"{s['ivs'][n] * 100:.2f}" if n in s["ivs"] else "--" for s in picked] for n in nodes},
                index=[s["label"] for s in picked],
            ),
            width="stretch",
        )
        newest = max(picked, key=lambda s: str(s["updated_at"] or ""))
        try:
            updated = _format_last_updated(datetime.fromisoformat(newest["updated_at"]))
        except (TypeError, ValueError):
            updated = newest["updated_at"] or "--"
        pushed_by = f" by {newest['source']}" if newest.get("source") else ""
        st.caption(
            f"IV (%) at each delta, straight from the IV table (LSEG mid IVs on the Live Quotes "
            f"workbook), pushed{pushed_by} {updated}. Blank cells stay blank (--, a gap in the line). "
            f"Only reliable while the market is open."
        )


def _render_saved_portfolios():
    """Named portfolio saves per user (Supabase), alongside the always-on autosave."""

    with st.container(key="saved_portfolios_box", border=True):
        st.markdown("**Saved portfolios**")

        user = _current_user()
        if not user:
            st.caption("Enter your name in **User** at the top to save portfolios online.")
            return
        if not _store_available():
            st.caption(
                "Online saving is unavailable (the saved_portfolios table may not be set up yet -- "
                "see supabase_saved_portfolios.sql)."
            )
            return

        # A load (further down, after this box is drawn) can't set the text
        # box directly, so it leaves the name here for the next run.
        if "prefill_save_name" in st.session_state:
            st.session_state.save_portfolio_name = st.session_state.pop("prefill_save_name")

        def save_as(name):
            if _store_save(user, name, st.session_state.portfolio, st.session_state.position_meta):
                _set_book_source(name, user)
                st.success(f"Saved '{name}'.")
            else:
                st.error("Save failed -- online saving is unavailable right now.")

        name_col, save_col = st.columns([3, 1], vertical_alignment="bottom")
        save_name = name_col.text_input(
            "Save current portfolio as", key="save_portfolio_name", placeholder="e.g. Oct 29 book",
        )
        if save_col.button("Save", key="save_portfolio_btn"):
            name = save_name.strip()
            st.session_state.pop("confirm_overwrite", None)
            if not name or name == _AUTOSAVE_NAME:
                st.error("Enter a name for this save.")
            else:
                try:
                    exists = _store_exists(user, name)
                except Exception:
                    logger.exception("PORTFOLIO_STORE_EXISTS_FAILED")
                    exists = False
                if exists:
                    st.session_state.confirm_overwrite = name
                else:
                    save_as(name)

        pending = st.session_state.get("confirm_overwrite")
        if pending:
            st.warning(f"'{pending}' already exists. Overwrite it with the current portfolio?")
            yes_col, no_col = st.columns(2)
            if yes_col.button("Overwrite", key="confirm_overwrite_btn", type="primary"):
                st.session_state.pop("confirm_overwrite")
                save_as(pending)
            if no_col.button("Cancel", key="cancel_overwrite_btn"):
                st.session_state.pop("confirm_overwrite")
                st.rerun()

        show_all = st.checkbox("Show other users' portfolios", key="saved_show_all")
        try:
            rows = _store_list(None if show_all else user)
        except Exception:
            logger.exception("PORTFOLIO_STORE_LIST_FAILED")
            st.caption("Could not load the saved portfolios list.")
            return

        if not rows:
            st.caption("No saved portfolios yet.")
            return

        labels = {
            (r["user_name"], r["name"]): f"{r['name']} -- {r['user_name']} ({str(r['updated_at'])[:16].replace('T', ' ')} UTC)"
            for r in rows
        }
        choice = st.selectbox("Saved", list(labels), format_func=labels.get, key="saved_choice")

        load_col, delete_col = st.columns(2)
        if load_col.button("Load", key="load_saved_btn", help="Replaces the current portfolio."):
            loaded = _store_load(*choice)
            if loaded is not None:
                st.session_state.portfolio, st.session_state.position_meta = loaded
                st.session_state.position_remove_selection.clear()
                st.session_state.setdefault("position_expanded_groups", set()).clear()
                _autosave_portfolio()
                _set_book_source(choice[1], choice[0])
                st.session_state.prefill_save_name = choice[1]
                st.session_state.pop("confirm_overwrite", None)
                st.rerun()
        if choice[0] == user and delete_col.button("Delete", key="delete_saved_btn"):
            _store_delete(*choice)
            st.rerun()


@st.fragment(run_every="10s")
def _render_positions():
    """
    Reruns on its own every 10s, like the quotes box, so Underlying Price
    and TheoV follow the live prices without a full page rerun.
    """

    selected_position_indices = st.session_state.setdefault("position_remove_selection", set())
    expanded_groups = st.session_state.setdefault("position_expanded_groups", set())
    if not st.session_state.portfolio.positions:
        selected_position_indices.clear()
        expanded_groups.clear()
        st.caption("No positions.")
        return

    meta = st.session_state.position_meta
    valid_position_indices = set(range(len(st.session_state.portfolio.positions)))
    selected_position_indices.intersection_update(valid_position_indices)

    for group_commodity in _commodities_present(meta):

        st.markdown(f"**{group_commodity} Positions**")

        table = _positions_table_for_commodity(
            st.session_state.portfolio, meta, group_commodity, st.session_state.market,
        )
        grouped_rows = {}
        for _, row in table.iterrows():
            position_index = int(row["#"])
            leg_index = int(row["_Leg"])
            position = st.session_state.portfolio.positions[position_index]
            leg = _position_leg(position, leg_index)
            key = _risk_instrument_key(leg, row["Contract"])
            grouped_rows.setdefault(key, []).append(row.to_dict())

        grouped_rows = dict(sorted(
            grouped_rows.items(),
            key=lambda item: (
                float(item[1][0]["Expiry (d)"])
                if pd.notna(item[1][0]["Expiry (d)"])
                else math.inf,
                float(item[1][0]["Strike"])
                if pd.notna(item[1][0]["Strike"])
                else math.inf,
            ),
        ))

        summary_rows = []
        for key, rows in grouped_rows.items():
            first = rows[0]
            quantities = [float(row["Quantity"]) for row in rows if pd.notna(row["Quantity"])]
            current_vols = [
                float(row["Current Vol (%)"]) for row in rows
                if pd.notna(row["Current Vol (%)"])
            ]
            vol_is_shared = not current_vols or all(
                math.isclose(vol, current_vols[0], rel_tol=0, abs_tol=1e-9)
                for vol in current_vols
            )
            days = first["Expiry (d)"]
            summary_rows.append({
                "Contract": first["Contract"],
                "Type": first["Type"],
                "Strike": first["Strike"],
                "Quantity (net)": sum(quantities),
                "Long Qty": sum(quantity for quantity in quantities if quantity > 0),
                "Short Qty": sum(quantity for quantity in quantities if quantity < 0),
                "Entry Price (wtd)": _weighted_average(rows, "Entry Price"),
                "Reference Price (wtd)": _weighted_average(rows, "Reference Price"),
                "TheoV (wtd)": _weighted_average(rows, "TheoV"),
                "Underlying Price": first["Underlying Price"],
                "Expiry (d)": (
                    "Expired" if first["Expired"]
                    else (str(int(days)) if pd.notna(days) else "None")
                ),
                "Entry Vol (%) (wtd)": _weighted_average(rows, "Entry Vol (%)"),
                "Current Vol (%)": (
                    f"{current_vols[0]:.2f}" if vol_is_shared and current_vols
                    else (None if not current_vols else "Mixed")
                ),
                "Trade Count": len(rows),
            })

        st.caption(
            "Summary rows net identical instruments; long and short quantities are shown separately. "
            "Weighted averages use absolute quantity. Expand a summary row inline to edit its lots; Current Vol "
            "edits apply to all matching option lots."
        )
        summary_columns = [
            ("Contract", 1.0),
            ("Type", 0.65),
            ("Strike", 0.55),
            ("Quantity (net)", 0.9),
            ("Long Qty", 0.7),
            ("Short Qty", 0.7),
            ("Entry Price (wtd)", 1.0),
            ("Reference Price (wtd)", 1.1),
            ("TheoV (wtd)", 0.8),
            ("Underlying Price", 1.0),
            ("Expiry (d)", 0.85),
            ("Entry Vol (%) (wtd)", 1.25),
            ("Current Vol (%)", 1.05),
            ("Trade Count", 0.85),
        ]
        summary_widths = [0.35] + [width for _, width in summary_columns]
        with st.container(key=f"positions_summary_header_{group_commodity}"):
            header_columns = st.columns(summary_widths, gap="xxsmall")
            header_columns[0].caption("")
            for column, (name, _) in zip(header_columns[1:], summary_columns):
                column.caption(name)

        for group_number, (risk_key, rows) in enumerate(grouped_rows.items()):
            group_state_key = (group_commodity, risk_key)
            is_expanded = group_state_key in expanded_groups
            with st.container(border=True):
                with st.container(key=f"positions_summary_row_{group_commodity}_{group_number}"):
                    row_columns = st.columns(summary_widths, gap="xxsmall")
                    if row_columns[0].button(
                        "-" if is_expanded else "+",
                        key=f"positions_expand_{group_commodity}_{group_number}_{hash(risk_key)}",
                        help="Collapse lot details" if is_expanded else "Expand lot details",
                    ):
                        if is_expanded:
                            expanded_groups.discard(group_state_key)
                        else:
                            expanded_groups.add(group_state_key)
                        is_expanded = group_state_key in expanded_groups

                    summary = summary_rows[group_number]
                    for column, (name, _) in zip(row_columns[1:], summary_columns):
                        value = summary[name]
                        if value is None or pd.isna(value):
                            display_value = "None"
                        elif name == "Strike":
                            display_value = f"{float(value):.0f}"
                        elif name in ("Quantity (net)", "Long Qty", "Short Qty"):
                            display_value = f"{float(value):g}"
                        elif name in (
                            "Entry Price (wtd)", "Reference Price (wtd)", "TheoV (wtd)",
                            "Underlying Price", "Entry Vol (%) (wtd)",
                        ):
                            display_value = f"{float(value):.2f}"
                        elif name == "Trade Count":
                            display_value = str(int(value))
                        else:
                            display_value = str(value)

                        if (
                            name in ("Quantity (net)", "Short Qty")
                            and pd.notna(value)
                            and float(value) < 0
                        ):
                            column.markdown(f":red[{display_value}]")
                        elif name in (
                            "Expiry (d)", "Entry Vol (%) (wtd)",
                            "Current Vol (%)", "Trade Count",
                        ):
                            column.markdown(
                                f"<div style='text-align: center'>{display_value}</div>",
                                unsafe_allow_html=True,
                            )
                        else:
                            column.write(display_value)

                if is_expanded:
                    _render_position_lot_editor(
                        group_commodity,
                        group_number,
                        risk_key,
                        rows,
                        selected_position_indices,
                    )

        position_indices = [int(position_index) for position_index in table["#"]]

        selected_positions = sorted(
            selected_position_indices.intersection(position_indices), reverse=True
        )

        if selected_positions and st.button(
            f"Remove Selected ({len(selected_positions)} position(s))",
            key=f"remove_btn_{group_commodity}",
        ):
            for i in selected_positions:
                st.session_state.portfolio.positions.pop(i)
                st.session_state.position_meta.pop(i)
            selected_position_indices.clear()
            st.session_state.setdefault("position_expanded_groups", set()).clear()
            _autosave_portfolio()
            _mark_book_edited()
            st.rerun()


def _render_position_lot_editor(
    group_commodity,
    group_number,
    risk_key,
    rows,
    selected_position_indices,
):
    group_table = pd.DataFrame(rows)
    editor_table = group_table.drop(columns=["#", "_Leg", "Expired"]).copy()
    position_indices = [int(row["#"]) for row in rows]
    editor_table["Remove"] = [
        position_index in selected_position_indices
        for position_index in position_indices
    ]
    editor_table["Expiry (d)"] = [
        "Expired" if row["Expired"] else (
            str(int(row["Expiry (d)"])) if pd.notna(row["Expiry (d)"]) else "None"
        )
        for row in rows
    ]
    styled_editor_table = (
        editor_table.style
        .map(_red_if_negative, subset=["Quantity"])
        .apply(
            lambda row: (
                ["color: #9e9e9e"] * len(row)
                if group_table.loc[row.name, "Expired"] else [""] * len(row)
            ),
            axis=1,
        )
    )
    editor_key_rows = tuple(
        (
            int(row["#"]), int(row["_Leg"]), row["Contract"], row["Type"],
            row["Strike"], row["Expiry (d)"], row["Entry Vol (%)"],
            row["Current Vol (%)"], row["Reference Price"],
            row["Underlying Price"],
        )
        for row in rows
    )
    editor_row_map = tuple(
        (int(row["#"]), int(row["_Leg"]), row["Contract"])
        for row in rows
    )
    selected_in_editor = tuple(
        sorted(set(position_indices).intersection(selected_position_indices))
    )
    editor_key = (
        f"positions_editor_{group_commodity}_{group_number}_"
        f"{hash((risk_key, editor_key_rows, selected_in_editor))}"
    )
    st.data_editor(
        styled_editor_table,
        hide_index=True,
        width="content",
        height=min(38 * (len(rows) + 1), 400),
        row_height=32,
        disabled=[
            column for column in editor_table.columns
            if column not in (
                "Quantity", "Entry Price", "Reference Price", "Current Vol (%)",
                "Underlying Price", "Remove",
            )
        ],
        column_order=[
            "Contract", "Type", "Strike", "Quantity", "Entry Price",
            "Reference Price", "TheoV", "Underlying Price", "Structure",
            "Expiry (d)", "First Notice", "Entry Vol (%)", "Current Vol (%)",
            "Remove",
        ],
        key=editor_key,
        on_change=_handle_position_editor_change,
        args=(editor_key, editor_row_map),
        column_config={
            "Quantity": st.column_config.NumberColumn(
                "Quantity",
                help="Edit this lot's signed open quantity.",
                format="%g",
                step=1,
                required=True,
            ),
            "Entry Price": st.column_config.NumberColumn(
                "Entry Price",
                help="Edit the price paid or received for this position.",
                format="%.2f",
                step=0.25,
                required=True,
            ),
            "Reference Price": st.column_config.NumberColumn(
                "Reference Price",
                help="Underlying price when the option position was entered.",
                format="%.2f",
                step=0.25,
            ),
            "Underlying Price": st.column_config.NumberColumn(
                "Underlying Price",
                help=(
                    "Edit the market price used to value positions on this contract. "
                    "A new live quote may update it again."
                ),
                format="%.2f",
                step=0.25,
                required=True,
            ),
            "Current Vol (%)": st.column_config.NumberColumn(
                "Current Vol (%)",
                help="Used for pricing and Greeks; edits update all matching option lots.",
                format="%.2f",
                step=0.01,
                min_value=0.01,
            ),
            "Entry Vol (%)": st.column_config.NumberColumn(
                "Entry Vol (%)",
                help="Volatility when this lot was entered; shown for reference.",
                format="%.2f",
            ),
            "Remove": st.column_config.CheckboxColumn(
                "Remove",
                help="Select rows to remove, then use the button below.",
            ),
            "Strike": st.column_config.NumberColumn("Strike", format="%.0f"),
            "TheoV": st.column_config.NumberColumn("TheoV", format="%.2f"),
            "Expiry (d)": st.column_config.TextColumn("Expiry (d)"),
            "First Notice": st.column_config.DateColumn(
                "First Notice", format="YYYY-MM-DD"
            ),
        },
    )


# The user name lives in the URL (?user=...) so a refresh or bookmark keeps it.
if "app_user" not in st.session_state:
    st.session_state.app_user = st.query_params.get("user", "")
_book_source()  # read ?book=... before anything changes the URL

if "portfolio" not in st.session_state:
    st.session_state.portfolio, st.session_state.position_meta = _load_autosaved_portfolio()

if "position_meta" not in st.session_state:
    st.session_state.position_meta = []

if "position_remove_selection" not in st.session_state:
    st.session_state.position_remove_selection = set()

# Expiry (d) follows the calendar: re-derived from each option's expiry
# date on every run, so a leg added yesterday shows one day less today.
if _sync_expiries(st.session_state.portfolio):
    _autosave_portfolio()

# Contracts whose price should stay pinned to a Daily Prop CSV's own
# settlement price, not get pulled back to the live feed -- populated at
# Bushel-import time.
if "csv_locked_contracts" not in st.session_state:
    st.session_state.csv_locked_contracts = set()

# Starting point for the deployed site, which has no CQGXL file to read --
# snapshot of the contracts/prices from the local sheet, editable afterward.
# Not "live," just a seed so the table isn't empty on first load.
_SEED_FUTURES_PRICES = {
    "ZCZ26": 500.75, "ZCH27": 515.75, "ZCK27": 522.75,
    "ZCN27": 527.25, "ZCU27": 510.25, "ZCZ27": 519.75,
    "ZSX26": 1291.25, "ZSF27": 1308.0, "ZSH27": 1317.75,
    "ZSK27": 1327.0, "ZSN27": 1333.75, "ZSQ27": 1316.25,
    "ZWZ26": 696.25, "ZWH27": 709.5, "ZWK27": 715.5,
    "ZWN27": 716.0, "ZWU27": 721.0, "ZWZ27": 728.5,
}

if "market" not in st.session_state:
    try:
        _sofr = _cached_sofr()
        _default_rate = _sofr["rate"]
    except Exception:
        _default_rate = 0.038
    st.session_state.market = Market(
        futures_prices=dict(_SEED_FUTURES_PRICES),
        interest_rate=_default_rate
    )


st.title("Vol Calculator")

if "app_user_choice" not in st.session_state:
    _start_user = _current_user()
    st.session_state.app_user_choice = (
        _start_user if _start_user in _TEAM_USERS else (_OTHER_USER if _start_user else "")
    )
    st.session_state.app_user_other = "" if _start_user in _TEAM_USERS else _start_user

_user_col, _user_other_col, _user_note_col = st.columns([1, 1, 3], vertical_alignment="bottom")
_user_col.selectbox(
    "User", ["", *_TEAM_USERS, _OTHER_USER], key="app_user_choice", on_change=_on_user_choice,
    format_func=lambda u: u or "Choose...",
    help="Your portfolio is saved online under this name, so each user keeps their own book.",
)
if st.session_state.app_user_choice == _OTHER_USER:
    _user_other_col.text_input(
        "Name", key="app_user_other", placeholder="Type a name", on_change=_on_user_other,
    )
if not _current_user():
    _user_note_col.caption("Choose your name to keep your own portfolio (saved online).")
elif not _store_available():
    _user_note_col.caption("Online saving unavailable -- this book is saved on this machine only.")

with st.expander("Quick start -- how to use this tool", expanded=False):
    st.markdown(
        """
1. **Set the market** (contract, futures price, interest rate) in the control panel below.
2. **Build a portfolio**: pick a leg type, fill in strike / expiry / vol, click *Add to Portfolio*.
   Or upload a saved portfolio CSV. Select row(s) in the *Current Positions* table and click
   *Remove Selected* to take them out.
3. **Read the tabs** left to right: *Greeks* (sensitivities) -> *Ladders / Surface / Stress*
   (how risk changes if the market moves) -> *Payoff / Breakevens* (profit and loss shape).
   Use *Position Analysis* to inspect one netted instrument at net-position or incremental quantity scale.
   Each tab has a short *What is this?* box.

Units: Delta and Gamma are in contracts; Vega, Theta, Rho and Value are in $K using the contract multiplier.
Prices are futures cents per bushel; time is in calendar days.
        """
    )

# --- control panel (formerly the sidebar) ---
with st.container(border=True):

    col_market, col_addleg = st.columns(2)

    with col_market:

        st.subheader("Market")

        live_quotes = _load_live_quotes()
        contracts_by_commodity = _build_contracts_by_commodity(live_quotes)

        col_ir, col_sofr = st.columns([1, 2])

        with col_ir:
            ir_label_col, ir_value_col = st.columns([1, 1])
            ir_label_col.markdown("Interest Rate (%)")
            interest_rate_pct = ir_value_col.number_input(
                "Interest Rate (%)", value=float(st.session_state.market.interest_rate) * 100,
                step=0.01, format="%.2f", label_visibility="collapsed",
            )
        st.session_state.market.interest_rate = interest_rate_pct / 100

        with col_sofr:
            st.write("")
            try:
                _sofr = _cached_sofr()
                st.caption(
                    f"SOFR: {_sofr['rate'] * 100:.2f}% "
                    f"(updated {_sofr['effective_date']}) -- "
                    f"[NY Fed]({_sofr['source_url']})"
                )
            except Exception:
                st.caption("SOFR unavailable -- using manually entered rate.")

        _render_quotes_box()
        _render_vol_smile()

    with col_addleg:

        st.subheader("Add Leg")

        # Commodities that actually have a contract to offer, in their
        # usual order -- picking one narrows Contract below to just its
        # contracts instead of every contract across all commodities.
        commodities_with_contracts = [
            c for c in contracts_by_commodity if contracts_by_commodity[c]
        ]

        type_label_col, type_sel_col, comm_label_col, comm_sel_col, contract_label_col, contract_sel_col = (
            st.columns([0.5, 1, 0.8, 1, 0.7, 1.3])
        )

        type_label_col.markdown("Type")
        leg_type = type_sel_col.selectbox(
            "Type", list(LEG_BUILDERS.keys()), label_visibility="collapsed"
        )
        spec = LEG_BUILDERS[leg_type]
        is_calendar = leg_type == "Calendar Spread"
        is_structure = "leg_lines" in spec

        comm_label_col.markdown("Commodity")
        if not is_calendar:
            contract_label_col.markdown("Contract")

        if not commodities_with_contracts:
            comm_sel_col.warning("None yet")
            contract_sel_col.warning("Set a price in Market above first.")
            current_contract = None
            auto_expiry = None
            underlying_price = None
        else:
            selected_commodity = comm_sel_col.selectbox(
                "Commodity", commodities_with_contracts, label_visibility="collapsed",
            )
            commodity_contracts = contracts_by_commodity[selected_commodity]

            if is_calendar:
                # One line per leg: Near contract + expiry, then Far contract + expiry.
                near_label_col, near_contract_col, near_expiry_col = st.columns([0.5, 1.0, 1.5])
                near_label_col.markdown("**Near**")
                current_contract = near_contract_col.selectbox(
                    "Near Contract", commodity_contracts, label_visibility="collapsed",
                    key=f"calendar_near_contract_{selected_commodity}",
                )
            else:
                current_contract = contract_sel_col.selectbox(
                    "Contract", commodity_contracts, label_visibility="collapsed",
                )
            underlying_price = st.session_state.market.futures_prices.get(current_contract)
            auto_expiry = approx_option_expiry_days(current_contract)

        is_future = leg_type == "Future"

        # Real CME expiry candidates (standard + serial options on this
        # contract) -- outside the form so picking one immediately
        # updates the Expiry (d) field's default below, same reasoning
        # as Contract already being outside the form.
        chosen_expiry_days = None
        expiry_candidates = []
        if not is_future and current_contract and "expiry_days" in spec["defaults"]:
            expiry_candidates = option_expiry_candidates(current_contract)
            if expiry_candidates:
                expiry_label_col, expiry_sel_col = st.columns([0.5, 2.5])
                expiry_label_col.markdown("Suggested Expiry")
                chosen_label = expiry_sel_col.selectbox(
                    "Suggested Expiry", [c["label"] for c in expiry_candidates],
                    label_visibility="collapsed", key=f"expiry_choice_{current_contract}",
                )
                chosen_expiry_days = next(
                    c["days"] for c in expiry_candidates if c["label"] == chosen_label
                )

        # Calendar Spread: the far leg can sit on a later future of the same
        # commodity (e.g. Dec against Mar), each leg priced off its own
        # underlying and pre-filled with its own contract's option expiry.
        far_contract = None
        far_underlying_price = None
        calendar_expiry_defaults = {}
        calendar_candidates = {}
        if is_calendar and current_contract:

            def _expiry_picker(label, contract, key, prefer_last):
                candidates = option_expiry_candidates(contract)
                calendar_candidates[contract] = candidates
                if not candidates:
                    return None
                labels = [c["label"] for c in candidates]
                standard = [i for i, text in enumerate(labels) if "(standard)" in text]
                index = standard[0] if standard else (len(labels) - 1 if prefer_last else 0)
                chosen = st.selectbox(label, labels, index=index, label_visibility="collapsed", key=key)
                return next(c["days"] for c in candidates if c["label"] == chosen)

            with near_expiry_col:
                calendar_expiry_defaults["near_expiry_days"] = _expiry_picker(
                    "Near Expiry", current_contract, f"calendar_near_expiry_{current_contract}", prefer_last=False,
                )

            near_month = first_notice_date(current_contract) or date.min
            later_contracts = sorted(
                (c for c in commodity_contracts if (first_notice_date(c) or date.min) >= near_month),
                key=lambda c: first_notice_date(c) or date.min,
            )
            far_label_col, far_sel_col, far_expiry_col = st.columns([0.5, 1.0, 1.5])
            far_label_col.markdown("**Far**")
            far_contract = far_sel_col.selectbox(
                "Far Contract", later_contracts, index=min(1, len(later_contracts) - 1),
                label_visibility="collapsed", key=f"calendar_far_contract_{current_contract}",
            )
            far_underlying_price = st.session_state.market.futures_prices.get(far_contract)
            with far_expiry_col:
                calendar_expiry_defaults["far_expiry_days"] = _expiry_picker(
                    "Far Expiry", far_contract, f"calendar_far_expiry_{far_contract}", prefer_last=True,
                )
            calendar_expiry_defaults = {k: v for k, v in calendar_expiry_defaults.items() if v is not None}
            st.caption("Long 1 = buy near, sell far. Use a negative quantity for the reverse.")

        with st.form(f"add_{leg_type}"):

            kwargs = {}
            leg_entries = []
            entry_price_input = None

            if is_structure:
                # Pre-filled from the chosen suggestion above (real CME
                # standard/serial expiry) if one exists, else the rough
                # estimate -- still a normal editable field either way.
                shared_defaults = {}
                if "expiry_days" in spec["defaults"]:
                    shared_defaults["expiry_days"] = (
                        chosen_expiry_days if chosen_expiry_days is not None
                        else (auto_expiry or spec["defaults"]["expiry_days"])
                    )

                underlyings = {}
                if is_calendar:
                    if underlying_price is not None:
                        underlyings["Near"] = (current_contract, underlying_price)
                    if far_underlying_price is not None:
                        underlyings["Far"] = (far_contract, far_underlying_price)
                elif underlying_price is not None:
                    underlyings[None] = (current_contract, underlying_price)

                kwargs, leg_entries = _render_structure_fields(
                    leg_type, spec, shared_defaults, underlyings, calendar_expiry_defaults,
                )
                if is_calendar:
                    kwargs["far_contract"] = far_contract

            else:
                n_cols = len(spec["defaults"]) + (2 if underlying_price is not None else 0)
                field_cols = st.columns(n_cols)

                col_idx = 0
                for field, default in spec["defaults"].items():
                    col = field_cols[col_idx]
                    col_idx += 1

                    if field == "expiry_days":
                        # Pre-filled from the chosen suggestion above (real
                        # CME standard/serial expiry) if one exists, else the
                        # old rough estimate -- either way, still a normal
                        # editable field, never disabled, since the exact
                        # fill can differ from any suggestion.
                        default_expiry = chosen_expiry_days if chosen_expiry_days is not None else (auto_expiry or default)
                        kwargs[field] = int(col.number_input(field, value=int(default_expiry), step=1))
                    else:
                        kwargs[field] = _render_field(col, field, default)

                    if field == "quantity" and underlying_price is not None:
                        # Read-only: always the contract's live price. The price
                        # is in the key so the field follows live quote updates.
                        field_cols[col_idx].number_input(
                            "Underlying", value=float(underlying_price), disabled=True,
                            key=f"underlying_display_{current_contract}_{underlying_price}",
                        )
                        col_idx += 1

            if is_future and underlying_price is not None:
                entry_price_input = field_cols[col_idx].number_input(
                    "Entry Price", value=float(underlying_price),
                    key=f"future_entry_price_input_{current_contract}",
                )
                col_idx += 1
            elif not is_future and not is_structure and underlying_price is not None:
                # Entry Price only applies to options -- what you actually
                # paid/received for the premium, a fixed number you type in
                # and that never gets recalculated. Pre-filled with this
                # leg's own computed TheoV (not the underlying's
                # price) as a close starting point, same engine used for the
                # live TheoV column, but still fully editable since
                # the real fill price can differ from the model.
                try:
                    preview = spec["build"](**kwargs, contract=current_contract)
                    default_entry_price = compute_model_price(
                        preview, {"contract": current_contract}, st.session_state.market,
                    )
                except Exception:
                    default_entry_price = None

                entry_price_input = field_cols[col_idx].number_input(
                    "Entry Price", value=float(default_entry_price or 0.0),
                    key=f"entry_price_input_{current_contract}",
                )
                col_idx += 1

            with st.container(key="add_leg_btn"):
                submitted = st.form_submit_button("Add to Portfolio")

        if submitted:
            if current_contract is None:
                st.error("Pick a contract first.")
            else:
                try:
                    kwargs["contract"] = current_contract
                    instrument = spec["build"](**kwargs)
                    option_month_by_contract_days = {
                        (current_contract, candidate["days"]): candidate.get("option_month")
                        for candidate in expiry_candidates
                    }
                    for leg_contract, candidates in calendar_candidates.items():
                        option_month_by_contract_days.update({
                            (leg_contract, candidate["days"]): candidate.get("option_month")
                            for candidate in candidates
                        })
                    option_legs = instrument.legs if isinstance(instrument, Structure) else [instrument]
                    for option_leg in option_legs:
                        if isinstance(option_leg, AmericanOption):
                            option_leg.option_month = option_month_by_contract_days.get(
                                (option_leg.contract, option_leg.expiry_days)
                            )
                            option_leg.reference_price = st.session_state.market.futures_prices.get(
                                option_leg.contract
                            )
                    for option_leg, leg_entry in zip(option_legs, leg_entries):
                        option_leg.entry_price = (
                            leg_entry if leg_entry is not None
                            else compute_model_price(
                                option_leg, {"contract": option_leg.contract}, st.session_state.market,
                            )
                        )
                    st.session_state.portfolio.add(instrument)
                    st.session_state.position_meta.append({
                        "commodity": _commodity_from_contract(current_contract),
                        "contract": current_contract,
                        "vol_pct": None,
                        "settlement_price": underlying_price if is_future else entry_price_input,
                        "entry_price": entry_price_input if is_future else None,
                    })
                    _autosave_portfolio()
                    _mark_book_edited()
                    st.success(f"Added {leg_type}")
                except Exception as e:
                    st.error(str(e))

        with st.expander("Manage Portfolio", expanded=False):

            mc_manage, mc_import = st.columns([1.6, 1.4])

            with mc_manage:
                with st.container(key="clear_btn"):
                    if st.button("Clear Portfolio"):
                        st.session_state.portfolio = Portfolio()
                        st.session_state.position_meta = []
                        st.session_state.position_remove_selection.clear()
                        st.session_state.setdefault("position_expanded_groups", set()).clear()
                        st.session_state.csv_locked_contracts = set()
                        _autosave_portfolio()
                        _set_book_source()
                        st.rerun()

                uploaded = st.file_uploader("Upload CSV", type="csv", key="csv_uploader")

                mc_load, mc_download = st.columns(2)

                with mc_load:
                    with st.container(key="file_btn_load"):
                        if uploaded is not None and st.button("Load uploaded CSV"):
                            with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as tmp:
                                tmp.write(uploaded.getvalue())
                                tmp_path = tmp.name
                            st.session_state.portfolio, saved_meta = portfolio_from_csv(
                                tmp_path, return_meta=True,
                            )
                            st.session_state.position_meta = _meta_for_loaded(
                                st.session_state.portfolio, saved_meta,
                            )
                            st.session_state.position_remove_selection.clear()
                            st.session_state.setdefault("position_expanded_groups", set()).clear()
                            _autosave_portfolio()
                            _set_book_source(uploaded.name, "CSV file")
                            st.session_state.prefill_save_name = uploaded.name.rsplit(".", 1)[0]
                            st.success(f"Loaded {len(st.session_state.portfolio.positions)} position(s)")
                            st.rerun()

                with mc_download:
                    with st.container(key="file_btn_download"):
                        if st.session_state.portfolio.positions:
                            with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as tmp:
                                portfolio_to_csv(
                                    st.session_state.portfolio, tmp.name,
                                    position_meta=st.session_state.position_meta,
                                )
                                with open(tmp.name, "rb") as f:
                                    csv_bytes = f.read()
                                try:
                                    download_timezone = (
                                        ZoneInfo(st.context.timezone)
                                        if st.context.timezone
                                        else timezone.utc
                                    )
                                except Exception:
                                    download_timezone = timezone.utc
                                download_filename = portfolio_csv_download_filename(
                                    _book_source(),
                                    datetime.now(download_timezone).date(),
                                )
                            st.download_button(
                                "Download portfolio CSV",
                                data=csv_bytes,
                                file_name=download_filename,
                                mime="text/csv",
                            )

            with mc_import:
                with st.container(key="daily_prop_upload_box", border=True):

                    st.markdown("**Daily_Prop_upload**")
                    st.caption("Bushel export -- adds to current positions.")

                    imported_file = st.file_uploader(
                        "Upload positions file", type="csv", key="bushel_uploader", label_visibility="collapsed"
                    )

                    with st.container(key="file_btn_import"):
                        if imported_file is not None and st.button("Add Imported Positions"):
                            with tempfile.NamedTemporaryFile(suffix=".csv", delete=False) as tmp:
                                tmp.write(imported_file.getvalue())
                                tmp_path = tmp.name
                            try:
                                # The saved tempfile's own name is random (not
                                # the original "Daily_Prop_Bod_Detail_*.csv"), so
                                # the as-of date has to come from the file the
                                # browser actually uploaded, or options get
                                # priced with the wrong time-to-expiry.
                                imported = import_bushel_positions(
                                    tmp_path, as_of=daily_prop_as_of_date(imported_file.name),
                                )
                                was_empty = not st.session_state.portfolio.positions
                                for instrument, meta in imported:
                                    st.session_state.portfolio.add(instrument)
                                    st.session_state.position_meta.append(meta)
                                    # Only a Future leg's settlement_price is the
                                    # underlying contract's own price -- an Option
                                    # leg's settlement_price is that option's own
                                    # premium, a completely different number, and
                                    # must never overwrite the underlying price.
                                    if isinstance(instrument, Future) and meta.get("settlement_price") is not None:
                                        st.session_state.market.futures_prices[meta["contract"]] = meta["settlement_price"]
                                        st.session_state.csv_locked_contracts.add(meta["contract"])
                                _autosave_portfolio()
                                # Daily Prop adds to the book: it names a new book, or edits a loaded one.
                                if was_empty and imported:
                                    _set_book_source(imported_file.name, "Daily Prop")
                                    st.session_state.prefill_save_name = imported_file.name.rsplit(".", 1)[0]
                                elif imported:
                                    _mark_book_edited()
                                st.success(f"Added {len(imported)} imported position(s)")
                                st.rerun()
                            except Exception as e:
                                st.error(f"Import failed: {e}")

            _render_saved_portfolios()

    st.divider()
    with st.container(key="current_positions_section", width=1600):
        st.subheader("Current Positions")
        _render_book_label()
        _render_positions()


def _contracts_in_portfolio(portfolio):

    contracts = []

    for pos in portfolio.positions:
        legs = pos.legs if isinstance(pos, Structure) else [pos]
        for leg in legs:
            c = leg.contract
            if c and c not in contracts:
                contracts.append(c)

    return sorted(contracts)


def _commodity_summary_option(commodity):
    return f"__commodity_summary__:{commodity}"


def _ladder_selection_options(portfolio):
    contracts_by_commodity = {}
    for contract in _contracts_in_portfolio(portfolio):
        commodity = _commodity_from_contract(contract, fallback=None)
        if commodity:
            contracts_by_commodity.setdefault(commodity, []).append(contract)

    options = []
    for commodity in COMMODITIES:
        contracts = contracts_by_commodity.get(commodity, [])
        if contracts:
            options.append(_commodity_summary_option(commodity))
            options.extend(contracts)
    return options


def _contract_selector(key, label="Future Spot"):
    """
    The "Future Spot" being analyzed on this tab: only this contract's price
    (and, where relevant, vol) is shocked -- every other contract's legs are
    priced at their own current value throughout, so the whole portfolio's
    P&L is shown, not just one commodity's slice of it.

    Options come from the contracts actually present in the portfolio, not
    from market.futures_prices -- that dict can hold leftover entries (e.g.
    from a contract you cleared out of the book or just browsed past in the
    Market panel) that would otherwise show up as selectable here.
    """

    available = _contracts_in_portfolio(st.session_state.portfolio)

    if not available:
        st.info("No contract found in the current positions.")
        return None

    commodity_order = {commodity: index for index, commodity in enumerate(COMMODITIES)}
    available.sort(
        key=lambda contract: (
            commodity_order.get(_commodity_from_contract(contract), len(commodity_order)),
            _commodity_from_contract(contract),
            contract,
        )
    )
    labels = {
        contract: f"{_commodity_from_contract(contract)}: {contract}"
        for contract in available
    }

    return st.selectbox(label, available, format_func=labels.get, key=key)


def _ladder_contract_selector(key):
    options = _ladder_selection_options(st.session_state.portfolio)
    if not options:
        st.info("No contract found in the current positions.")
        return None

    labels = {
        option: (
            f"{option.split(':', 1)[1]} Summary"
            if option.startswith("__commodity_summary__:")
            else f"{_commodity_from_contract(option)}: {option}"
        )
        for option in options
    }
    return st.selectbox("Future Spot", options, format_func=labels.get, key=key)


def _tab_help(text, formulas=None):

    with st.expander("What is this?"):
        st.markdown(text)

        if formulas:
            st.markdown("**Formulas**")
            for f in formulas:
                st.latex(f)


def _render_breakevens(portfolio, market, contract, days, range_cents):
    """
    Breakeven chart for one contract: exact and quadratic `days`-forward
    P&L against that contract's price, with every exact crossing marked.
    The gamma/theta breakeven and the nearest breakeven on each side sit
    in a row of cards above it.
    """

    gt = gamma_theta_breakeven(portfolio, market, contract)
    base_price = market.price_for(contract)
    search_pct = 0.5
    roots = breakeven_roots(portfolio, market, contract, search_pct=search_pct, days=days)
    numeric = breakevens_numerical(portfolio, market, contract, search_pct=search_pct, days=days)
    quad = breakevens_quadratic(portfolio, market, contract, days=days)

    gt_card, down_card, up_card = st.columns(3)
    with gt_card, st.container(border=True):
        if gt["move"] is not None:
            gt_value, gt_note = f"{gt['move']:.2f}¢/day", (
                "Short gamma: smaller daily moves pay you." if gt["gamma"] < 0
                else "Long gamma: bigger daily moves pay you."
            )
        elif abs(gt["gamma"]) <= 1e-9:
            gt_value, gt_note = "None", f"No gamma on {contract}."
        else:
            gt_value, gt_note = "None", "Gamma and theta are on the same side."
        st.metric(
            "Gamma/theta breakeven", gt_value,
            help="The daily move at which gamma P&L equals one day of Theta, Delta left out (as if hedged).",
        )
        st.caption(gt_note)
    for card, side in ((down_card, "downside"), (up_card, "upside")):
        with card, st.container(border=True):
            move = numeric[side]
            st.metric(
                f"{side.title()} breakeven (T+{days}d)",
                f"{base_price + move:,.2f}" if move is not None else "None in range",
                delta=f"{round(move, 2) + 0.0:+.2f}¢" if move is not None else None,
                delta_color="off",
                help="Nearest exact crossing on this side, as a futures price and a move from the current price.",
            )
            st.caption(f"Quadratic estimate: {charts.breakeven_label(base_price, quad[side])}")

    # Widen the chart to show the nearest breakeven on each side, within the search range.
    low, high = -range_cents, range_cents
    if numeric["downside"] is not None:
        low = min(low, numeric["downside"] * 1.15)
    if numeric["upside"] is not None:
        high = max(high, numeric["upside"] * 1.15)
    low = max(low, -base_price * search_pct)
    high = min(high, base_price * search_pct)

    curve = breakeven_curve(portfolio, market, contract, days=days, low=low, high=high, extra_moves=roots)
    factor = charts.money_factor(market)
    curve["Exact $K"] = curve["Exact PnL"] * factor
    curve["Quadratic $K"] = curve["Quadratic PnL"].astype(float) * factor

    st.altair_chart(charts.breakeven_chart(curve, roots, base_price, contract, days, low, high), width="stretch")

    if not any(True for _ in _option_legs(portfolio)):
        st.info("Futures only: P&L is a straight line with no time decay, so the breakeven is the current price.")

    others = [r for r in roots if r not in (numeric["downside"], numeric["upside"])]
    if others:
        st.caption("Other crossings: " + ", ".join(charts.breakeven_label(base_price, r) for r in others))


_VERDICT_STYLE = {
    "Good": "background-color: rgba(46, 160, 67, 0.22); color: #1a7f37; font-weight: 600;",
    "Bad": "background-color: rgba(218, 54, 51, 0.18); color: #b42318; font-weight: 600;",
}
_SELECTED_STYLE = "background-color: rgba(31, 78, 121, 0.10);"


def _breakeven_by_contract(portfolio, market, selected=None):
    """
    One column per contract in the book (the selected one first, then
    commodity order): its own gamma/theta breakeven as a daily move, the
    ATM one (an at-the-money straddle at the market ATM IV, same pricer and
    formula) and the verdict -- long gamma is good when your breakeven is
    smaller than the ATM one, short gamma when it is bigger -- then the annualised
    breakeven vol, the market ATM IV, the market IV at the book's own
    strikes and the options' average Current Vol. Returns a Styler.
    """

    commodity_order = {commodity: index for index, commodity in enumerate(COMMODITIES)}
    contracts = sorted(
        _contracts_in_portfolio(portfolio),
        key=lambda c: (
            c != selected, commodity_order.get(_commodity_from_contract(c), len(commodity_order)), c,
        ),
    )
    surfaces = _vol_surfaces()

    def pct(value):
        return f"{value * 100:.2f}" if value is not None else "--"

    columns = {}
    for contract in contracts:
        price = market.price_for(contract)
        gt = gamma_theta_breakeven(portfolio, market, contract)
        legs = [leg for leg in _option_legs(portfolio) if leg.contract == contract]
        weight = sum(abs(leg.quantity) for leg in legs)
        avg_vol = sum(abs(leg.quantity) * leg.volatility for leg in legs) / weight if weight else None
        atm_iv = _atm_iv(contract, surfaces)
        market_move = _atm_gamma_theta_breakeven(contract, market, surfaces)

        if abs(gt["gamma"]) <= 1e-9:
            side = "--"
        else:
            side = "Long" if gt["gamma"] > 0 else "Short"
        verdict = "--"
        if gt["move"] is not None and market_move is not None and side != "--":
            cheaper = gt["move"] < market_move
            verdict = "Good" if cheaper == (side == "Long") else "Bad"

        columns[contract] = {
            "Commodity": _commodity_from_contract(contract),
            "Futures price (¢/bu)": f"{price:,.2f}",
            "Gamma": side,
            "Gamma/theta breakeven (¢/day)": f"{gt['move']:.2f}" if gt["move"] is not None else "--",
            "ATM gamma/theta breakeven (¢/day)": f"{market_move:.2f}" if market_move is not None else "--",
            "Verdict": verdict,
            "Breakeven vol (%)": pct(gt["move"] * math.sqrt(365) / price) if gt["move"] is not None else "--",
            "ATM IV (%)": pct(atm_iv),
            "Market vol at your strikes (%)": pct(_market_vol_at_strikes(legs, price, surfaces)),
            "Current Vol, avg (%)": pct(avg_vol),
        }

    table = pd.DataFrame(columns)

    def style(frame):
        css = pd.DataFrame("", index=frame.index, columns=frame.columns)
        if selected in css.columns:
            css[selected] = _SELECTED_STYLE
        if "Verdict" in css.index:
            css.loc["Verdict"] = [_VERDICT_STYLE.get(v, "") for v in frame.loc["Verdict"]]
        return css

    return table.style.apply(style, axis=None)


_MAX_PAYOFF_STEPS = 8


def _parse_time_steps(text):
    """
    Calendar-day steps from the Payoff box: whole days, 0 or more, without
    duplicates, sorted, at most _MAX_PAYOFF_STEPS. Returns (steps, problems)
    so a typo shows a message instead of breaking the tab.
    """

    steps, bad = [], []
    for token in text.replace(";", ",").split(","):
        token = token.strip()
        if not token:
            continue
        try:
            value = float(token)
        except ValueError:
            bad.append(token)
            continue
        if value < 0 or value != int(value):
            bad.append(token)
        elif int(value) not in steps:
            steps.append(int(value))

    steps.sort()
    problems = []
    if bad:
        problems.append(
            "Ignored " + ", ".join(f"'{b}'" for b in bad) + ": time steps must be whole days, 0 or more."
        )
    if len(steps) > _MAX_PAYOFF_STEPS:
        problems.append(f"Showing the first {_MAX_PAYOFF_STEPS} of {len(steps)} time steps.")
        steps = steps[:_MAX_PAYOFF_STEPS]
    return steps, problems


def _render_payoff(portfolio, market, contract, time_steps, range_pct):
    """Payoff chart plus each curve's nearest breakeven on either side."""

    base_price = market.price_for(contract)
    curves = payoff_curves(portfolio, market, time_steps, contract, low_pct=-range_pct, high_pct=range_pct)
    names = [f"T+{days}d" for days in time_steps] + ["At Expiry"]
    curves[names] = curves[names] * charts.money_factor(market)

    st.altair_chart(charts.payoff_chart(curves, base_price, contract, names), width="stretch")

    option_days = [leg.expiry_days for leg in _option_legs(portfolio)]
    past_expiry = [f"T+{days}d" for days in time_steps if option_days and days >= max(option_days)]
    if past_expiry:
        verb, pronoun = ("are", "they match") if len(past_expiry) > 1 else ("is", "it matches")
        st.caption(f"{', '.join(past_expiry)} {verb} past every option's expiry, so {pronoun} At Expiry.")

    prices = curves["Futures Price"].tolist()
    table = {}
    for name in names:
        moves = [
            root - base_price
            for root in charts.payoff_crossings(prices, curves[name].tolist(), name, base_price)
        ]
        down = [m for m in moves if m <= 0]
        up = [m for m in moves if m > 0]
        table[name] = {
            "Downside": charts.breakeven_label(base_price, max(down) if down else None),
            "Upside": charts.breakeven_label(base_price, min(up) if up else None),
        }
    st.dataframe(pd.DataFrame.from_dict(table, orient="index"), width="content")
    note = "Nearest breakevens within the chart range, read off each curve. The Breakevens tab finds them exactly."
    if 0 in time_steps:
        note += (
            " P&L is measured from the book's current value, so T+0d is always 0 at today's price; "
            "that point isn't counted as a breakeven."
        )
    st.caption(note)


def _render_surface(portfolio, market, contract, metric, commodity):
    surface = spot_vol_surface(portfolio, market, contract=contract, metric=metric, commodity=commodity)
    surface = surface * charts.money_factor(market, metric)
    unit = charts.UNITS.get(metric)
    st.markdown(
        f"**{metric}{f' ({unit})' if unit else ''}** across price move (¢) and vol shift (pts) -- "
        f"{f'{commodity} Summary' if commodity else contract}"
    )
    st.altair_chart(charts.surface_chart(surface, metric), width="stretch")
    st.caption("Higher prices are at the top. The outlined cell is today: no price move, no vol shift.")


_STRESS_AXES = (("price", "price"), ("time", "time"), ("vol", "vol"))


def _render_stress(portfolio, market, contract):
    report = stress_report(portfolio, market, contract=contract, include_base=True)
    for greek in ("Delta", "Gamma", "Vega", "Theta"):
        columns = st.columns(3)
        for column, (axis, label) in zip(columns, _STRESS_AXES):
            table = report.get(f"{greek.lower()}_{axis}")
            if table is None:
                continue
            table = table * charts.money_factor(market, greek)
            with column:
                st.markdown(f"**{greek} vs {label}**")
                st.altair_chart(
                    charts.stress_chart(table, greek, table.index.name, charts.UNITS.get(greek)), width="stretch"
                )
    st.caption("The ringed point is today, with no stress applied.")


def _strike_map_commodities(portfolio):
    held = {
        _commodity_from_contract(leg.contract, fallback=None)
        for leg in _option_legs(portfolio)
    }
    return [name for name in COMMODITIES if name in held]


# --- main area ---
portfolio = st.session_state.portfolio
market = st.session_state.market

# Defensive backfill: any contract a held position needs but that has
# no price at all (a leg that got in before this existed, an autosaved
# session from an older bug, or any other path that didn't seed one)
# gets one try against the live feed; if that's still empty, the leg
# is dropped rather than crashing every Greek/valuation calc on every
# single rerun from here on, including the very next page load.
_unpriced = [c for c in _contracts_in_portfolio(portfolio) if c not in market.futures_prices]
if _unpriced:
    _live_fallback = {q["contract"]: q["price"] for q in _load_live_quotes(include_expired=True)}
    _still_unpriced = {c for c in _unpriced if c not in _live_fallback}

    for c in _unpriced:
        if c in _live_fallback:
            market.futures_prices[c] = _live_fallback[c]

    if _still_unpriced:
        keep_idx = [
            i for i, pos in enumerate(portfolio.positions)
            if not any(leg.contract in _still_unpriced for leg in (pos.legs if isinstance(pos, Structure) else [pos]))
        ]
        portfolio.positions = [portfolio.positions[i] for i in keep_idx]
        st.session_state.position_meta = [st.session_state.position_meta[i] for i in keep_idx]
        st.session_state.position_remove_selection.clear()
        st.session_state.setdefault("position_expanded_groups", set()).clear()
        _autosave_portfolio()
        st.warning(
            f"Removed position(s) with no price available anywhere (not in the uploaded file "
            f"as a Future, and not live-quoted): {', '.join(sorted(_still_unpriced))}"
        )

# Expired options stay in the book (greyed out in Current Positions) until
# removed, but no longer count in the analysis tabs, which see the book
# without them.
def _is_expired_option(leg):
    return isinstance(leg, AmericanOption) and _days_to_expiry(leg) < 0


if any(_is_expired_option(leg) for leg in _option_legs(portfolio)):
    _live_book = Portfolio()
    for _pos in portfolio.positions:
        if isinstance(_pos, Structure):
            _legs = [leg for leg in _pos.legs if not _is_expired_option(leg)]
            if _legs:
                _live_book.add(Structure(_legs, name=_pos.name))
        elif not _is_expired_option(_pos):
            _live_book.add(_pos)
    portfolio = _live_book

_position_analysis_groups = position_analysis_groups(
    portfolio, st.session_state.position_meta
)
_position_analysis_commodities = {
    group["commodity"] for group in _position_analysis_groups
}
_position_analysis_tenors = {
    group["label"] for group in _position_analysis_groups
}
_position_analysis_positions = {
    position["label"]
    for group in _position_analysis_groups
    for position in group["positions"]
}

# A closed tab doesn't render its inputs, and Streamlit forgets the state
# of inputs that aren't rendered -- so each tab's settings are re-stored
# every run (defaults set here, not on the widgets) to survive tab switches.
_TAB_INPUT_DEFAULTS = {
    "spot_low": -20, "spot_high": 20, "spot_step": 2,
    "vol_low": -5, "vol_high": 5, "vol_step": 1.0,
    "decay_horizon": 30, "decay_step": 2,
    "payoff_steps": "0,30,60",
    "be_days": 1, "be_range": 30,
    "payoff_range": 10,
    "position_analysis_mode": "Net Position",
    "position_analysis_quantity": 1,
}
_TAB_SELECTOR_OPTIONS = {
    **{k: set(_contracts_in_portfolio(portfolio)) for k in (
        "fs_stress", "fs_payoff", "fs_breakevens",
    )},
    **{k: set(_ladder_selection_options(portfolio)) for k in (
        "fs_price_ladder", "fs_vol_ladder", "fs_decay_ladder", "fs_surface",
    )},
    "tenor_commodity": {
        meta.get("commodity") for meta in st.session_state.position_meta
        if meta.get("commodity") in COMMODITIES
    },
    "price_compare_commodity": {
        _commodity_from_contract(contract, fallback=None)
        for contract in _contracts_in_portfolio(portfolio)
        if _commodity_from_contract(contract, fallback=None) in COMMODITIES
    },
    "price_compare_metric": set(PRICE_COMPARISON_LABELS),
    "vol_compare_commodity": {
        _commodity_from_contract(contract, fallback=None)
        for contract in _contracts_in_portfolio(portfolio)
        if _commodity_from_contract(contract, fallback=None) in COMMODITIES
    },
    "vol_compare_metric": set(VOL_COMPARISON_LABELS),
    "decay_compare_commodity": {
        _commodity_from_contract(contract, fallback=None)
        for contract in _contracts_in_portfolio(portfolio)
        if _commodity_from_contract(contract, fallback=None) in COMMODITIES
    },
    "decay_compare_metric": set(DECAY_COMPARISON_LABELS),
    "surface_metric": None,
    "strike_weight": None,
    "strike_commodity": set(_strike_map_commodities(portfolio)),
    "position_analysis_commodity": _position_analysis_commodities,
    "position_analysis_tenor": _position_analysis_tenors,
    "position_analysis_position": _position_analysis_positions,
    "position_analysis_mode": {"Net Position", "Incremental"},
}
for _key, _default in _TAB_INPUT_DEFAULTS.items():
    st.session_state[_key] = st.session_state.get(_key, _default)
st.session_state["vol_step"] = float(st.session_state["vol_step"])
for _key, _options in _TAB_SELECTOR_OPTIONS.items():
    if _key in st.session_state:
        if _options is not None and st.session_state[_key] not in _options:
            del st.session_state[_key]
        else:
            st.session_state[_key] = st.session_state[_key]

_TAB_LABELS = [
    "Greeks", "Price Ladder", "Vol Ladder", "Decay Ladder", "Surface",
    "Stress", "Strike Map", "Payoff", "Breakevens", "Position Analysis",
]
try:
    # Only the open tab computes, and switching tabs reruns the page, so
    # whatever tab you look at is priced off the latest live quotes.
    tabs = st.tabs(_TAB_LABELS, key="analysis_tabs", on_change="rerun")
    tab_open = [bool(t.open) for t in tabs]
except TypeError:
    # Older Streamlit without lazy tabs: compute every tab, as before.
    tabs = st.tabs(_TAB_LABELS)
    tab_open = [True] * len(tabs)

has_positions = bool(portfolio.positions)

with tabs[0]:
    if tab_open[0]:
        st.subheader("Greek Summary by Tenor")
        _prices_as_of_caption()
        _tab_help(
            "How the portfolio reacts to small market moves.\n\n"
            "- **Delta**: effective number of futures contracts you are long/short.\n"
            "- **Gamma**: change in Delta (contracts) per 1 cent/bu move.\n"
            "- **Vega**: \\$K gained/lost per 1% change in vol.\n"
            "- **Volga**: change in Vega (\\$K per vol point) per vol point.\n"
            "- **Theta**: \\$K lost per day from time passing.\n"
            "- **Rho**: approximate \\$K gained/lost per 0.1% (10 basis point) increase in interest rates.\n\n"
            "Monetary Greeks are shown in \\$K using the contract multiplier; Delta and Gamma remain "
            "in contracts and contracts per cent, respectively. By Tenor groups futures with their "
            "underlying contract, followed by that contract's option expiries, on the same \\$K scale. "
            "Current Vol in the positions table is the option-vol input used for this risk view.\n\n"
            "The formulas below are the European Black-76 definitions the model is built on. The tool prices "
            "American options with the Barone-Adesi-Whaley approximation and computes every Greek by bumping "
            "the input and repricing, so the numbers approximate these rather than evaluating them directly.",
            formulas=[
                r"d_1 = \frac{\ln(F/K) + \tfrac{1}{2}\sigma^2 T}{\sigma\sqrt{T}}, \qquad d_2 = d_1 - \sigma\sqrt{T}",
                r"C = e^{-rT}\left[F\,N(d_1) - K\,N(d_2)\right]",
                r"\Delta = e^{-rT} N(d_1), \qquad \Gamma = \frac{e^{-rT} N'(d_1)}{F\sigma\sqrt{T}}",
                r"\text{Vega} = F e^{-rT} N'(d_1)\sqrt{T}, \qquad \Theta = -\frac{F e^{-rT} N'(d_1)\,\sigma}{2\sqrt{T}} + rC",
                r"\text{Rho}_{0.1\%} \approx 0.001 \frac{\partial V}{\partial r} \approx 0.001 \frac{V(r+0.0001)-V(r-0.0001)}{0.0002}",
            ],
        )

        if not has_positions:
            st.info("Add positions to see Greeks.")
        else:
            available_commodities = [
                commodity for commodity in COMMODITIES
                if any(meta.get("commodity") == commodity for meta in st.session_state.position_meta)
            ]
            if not available_commodities:
                st.info("No active commodities found in the current positions.")
            selector_cols = st.columns([1, 0.25, 4], gap="small", vertical_alignment="bottom")
            if available_commodities:
                tenor_commodity = selector_cols[0].selectbox(
                    "Commodity",
                    available_commodities,
                    key="tenor_commodity",
                )
                selector_cols[1].button(
                    "↻",
                    key="refresh_greek_summary",
                    help="Fetch the latest futures quotes and recalculate Greeks.",
                    on_click=_refresh_greek_quotes,
                )

            if available_commodities:
                tenor_groups = report_by_tenor_groups(
                    portfolio, market, commodity=tenor_commodity
                )
                tenor_group_frames = [group["details"] for group in tenor_groups]
                tenor_df = (
                    pd.concat(tenor_group_frames)
                    if tenor_group_frames
                    else report_by_tenor(portfolio, market, commodity=tenor_commodity)
                )
                if tenor_groups:
                    tenor_df.loc["Total"] = tenor_df.sum()
                st.caption(
                    "Each subtotal combines futures and all options sharing the same underlying contract, "
                    "even when an option is listed in a different month. Expand a group to see its individual "
                    f"tenors. Total aggregates parallel price and volatility moves across {tenor_commodity}."
                )
                tenor_column_config = {
                    "_index": st.column_config.TextColumn(
                        "Underlying / tenor",
                        help=(
                            "The summary shows one subtotal per underlying futures contract. "
                            "Expanded details show its futures and option expiry rows."
                        ),
                    ),
                    "Delta (contracts)": st.column_config.Column(
                        "Delta (contracts)",
                        help=(
                            "Portfolio value sensitivity to a 1¢/bu price move, expressed as "
                            "futures-equivalent contracts. Positive is long exposure; negative is short."
                        ),
                    ),
                    "Gamma (ΔDelta contracts/1¢/bu)": st.column_config.Column(
                        "Gamma (ΔDelta contracts/1¢/bu)",
                        help=(
                            "Change in Delta, in futures-equivalent contracts, for a 1¢/bu "
                            "futures price move."
                        ),
                    ),
                    "Vega ($K/1 vol pt)": st.column_config.Column(
                        "Vega ($K/1 vol pt)",
                        help=(
                            "Approximate change in portfolio value ($K) for a 1 vol point "
                            "(1 percentage point) increase in volatility."
                        ),
                    ),
                    "Theta ($K/1 day decay)": st.column_config.Column(
                        "Theta ($K/1 day decay)",
                        help=(
                            "Approximate change in portfolio value ($K) as one day passes, "
                            "with market inputs otherwise unchanged."
                        ),
                    ),
                    "Rho ($K/0.1% rate move)": st.column_config.Column(
                        "Rho ($K/0.1% rate move)",
                        help=(
                            "Approximate change in portfolio value ($K) for a 0.1 percentage "
                            "point (10 basis point) increase in the interest rate."
                        ),
                    ),
                    "Volga ($K/1 vol pt²)": st.column_config.Column(
                        "Volga ($K/1 vol pt²)",
                        help=(
                            "Change in Vega ($K per vol point) for each additional vol point; "
                            "the second-order sensitivity to volatility."
                        ),
                    ),
                    "Vanna-D (ΔDelta/1 vol pt)": st.column_config.Column(
                        "Vanna-D (ΔDelta contracts/1 vol pt)",
                        help=(
                            "Change in Delta (futures-equivalent contracts) for a 1 vol point "
                            "(1 percentage point) volatility increase."
                        ),
                    ),
                    "Vanna-V (change in Vega [$K/vol pt] per 1¢)": st.column_config.Column(
                        "Vanna-V (change in Vega [$K/vol pt] per 1¢)",
                        help=(
                            "Change in Vega ($K per vol point) for each 1¢/bu futures price move."
                        ),
                    ),
                }
                subtotal_rows = [
                    {"Underlying / tenor": group["label"], **group["subtotal"]}
                    for group in tenor_groups
                ]
                subtotal_rows.append({
                    "Underlying / tenor": "Total",
                    **tenor_df.loc["Total"].to_dict(),
                })
                subtotal_df = pd.DataFrame(subtotal_rows).set_index("Underlying / tenor")
                st.dataframe(
                    subtotal_df.style
                    .format(lambda v: f"{v:.2f}")
                    .map(_red_if_negative),
                    width="stretch",
                    height=39 + 32 * len(subtotal_df),
                    row_height=32,
                    column_config=tenor_column_config,
                )
                for group in tenor_groups:
                    with st.expander(
                        f"Show tenor details for {group['label']} ({len(group['details'])} rows)"
                    ):
                        st.dataframe(
                            group["details"].style
                            .format(lambda v: f"{v:.2f}")
                            .map(_red_if_negative),
                            width="stretch",
                            height=39 + 32 * len(group["details"]),
                            row_height=32,
                            column_config=tenor_column_config,
                        )
                _download_df_button(tenor_df, "Download tenor report CSV", "report_by_tenor.csv")

with tabs[1]:
    if tab_open[1]:
        st.subheader("Price Ladder")
        _prices_as_of_caption()
        _tab_help(
            "Recomputes P&L and Greeks across futures-price moves. Select an individual contract to shock "
            "only that underlying (every row, Theta and Rho included, covers only that contract's positions), "
            "or a commodity summary to apply each move in parallel across all of that "
            "commodity's contracts. Summary results include only that commodity's positions. Monetary "
            "values are shown in $K using the contract multiplier."
        )

        price_selection = _ladder_contract_selector("fs_price_ladder") if has_positions else None
        spot_inputs = st.columns([1, 1, 1, 5], gap="small")
        spot_low = spot_inputs[0].number_input("Low (¢)", step=5, key="spot_low")
        spot_high = spot_inputs[1].number_input("High (¢)", step=5, key="spot_high")
        spot_step = spot_inputs[2].number_input("Step (¢)", step=5, key="spot_step")

        if price_selection:
            is_commodity_summary = price_selection.startswith("__commodity_summary__:")
            if is_commodity_summary:
                commodity = price_selection.split(":", 1)[1]
                ladder = commodity_spot_ladder(
                    portfolio, market, commodity, low=spot_low, high=spot_high, step=spot_step,
                    with_theta_rho=True,
                )
                price_labels = {
                    key: value for key, value in PRICE_LADDER_LABELS.items()
                    if key != "Futures Price"
                }
            else:
                ladder = spot_ladder(
                    portfolio_for_contract(portfolio, price_selection), market,
                    contract=price_selection, low=spot_low, high=spot_high,
                    step=spot_step, with_theta_rho=True,
                )
                price_labels = PRICE_LADDER_LABELS
            ladder = _ladder_money_in_thousands(ladder, market)
            ladder = _transposed_ladder(
                ladder, "Spot Move (¢)", price_labels, _signed("¢"),
            )
            price_label = price_labels.get("Futures Price")
            _show_ladder(ladder, price_label)
            _download_df_button(ladder.round(3), "Download price ladder CSV", "price_ladder.csv")

            st.subheader("Compare Underlying Profiles")
            comparison_contracts = _ladder_selection_options(portfolio)
            comparison_commodities = [
                commodity for commodity in COMMODITIES
                if _commodity_summary_option(commodity) in comparison_contracts
            ]
            if comparison_commodities:
                compare_selectors = st.columns([1, 1, 5], gap="small")
                with compare_selectors[0]:
                    compare_commodity = st.selectbox(
                        "Commodity",
                        comparison_commodities,
                        key="price_compare_commodity",
                    )
                comparison_metrics = list(PRICE_COMPARISON_LABELS)
                with compare_selectors[1]:
                    compare_metric = st.selectbox(
                        "Measure",
                        comparison_metrics,
                        format_func=PRICE_COMPARISON_LABELS.get,
                        key="price_compare_metric",
                    )

                comparison_table = spot_ladder_by_underlying(
                    portfolio,
                    market,
                    compare_commodity,
                    compare_metric,
                    low=spot_low,
                    high=spot_high,
                    step=spot_step,
                )
                if compare_metric in {"Theta", "Rho", "Vega", "Volga", "Vanna-V"}:
                    comparison_table *= market.contract_multiplier / 1000
                comparison_table.loc["Total"] = (
                    comparison_table.sum(axis=0)
                    if compare_metric != "Futures Price"
                    else float("nan")
                )
                comparison_table.columns = [
                    _signed("¢")(move) for move in comparison_table.columns
                ]
                comparison_table.index.name = "Underlying"
                st.caption(
                    f"Each row shows {PRICE_COMPARISON_LABELS[compare_metric]} for positions on that "
                    "underlying, shocked against its own futures price. Total sums the selected measure "
                    "across underlyings; Futures Price has no meaningful total. Uses the same price moves above."
                )
                st.dataframe(
                    comparison_table.style
                    .format(
                        lambda value: "—" if pd.isna(value) else f"{value:.3f}"
                    )
                    .map(_red_if_negative),
                    width="stretch",
                    height=39 + 32 * len(comparison_table),
                    row_height=32,
                    column_config={
                        "_index": st.column_config.TextColumn("Underlying"),
                    },
                )
                _download_df_button(
                    comparison_table.round(3),
                    "Download underlying comparison CSV",
                    "price_ladder_by_underlying.csv",
                )

with tabs[2]:
    if tab_open[2]:
        st.subheader("Vol Ladder")
        _prices_as_of_caption()
        _tab_help(
            "Recomputes P&L and Greeks across volatility shifts. Select an individual contract to shift "
            "only its options (every row, Theta and Rho included, covers only that contract's positions), "
            "or a commodity summary to shift options across all of that commodity's "
            "contracts in parallel. Summary results include only that commodity's positions. Monetary "
            "values are shown in $K using the contract multiplier."
        )

        vol_selection = _ladder_contract_selector("fs_vol_ladder") if has_positions else None
        vol_inputs = st.columns([1, 1, 1, 5], gap="small")
        vol_low = vol_inputs[0].number_input("Low (pts)", step=1, key="vol_low")
        vol_high = vol_inputs[1].number_input("High (pts)", step=1, key="vol_high")
        vol_step = vol_inputs[2].number_input(
            "Step (pts)",
            min_value=0.1,
            step=0.1,
            format="%.1f",
            key="vol_step",
        )

        if vol_selection:
            if vol_selection.startswith("__commodity_summary__:"):
                commodity = vol_selection.split(":", 1)[1]
                vladder = commodity_vol_ladder(
                    portfolio, market, commodity, low=vol_low, high=vol_high, step=vol_step,
                    with_theta_rho=True,
                )
            else:
                vladder = vol_ladder(
                    portfolio_for_contract(portfolio, vol_selection), market,
                    contract=vol_selection, low=vol_low, high=vol_high, step=vol_step,
                    with_theta_rho=True,
                )
            vladder = _ladder_money_in_thousands(vladder, market)
            vladder = _transposed_ladder(
                vladder,
                "Vol Shift (pts)", VOL_LADDER_LABELS, _signed(" pts"),
            )
            _show_ladder(vladder)
            _download_df_button(vladder.round(3), "Download vol ladder CSV", "vol_ladder.csv")

            st.subheader("Compare Underlying Profiles")
            comparison_contracts = _ladder_selection_options(portfolio)
            comparison_commodities = [
                commodity for commodity in COMMODITIES
                if _commodity_summary_option(commodity) in comparison_contracts
            ]
            if comparison_commodities:
                compare_selectors = st.columns([1, 1, 5], gap="small")
                with compare_selectors[0]:
                    compare_commodity = st.selectbox(
                        "Commodity",
                        comparison_commodities,
                        key="vol_compare_commodity",
                    )
                with compare_selectors[1]:
                    compare_metric = st.selectbox(
                        "Measure",
                        list(VOL_COMPARISON_LABELS),
                        format_func=VOL_COMPARISON_LABELS.get,
                        key="vol_compare_metric",
                    )

                comparison_table = vol_ladder_by_underlying(
                    portfolio,
                    market,
                    compare_commodity,
                    compare_metric,
                    low=vol_low,
                    high=vol_high,
                    step=vol_step,
                )
                if compare_metric in {"Theta", "Rho", "Vega", "Volga", "Vanna-V"}:
                    comparison_table *= market.contract_multiplier / 1000
                comparison_table.loc["Total"] = comparison_table.sum(axis=0)
                comparison_table.columns = [
                    _signed(" pts")(shift) for shift in comparison_table.columns
                ]
                comparison_table.index.name = "Underlying"
                st.caption(
                    f"Each row shows {VOL_COMPARISON_LABELS[compare_metric]} for positions on that "
                    "underlying, shifted independently. Total sums the selected measure across "
                    "underlyings. Uses the same volatility shifts above."
                )
                st.dataframe(
                    comparison_table.style
                    .format(lambda value: f"{value:.3f}")
                    .map(_red_if_negative),
                    width="stretch",
                    height=39 + 32 * len(comparison_table),
                    row_height=32,
                    column_config={
                        "_index": st.column_config.TextColumn("Underlying"),
                    },
                )
                _download_df_button(
                    comparison_table.round(3),
                    "Download underlying comparison CSV",
                    "vol_ladder_by_underlying.csv",
                )

with tabs[3]:
    if tab_open[3]:
        st.subheader("Decay Ladder")
        _prices_as_of_caption()
        _tab_help(
            "Moves positions forward in calendar days with prices and vols held where they are, so you "
            "can see how P&L and Greeks change as options decay. An option that expires inside the horizon "
            "is exercised into futures if it is in the money at that point, and lapses worthless otherwise. "
            "Select an individual contract to decay only that contract's positions (every row, PnL included, "
            "covers just that contract), or a commodity summary to show only that "
            "commodity's positions with Greeks aggregated across its contracts. Monetary values are shown "
            "in $K using the contract multiplier."
        )

        decay_selection = _ladder_contract_selector("fs_decay_ladder") if has_positions else None
        decay_inputs = st.columns([1, 1, 6], gap="small")
        decay_horizon = decay_inputs[0].number_input(
            "Horizon (days)", min_value=1, step=1, key="decay_horizon"
        )
        decay_step = decay_inputs[1].number_input(
            "Step (days)", min_value=1, step=1, key="decay_step"
        )

        if decay_selection:
            if decay_selection.startswith("__commodity_summary__:"):
                commodity = decay_selection.split(":", 1)[1]
                dladder = commodity_decay_ladder(
                    portfolio, market, commodity, horizon=decay_horizon, step=decay_step
                )
            else:
                dladder = decay_ladder(
                    portfolio_for_contract(portfolio, decay_selection), market,
                    contract=decay_selection, horizon=decay_horizon, step=decay_step,
                )
            dladder = _ladder_money_in_thousands(dladder, market)
            dladder = _transposed_ladder(
                dladder,
                "Days Forward", DECAY_LADDER_LABELS, lambda d: f"{d}d",
            )
            _show_ladder(dladder)
            _download_df_button(dladder.round(3), "Download decay ladder CSV", "decay_ladder.csv")

            st.subheader("Compare Underlying Profiles")
            comparison_contracts = _ladder_selection_options(portfolio)
            comparison_commodities = [
                commodity for commodity in COMMODITIES
                if _commodity_summary_option(commodity) in comparison_contracts
            ]
            if comparison_commodities:
                compare_selectors = st.columns([1, 1, 5], gap="small")
                with compare_selectors[0]:
                    compare_commodity = st.selectbox(
                        "Commodity",
                        comparison_commodities,
                        key="decay_compare_commodity",
                    )
                with compare_selectors[1]:
                    compare_metric = st.selectbox(
                        "Measure",
                        list(DECAY_COMPARISON_LABELS),
                        format_func=DECAY_COMPARISON_LABELS.get,
                        key="decay_compare_metric",
                    )

                comparison_table = decay_ladder_by_underlying(
                    portfolio,
                    market,
                    compare_commodity,
                    compare_metric,
                    horizon=decay_horizon,
                    step=decay_step,
                )
                if compare_metric in {"Theta", "Rho", "Vega"}:
                    comparison_table *= market.contract_multiplier / 1000
                comparison_table.loc["Total"] = comparison_table.sum(axis=0)
                comparison_table.columns = [
                    f"{days}d" for days in comparison_table.columns
                ]
                comparison_table.index.name = "Underlying"
                st.caption(
                    f"Each row shows {DECAY_COMPARISON_LABELS[compare_metric]} for positions on that "
                    "underlying as time passes independently. Total sums the selected measure across "
                    "underlyings. Uses the same decay horizon and step above."
                )
                st.dataframe(
                    comparison_table.style
                    .format(lambda value: f"{value:.3f}")
                    .map(_red_if_negative),
                    width="stretch",
                    height=39 + 32 * len(comparison_table),
                    row_height=32,
                    column_config={
                        "_index": st.column_config.TextColumn("Underlying"),
                    },
                )
                _download_df_button(
                    comparison_table.round(3),
                    "Download underlying comparison CSV",
                    "decay_ladder_by_underlying.csv",
                )

with tabs[4]:
    if tab_open[4]:
        st.subheader("Spot x Vol Surface")
        _prices_as_of_caption()
        _tab_help(
            "A heatmap of P&L or a chosen Greek across price and vol at the same time, "
            "so combined moves are visible at a glance. A commodity summary shows only that "
            "commodity's positions, with parallel price and volatility moves across its contracts. "
            "Hover over a cell for its exact value."
        )

        surface_controls, surface_chart = st.columns([1, 4], gap="small")
        with surface_controls:
            surface_selection = _ladder_contract_selector("fs_surface") if has_positions else None
            metric = st.selectbox(
                "Metric", ["PnL", "Delta", "Gamma", "Vega", "Volga", "Vanna-D", "Vanna-V"], key="surface_metric"
            )

        if surface_selection:
            is_commodity_summary = surface_selection.startswith("__commodity_summary__:")
            surface_commodity = (
                surface_selection.split(":", 1)[1] if is_commodity_summary else None
            )
            surface_contract = None if is_commodity_summary else surface_selection
            with surface_chart:
                _render_surface(portfolio, market, surface_contract, metric, surface_commodity)

with tabs[5]:
    if tab_open[5]:
        st.subheader("Stress Ladders")
        _prices_as_of_caption()
        _tab_help(
            "Pushes one variable at a time (price, time or vol) by set amounts and shows how a Greek moves. "
            "It reveals risk that is invisible today but appears if the market moves, e.g. Gamma that is "
            "small now but spikes after a 20 cent drop."
        )
        st.caption("Delta/Gamma x {price, time, vol}, Vega/Theta x {price, time}")

        fs_contract = _contract_selector("fs_stress") if has_positions else None

        if fs_contract:
            _render_stress(portfolio, market, fs_contract)

with tabs[6]:
    if tab_open[6]:
        st.subheader("Strike Map")
        _prices_as_of_caption()
        _tab_help(
            "A grid of strikes (rows) against expiries (columns), showing where position size is concentrated. "
            "*quantity* sums raw contracts; *delta* weights each leg by its Delta, showing where directional "
            "risk sits. Structures are split into their legs and futures are excluded."
        )

        strike_controls, strike_chart = st.columns([1, 4], gap="small")
        strike_commodities = _strike_map_commodities(portfolio)
        with strike_controls:
            weight = st.radio("Weight", ["quantity", "delta"], horizontal=True, key="strike_weight")
            strike_commodity = (
                st.selectbox("Commodity", strike_commodities, key="strike_commodity")
                if strike_commodities else None
            )

        if has_positions:
            if not strike_commodity:
                st.info("No option legs yet -- Strike Map excludes futures, which have no strike.")
            else:
                grid = strike_map(
                    portfolio, market=market if weight == "delta" else None, weight=weight,
                    commodity=strike_commodity, fill_value=None,
                )
                with strike_chart:
                    st.altair_chart(charts.strike_map_chart(grid, weight), width="stretch")
                    st.caption("Higher strikes are at the top. Blank cells have no position.")

with tabs[7]:
    if tab_open[7]:
        st.subheader("Payoff Diagram")
        _prices_as_of_caption()
        _tab_help(
            "Profit/loss against the futures price, at chosen calendar days forward. A time step of 0 is today; "
            "larger steps show the position closer to expiry, keeping remaining time value. Calendar days "
            "are used, not trading days. The dashed grey line is the payoff at expiry (intrinsic value only). "
            "Hover to read every curve at a price; click a legend entry to highlight that curve (click the "
            "chart background to show all again). Dots mark where each curve crosses zero."
        )

        payoff_controls, payoff_chart = st.columns([1, 4], gap="small")
        with payoff_controls:
            fs_contract = _contract_selector("fs_payoff") if has_positions else None
            time_steps_str = st.text_input("Time steps (calendar days, comma-separated)", key="payoff_steps")
            payoff_range = float(
                st.number_input("Range (± %)", min_value=1, max_value=50, step=1, key="payoff_range")
            )
            time_steps, step_problems = _parse_time_steps(time_steps_str)
            for problem in step_problems:
                st.warning(problem)

        if fs_contract:
            with payoff_chart, st.spinner("Pricing payoff..."):
                _render_payoff(portfolio, market, fs_contract, time_steps, payoff_range)

with tabs[8]:
    if tab_open[8]:
        st.subheader("Breakevens")
        _prices_as_of_caption()
        _tab_help(
            "The futures prices at which the book's P&L, a chosen number of calendar days forward, crosses "
            "zero. The chart shows that P&L against the selected contract's price: green where the book makes "
            "money, red where it loses. Only the selected contract moves; every other contract stays at its "
            "current price.\n\n"
            "- **Exact** (solid) fully reprices the book that many days forward. Options that expire within "
            "the horizon are exercised if in the money, otherwise they lapse.\n"
            "- **Quadratic** (dashed) is the fast estimate from today's Delta, Gamma and Theta. It is drawn "
            "only within 10% of the price, where it is reliable. If the two differ, trust Exact, especially "
            "for butterflies and collars.\n\n"
            "The **gamma/theta breakeven** at the top is the size of daily move, in either direction, at "
            "which the contract's gamma P&L (½·Γ·move²) equals its one-day Theta, with Delta left out as if "
            "hedged: any bigger move favours gamma, any smaller move favours theta.\n\n"
            "The cards above the chart give the nearest breakeven on each side as a futures price, with the "
            "move from the current price in cents and the quadratic estimate below it. **Breakevens by "
            "contract** lays every contract out side by side: its gamma/theta breakeven, the vol that move "
            "implies (move × √365 / price), the ATM gamma/theta breakeven and a good/bad verdict, the market vols and its options' average Current Vol. Hover over the chart to "
            "read the P&L at any price. P&L is in \\$K using the contract multiplier.",
            formulas=[
                r"\Delta\,\Delta F + \tfrac{1}{2}\Gamma\,\Delta F^2 + \Theta \cdot \text{days} = 0",
                r"\Delta F = \frac{-\Delta \pm \sqrt{\Delta^2 - 2\Gamma\Theta \cdot \text{days}}}{\Gamma}",
                r"\text{Gamma/theta breakeven} = \sqrt{2\,|\Theta|\,/\,|\Gamma|}",
            ],
        )

        if has_positions:

            be_controls, be_chart, be_table = st.columns([1, 3, 2], gap="small")
            with be_controls:
                fs_contract = _contract_selector("fs_breakevens")
                be_days = int(st.number_input("Days forward", min_value=1, max_value=365, step=1, key="be_days"))
                be_range = float(st.number_input("Range (± ¢)", min_value=5, max_value=300, step=5, key="be_range"))

            if fs_contract:
                with be_chart, st.spinner("Pricing breakevens..."):
                    _render_breakevens(portfolio, market, fs_contract, be_days, be_range)

            with be_table:
                st.markdown("**Breakevens by contract**")
                with st.spinner("Pricing breakevens by contract..."):
                    st.dataframe(_breakeven_by_contract(portfolio, market, fs_contract), width="content")
                st.caption(
                    "Selected contract first (shaded). **ATM gamma/theta breakeven**: the same "
                    "√(2·|Θ|/|Γ|) for an at-the-money straddle on the standard option month at the ATM IV, "
                    "the daily move the market prices in. **Verdict**: long gamma is good when your "
                    "breakeven is smaller than the ATM one, short gamma when it is bigger. Breakeven vol = "
                    "move × √365 / price. **ATM IV** is the ATM column of the contract's standard option "
                    "month (H → March, never a serial); **Market vol at your strikes** reads the IV table at each option's own strike "
                    "(its delta, between the two table points around it), weighted like Current Vol. -- "
                    "when the table has no value there: no option month, a blank ATM cell, a blank "
                    "neighbouring point or a strike past the 5-delta ends. Nothing is filled in."
                )

with tabs[9]:
    if tab_open[9]:
        st.subheader("Position Analysis")
        _prices_as_of_caption()
        _tab_help(
            "Inspect the Greeks for one netted risk instrument in the active portfolio. "
            "Filter by commodity and tenor, then choose a position. **Net Position** uses "
            "the signed net quantity in the portfolio; **Incremental** shows the Greeks for "
            "a manually selected signed contract quantity (default 1). Both use the current "
            "market inputs and the same Greek units as the summary."
        )

        if not _position_analysis_groups:
            st.info("Add active positions to analyze their Greeks.")
        else:
            available_commodities = [
                commodity for commodity in COMMODITIES
                if commodity in _position_analysis_commodities
            ]
            controls = st.columns([1, 1.6, 2, 1.5], gap="small")
            with controls[0]:
                selected_commodity = st.selectbox(
                    "Commodity",
                    available_commodities,
                    key="position_analysis_commodity",
                )

            commodity_tenors = [
                group for group in _position_analysis_groups
                if group["commodity"] == selected_commodity
            ]
            tenor_options = [group["label"] for group in commodity_tenors]
            if st.session_state.get("position_analysis_tenor") not in tenor_options:
                st.session_state.pop("position_analysis_tenor", None)
            with controls[1]:
                selected_tenor = st.selectbox(
                    "Tenor",
                    tenor_options,
                    key="position_analysis_tenor",
                )

            selected_tenor_group = next(
                group for group in commodity_tenors
                if group["label"] == selected_tenor
            )
            position_options = [
                position["label"]
                for position in selected_tenor_group["positions"]
            ]
            if st.session_state.get("position_analysis_position") not in position_options:
                st.session_state.pop("position_analysis_position", None)
            with controls[2]:
                selected_position_label = st.selectbox(
                    "Position",
                    position_options,
                    key="position_analysis_position",
                )
            selected_position = next(
                position for position in selected_tenor_group["positions"]
                if position["label"] == selected_position_label
            )

            with controls[3]:
                greek_scale = st.segmented_control(
                    "Greek scale",
                    ["Net Position", "Incremental"],
                    key="position_analysis_mode",
                    width="stretch",
                )
                if greek_scale == "Incremental":
                    incremental_quantity = int(st.number_input(
                        "Incremental quantity",
                        help=(
                            "Positive values represent long contracts; negative values "
                            "represent short contracts."
                        ),
                        step=1,
                        format="%d",
                        key="position_analysis_quantity",
                    ))

            if greek_scale == "Incremental":
                analysis_portfolio = copy.deepcopy(
                    selected_position["unit_portfolio"]
                )
                analysis_portfolio.positions[0].quantity = incremental_quantity
                scale_description = f"incremental quantity {incremental_quantity}"
            else:
                analysis_portfolio = selected_position["portfolio"]
                scale_description = (
                    f"net quantity {selected_position['quantity']:g}"
                )

            st.caption(
                f"{selected_position['label']} — {scale_description}. "
                "Incremental option Greeks use the absolute-quantity-weighted "
                "Current Vol when the netted position contains mixed volatilities."
            )
            greek_report = GreekEngine.report_dollars(
                analysis_portfolio,
                market,
                contract=selected_tenor_group["contract"],
            )
            greek_df = pd.DataFrame([greek_report], index=[greek_scale])
            st.dataframe(
                greek_df.style
                .format(lambda value: f"{value:.2f}")
                .map(_red_if_negative),
                width="stretch",
                height=75,
            )
