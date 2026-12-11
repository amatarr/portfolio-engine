# Vol Calculator

Futures + American-option portfolio risk engine (QuantLib-based Greeks, scenario ladders, multi-leg
structures, breakevens, payoff diagrams) with a Streamlit UI.

## Local setup

```
python -m venv .venv
.venv\Scripts\pip install -e .
.venv\Scripts\python -m streamlit run app.py
```

## App access

`app.py` is gated behind a password read from Streamlit secrets (`app_password`). Locally, create
`.streamlit/secrets.toml` (already gitignored):

```
app_password = "your-password-here"
```

On Streamlit Community Cloud, set the same key under the app's Settings > Secrets instead of committing
a secrets file.
The login is presented in a centered card with a high-contrast password field and submit button.
Submitting the password form with either the Enter key or the button attempts authentication.

Monetary values in the Greek summary, analysis ladders (including their CSV downloads), surface,
stress charts, and payoff chart are displayed in thousands of dollars ($K), using the configured
contract multiplier. The Tenor and ladder headers include each measure's units:

- Delta is expressed as futures-equivalent contracts; Gamma is the change in Delta per 1¢/bu price move.
- Vega is $K per 1 volatility point (1 percentage point); Volga is $K per volatility point squared.
- Theta is $K per day; Rho is approximate $K per 0.1 percentage point (10 basis point) rate move.
- Rho uses a central 1-basis-point rate bump to estimate sensitivity, then scales that result to a 10-basis-point move.
- Vanna-D is the change in Delta per volatility point; Vanna-V is the change in Vega ($K per
  volatility point) per 1¢/bu price move.

The Greek Summary by Tenor shows a subtotal for each underlying futures contract, aggregating its
future and all options that reference it even when an option's listed month differs. Expand a
contract group to see the individual futures and option-expiry rows. Its column headers include units
and provide tooltips explaining each sensitivity and how the selected commodity affects the calculation
scope.

## Users and saved portfolios

Pick your name in **User** at the top of the app (Anthony, Brad or Marc; **Other...** opens a box to type any other name). It is kept in the URL as `?user=...`. Each user's
portfolio is then autosaved online in Supabase under that name, so users no longer share one book and
it survives redeploys. **Manage Portfolio > Saved portfolios** saves named copies, lists them (yours,
or everyone's), and loads or deletes them. Without a user name, or if Supabase is unreachable, the app
falls back to the local `_autosave_portfolio.csv`.
Edits after a load go to the autosave only; the named save changes only when you save under its name
again. Loading a save fills its name into the Save box, and saving over a name that already exists asks
to confirm first. Above Current Positions, **Portfolio:** names the book on screen: the saved portfolio
and its owner, the uploaded CSV or Daily Prop file, or "New (unsaved)" after Clear, with an "edited
since loaded" badge once positions change. The name is kept in the URL (`?book=...`) so a refresh keeps
it.
Downloading under **Manage Portfolio** names the file `<saved portfolio name>_YYYY-MM-DD.csv`.
Unnamed books and uploaded-but-unsaved files use `Portfolio_YYYY-MM-DD.csv`; the date uses the app
user's local timezone when available.

One-time setup: run `supabase_saved_portfolios.sql` in the Supabase dashboard (SQL Editor). The app
uses the existing `supabase_url` / `supabase_anon_key` secrets.

## Live quotes

`Start Live Quotes.bat` runs `push_quotes_supabase.py` on the machine with Excel and CQGXL. It reads
the CQGXL prices on `NEW_Live_Quotes_prototype.xls` (sheet Quotes, named blocks `Watchlist_Corn`,
`Watchlist_Soybean`, `Watchlist_Wheat`) every 5 seconds and pushes them to the Supabase `Quotes`
table, which the app reads. The watchlist maintains itself: at start-up and each new day the pusher
writes the next 6 listed contracts per commodity that are still trading (a contract stays until its
last trading day, the business day before the 15th), so expired months drop off and the next month is
added. The workbook is created if it is missing; the pusher needs `xlwings` installed locally.
The name typed next to **Pushed by** (cell E1 of the Quotes sheet) is sent with every price and shown
on the site as **Live Quotes (name)**, using the name on the newest prices. It needs a one-time
`alter table "Quotes" add column if not exists source text;` in the Supabase SQL Editor; until then
prices are pushed without the name. When more than one machine pushes, Brad's rows win: a row he
pushed in the last 30 seconds is not overwritten by anyone else, so the others only take over when he
stops (`PRIORITY_SOURCES` in the pusher).
`py push_quotes_supabase.py --dry-run --once --today 2026-12-15` rolls and reads the watchlist for a
chosen date without touching Supabase. The app ignores rows whose contract isn't a contract code, and
hides quotes for contracts past their last trading day, but still uses the last one to price a
position held on such a contract.

## Market implied vol (IV-by-delta tables)

The same Quotes sheet holds a **Corn IV Feed** and a **Soybean IV Feed** table: one row per option month
(`C_2027_01` = corn January 2027 options), one column per delta node (5P … 45P, ATM, 45C … 5C), linked
to Brad's `Corn_Vol` / `Soybean_Vol` workbooks (LSEG mid IVs). The pusher reads them every cycle and
pushes them to the Supabase `VolSurface` table (one-time setup: `supabase_vol_surface.sql`) and to
`_vol_surface_snapshot.json`, which the app reads locally when that table doesn't exist yet. The values
are only reliable while the market is open. Wheat has no table yet.

In the app (`vol_calculator/vol_surface.py`) each option month is mapped to its futures (serial months to
the next listed one: corn Jan/Feb → March). **ATM IV** in the Live Quotes box and in Breakevens by
contract is the ATM cell of the contract's standard option month, the one with its own month letter
(ZCH27 → March options, ZSK27 → May), never a serial; -- once that month has expired or its ATM cell is
blank (e.g. ZCZ26 after the Dec options expire), with no fallback. The ATM gamma/theta breakeven uses the
same month. The IV at an
option's own strike is read by delta: every node is placed on the call-delta axis (a 25-delta put at
0.75, ATM at 0.50), and the strike's vol is found between the two neighbouring nodes around its Black-76
call delta, solving vol and delta together. Nothing is filled in that the table doesn't have: a blank
ATM cell, a strike next to a blank cell or past the 5-delta ends, and empty months all show --. **Vol
smile** under the quotes box plots the table as it is, delta on the x axis (5P … ATM … 5C) and one line
per chosen option month, with blank cells left as gaps, and lists the numbers underneath. Option
expiries skip CBOT holidays that fall on a Friday (e.g. the Jan 2027 serial expires Thu 24 Dec).
If Streamlit retains an older imported charts module after an update, the app reloads it when the
vol-smile chart function is missing; if it is still unavailable, startup reports the module path.

## Portfolio screen

The Market panel shows compact quote tables for the available commodities. Portfolio management
actions (clear, upload, import, and download) are grouped under the collapsed **Manage Portfolio**
section to keep the Add Leg form and position data visible. The Add Leg form labels the position size
as **Quantity**; its Underlying field is read-only (always the live price). Current Positions show a
grouped summary with expandable lot details; short quantities are red in the detail tables. Quantity,
Entry Price, Reference Price, and Current Vol edits are autosaved and refresh analysis views.
Reference Price is the underlying price captured when an option is added;
it remains static unless edited and is blank for futures. Entry Vol is captured when an option is added
and remains as a read-only reference; Current Vol is manually editable and used to calculate TheoV and
Greeks. Existing portfolios without an entry-volatility
record use their saved volatility as the initial reference. The quote feed supplies futures prices,
not option volatility, and futures have no option volatility. Underlying Price edits update
the market price shared by every position on that contract and remain in effect until that contract's
live quote changes. For structures, quantity and Entry Price edits apply to the selected leg.
Underlying Price is shared by underlying futures contract; removing any selected structure leg
removes the full structure.
Current Positions now starts with a compact summary grouped by risk instrument: futures by contract,
and options by underlying contract, call/put, strike, and expiry. Summary quantities are net; Entry
Price, Reference Price, Entry Vol, and TheoV are absolute-quantity-weighted averages for context.
Each summary row has an inline expand/collapse control; its editable lot table appears directly below
that row. Within each commodity, summary rows sort by numeric Expiry (d), ascending, then by
Strike ascending for options; futures without a strike follow options at the same expiry. Expired
positions appear first and positions without a defined expiry appear last. This uses native
Streamlit columns rather than a dedicated tree-grid component, so the summary rows do not have
interactive column sorting or resizing.
Summary section and row keys are unique per commodity, allowing multiple commodity sections to render
without Streamlit duplicate-element-key errors.
The positions section is centered and capped at 1600 pixels wide, with compact gaps between summary
columns; Expiry, Entry Vol, Current Vol, and Trade Count values are centered below their headers.
Current Vol edits in the detail table apply to every matching option lot, while Greek calculations
continue to use the underlying positions. Legacy lots with different Current Vol values are marked
"Mixed" in the summary until edited to a shared value.
Strike and Expiry (d) display with no decimals; Entry Price, Reference Price, TheoV, and
Underlying Price display with two decimals, while Entry Vol (%) and Current Vol (%) display with two
decimals. The table
lot detail also includes a First Notice column for futures (CBOT: last business day of the month before delivery). Futures show Expiry (d) as days to the CBOT last trading day (the business day before the 15th
of the contract month). Expired options are left out of the analysis tabs. A Calendar Spread can put its far leg on a later
contract of the same commodity (e.g. Dec against Mar), each leg priced off its own underlying,
with an optional far strike. Long 1 calendar means buy near, sell far. In Add Leg, structures show one line per leg, each with its own Entry
Price; left blank, it is filled with that leg's TheoV when the structure is added.
It refreshes every 10 seconds with live prices (Underlying Price, TheoV). Option expiries are stored
as dates, so Expiry (d) counts down daily; expired options are greyed out until removed. Expiry values
are rendered as text in the editable table so numeric day counts and the "Expired" label work
consistently across Pandas versions. Remove selections are retained across table refreshes until
positions are removed or the portfolio is cleared or replaced. The Remove column is the rightmost
column in Current Positions. The positions editor refreshes when
an underlying price changes so incoming quotes appear correctly. Temporary quantity-edit diagnostics
write `POSITION_EDITOR_EVENT` and `POSITION_QUANTITY_COMPARE` (editor values versus stored position
quantity), `POSITION_QUANTITY_UPDATE`, `POSITION_QUANTITY_ASSIGNED`, and `PORTFOLIO_AUTOSAVE_*`
messages to the app logs; remove this instrumentation after the quantity revert issue is diagnosed.
Each detail editor stays stable across quantity edits and refreshes when a removal selection, Current
Vol, or underlying price changes so its shared selection and live quote values stay in sync.

Analysis tabs compute only when opened, using the latest prices ("Prices as of" caption). **Greek Summary by Tenor** shows current Greeks by underlying contract, expandable futures and
option tenors, and a total row. It uses each option's editable Current Vol and current underlying price.
Use the refresh button next to the commodity selector to fetch fresh live quotes and recalculate the summary.
**Position Analysis** narrows the active portfolio by commodity, tenor, and netted risk instrument. Its
**Net Position** mode shows the selected instrument's Greeks at its signed net quantity; **Incremental**
shows the Greeks at a manually entered signed integer contract quantity (default 1), using the same market
inputs. For grouped option lots with different Current Vol values, Incremental uses their
absolute-quantity-weighted volatility. In the Position selector, futures appear first, followed by options
in ascending strike order.
The Payoff Diagram defaults to a -10% to +10% futures-price range in 2-percentage-point increments.
The **Price Ladder**,
**Vol Ladder** and **Decay Ladder**
each have their own tab, transposed (moves as columns, metrics as rows with units); PnL and Portfolio
Value are omitted, and negative Greeks are red. Each ladder selector offers a commodity summary
as well as individual underlying contracts. A commodity summary isolates that commodity's
positions and applies price or volatility shocks in parallel across its contracts; the decay
summary advances only that commodity's positions through time. Selecting an individual contract
limits each displayed ladder metric to that contract's positions, so it matches that contract's row
in the comparison table. Price Ladder defaults are -20¢ to +20¢ in 2¢ steps, Vol Ladder
defaults are -5 to +5 vol points in 1-point steps (with step sizes adjustable to 0.1 points), and
Decay Ladder defaults to a 30-day horizon in 2-day steps. All values remain adjustable. Each ladder
includes an underlying comparison table with
one row per active contract, selectable commodity and measure (excluding PnL and Portfolio Value),
and columns matching the ladder's scenario controls. A Total row sums the selected measure across
underlyings; Futures Price in the Price Ladder has no meaningful total. Options expiring during
decay are exercised if in the money, otherwise they lapse. The same rule applies everywhere the
book is moved forward in time (Theta, Stress charts against Days Forward, Payoff time steps, and the
Breakevens horizon), so an option's last-day Theta is its real final decay and daily Thetas add up
to the Decay Ladder's P&L.

The **Breakevens** tab charts the book's P&L a chosen number of days forward (default 1) against the
selected contract's price, with the exact repriced curve, the quadratic Delta/Gamma/Theta estimate
(drawn within 10% of the price), green/red profit and loss shading, and every zero crossing marked.
Hover to read the P&L at any price. A row of cards above the chart gives the **gamma/theta breakeven**
(the daily move in ¢/bu, √(2·|Θ|/|Γ|) using the contract's own Gamma and Theta with Delta left out: any
bigger move favours gamma, any smaller move favours theta) and the nearest exact breakeven on each side
as a price and a move in cents, with the quadratic estimate underneath; the chart range (default ±30¢)
widens to include them. **Breakevens by contract** sits beside the chart, one column per contract with
the selected one first and shaded: futures price, long/short gamma, gamma/theta breakeven, the
**ATM gamma/theta breakeven** (the same √(2·|Θ|/|Γ|) for an at-the-money straddle on the nearest
option month at the ATM IV, priced with the app's pricer), a green/red **verdict** (long gamma is good
when your breakeven is smaller than the ATM one, short gamma when it is bigger), the breakeven vol it implies
(move × √365 / price), the market ATM IV, the **market vol at your strikes** (the IV table read at each
option's strike, weighted by |quantity| like Current Vol; -- if any option's strike has no value) and the options' average Current Vol (see
Market implied vol); -- where there is no IV for that contract.

All analysis charts are interactive (Altair, built in `vol_calculator/charts.py`). Hover readouts run in the browser without rerunning the app.
**Payoff** draws each time step and the at-expiry payoff (dashed grey) over a ±% range (default 10%),
marks each curve's zero crossings, lists the nearest ones in a table (T+0d's zero at today's price is
left out: P&L is measured from the book's current value, so it is always 0 there), and lets you click a legend entry
to highlight a curve; invalid time steps show a warning. **Surface** is a heatmap with higher prices at
the top and today's cell outlined. **Strike Map** shows one commodity at a time, higher strikes on top,
with blank cells where there is no position. **Stress** shows one chart per Greek and stressed variable,
with today's unstressed point ringed.
The **Surface** view also offers a commodity summary, showing only that commodity's positions with
price and volatility moves applied in parallel across its contracts.

## Project layout

- `vol_calculator/` -- the core package (pricing, Greeks, scenarios, structures, charts, CSV I/O).
- `app.py` -- the Streamlit UI, a thin layer over `vol_calculator`.
- `push_quotes_supabase.py` / `Start Live Quotes.bat` -- the live quote pusher (see Live quotes).
- `supabase_vol_surface.sql` -- one-time setup of the `VolSurface` table (see Market implied vol).
