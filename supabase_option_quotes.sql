-- One-time setup for the LSEG option feed (push_option_quotes.py -> app).
-- Run in the Supabase dashboard: SQL Editor > New query > Run.
-- The pusher writes with the service key; the app only reads (anon key).

create table if not exists public."OptionQuotes" (
    code        text primary key,      -- LSEG option code, e.g. /C450A27
    commodity   text,
    chain       text,                  -- option chain, e.g. 0#/CF27+
    strike      double precision,
    kind        text,                  -- call / put
    bid         double precision,
    ask         double precision,
    last        double precision,
    close       double precision,
    fut_code    text,                  -- the chain's futures, e.g. /CH27 (same snapshot)
    fut_bid     double precision,
    fut_ask     double precision,
    fut_last    double precision,
    updated_at  timestamptz,
    source      text
);

alter table public."OptionQuotes" enable row level security;

drop policy if exists "app can read option quotes" on public."OptionQuotes";
create policy "app can read option quotes"
    on public."OptionQuotes" for select
    using (true);
