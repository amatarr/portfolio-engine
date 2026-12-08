-- One-time setup for the IV-by-delta surface (push_quotes_supabase.py -> app).
-- Run in the Supabase dashboard: SQL Editor > New query > Run.
-- The pusher writes with the service key; the app only reads (anon key).

create table if not exists public."VolSurface" (
    option_month text primary key,     -- e.g. C_2027_01 = corn January 2027 options
    commodity    text,
    ivs          jsonb,                -- {"5P": 0.146, ..., "ATM": 0.147, ..., "5C": 0.162}
    updated_at   timestamptz,
    source       text                  -- the "Pushed by" name
);

alter table public."VolSurface" enable row level security;

drop policy if exists "app can read vol surface" on public."VolSurface";
create policy "app can read vol surface"
    on public."VolSurface" for select
    using (true);

-- The old LSEG option-price feed is retired. To remove its table too,
-- run this line on its own:
-- drop table if exists public."OptionQuotes";
