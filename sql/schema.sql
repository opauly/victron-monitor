-- ============================================================
-- Victron Monitor — Supabase Schema
-- Project: paulyco-victron
-- ============================================================
-- Run this entire file in the Supabase SQL Editor to set up
-- all tables, indexes, and RLS policies from scratch.
-- ============================================================


-- ────────────────────────────────────────────────────────────
-- 1. SITES
-- Master table — one row per monitored installation.
-- Must be populated before any data flows in.
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS sites (
    site_id             text PRIMARY KEY,
    name                text NOT NULL,
    timezone            text NOT NULL DEFAULT 'America/Costa_Rica',
    utc_offset_hours    int  NOT NULL DEFAULT -6,
    pv_kwp              numeric(8,2),
    battery_usable_kwh  numeric(8,2),
    report_language     text NOT NULL DEFAULT 'en',
    created_at          timestamptz NOT NULL DEFAULT now()
);

ALTER TABLE sites ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon select" ON sites FOR SELECT TO anon USING (true);
CREATE POLICY "allow anon insert" ON sites FOR INSERT TO anon WITH CHECK (true);


-- ────────────────────────────────────────────────────────────
-- 2. ENERGY DAILY
-- One row per site per day — the primary daily summary.
-- dump_type: AUTO (23:55 cron) | MANUAL | TEST
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS energy_daily (
    id                      bigserial PRIMARY KEY,
    site_id                 text        NOT NULL REFERENCES sites(site_id),
    date                    date        NOT NULL,
    dump_type               text        NOT NULL DEFAULT 'AUTO',

    -- Energy (kWh)
    pv_kwh                  numeric(10,3),
    grid_kwh                numeric(10,3),
    load_kwh                numeric(10,3),
    battery_charge_kwh      numeric(10,3),
    battery_discharge_kwh   numeric(10,3),

    -- State of Charge (%)
    min_soc                 numeric(5,1),
    max_soc                 numeric(5,1),
    avg_soc                 numeric(5,1),

    -- Outages
    outage_count            int,
    outage_minutes          numeric(8,1),

    -- Battery health
    min_voltage             numeric(6,2),
    max_voltage             numeric(6,2),
    min_temperature         numeric(5,1),
    max_temperature         numeric(5,1),
    avg_temperature         numeric(5,1),

    -- PV yield per MPPT string controller
    pv_yield_kwh_sc0        numeric(10,3),
    pv_yield_kwh_sc1        numeric(10,3),
    pv_yield_kwh_mppt       numeric(10,3),

    -- Float detection
    battery_reached_float   boolean     NOT NULL DEFAULT false,

    -- Grid quality
    min_grid_freq           numeric(6,2),
    max_grid_freq           numeric(6,2),
    min_grid_v_l1           numeric(6,1),
    max_grid_v_l1           numeric(6,1),
    min_grid_v_l2           numeric(6,1),
    max_grid_v_l2           numeric(6,1),
    grid_data_available     boolean     NOT NULL DEFAULT true,

    -- System specs snapshot at time of insert
    pv_kwp_snapshot         numeric(8,2),
    battery_kwh_snapshot    numeric(8,2),

    inserted_at             timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX energy_daily_site_date ON energy_daily (site_id, date DESC);

ALTER TABLE energy_daily ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon insert" ON energy_daily FOR INSERT TO anon WITH CHECK (true);
CREATE POLICY "allow anon select" ON energy_daily FOR SELECT TO anon USING (true);


-- ────────────────────────────────────────────────────────────
-- 3. MPPT SNAPSHOTS
-- 15-minute JSONB snapshots of per-tracker MPPT data.
-- data: { controllers: [ { instance, name, trackers: [...] } ] }
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS mppt_snapshots (
    id          bigserial   PRIMARY KEY,
    site_id     text        NOT NULL REFERENCES sites(site_id),
    timestamp   timestamptz NOT NULL DEFAULT now(),
    data        jsonb       NOT NULL
);

CREATE INDEX mppt_snapshots_site_ts ON mppt_snapshots (site_id, timestamp DESC);

ALTER TABLE mppt_snapshots ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon insert" ON mppt_snapshots FOR INSERT TO anon WITH CHECK (true);
CREATE POLICY "allow anon select" ON mppt_snapshots FOR SELECT TO anon USING (true);


-- ────────────────────────────────────────────────────────────
-- 4. ALARM EVENTS
-- Individual alarm state changes (WARNING / CLEARED).
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS alarm_events (
    id          bigserial   PRIMARY KEY,
    site_id     text        NOT NULL REFERENCES sites(site_id),
    alarm       text        NOT NULL,
    severity    text,
    source      text,
    timestamp   timestamptz NOT NULL DEFAULT now()
);

CREATE INDEX alarm_events_site_ts ON alarm_events (site_id, timestamp DESC);

ALTER TABLE alarm_events ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon insert" ON alarm_events FOR INSERT TO anon WITH CHECK (true);
CREATE POLICY "allow anon select" ON alarm_events FOR SELECT TO anon USING (true);


-- ────────────────────────────────────────────────────────────
-- 5. GRID EVENTS
-- Grid lost / grid restored transitions.
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS grid_events (
    id                  bigserial   PRIMARY KEY,
    site_id             text        NOT NULL REFERENCES sites(site_id),
    event               text        NOT NULL,
    previous_state      text,
    new_state           text,
    timestamp           timestamptz NOT NULL DEFAULT now(),
    duration_minutes    numeric(8,1)
);

CREATE INDEX grid_events_site_ts ON grid_events (site_id, timestamp DESC);

ALTER TABLE grid_events ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon insert" ON grid_events FOR INSERT TO anon WITH CHECK (true);
CREATE POLICY "allow anon select" ON grid_events FOR SELECT TO anon USING (true);


-- ────────────────────────────────────────────────────────────
-- 6. AC INPUT EVENTS
-- AC input source transitions (grid / generator / none).
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS ac_input_events (
    id                  bigserial   PRIMARY KEY,
    site_id             text        NOT NULL REFERENCES sites(site_id),
    event               text        NOT NULL,
    source              text,
    previous_state      text,
    new_state           text,
    timestamp           timestamptz NOT NULL DEFAULT now(),
    duration_minutes    numeric(8,1)
);

CREATE INDEX ac_input_events_site_ts ON ac_input_events (site_id, timestamp DESC);

ALTER TABLE ac_input_events ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon insert" ON ac_input_events FOR INSERT TO anon WITH CHECK (true);
CREATE POLICY "allow anon select" ON ac_input_events FOR SELECT TO anon USING (true);


-- ────────────────────────────────────────────────────────────
-- 7. FLOW LOGS
-- Persistent diagnostic log from Node-RED.
-- Events: HTTP_RESPONSE, ACCUMULATOR_RESET
-- Level:  info | warn | error
-- ────────────────────────────────────────────────────────────
CREATE TABLE IF NOT EXISTS flow_logs (
    id          bigserial   PRIMARY KEY,
    site_id     text        NOT NULL,
    ts          timestamptz NOT NULL DEFAULT now(),
    event       text        NOT NULL,
    level       text        NOT NULL DEFAULT 'info',
    data        jsonb
);

CREATE INDEX flow_logs_site_ts ON flow_logs (site_id, ts DESC);

ALTER TABLE flow_logs ENABLE ROW LEVEL SECURITY;
CREATE POLICY "allow anon insert" ON flow_logs FOR INSERT TO anon WITH CHECK (true);
CREATE POLICY "allow anon select" ON flow_logs FOR SELECT TO anon USING (true);


-- ────────────────────────────────────────────────────────────
-- SEED: insert your first site
-- Replace values to match your Project Config node
-- ────────────────────────────────────────────────────────────
-- INSERT INTO sites (site_id, name, timezone, utc_offset_hours, pv_kwp, battery_usable_kwh, report_language)
-- VALUES ('vista-atenas-lp-m3', 'Vista Atenas LP M3', 'America/Costa_Rica', -6, 19.36, 41.04, 'en');
