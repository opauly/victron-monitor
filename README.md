# Victron Monitor

Professional-grade fleet monitoring for Victron Energy systems.  
Built by **Pauly y Compañía** — designed to scale across multiple client sites as a paid subscription service.

---

## Architecture

```
Cerbo GX (Node-RED)
    │
    ├── POST daily summary, alarms, grid events → Google Apps Script Web App
    │       └── Writes to Google Sheets (DailySummary, AlarmEvents, GridLost, ACInput)
    │           └── Generates weekly HTML-to-PDF report via Claude API
    │
    └── POST energy data, events, snapshots, logs → Supabase (PostgreSQL)
            ├── energy_daily       — daily accumulated energy + health metrics
            ├── mppt_snapshots     — 15-min per-tracker MPPT JSONB snapshots
            ├── alarm_events       — alarm state changes
            ├── grid_events        — grid lost/restored transitions
            ├── ac_input_events    — AC input source transitions
            └── flow_logs          — persistent Node-RED diagnostic log
```

---

## Stack

| Layer | Technology |
|---|---|
| Device | Victron Cerbo GX (Venus OS) |
| Flow engine | Node-RED |
| Inverter | Victron Quattro |
| Solar | Victron MPPT charge controllers |
| Battery | Pylontech |
| Reporting | Google Apps Script Web App |
| Database | Supabase (PostgreSQL) |
| AI narrative | Anthropic Claude API |

---

## Repository Structure

```
victron-monitor/
├── node-red/
│   └── victron_monitor_v1p4.json     # Node-RED flow export
├── apps-script/
│   └── Victron_Events_App_Script_v1p4.js  # Google Apps Script web app
├── sql/
│   └── schema.sql                    # Full Supabase schema + RLS policies
└── docs/
    └── onboarding.md                 # How to onboard a new site
```

---

## Onboarding a New Site

See `docs/onboarding.md` for full steps. Summary:

1. Import `node-red/victron_monitor_v1p4.json` to the site's Cerbo GX
2. Edit the `Project Config` node — update `site`, `siteId`, `appScriptUrl`, `supabaseUrl`, `supabaseAnonKey`, `batteryUsableKWh`, `pvKwp`, `utcOffsetHours`, `mpptControllers`
3. Re-select measurements on all Victron input nodes (~49 nodes — measurement selections are not preserved in JSON export)
4. Insert a row into the `sites` table in Supabase
5. Deploy — Modified Flows

---

## Key Design Principles

- **Generic by design** — editing one `Project Config` node + inserting one SQL row onboards a new site
- **No full re-imports** — changes are applied via Node-RED UI (Modified Nodes deploy) to preserve flow context and Victron input node measurement selections
- **Accumulator continuity** — `energyData` in flow context accumulates power integration all day; only resets on successful AUTO daily summary POST (`_isDailySummary=true`)
- **PV yield resilience** — MPPT `Yield Today` resets to 0 at sunset; `lastPvYield` in flow context tracks the daily peak and serves as fallback at 23:55
- **Non-destructive manual injects** — `_isManual=true` flag prevents accumulator reset during diagnostic testing
- **Persistent diagnostics** — `flow_logs` table captures every HTTP response and accumulator reset with exact timestamps

---

## Deploy Modes

| Mode | Use when | Effect on flow context |
|---|---|---|
| Modified Nodes | Editing existing function node code | Preserved ✅ |
| Modified Flows | Adding new nodes or wires | **Wiped** ⚠️ |
| Full | Full re-import | **Wiped** ⚠️ |

---

## Supabase Setup

Run `sql/schema.sql` in the Supabase SQL Editor. Then seed your first site:

```sql
INSERT INTO sites (site_id, name, timezone, utc_offset_hours, pv_kwp, battery_usable_kwh, report_language)
VALUES ('your-site-id', 'Your Site Name', 'America/Costa_Rica', -6, 19.36, 41.04, 'en');
```

---

## Google Apps Script

Deploy `apps-script/Victron_Events_App_Script_v1p4.js` as a Web App:
- Execute as: **Me**
- Who has access: **Anyone**
- Always deploy via **Manage deployments → pencil icon → New version** to preserve the URL

---

## Diagnostic Queries

```sql
-- Today's flow log
SELECT ts, event, level, data
FROM flow_logs
WHERE site_id = 'your-site-id'
  AND ts > now() - interval '24 hours'
ORDER BY ts ASC;

-- Daily summary history
SELECT date, dump_type, pv_kwh, load_kwh, battery_reached_float, pv_yield_kwh_mppt
FROM energy_daily
WHERE site_id = 'your-site-id'
ORDER BY date DESC
LIMIT 30;

-- Recent alarms
SELECT timestamp, alarm, severity
FROM alarm_events
WHERE site_id = 'your-site-id'
ORDER BY timestamp DESC
LIMIT 50;
```
