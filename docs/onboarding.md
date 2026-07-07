# Onboarding a New Site

## Prerequisites

- Victron Cerbo GX with Node-RED installed (Venus OS)
- Supabase project with schema already deployed (`sql/schema.sql`)
- Google Apps Script Web App deployed and URL available
- Anthropic API key (for weekly report narrative generation)

---

## Step 1 — Supabase: insert the site row

```sql
INSERT INTO sites (site_id, name, timezone, utc_offset_hours, pv_kwp, battery_usable_kwh, report_language)
VALUES (
    'your-site-id',          -- slug, no spaces, e.g. 'client-name-m1'
    'Your Site Display Name',
    'America/Costa_Rica',     -- IANA timezone
    -6,                       -- UTC offset
    19.36,                    -- total PV kWp
    41.04,                    -- usable battery kWh
    'en'                      -- 'en' or 'es'
);
```

---

## Step 2 — Node-RED: import the flow

1. Open Node-RED on the Cerbo GX (`http://<cerbo-ip>:1880`)
2. Hamburger menu → Import → paste contents of `node-red/victron_monitor_v1p4.json`
3. Deploy — **Full** (only on first import)

---

## Step 3 — Edit Project Config node

Double-click the `Project Config` node and update every value:

```javascript
site:                 "Your Site Display Name",
reportLanguage:       "en",          // "en" or "es"
siteId:               "your-site-id", // must match sites.site_id in Supabase

appScriptUrl:         "https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec",

supabaseUrl:          "https://YOUR_PROJECT.supabase.co/rest/v1",
supabaseAnonKey:      "YOUR_ANON_KEY",

batteryUsableKWh:     41.04,
pvKwp:                19.36,

timezone:             "America/Costa_Rica",
utcOffsetHours:       -6,

maxIntegrationGapMinutes: 30,

mpptControllers: [
    {
        instance: 0,
        name: "MPPT 450/200 #1",
        trackers: [
            { index: 0, name: "S1", active: true },
            { index: 1, name: "S2", active: true },
            { index: 2, name: "S3", active: true },
            { index: 3, name: "N/A", active: false }
        ]
    }
    // add more controllers as needed
],
```

---

## Step 4 — Re-select Victron input node measurements

⚠️ **Critical** — Victron input node measurement dropdown selections are NOT preserved in JSON exports. After import, every Victron input node shows a blank measurement and produces no data until manually configured.

There are approximately 49 Victron input nodes. For each one:
1. Double-click the node
2. Select the correct **Device** and **Measurement** from the dropdowns
3. Click Done

Refer to the node name (e.g. `SOC`, `PV Power`, `Battery Voltage`) to identify the correct measurement path.

---

## Step 5 — Deploy Modified Nodes

After editing `Project Config` and all Victron input nodes:
- Deploy → **Modified Nodes**

This preserves flow context (accumulator state) while applying all changes.

---

## Step 6 — Verify

1. Check `Energy Data` node status — should show live PV, Load, SOC values within 30 seconds
2. Run a manual inject (set `testing=true, _isManual=true`) — confirm a row appears in Google Sheets and Supabase `energy_daily`
3. Check `flow_logs` — should show one `HTTP_RESPONSE` row with `isDailySummary=true, willReset=false, testing=true`
4. Wait for the 23:55 AUTO inject — confirm `willReset=true` in `flow_logs` and correct daily values in both Sheets and Supabase

---

## Notes

- **Never use Deploy → Full** after initial setup — always use Modified Nodes or Modified Flows to preserve flow context
- **Manual injects** (`_isManual=true`) are non-destructive — they snapshot current accumulator state without resetting it
- **`flow_logs`** is your first diagnostic tool — query it whenever daily values look wrong
