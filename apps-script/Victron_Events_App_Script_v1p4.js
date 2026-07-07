// ╔══════════════════════════════════════════════════════════════╗
// ║  VICTRON EVENTS — Google Apps Script                        ║
// ║  All project-specific config now lives in Node-RED.         ║
// ║  Site specs (kWh, kWp, thresholds) arrive in the payload.   ║
// ║  The CONFIG block below is kept only as a fallback.         ║
// ╚══════════════════════════════════════════════════════════════╝

const CONFIG = {
  // Deployment-level settings — the only values that belong here.
  // All site-specific data (battery kWh, PV kWp, thresholds) comes
  // from the Node-RED Project Config node via the POST payload.
  reportEmail:    "proyectos@paulyco.com",
  reportFolderId: "155p6NQJd8fGlesPeV419lDtzl--yt5Rj",

  // Default health thresholds — used only if Node-RED does not send
  // health_thresholds in the payload (should always be sent).
  defaultHealthThresholds: {
    socLowAlarm:       20,
    socLowWarning:     30,
    socLowWatch:       40,
    outageMinLong:    120,
    outageMinMid:      30,
    outageCountHigh:    5,
    gridDepHigh:       50,
    gridDepMid:        20,
    batteryCyclesHigh: 1.5,
    batteryCyclesMid:  1.0
  }
};

// ─────────────────────────────────────────────────────────────────
// HTTP endpoint — receives POSTs from Node-RED
// ─────────────────────────────────────────────────────────────────
function doPost(e) {
  try {
    Logger.log("=== RAW POST BODY ===");
    Logger.log(e.postData.contents);

    const data = JSON.parse(e.postData.contents);
    const sheetName = data.sheet || "Sheet1";

    Logger.log("=== PARSED DATA KEYS (" + Object.keys(data).length + " total) ===");
    Logger.log(Object.keys(data).join(", "));

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(sheetName);

    if (!sheet) {
      return ContentService.createTextOutput("ERROR: Sheet not found: " + sheetName);
    }

    if (sheetName === "ACInput" || sheetName === "GridLost") {
      sheet.appendRow([
        data.timestamp || "",
        data.site || "",
        data.source || "",
        data.event || "",
        data.previous_state || "",
        data.new_state || "",
        data.duration_minutes || "",
        data.grid_lost_status || ""
      ]);
    }

    else if (sheetName === "DailySummary") {

      Logger.log("=== FIELD VALUES BEFORE APPENDROW ===");
      Logger.log("battery_reached_float = " + data.battery_reached_float + " | type: " + typeof data.battery_reached_float);
      Logger.log("min_grid_freq = " + data.min_grid_freq + " | type: " + typeof data.min_grid_freq);
      Logger.log("max_grid_freq = " + data.max_grid_freq + " | type: " + typeof data.max_grid_freq);
      Logger.log("min_grid_v_l1 = " + data.min_grid_v_l1 + " | type: " + typeof data.min_grid_v_l1);
      Logger.log("grid_data_available = " + data.grid_data_available + " | type: " + typeof data.grid_data_available);
      Logger.log("reportLanguage = " + data.reportLanguage + " | type: " + typeof data.reportLanguage);

      const rowToWrite = [
        data.date || "",
        data.site || "",
        data.pv_kWh || 0,
        data.grid_kWh || 0,
        data.load_kWh || 0,
        data.battery_charge_kWh || 0,
        data.battery_discharge_kWh || 0,
        data.min_soc || "",
        data.max_soc || "",
        data.avg_soc || "",
        data.outage_count || 0,
        data.outage_minutes || 0,
        // Battery health (new v1p4)
        data.min_voltage     || "",
        data.max_voltage     || "",
        data.min_temperature || "",
        data.max_temperature || "",
        data.avg_temperature || "",
        // PV / MPPT (new v1p4)
        data.pv_yield_kwh_sc0  || "",
        data.pv_yield_kwh_sc1  || "",
        data.pv_yield_kwh_mppt || "",
        data.battery_reached_float === true ? "YES" : "NO",
        // Grid quality (new v1p4)
        data.min_grid_freq || "",
        data.max_grid_freq || "",
        data.min_grid_v_l1 || "",
        data.max_grid_v_l1 || "",
        data.min_grid_v_l2 || "",
        data.max_grid_v_l2 || "",
        // Grid data availability (new)
        data.grid_data_available === false ? "NO" : "YES",
        // Report language (new)
        data.reportLanguage || "en"
      ];

      Logger.log("=== ROW TO WRITE ===");
      Logger.log("Length: " + rowToWrite.length);
      Logger.log("Contents: " + JSON.stringify(rowToWrite));

      sheet.appendRow(rowToWrite);

      Logger.log("=== ROW WRITTEN SUCCESSFULLY ===");

      appendDailyHealth(data);
      saveDriveBackup(data);
      return ContentService.createTextOutput("OK + DailyHealth written");
    }

    else if (sheetName === "AlarmEvents") {
      sheet.appendRow([
        data.timestamp || "",
        data.site || "",
        data.source || "",
        data.alarm || "",
        data.status || "",
        data.severity || ""
      ]);
    }

    else {
      return ContentService.createTextOutput("ERROR: Unsupported sheet: " + sheetName);
    }

    return ContentService.createTextOutput("OK");

  } catch (err) {
    return ContentService.createTextOutput("ERROR: " + err.toString());
  }
}

// ─────────────────────────────────────────────────────────────────
// Daily health row — derived from DailySummary payload
// ─────────────────────────────────────────────────────────────────
function appendDailyHealth(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("DailyHealth");

  if (!sheet) {
    throw new Error("DailyHealth sheet not found");
  }

  const date = data.date || "";
  const site = data.site || "Unknown";

  const load      = Number(data.load_kWh || 0);
  const grid      = Number(data.grid_kWh || 0);
  const discharge = Number(data.battery_discharge_kWh || 0);
  const minSoc    = Number(data.min_soc || 0);
  const outageCount   = Number(data.outage_count || 0);
  const outageMinutes = Number(data.outage_minutes || 0);

  const alarmsCount = countAlarmEpisodesForDate(site, date);

  // ── Battery capacity: always comes from payload (Project Config node) ──
  const batteryCapacity =
    (data.battery_usable_kwh != null && data.battery_usable_kwh > 0)
      ? Number(data.battery_usable_kwh)
      : 1;  // 1 as safe fallback — prevents division by zero

  const batteryCycles = discharge / batteryCapacity;

  const gridDependencyPct = load > 0 ? (grid / load) * 100 : 0;

  // ── Health thresholds: payload takes priority, CONFIG is fallback ──
  const thresholds = Object.assign(
    {},
    CONFIG.defaultHealthThresholds,
    data.health_thresholds || {}
  );

  const result = calculateHealthScore({
    alarmsCount,
    minSoc,
    outageCount,
    outageMinutes,
    gridDependencyPct,
    batteryCycles,
    maxTemperature:    Number(data.max_temperature || 0) || null,
    minVoltage:        Number(data.min_voltage || 0) || null,
    mpptReachedFloat:  data.battery_reached_float === true || data.battery_reached_float === "YES",
    gridDataAvailable: data.grid_data_available !== false
  }, thresholds);

  sheet.appendRow([
    date,
    site,
    result.score,
    result.status,
    alarmsCount,
    minSoc,
    outageCount,
    outageMinutes,
    Number(gridDependencyPct.toFixed(1)),
    Number(batteryCycles.toFixed(2)),
    result.notes.join("; ")
  ]);
}

// ─────────────────────────────────────────────────────────────────
// Health score calculation — thresholds are now a parameter
// ─────────────────────────────────────────────────────────────────
function calculateHealthScore(x, t) {
  // x.alarmsCount, x.minSoc, x.outageCount, x.outageMinutes,
  // x.gridDependencyPct, x.batteryCycles,
  // x.maxTemperature (new), x.minVoltage (new), x.mpptReachedFloat (new)
  let score = 100;
  let notes = [];

  if (x.alarmsCount > 0) {
    const penalty = Math.min(25, x.alarmsCount * 5);
    score -= penalty;
    notes.push(x.alarmsCount + " alarm event(s)");
  }

  if (x.minSoc > 0 && x.minSoc < t.socLowAlarm) {
    score -= 25;
    notes.push("Very low SOC");
  } else if (x.minSoc < t.socLowWarning) {
    score -= 15;
    notes.push("Low SOC");
  } else if (x.minSoc < t.socLowWatch) {
    score -= 8;
    notes.push("SOC below " + t.socLowWatch + "%");
  }

  if (x.outageMinutes > t.outageMinLong) {
    score -= 20;
    notes.push("Long outage time");
  } else if (x.outageMinutes > t.outageMinMid) {
    score -= 10;
    notes.push("Moderate outage time");
  } else if (x.outageMinutes > 0) {
    score -= 5;
    notes.push("Grid outage detected");
  }

  if (x.outageCount > t.outageCountHigh) {
    score -= 10;
    notes.push("Frequent outages");
  }

  if (x.gridDependencyPct > t.gridDepHigh) {
    score -= 10;
    notes.push("High grid dependency");
  } else if (x.gridDependencyPct > t.gridDepMid) {
    score -= 5;
    notes.push("Moderate grid dependency");
  }

  if (x.batteryCycles > t.batteryCyclesHigh) {
    score -= 10;
    notes.push("High battery cycling");
  } else if (x.batteryCycles > t.batteryCyclesMid) {
    score -= 5;
    notes.push("Moderate battery cycling");
  }

  // Battery temperature (new)
  if (x.maxTemperature && x.maxTemperature > 45) {
    score -= 15;
    notes.push("High battery temperature (" + x.maxTemperature + "°C)");
  } else if (x.maxTemperature && x.maxTemperature > 40) {
    score -= 5;
    notes.push("Elevated battery temperature (" + x.maxTemperature + "°C)");
  }

  // Battery voltage low (new)
  if (x.minVoltage && x.minVoltage < 46.0) {
    score -= 10;
    notes.push("Low battery voltage (" + x.minVoltage + "V)");
  }

  // MPPT never reached float (new)
  if (x.mpptReachedFloat === false) {
    score -= 5;
    notes.push("Battery did not fully charge today");
  }

  // Grid data availability (no score penalty — data quality flag)
  if (x.gridDataAvailable === false) {
    notes.push("No grid measurements recorded — verify AC input connections");
  }

  score = Math.max(0, Math.min(100, Math.round(score)));

  let status = "Excellent";
  if (score < 70) status = "Attention";
  else if (score < 80) status = "Watch";
  else if (score < 90) status = "Good";

  if (notes.length === 0) notes.push("Normal operation");

  return { score, status, notes };
}


// ─────────────────────────────────────────────────────────────────
// Count alarm EPISODES for a site+date (not raw event rows).
// An episode = one WARNING/ALARM that eventually CLEARs.
// Rapid oscillation = 1 episode, not many.
// ─────────────────────────────────────────────────────────────────
function countAlarmEpisodesForDate(site, date) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("AlarmEvents");
  if (!sheet) return 0;

  const values = sheet.getDataRange().getValues();
  let episodes = 0;
  let inEpisode = false;

  // Sort by timestamp ascending (col 0)
  const rows = values.slice(1)
    .filter(r => {
      const ts = r[0];
      const rowSite = r[1];
      const severity = r[5];
      if (!ts || rowSite !== site) return false;
      let rowDate = ts instanceof Date
        ? Utilities.formatDate(ts, "America/Costa_Rica", "yyyy-MM-dd")
        : String(ts).slice(0, 10);
      return rowDate === date;
    })
    .sort((a, b) => new Date(a[0]) - new Date(b[0]));

  for (const row of rows) {
    const severity = row[5];
    if ((severity === "WARNING" || severity === "ALARM") && !inEpisode) {
      episodes++;
      inEpisode = true;
    } else if (severity === "CLEARED") {
      inEpisode = false;
    }
  }

  return episodes;
}

// ─────────────────────────────────────────────────────────────────
// Count alarm events for a given site + date
// ─────────────────────────────────────────────────────────────────
function countAlarmsForDate(site, date) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("AlarmEvents");
  if (!sheet) return 0;

  const values = sheet.getDataRange().getValues();
  let count = 0;

  for (let i = 1; i < values.length; i++) {
    const timestamp = values[i][0];
    const rowSite   = values[i][1];
    const severity  = values[i][5];

    if (!timestamp) continue;

    let rowDate = "";

    if (timestamp instanceof Date) {
      rowDate = Utilities.formatDate(
        timestamp,
        "America/Costa_Rica",
        "yyyy-MM-dd"
      );
    } else {
      rowDate = String(timestamp).slice(0, 10);
    }

    if (
      rowDate === date &&
      rowSite === site &&
      (severity === "WARNING" || severity === "ALARM")
    ) {
      count++;
    }
  }

  return count;
}

// ─────────────────────────────────────────────────────────────────
// LOGO — Pauly y Compañía, embedded as base64 (no external dependency)
// ─────────────────────────────────────────────────────────────────
const LOGO_BASE64 = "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";

// ─────────────────────────────────────────────────────────────────
// TRANSLATIONS — bilingual report labels
// ─────────────────────────────────────────────────────────────────
const TRANSLATIONS = {
  en: {
    reportTitle:        "Weekly Energy Report",
    dateRange:           "Reporting period",
    healthScore:         "Weekly Health Score",
    healthStatus:        { Excellent: "Excellent", Good: "Good", Watch: "Watch", Attention: "Attention" },
    sectionOverview:     "Energy Week at a Glance",
    sectionDaily:        "Daily Breakdown",
    sectionBattery:      "Battery Health",
    sectionGrid:         "Grid Quality",
    sectionPV:           "Solar Performance",
    sectionAlarms:       "Alarms & Events",
    sectionInsights:     "Weekly Insights",
    sectionRecs:         "Recommendations",
    metric:              "Metric",
    value:               "Value",
    date:                "Date",
    pvGenerated:         "Solar Generated",
    totalConsumption:    "Total Consumption",
    gridConsumption:     "Grid Consumption",
    gridIndependence:    "Grid Independence",
    batteryCycles:       "Battery Cycles",
    daysSelfSufficient:  "Days Self-Sufficient",
    minVoltage:          "Minimum Voltage",
    maxVoltage:          "Maximum Voltage",
    minTemp:             "Minimum Temperature",
    maxTemp:             "Maximum Temperature",
    lowestSoc:           "Lowest SOC of the Week",
    daysFullCharge:      "Days Battery Reached Full Charge",
    avgFrequency:        "Grid Frequency Range",
    voltageRangeL1:      "Voltage Range L1",
    voltageRangeL2:      "Voltage Range L2",
    gridDataDays:        "Days With Grid Data",
    pvYieldSC0:          "MPPT 1 Yield",
    pvYieldSC1:          "MPPT 2 Yield",
    bestDay:             "Best Production Day",
    worstDay:            "Lowest Production Day",
    alarmEpisodes:       "Total Alarm Episodes",
    outages:             "Grid Outages",
    outageTime:          "Total Outage Time",
    noOutages:           "No grid outages were recorded this week.",
    outageSummary:       "outage(s) recorded, totaling",
    minutes:             "minutes",
    days:                "days",
    cycles:              "cycles",
    kwh:                 "kWh",
    emailIntro:          "Here is your weekly energy report for",
    emailKeyStats:       "Key stats this week",
    emailAttached:       "The full report is attached as a PDF.",
    poweredBy:           "Monitoring powered by Pauly y Compañía",
    pageOf:              "Page"
  },
  es: {
    reportTitle:        "Reporte Semanal de Energía",
    dateRange:           "Período del reporte",
    healthScore:         "Puntaje de Salud Semanal",
    healthStatus:        { Excellent: "Excelente", Good: "Bueno", Watch: "Atención", Attention: "Requiere Atención" },
    sectionOverview:     "Resumen Semanal de Energía",
    sectionDaily:        "Detalle Diario",
    sectionBattery:      "Salud de la Batería",
    sectionGrid:         "Calidad de Red Eléctrica",
    sectionPV:           "Rendimiento Solar",
    sectionAlarms:       "Alarmas y Eventos",
    sectionInsights:     "Análisis de la Semana",
    sectionRecs:         "Recomendaciones",
    metric:              "Métrica",
    value:               "Valor",
    date:                "Fecha",
    pvGenerated:         "Energía Solar Generada",
    totalConsumption:    "Consumo Total",
    gridConsumption:     "Consumo de Red",
    gridIndependence:    "Independencia de Red",
    batteryCycles:       "Ciclos de Batería",
    daysSelfSufficient:  "Días Autosuficientes",
    minVoltage:          "Voltaje Mínimo",
    maxVoltage:          "Voltaje Máximo",
    minTemp:             "Temperatura Mínima",
    maxTemp:             "Temperatura Máxima",
    lowestSoc:           "SOC Más Bajo de la Semana",
    daysFullCharge:      "Días con Carga Completa",
    avgFrequency:        "Rango de Frecuencia de Red",
    voltageRangeL1:      "Rango de Voltaje L1",
    voltageRangeL2:      "Rango de Voltaje L2",
    gridDataDays:        "Días con Datos de Red",
    pvYieldSC0:          "Producción MPPT 1",
    pvYieldSC1:          "Producción MPPT 2",
    bestDay:             "Mejor Día de Producción",
    worstDay:            "Día de Menor Producción",
    alarmEpisodes:       "Total de Episodios de Alarma",
    outages:             "Cortes de Red",
    outageTime:          "Tiempo Total de Corte",
    noOutages:           "No se registraron cortes de red esta semana.",
    outageSummary:       "corte(s) registrados, totalizando",
    minutes:             "minutos",
    days:                "días",
    cycles:              "ciclos",
    kwh:                 "kWh",
    emailIntro:          "Aquí está su reporte semanal de energía para",
    emailKeyStats:       "Datos clave de esta semana",
    emailAttached:       "El reporte completo está adjunto en PDF.",
    poweredBy:           "Monitoreo impulsado por Pauly y Compañía",
    pageOf:              "Página"
  }
};

// ─────────────────────────────────────────────────────────────────
// Claude API — generate a short narrative summary of the week
// Requires ANTHROPIC_API_KEY in Script Properties.
// ─────────────────────────────────────────────────────────────────
function generateWeeklyNarrative(stats, lang) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!apiKey) {
    return lang === 'es'
      ? "Resumen no disponible (clave API no configurada)."
      : "Narrative unavailable (API key not configured).";
  }

  const langInstruction = lang === 'es'
    ? "Responde en español, en un tono profesional pero cercano."
    : "Respond in English, in a professional but approachable tone.";

  const prompt = "You are writing a short weekly insights paragraph for a solar+battery monitoring report sent to a residential/commercial customer. " + langInstruction +
    "\n\nWrite 2-3 short paragraphs (under 120 words total) summarizing the week's performance in plain language a non-technical homeowner would understand. Be specific with numbers. Mention anything notable (good or concerning). Do not use headers, bullet points, or markdown formatting — plain prose only." +
    "\n\nThis week's data:" +
    "\n- Site: " + stats.site +
    "\n- Solar generated: " + stats.pv + " kWh" +
    "\n- Total consumption: " + stats.load + " kWh" +
    "\n- Grid consumption: " + stats.grid + " kWh" +
    "\n- Grid independence: " + stats.gridIndependencePct + "%" +
    "\n- Health score: " + stats.healthScore + "/100 (" + stats.healthStatus + ")" +
    "\n- Lowest battery SOC: " + stats.minSoc + "%" +
    "\n- Battery cycles: " + stats.batteryCycles +
    "\n- Days battery reached full charge: " + stats.daysFullCharge + " of " + stats.totalDays +
    "\n- Grid outages: " + stats.outageCount + " (" + stats.outageMinutes + " minutes total)" +
    "\n- Alarm episodes: " + stats.alarmEpisodes +
    "\n- Days with no grid data recorded: " + stats.daysNoGridData;

  try {
    const response = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'x-api-key': apiKey,
        'anthropic-version': '2023-06-01'
      },
      payload: JSON.stringify({
        model: 'claude-sonnet-4-6',
        max_tokens: 400,
        messages: [{ role: 'user', content: prompt }]
      }),
      muteHttpExceptions: true
    });

    const result = JSON.parse(response.getContentText());

    if (result.content && result.content[0] && result.content[0].text) {
      return result.content[0].text.trim();
    }

    Logger.log('Claude API unexpected response: ' + response.getContentText());
    return lang === 'es'
      ? "Resumen no disponible esta semana."
      : "Narrative unavailable this week.";

  } catch (err) {
    Logger.log('Claude API error: ' + err.toString());
    return lang === 'es'
      ? "Resumen no disponible esta semana."
      : "Narrative unavailable this week.";
  }
}

// ─────────────────────────────────────────────────────────────────
// Weekly HTML→PDF report — bilingual, branded, AI narrative
// ─────────────────────────────────────────────────────────────────
function weeklyReport() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const daily  = ss.getSheetByName("DailySummary");
  const health = ss.getSheetByName("DailyHealth");

  if (!daily || !health) return;

  const today = new Date();
  const end   = new Date(today);
  const start = new Date(today);
  start.setDate(today.getDate() - 7);

  const startStr = formatDate(start);
  const endStr   = formatDate(end);

  // Only AUTO dumps for weekly aggregation (skip TEST/MANUAL rows)
  const dailyRowsAll = getRowsByDateRange(daily, startStr, endStr);
  const dailyRows = dailyRowsAll.filter(r => !r.event || r.event !== "TEST_DAILY_SUMMARY");
  const healthRows = getRowsByDateRange(health, startStr, endStr);

  if (dailyRows.length === 0) {
    throw new Error("No DailySummary rows found between " + startStr + " and " + endStr);
  }

  const site = dailyRows[0].site || "Unknown Site";
  const lang = (dailyRows[0].reportLanguage || "en").toString().toLowerCase() === "es" ? "es" : "en";
  const t = TRANSLATIONS[lang];

  // ── Aggregate weekly totals ──────────────────────────────────────
  let totals = {
    pv: 0, grid: 0, load: 0, charge: 0, discharge: 0,
    outageCount: 0, outageMinutes: 0,
    pvYieldSc0: 0, pvYieldSc1: 0,
    daysFullCharge: 0, daysNoGridData: 0, daysSelfSufficient: 0
  };

  let minSoc = null, maxSoc = null, avgSocSum = 0, avgSocCount = 0;
  let minVoltage = null, maxVoltage = null;
  let minTemp = null, maxTemp = null;
  let minFreq = null, maxFreq = null;
  let minVL1 = null, maxVL1 = null, minVL2 = null, maxVL2 = null;
  let bestDay = null, worstDay = null;

  dailyRows.forEach(function(r) {
    const pv = Number(r.pv_kWh || 0);
    totals.pv             += pv;
    totals.grid            += Number(r.grid_kWh || 0);
    totals.load             += Number(r.load_kWh || 0);
    totals.charge            += Number(r.battery_charge_kWh || 0);
    totals.discharge          += Number(r.battery_discharge_kWh || 0);
    totals.outageCount        += Number(r.outage_count || 0);
    totals.outageMinutes      += Number(r.outage_minutes || 0);
    totals.pvYieldSc0         += Number(r.pv_yield_kwh_sc0 || 0);
    totals.pvYieldSc1         += Number(r.pv_yield_kwh_sc1 || 0);

    if (r.battery_reached_float === "YES") {
      totals.daysFullCharge++;
    }
    if (r.grid_data_available === "NO") totals.daysNoGridData++;
    if (Number(r.grid_kWh || 0) === 0) totals.daysSelfSufficient++;

    if (r.min_soc !== "" && r.min_soc != null) {
      const v = Number(r.min_soc);
      minSoc = minSoc === null ? v : Math.min(minSoc, v);
    }
    if (r.max_soc !== "" && r.max_soc != null) {
      const v = Number(r.max_soc);
      maxSoc = maxSoc === null ? v : Math.max(maxSoc, v);
    }
    if (r.avg_soc !== "" && r.avg_soc != null) { avgSocSum += Number(r.avg_soc); avgSocCount++; }

    if (r.min_voltage !== "" && r.min_voltage != null) {
      const v = Number(r.min_voltage);
      minVoltage = minVoltage === null ? v : Math.min(minVoltage, v);
    }
    if (r.max_voltage !== "" && r.max_voltage != null) {
      const v = Number(r.max_voltage);
      maxVoltage = maxVoltage === null ? v : Math.max(maxVoltage, v);
    }
    if (r.min_temperature !== "" && r.min_temperature != null) {
      const v = Number(r.min_temperature);
      minTemp = minTemp === null ? v : Math.min(minTemp, v);
    }
    if (r.max_temperature !== "" && r.max_temperature != null) {
      const v = Number(r.max_temperature);
      maxTemp = maxTemp === null ? v : Math.max(maxTemp, v);
    }
    if (r.min_grid_freq !== "" && r.min_grid_freq != null) {
      const v = Number(r.min_grid_freq);
      minFreq = minFreq === null ? v : Math.min(minFreq, v);
    }
    if (r.max_grid_freq !== "" && r.max_grid_freq != null) {
      const v = Number(r.max_grid_freq);
      maxFreq = maxFreq === null ? v : Math.max(maxFreq, v);
    }
    if (r.min_grid_v_l1 !== "" && r.min_grid_v_l1 != null) {
      const v = Number(r.min_grid_v_l1);
      minVL1 = minVL1 === null ? v : Math.min(minVL1, v);
    }
    if (r.max_grid_v_l1 !== "" && r.max_grid_v_l1 != null) {
      const v = Number(r.max_grid_v_l1);
      maxVL1 = maxVL1 === null ? v : Math.max(maxVL1, v);
    }
    if (r.min_grid_v_l2 !== "" && r.min_grid_v_l2 != null) {
      const v = Number(r.min_grid_v_l2);
      minVL2 = minVL2 === null ? v : Math.min(minVL2, v);
    }
    if (r.max_grid_v_l2 !== "" && r.max_grid_v_l2 != null) {
      const v = Number(r.max_grid_v_l2);
      maxVL2 = maxVL2 === null ? v : Math.max(maxVL2, v);
    }

    if (bestDay === null || pv > bestDay.pv)   bestDay  = { date: r.date, pv: pv };
    if (worstDay === null || pv < worstDay.pv) worstDay = { date: r.date, pv: pv };
  });

  let avgHealth = "";
  let healthStatus = "";
  let alarmEpisodesTotal = 0;
  if (healthRows.length > 0) {
    let healthSum = 0;
    healthRows.forEach(function(r) {
      healthSum += Number(r.health_score || 0);
      alarmEpisodesTotal += Number(r.alarms_count || 0);
    });
    avgHealth = Math.round(healthSum / healthRows.length);
    healthStatus = healthRows[healthRows.length - 1].status || "";
  }

  const avgSoc = avgSocCount > 0 ? Number((avgSocSum / avgSocCount).toFixed(1)) : "";
  const gridIndependencePct = totals.load > 0
    ? Number((100 - (totals.grid / totals.load) * 100).toFixed(1))
    : 100;
  const batteryUsableKwh = Number(dailyRows[0].battery_usable_kwh || 1);
  const batteryCycles = Number((totals.discharge / batteryUsableKwh).toFixed(2));

  // ── Generate AI narrative ────────────────────────────────────────
  const narrative = generateWeeklyNarrative({
    site: site,
    pv: totals.pv.toFixed(1),
    load: totals.load.toFixed(1),
    grid: totals.grid.toFixed(1),
    gridIndependencePct: gridIndependencePct,
    healthScore: avgHealth,
    healthStatus: healthStatus,
    minSoc: minSoc,
    batteryCycles: batteryCycles,
    daysFullCharge: totals.daysFullCharge,
    totalDays: dailyRows.length,
    outageCount: totals.outageCount,
    outageMinutes: totals.outageMinutes,
    alarmEpisodes: alarmEpisodesTotal,
    daysNoGridData: totals.daysNoGridData
  }, lang);

  // ── Build HTML report ────────────────────────────────────────────
  const html = buildReportHtml({
    t: t, lang: lang, site: site, startStr: startStr, endStr: endStr,
    avgHealth: avgHealth, healthStatus: healthStatus, narrative: narrative,
    totals: totals, minSoc: minSoc, maxSoc: maxSoc, avgSoc: avgSoc,
    minVoltage: minVoltage, maxVoltage: maxVoltage, minTemp: minTemp, maxTemp: maxTemp,
    minFreq: minFreq, maxFreq: maxFreq, minVL1: minVL1, maxVL1: maxVL1, minVL2: minVL2, maxVL2: maxVL2,
    bestDay: bestDay, worstDay: worstDay, gridIndependencePct: gridIndependencePct, batteryCycles: batteryCycles,
    alarmEpisodesTotal: alarmEpisodesTotal, dailyRows: dailyRows, healthRows: healthRows
  });

  // ── Convert HTML to PDF ───────────────────────────────────────────
  const htmlBlob = Utilities.newBlob(html, "text/html", "report.html");
  const pdfBlob  = htmlBlob.getAs("application/pdf")
    .setName((lang === "es" ? "Reporte Semanal - " : "Weekly Report - ") + site + " - " + endStr + ".pdf");

  // ── Save to Drive ─────────────────────────────────────────────────
  let pdfFile;
  if (CONFIG.reportFolderId) {
    const rootFolder = DriveApp.getFolderById(CONFIG.reportFolderId);
    const reportsFolderName = "weekly-reports";
    const siteSlug = site.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/g, "");

    let reportsRoot;
    const existingReports = rootFolder.getFoldersByName(reportsFolderName);
    reportsRoot = existingReports.hasNext() ? existingReports.next() : rootFolder.createFolder(reportsFolderName);

    let siteFolder;
    const existingSite = reportsRoot.getFoldersByName(siteSlug);
    siteFolder = existingSite.hasNext() ? existingSite.next() : reportsRoot.createFolder(siteSlug);

    pdfFile = siteFolder.createFile(pdfBlob);
  } else {
    pdfFile = DriveApp.createFile(pdfBlob);
  }

  // ── Send email with key stats inline + PDF attached ───────────────
  if (CONFIG.reportEmail) {
    const emailHtml = buildEmailHtml({
      t: t, lang: lang, site: site, startStr: startStr, endStr: endStr,
      avgHealth: avgHealth, healthStatus: healthStatus, totals: totals,
      gridIndependencePct: gridIndependencePct, batteryCycles: batteryCycles
    });

    MailApp.sendEmail({
      to: CONFIG.reportEmail,
      subject: (lang === "es" ? "Reporte Semanal - " : "Weekly Report - ") + site,
      htmlBody: emailHtml,
      attachments: [pdfBlob]
    });
  }

  return pdfFile.getUrl();
}

// ─────────────────────────────────────────────────────────────────
// HTML report template — styled, branded, bilingual
// ─────────────────────────────────────────────────────────────────
function buildReportHtml(d) {
  const t = d.t;
  const statusLabel = t.healthStatus[d.healthStatus] || d.healthStatus;
  const scoreColor = d.avgHealth >= 90 ? "#2E9E5B" : d.avgHealth >= 80 ? "#5BAE6E" : d.avgHealth >= 70 ? "#E8A33D" : "#D9534F";

  const dailyRowsHtml = d.dailyRows.map(function(r) {
    const healthRow = d.healthRows.filter(function(h) { return h.date === r.date; })[0];
    const score = healthRow ? healthRow.health_score : "";
    const status = healthRow ? (t.healthStatus[healthRow.status] || healthRow.status) : "";
    return "<tr>" +
      "<td>" + r.date + "</td>" +
      "<td>" + Number(r.pv_kWh || 0).toFixed(1) + "</td>" +
      "<td>" + Number(r.load_kWh || 0).toFixed(1) + "</td>" +
      "<td>" + Number(r.grid_kWh || 0).toFixed(1) + "</td>" +
      "<td>" + (r.min_soc || "-") + "%</td>" +
      "<td>" + (score || "-") + "</td>" +
      "<td>" + (status || "-") + "</td>" +
      "</tr>";
  }).join("");

  const narrativeHtml = d.narrative.split("\n").filter(function(p) { return p.trim().length > 0; })
    .map(function(p) { return "<p style='margin:0 0 8px 0;'>" + p + "</p>"; }).join("");

  return "<!DOCTYPE html><html lang='" + d.lang + "'><head><meta charset='UTF-8'><style>" +
    "@page { margin: 30px 36px; }" +
    "body { font-family: 'Helvetica Neue', Arial, sans-serif; color: #1A2B3C; font-size: 11px; line-height: 1.5; margin: 0; }" +
    ".header { display: flex; align-items: center; justify-content: space-between; border-bottom: 3px solid #4FBE8C; padding-bottom: 14px; margin-bottom: 20px; }" +
    ".header img { height: 38px; }" +
    ".header-text { text-align: right; }" +
    ".title { font-size: 20px; font-weight: 700; color: #14253B; margin: 0; }" +
    ".subtitle { font-size: 12px; color: #5A6B7C; margin: 2px 0 0 0; }" +
    ".site-name { font-size: 16px; font-weight: 600; color: #14253B; margin: 18px 0 2px 0; }" +
    ".date-range { font-size: 11px; color: #5A6B7C; margin-bottom: 18px; }" +
    ".score-banner { background: #F4F8F6; border-radius: 10px; padding: 16px 20px; display: flex; align-items: center; justify-content: space-between; margin-bottom: 22px; }" +
    ".score-number { font-size: 32px; font-weight: 700; color: " + scoreColor + "; }" +
    ".score-label { font-size: 11px; color: #5A6B7C; text-transform: uppercase; letter-spacing: 0.5px; }" +
    ".score-status { font-size: 13px; font-weight: 600; color: " + scoreColor + "; }" +
    ".narrative-box { background: #FAFAFA; border-left: 4px solid #4FBE8C; padding: 14px 18px; margin-bottom: 22px; font-size: 11.5px; color: #2A3B4C; }" +
    "h2 { font-size: 13px; color: #14253B; border-bottom: 1px solid #E0E5EA; padding-bottom: 6px; margin-top: 24px; margin-bottom: 10px; }" +
    "table { width: 100%; border-collapse: collapse; margin-bottom: 10px; }" +
    "th { background: #14253B; color: #FFFFFF; text-align: left; padding: 7px 10px; font-size: 10px; text-transform: uppercase; letter-spacing: 0.3px; }" +
    "td { padding: 6px 10px; border-bottom: 1px solid #EEF1F4; font-size: 10.5px; }" +
    "tr:nth-child(even) td { background: #FAFBFC; }" +
    ".two-col { display: flex; gap: 16px; }" +
    ".two-col > div { flex: 1; }" +
    ".footer { margin-top: 28px; padding-top: 10px; border-top: 1px solid #E0E5EA; font-size: 9px; color: #9AA5B0; text-align: center; }" +
    "</style></head><body>" +

    "<div class='header'>" +
    "<img src='data:image/png;base64," + LOGO_BASE64 + "' alt='Pauly y Compañía'>" +
    "<div class='header-text'>" +
    "<p class='title'>" + t.reportTitle + "</p>" +
    "<p class='subtitle'>" + t.poweredBy + "</p>" +
    "</div></div>" +

    "<div class='site-name'>" + d.site + "</div>" +
    "<div class='date-range'>" + t.dateRange + ": " + d.startStr + " — " + d.endStr + "</div>" +

    "<div class='score-banner'><div>" +
    "<div class='score-label'>" + t.healthScore + "</div>" +
    "<div class='score-number'>" + d.avgHealth + "<span style='font-size:16px;'>/100</span></div>" +
    "</div><div class='score-status'>" + statusLabel + "</div></div>" +

    "<div class='narrative-box'>" + narrativeHtml + "</div>" +

    "<h2>" + t.sectionOverview + "</h2><table>" +
    "<tr><th>" + t.metric + "</th><th>" + t.value + "</th></tr>" +
    "<tr><td>" + t.pvGenerated + "</td><td>" + d.totals.pv.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td>" + t.totalConsumption + "</td><td>" + d.totals.load.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td>" + t.gridConsumption + "</td><td>" + d.totals.grid.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td>" + t.gridIndependence + "</td><td>" + d.gridIndependencePct + "%</td></tr>" +
    "<tr><td>" + t.batteryCycles + "</td><td>" + d.batteryCycles + " " + t.cycles + "</td></tr>" +
    "<tr><td>" + t.daysSelfSufficient + "</td><td>" + d.totals.daysSelfSufficient + " / " + d.dailyRows.length + " " + t.days + "</td></tr>" +
    "</table>" +

    "<h2>" + t.sectionDaily + "</h2><table>" +
    "<tr><th>" + t.date + "</th><th>PV (" + t.kwh + ")</th><th>Load (" + t.kwh + ")</th>" +
    "<th>Grid (" + t.kwh + ")</th><th>SOC</th><th>" + t.healthScore + "</th><th></th></tr>" +
    dailyRowsHtml +
    "</table>" +

    "<div class='two-col'><div>" +
    "<h2>" + t.sectionBattery + "</h2><table>" +
    "<tr><th>" + t.metric + "</th><th>" + t.value + "</th></tr>" +
    "<tr><td>" + t.minVoltage + "</td><td>" + (d.minVoltage != null ? d.minVoltage.toFixed(2) + " V" : "-") + "</td></tr>" +
    "<tr><td>" + t.maxVoltage + "</td><td>" + (d.maxVoltage != null ? d.maxVoltage.toFixed(2) + " V" : "-") + "</td></tr>" +
    "<tr><td>" + t.minTemp + "</td><td>" + (d.minTemp != null ? d.minTemp.toFixed(1) + " °C" : "-") + "</td></tr>" +
    "<tr><td>" + t.maxTemp + "</td><td>" + (d.maxTemp != null ? d.maxTemp.toFixed(1) + " °C" : "-") + "</td></tr>" +
    "<tr><td>" + t.lowestSoc + "</td><td>" + (d.minSoc != null ? d.minSoc + "%" : "-") + "</td></tr>" +
    "<tr><td>" + t.daysFullCharge + "</td><td>" + d.totals.daysFullCharge + " / " + d.dailyRows.length + "</td></tr>" +
    "</table></div><div>" +
    "<h2>" + t.sectionGrid + "</h2><table>" +
    "<tr><th>" + t.metric + "</th><th>" + t.value + "</th></tr>" +
    "<tr><td>" + t.avgFrequency + "</td><td>" + (d.minFreq != null ? d.minFreq.toFixed(2) + " - " + d.maxFreq.toFixed(2) + " Hz" : "-") + "</td></tr>" +
    "<tr><td>" + t.voltageRangeL1 + "</td><td>" + (d.minVL1 != null ? d.minVL1.toFixed(1) + " - " + d.maxVL1.toFixed(1) + " V" : "-") + "</td></tr>" +
    "<tr><td>" + t.voltageRangeL2 + "</td><td>" + (d.minVL2 != null ? d.minVL2.toFixed(1) + " - " + d.maxVL2.toFixed(1) + " V" : "-") + "</td></tr>" +
    "<tr><td>" + t.gridDataDays + "</td><td>" + (d.dailyRows.length - d.totals.daysNoGridData) + " / " + d.dailyRows.length + "</td></tr>" +
    "</table></div></div>" +

    "<div class='two-col'><div>" +
    "<h2>" + t.sectionPV + "</h2><table>" +
    "<tr><th>" + t.metric + "</th><th>" + t.value + "</th></tr>" +
    "<tr><td>" + t.pvYieldSC0 + "</td><td>" + d.totals.pvYieldSc0.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td>" + t.pvYieldSC1 + "</td><td>" + d.totals.pvYieldSc1.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td>" + t.bestDay + "</td><td>" + (d.bestDay ? d.bestDay.date + " (" + d.bestDay.pv.toFixed(1) + " " + t.kwh + ")" : "-") + "</td></tr>" +
    "<tr><td>" + t.worstDay + "</td><td>" + (d.worstDay ? d.worstDay.date + " (" + d.worstDay.pv.toFixed(1) + " " + t.kwh + ")" : "-") + "</td></tr>" +
    "</table></div><div>" +
    "<h2>" + t.sectionAlarms + "</h2><table>" +
    "<tr><th>" + t.metric + "</th><th>" + t.value + "</th></tr>" +
    "<tr><td>" + t.alarmEpisodes + "</td><td>" + d.alarmEpisodesTotal + "</td></tr>" +
    "<tr><td>" + t.outages + "</td><td>" + d.totals.outageCount + "</td></tr>" +
    "<tr><td>" + t.outageTime + "</td><td>" + d.totals.outageMinutes + " " + t.minutes + "</td></tr>" +
    "</table></div></div>" +

    "<div class='footer'>" + t.poweredBy + " · Pauly y Compañía</div>" +

    "</body></html>";
}

// ─────────────────────────────────────────────────────────────────
// Email HTML — key stats inline, bilingual
// ─────────────────────────────────────────────────────────────────
function buildEmailHtml(d) {
  const t = d.t;
  const statusLabel = t.healthStatus[d.healthStatus] || d.healthStatus;
  const scoreColor = d.avgHealth >= 90 ? "#2E9E5B" : d.avgHealth >= 80 ? "#5BAE6E" : d.avgHealth >= 70 ? "#E8A33D" : "#D9534F";

  return "<!DOCTYPE html><html><body style='font-family: Arial, sans-serif; color: #1A2B3C; max-width: 560px; margin: 0 auto;'>" +
    "<div style='border-bottom: 3px solid #4FBE8C; padding-bottom: 14px; margin-bottom: 18px;'>" +
    "<img src='data:image/png;base64," + LOGO_BASE64 + "' alt='Pauly y Compañía' style='height: 34px;'>" +
    "</div>" +

    "<p style='font-size: 14px;'>" + t.emailIntro + " <strong>" + d.site + "</strong> (" + d.startStr + " – " + d.endStr + ").</p>" +

    "<div style='background: #F4F8F6; border-radius: 10px; padding: 16px 20px; margin: 18px 0; display: flex; align-items: center; justify-content: space-between;'>" +
    "<div><div style='font-size: 10px; color: #5A6B7C; text-transform: uppercase;'>" + t.healthScore + "</div>" +
    "<div style='font-size: 28px; font-weight: 700; color: " + scoreColor + ";'>" + d.avgHealth + "<span style='font-size:14px;'>/100</span></div></div>" +
    "<div style='font-size: 13px; font-weight: 600; color: " + scoreColor + ";'>" + statusLabel + "</div></div>" +

    "<p style='font-size: 12px; font-weight: 600; color: #14253B; margin-bottom: 8px;'>" + t.emailKeyStats + "</p>" +
    "<table style='width: 100%; border-collapse: collapse; font-size: 12px;'>" +
    "<tr><td style='padding: 4px 0; color: #5A6B7C;'>" + t.pvGenerated + "</td><td style='text-align: right; font-weight: 600;'>" + d.totals.pv.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td style='padding: 4px 0; color: #5A6B7C;'>" + t.totalConsumption + "</td><td style='text-align: right; font-weight: 600;'>" + d.totals.load.toFixed(1) + " " + t.kwh + "</td></tr>" +
    "<tr><td style='padding: 4px 0; color: #5A6B7C;'>" + t.gridIndependence + "</td><td style='text-align: right; font-weight: 600;'>" + d.gridIndependencePct + "%</td></tr>" +
    "<tr><td style='padding: 4px 0; color: #5A6B7C;'>" + t.batteryCycles + "</td><td style='text-align: right; font-weight: 600;'>" + d.batteryCycles + " " + t.cycles + "</td></tr>" +
    "</table>" +

    "<p style='font-size: 11.5px; color: #5A6B7C; margin-top: 18px;'>" + t.emailAttached + "</p>" +

    "<div style='margin-top: 24px; padding-top: 10px; border-top: 1px solid #E0E5EA; font-size: 9px; color: #9AA5B0; text-align: center;'>" +
    t.poweredBy +
    "</div></body></html>";
}

// ─────────────────────────────────────────────────────────────────
// Helpers
// ─────────────────────────────────────────────────────────────────
function getRowsByDateRange(sheet, startDate, endDate) {
  const values = sheet.getDataRange().getValues();
  if (values.length < 2) return [];

  const headers = values[0];
  const rows = [];

  for (let i = 1; i < values.length; i++) {
    const obj = {};
    headers.forEach((h, index) => { obj[h] = values[i][index]; });

    const rawDate = obj.date;
    let date = "";

    if (rawDate instanceof Date) {
      date = formatDate(rawDate);
    } else {
      date = String(rawDate || "").slice(0, 10);
    }

    if (date >= startDate && date <= endDate) {
      obj.date = date;
      rows.push(obj);
    }
  }

  return rows;
}

function formatDate(date) {
  return Utilities.formatDate(
    date,
    Session.getScriptTimeZone(),
    "yyyy-MM-dd"
  );
}

function createWeeklyReportTrigger() {
  ScriptApp.newTrigger("weeklyReport")
    .timeBased()
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();
}

// ─────────────────────────────────────────────────────────────────
// Save raw payload as JSON file to Drive (called on DailySummary success)
// ─────────────────────────────────────────────────────────────────
function saveDriveBackup(data) {
  try {
    const site = data.site || "unknown";
    const date = data.date || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    const isTest = data.event === "TEST_DAILY_SUMMARY";

    // Sanitize site name to a safe folder/file name
    const siteSlug = site.toLowerCase().replace(/[^a-z0-9]+/g, "-").replace(/^-|-$/, "");

    // Timestamp suffix: HHmm in site local time (from payload date + current time)
    // Using script timezone as proxy — close enough for filename uniqueness
    const timeSuffix = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "HHmm");
    const typeTag    = isTest ? "_test" : "";

    // Incremental filename — unique per dump, never overwrites
    // Format: daily_YYYY-MM-DD_HHmm_<siteSlug>[_test].json
    const fileName = "daily_" + date + "_" + timeSuffix + "_" + siteSlug + typeTag + ".json";

    const content = JSON.stringify({
      site:              site,
      date:              date,
      timestamp_written: new Date().toISOString(),
      type:              isTest ? "TEST" : "CONFIRMED",
      source:            "google-apps-script",
      payload:           data
    }, null, 2);

    const blob = Utilities.newBlob(content, "application/json", fileName);

    let folder;
    if (CONFIG.reportFolderId) {
      const rootFolder = DriveApp.getFolderById(CONFIG.reportFolderId);

      // Create or reuse "daily-backups/<siteSlug>" subfolder
      const backupFolderName = "daily-backups";
      let backupRoot;
      const existingRoots = rootFolder.getFoldersByName(backupFolderName);
      backupRoot = existingRoots.hasNext()
        ? existingRoots.next()
        : rootFolder.createFolder(backupFolderName);

      let siteFolder;
      const existingSite = backupRoot.getFoldersByName(siteSlug);
      siteFolder = existingSite.hasNext()
        ? existingSite.next()
        : backupRoot.createFolder(siteSlug);

      folder = siteFolder;
    } else {
      folder = DriveApp.getRootFolder();
    }

    // No overwrite logic — every dump creates a new incremental file
    folder.createFile(blob);

    Logger.log("Drive backup saved: " + fileName);

  } catch (err) {
    // Non-fatal — log and continue
    Logger.log("Drive backup failed: " + err.toString());
  }
}