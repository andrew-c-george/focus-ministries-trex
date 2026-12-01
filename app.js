/* FOCUS Ministry Metrics — Tableau Dashboard Extension
 * Reads raw rows from hidden feeder worksheets on the same dashboard and
 * does all filtering/aggregation/rendering here, client-side. Never trust
 * a pre-aggregated number from a feeder — always recompute from raw rows.
 */

(function () {
  "use strict";

  // ---------------------------------------------------------------------
  // Feeder worksheet names — must match exactly what you named them in
  // Tableau. See FEEDER_WORKSHEET_SPEC.md for the column list each one
  // needs.
  // ---------------------------------------------------------------------
  const FEEDERS = {
    VOLUNTEERS: "FEEDER_Volunteers",
    SHINE_ATTENDANCE: "FEEDER_ShineAttendance",
    SHINE_VOLUNTEERS: "FEEDER_ShineVolunteers",
    SHINE_CAFE_VOLUNTEERS: "FEEDER_ShineCafeVolunteers",
    AST_SURVIVORS: "FEEDER_AST_Survivors",
    CARE_NEW_GROUPS: "FEEDER_Care_NewGroups",
    FA_EVENT_ATTENDANCE: "FEEDER_FamilyAdvocacy_EventAttendance",
    CARE_WEEKLY_OVERALL: "FEEDER_Care_WeeklyAttendance_Overall",
    CARE_WEEKLY_BYCAMPUS: "FEEDER_Care_WeeklyAttendance_ByCampus",
    LIBRARY_PATRONS: "FEEDER_Library_Patrons",
    LIBRARY_BOOKSTORE: "FEEDER_Library_BookstoreSales",
    GOALS: "FEEDER_Goals",
  };

  const CURRENT_YEAR = 2026; // bump this each January

  let rawData = {}; // feederKey -> array of row objects
  let goalsByKey = {}; // GoalKey -> {Ministry, GoalLabel, StartingNumber, GoalTarget, Actual2024, Actual2025}

  // ---------------------------------------------------------------------
  // Tableau plumbing
  // ---------------------------------------------------------------------
  document.addEventListener("DOMContentLoaded", () => {
    tableau.extensions.initializeAsync().then(main).catch((err) => {
      renderFatalError(err);
    });
  });

  async function main() {
    await refreshAll();

    document.getElementById("refreshBtn").addEventListener("click", refreshAll);

    document.getElementById("careCampusSelect").addEventListener("change", renderScorecard);
  }

  // renderScorecard() runs the per-goal calculations as a side effect
  // (populating astFlaggedAmbiguousDates etc.), so it must run before
  // renderDiagnosticPanel() for that panel to show current flags.
  async function refreshAll() {
    await loadAllFeeders();
    buildGoalsLookup();
    renderScorecard();
    renderDiagnosticPanel();
  }

  async function loadAllFeeders() {
    const dashboard = tableau.extensions.dashboardContent.dashboard;
    const names = Object.values(FEEDERS);
    const results = await Promise.all(
      names.map((name) => readWorksheet(dashboard, name))
    );
    rawData = {};
    Object.keys(FEEDERS).forEach((key, i) => {
      rawData[key] = results[i];
    });
  }

  // Reads a worksheet by name and returns an array of plain row objects,
  // keyed by column caption, with values coerced to a usable JS type.
  // Returns { rows: [...], error: null } or { rows: [], error: "message" }
  // so a missing/renamed worksheet doesn't blow up the whole extension.
  async function readWorksheet(dashboard, name) {
    const ws = dashboard.worksheets.find((w) => w.name === name);
    if (!ws) {
      return { rows: [], error: `Worksheet "${name}" not found on this dashboard.` };
    }
    try {
      const summary = await ws.getSummaryDataAsync({
        ignoreSelection: true,
        maxRows: 0, // 0 = all rows
      });
      const columns = summary.columns.map((c) => normalizeColumnName(c.fieldName));
      const rows = summary.data.map((row) => {
        const obj = {};
        row.forEach((cell, i) => {
          obj[columns[i]] = coerceCellValue(cell);
        });
        return obj;
      });
      return { rows, error: null };
    } catch (err) {
      return { rows: [], error: String(err) };
    }
  }

  // Strips a SUM()/AGG()-style wrapper Tableau sometimes puts around a
  // field name, then trims. Per the project's column-matching rule: match
  // exact-normalized before ever falling back to substring.
  function normalizeColumnName(fieldName) {
    return fieldName.replace(/^(SUM|AVG|CNT|CNTD|MIN|MAX|ATTR)\((.+)\)$/i, "$2").trim();
  }

  function coerceCellValue(cell) {
    if (cell.value === null || cell.value === undefined) return null;
    // Date/DateTime cells come through with a formattedValue and a value;
    // keep the raw value for parsing, fall back to formatted text for
    // genuinely unparsable values (e.g. AST's "12-25/1-26" rows).
    return cell.value;
  }

  // ---------------------------------------------------------------------
  // Goals lookup
  // ---------------------------------------------------------------------
  function buildGoalsLookup() {
    goalsByKey = {};
    const { rows } = rawData.GOALS;
    rows.forEach((r) => {
      const key = r["GoalKey"];
      if (!key) return;
      goalsByKey[key] = r;
    });
  }

  function goalTarget(key) {
    const g = goalsByKey[key];
    if (!g) return null;
    return parseNumeric(g["GoalTarget"]); // null covers "TBD"/"N/A" (and any "$"/"," formatting)
  }

  function goalLabel(key, fallback) {
    const g = goalsByKey[key];
    return (g && g["GoalLabel"]) || fallback;
  }

  // ---------------------------------------------------------------------
  // Shared helpers
  // ---------------------------------------------------------------------
  function distinctCount(rows, idField, filterFn) {
    const seen = new Set();
    rows.forEach((r) => {
      if (filterFn && !filterFn(r)) return;
      const id = r[idField];
      if (id !== null && id !== undefined) seen.add(id);
    });
    return seen.size;
  }

  // Parses a Rock/Excel date value into a JS Date, or null if it isn't one.
  function toDate(v) {
    if (v instanceof Date) return v;
    if (typeof v === "number") {
      // Excel/Tableau sometimes hands back a serial date number.
      return new Date(Date.UTC(1899, 11, 30) + v * 86400000);
    }
    if (typeof v === "string") {
      const d = new Date(v);
      if (!isNaN(d.getTime())) return d;
    }
    return null;
  }

  function yearOf(v) {
    const d = toDate(v);
    return d ? d.getUTCFullYear() : null;
  }

  // ISO-ish week key (Sunday-start) for bucketing check-in rows into weeks.
  // Adjust here if Blaine/the team confirms a different week convention.
  //
  // Fixed this pass: the old version had an operator-precedence bug
  // (`a - b % 7 === 0 ? x : y` parses as `(a - (b % 7)) === 0 ? x : y`,
  // not what it looks like) that put every date whose day-of-month is a
  // multiple of 7 (7/14/21/28) in the wrong week bucket. Subtracting
  // getUTCDay() always finds that date's Sunday; no special case needed.
  function weekKey(v) {
    const d = toDate(v);
    if (!d) return null;
    const sunday = new Date(d);
    sunday.setUTCDate(d.getUTCDate() - d.getUTCDay());
    return sunday.toISOString().slice(0, 10);
  }

  // Coerces a value that should be numeric but may have arrived as text
  // with formatting characters (manually-typed tracker cells commonly have
  // "$10,544" or "1,234" as literal text, not a formatted number -- which
  // makes Tableau treat the whole field as a string, so a raw Number(v)
  // on it returns NaN and silently drops out of a sum/average). Strips
  // everything except digits, a leading minus, and a decimal point before
  // parsing. Use this instead of a bare Number(...) for any tracker-sourced
  // numeric field.
  function parseNumeric(v) {
    if (v === null || v === undefined) return null;
    if (typeof v === "number") return Number.isFinite(v) ? v : null;
    const cleaned = String(v).replace(/[^0-9.\-]/g, "");
    if (cleaned === "" || cleaned === "-" || cleaned === ".") return null;
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : null;
  }

  function statusClass(actual, target) {
    if (target === null || target === undefined || !Number.isFinite(target) || target === 0) return "status-unknown";
    const pct = actual / target;
    if (pct >= 1) return "status-green";
    if (pct >= 0.85) return "status-amber";
    return "status-red";
  }

  // ---------------------------------------------------------------------
  // Per-goal calculations — each returns { actual, target, label, y2024, y2025 }
  // ---------------------------------------------------------------------
  let astFlaggedAmbiguousDates = []; // surfaced in the diagnostic panel for Blaine handoff

  function calc_AST_Survivors() {
    const { rows } = rawData.AST_SURVIVORS;
    // "Served" = running caseload, In Process + Complete, regardless of
    // date -- per Andrew. The 2026-only YTD count below is for the
    // dashboard's annual-goal framing.
    //
    // Per Andrew's explicit decision: any row whose Status_Date can't be
    // parsed as a real date (the known "12-25/1-26" RFW cohort, and any
    // future messy entry like "26-Jan") counts as 2026 and gets flagged
    // here for Blaine to review at handoff -- rather than hardcoding one
    // specific string, treat ANY unparsable-but-non-blank date the same
    // way, since staff keep entering new ambiguous formats.
    astFlaggedAmbiguousDates = [];
    const count2026 = rows.filter((r) => {
      const status = r["Status"];
      if (status !== "In Process" && status !== "Complete") return false;
      const raw = getField(r, "Status_Date");
      const parsed = toDate(raw);
      if (parsed) return parsed.getUTCFullYear() === 2026;
      if (raw !== null && raw !== undefined && String(raw).trim() !== "") {
        astFlaggedAmbiguousDates.push({ id: getField(r, "AST_Id"), raw: String(raw) });
        return true; // ambiguous -> counted as 2026 per Andrew's decision
      }
      return false;
    }).length;
    return {
      actual: count2026,
      target: goalTarget("AST_SURVIVORS"),
      label: goalLabel("AST_SURVIVORS", "Survivors Served"),
      y2024: numOrNull(goalsByKey.AST_SURVIVORS, "Actual2024"),
      y2025: numOrNull(goalsByKey.AST_SURVIVORS, "Actual2025"),
    };
  }

  function calc_Volunteers(ministryName, goalKey, defaultLabel) {
    const { rows } = rawData.VOLUNTEERS;
    const count = distinctCount(
      rows.filter((r) => r["Ministry"] === ministryName && r["GroupMemberStatus"] === "Active"),
      "PersonId"
    );
    return {
      actual: count,
      target: goalTarget(goalKey),
      label: goalLabel(goalKey, defaultLabel),
      y2024: numOrNull(goalsByKey[goalKey], "Actual2024"),
      y2025: numOrNull(goalsByKey[goalKey], "Actual2025"),
    };
  }

  function calc_Care_NewGroups() {
    const { rows } = rawData.CARE_NEW_GROUPS;
    const newRows = rows.filter(
      (r) => r["Group Status"] === "New" && yearOf(getField(r, "Start_Date")) === 2026
    );
    const actual = newRows.length;
    const byCampus = {};
    newRows.forEach((r) => {
      const campus = (r["Campus"] || "").toString().trim();
      if (!campus) return;
      byCampus[campus] = (byCampus[campus] || 0) + 1;
    });
    return {
      actual,
      target: goalTarget("CARE_NEWGROUPS"),
      label: goalLabel("CARE_NEWGROUPS", "New Care Groups Launched"),
      y2024: null, // doc's 2024/2025 reference numbers are total active groups, not comparable
      y2025: null,
      byCampus,
    };
  }

  function calc_FA_EventAttendance() {
    const { rows } = rawData.FA_EVENT_ATTENDANCE;
    const actual = rows.reduce((sum, r) => sum + (parseNumeric(r["Attendance This Month"]) ?? 0), 0);
    return {
      actual,
      target: goalTarget("FA_ATTENDANCE"),
      label: goalLabel("FA_ATTENDANCE", "Event Attendance (YTD)"),
      y2024: numOrNull(goalsByKey.FA_ATTENDANCE, "Actual2024"),
      y2025: numOrNull(goalsByKey.FA_ATTENDANCE, "Actual2025"),
    };
  }

  function calc_Care_WeeklyAttendance(campus) {
    let rows, valueField;
    if (!campus || campus === "__CHURCHWIDE__") {
      rows = rawData.CARE_WEEKLY_OVERALL.rows;
      valueField = "Monthly Avg Weekly Attendance";
    } else {
      rows = rawData.CARE_WEEKLY_BYCAMPUS.rows.filter((r) => r["Campus"] === campus);
      valueField = "Attendance";
    }
    const values = rows.map((r) => parseNumeric(r[valueField])).filter((n) => n !== null);
    const actual = values.length ? values.reduce((a, b) => a + b, 0) / values.length : null;
    return {
      actual,
      target: goalTarget("CARE_WEEKLYATTENDANCE"),
      label: goalLabel("CARE_WEEKLYATTENDANCE", "Weekly Group Attendance (avg)"),
      y2024: numOrNull(goalsByKey.CARE_WEEKLYATTENDANCE, "Actual2024"),
      y2025: numOrNull(goalsByKey.CARE_WEEKLYATTENDANCE, "Actual2025"),
      isCampusSplit: !!campus && campus !== "__CHURCHWIDE__",
    };
  }

  function calc_Library_Patrons() {
    const { rows } = rawData.LIBRARY_PATRONS;
    const actual = rows.reduce(
      (sum, r) => sum + (parseNumeric(r["Patrons This Month (from Destiny export)"]) ?? 0),
      0
    );
    return {
      actual,
      target: goalTarget("LIB_PATRONS"),
      label: goalLabel("LIB_PATRONS", "Library Patrons (YTD)"),
      y2024: numOrNull(goalsByKey.LIB_PATRONS, "Actual2024"),
      y2025: numOrNull(goalsByKey.LIB_PATRONS, "Actual2025"),
    };
  }

  function calc_Library_BookstoreSales() {
    const { rows } = rawData.LIBRARY_BOOKSTORE;
    const values = rows
      .map((r) => parseNumeric(r["Monthly Avg Weekly Sales"]))
      .filter((n) => n !== null);
    const actual = values.length ? values.reduce((a, b) => a + b, 0) / values.length : null;
    return {
      actual,
      target: goalTarget("LIB_BOOKSTORE_SALES"),
      label: goalLabel("LIB_BOOKSTORE_SALES", "Bookstore Weekly Sales (avg)"),
      y2024: numOrNull(goalsByKey.LIB_BOOKSTORE_SALES, "Actual2024"),
      y2025: numOrNull(goalsByKey.LIB_BOOKSTORE_SALES, "Actual2025"),
    };
  }

  function calc_Shine_Attendance() {
    const { rows } = rawData.SHINE_ATTENDANCE;
    const byWeek = {};
    rows.forEach((r) => {
      const wk = weekKey(r["StartDateTime"]);
      if (!wk) return;
      if (!byWeek[wk]) byWeek[wk] = new Set();
      if (r["PersonId"] !== null && r["PersonId"] !== undefined) byWeek[wk].add(r["PersonId"]);
    });
    const weekCounts = Object.values(byWeek).map((s) => s.size);
    const actual = weekCounts.length
      ? Math.round(weekCounts.reduce((a, b) => a + b, 0) / weekCounts.length)
      : 0;
    return {
      actual,
      target: goalTarget("SHINE_ATTENDANCE"),
      label: goalLabel("SHINE_ATTENDANCE", "Weekly Attendance"),
      y2024: numOrNull(goalsByKey.SHINE_ATTENDANCE, "Actual2024"),
      y2025: numOrNull(goalsByKey.SHINE_ATTENDANCE, "Actual2025"),
    };
  }

  function calc_Shine_Volunteers() {
    const rosterRows = rawData.SHINE_VOLUNTEERS.rows.filter((r) => r["GroupMemberStatus"] === "Active");
    const cafeRows = rawData.SHINE_CAFE_VOLUNTEERS.rows;
    const ids = new Set();
    rosterRows.forEach((r) => {
      if (r["PersonId"] !== null && r["PersonId"] !== undefined) ids.add(r["PersonId"]);
    });
    cafeRows.forEach((r) => {
      if (r["PersonId"] !== null && r["PersonId"] !== undefined) ids.add(r["PersonId"]);
    });
    return {
      actual: ids.size,
      target: goalTarget("SHINE_UNLEASHED"),
      label: goalLabel("SHINE_UNLEASHED", "New Volunteers"),
      y2024: numOrNull(goalsByKey.SHINE_UNLEASHED, "Actual2024"),
      y2025: numOrNull(goalsByKey.SHINE_UNLEASHED, "Actual2025"),
    };
  }

  // Tableau auto-converts underscores to spaces in field captions (e.g. an
  // Excel column "Status_Date" shows up as "Status Date"), so look up a
  // field by its exact name first, then fall back to the space-converted
  // form before giving up. Use this instead of raw r["Field_Name"] lookups
  // anywhere the original Excel header had an underscore.
  function getField(r, name) {
    if (Object.prototype.hasOwnProperty.call(r, name)) return r[name];
    const spaced = name.replace(/_/g, " ");
    if (Object.prototype.hasOwnProperty.call(r, spaced)) return r[spaced];
    return undefined;
  }

  function numOrNull(goalRow, field) {
    if (!goalRow) return null;
    return parseNumeric(goalRow[field]);
  }

  // ---------------------------------------------------------------------
  // Scorecard data assembly — one entry per ministry, each with its goals
  // ---------------------------------------------------------------------
  function buildScorecardData() {
    const careCampus = document.getElementById("careCampusSelect").value;

    return [
      {
        ministry: "AST",
        goals: [calc_AST_Survivors(), calc_Volunteers("AST", "AST_UNLEASHED", "New Volunteers")],
      },
      {
        ministry: "Care",
        goals: [
          calc_Care_NewGroups(),
          calc_Care_WeeklyAttendance(careCampus),
          calc_Volunteers("Care", "CARE_UNLEASHED", "New Volunteers"),
        ],
      },
      {
        ministry: "Family Advocacy",
        goals: [
          calc_FA_EventAttendance(),
          calc_Volunteers("Family Advocacy", "FA_UNLEASHED", "New Volunteers"),
        ],
      },
      {
        ministry: "Library & Bookstores",
        goals: [
          calc_Library_Patrons(),
          calc_Library_BookstoreSales(),
          calc_Volunteers("Library & Bookstores", "LIB_UNLEASHED", "New Volunteers"),
        ],
      },
      {
        ministry: "Shine",
        goals: [calc_Shine_Attendance(), calc_Shine_Volunteers()],
      },
    ];
  }

  // ---------------------------------------------------------------------
  // Rendering
  // ---------------------------------------------------------------------
  function fmt(n) {
    if (n === null || n === undefined || Number.isNaN(n)) return "—";
    return Math.round(n).toLocaleString("en-US");
  }

  function renderScorecard() {
    const data = buildScorecardData();
    const container = document.getElementById("scorecard");
    container.innerHTML = "";

    data.forEach((ministryGroup) => {
      const section = document.createElement("div");
      section.className = "ministry-section";

      const heading = document.createElement("h2");
      heading.textContent = ministryGroup.ministry;
      section.appendChild(heading);

      const table = document.createElement("table");
      table.className = "goal-table";
      const thead = document.createElement("thead");
      thead.innerHTML =
        "<tr><th>Goal</th><th>2024</th><th>2025</th><th>2026 Actual</th><th>2026 Target</th><th>Status</th></tr>";
      table.appendChild(thead);

      const tbody = document.createElement("tbody");
      ministryGroup.goals.forEach((g) => {
        const tr = document.createElement("tr");
        const cls = statusClass(g.actual, g.target);
        tr.innerHTML = `
          <td>${g.label}</td>
          <td>${fmt(g.y2024)}</td>
          <td>${fmt(g.y2025)}</td>
          <td>${fmt(g.actual)}</td>
          <td>${g.target === null ? "TBD" : fmt(g.target)}</td>
          <td><span class="pill ${cls}">${statusText(cls)}</span></td>
        `;
        tbody.appendChild(tr);
      });
      table.appendChild(tbody);
      section.appendChild(table);
      container.appendChild(section);
    });
  }

  function statusText(cls) {
    switch (cls) {
      case "status-green":
        return "On Track";
      case "status-amber":
        return "At Risk";
      case "status-red":
        return "Behind Pace";
      default:
        return "Pending Goal";
    }
  }

  function renderDiagnosticPanel() {
    const panel = document.getElementById("dataCheckPanel");
    panel.innerHTML = "<strong>DATA CHECK</strong><br/>";
    Object.keys(FEEDERS).forEach((key) => {
      const feed = rawData[key];
      const name = FEEDERS[key];
      const row = document.createElement("div");
      row.className = "data-check-row " + (feed.error || feed.rows.length === 0 ? "data-check-bad" : "data-check-ok");
      row.textContent = feed.error
        ? `${name}: ERROR — ${feed.error}`
        : `${name}: ${feed.rows.length} rows`;
      panel.appendChild(row);
    });
    if (astFlaggedAmbiguousDates.length) {
      const flagRow = document.createElement("div");
      flagRow.className = "data-check-row data-check-flag";
      flagRow.textContent =
        `AST: ${astFlaggedAmbiguousDates.length} row(s) with an unparsable Status Date, counted as 2026 ` +
        `(flag for Blaine) — IDs: ` +
        astFlaggedAmbiguousDates.map((f) => `${f.id || "?"} ("${f.raw}")`).join(", ");
      panel.appendChild(flagRow);
    }

    // TEMP DEBUG — remove once the Volunteers (every "New Volunteers" goal
    // reading 0) and Shine Attendance (reading 0 despite 22k+ rows) causes
    // are confirmed. Prints the raw first row of each suspect feeder,
    // exactly as Tableau handed it back, so the real field names/values
    // can be read off-screen instead of guessed at.
    ["VOLUNTEERS", "SHINE_ATTENDANCE"].forEach((key) => {
      const feed = rawData[key];
      if (feed && feed.rows.length) {
        const dbg = document.createElement("div");
        dbg.className = "data-check-row data-check-flag";
        dbg.textContent = `DEBUG ${FEEDERS[key]} row[0]: ${JSON.stringify(feed.rows[0])}`;
        panel.appendChild(dbg);
      }
    });
  }

  function renderFatalError(err) {
    document.body.innerHTML =
      '<div style="padding:16px;color:#b00;font-family:sans-serif;">Extension failed to initialize: ' +
      String(err) +
      "</div>";
  }
})();
