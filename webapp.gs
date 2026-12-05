/**
 * ============================================================================
 * Our Pursuit — WEB APP BACKEND (v3 — schema-driven application records)
 * ----------------------------------------------------------------------------
 * Add as a NEW script file ("WebApp") in the SAME Apps Script project as your
 * existing Code.gs. The UI lives in an HTML file named exactly: Index
 *
 * Deploy:  Deploy > New deployment > Web app
 *            Execute as: Me   |   Who has access: Anyone
 *
 * v3 changes:
 *   - Record-application form reads EVERY column of the target year sheet
 *     and populates them all (Event_Id auto, smart defaults, S/N auto-number).
 *   - Every field that is a dropdown in the sheet (Month, Category, …) renders
 *     as a dropdown in the app too (choices read from data validation); "Task"
 *     is an event picker that writes the selected event's name to the sheet.
 *   - App renamed to "Our Pursuit".
 *
 * v2 changes:
 *   - "Record application" writes to <YEAR>_<Person> (e.g. 2026_Id), where
 *     YEAR comes from the date applied in the form (defaults to today).
 *     Missing year sheets are created automatically with Row-2 headers,
 *     matching the layout your Code.gs expects (Event_Id in Column B).
 *   - "Applied?" checks now scan EVERY <year>_<person> sheet, so old
 *     records (2025_Id, 2026_Id, …) all count.
 *   - Record-application form supports person + date + optional notes.
 *
 * Reused from Code.gs: CONFIG, COL, isChecked, getDaysRemaining,
 * getAppliedEventIds, getAISummaryMap, generateNextEventId, hasToken,
 * processAddedRow.
 * ============================================================================
 */

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Our Pursuit')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------------------------------------------------------------------------
 * Internal helpers
 * ------------------------------------------------------------------------- */

function wh_lock_() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  return lock;
}

function wh_getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('Sheet tab "' + name + '" not found in the spreadsheet.');
  return sheet;
}

/** 'yyyy-MM-dd' -> Date at noon (timezone-safe). */
function wh_parseDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || '').trim());
  if (!m) return null;
  const d = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]), 12, 0, 0);
  return isNaN(d.getTime()) ? null : d;
}

function wh_normLink_(link) {
  const l = String(link || '').trim();
  if (!l) return '';
  return /^https?:\/\//i.test(l) ? l : 'https://' + l;
}

function wh_validSuit_(s) {
  return ['Id', 'Angel', 'Both'].indexOf(s) !== -1;
}

/** Locates the Event_Id column in a tracker (headers live in Row 2). */
function wh_trackerCols_(sheet) {
  const width = Math.max(sheet.getLastColumn(), 1);
  const headers = sheet.getRange(2, 1, 1, width).getValues()[0]
    .map((h) => String(h || '').trim().toLowerCase());
  let idCol = headers.findIndex((h) => h.indexOf('event') !== -1 && h.indexOf('id') !== -1) + 1;
  if (idCol < 1) idCol = 2; // fallback: Column B, as assumed by Code.gs
  return { headers: headers, idCol: idCol };
}

/** Every tracker sheet for a person: 2025_Id, 2026_Id, 2027_Id … */
function wh_personSheets_(person) {
  const suffix = '_' + person;
  return SpreadsheetApp.getActiveSpreadsheet().getSheets().filter((s) => {
    const n = s.getName();
    return n.length > suffix.length && n.slice(-suffix.length) === suffix;
  });
}

/** Union of applied Event_Ids across ALL year sheets for a person. */
function wh_appliedUnion_(person) {
  const set = new Set();
  wh_personSheets_(person).forEach((s) => {
    getAppliedEventIds(s).forEach((id) => set.add(id));
  });
  return set;
}

/** Get-or-create <year>_<person>. New sheets get Row-2 headers, Col B = Event_Id. */
function wh_trackerFor_(person, year) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = String(year) + '_' + person;
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(2, 1, 1, 5).setValues([
      ['Name', 'Event_Id', 'Date Applied', 'Status', 'Notes'],
    ]);
    sheet.setFrozenRows(2);
    sheet.setColumnWidth(1, 220);
    sheet.setColumnWidth(2, 110);
    sheet.setColumnWidth(3, 120);
    sheet.setColumnWidth(4, 100);
    sheet.setColumnWidth(5, 260);
  }
  return sheet;
}

/* ---------------------------------------------------------------------------
 * READ — full snapshot for the app
 * ------------------------------------------------------------------------- */

function webApp_getData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const eligible = wh_getSheet_(CONFIG.SHEETS.ELIGIBLE);
  const lastRow = eligible.getLastRow();
  const rows = lastRow >= 2 ? eligible.getRange(2, 1, lastRow - 1, 9).getValues() : [];
  const appliedId = wh_appliedUnion_('Id');
  const appliedAngel = wh_appliedUnion_('Angel');
  const aiMap = getAISummaryMap();

  const opportunities = [];
  rows.forEach((r, idx) => {
    const eventId = String(r[COL.EVENT_ID] || '').trim();
    const name = String(r[COL.NAME] || '').trim();
    if (!eventId && !name) return;

    const deadlineRaw = r[COL.DEADLINE];
    const hasDeadline = deadlineRaw instanceof Date && !isNaN(deadlineRaw.getTime());
    const daysLeft = hasDeadline ? getDaysRemaining(deadlineRaw) : null;
    const suitability = String(r[COL.SUITABILITY] || '').trim();
    const ai = (eventId && aiMap[eventId]) || {};

    opportunities.push({
      rowNum: idx + 2,
      eventId: eventId,
      name: name,
      location: String(r[COL.LOCATION] || '').trim(),
      type: String(r[COL.TYPE] || '').trim(),
      deadline: hasDeadline ? Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'yyyy-MM-dd') : '',
      deadlineStr: hasDeadline
        ? Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'EEE, dd MMM yyyy')
        : 'No deadline set',
      daysLeft: daysLeft,
      suitability: suitability,
      link: String(r[COL.LINK] || '').trim(),
      notify: isChecked(r[COL.NOTIFY]),
      reminders: String(r[COL.REMINDERS] || '').trim(),
      appliedId: !!(eventId && appliedId.has(eventId)),
      appliedAngel: !!(eventId && appliedAngel.has(eventId)),
      shortTldr: ai.shortTldr || '',
      fullSummary: ai.fullSummary || '',
    });
  });

  const isOpen = (o) => o.daysLeft !== null && o.daysLeft >= 0;
  const suits = (o, who) => {
    const s = (o.suitability || '').toLowerCase();
    return s === who || s === 'both';
  };

  const stats = {
    open: opportunities.filter(isOpen).length,
    dueSoon: opportunities.filter((o) => isOpen(o) && o.daysLeft <= 7).length,
    applied: opportunities.filter(
      (o) => (suits(o, 'id') && o.appliedId) || (suits(o, 'angel') && o.appliedAngel)
    ).length,
    expired: opportunities.filter((o) => o.daysLeft !== null && o.daysLeft < 0).length,
    alertsOff: opportunities.filter((o) => !o.notify).length,
    openUnappliedId: opportunities.filter((o) => isOpen(o) && suits(o, 'id') && !o.appliedId).length,
    openUnappliedAngel: opportunities.filter((o) => isOpen(o) && suits(o, 'angel') && !o.appliedAngel)
      .length,
  };

  return {
    opportunities: opportunities,
    stats: stats,
    updated: Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'dd MMM yyyy, HH:mm'),
  };
}

/* ---------------------------------------------------------------------------
 * DROPDOWN CHOICES — reads the Type column's data validation from the sheet
 * so the app's Type select always mirrors the spreadsheet exactly (if you
 * change the dropdown options in the sheet, the app picks them up on reload).
 * Returns { type: [...] } — type is null when no validation is found.
 * ------------------------------------------------------------------------- */

function webApp_getChoices() {
  const sheet = wh_getSheet_(CONFIG.SHEETS.ELIGIBLE);
  const col = COL.TYPE + 1;
  const scanTo = Math.min(Math.max(sheet.getLastRow(), 1), 100);

  let choices = null;
  for (let r = 1; r <= scanTo && !choices; r++) {
    const dv = sheet.getRange(r, col).getDataValidation();
    if (dv) {
      const c = dv.getChoices();
      if (c && c.length) choices = c;
    }
  }
  return { type: choices };
}

/* ---------------------------------------------------------------------------
 * CREATE — add a new opportunity (auto Event_Id, optional instant notify)
 * ------------------------------------------------------------------------- */

function webApp_addOpportunity(payload) {
  payload = payload || {};
  const name = String(payload.name || '').trim();
  const deadlineDate = wh_parseDate_(payload.deadline);
  const suitability = String(payload.suitability || '').trim();

  if (!name) throw new Error('Name is required.');
  if (!deadlineDate) throw new Error('A valid deadline date is required.');
  if (!wh_validSuit_(suitability)) throw new Error('Choose Suitability: Id, Angel or Both.');

  const lock = wh_lock_();
  try {
    const sheet = wh_getSheet_(CONFIG.SHEETS.ELIGIBLE);
    const eventId = generateNextEventId(sheet);

    sheet.appendRow([
      eventId,
      name,
      String(payload.location || '').trim(),
      String(payload.type || '').trim(),
      deadlineDate,
      suitability,
      wh_normLink_(payload.link),
      false,
      '',
    ]);
    const rowNum = sheet.getLastRow();

    let warning = '';
    if (payload.notify) {
      sheet.getRange(rowNum, COL.NOTIFY + 1).setValue(true);
      processAddedRow(sheet, rowNum);
      const reminders = String(sheet.getRange(rowNum, COL.REMINDERS + 1).getValue() || '');
      if (!hasToken(reminders, 'Added')) {
        warning =
          'Opportunity saved, but NO email was sent — check the required fields and suitability.';
      }
    }
    return { ok: true, eventId: eventId, rowNum: rowNum, warning: warning };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------------------------------------------------------------------
 * UPDATE — edit an existing opportunity (columns B-G)
 * ------------------------------------------------------------------------- */

function webApp_updateOpportunity(rowNum, payload) {
  rowNum = Number(rowNum);
  payload = payload || {};
  const name = String(payload.name || '').trim();
  const deadlineDate = wh_parseDate_(payload.deadline);
  const suitability = String(payload.suitability || '').trim();

  if (!name) throw new Error('Name is required.');
  if (!deadlineDate) throw new Error('A valid deadline date is required.');
  if (!wh_validSuit_(suitability)) throw new Error('Choose Suitability: Id, Angel or Both.');

  const lock = wh_lock_();
  try {
    const sheet = wh_getSheet_(CONFIG.SHEETS.ELIGIBLE);
    if (!(rowNum >= 2 && rowNum <= sheet.getLastRow())) {
      throw new Error('Row not found in the Eligible List.');
    }

    let eventId = String(sheet.getRange(rowNum, COL.EVENT_ID + 1).getValue() || '').trim();
    if (!eventId) {
      eventId = generateNextEventId(sheet);
      sheet.getRange(rowNum, COL.EVENT_ID + 1).setValue(eventId);
    }

    sheet.getRange(rowNum, COL.NAME + 1, 1, 6).setValues([
      [
        name,
        String(payload.location || '').trim(),
        String(payload.type || '').trim(),
        deadlineDate,
        suitability,
        wh_normLink_(payload.link),
      ],
    ]);
    return { ok: true, eventId: eventId };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------------------------------------------------------------------
 * NOTIFY TOGGLE — writes Col H and runs the same logic as your checkbox
 * ------------------------------------------------------------------------- */

function webApp_setNotify(rowNum, checked) {
  rowNum = Number(rowNum);
  checked = !!checked;

  const lock = wh_lock_();
  try {
    const sheet = wh_getSheet_(CONFIG.SHEETS.ELIGIBLE);
    if (!(rowNum >= 2 && rowNum <= sheet.getLastRow())) {
      throw new Error('Row not found in the Eligible List.');
    }
    sheet.getRange(rowNum, COL.NOTIFY + 1).setValue(checked);

    let warning = '';
    if (checked) {
      processAddedRow(sheet, rowNum);
      const reminders = String(sheet.getRange(rowNum, COL.REMINDERS + 1).getValue() || '');
      if (!hasToken(reminders, 'Added')) {
        warning = 'Saved, but no email was sent — check required fields, deadline and suitability.';
      }
    }
    return { ok: true, warning: warning };
  } finally {
    lock.releaseLock();
  }
}

/* ---- Dropdown choices ----
 * Table columns ("Edit column type" dropdowns) expose NO cell-level data
 * validation, so the classic read finds nothing on them. Sources, in order:
 *   1. Table definitions via the Sheets API (enable: Settings → Services →
 *      Sheets API) — reads the column type + ONE_OF_LIST options directly.
 *   2. Classic cell data validation (plain, non-table sheets).
 *   3. Copy-probe: a COPY of a table cell does carry its dropdown — copy a
 *      few cells of the column to a scratch sheet and read the copy.
 */

function wh_dvChoices_(dv) {
  if (!dv) return null;
  try {
    const c = dv.getChoices();
    if (c && c.length) return c.map((s) => String(s).trim()).filter(Boolean);
  } catch (err) { /* not a list-type validation */ }
  try {
    const type = String(dv.getCriteriaType() || '');
    if (type.indexOf('RANGE') !== -1) {
      const ranges = dv.getCriteriaValues() || [];
      const out = [];
      ranges.forEach((rg) => {
        if (rg && typeof rg.getValues === 'function') {
          rg.getValues().forEach((rowVals) => {
            rowVals.forEach((v) => {
              const s = String(v || '').trim();
              if (s && out.indexOf(s) === -1) out.push(s);
            });
          });
        }
      });
      if (out.length) return out;
    }
  } catch (err2) { /* ignore */ }
  return null;
}

/** Classic data-validation scan down a column (fixed depth). */
function wh_columnChoices_(sheet, col, scanTo) {
  for (let r = 1; r <= scanTo; r++) {
    const got = wh_dvChoices_(sheet.getRange(r, col).getDataValidation());
    if (got) return got;
  }
  return null;
}

/** Table dropdown options keyed by 1-based column number (Sheets API). */
function wh_tableDropdownMap_(sheet) {
  const map = {};
  if (typeof Sheets === 'undefined') return map; // advanced service not enabled
  try {
    const res = Sheets.Spreadsheets.get(sheet.getParent().getId(), {
      fields: 'sheets(properties(sheetId),tables)',
    });
    (res.sheets || []).forEach((sh) => {
      if (!sh.tables || !sh.properties) return;
      if (sh.properties.sheetId !== sheet.getSheetId()) return;
      sh.tables.forEach((t) => {
        const startCol = (t.range && t.range.startColumnIndex) || 0;
        (t.columnProperties || []).forEach((cp) => {
          if (String(cp.columnType) !== 'DROPDOWN') return;
          const cond = cp.dataValidationRule && cp.dataValidationRule.condition;
          if (!cond || String(cond.type) !== 'ONE_OF_LIST') return;
          const vals = (cond.values || [])
            .map((v) => String((v && v.userEnteredValue) || '').trim())
            .filter(Boolean);
          if (vals.length) map[startCol + (cp.columnIndex || 0) + 1] = vals;
        });
      });
    });
  } catch (e) { /* service off or API error → fall through */ }
  return map;
}

/** Lazily-created hidden scratch sheet for copy-probes. */
function wh_probeSheet_(ss) {
  const NAME = '__pursuit_probe__';
  const existing = ss.getSheetByName(NAME);
  if (existing) {
    try { ss.deleteSheet(existing); } catch (e) { /* ignore */ }
  }
  const probe = ss.insertSheet(NAME);
  try { probe.hideSheet(); } catch (e) { /* ignore */ }
  return probe;
}

/**
 * Copy-probe: table cells report no validation, but a copy of one does.
 * Copy a few cells of the column to the scratch sheet, read the dropdown
 * off the copy, clear it, move on. Returns null if none carry a list.
 */
function wh_probeChoices_(probe, sheet, col) {
  const lastRow = sheet.getLastRow();
  const end = Math.max(Math.min(lastRow, 12), 3);
  for (let r = 3; r <= end; r++) {
    try {
      const dst = probe.getRange(1, 1);
      sheet.getRange(r, col).copyTo(dst);
      const got = wh_dvChoices_(dst.getDataValidation());
      dst.setDataValidation(null);
      dst.clearContent();
      if (got) return got;
    } catch (e) { /* try next row */ }
  }
  return null;
}

/* --- Achieved Stage: options managed on the app side (Script Properties) --- */

function wh_achievedExtras_() {
  try {
    const raw = PropertiesService.getScriptProperties().getProperty('PURSUIT_ACHIEVED_OPTIONS');
    const arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr.map((s) => String(s).trim()).filter(Boolean) : [];
  } catch (e) {
    return [];
  }
}

function webApp_addAchievedOption(value) {
  value = String(value || '').trim();
  if (!value) throw new Error('Type an option first.');
  const extras = wh_achievedExtras_();
  if (extras.indexOf(value) === -1) {
    extras.push(value);
    PropertiesService.getScriptProperties().setProperty(
      'PURSUIT_ACHIEVED_OPTIONS',
      JSON.stringify(extras)
    );
  }
  return { ok: true, options: extras };
}

/* ---------------------------------------------------------------------------
 * TRACKER SCHEMA — returns every column of a year sheet WITH its dropdown
 * choices (read from the sheet's data validation), plus the event list that
 * powers the "Task" picker. The record form therefore mirrors the sheet
 * exactly — if a column is a dropdown there, it's a dropdown in the app.
 * Does NOT create missing sheets; creation happens only on save.
 * ------------------------------------------------------------------------- */

function webApp_getTrackerSchema(person, year) {
  person = String(person || '').trim();
  if (person !== 'Id' && person !== 'Angel') throw new Error('Person must be Id or Angel.');
  year = Number(year) || new Date().getFullYear();

  const sheetName = String(year) + '_' + person;
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
  const conventional = ['Name', 'Event_Id', 'Date Applied', 'Status', 'Notes'];

  let names = null;
  let idCol = 0;

  if (sheet && sheet.getLastRow() >= 2) {
    const width = Math.max(sheet.getLastColumn(), 1);
    names = sheet
      .getRange(2, 1, 1, width)
      .getValues()[0]
      .map((h) => String(h || '').trim());
    if (names.every((h) => !h)) names = null;
  }

  if (names) {
    idCol =
      names.findIndex(
        (h) => h.toLowerCase().indexOf('event') !== -1 && h.toLowerCase().indexOf('id') !== -1
      ) + 1;
    if (idCol < 1) idCol = 2;
  } else {
    names = conventional.slice();
    idCol = 2;
  }

  // Per-column dropdown choices: table definitions → classic validation →
  // copy-probe (see wh_dvChoices_ block above for why all three exist).
  const scanTo = 100;
  const tableMap = sheet ? wh_tableDropdownMap_(sheet) : {};
  const columns = [];
  let probe = null;
  try {
    names.forEach((name, i) => {
      if (!name) return;
      const colNum = i + 1;
      let choices = null;
      if (sheet) {
        choices = tableMap[colNum] || wh_columnChoices_(sheet, colNum, scanTo);
        if (!choices) {
          if (!probe) probe = wh_probeSheet_(sheet.getParent());
          choices = wh_probeChoices_(probe, sheet, colNum);
        }
      }
      const managed = /achieved|stage/i.test(name);

      // Achieved Stage = app-managed dropdown:
      // sheet choices ∪ existing column values ∪ options added from the app
      if (managed && sheet) {
        const merged = [];
        const push = (v) => {
          const s = String(v || '').trim();
          if (s && merged.indexOf(s) === -1) merged.push(s);
        };
        (choices || []).forEach(push);
        const lr = sheet.getLastRow();
        if (lr >= 3) {
          sheet.getRange(3, colNum, lr - 2, 1).getValues().forEach((row) => push(row[0]));
        }
        wh_achievedExtras_().forEach(push);
        choices = merged.length ? merged : null;
      }

      columns.push({ name: name, choices: choices, col: colNum, managed: managed });
    });
  } finally {
    if (probe) {
      try { probe.getParent().deleteSheet(probe); } catch (e) { /* ignore */ }
    }
  }

  // Event names for the "Task" dropdown (from the Eligible List)
  const eligible = wh_getSheet_(CONFIG.SHEETS.ELIGIBLE);
  const elLast = eligible.getLastRow();
  const events = [];
  if (elLast >= 2) {
    eligible.getRange(2, 1, elLast - 1, 2).getValues().forEach((r) => {
      const nm = String(r[COL.NAME] || '').trim();
      const id = String(r[COL.EVENT_ID] || '').trim();
      if (nm) events.push({ name: nm, id: id });
    });
  }

  return {
    sheet: sheetName,
    exists: !!sheet,
    columns: columns,
    idCol: idCol,
    events: events,
    build: 6,
  };
}

/* ---------------------------------------------------------------------------
 * RECORD APPLICATION — writes <YEAR>_<Person>, YEAR = year of the date
 * applied (the routing date at the top of the form).
 *
 * STRICT 1-1 WITH THE SHEET: every column is written EXACTLY as shown in
 * the form. Blank stays blank — no hidden name/date/status/S-N defaults.
 * The only server-written value is Event_Id (the record key). Task carries
 * the selected event's name (event picker in the form).
 * Creates the year sheet (Row-2 headers) if it doesn't exist yet.
 * ------------------------------------------------------------------------- */

function webApp_recordApplication(eventId, person, appliedOn, name, fields) {
  eventId = String(eventId || '').trim();
  person = String(person || '').trim();
  if (!eventId) throw new Error('This row has no Event_Id yet.');
  if (person !== 'Id' && person !== 'Angel') throw new Error('Person must be Id or Angel.');

  const dateObj = wh_parseDate_(appliedOn) || new Date();
  const year = dateObj.getFullYear();
  const nameStr = String(name || '').trim();
  fields = fields || {};

  const lock = wh_lock_();
  try {
    const target = wh_trackerFor_(person, year);
    const cols = wh_trackerCols_(target);

    // Already recorded in the target sheet?
    const lastRow = target.getLastRow();
    if (lastRow >= 3) {
      const vals = target.getRange(3, cols.idCol, lastRow - 2, 1).getValues();
      for (let i = 0; i < vals.length; i++) {
        if (String(vals[i][0] || '').trim() === eventId) {
          return { ok: true, already: true, sheet: target.getName() };
        }
      }
    }

    // Hint: recorded in a different year's sheet?
    let elsewhere = '';
    wh_personSheets_(person).forEach((sh) => {
      if (elsewhere || sh.getName() === target.getName()) return;
      if (getAppliedEventIds(sh).has(eventId)) elsewhere = sh.getName();
    });

    const nextRow = target.getLastRow() + 1;

    cols.headers.forEach((h, i) => {
      const col = i + 1;
      if (!h) return;
      const key = h;

      if (col === cols.idCol) {
        target.getRange(nextRow, col).setValue(eventId);
        return;
      }

      // Strict 1-1 with the sheet: write exactly what the form shows.
      // Blank stays blank — no hidden name/date/status/S-N defaults.
      let v = fields[key];
      const blank = v === undefined || v === null || String(v).trim() === '';
      if (blank) return;

      if (key.indexOf('date') !== -1) {
        v = wh_parseDate_(v);
        if (!v) return; // unparsable date -> leave the cell blank
      } else {
        v = String(v).trim();
        if (/^(s\/?n|#|no\.?|serial|sn)$/.test(key) && v !== '' && !isNaN(Number(v))) {
          v = Number(v);
        }
      }

      if (v !== '' && v !== null && v !== undefined) {
        target.getRange(nextRow, col).setValue(v);
      }
    });

    return { ok: true, sheet: target.getName(), elsewhere: elsewhere };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------------------------------------------------------------------
 * REMOVE an application record — searches every <year>_<person> sheet
 * ------------------------------------------------------------------------- */

function webApp_unmarkApplied(eventId, person) {
  eventId = String(eventId || '').trim();
  person = String(person || '').trim();
  if (!eventId) throw new Error('This row has no Event_Id yet.');
  if (person !== 'Id' && person !== 'Angel') throw new Error('Person must be Id or Angel.');

  const lock = wh_lock_();
  try {
    let removed = 0;
    const touched = [];
    wh_personSheets_(person).forEach((sh) => {
      const cols = wh_trackerCols_(sh);
      const lastRow = sh.getLastRow();
      if (lastRow < 3) return;
      const vals = sh.getRange(3, cols.idCol, lastRow - 2, 1).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        if (String(vals[i][0] || '').trim() === eventId) {
          sh.deleteRow(i + 3);
          removed++;
          if (touched.indexOf(sh.getName()) === -1) touched.push(sh.getName());
        }
      }
    });
    return { ok: true, removed: removed, sheets: touched };
  } finally {
    lock.releaseLock();
  }
}
