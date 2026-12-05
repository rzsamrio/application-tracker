/**
 * ============================================================================
 * ACTIVITIES AUTOMATION SCRIPT
 * 1. Instant "New Opportunity" Email + Gemini AI Enrichment + .ics (on Notify? check)
 * 2. Daily Deadline Reminders (7d, 3d, 1d before deadline if unapplied) + .ics
 * 3. Every-7-Days Compiled Digest (all unapplied & unexpired opportunities)
 * ============================================================================
 */

const CONFIG = {
  SHEETS: {
    ELIGIBLE: 'Eligible List',
    AI: 'AI',
    TRACKER_ID: '2026_Id',
    TRACKER_ANGEL: '2026_Angel',
  },
  EMAILS: {
    Id: 'p1@gmail.com',
    Angel: 'p2@gmail.com',
  },
  REMINDER_DAYS: [7, 3, 1],
  GEMINI_MODEL: 'gemini-3.5-flash-lite',
  TIMEZONE: 'Africa/Lagos',
};

// Column indices (0-based) for Eligible List
const COL = {
  EVENT_ID: 0,      // A
  NAME: 1,          // B
  LOCATION: 2,      // C
  TYPE: 3,          // D
  DEADLINE: 4,      // E
  SUITABILITY: 5,   // F
  LINK: 6,          // G
  NOTIFY: 7,        // H
  REMINDERS: 8,     // I
};

/**
 * Adds a custom menu to the Google Sheet toolbar.
 */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🔔 Event Alerts')
    .addItem('Run Daily Deadline Check Now', 'runDailyDeadlineCheck')
    .addItem('Send 7-Day Digest Now', 'runWeeklyDigest')
    .addSeparator()
    .addItem('Install / Reset Automated Triggers', 'setupTriggers')
    .addToUi();
}

/**
 * One-click trigger setup (only replaces triggers managed by this script).
 */
function setupTriggers() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const managedHandlers = ['handleEdit', 'runDailyDeadlineCheck', 'runWeeklyDigest'];

  ScriptApp.getProjectTriggers()
    .filter((t) => managedHandlers.includes(t.getHandlerFunction()))
    .forEach((t) => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger('handleEdit')
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ScriptApp.newTrigger('runDailyDeadlineCheck')
    .timeBased()
    .inTimezone(CONFIG.TIMEZONE)
    .everyDays(1)
    .atHour(8)
    .create();

  ScriptApp.newTrigger('runWeeklyDigest')
    .timeBased()
    .inTimezone(CONFIG.TIMEZONE)
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(8)
    .create();

  SpreadsheetApp.getUi().alert(
    'Triggers Installed!',
    `Automated triggers are now active (${CONFIG.TIMEZONE}):\n` +
      '• Instant email on Notify? check\n' +
      '• Daily deadline check (8:00 AM)\n' +
      '• Weekly compiled digest (Mondays 8:00 AM)',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/**
 * ============================================================================
 * WORKFLOW A: INSTANT NOTIFICATION + AI ENRICHMENT (Installable onEdit)
 * Supports both single-cell checkbox clicks and multi-row pastes into Col H.
 * ============================================================================
 */
function handleEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONFIG.SHEETS.ELIGIBLE) return;

  const startRow = e.range.getRow();
  const numRows = e.range.getNumRows();
  const startCol = e.range.getColumn();
  const endCol = startCol + e.range.getNumColumns() - 1;
  if (startRow + numRows - 1 < 2) return;

  const nameCol = COL.NAME + 1;     // Col B = 2
  const notifyCol = COL.NOTIFY + 1; // Col H = 8

  const touchesName = nameCol >= startCol && nameCol <= endCol;
  const touchesNotify = notifyCol >= startCol && notifyCol <= endCol;
  if (!touchesName && !touchesNotify) return;

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) {
    Logger.log('handleEdit skipped: could not acquire script lock within 15s.');
    SpreadsheetApp.getActiveSpreadsheet().toast(
      'Another automation is currently running. Please retry in a moment.',
      'Busy',
      5
    );
    return;
  }

  try {
    const editedValues = e.range.getValues();

    // 1. Auto-assign Event_Id when Name (Col B) is filled and Event_Id (Col A) is blank
    if (touchesName) {
      const nameOffset = nameCol - startCol;
      for (let i = 0; i < numRows; i++) {
        const rowNum = startRow + i;
        if (rowNum < 2) continue;
        const nameVal = String(editedValues[i][nameOffset] || '').trim();
        if (!nameVal) continue;

        const idCell = sheet.getRange(rowNum, COL.EVENT_ID + 1);
        if (!String(idCell.getValue() || '').trim()) {
          idCell.setValue(generateNextEventId(sheet));
        }
      }
    }

    // 2. Process Notify? (Col H) checkmarks
    if (touchesNotify) {
      const notifyOffset = notifyCol - startCol;
      for (let i = 0; i < numRows; i++) {
        const rowNum = startRow + i;
        if (rowNum < 2) continue;
        if (!isChecked(editedValues[i][notifyOffset])) continue;

        try {
          Logger.log(`handleEdit processing row ${rowNum} (${i + 1}/${numRows})`);
          processAddedRow(sheet, rowNum);
        } catch (rowErr) {
          Logger.log(`handleEdit error on row ${rowNum}: ${rowErr.stack || rowErr}`);
        }
      }
    }
  } finally {
    lock.releaseLock();
  }
}

function processAddedRow(sheet, rowNum) {
  const rowValues = sheet.getRange(rowNum, 1, 1, 9).getValues()[0];
  let eventId = String(rowValues[COL.EVENT_ID] || '').trim();
  const name = String(rowValues[COL.NAME] || '').trim();
  const location = String(rowValues[COL.LOCATION] || '').trim();
  const type = String(rowValues[COL.TYPE] || '').trim();
  const deadlineRaw = rowValues[COL.DEADLINE];
  const suitability = String(rowValues[COL.SUITABILITY] || '').trim();
  const link = String(rowValues[COL.LINK] || '').trim();
  const remindersSent = String(rowValues[COL.REMINDERS] || '').trim();

  if (!eventId && name) {
    eventId = generateNextEventId(sheet);
    sheet.getRange(rowNum, COL.EVENT_ID + 1).setValue(eventId);
  }

  if (!eventId || !name || !(deadlineRaw instanceof Date) || isNaN(deadlineRaw.getTime())) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `Row ${rowNum}: Fill Event_Id, Name, and a valid Deadline date before checking Notify?.`,
      'Missing Required Fields',
      5
    );
    return;
  }

  if (hasToken(remindersSent, 'Added')) return;

  const recipients = getRecipients(suitability);
  if (recipients.length === 0) {
    SpreadsheetApp.getActiveSpreadsheet().toast(
      `Row ${rowNum}: Check Suitability (Id, Angel, or Both) and ensure CONFIG.EMAILS are valid.`,
      'No Valid Recipients',
      5
    );
    return;
  }

  const aiData = getOrCreateAISummary({ eventId, name, location, type, deadlineRaw, link });

  const deadlineStr = Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'EEE, dd MMM yyyy');
  const daysLeft = getDaysRemaining(deadlineRaw);

  const subject = `🔔 New Opportunity: ${name} (Due ${deadlineStr})`;
  const htmlBody = buildIndividualEmailHtml({
    badgeText: 'NEW OPPORTUNITY',
    badgeColor: '#1d4ed8',
    eventId,
    name,
    location,
    type,
    deadlineStr,
    daysLeft,
    suitability,
    link,
    fullSummary: aiData.fullSummary,
  });

  const icsAttachment = buildIcsAttachment({
    eventId,
    name,
    location,
    type,
    deadlineRaw,
    link,
    fullSummary: aiData.fullSummary,
  });

  recipients.forEach((email) => {
    MailApp.sendEmail({ to: email, subject, htmlBody, attachments: [icsAttachment] });
  });

  const updatedLog = appendToken(remindersSent, 'Added');
  sheet.getRange(rowNum, COL.REMINDERS + 1).setValue(updatedLog);

  SpreadsheetApp.getActiveSpreadsheet().toast(
    `Notification sent for "${name}".`,
    'Sent!',
    5
  );
}

/**
 * ============================================================================
 * WORKFLOW B: DAILY DEADLINE REMINDERS (7d, 3d, 1d before deadline)
 * ============================================================================
 */
function runDailyDeadlineCheck() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(60000);
  } catch (err) {
    Logger.log('runDailyDeadlineCheck skipped: lock never freed within 60s: ' + err);
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const eligibleSheet = ss.getSheetByName(CONFIG.SHEETS.ELIGIBLE);
    if (!eligibleSheet) return;

    const lastRow = eligibleSheet.getLastRow();
    if (lastRow < 2) return;

    const data = eligibleSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const appliedId = getAppliedEventIds(ss.getSheetByName(CONFIG.SHEETS.TRACKER_ID));
    const appliedAngel = getAppliedEventIds(ss.getSheetByName(CONFIG.SHEETS.TRACKER_ANGEL));
    const aiMap = getAISummaryMap();

    data.forEach((rowValues, idx) => {
      const rowNum = idx + 2;
      try {
        const notify = rowValues[COL.NOTIFY];
        const eventId = String(rowValues[COL.EVENT_ID] || '').trim();
        const name = String(rowValues[COL.NAME] || '').trim();
        const location = String(rowValues[COL.LOCATION] || '').trim();
        const type = String(rowValues[COL.TYPE] || '').trim();
        const deadlineRaw = rowValues[COL.DEADLINE];
        const suitability = String(rowValues[COL.SUITABILITY] || '').trim();
        const link = String(rowValues[COL.LINK] || '').trim();
        const remindersSent = String(rowValues[COL.REMINDERS] || '').trim();

        if (!isChecked(notify) || !eventId || !name || !(deadlineRaw instanceof Date) || isNaN(deadlineRaw.getTime())) {
          return;
        }

        const daysLeft = getDaysRemaining(deadlineRaw);
        if (!CONFIG.REMINDER_DAYS.includes(daysLeft)) return;

        const token = `${daysLeft}d`;
        if (hasToken(remindersSent, token)) return;

        const recipients = getUnappliedRecipients(suitability, eventId, appliedId, appliedAngel);
        if (recipients.length === 0) {
          eligibleSheet.getRange(rowNum, COL.REMINDERS + 1).setValue(appendToken(remindersSent, token));
          return;
        }

        // Self-heal: backfill AI summary if a previous transient error skipped saving it
        let summaryObj = aiMap[eventId];
        if (!summaryObj) {
          summaryObj = getOrCreateAISummary({ eventId, name, location, type, deadlineRaw, link });
          aiMap[eventId] = summaryObj;
        }
        const fullSummary = summaryObj.fullSummary || 'No AI summary saved for this event.';

        const deadlineStr = Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'EEE, dd MMM yyyy');
        const urgencyColor = daysLeft === 1 ? '#dc2626' : daysLeft === 3 ? '#ea580c' : '#0284c7';
        const dayLabel = daysLeft === 1 ? '1 DAY LEFT' : `${daysLeft} DAYS LEFT`;

        const subject = `⏰ [${dayLabel}] ${name} — Due ${deadlineStr}`;
        const htmlBody = buildIndividualEmailHtml({
          badgeText: `DEADLINE REMINDER • ${dayLabel}`,
          badgeColor: urgencyColor,
          eventId,
          name,
          location,
          type,
          deadlineStr,
          daysLeft,
          suitability,
          link,
          fullSummary,
        });

        const icsAttachment = buildIcsAttachment({
          eventId,
          name,
          location,
          type,
          deadlineRaw,
          link,
          fullSummary,
        });

        recipients.forEach((email) => {
          MailApp.sendEmail({ to: email, subject, htmlBody, attachments: [icsAttachment] });
        });

        eligibleSheet.getRange(rowNum, COL.REMINDERS + 1).setValue(appendToken(remindersSent, token));
      } catch (rowErr) {
        Logger.log(`runDailyDeadlineCheck error on row ${rowNum}: ${rowErr.stack || rowErr}`);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * WORKFLOW C: EVERY-7-DAYS COMPILED DIGEST (Unapplied & Unexpired)
 * ============================================================================
 */
function runWeeklyDigest() {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(60000);
  } catch (err) {
    Logger.log('runWeeklyDigest skipped: lock never freed within 60s: ' + err);
    return;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const eligibleSheet = ss.getSheetByName(CONFIG.SHEETS.ELIGIBLE);
    if (!eligibleSheet) return;

    const lastRow = eligibleSheet.getLastRow();
    if (lastRow < 2) return;

    const data = eligibleSheet.getRange(2, 1, lastRow - 1, 9).getValues();
    const appliedId = getAppliedEventIds(ss.getSheetByName(CONFIG.SHEETS.TRACKER_ID));
    const appliedAngel = getAppliedEventIds(ss.getSheetByName(CONFIG.SHEETS.TRACKER_ANGEL));
    const aiMap = getAISummaryMap();

    const digestBuckets = { Id: [], Angel: [] };

    data.forEach((rowValues, idx) => {
      const rowNum = idx + 2;
      try {
        const notify = rowValues[COL.NOTIFY];
        const eventId = String(rowValues[COL.EVENT_ID] || '').trim();
        const name = String(rowValues[COL.NAME] || '').trim();
        const location = String(rowValues[COL.LOCATION] || '').trim();
        const type = String(rowValues[COL.TYPE] || '').trim();
        const deadlineRaw = rowValues[COL.DEADLINE];
        const suitabilityNorm = String(rowValues[COL.SUITABILITY] || '').trim().toLowerCase();
        const link = String(rowValues[COL.LINK] || '').trim();

        if (!isChecked(notify) || !eventId || !name || !(deadlineRaw instanceof Date) || isNaN(deadlineRaw.getTime())) {
          return;
        }

        const daysLeft = getDaysRemaining(deadlineRaw);
        if (daysLeft < 0) return;

        // Self-heal: backfill AI summary if missing from Table2
        let summaryObj = aiMap[eventId];
        if (!summaryObj) {
          summaryObj = getOrCreateAISummary({ eventId, name, location, type, deadlineRaw, link });
          aiMap[eventId] = summaryObj;
        }

        const shortTldr = summaryObj.shortTldr || `${type || 'Opportunity'} in ${location || 'N/A'}.`;
        const deadlineStr = Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'dd MMM yyyy');

        const item = { eventId, name, location, type, deadlineStr, daysLeft, link, shortTldr };

        if ((suitabilityNorm === 'id' || suitabilityNorm === 'both') && !appliedId.has(eventId)) {
          digestBuckets.Id.push(item);
        }
        if ((suitabilityNorm === 'angel' || suitabilityNorm === 'both') && !appliedAngel.has(eventId)) {
          digestBuckets.Angel.push(item);
        }
      } catch (rowErr) {
        Logger.log(`runWeeklyDigest error on row ${rowNum}: ${rowErr.stack || rowErr}`);
      }
    });

    Object.keys(digestBuckets).forEach((person) => {
      const items = digestBuckets[person];
      const email = CONFIG.EMAILS[person];
      if (!items.length || !email || email.includes('REPLACE_WITH')) return;

      items.sort((a, b) => a.daysLeft - b.daysLeft);

      const subject = `📋 7-Day Opportunity Digest: ${items.length} Open & Unapplied`;
      const htmlBody = buildDigestEmailHtml(person, items);
      MailApp.sendEmail({ to: email, subject, htmlBody });
    });
  } finally {
    lock.releaseLock();
  }
}

/**
 * ============================================================================
 * GEMINI AI & WEB FETCHING (Table2 on 'AI' Tab)
 * ============================================================================
 */
function getOrCreateAISummary({ eventId, name, location, type, deadlineRaw, link }) {
  const aiMap = getAISummaryMap();
  if (aiMap[eventId]) return aiMap[eventId];

  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  const webText = link ? fetchWebPageText(link) : '';

  let fullSummary = `• Opportunity: ${name} (${type || 'N/A'})\n• Location: ${location || 'N/A'}\n• Note: Check the official link for full eligibility and requirements.`;
  let shortTldr = `${name} (${type || 'Opportunity'}) — check link for details.`;
  let aiOk = false;

  if (apiKey) {
    try {
      const deadlineStr = Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'dd MMM yyyy');
      const prompt = [
        `You are an assistant summarizing an opportunity for a tracking spreadsheet.`,
        `Event Name: ${name}`,
        `Type: ${type || 'N/A'}`,
        `Location: ${location || 'N/A'}`,
        `Deadline: ${deadlineStr}`,
        `Link: ${link || 'None provided'}`,
        webText
          ? `Extracted Webpage Text:\n${webText}`
          : `Webpage text could not be fetched. Summarize based on the event details above and clearly note if details should be verified on the link.`,
        ``,
        `Return ONLY valid JSON with exactly two string keys:`,
        `1. "fullSummary": A clear, structured brief (3-5 concise bullet points covering what it is, who is eligible, benefits/funding if mentioned, and key things to take note of before applying).`,
        `2. "shortTldr": A crisp 1-2 sentence summary (max 35 words) suitable for a weekly digest list.`,
        ``,
        `Formatting for "fullSummary" — each bullet on its own separate line, in exactly this shape:`,
        `• **Label:** text   (example: • **Eligibility:** Open to undergraduate students ... )`,
        `Bold the labels with ** ** markdown. Never merge the bullets into one line.`,
      ].join('\n');

      const url = `https://generativelanguage.googleapis.com/v1beta/models/${CONFIG.GEMINI_MODEL}:generateContent`;
      const payload = {
        contents: [{ parts: [{ text: prompt }] }],
        generationConfig: {
          responseMimeType: 'application/json',
          temperature: 0.2,
        },
      };

      const response = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        headers: { 'x-goog-api-key': apiKey },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true,
      });

      if (response.getResponseCode() === 200) {
        const json = JSON.parse(response.getContentText());
        const rawText = json?.candidates?.[0]?.content?.parts?.[0]?.text || '{}';
        const parsed = JSON.parse(rawText);
        if (parsed.fullSummary && parsed.shortTldr) {
          // Markdown is KEPT: the app (md) and emails (mdToHtml) render it as
          // real bold + line breaks. Only raw sheet cells show the ** markers —
          // spreadsheets can't render markdown, that one surface never will.
          fullSummary = parsed.fullSummary;
          shortTldr = parsed.shortTldr;
          aiOk = true;
        }
      } else {
        Logger.log(`Gemini API error (${response.getResponseCode()}): ${response.getContentText()}`);
      }
    } catch (err) {
      Logger.log(`Gemini processing failed: ${err}`);
    }
  } else {
    Logger.log('GEMINI_API_KEY not found in Script Properties. Using fallback summary.');
  }

  // Only persist if Gemini succeeded, or if no API key is configured (deliberately final fallback).
  // Transient API errors are NOT cached so future runs can retry automatically.
  if (aiOk || !apiKey) {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const aiSheet = ss.getSheetByName(CONFIG.SHEETS.AI);
    if (aiSheet) {
      const nextRow = getFirstEmptyRowInColA(aiSheet);
      aiSheet.getRange(nextRow, 1, 1, 3).setValues([[eventId, fullSummary, shortTldr]]);
    }
  }

  return { fullSummary, shortTldr };
}

function fetchWebPageText(url) {
  try {
    const res = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
    });
    if (res.getResponseCode() !== 200) return '';

    const html = res.getContentText();
    const cleaned = html
      .replace(/<script[\s\S]*?<\/script>/gi, ' ')
      .replace(/<style[\s\S]*?<\/style>/gi, ' ')
      .replace(/<[^>]+>/g, ' ')
      .replace(/\s+/g, ' ')
      .trim();

    return cleaned.substring(0, 12000);
  } catch (err) {
    Logger.log(`Web fetch failed for ${url}: ${err}`);
    return '';
  }
}

/**
 * ============================================================================
 * HELPER FUNCTIONS
 * ============================================================================
 */
function isChecked(val) {
  return val === true || String(val).trim().toUpperCase() === 'TRUE';
}

/**
 * Generates the next unique Event_Id (e.g., EVT-001) by checking
 * existing IDs in both Eligible List and the AI tab so IDs are never reused.
 */
function generateNextEventId(eligibleSheet) {
  const ss = eligibleSheet.getParent();
  const aiSheet = ss.getSheetByName(CONFIG.SHEETS.AI);
  let maxNum = 0;

  const scanColumnA = (sheet, startRow) => {
    if (!sheet || sheet.getLastRow() < startRow) return;
    const vals = sheet.getRange(startRow, 1, sheet.getLastRow() - startRow + 1, 1).getValues();
    vals.forEach(([val]) => {
      const match = String(val || '').trim().match(/^EVT-(\d+)$/i);
      if (match) {
        const num = parseInt(match[1], 10);
        if (num > maxNum) maxNum = num;
      }
    });
  };

  scanColumnA(eligibleSheet, 2);
  scanColumnA(aiSheet, 2);

  return `EVT-${String(maxNum + 1).padStart(3, '0')}`;
}


function getAppliedEventIds(sheet) {
  const set = new Set();
  if (!sheet) return set;
  const lastRow = sheet.getLastRow();
  if (lastRow < 3) return set; // Headers are in Row 2 in 2026_Id & 2026_Angel

  const values = sheet.getRange(3, 2, lastRow - 2, 1).getValues(); // Col B = Event_Id
  values.forEach(([val]) => {
    const id = String(val || '').trim();
    if (id) set.add(id);
  });
  return set;
}

function getAISummaryMap() {
  const map = {};
  const aiSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEETS.AI);
  if (!aiSheet) return map;

  const lastRow = aiSheet.getLastRow();
  if (lastRow < 2) return map; // Assumes Row 1 is the Table2 header

  const values = aiSheet.getRange(2, 1, lastRow - 1, 3).getValues();
  values.forEach(([eventId, fullSummary, shortTldr]) => {
    const id = String(eventId || '').trim();
    if (id) {
      map[id] = {
        fullSummary: String(fullSummary || '').trim(),
        shortTldr: String(shortTldr || '').trim(),
      };
    }
  });
  return map;
}

function getFirstEmptyRowInColA(sheet) {
  // Assumes Row 1 is the header row; starts scanning at Row 2 (index 1).
  const values = sheet.getRange('A:A').getValues();
  for (let i = 1; i < values.length; i++) {
    if (!String(values[i][0] || '').trim()) return i + 1;
  }
  return values.length + 1;
}

function getRecipients(suitability) {
  const norm = String(suitability || '').trim().toLowerCase();
  const list = [];
  if (norm === 'id' || norm === 'both') list.push(CONFIG.EMAILS.Id);
  if (norm === 'angel' || norm === 'both') list.push(CONFIG.EMAILS.Angel);
  return list.filter((e) => e && !e.includes('REPLACE_WITH'));
}

function getUnappliedRecipients(suitability, eventId, appliedId, appliedAngel) {
  const norm = String(suitability || '').trim().toLowerCase();
  const list = [];
  if ((norm === 'id' || norm === 'both') && !appliedId.has(eventId)) {
    list.push(CONFIG.EMAILS.Id);
  }
  if ((norm === 'angel' || norm === 'both') && !appliedAngel.has(eventId)) {
    list.push(CONFIG.EMAILS.Angel);
  }
  return list.filter((e) => e && !e.includes('REPLACE_WITH'));
}

function getDaysRemaining(deadlineDate) {
  const todayStr = Utilities.formatDate(new Date(), CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const deadlineStr = Utilities.formatDate(deadlineDate, CONFIG.TIMEZONE, 'yyyy-MM-dd');
  const todayMs = new Date(`${todayStr}T00:00:00Z`).getTime();
  const deadlineMs = new Date(`${deadlineStr}T00:00:00Z`).getTime();
  return Math.round((deadlineMs - todayMs) / 86400000);
}

function hasToken(logStr, token) {
  if (!logStr) return false;
  return logStr.split(',').map((s) => s.trim()).includes(token);
}

function appendToken(logStr, token) {
  const tokens = logStr ? logStr.split(',').map((s) => s.trim()).filter(Boolean) : [];
  if (!tokens.includes(token)) tokens.push(token);
  return tokens.join(', ');
}

function escapeHtml(str) {
  return String(str || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Markdown → clean PLAIN TEXT (for AI-tab sheet cells and .ics descriptions).
 * Strips **bold**, *italic*, # headings, [text](url) links; normalizes bullets.
 */
function mdToPlain(str) {
  let t = String(str || '');
  t = t.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, '$1 ($2)');  // [text](url) → text (url)
  t = t.replace(/^#{1,6}\s*/gm, '');                        // ## headings → text
  t = t.replace(/^\s*[-*•]\s+/gm, '• ');                    // - or * bullets → •
  t = t.replace(/\*\*\*([^*]+)\*\*\*/g, '$1');
  t = t.replace(/\*\*([^*]+)\*\*/g, '$1');
  t = t.replace(/(^|[^*\n])\*([^*\n]+)\*/g, '$1$2');
  t = t.replace(/`([^`]+)`/g, '$1');
  return t.trim();
}

/**
 * Markdown → safe HTML for email bodies: escape first, then add only our
 * own tags (**bold**, *italic*, # headings, • bullets, line breaks).
 * Renders BOTH new clean text and old stored markdown correctly.
 */
function mdToHtml(str) {
  let t = escapeHtml(str);
  t = t.replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, '$1 ($2)');
  t = t.replace(/^\s*[-*]\s+(.+)$/gm, '• $1');
  t = t.replace(/^#{1,6}\s*(.+)$/gm, '<strong>$1</strong>');
  t = t.replace(/\*\*\*([^*]+)\*\*\*/g, '<strong><em>$1</em></strong>');
  t = t.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
  t = t.replace(/(^|[^*\n])\*([^*\n]+)\*/g, '$1<em>$2</em>');
  t = t.replace(/\n/g, '<br>');
  return t;
}

/**
 * ============================================================================
 * .ICS CALENDAR ATTACHMENT & HTML EMAIL TEMPLATES
 * ============================================================================
 */
function buildIcsAttachment({ eventId, name, location, type, deadlineRaw, link, fullSummary }) {
  const startStr = Utilities.formatDate(deadlineRaw, CONFIG.TIMEZONE, 'yyyyMMdd');
  const nextDay = new Date(deadlineRaw.getTime() + 86400000);
  const endStr = Utilities.formatDate(nextDay, CONFIG.TIMEZONE, 'yyyyMMdd');
  const stampStr = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");

  const escapeIcs = (str) =>
    String(str || '')
      .replace(/\\/g, '\\\\')
      .replace(/;/g, '\\;')
      .replace(/,/g, '\\,')
      .replace(/\r?\n/g, '\\n');

  const descriptionParts = [
    `Event ID: ${eventId}`,
    `Type: ${type || 'N/A'}`,
    link ? `Link: ${link}` : '',
    '',
    mdToPlain(fullSummary || ''),   // calendar descriptions are plain text
  ].filter(Boolean);

  const icsLines = [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//Activities Sheet//Event Alerts//EN',
    'METHOD:PUBLISH',
    'BEGIN:VEVENT',
    `UID:${escapeIcs(eventId)}@activities-sheet`,
    `DTSTAMP:${stampStr}`,
    `DTSTART;VALUE=DATE:${startStr}`,
    `DTEND;VALUE=DATE:${endStr}`,
    `SUMMARY:${escapeIcs(`Deadline: ${name}`)}`,
    `LOCATION:${escapeIcs(location || 'Online / See Link')}`,
    `DESCRIPTION:${escapeIcs(descriptionParts.join('\n'))}`,
    link ? `URL:${link}` : '',
    'BEGIN:VALARM',
    'TRIGGER:-P1D',
    'ACTION:DISPLAY',
    `DESCRIPTION:Reminder: ${escapeIcs(name)} is due tomorrow`,
    'END:VALARM',
    'END:VEVENT',
    'END:VCALENDAR',
  ].filter(Boolean);

  const safeFilename = `${eventId.replace(/[^a-zA-Z0-9_-]/g, '_')}_deadline.ics`;
  return Utilities.newBlob(icsLines.join('\r\n'), 'text/calendar; charset=utf-8', safeFilename);
}

function buildIndividualEmailHtml({
  badgeText,
  badgeColor,
  eventId,
  name,
  location,
  type,
  deadlineStr,
  daysLeft,
  suitability,
  link,
  fullSummary,
}) {
  const formattedSummary = mdToHtml(fullSummary);
  const linkButton = link
    ? `<p style="margin-top:20px;"><a href="${escapeHtml(link)}" style="background:#14532d;color:#ffffff;padding:10px 18px;text-decoration:none;border-radius:6px;font-weight:bold;display:inline-block;">Open Application Link ↗</a></p>`
    : '';

  return `
    <div style="font-family:Arial,sans-serif;max-width:640px;margin:0 auto;color:#1f2937;border:1px solid #e5e7eb;border-radius:8px;overflow:hidden;">
      <div style="background:${badgeColor};color:#ffffff;padding:12px 20px;font-size:12px;font-weight:bold;letter-spacing:0.5px;">
        ${escapeHtml(badgeText)}
      </div>
      <div style="padding:20px;">
        <h2 style="margin:0 0 12px 0;color:#111827;">${escapeHtml(name)}</h2>
        <table style="width:100%;border-collapse:collapse;margin-bottom:16px;font-size:14px;">
          <tr><td style="padding:4px 0;color:#6b7280;width:120px;"><strong>Event ID:</strong></td><td>${escapeHtml(eventId)}</td></tr>
          <tr><td style="padding:4px 0;color:#6b7280;"><strong>Type:</strong></td><td>${escapeHtml(type || 'N/A')}</td></tr>
          <tr><td style="padding:4px 0;color:#6b7280;"><strong>Location:</strong></td><td>${escapeHtml(location || 'N/A')}</td></tr>
          <tr><td style="padding:4px 0;color:#6b7280;"><strong>Deadline:</strong></td><td><strong>${escapeHtml(deadlineStr)}</strong> (${daysLeft} days remaining)</td></tr>
          <tr><td style="padding:4px 0;color:#6b7280;"><strong>Suitability:</strong></td><td>${escapeHtml(suitability)}</td></tr>
        </table>
        <div style="background:#f9fafb;border-left:4px solid ${badgeColor};padding:14px;border-radius:4px;font-size:14px;line-height:1.5;">
          <div style="font-weight:bold;margin-bottom:6px;color:#111827;">AI Brief & Key Notes</div>
          ${formattedSummary}
        </div>
        ${linkButton}
      </div>
    </div>
  `;
}

function buildDigestEmailHtml(person, items) {
  const rowsHtml = items
    .map((item) => {
      const urgencyColor = item.daysLeft <= 3 ? '#dc2626' : item.daysLeft <= 7 ? '#d97706' : '#059669';
      const linkHtml = item.link
        ? `<a href="${escapeHtml(item.link)}" style="color:#1d4ed8;font-weight:bold;text-decoration:none;">Apply ↗</a>`
        : '—';

      return `
        <tr style="border-bottom:1px solid #e5e7eb;">
          <td style="padding:12px 8px;vertical-align:top;">
            <div style="font-weight:bold;color:#111827;">${escapeHtml(item.name)}</div>
            <div style="font-size:12px;color:#6b7280;margin-top:2px;">${escapeHtml(item.type || 'Opportunity')} • ${escapeHtml(item.location || 'N/A')} • ID: ${escapeHtml(item.eventId)}</div>
            <div style="font-size:13px;color:#374151;margin-top:6px;">${mdToHtml(item.shortTldr)}</div>
          </td>
          <td style="padding:12px 8px;vertical-align:top;white-space:nowrap;text-align:right;">
            <div style="font-weight:bold;color:${urgencyColor};">${item.daysLeft}d left</div>
            <div style="font-size:12px;color:#6b7280;">${escapeHtml(item.deadlineStr)}</div>
            <div style="margin-top:6px;">${linkHtml}</div>
          </td>
        </tr>
      `;
    })
    .join('');

  return `
    <div style="font-family:Arial,sans-serif;max-width:680px;margin:0 auto;color:#1f2937;border:1px solid #e5e7eb;border-radius:8px;overflow:hidden;">
      <div style="background:#14532d;color:#ffffff;padding:16px 20px;">
        <h2 style="margin:0;font-size:18px;">7-Day Open Opportunities Digest (${escapeHtml(person)})</h2>
        <p style="margin:4px 0 0 0;font-size:13px;opacity:0.9;">Unapplied & unexpired opportunities sorted by soonest deadline.</p>
      </div>
      <div style="padding:12px 20px;">
        <table style="width:100%;border-collapse:collapse;">
          ${rowsHtml}
        </table>
      </div>
    </div>
  `;
}
