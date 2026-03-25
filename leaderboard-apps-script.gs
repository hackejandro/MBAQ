/**
 * ════════════════════════════════════════════════════════════════
 *  EUAQU — Leaderboard via Google Apps Script
 *
 *  SETUP INSTRUCTIONS
 *  ─────────────────────────────────────────────────────────────
 *  1. Go to https://sheets.google.com and create a new spreadsheet.
 *     Name it anything (e.g. "EUAQU Leaderboard").
 *
 *  2. In the spreadsheet, go to Extensions → Apps Script.
 *     Delete any existing code and paste this entire file.
 *
 *  3. Click Save (💾), then click Deploy → New deployment.
 *     - Type: Web app
 *     - Execute as: Me
 *     - Who has access: Anyone
 *     Click Deploy and copy the Web App URL.
 *
 *  4. In index.html, find this line near the top of the <script>:
 *         const APPS_SCRIPT_URL = '';
 *     Replace the empty string with your Web App URL, e.g.:
 *         const APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycb.../exec';
 *
 *  5. Push the updated index.html to GitHub — done! ✅
 *
 *  NOTE: Every time you edit this script you must create a NEW
 *  deployment (or "Manage deployments" → redeploy) for changes
 *  to take effect. The URL stays the same.
 * ════════════════════════════════════════════════════════════════
 */

const SHEET_NAME    = 'Scores';
const MAX_ROWS      = 1000;   // Cap rows so the sheet stays tidy
const TOP_N         = 10;     // How many entries to return

// ── Headers ──────────────────────────────────────────────────
const HEADERS = ['Timestamp', 'Name', 'Score', 'Correct', 'MaxScore'];

// ── Helpers ──────────────────────────────────────────────────
function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    // Format header row
    sheet.getRange(1, 1, 1, HEADERS.length)
         .setFontWeight('bold')
         .setBackground('#7c5cf6')
         .setFontColor('#ffffff');
    sheet.setColumnWidth(1, 180); // Timestamp
    sheet.setColumnWidth(2, 180); // Name
  }
  return sheet;
}

function corsHeaders() {
  return ContentService.createTextOutput()
    .setMimeType(ContentService.MimeType.JSON);
}

// ── POST — receive a new score ────────────────────────────────
function doPost(e) {
  try {
    const data  = JSON.parse(e.postData.contents);
    const name  = String(data.name  || 'Anonymous').substring(0, 60).trim();
    const score = Number(data.score)   || 0;
    const correct = Number(data.correct) || 0;
    const maxScore = Number(data.maxScore) || 150;
    const ts = new Date().toISOString();

    const sheet = getOrCreateSheet();
    sheet.appendRow([ts, name, score, correct, maxScore]);

    // Trim sheet if it grows too large (keep header + newest MAX_ROWS rows)
    const lastRow = sheet.getLastRow();
    if (lastRow > MAX_ROWS + 1) {
      sheet.deleteRow(2); // delete oldest entry (row 2, after header)
    }

    const output = ContentService
      .createTextOutput(JSON.stringify({ success: true }))
      .setMimeType(ContentService.MimeType.JSON);
    return output;

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ success: false, error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ── GET — return top scores ───────────────────────────────────
function doGet(e) {
  try {
    const sheet   = getOrCreateSheet();
    const lastRow = sheet.getLastRow();

    if (lastRow <= 1) {
      // No entries yet
      return ContentService
        .createTextOutput(JSON.stringify([]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // Read all data rows (skip header)
    const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

    const scores = data
      .map(row => ({
        date:     row[0],
        name:     row[1],
        score:    Number(row[2]),
        correct:  Number(row[3]),
        maxScore: Number(row[4]) || 150
      }))
      .filter(r => r.name && !isNaN(r.score))
      .sort((a, b) => b.score - a.score || new Date(a.date) - new Date(b.date))
      .slice(0, TOP_N);

    return ContentService
      .createTextOutput(JSON.stringify(scores))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
