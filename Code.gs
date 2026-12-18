/**
 * Meta Ads Training & Readiness Check-in — Google Sheet backend
 *
 * SETUP (about 5 minutes)
 * 1. Open the sheet "Meta Ads Training & Readiness Check-in — Responses".
 * 2. Extensions → Apps Script. Delete what's there and paste this whole file. Save.
 * 3. Project Settings (gear icon) → Script properties → Add property:
 *      ADMIN_KEY = a passcode only admins know (used by responses.html)
 * 4. Deploy → New deployment → type "Web app"
 *      Execute as: Me
 *      Who has access: Anyone
 *    Click Deploy, approve the permissions, and copy the Web app URL.
 * 5. Paste that URL into SCRIPT_URL in BOTH form.html and responses.html.
 * 6. If you edit this script later: Deploy → Manage deployments → Edit → Version: New version.
 *    (The URL stays the same.)
 */

const SHEET_NAME = 'Untitled'; // the tab that holds the headers; change if you rename it

const FIELDS = ['name','service','c1_name','c1_deleg','c1_delegNote','c1_access','c1_accessNote',
  'c2_name','c2_deleg','c2_delegNote','c2_access','c2_accessNote',
  'train','score','delay','confidence','helpful','confusing','comments'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// Form submissions
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse(e.postData.contents || '{}');
    if (d.action === 'delete') return deleteRow_(d);
    if (!d.name || !d.service) return json_({ ok: false, error: 'Missing name or service type.' });
    const NUMERIC = ['confidence', 'helpful'];
    const clean = (f, v) => {
      if (NUMERIC.includes(f)) { const n = Number(v); return n >= 1 && n <= 5 ? n : ''; }
      const s = String(v == null ? '' : v).slice(0, 5000);
      // Leading apostrophe keeps it as plain text: stops formulas, and stops
      // Sheets turning answers like "8/10" into a date or "1-2" into a number.
      return s ? "'" + s : '';
    };
    const row = [new Date()].concat(FIELDS.map(f => clean(f, d[f])));
    sheet_().appendRow(row);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function authorized_(given) {
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  return !!key && given === key;
}

// Delete one response (passcode protected). The page sends the row exactly as
// it saw it; only a sheet row with identical contents is deleted, so a changed
// sheet can never cause the wrong response to be removed.
function deleteRow_(d) {
  if (!authorized_(d.key)) return json_({ ok: false, error: 'unauthorized' });
  if (!Array.isArray(d.row)) return json_({ ok: false, error: 'No response given.' });
  const sh = sheet_();
  const values = sh.getDataRange().getDisplayValues();
  const want = JSON.stringify(d.row.map(String));
  for (let i = 1; i < values.length; i++) {
    if (JSON.stringify(values[i]) === want) {
      sh.deleteRow(i + 1);
      return json_({ ok: true });
    }
  }
  return json_({ ok: false, error: 'That response was not found. It may already be deleted.' });
}

// Responses page (passcode protected)
function doGet(e) {
  if (!authorized_(e.parameter && e.parameter.key)) return json_({ ok: false, error: 'unauthorized' });
  const values = sheet_().getDataRange().getDisplayValues();
  return json_({ ok: true, headers: values[0] || [], rows: values.slice(1) });
}
