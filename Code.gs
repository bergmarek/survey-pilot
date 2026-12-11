/**
 * Receiver for the survey's review copy (GitHub Pages) -> this Google Sheet.
 *
 * Setup (once):
 *   1. Create a new Google Sheet. Extensions -> Apps Script. Replace the code with this file. Save.
 *   2. Deploy -> New deployment -> type "Web app".
 *        Execute as: Me.   Who has access: Anyone.
 *      Deploy, authorise with your Google account, and copy the Web app URL (ends in /exec).
 *   3. Put that URL in CONFIG.sheetUrl in index.html.
 *
 * Each completed response adds:
 *   - one row to the sheet "responses <schema version>" (same columns as responses.csv,
 *     plus back_clicks, cond_switches, active_s and received_at);
 *   - one row to "paradata" with the full JSON record (per-question timestamps and event log),
 *     split over several cells if it is longer than a cell can hold.
 * Responses already in the sheet (same response_id) are ignored, so a resend never duplicates.
 */

const EXTRA = ['back_clicks', 'cond_switches', 'active_s', 'received_at'];
const CELL_MAX = 45000;

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const rec = JSON.parse(e.postData.contents);
    const id = rec && rec.flat && rec.flat.response_id;
    if (!/^[A-Z0-9]{4}-[A-Z0-9]{4}$/.test(String(id)) || !Array.isArray(rec.columns) || rec.columns.length > 300) {
      return out({ ok: false, error: 'not a survey record' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const name = ('responses ' + String(rec.flat.schema_version || '')).slice(0, 90);
    const sh = ss.getSheetByName(name) || ss.insertSheet(name, 0);
    const cols = rec.columns.map(String).concat(EXTRA);
    if (sh.getLastRow() === 0) {
      sh.appendRow(cols);
      sh.setFrozenRows(1);
    }
    if (sh.getLastRow() > 1) {
      const ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map((r) => r[0]);
      if (ids.indexOf(id) !== -1) return out({ ok: true, duplicate: true });
    }
    const now = new Date().toISOString();
    const extra = Object.assign({}, rec.extra || {}, { received_at: now });
    sh.appendRow(cols.map((c) => cell(c in rec.flat ? rec.flat[c] : extra[c])));

    const pd = ss.getSheetByName('paradata') || ss.insertSheet('paradata');
    if (pd.getLastRow() === 0) {
      pd.appendRow(['response_id', 'received_at', 'full_json (continues in the next cells if long)']);
      pd.setFrozenRows(1);
    }
    const json = JSON.stringify(rec.full || {});
    const parts = [];
    for (let i = 0; i < json.length; i += CELL_MAX) parts.push("'" + json.slice(i, i + CELL_MAX));
    pd.appendRow([id, now].concat(parts));
    return out({ ok: true });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Deletes every test response (is_test = 1, from links with ?test=1) from all "responses …" tabs,
 * and the matching rows in "paradata". Run it from the Apps Script editor: choose deleteTestRows, press Run.
 * The result is shown in the execution log. Undo with File -> Version history in the sheet if needed.
 */
function deleteTestRows() {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ids = [];
    ss.getSheets().filter((sh) => sh.getName().indexOf('responses ') === 0).forEach((sh) => {
      const v = sh.getDataRange().getValues();
      if (v.length < 2) return;
      const testCol = v[0].indexOf('is_test'), idCol = v[0].indexOf('response_id');
      if (testCol < 0 || idCol < 0) return;
      for (let r = v.length - 1; r >= 1; r--) {
        if (String(v[r][testCol]) === '1') {
          ids.push(v[r][idCol] + ' (' + sh.getName() + ')');
          sh.deleteRow(r + 1);
        }
      }
    });
    const bare = ids.map((s) => s.split(' ')[0]);
    const pd = ss.getSheetByName('paradata');
    let pdDeleted = 0;
    if (pd) {
      const v = pd.getDataRange().getValues();
      for (let r = v.length - 1; r >= 1; r--) {
        if (bare.indexOf(String(v[r][0])) !== -1) { pd.deleteRow(r + 1); pdDeleted++; }
      }
    }
    Logger.log('Deleted ' + ids.length + ' test response(s): ' + (ids.join(', ') || 'none') +
               '. Paradata rows deleted: ' + pdDeleted + '.');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return out({ ok: true, info: 'Survey receiver is running. Responses are sent here with POST.' });
}

// Keep text that starts like a formula from being run as one.
function cell(v) {
  if (v === undefined || v === null) return '';
  if (typeof v === 'number' || typeof v === 'boolean') return v;
  const s = String(v);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function out(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
