/**
 * Healthium Leads – shared storage on a Google Sheet.
 *
 * Setup (once):
 *   1. Create a Google Sheet, then Extensions > Apps Script.
 *   2. Replace everything in Code.gs with this file and set ACCESS_CODE below.
 *   3. Deploy > New deployment > type "Web app":
 *        Execute as: Me      Who has access: Anyone
 *   4. Copy the Web app URL (ends in /exec) into the app's Settings.
 *
 * Every phone reads and writes through this script. The Sheet gets one tab per
 * list ("Activities", "Leads"); each record is one row, and new fields become
 * new columns automatically. Rows are never physically deleted: a deleted
 * record keeps its row with deleted = 1, so nothing is lost by accident.
 */

// Team access code: share it only with your team. Change it here and redeploy
// (Deploy > Manage deployments > Edit > Version: New version) to lock people out.
const ACCESS_CODE = 'CHANGE-ME';

const TABS = { activities: 'Activities', leads: 'Leads' };

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (String(p.code || '') !== ACCESS_CODE) return out_({ ok: false, error: 'bad_code' });
  if (p.action === 'ping') return out_({ ok: true, now: Date.now() });
  const since = Number(p.since || 0);
  const res = { ok: true, now: Date.now() };
  Object.keys(TABS).forEach(function (k) { res[k] = read_(TABS[k], since); });
  return out_(res);
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad_json' }); }
  if (String(body.code || '') !== ACCESS_CODE) return out_({ ok: false, error: 'bad_code' });
  const tab = TABS[body.collection];
  if (!tab) return out_({ ok: false, error: 'bad_collection' });
  const records = body.records || (body.record ? [body.record] : []);
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = sheet_(tab);
    records.forEach(function (r) { upsert_(sh, r); });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return out_({ ok: true, now: Date.now(), saved: records.length });
}

function sheet_(name) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, 3).setValues([['id', 'serverTs', 'deleted']]);
    sh.setFrozenRows(1);
    sh.getRange('1:1').setFontWeight('bold');
    // Plain text everywhere, so phone numbers keep their + and leading 0
    sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat('@');
  }
  return sh;
}

function headers_(sh) {
  const lc = sh.getLastColumn();
  return lc ? sh.getRange(1, 1, 1, lc).getValues()[0].map(String) : [];
}

function upsert_(sh, r) {
  if (!r || !r.id) return;
  let h = headers_(sh);
  const extra = Object.keys(r).filter(function (k) { return h.indexOf(k) < 0 && k !== 'code'; });
  if (extra.length) {
    if (sh.getMaxColumns() < h.length + extra.length) sh.insertColumnsAfter(sh.getMaxColumns(), h.length + extra.length - sh.getMaxColumns());
    sh.getRange(1, h.length + 1, sh.getMaxRows(), extra.length).setNumberFormat('@');
    sh.getRange(1, h.length + 1, 1, extra.length).setValues([extra]);
    h = h.concat(extra);
  }
  const last = sh.getLastRow();
  const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (x) { return String(x[0]); }) : [];
  const idx = ids.indexOf(String(r.id));
  const rec = Object.assign({}, r, { serverTs: Date.now() });
  const cell = function (v) { return v === null || v === undefined ? '' : String(v); };
  if (idx < 0) {
    const row = last + 1;
    sh.getRange(row, 1, 1, h.length).setNumberFormat('@')
      .setValues([h.map(function (k) { return cell(rec[k]); })]);
  } else {
    const rng = sh.getRange(idx + 2, 1, 1, h.length);
    const cur = rng.getValues()[0];
    rng.setValues([h.map(function (k, i) { return k in rec ? cell(rec[k]) : cur[i]; })]);
  }
}

function read_(tab, since) {
  const sh = SpreadsheetApp.getActive().getSheetByName(tab);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getDisplayValues();
  const h = v[0];
  const si = h.indexOf('serverTs');
  return v.slice(1)
    .filter(function (row) { return row[0] && Number(row[si]) > since; })
    .map(function (row) {
      const o = {};
      h.forEach(function (k, i) { if (k && row[i] !== '') o[k] = row[i]; });
      return o;
    });
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Run once from the editor (select "authorize" > Run) to grant the script access to this Sheet. */
function authorize() {
  sheet_(TABS.activities);
  sheet_(TABS.leads);
}
