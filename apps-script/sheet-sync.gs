/**
 * Copies the field visits from Supabase into this Google Sheet every 10 minutes.
 *
 * Setup (once): open the Sheet → Extensions → Apps Script, paste this file,
 * put the sync key in SYNC_KEY, save, choose "setup" in the toolbar and press Run,
 * then allow the permissions Google asks for.
 *
 * It fills the tabs "الزيارات" (columns A–Y) and "عينات الأصناف" (A–I) from row 2
 * down. The formula columns to their right are left alone. The sheet mirrors the
 * database: edits typed into A–Y / A–I are replaced on the next sync.
 */
const SB_URL = 'https://rsmgtxihdxcxbznbwrwv.supabase.co';
const SB_KEY = 'sb_publishable_S6Y6zX6FSq5d7VtscIEWGA_99mp1WnB';
const SYNC_KEY = 'PASTE_THE_SYNC_KEY_HERE';
const SHEET_ID = '1iCREJTNhNkMDD_uYA3JVPjYw0enfoHl7-wDBN-eNyNQ';
const TAB_VISITS = 'الزيارات', TAB_SAMPLES = 'عينات الأصناف';
const CONTROLS = 8;
const RES = { pass: 'نجاح', fail: 'فشل', na: 'لا ينطبق' };

/** Run once: creates the 10-minute timer and the menu, then syncs. */
function setup() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'syncVisits')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncVisits').timeBased().everyMinutes(10).create();
  PropertiesService.getScriptProperties().deleteProperty('lastHash');
  syncNow();
}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('مزامنة الزيارات')
    .addItem('مزامنة الآن', 'syncNow')
    .addToUi();
}

function syncNow() {
  PropertiesService.getScriptProperties().deleteProperty('lastHash');
  const n = syncVisits();
  SpreadsheetApp.getActive().toast('تمت المزامنة: ' + n + ' زيارة', 'مزامنة الزيارات', 5);
}

function syncVisits() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return -1;
  try {
    const res = UrlFetchApp.fetch(SB_URL + '/rest/v1/rpc/sheet_export', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { apikey: SB_KEY },
      payload: JSON.stringify({ p_key: SYNC_KEY }),
    });
    if (res.getResponseCode() !== 200) throw new Error('Supabase ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
    const body = res.getContentText();
    // nothing changed since the last run: leave the sheet as it is
    const hash = Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, body, Utilities.Charset.UTF_8));
    const props = PropertiesService.getScriptProperties();
    const visits = JSON.parse(body);
    if (props.getProperty('lastHash') === hash) return visits.length;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const recs = visits.map(v => Object.assign({}, v.data, { id: v.id }));
    writeRows(ss.getSheetByName(TAB_VISITS), 25, recs.map(visitRow));
    writeRows(ss.getSheetByName(TAB_SAMPLES), 9, [].concat(...recs.map(sampleRows)));
    props.setProperty('lastHash', hash);
    props.setProperty('lastSync', new Date().toISOString());
    return visits.length;
  } finally {
    lock.releaseLock();
  }
}

function writeRows(sh, width, rows) {
  if (!sh) throw new Error('tab not found');
  if (rows.length) sh.getRange(2, 1, rows.length, width).setValues(rows);
  const extra = sh.getLastRow() - (rows.length + 1);
  if (extra > 0) sh.getRange(rows.length + 2, 1, extra, width).clearContent();
}

// text that Sheets would read as a formula, or digits that must stay text (codes, IDs)
const t = v => { const s = v == null ? '' : String(v); return /^[=+\-@]/.test(s) ? "'" + s : s; };
const id = v => { const s = t(v); return /^\d+$/.test(s) ? "'" + s : s; };
const codeOf = v => { const m = /^\s*P?(\d{1,4})(?!\d)/i.exec(v || ''); return m ? 'P' + m[1].padStart(4, '0') : ''; };

function visitRow(r) {
  const C = r.controls || [], b = String(r.branch || ''), code = codeOf(b);
  const name = code ? b.replace(/^\s*P?\d{1,4}/i, '').replace(/^[\s\-–—:|]+/, '') : b;
  const notes = C.map((c, i) => c && c.note ? 'البند ' + (i + 1) + ': ' + c.note : '').filter(Boolean).join(' | ');
  const res = [];
  for (let i = 0; i < CONTROLS; i++) res.push(RES[(C[i] || {}).r] || '');
  return [id(r.id), r.date || '', code, t(name), t(r.region), t(r.city), t(r.pharmacist), id(r.pharmacistId), t(r.auditor), t(r.auditType),
    ...res, id((C[2] || {}).drsNo), t((C[2] || {}).cartons), (C[3] || {}).bmDate || '', t(notes), t(r.ncrNo), t(r.ncrSummary), t(r.reason)];
}

function sampleRows(r) {
  return (r.samples || []).map(x => [id(r.id), x.n, x.cat || '', id(x.sku), t(x.name), x.expiry || '', x.f || '', x.g || '', x.h || '']);
}
