/**
 * Drawn to Scale — answer storage.
 *
 * Paste this into Extensions → Apps Script of a Google Sheet you own, then
 * Deploy → New deployment → Web app (Execute as: Me, Who has access: Anyone).
 *
 * Sheets it creates:
 *   Answers      one row per person, one column per question (easy to read)
 *   Attachments  one row per photo / voice memo, with a Google Drive link
 *   State        bookkeeping for resuming (question order, position, notes found)
 * Photos and memos are saved in a Drive folder called "Drawn to Scale uploads".
 */

const ANSWERS = 'Answers';
const ATTACH = 'Attachments';
const STATE = 'State';
const FIXED_COLS = 3; // Name | Last saved | Answered
const TOTAL = 100;

function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'load') return json_(load_(clean_(p.name)));
    return json_({ ok: true, app: 'Drawn to Scale' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'bad_json' }); }
  const name = clean_(body.name);
  if (!name) return json_({ ok: false, error: 'no_name' });
  try {
    if (body.action === 'upload') return json_(upload_(name, body)); // Drive work happens outside the lock
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      if (body.action === 'save') return json_(save_(name, body));
      return json_({ ok: false, error: 'unknown_action' });
    } finally {
      lock.releaseLock();
    }
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* ---------------- actions ---------------- */

function load_(name) {
  if (!name) return { ok: false, error: 'no_name' };
  const st = sheet_(STATE, ['Name', 'Saved state (do not edit)']);
  const sRow = findRow_(st, name);
  if (!sRow) return { ok: true, exists: false };
  const state = JSON.parse(st.getRange(sRow, 2).getValue() || '{}');
  const answers = {};
  const an = answersSheet_();
  const aRow = findRow_(an, name);
  if (aRow) {
    const vals = an.getRange(aRow, FIXED_COLS + 1, 1, TOTAL).getDisplayValues()[0];
    vals.forEach((v, i) => { if (v !== '') answers['q' + (i + 1)] = v; });
  }
  return { ok: true, exists: true, state: state, answers: answers };
}

function save_(name, body) {
  // 1) resumable state: order, pos, eggs (merged), media (merged per question)
  const st = sheet_(STATE, ['Name', 'Saved state (do not edit)']);
  let sRow = findRow_(st, name);
  let state = {};
  if (sRow) state = JSON.parse(st.getRange(sRow, 2).getValue() || '{}');
  const s = body.state || {};
  if (Array.isArray(s.order)) state.order = s.order;
  if (typeof s.pos === 'number') state.pos = s.pos;
  if (s.eggs) state.eggs = Object.assign({}, state.eggs || {}, s.eggs);
  if (s.media) state.media = Object.assign({}, state.media || {}, s.media);
  if (!state.startedAt) state.startedAt = Date.now();
  state.updatedAt = Date.now();
  if (sRow) st.getRange(sRow, 2).setValue(JSON.stringify(state));
  else st.appendRow([name, JSON.stringify(state)]);

  // 2) readable answers: one row per person, one column per question
  const an = answersSheet_();
  let aRow = findRow_(an, name);
  if (!aRow) { an.appendRow([name]); aRow = an.getLastRow(); }
  const width = FIXED_COLS + TOTAL;
  const rowRange = an.getRange(aRow, 1, 1, width);
  const row = rowRange.getValues()[0];
  const header = an.getRange(1, 1, 1, width).getValues()[0];
  let headerChanged = false;
  const answers = body.answers || {};
  Object.keys(answers).forEach(qid => {
    const n = parseInt(String(qid).replace(/\D/g, ''), 10);
    if (!(n >= 1 && n <= TOTAL)) return;
    const col = FIXED_COLS + n - 1; // 0-based index into row
    let text = String(answers[qid].text || '');
    if (/^[=+\-@]/.test(text)) text = "'" + text; // never let an answer become a formula
    row[col] = text;
    if (!header[col] && answers[qid].question) { header[col] = n + '. ' + answers[qid].question; headerChanged = true; }
  });
  row[0] = name;
  row[1] = new Date();
  row[2] = row.slice(FIXED_COLS).filter(v => String(v).trim() !== '').length;
  rowRange.setValues([row]);
  if (headerChanged) an.getRange(1, 1, 1, width).setValues([header]);
  return { ok: true };
}

function upload_(name, body) {
  const bytes = Utilities.base64Decode(String(body.data || ''));
  if (!bytes.length) return { ok: false, error: 'empty_file' };
  const blob = Utilities.newBlob(bytes, body.mimeType || 'application/octet-stream', body.filename || 'upload');
  const file = folder_().createFile(blob);
  file.setName(name + ' - ' + (body.qid || '') + ' - ' + (body.filename || 'upload'));
  try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (err) { /* sharing restricted on some accounts; file still saved */ }
  const at = sheet_(ATTACH, ['Uploaded', 'Name', 'Question #', 'Question', 'Type', 'Link']);
  const n = parseInt(String(body.qid || '').replace(/\D/g, ''), 10) || '';
  at.appendRow([new Date(), name, n, body.question || '', body.kind || '', file.getUrl()]);
  return { ok: true, id: file.getId(), url: file.getUrl() };
}

/* ---------------- helpers ---------------- */

function clean_(raw) {
  return String(raw || '').trim().toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '').slice(0, 60);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function sheet_(title, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(title);
  if (!sh) {
    sh = ss.insertSheet(title);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function answersSheet_() {
  const sh = sheet_(ANSWERS, ['Name', 'Last saved', 'Answered']);
  if (sh.getMaxColumns() < FIXED_COLS + TOTAL) sh.insertColumnsAfter(sh.getMaxColumns(), FIXED_COLS + TOTAL - sh.getMaxColumns());
  if (sh.getFrozenColumns() < 1) sh.setFrozenColumns(1);
  return sh;
}

function findRow_(sh, name) {
  if (sh.getLastRow() < 2) return 0;
  const hit = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(name).matchEntireCell(true).findNext();
  return hit ? hit.getRow() : 0;
}

function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('UPLOAD_FOLDER');
  if (id) { try { return DriveApp.getFolderById(id); } catch (err) {} }
  const f = DriveApp.createFolder('Drawn to Scale uploads');
  props.setProperty('UPLOAD_FOLDER', f.getId());
  return f;
}

/** Run this once from the editor to grant permissions and create the sheets. */
function setup() {
  answersSheet_();
  sheet_(ATTACH, ['Uploaded', 'Name', 'Question #', 'Question', 'Type', 'Link']);
  sheet_(STATE, ['Name', 'Saved state (do not edit)']);
  folder_();
}
