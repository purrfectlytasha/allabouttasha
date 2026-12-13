/**
 * AllaboutTasha backend (Google Apps Script web app)
 * - keeps the app state in a sheet tab
 * - Sheets get/update values, Docs batchUpdate, Drive create file
 * Only the four files below can be touched, and every call needs TOKEN.
 */
const TOKEN = 'CHANGE_ME';
const IDS = {
  IDEA_SHEET:   'ID ของชีต Idea Content V.2',
  JOBS_SHEET:   'ID ของชีตตารางทำงาน Content',
  SCRIPT_DOC:   'ID ของ Doc TASHASHA SCRIPT',
  QUOTE_FOLDER: 'ID ของโฟลเดอร์ใบเสนอราคา'
};
const STATE_TAB = 'AllaboutTasha_state';

function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function idOf(v) { if (IDS[v]) return IDS[v]; for (const k in IDS) if (IDS[k] === v) return v; throw new Error('not allowed: ' + v); }
function api(method, url, body) {
  const r = UrlFetchApp.fetch(url, {
    method: method, contentType: 'application/json', muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    payload: body ? JSON.stringify(body) : undefined
  });
  const t = r.getContentText(), j = t ? JSON.parse(t) : {};
  if (r.getResponseCode() >= 300) throw new Error((j.error && j.error.message) || ('HTTP ' + r.getResponseCode()));
  return j;
}

function doGet() { return out({ ok: true, app: 'AllaboutTasha' }); }

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    if (TOKEN === 'CHANGE_ME' || b.token !== TOKEN) return out({ ok: false, code: 'needs_reauth', error: 'รหัสลับไม่ตรง' });
    return out({ ok: true, data: handle(b) });
  } catch (err) {
    return out({ ok: false, code: 'tool_error', error: String(err && err.message || err) });
  }
}

function handle(b) {
  if (b.action === 'ping') return { user: Session.getEffectiveUser().getEmail() };
  if (b.action === 'state_load') {
    const sh = stateSheet();
    return { json: sh.getRange('A1').getValue() || '', ids: IDS };
  }
  if (b.action === 'state_save') {
    const sh = stateSheet();
    sh.getRange('A1:B1').setValues([[String(b.json), new Date()]]);
    return { saved: true };
  }
  if (b.action === 'tool') return tool(b.server, b.tool, b.input || {});
  throw new Error('unknown action');
}

function sheetRange(id, a1) {
  const ss = SpreadsheetApp.openById(idOf(id));
  const m = String(a1).match(/^'?(.*?)'?!(.*)$/);
  const sh = m ? ss.getSheetByName(m[1]) : ss.getSheets()[0];
  if (!sh) throw new Error('ไม่พบแท็บ ' + (m && m[1]));
  return sh.getRange(m ? m[2] : a1);
}

function stateSheet() {
  const ss = SpreadsheetApp.openById(IDS.IDEA_SHEET);
  return ss.getSheetByName(STATE_TAB) || ss.insertSheet(STATE_TAB);
}

function tool(server, name, i) {
  if (server === 'Google Sheets' && name === 'get_values') {
    const v = sheetRange(i.spreadsheetId, i.range).getDisplayValues();
    while (v.length && v[v.length - 1].every(c => c === '')) v.pop();
    return { values: v };
  }
  if (server === 'Google Sheets' && name === 'update_values') {
    const rg = sheetRange(i.spreadsheetId, i.range), rows = i.values || [];
    const w = Math.max.apply(null, rows.map(r => r.length).concat([1]));
    const vals = rows.map(r => { const o = r.slice(); while (o.length < w) o.push(''); return o; });
    if (vals.length) rg.offset(0, 0, vals.length, w).setValues(vals);
    return { updatedRows: vals.length };
  }
  if (server === 'Google Docs' && name === 'update_doc') {
    const j = Docs.Documents.batchUpdate({ requests: i.requests }, idOf(i.documentId));
    return { api_replies: j.replies || [] };
  }
  if (server === 'Google Drive' && name === 'create_file') {
    const blob = Utilities.newBlob(Utilities.base64Decode(i.base64Content), i.contentMimeType || 'application/pdf', i.title || 'file.pdf');
    const f = monthFolder(DriveApp.getFolderById(idOf(i.parentId))).createFile(blob);
    return { id: f.getId(), url: f.getUrl(), title: f.getName() };
  }
  throw new Error('tool not allowed: ' + server + ' ' + name);
}

/* quotations go into a month folder like "ธันวาคม 2569", same as the existing ones */
function monthFolder(root) {
  const M = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
  const d = new Date(), name = M[d.getMonth()] + ' ' + (d.getFullYear() + 543);
  const it = root.getFoldersByName(name);
  return it.hasNext() ? it.next() : root.createFolder(name);
}

/* Run once from the editor to grant permissions. */
function setup() { stateSheet(); DriveApp.getFolderById(IDS.QUOTE_FOLDER).getName(); Logger.log('ok ' + Session.getEffectiveUser().getEmail()); }

/* never called: lets Apps Script see which permissions the web app needs */
function _scopes() { DocumentApp.getActiveDocument(); SpreadsheetApp.getActive(); DriveApp.getRootFolder(); UrlFetchApp.fetch; }
