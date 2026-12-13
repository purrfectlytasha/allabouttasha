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

function stateSheet() {
  const ss = SpreadsheetApp.openById(IDS.IDEA_SHEET);
  return ss.getSheetByName(STATE_TAB) || ss.insertSheet(STATE_TAB);
}

function tool(server, name, i) {
  if (server === 'Google Sheets' && name === 'get_values') {
    const j = api('get', 'https://sheets.googleapis.com/v4/spreadsheets/' + idOf(i.spreadsheetId) + '/values/' + encodeURIComponent(i.range));
    return { values: j.values || [] };
  }
  if (server === 'Google Sheets' && name === 'update_values') {
    return api('put', 'https://sheets.googleapis.com/v4/spreadsheets/' + idOf(i.spreadsheetId) + '/values/' + encodeURIComponent(i.range) + '?valueInputOption=USER_ENTERED',
      { range: i.range, majorDimension: 'ROWS', values: i.values });
  }
  if (server === 'Google Docs' && name === 'update_doc') {
    const j = api('post', 'https://docs.googleapis.com/v1/documents/' + idOf(i.documentId) + ':batchUpdate', { requests: i.requests });
    return { api_replies: j.replies || [] };
  }
  if (server === 'Google Drive' && name === 'create_file') {
    const blob = Utilities.newBlob(Utilities.base64Decode(i.base64Content), i.contentMimeType || 'application/pdf', i.title || 'file.pdf');
    const f = DriveApp.getFolderById(idOf(i.parentId)).createFile(blob);
    return { id: f.getId(), url: f.getUrl(), title: f.getName() };
  }
  throw new Error('tool not allowed: ' + server + ' ' + name);
}

/* Run once from the editor to grant permissions. */
function setup() { stateSheet(); DriveApp.getFolderById(IDS.QUOTE_FOLDER).getName(); Logger.log('ok ' + Session.getEffectiveUser().getEmail()); }
