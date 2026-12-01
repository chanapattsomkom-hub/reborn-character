/**
 * Reborn Rehab Center → Google Sheets + Google Drive
 * รับข้อมูลจากแอป Reborn: บันทึกลงชีต, รับไฟล์วิดีโอเข้า Drive, และสรุปวิดีโอด้วย Gemini (ถ้าตั้งค่า GEMINI_API_KEY)
 */
const SECRET = 'เปลี่ยนเป็นรหัสลับของศูนย์';
const SHEET_ID = 'ใส่ ID ของชีต';
const FOLDER_NAME = 'Reborn Videos';

function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.key !== SECRET) return out({ ok: false, error: 'รหัสลับไม่ถูกต้อง' });
    switch (p.action) {
      case 'status': return out({ ok: true, ai: !!prop('GEMINI_API_KEY') });
      case 'vstart': return out(vStart(p));
      case 'vpart': return out(vPart(p));
      case 'summarize': return out(summarize(p));
      case 'getsum': return out(getSums(p));
      default: return out(syncSheets(p));
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

function doGet() { return out({ ok: true, app: 'reborn' }); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function prop(k) { return PropertiesService.getScriptProperties().getProperty(k); }

/* ---------- sheets ---------- */
function syncSheets(p) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let n = 0;
    for (const name in p.sheets) n += upsert(ss, name, p.sheets[name] || []);
    return { ok: true, rows: n };
  } finally { lock.releaseLock(); }
}

function upsert(ss, name, rows) {
  if (!rows.length) return 0;
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  let head = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].filter(String) : [];
  if (!head.length) head = ['id'];
  rows.forEach(r => Object.keys(r).forEach(k => { if (head.indexOf(k) < 0) head.push(k); }));
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#2f6b3a').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  const last = sh.getLastRow();
  const data = last > 1 ? sh.getRange(2, 1, last - 1, head.length).getValues() : [];
  const at = {};
  data.forEach((r, i) => { at[String(r[0])] = i; });
  const add = [];
  rows.forEach(r => {
    const id = String(r.id);
    if (id in at) {
      const row = data[at[id]];
      head.forEach((h, i) => { if (r[h] !== undefined) row[i] = r[h]; });
    } else {
      add.push(head.map(h => (r[h] === undefined ? '' : r[h])));
    }
  });
  if (data.length) sh.getRange(2, 1, data.length, head.length).setValues(data);
  if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, head.length).setValues(add);
  return rows.length;
}

/* ---------- video upload (resumable, in chunks) ---------- */
function folder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('FOLDER_ID', f.getId());
  return f;
}

function vStart(p) {
  const meta = { name: p.name, parents: [folder().getId()], mimeType: p.mime, description: p.desc || '' };
  const r = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id,webViewLink', {
    method: 'post', contentType: 'application/json; charset=UTF-8', payload: JSON.stringify(meta), muteHttpExceptions: true,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), 'X-Upload-Content-Type': p.mime, 'X-Upload-Content-Length': String(p.size) }
  });
  if (r.getResponseCode() !== 200) throw new Error('เริ่มอัปโหลดไม่ได้ ' + r.getResponseCode());
  const h = r.getAllHeaders();
  const loc = h['Location'] || h['location'];
  CacheService.getScriptCache().put('up_' + p.vid, loc, 21600);
  return { ok: true };
}

function vPart(p) {
  const loc = CacheService.getScriptCache().get('up_' + p.vid);
  if (!loc) throw new Error('หมดเวลาอัปโหลด กรุณาอัปโหลดใหม่');
  const bytes = Utilities.base64Decode(p.data);
  const end = p.start + bytes.length - 1;
  const r = UrlFetchApp.fetch(loc, {
    method: 'put', payload: bytes, contentType: p.mime, muteHttpExceptions: true,
    headers: { 'Content-Range': 'bytes ' + p.start + '-' + end + '/' + p.size }
  });
  const c = r.getResponseCode();
  if (c === 308) return { ok: true, done: false };
  if (c === 200 || c === 201) { const j = JSON.parse(r.getContentText()); return { ok: true, done: true, id: j.id, url: j.webViewLink }; }
  throw new Error('อัปโหลดส่วนที่ ' + p.i + ' ไม่สำเร็จ (' + c + ')');
}

/* ---------- summaries written by the Claude summary page ---------- */
function getSums(p) {
  const sh = SpreadsheetApp.openById(SHEET_ID).getSheetByName('วิดีโอ');
  if (!sh || sh.getLastRow() < 2) return { ok: true, sums: {} };
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const h = v[0], c = n => h.indexOf(n), want = {};
  (p.ids || []).forEach(id => { want[String(id)] = 1; });
  const sums = {};
  for (let i = 1; i < v.length; i++) {
    const id = String(v[i][0]);
    if (!want[id] || c('บทความสรุป') < 0 || !v[i][c('บทความสรุป')]) continue;
    const g = n => (c(n) < 0 ? '' : String(v[i][c(n)] || ''));
    sums[id] = { title: g('ชื่อบทความ'), article: g('บทความสรุป'), points: g('ประเด็นสำคัญ').split('\n').filter(String),
      mood: g('อารมณ์โดยรวม'), followups: g('สิ่งที่ควรติดตาม').split('\n').filter(String), by: g('สรุปโดย') };
  }
  return { ok: true, sums: sums };
}

/* ---------- AI summary with Gemini (optional) ---------- */
function summarize(p) {
  const key = prop('GEMINI_API_KEY');
  if (!key) return { ok: false, error: 'ยังไม่ได้ตั้งค่า GEMINI_API_KEY ใน Apps Script' };
  const model = prop('GEMINI_MODEL') || 'gemini-3.5-flash';
  const blob = DriveApp.getFileById(p.id).getBlob();
  const bytes = blob.getBytes();
  const mime = (p.mime || blob.getContentType() || 'video/mp4').split(';')[0];

  const start = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/upload/v1beta/files', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    payload: JSON.stringify({ file: { display_name: 'reborn-' + p.id } }),
    headers: { 'x-goog-api-key': key, 'X-Goog-Upload-Protocol': 'resumable', 'X-Goog-Upload-Command': 'start', 'X-Goog-Upload-Header-Content-Length': String(bytes.length), 'X-Goog-Upload-Header-Content-Type': mime }
  });
  const sh = start.getAllHeaders();
  const upUrl = sh['X-Goog-Upload-URL'] || sh['x-goog-upload-url'];
  if (!upUrl) throw new Error('ส่งวิดีโอให้ AI ไม่ได้ ' + start.getResponseCode());
  const up = UrlFetchApp.fetch(upUrl, { method: 'post', payload: bytes, contentType: mime, muteHttpExceptions: true, headers: { 'X-Goog-Upload-Offset': '0', 'X-Goog-Upload-Command': 'upload, finalize' } });
  let file = JSON.parse(up.getContentText()).file;
  for (let i = 0; i < 40 && file && file.state === 'PROCESSING'; i++) {
    Utilities.sleep(4000);
    file = JSON.parse(UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + file.name, { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true }).getContentText());
  }
  if (!file || file.state !== 'ACTIVE') throw new Error('AI ประมวลผลวิดีโอไม่สำเร็จ');

  const prompt = 'นี่คือวิดีโอบันทึกการพูดคุยของสมาชิกศูนย์บำบัดฟื้นฟู Reborn Rehab Center หัวข้อ "' + (p.title || '') + '" ' +
    'ตอบเป็น JSON เท่านั้น ตามโครงสร้าง {"title":"","article":"","points":[],"mood":"","followups":[],"transcript":""} ' +
    'title = ชื่อบทความสั้น; article = บทความภาษาไทย 3-5 ย่อหน้าสั้น อ่านแล้วเข้าใจทันที สรุปสิ่งที่คุยกัน ความรู้สึก ความก้าวหน้า และสิ่งที่ตกลงจะทำต่อ ' +
    'ใช้ภาษาที่ให้เกียรติ ไม่ตีตราผู้รับการบำบัด; points = ประเด็นสำคัญ 3-6 ข้อ; mood = อารมณ์โดยรวมในหนึ่งประโยค; followups = สิ่งที่เจ้าหน้าที่ควรติดตาม 1-4 ข้อ; ' +
    'transcript = ถอดความบทสนทนาแบบย่อ ระบุผู้พูดถ้าแยกได้ ห้ามวินิจฉัยโรค ถ้าในวิดีโอไม่มีเสียงพูดหรือฟังไม่ออกให้บอกตามจริงใน article';
  const g = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ contents: [{ parts: [{ file_data: { mime_type: mime, file_uri: file.uri } }, { text: prompt }] }], generationConfig: { responseMimeType: 'application/json' } })
  });
  const gj = JSON.parse(g.getContentText());
  try { UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/' + file.name, { method: 'delete', headers: { 'x-goog-api-key': key }, muteHttpExceptions: true }); } catch (e) {}
  if (!gj.candidates) throw new Error('AI สรุปไม่สำเร็จ: ' + (gj.error && gj.error.message || g.getResponseCode()));
  const text = gj.candidates[0].content.parts.map(x => x.text || '').join('');
  let s;
  try { s = JSON.parse(text); } catch (e) { s = { title: p.title || 'สรุปวิดีโอ', article: text, points: [], mood: '', followups: [], transcript: '' }; }

  if (p.row) {
    const row = Object.assign({}, p.row, {
      'ชื่อบทความ': s.title || '', 'บทความสรุป': s.article || '', 'ประเด็นสำคัญ': (s.points || []).join('\n'),
      'อารมณ์โดยรวม': s.mood || '', 'สิ่งที่ควรติดตาม': (s.followups || []).join('\n'), 'ถอดความ': s.transcript || '', 'สถานะ': 'สรุปแล้ว'
    });
    upsert(SpreadsheetApp.openById(SHEET_ID), 'วิดีโอ', [row]);
  }
  return { ok: true, summary: s };
}
