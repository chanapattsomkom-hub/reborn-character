/**
 * Reborn Rehab Center → Google Sheets
 * วางโค้ดนี้ใน Apps Script ของ Google Sheets (ส่วนขยาย > Apps Script)
 * แล้วเปลี่ยนรหัสลับด้านล่างให้ตรงกับที่ใส่ในแอป
 */
const SECRET = 'เปลี่ยนเป็นรหัสลับของศูนย์';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = JSON.parse(e.postData.contents);
    if (p.key !== SECRET) return out({ ok: false, error: 'รหัสลับไม่ถูกต้อง' });
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let n = 0;
    for (const name in p.sheets) {
      const rows = p.sheets[name] || [];
      if (!rows.length) continue;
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
        n++;
      });
      if (data.length) sh.getRange(2, 1, data.length, head.length).setValues(data);
      if (add.length) sh.getRange(sh.getLastRow() + 1, 1, add.length, head.length).setValues(add);
    }
    return out({ ok: true, rows: n });
  } catch (err) {
    return out({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out({ ok: true, app: 'reborn' }); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
