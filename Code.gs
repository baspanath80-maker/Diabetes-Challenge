// Diabetes Challenge - Google Apps Script (รับ/ส่งข้อมูลกับแอป)
const ADMIN_CODE = '287900';          // ต้องตรงกับ ADMIN_CODE ใน index.html
const SHEET_ID = '12bYlotXj17DFVDzc449yupZz9jdMHyTH5FiOMbxbr90'; // Google Sheet ของโครงการ
const DTX_FOLDER = 'DiabetesSmart_DTX';

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'patients') {
    if (p.key !== ADMIN_CODE) return json({ ok: false });
    return json({ ok: true, patients: listPatients() });
  }
  if (p.action === 'eval' && p.code) return json({ ok: true, evals: listEvals(p.code) });
  return ContentService.createTextOutput('Diabetes Smart API OK');
}

function doPost(e) {
  try { saveData(e.postData.contents); } catch (err) {}
  return ContentService.createTextOutput('ok');
}

const SHEETS = {
  register: ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ'],
  log:      ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'วันที่', 'ข้อที่ทำ', 'คะแนน', 'รายละเอียด'],
  dtx:      ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'วันที่', 'DTX (mg/dL)', 'ผล', 'คะแนน', 'ลิงก์รูป'],
  eval:     ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'วันที่ประเมิน', 'HbA1c', 'HbA1c ครั้งก่อน', 'มาตามนัด', 'หยุดยา']
};
const TITLES = { register: 'ผู้ใช้', log: 'บันทึกรายวัน', dtx: 'DTX', eval: 'ผลประเมิน' };

function getSheet(type) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(TITLES[type]) || ss.insertSheet(TITLES[type]);
  if (sh.getLastRow() === 0) sh.appendRow(SHEETS[type]);
  else sh.getRange(1, 1, 1, SHEETS[type].length).setValues([SHEETS[type]]);
  return sh;
}

function dstr(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v);
}

// รายชื่อผู้รับบริการทั้งหมด (ไม่ซ้ำรหัส)
function listPatients() {
  const vals = getSheet('register').getDataRange().getValues();
  const seen = {}, out = [];
  for (let r = 1; r < vals.length; r++) {
    const code = String(vals[r][1]);
    if (code && !seen[code]) { seen[code] = 1; out.push({ code: code, name: String(vals[r][2]) }); }
  }
  return out;
}

// ผลประเมิน HbA1c ของผู้รับบริการหนึ่งคน
function listEvals(code) {
  const vals = getSheet('eval').getDataRange().getValues();
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) !== code) continue;
    out.push({
      date: dstr(vals[r][3]),
      cur: vals[r][4] === '' ? null : Number(vals[r][4]),
      prev: vals[r][5] === '' ? null : Number(vals[r][5]),
      att: vals[r][6] === 'ใช่',
      stop: vals[r][7] === 'ใช่'
    });
  }
  return out;
}

function saveData(jsonStr) {
  const d = JSON.parse(jsonStr);
  if (!SHEETS[d.type]) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet(d.type);
    const now = new Date();

    if (d.type === 'register') {
      sh.appendRow([now, d.code, d.name]);

    } else if (d.type === 'log') {
      const items = d.items || [];
      upsert(sh, [now, d.code, d.name, "'" + d.date, items.map(i => i + 1).join(','), items.length, d.summary || ''], d.code, d.date);

    } else if (d.type === 'dtx') {
      let link = '';
      if (d.photo) link = savePhoto(d.photo, d.code + '_' + d.date + '.jpg');
      upsert(sh, [now, d.code, d.name, "'" + d.date, d.value,
                  d.points > 0 ? 'ปกติ' : 'นอกเกณฑ์', d.points, link], d.code, d.date);

    } else {
      upsert(sh, [now, d.code, d.name, "'" + d.date, d.cur,
                  d.prev === null ? '' : d.prev,
                  d.att ? 'ใช่' : 'ไม่', d.stop ? 'ใช่' : 'ไม่'], d.code, d.date);
    }
  } finally {
    lock.releaseLock();
  }
}

// อัปเดตแถวเดิมของ รหัสผู้รับบริการ + วันที่ เดียวกัน ถ้าไม่มีให้เพิ่มแถวใหม่
function upsert(sh, row, code, date) {
  const vals = sh.getDataRange().getValues();
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) === code && dstr(vals[r][3]) === date) {
      sh.getRange(r + 1, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

function savePhoto(dataUrl, name) {
  const m = dataUrl.match(/^data:(.+?);base64,(.*)$/);
  if (!m) return '';
  const it = DriveApp.getFoldersByName(DTX_FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(DTX_FOLDER);
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name)).getUrl();
}
