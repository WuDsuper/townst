/**
 * ระบบฐานข้อมูลแหล่งเรียนรู้ (Learning Resources Database)
 * ทะเบียนข้อมูลสารสนเทศด้านทรัพยากรและแหล่งเรียนรู้
 * ภาพถ่าย แผนที่ รายละเอียด ประวัติโดยย่อ เชื่อมโยง Google Sheet
 *
 * ผู้พัฒนา: นายสรวิศ จันพุ่ม ศึกษานิเทศก์ สพป.นครศรีธรรมราช เขต 1
 *
 * วิธีติดตั้ง: เปิด Google Sheet > ส่วนขยาย > Apps Script
 * วางโค้ดไฟล์นี้ใน Code.gs เลือกฟังก์ชัน setup แล้วกด Run หนึ่งครั้ง
 * จากนั้น Deploy เป็น Web app (ทุกคนเข้าถึงได้) แล้วนำ URL ไปใส่ใน index.html บน GitHub
 */

const CONFIG = {
  DATA: 'ทะเบียนแหล่งเรียนรู้',
  SET: 'ตั้งค่า',
  TOKEN_TTL: 21600 // อายุการเข้าสู่ระบบ 6 ชั่วโมง
};

const HEADERS = [
  'รหัส', 'ชื่อแหล่งเรียนรู้', 'ประเภท', 'กลุ่มสาระการเรียนรู้', 'ระดับชั้นที่เหมาะสม',
  'ที่อยู่/หมู่ที่', 'ตำบล', 'อำเภอ', 'จังหวัด', 'ละติจูด', 'ลองจิจูด',
  'ผู้ดูแล/ผู้ให้ข้อมูล', 'เบอร์โทรศัพท์', 'ประวัติโดยย่อ', 'รายละเอียด/สาระที่เรียนรู้ได้',
  'วันเวลาที่เปิดให้เรียนรู้', 'รูปภาพ (File ID)', 'ผู้บันทึก', 'วันที่บันทึก', 'วันที่แก้ไข', 'สถานะ'
];

const FIELDS = [
  'id', 'name', 'type', 'subjects', 'levels',
  'address', 'tambon', 'amphoe', 'province', 'lat', 'lng',
  'contact', 'phone', 'history', 'details',
  'openTime', 'photos', 'recorder', 'createdAt', 'updatedAt', 'status'
];

/* ---------- API สำหรับหน้าเว็บบน GitHub Pages ---------- */
function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// อ่านข้อมูลสาธารณะ: GET ?action=init
function doGet(e) {
  try {
    return json_({ ok: true, data: getInitData(false) });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

// งานผู้ดูแล: POST body เป็น JSON { action, token, ... }
function doPost(e) {
  try {
    const p = JSON.parse(e.postData.contents || '{}');
    let data;
    switch (p.action) {
      case 'login':        data = login(p.password); break;
      case 'saveRecord':   data = saveRecord(p.token, p.record); break;
      case 'deleteRecord': data = deleteRecord(p.token, p.id); break;
      case 'uploadImage':  data = uploadImage(p.token, p.fileName, p.mimeType, p.base64); break;
      default: throw new Error('ไม่รู้จักคำสั่ง ' + p.action);
    }
    return json_({ ok: true, data: data });
  } catch (err) {
    return json_({ ok: false, error: err.message });
  }
}

/* ---------- ติดตั้งครั้งแรก ---------- */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let sh = ss.getSheetByName(CONFIG.DATA) || ss.insertSheet(CONFIG.DATA);
  if (sh.getLastRow() === 0) {
    sh.appendRow(HEADERS);
    sh.getRange(1, 1, 1, HEADERS.length)
      .setFontWeight('bold').setBackground('#1f5c4a').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1);
    sh.getRange('M:M').setNumberFormat('@'); // เบอร์โทรเก็บเป็นข้อความ
    sh.setColumnWidth(2, 220);
    sh.setColumnWidth(14, 320);
    sh.setColumnWidth(15, 320);
  }

  let st = ss.getSheetByName(CONFIG.SET) || ss.insertSheet(CONFIG.SET);
  if (st.getLastRow() === 0) {
    const folder = DriveApp.createFolder('รูปภาพแหล่งเรียนรู้');
    st.getRange(1, 1, 10, 2).setValues([
      ['รายการ', 'ค่า'],
      ['ชื่อระบบ', 'ฐานข้อมูลแหล่งเรียนรู้'],
      ['ชื่อหน่วยงาน', 'สำนักงานเขตพื้นที่การศึกษาประถมศึกษานครศรีธรรมราช เขต 1'],
      ['รหัสผ่านผู้ดูแล', 'admin1234'],
      ['รหัสโฟลเดอร์รูปภาพ', folder.getId()],
      ['ประเภทแหล่งเรียนรู้', 'แหล่งเรียนรู้ทางธรรมชาติ,แหล่งเรียนรู้ทางประวัติศาสตร์และโบราณสถาน,ศาสนสถาน,ภูมิปัญญาท้องถิ่น/ปราชญ์ชาวบ้าน,สถานประกอบการและอาชีพ,หน่วยงาน/สถานที่ราชการ,แหล่งเรียนรู้ภายในโรงเรียน,อื่น ๆ'],
      ['กลุ่มสาระการเรียนรู้', 'ภาษาไทย,คณิตศาสตร์,วิทยาศาสตร์และเทคโนโลยี,สังคมศึกษา ศาสนาและวัฒนธรรม,สุขศึกษาและพลศึกษา,ศิลปะ,การงานอาชีพ,ภาษาต่างประเทศ,กิจกรรมพัฒนาผู้เรียน'],
      ['ละติจูดเริ่มต้น', 8.4304],
      ['ลองจิจูดเริ่มต้น', 99.9631],
      ['ระดับการซูมเริ่มต้น', 10]
    ]);
    st.getRange(1, 1, 1, 2).setFontWeight('bold').setBackground('#1f5c4a').setFontColor('#ffffff');
    st.setColumnWidth(1, 180);
    st.setColumnWidth(2, 520);
  }
  Logger.log('ติดตั้งเรียบร้อย');
}

/* ---------- ตั้งค่า ---------- */
function getSettingsRaw_() {
  const st = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SET);
  const out = {};
  if (!st || st.getLastRow() < 2) return out;
  st.getRange(2, 1, st.getLastRow() - 1, 2).getValues().forEach(r => {
    if (r[0] !== '') out[String(r[0]).trim()] = r[1];
  });
  return out;
}

function splitList_(v) {
  return String(v || '').split(',').map(x => x.trim()).filter(String);
}

/* ---------- ข้อมูลเริ่มต้นให้หน้าเว็บ ---------- */
function getInitData(includeHidden) {
  const s = getSettingsRaw_();
  let records = readRecords_();
  if (!includeHidden) records = records.filter(r => r.status !== 'ไม่เผยแพร่');
  return {
    settings: {
      name: s['ชื่อระบบ'] || 'ฐานข้อมูลแหล่งเรียนรู้',
      org: s['ชื่อหน่วยงาน'] || '',
      types: splitList_(s['ประเภทแหล่งเรียนรู้']),
      subjects: splitList_(s['กลุ่มสาระการเรียนรู้']),
      lat: Number(s['ละติจูดเริ่มต้น']) || 8.4304,
      lng: Number(s['ลองจิจูดเริ่มต้น']) || 99.9631,
      zoom: Number(s['ระดับการซูมเริ่มต้น']) || 10
    },
    records: records
  };
}

function readRecords_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.DATA);
  if (!sh || sh.getLastRow() < 2) return [];
  const tz = Session.getScriptTimeZone();
  return sh.getRange(2, 1, sh.getLastRow() - 1, FIELDS.length).getValues()
    .filter(r => r[0] !== '')
    .map(r => {
      const o = {};
      FIELDS.forEach((f, i) => {
        let v = r[i];
        if (v instanceof Date) v = Utilities.formatDate(v, tz, 'dd/MM/yyyy HH:mm');
        o[f] = v === null ? '' : v;
      });
      o.photos = splitList_(o.photos);
      o.subjects = splitList_(o.subjects);
      o.levels = splitList_(o.levels);
      o.phone = String(o.phone || '');
      return o;
    });
}

/* ---------- การยืนยันตัวตนผู้ดูแล ---------- */
function login(password) {
  const s = getSettingsRaw_();
  if (String(password) !== String(s['รหัสผ่านผู้ดูแล'])) {
    throw new Error('รหัสผ่านไม่ถูกต้อง');
  }
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tk_' + token, '1', CONFIG.TOKEN_TTL);
  return { token: token, records: readRecords_() };
}

function checkToken_(token) {
  if (!token || !CacheService.getScriptCache().get('tk_' + token)) {
    throw new Error('หมดเวลาการเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่');
  }
}

/* ---------- บันทึก แก้ไข ลบ ---------- */
function saveRecord(token, rec) {
  checkToken_(token);
  if (!rec || !String(rec.name || '').trim()) throw new Error('กรุณาระบุชื่อแหล่งเรียนรู้');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.DATA);
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0])) : [];
    const now = new Date();

    let rowIndex = -1;
    let createdAt = now;
    if (rec.id) {
      const i = ids.indexOf(String(rec.id));
      if (i > -1) {
        rowIndex = i + 2;
        createdAt = sh.getRange(rowIndex, FIELDS.indexOf('createdAt') + 1).getValue() || now;
      }
    }
    if (rowIndex === -1) {
      const maxNo = ids.reduce((m, id) => {
        const n = parseInt(String(id).replace(/\D/g, ''), 10);
        return isNaN(n) ? m : Math.max(m, n);
      }, 0);
      rec.id = 'LR' + String(maxNo + 1).padStart(4, '0');
    }

    const toText = v => Array.isArray(v) ? v.join(',') : (v === undefined || v === null ? '' : v);
    const row = FIELDS.map(f => {
      switch (f) {
        case 'createdAt': return createdAt;
        case 'updatedAt': return now;
        case 'lat':
        case 'lng': return rec[f] === '' || rec[f] === undefined ? '' : Number(rec[f]);
        case 'phone': return rec.phone ? String(rec.phone) : '';
        case 'status': return rec.status || 'เผยแพร่';
        default: return toText(rec[f]);
      }
    });

    if (rowIndex === -1) sh.appendRow(row);
    else sh.getRange(rowIndex, 1, 1, FIELDS.length).setValues([row]);
  } finally {
    lock.releaseLock();
  }
  return readRecords_();
}

function deleteRecord(token, id) {
  checkToken_(token);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.DATA);
    const last = sh.getLastRow();
    if (last > 1) {
      const ids = sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]));
      const i = ids.indexOf(String(id));
      if (i > -1) sh.deleteRow(i + 2);
    }
  } finally {
    lock.releaseLock();
  }
  return readRecords_();
}

/* ---------- อัปโหลดภาพถ่ายเข้า Google Drive ---------- */
function uploadImage(token, fileName, mimeType, base64) {
  checkToken_(token);
  const s = getSettingsRaw_();
  let folder;
  try {
    folder = DriveApp.getFolderById(String(s['รหัสโฟลเดอร์รูปภาพ']));
  } catch (e) {
    folder = DriveApp.getRootFolder();
  }
  const blob = Utilities.newBlob(Utilities.base64Decode(base64), mimeType, fileName);
  const file = folder.createFile(blob);
  try {
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (e) {
    // บัญชีองค์กรบางแห่งไม่อนุญาตให้แชร์สาธารณะ ภาพจะแสดงเฉพาะผู้ที่อยู่ในองค์กร
  }
  return file.getId();
}
