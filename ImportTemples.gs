/**
 * นำเข้ารายชื่อวัดทั้งหมดในจังหวัดนครศรีธรรมราช จากระบบทะเบียนวัดไทย
 * สำนักงานพระพุทธศาสนาแห่งชาติ http://binfo.onab.go.th/Temple/Temple-List-view.aspx
 *
 * วิธีใช้
 * 1. รันฟังก์ชัน createTempleSheet หนึ่งครั้ง ระบบจะสร้างชีตชื่อ วัด_วางข้อมูล
 * 2. เปิดเว็บทะเบียนวัดไทย เลือกจังหวัดนครศรีธรรมราช และเลือกจำนวนแถวต่อหน้ามากที่สุด
 * 3. ลากคลุมตารางผลลัพธ์ คัดลอก แล้ววางลงชีต วัด_วางข้อมูล ต่อท้ายไปเรื่อย ๆ จนครบทุกหน้า
 *    (วางแถวหัวตารางซ้ำได้ ระบบจะข้ามให้)
 * 4. รันฟังก์ชัน importTemplesFromSheet ระบบจะเพิ่มวัดลงชีต ทะเบียนแหล่งเรียนรู้
 *    โดยข้ามวัดที่มีอยู่แล้ว จึงรันซ้ำได้
 *
 * ลำดับคอลัมน์ที่รองรับ (ตามตารางของเว็บทะเบียนวัด)
 * รหัสวัด | ชื่อวัด | ประเภทวัด | นิกาย | จังหวัด | อำเภอ | ตำบล | หมู่ที่ | วันที่ตั้งวัด | วันที่รับวิสุงฯ
 * ถ้าวางแถวหัวตารางมาด้วย ระบบจะอ่านตำแหน่งคอลัมน์จากหัวตารางแทน
 */

const TEMPLE_SHEET = 'วัด_วางข้อมูล';
const TEMPLE_PROVINCE = 'นครศรีธรรมราช';

function createTempleSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TEMPLE_SHEET);
  if (!sh) sh = ss.insertSheet(TEMPLE_SHEET);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['รหัสวัด', 'ชื่อวัด', 'ประเภทวัด', 'นิกาย', 'จังหวัด', 'อำเภอ', 'ตำบล', 'หมู่ที่', 'วันที่ตั้งวัด', 'วันที่รับวิสุงฯ']);
    sh.getRange(1, 1, 1, 10).setFontWeight('bold').setBackground('#1f5c4a').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
  }
  ss.setActiveSheet(sh);
}

function importTemplesFromSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(TEMPLE_SHEET);
  if (!src || src.getLastRow() < 2) throw new Error('ยังไม่มีข้อมูลในชีต ' + TEMPLE_SHEET);
  const dst = ss.getSheetByName(CONFIG.DATA);

  const raw = src.getDataRange().getDisplayValues();

  // ตำแหน่งคอลัมน์ ค่าเริ่มต้นตามตารางของเว็บทะเบียนวัด
  let col = { code: 0, name: 1, kind: 2, sect: 3, prov: 4, amp: 5, tam: 6, moo: 7, founded: 8, wisung: 9 };
  const keys = {
    code: 'รหัส', name: 'ชื่อวัด', kind: 'ประเภท', sect: 'นิกาย', prov: 'จังหวัด',
    amp: 'อำเภอ', tam: 'ตำบล', moo: 'หมู่', founded: 'ตั้งวัด', wisung: 'วิสุง'
  };
  const isHeader = r => r.some(c => String(c).indexOf('ชื่อวัด') > -1);
  const hdr = raw.find(isHeader);
  if (hdr) {
    const c2 = {};
    Object.keys(keys).forEach(k => {
      const i = hdr.findIndex(c => String(c).indexOf(keys[k]) > -1);
      c2[k] = i;
    });
    if (c2.name > -1) col = Object.assign(col, Object.fromEntries(Object.entries(c2).filter(e => e[1] > -1)));
  }

  // ชื่อที่มีอยู่แล้วในทะเบียน (ตัดคำว่า วัด และช่องว่าง เพื่อเทียบ)
  const norm = s => String(s || '').replace(/\s/g, '').replace(/^วัด/, '');
  const last = dst.getLastRow();
  const existing = last > 1 ? dst.getRange(2, 1, last - 1, FIELDS.length).getValues() : [];
  const cName = FIELDS.indexOf('name'), cAmp = FIELDS.indexOf('amphoe'), cTam = FIELDS.indexOf('tambon');
  const seen = new Set();
  existing.forEach(r => {
    const amp = String(r[cAmp]).trim();
    const full = String(r[cName] || '').trim();
    seen.add(norm(full) + '|' + amp);
    seen.add(norm(full.split(/\s+/)[0]) + '|' + amp); // ชื่อก่อนเว้นวรรค เช่น วัดใหญ่ชัยมงคล นครศรีธรรมราช
  });
  let maxNo = existing.reduce((m, r) => {
    const n = parseInt(String(r[0]).replace(/\D/g, ''), 10);
    return isNaN(n) ? m : Math.max(m, n);
  }, 0);

  const now = new Date();
  const rows = [];
  let skipped = 0, otherProv = 0;

  raw.forEach(r => {
    if (isHeader(r)) return;
    const get = k => String(r[col[k]] === undefined ? '' : r[col[k]]).trim();
    let name = get('name');
    if (!name) return;
    const prov = get('prov');
    if (prov && prov.indexOf(TEMPLE_PROVINCE) === -1) { otherProv++; return; }

    if (!/^(วัด|สำนักสงฆ์|ที่พักสงฆ์)/.test(name)) name = 'วัด' + name;
    const amp = get('amp').replace(/^อำเภอ/, '');
    const tam = get('tam').replace(/^ตำบล/, '');
    const key = norm(name) + '|' + amp;
    // ข้ามถ้าชื่อและอำเภอซ้ำ หรือชื่อซ้ำกับรายการเดิมที่ยังไม่ได้ระบุอำเภอ
    if (seen.has(key)) { skipped++; return; }
    seen.add(key);

    const kind = get('kind'), sect = get('sect'), moo = get('moo');
    const founded = get('founded'), wisung = get('wisung'), code = get('code');

    const hist = [
      kind ? kind : 'วัด',
      sect ? 'สังกัด' + sect : '',
      founded ? 'ตั้งวัดเมื่อ ' + founded : '',
      wisung ? 'ได้รับพระราชทานวิสุงคามสีมาเมื่อ ' + wisung : '',
      code ? '(รหัสวัด ' + code + ')' : ''
    ].filter(String).join(' ');

    maxNo++;
    const rec = {
      id: 'LR' + String(maxNo).padStart(4, '0'),
      name: name,
      type: 'ศาสนสถาน',
      subjects: 'สังคมศึกษา ศาสนาและวัฒนธรรม',
      levels: 'ป.1 ถึง ป.3,ป.4 ถึง ป.6,ม.1 ถึง ม.3',
      address: moo ? 'หมู่ที่ ' + moo : '',
      tambon: tam, amphoe: amp, province: TEMPLE_PROVINCE,
      lat: '', lng: '', contact: 'สำนักงาน' + name, phone: '',
      history: hist + ' ข้อมูลจากระบบทะเบียนวัดไทย สำนักงานพระพุทธศาสนาแห่งชาติ',
      details: 'ศาสนสถานในชุมชน ใช้เรียนรู้หลักธรรมทางพระพุทธศาสนา ศาสนพิธี ประเพณีท้องถิ่น ศิลปกรรม และประวัติชุมชน',
      openTime: 'ทุกวัน', photos: '',
      recorder: 'ทะเบียนวัด สำนักงานพระพุทธศาสนาแห่งชาติ',
      createdAt: now, updatedAt: now, status: 'เผยแพร่'
    };
    rows.push(FIELDS.map(f => rec[f]));
  });

  if (rows.length) {
    // เขียนทีละ 500 แถว ป้องกันเวลาเกิน
    for (let i = 0; i < rows.length; i += 500) {
      const part = rows.slice(i, i + 500);
      dst.getRange(dst.getLastRow() + 1, 1, part.length, FIELDS.length).setValues(part);
    }
  }
  Logger.log('เพิ่มวัดใหม่ ' + rows.length + ' แห่ง ข้ามที่ซ้ำ ' + skipped + ' แห่ง ข้ามจังหวัดอื่น ' + otherProv + ' แถว');
}
