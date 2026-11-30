/**
 * ดึงภาพแหล่งเรียนรู้จาก Wikimedia Commons บันทึกลงโฟลเดอร์ Google Drive
 * แล้วเติมรหัสไฟล์ลงคอลัมน์ รูปภาพ (File ID) ของชีต ทะเบียนแหล่งเรียนรู้
 *
 * ใช้เฉพาะภาพจาก Wikimedia Commons ซึ่งเจ้าของอนุญาตให้นำไปใช้ต่อได้
 * ระบบจะบันทึกชื่อผู้ถ่ายและสัญญาอนุญาตไว้ในคำอธิบายไฟล์ และต่อท้ายช่อง
 * รายละเอียด/สาระที่เรียนรู้ได้ ตามเงื่อนไขการให้เครดิตของสัญญาอนุญาต
 *
 * วิธีใช้: สร้างไฟล์สคริปต์ชื่อ FetchPhotos วางโค้ดนี้ เลือกฟังก์ชัน fetchLearningResourcePhotos
 * แล้วกด Run (ครั้งแรกต้องอนุญาตสิทธิ์เชื่อมต่อบริการภายนอก)
 * ระบบจะข้ามรายการที่มีภาพอยู่แล้ว รันซ้ำได้
 */

const PHOTO_CONFIG = {
  PER_PLACE: 2,      // จำนวนภาพสูงสุดต่อแหล่งเรียนรู้
  WIDTH: 1280,       // ความกว้างภาพที่ดาวน์โหลด (พิกเซล)
  UA: 'LearningResourcesDB/1.0 (Apps Script; educational use)'
};

// คำค้นภาษาอังกฤษสำหรับแต่ละแหล่ง (ค้นด้วยชื่อภาษาไทยเมื่อภาษาอังกฤษไม่พบ)
const PHOTO_QUERIES = {
  'วัดพระมหาธาตุวรมหาวิหาร': 'Wat Phra Mahathat Woramahawihan',
  'พิพิธภัณฑสถานแห่งชาติ นครศรีธรรมราช': 'Nakhon Si Thammarat National Museum',
  'หอพระพุทธสิหิงค์': 'Phra Phuttha Sihing Nakhon Si Thammarat',
  'หอพระอิศวร หอพระนารายณ์ และเสาชิงช้า': 'Ho Phra Isuan Nakhon Si Thammarat',
  'กำแพงเมืองเก่าและประตูชัยเหนือ': 'Nakhon Si Thammarat city wall',
  'ศาลหลักเมืองนครศรีธรรมราช': 'City pillar shrine Nakhon Si Thammarat',
  'วัดเสมาเมือง': 'Wat Sema Mueang',
  'สระล้างดาบศรีปราชญ์': 'Si Prat Nakhon Si Thammarat',
  'บ้านหนังตะลุงสุชาติ ทรัพย์สิน': 'Suchart Subsin shadow puppet',
  'ศูนย์เรียนรู้หัตถศิลป์ไทย เครื่องถมเมืองนคร': 'Nielloware Thailand',
  'ศูนย์เรียนรู้ภูมิปัญญาจักสานย่านลิเภา ตำบลนาเคียน': 'Yan lipao',
  'กุฏิทรงไทยวัดวังตะวันตก': 'Wat Wang Tawan Tok',
  'วัดท้าวโคตร': 'Wat Thao Khot',
  'อนุสาวรีย์วีรไทย ค่ายวชิราวุธ': 'Vajiravudh camp Nakhon Si Thammarat',
  'ชุมชนคีรีวง': 'Khiriwong',
  'น้ำตกกะโรม อุทยานแห่งชาติเขาหลวง': 'Karom waterfall',
  'น้ำตกกรุงชิง อุทยานแห่งชาติเขาหลวง': 'Krung Ching waterfall',
  'วัดเขาขุนพนม': 'Wat Khao Khun Phanom',
  'โบราณสถานวัดโมคลาน': 'Mokkhalan Tha Sala',
  'มหาวิทยาลัยวลัยลักษณ์': 'Walailak University',
  'ชุมชนประมงพื้นบ้านในถุ้ง': 'Tha Sala Nakhon Si Thammarat fishing',
  'แหล่งโบราณคดีเขาคา': 'Khao Kha archaeological site',
  'วัดเจดีย์': 'Wat Chedi Sichon',
  'อุทยานแห่งชาติหาดขนอม หมู่เกาะทะเลใต้': 'Khanom beach',
  'แหลมตะลุมพุก': 'Laem Talumphuk',
  'ประตูระบายน้ำอุทกวิภาชประสิทธิ': 'Uthokawiphatprasit',
  'ศูนย์ผลิตและส่งเสริมพันธุ์สัตว์พระราชทานปากพนัง': 'Pak Phanang',
  'ศูนย์ศิลปาชีพบ้านเนินธัมมัง': 'Krajood weaving',
  'ป่าพรุควนเคร็ง': 'Kuan Kreng peat swamp',
  'วัดธาตุน้อย': 'Wat That Noi Chang Klang'
};

function fetchLearningResourcePhotos() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.DATA);
  const s = getSettingsRaw_();
  const folder = DriveApp.getFolderById(String(s['รหัสโฟลเดอร์รูปภาพ']));
  const last = sh.getLastRow();
  if (last < 2) return Logger.log('ยังไม่มีข้อมูลในชีต');

  const cName = FIELDS.indexOf('name');
  const cPhoto = FIELDS.indexOf('photos');
  const cDetail = FIELDS.indexOf('details');
  const values = sh.getRange(2, 1, last - 1, FIELDS.length).getValues();
  const started = Date.now();
  let done = 0, miss = [];

  for (let i = 0; i < values.length; i++) {
    if (Date.now() - started > 5 * 60 * 1000) { Logger.log('ใกล้หมดเวลา กรุณารันซ้ำเพื่อทำต่อ'); break; }
    const row = values[i];
    const name = String(row[cName]).trim();
    if (!name || String(row[cPhoto]).trim()) continue;

    let imgs = searchCommons_(PHOTO_QUERIES[name] || name);
    if (!imgs.length && PHOTO_QUERIES[name]) imgs = searchCommons_(name);
    if (!imgs.length) { miss.push(name); continue; }

    const ids = [], credits = [];
    imgs.slice(0, PHOTO_CONFIG.PER_PLACE).forEach((im, k) => {
      try {
        const blob = UrlFetchApp.fetch(im.url, { headers: { 'User-Agent': PHOTO_CONFIG.UA } }).getBlob()
          .setName(name.slice(0, 50) + '_' + (k + 1) + '.jpg');
        const file = folder.createFile(blob);
        file.setDescription('ที่มา: ' + im.page + '\nผู้ถ่าย: ' + im.artist + '\nสัญญาอนุญาต: ' + im.license);
        try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
        ids.push(file.getId());
        credits.push(im.artist + ' (' + im.license + ')');
      } catch (e) {
        Logger.log('ดาวน์โหลดไม่สำเร็จ ' + name + ': ' + e.message);
      }
    });
    if (!ids.length) { miss.push(name); continue; }

    const r = i + 2;
    sh.getRange(r, cPhoto + 1).setValue(ids.join(','));
    const detail = String(row[cDetail] || '');
    if (detail.indexOf('ที่มาภาพ') === -1) {
      sh.getRange(r, cDetail + 1).setValue(detail + '\n\nที่มาภาพ: ' + credits.join(', ') + ' จาก Wikimedia Commons');
    }
    done++;
    Utilities.sleep(500);
  }
  Logger.log('เพิ่มภาพแล้ว ' + done + ' แห่ง');
  if (miss.length) Logger.log('ไม่พบภาพ ' + miss.length + ' แห่ง: ' + miss.join(' | '));
}

function searchCommons_(q) {
  const url = 'https://commons.wikimedia.org/w/api.php?action=query&format=json&generator=search'
    + '&gsrnamespace=6&gsrlimit=5&gsrsearch=' + encodeURIComponent(q + ' filetype:bitmap')
    + '&prop=imageinfo&iiprop=url|extmetadata|mime&iiurlwidth=' + PHOTO_CONFIG.WIDTH;
  try {
    const res = UrlFetchApp.fetch(url, { headers: { 'User-Agent': PHOTO_CONFIG.UA }, muteHttpExceptions: true });
    const code = res.getResponseCode();
    if (code !== 200) {
      Logger.log('ค้นหาไม่สำเร็จ ' + q + ': HTTP ' + code + ' ' + res.getContentText().slice(0, 200));
      return [];
    }
    const pages = (JSON.parse(res.getContentText()).query || {}).pages || {};
    return Object.keys(pages).map(k => pages[k])
      .sort((a, b) => (a.index || 0) - (b.index || 0))
      .map(p => {
        const ii = (p.imageinfo || [])[0] || {};
        const md = ii.extmetadata || {};
        const strip = v => String((v && v.value) || '').replace(/<[^>]*>/g, '').trim();
        return {
          url: ii.thumburl || ii.url,
          page: ii.descriptionurl || '',
          mime: ii.mime || '',
          artist: strip(md.Artist) || 'ไม่ระบุชื่อ',
          license: strip(md.LicenseShortName) || 'ตามที่ระบุใน Wikimedia Commons'
        };
      })
      .filter(x => x.url && /^image\/(jpeg|png)$/.test(x.mime));
  } catch (e) {
    Logger.log('ค้นหาไม่สำเร็จ ' + q + ': ' + e.message);
    return [];
  }
}

/** ทดสอบการเชื่อมต่อ Wikimedia Commons และแสดงผลละเอียดในบันทึกการดำเนินการ */
function testCommonsConnection() {
  const url = 'https://commons.wikimedia.org/w/api.php?action=query&format=json&generator=search'
    + '&gsrnamespace=6&gsrlimit=3&gsrsearch=' + encodeURIComponent('Wat Phra Mahathat Woramahawihan')
    + '&prop=imageinfo&iiprop=url|mime&iiurlwidth=800';
  const res = UrlFetchApp.fetch(url, { headers: { 'User-Agent': PHOTO_CONFIG.UA }, muteHttpExceptions: true });
  Logger.log('HTTP ' + res.getResponseCode());
  Logger.log(res.getContentText().slice(0, 800));
}
