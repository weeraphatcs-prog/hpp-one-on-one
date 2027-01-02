/**
 * ข้อมูล 1:1 รายสัปดาห์สำหรับ Dashboard ของเว็บ "ติดตาม 1:1"
 * อ่านอย่างเดียวจากชีท HPP-Member2027 แท็บ "1-1" และ "สถานะกรอก"
 *
 * วิธีติดตั้ง
 * 1) ในไฟล์เดิม เปลี่ยนชื่อฟังก์ชัน doPost เป็น doPostMain_ (ที่เดียว)
 * 2) สร้างไฟล์สคริปต์ใหม่ชื่อ weekly แล้ววางโค้ดนี้ทั้งหมด
 * 3) เลือกฟังก์ชัน testWeekly แล้วกด Run ดูว่า Log ขึ้นจำนวนคน
 * 4) Deploy > Manage deployments > ดินสอ > Version: New version > Deploy (ลิงก์เดิมไม่เปลี่ยน)
 * ยกเลิก: ลบไฟล์นี้ เปลี่ยนชื่อ doPostMain_ กลับเป็น doPost แล้ว Deploy เวอร์ชันใหม่
 */
const WEEKLY_SHEET_ = '1cmjkuktPH8Ox0eOTyP09pI6X7EYzt1hn0RxrYZWHKG8';
const WEEKLY_YEAR_ = 2027;

function doPost(e) {
  const out = doPostMain_(e);
  try {
    const j = JSON.parse(out.getContent());
    if (!j.ok || !Array.isArray(j.people)) return out;
    addWeekly_(j);
    return ContentService.createTextOutput(JSON.stringify(j)).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    console.error('weekly: ' + err); // ถ้าอ่านรายสัปดาห์ไม่ได้ เว็บยังใช้งานได้ตามเดิม
    return out;
  }
}

function addWeekly_(j) {
  const w = readWeekly_();
  j.weeks = w.weeks;
  j.people.forEach(p => {
    const x = w.map[p.lg + '|' + p.nick];
    if (x) { p.h = x.h; p.b = x.b; } // ส่งเฉพาะคนที่ผู้ใช้มีสิทธิ์เห็นอยู่แล้ว
  });
}

function readWeekly_() {
  const ss = SpreadsheetApp.openById(WEEKLY_SHEET_);
  const A = ss.getSheetByName('1-1').getDataRange().getDisplayValues();
  const F = ss.getSheetByName('สถานะกรอก').getDataRange().getDisplayValues();
  const date = t => {
    const m = /^(\d{1,2})\/(\d{1,2})/.exec(String(t).trim());
    return m ? WEEKLY_YEAR_ + '-' + m[2].padStart(2, '0') + '-' + m[1].padStart(2, '0') : '';
  };
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  const fcol = {};
  F[0].forEach((t, c) => { const d = c > 1 && date(t); if (d) fcol[d] = c; });
  const filled = {};
  F.slice(2).forEach(r => { if (r[1]) filled[r[1].trim()] = r; });

  // คอลัมน์ H เป็นต้นไป เฉพาะสัปดาห์ที่ผ่านมาแล้วและมี LG กรอกอย่างน้อยหนึ่ง LG
  const cols = [];
  A[0].forEach((t, c) => {
    const d = c > 6 && date(t);
    if (d && d <= today && fcol[d] && Object.keys(filled).some(g => filled[g][fcol[d]])) cols.push([c, d]);
  });

  const map = {};
  let lg = '';
  A.slice(2).forEach(r => {
    const a = r[0].trim();
    if (a) { lg = a.indexOf('LG: ') === 0 ? a.slice(4).trim() : ''; return; }
    if (!lg || !r[1].trim()) return;
    const k = lg + '|' + r[2].trim();
    if (k in map) { map[k] = null; return; } // ชื่อเล่นซ้ำใน LG เดียวกัน: ไม่เดา
    map[k] = {
      b: r[4].trim() === '✓',
      h: cols.map(([c, d]) => r[c] === 'TRUE' ? '1' : filled[lg] && filled[lg][fcol[d]] ? '0' : '-').join('')
    };
  });
  return { weeks: cols.map(x => x[1]), map: map };
}

function testWeekly() {
  const w = readWeekly_(), k = Object.keys(w.map);
  console.log('สัปดาห์ที่มีข้อมูล: ' + (w.weeks.join(', ') || 'ยังไม่มี'));
  console.log('จับคู่ได้ ' + k.filter(x => w.map[x]).length + ' คน, ชื่อเล่นซ้ำใน LG: ' + (k.filter(x => !w.map[x]).join(', ') || 'ไม่มี'));
}
