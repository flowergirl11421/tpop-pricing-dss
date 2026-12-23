// รัน setup() หนึ่งครั้งก่อน Deploy เพื่อสร้างชีต visits, feedback และ summary
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const make = (name, header) => {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(header);
    return sh;
  };
  make('visits', ['time', 'visitorId', 'ip', 'userAgent', 'referrer']);
  make('feedback', ['time', 'visitorId', 'ip', 'name', 'rating', 'comment']);
  const sum = make('summary', ['รายการ', 'ค่า']);
  sum.getRange('A2:B6').setValues([
    ['จำนวนครั้งที่เข้าใช้', '=COUNTA(visits!A2:A)'],
    ['จำนวนคน (นับตามเครื่อง/เบราว์เซอร์)', '=IFERROR(COUNTUNIQUE(visits!B2:B),0)'],
    ['จำนวน IP ไม่ซ้ำ', '=IFERROR(COUNTUNIQUE(visits!C2:C),0)'],
    ['จำนวนความคิดเห็น', '=COUNTA(feedback!A2:A)'],
    ['คะแนนเฉลี่ย', '=IFERROR(AVERAGE(feedback!E2:E),"-")']
  ]);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const d = JSON.parse(e.postData.contents);
    // ตัดความยาว และกันข้อความที่ขึ้นต้นเหมือนสูตรไม่ให้ Sheet นำไปคำนวณ
    const clean = v => {
      const s = String(v || '').slice(0, 2000);
      return /^[=+\-@]/.test(s) ? "'" + s : s;
    };
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet, row;
    if (d.type === 'visit') {
      sheet = ss.getSheetByName('visits');
      row = [new Date(), clean(d.visitorId), clean(d.ip), clean(d.userAgent), clean(d.referrer)];
    } else if (d.type === 'feedback' && Number.isInteger(d.rating) && d.rating >= 1 && d.rating <= 10) {
      sheet = ss.getSheetByName('feedback');
      row = [new Date(), clean(d.visitorId), clean(d.ip), clean(d.name), d.rating, clean(d.comment)];
    } else {
      return reply(false);
    }
    lock.waitLock(10000);
    sheet.appendRow(row);
    return reply(true);
  } catch (err) {
    return reply(false);
  } finally {
    lock.releaseLock();
  }
}

function reply(ok) {
  return ContentService.createTextOutput(JSON.stringify({ ok: ok }))
    .setMimeType(ContentService.MimeType.JSON);
}
