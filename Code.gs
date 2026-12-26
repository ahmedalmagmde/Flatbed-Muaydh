const SHEET = 'السطحات';

// شغّلها مرة واحدة فقط
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  sh.getRange(1, 1, 1, 7).setValues([['موافق', 'الاسم', 'الجوال', 'المدينة', 'النوع', 'الصورة', 'التاريخ']]);
}

function doGet(e) {
  if (e && e.parameter.list) return json(getDrivers());
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('سطحة معيض')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  register(JSON.parse(e.postData.contents));
  return json({ ok: true });
}

function json(x) {
  return ContentService.createTextOutput(JSON.stringify(x))
    .setMimeType(ContentService.MimeType.JSON);
}

// تظهر للزوار الصفوف المعلّم عليها "موافق" فقط
function getDrivers() {
  const rows = SpreadsheetApp.getActive().getSheetByName(SHEET).getDataRange().getDisplayValues().slice(1);
  return rows.filter(r => r[0] === 'TRUE').map(r => ({
    name: r[1], phone: r[2], location: r[3], type: r[4], image: r[5]
  }));
}

function register(d) {
  const clean = v => {
    const t = String(v || '').trim().slice(0, 60);
    return /^[=+\-@]/.test(t) ? ' ' + t : t;
  };
  if (!clean(d.name) || !clean(d.phone) || !clean(d.location)) throw new Error('missing');
  const img = String(d.image || '');
  const okImg = img.length < 45000 && /^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(img);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET);
    const row = sh.getLastRow() + 1;
    sh.getRange(row, 3).setNumberFormat('@'); // يحفظ الصفر في رقم الجوال
    sh.getRange(row, 1, 1, 7).setValues([[false, clean(d.name), clean(d.phone), clean(d.location), clean(d.type), okImg ? img : '', new Date()]]);
    sh.getRange(row, 1).insertCheckboxes();
  } finally {
    lock.releaseLock();
  }
}
