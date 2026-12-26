const SHEET = 'السطحات';

// شغّلها مرة واحدة فقط
function setup() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET) || ss.insertSheet(SHEET);
  sh.getRange(1, 1, 1, 7).setValues([['موافق', 'الاسم', 'الجوال', 'المدينة', 'النوع', 'الصورة', 'التاريخ']]);
}

function doGet(e) {
  if (e && e.parameter.list) return json(getDrivers());
  return HtmlService.createHtmlOutputFromFile('Admin')
    .setTitle('لوحة سطحة معيض')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  if (!d.admin) {
    register(d);
    return json({ ok: true });
  }
  const actions = { adminList: adminList, adminAdd: adminAdd, adminSet: adminSet };
  try {
    return json({ rows: actions[d.admin](d.pass, ...d.args) });
  } catch (x) {
    return json({ error: x.message });
  }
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
    return row;
  } finally {
    lock.releaseLock();
  }
}

// ===== لوحة الأدمن: كلمة السر في Project Settings > Script properties باسم ADMIN_PASS =====
function check(pass) {
  const real = PropertiesService.getScriptProperties().getProperty('ADMIN_PASS');
  if (!real || pass !== real) {
    Utilities.sleep(2000);
    throw new Error('كلمة السر غلط');
  }
}

function sheet() {
  return SpreadsheetApp.getActive().getSheetByName(SHEET);
}

function adminList(pass) {
  check(pass);
  return sheet().getDataRange().getDisplayValues().slice(1)
    .map((r, i) => ({ row: i + 2, ok: r[0] === 'TRUE', name: r[1], phone: r[2], location: r[3], type: r[4], image: r[5] }))
    .filter(d => d.name);
}

function adminAdd(pass, d) {
  check(pass);
  sheet().getRange(register(d), 1).setValue(true);
  return adminList(pass);
}

// action: show أو hide أو del
function adminSet(pass, row, phone, action) {
  check(pass);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (sheet().getRange(row, 3).getDisplayValue() === phone) {
      if (action === 'del') sheet().deleteRow(row);
      else sheet().getRange(row, 1).setValue(action === 'show');
    }
  } finally {
    lock.releaseLock();
  }
  return adminList(pass);
}
