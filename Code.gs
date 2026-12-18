/**
 * =====================================================================
 * פרויקט: מערכת איסוף חבילות - נריה
 * קובץ: Code.gs
 * גרסה: 1.04
 * תאריך עדכון: 18/12/2026
 * שיחה: מערכת איסוף חבילות - נריה
 * תיאור: שרת Google Apps Script עבור מערכת איסוף החבילות הקהילתית,
 *        כולל תמיכה ב-Web App רגיל וב-JSON API (doGet / doPost) עבור PWA.
 * סדר פונקציות: אלפביתי.
 * =====================================================================
 */

const SHEET_LOCATIONS = 'Locations';
const SHEET_PACKAGES = 'Packages';
const SHEET_USERS = 'Users';
const SHEET_DELETIONS = 'מחיקות';

/**
 * מוסיף חבילה חדשה לגיליון Packages.
 * @param {Object} p נתוני החבילה
 * @return {Object} תוצאת הפעולה
 */
function addPackage(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PACKAGES);
  const id = 'PKG-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
  const now = new Date();
  const expiry = new Date(now.getTime() + 14 * 24 * 60 * 60 * 1000);

  if (p.isNewLocation && p.location) {
    ensureLocationExists(p.location);
  }

  sheet.appendRow([
    id,
    p.carrier || '',
    p.recipientName || '',
    p.location || '',
    p.pickupCode || '',
    p.shipmentRef || '',
    Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    Utilities.formatDate(expiry, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
    14,
    'ממתינה',
    '',
    '',
    p.notes || '',
    p.link || '',
    p.reporterName || '',
    p.reporterPhone || '',
    p.rawSms || ''
  ]);

  return { success: true, id: id, message: 'החבילה נשמרה בהצלחה!' };
}

/**
 * מחזיר תגובת JSON תקנית עבור קריאות fetch מה-PWA.
 * @param {Object} obj אובייקט להמרה ל-JSON
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function buildJsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * מבטל ומוחק חבילה מגיליון Packages ומתעד בגיליון מחיקות.
 * @param {string} id מזהה החבילה
 * @return {Object} תוצאת הפעולה
 */
function cancelPackage(id) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PACKAGES);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) {
      const delSheet = ss.getSheetByName(SHEET_DELETIONS);
      if (delSheet) {
        delSheet.appendRow([new Date(), 'ביטול חבילה', JSON.stringify(data[i])]);
      }
      sheet.deleteRow(i + 1);
      return { success: true, message: 'הדיווח על החבילה בוטל.' };
    }
  }
  return { success: false, message: 'החבילה לא נמצאה.' };
}

/**
 * נקודת כניסה HTTP GET עבור Web App / קריאות JSON מה-PWA.
 * @param {Object} e אובייקט בקשת HTTP
 * @return {GoogleAppsScript.Content.TextOutput|GoogleAppsScript.HTML.HtmlOutput}
 */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === 'getInitialData') {
    try {
      return buildJsonResponse({ success: true, data: getInitialData() });
    } catch (err) {
      return buildJsonResponse({ success: false, message: err.message });
    }
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('מערכת איסוף חבילות - נריה')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * נקודת כניסה HTTP POST עבור פעולות כתיבה ועדכון מה-PWA.
 * @param {Object} e אובייקט בקשת HTTP עם גוף JSON
 * @return {GoogleAppsScript.Content.TextOutput}
 */
function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const action = body.action || '';
    const p = body.payload || {};
    let result;

    switch (action) {
      case 'registerUser':
        result = registerUser(p);
        break;
      case 'addPackage':
        result = addPackage(p);
        break;
      case 'updatePackage':
        result = updatePackage(p);
        break;
      case 'cancelPackage':
        result = cancelPackage(p.id);
        break;
      case 'markPackagesCollected':
        result = markPackagesCollected(p.ids, p.collectorName, p.collectorPhone);
        break;
      case 'revertPackageToPending':
        result = revertPackageToPending(p.id);
        break;
      case 'setOnTheWay':
        result = setOnTheWay(p.locationName, p.userName, p.timing);
        break;
      default:
        result = { success: false, message: 'פעולה לא מוכרת ב-POST.' };
    }

    return buildJsonResponse(result);
  } catch (err) {
    return buildJsonResponse({ success: false, message: err.message });
  }
}

/**
 * מוודא שנקודת איסוף חדשה קיימת בלשונית Locations.
 * @param {string} name שם נקודת האיסוף
 */
function ensureLocationExists(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_LOCATIONS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(name).trim()) return;
  }
  sheet.appendRow([name, 'נריה', '', '', '', '', 'פעילה (חדשה)']);
}

/**
 * מחזיר נתוני אתחול: מיקומים, חבילות ממתינות, חבילות שנאספו לאחרונה ומשתמשים.
 * @return {Object} אובייקט נתוני המערכת
 */
function getInitialData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const locSheet = ss.getSheetByName(SHEET_LOCATIONS);
  const locRows = locSheet ? locSheet.getDataRange().getValues() : [];
  const locations = [];
  for (let i = 1; i < locRows.length; i++) {
    if (!locRows[i][0]) continue;
    locations.push({
      name: String(locRows[i][0]).trim(),
      city: String(locRows[i][1] || ''),
      address: String(locRows[i][2] || ''),
      hours: String(locRows[i][3] || ''),
      keywords: String(locRows[i][4] || ''),
      wazeUrl: String(locRows[i][5] || ''),
      status: String(locRows[i][6] || '')
    });
  }

  const pkgSheet = ss.getSheetByName(SHEET_PACKAGES);
  const pkgRows = pkgSheet ? pkgSheet.getDataRange().getValues() : [];
  const packages = [];
  const collectedPackages = [];

  for (let i = 1; i < pkgRows.length; i++) {
    const r = pkgRows[i];
    if (!r[0]) continue;
    const status = String(r[9] || '').trim();
    const item = {
      id: String(r[0]),
      carrier: String(r[1] || ''),
      recipientName: String(r[2] || ''),
      location: String(r[3] || ''),
      pickupCode: String(r[4] || ''),
      shipmentRef: String(r[5] || ''),
      status: status,
      onTheWay: String(r[10] || ''),
      collectedBy: String(r[11] || ''),
      notes: String(r[12] || ''),
      link: String(r[13] || '')
    };
    if (status === 'ממתינה' || status === 'בדרך') {
      packages.push(item);
    } else if (status === 'נאספה') {
      collectedPackages.unshift(item);
    }
  }

  const usrSheet = ss.getSheetByName(SHEET_USERS);
  const usrRows = usrSheet ? usrSheet.getDataRange().getValues() : [];
  const users = [];
  for (let i = 1; i < usrRows.length; i++) {
    if (!usrRows[i][0]) continue;
    users.push({
      name: String(usrRows[i][0]).trim(),
      phone: String(usrRows[i][1] || '').trim(),
      email: String(usrRows[i][2] || '').trim()
    });
  }

  return {
    locations: locations,
    packages: packages,
    collectedPackages: collectedPackages.slice(0, 25),
    users: users
  };
}

/**
 * מסמן חבילות כנאספות ומחזיר רשימת נמענים לעדכון בוצפ.
 * @param {Array<string>} ids מזהי חבילות
 * @param {string} collectorName שם האוסף
 * @param {string} collectorPhone טלפון האוסף
 * @return {Object} תוצאת הפעולה
 */
function markPackagesCollected(ids, collectorName, collectorPhone) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PACKAGES);
  const data = sheet.getDataRange().getValues();
  const idSet = new Set((ids || []).map(String));
  const notifyList = [];

  for (let i = 1; i < data.length; i++) {
    const pkgId = String(data[i][0]);
    if (idSet.has(pkgId)) {
      sheet.getRange(i + 1, 10).setValue('נאספה');
      sheet.getRange(i + 1, 11).setValue('');
      sheet.getRange(i + 1, 12).setValue(`${collectorName} (${collectorPhone})`);

      const recipientName = String(data[i][2] || '');
      const phone = findUserPhoneByName(ss, recipientName);
      notifyList.push({
        recipientName: recipientName,
        phone: phone,
        code: String(data[i][4] || ''),
        location: String(data[i][3] || '')
      });
    }
  }

  return { success: true, notifyList: notifyList };
}

/**
 * מאתר מספר טלפון של נמען לפי שם בלשונית Users.
 * @param {GoogleAppsScript.Spreadsheet.Spreadsheet} ss גיליון
 * @param {string} name שם משתמש
 * @return {string} טלפון
 */
function findUserPhoneByName(ss, name) {
  const usrSheet = ss.getSheetByName(SHEET_USERS);
  if (!usrSheet) return '';
  const rows = usrSheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === String(name).trim()) {
      return String(rows[i][1] || '').trim();
    }
  }
  return '';
}

/**
 * רושם משתמש חדש או מעדכן משתמש קיים בלשונית Users.
 * @param {Object} u פרטי משתמש
 * @return {Object} תוצאת הפעולה
 */
function registerUser(u) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_USERS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(u.name).trim()) {
      sheet.getRange(i + 1, 2).setValue(u.phone || '');
      sheet.getRange(i + 1, 3).setValue(u.email || '');
      return { success: true, message: 'הפרטים עודכנו בהצלחה!' };
    }
  }
  sheet.appendRow([u.name, u.phone || '', u.email || '', new Date()]);
  return { success: true, message: 'נרשמת בהצלחה!' };
}

/**
 * מחזיר חבילה שסומנה כנאספה חזרה לסטטוס ממתינה.
 * @param {string} pkgId מזהה החבילה
 * @return {Object} תוצאת הפעולה
 */
function revertPackageToPending(pkgId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PACKAGES);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(pkgId)) {
      sheet.getRange(i + 1, 10).setValue('ממתינה');
      sheet.getRange(i + 1, 12).setValue('');
      return { success: true, message: 'החבילה הוחזרה לרשימת הממתינות.' };
    }
  }
  return { success: false, message: 'החבילה לא נמצאה.' };
}

/**
 * מעדכן סטטוס "אני בדרך" לחבילות הממתינות בנקודה נבחרת.
 * @param {string} locationName שם נקודת האיסוף
 * @param {string} userName שם המשתמש
 * @param {string} timing טקסט זמן
 * @return {Object} תוצאת הפעולה
 */
function setOnTheWay(locationName, userName, timing) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PACKAGES);
  const data = sheet.getDataRange().getValues();
  const label = timing ? `${userName} - ${timing}` : '';
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][3]).trim() === String(locationName).trim()) {
      const st = String(data[i][9] || '').trim();
      if (st === 'ממתינה' || st === 'בדרך') {
        sheet.getRange(i + 1, 10).setValue(timing ? 'בדרך' : 'ממתינה');
        sheet.getRange(i + 1, 11).setValue(label);
      }
    }
  }
  return { success: true };
}

/**
 * מעדכן פרטי חבילה קיימת בגיליון Packages.
 * @param {Object} p נתוני החבילה המעודכנים
 * @return {Object} תוצאת הפעולה
 */
function updatePackage(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_PACKAGES);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(p.id)) {
      sheet.getRange(i + 1, 2).setValue(p.carrier || '');
      sheet.getRange(i + 1, 3).setValue(p.recipientName || '');
      sheet.getRange(i + 1, 4).setValue(p.location || '');
      sheet.getRange(i + 1, 5).setValue(p.pickupCode || '');
      sheet.getRange(i + 1, 6).setValue(p.shipmentRef || '');
      sheet.getRange(i + 1, 13).setValue(p.notes || '');
      return { success: true, message: 'החבילה עודכנה!' };
    }
  }
  return { success: false, message: 'החבילה לא נמצאה לעדכון.' };
}
