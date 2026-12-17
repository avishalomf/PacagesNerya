/**
 * =====================================================================
 * פרויקט: מערכת איסוף חבילות - נריה
 * קובץ: Code.gs
 * גרסה: 1.00
 * תאריך עדכון: 17/12/2026
 * תיאור: לוגיקת צד שרת עבור Web App לאיסוף וריכוז חבילות קהילתי.
 *        כולל רישום משתמשים, מניעת כפילויות, תפוגה (14 יום),
 *        עדכון "אני בדרך", איסוף מרובה עם מייל אוטומטי והוספת מיקומים.
 * סדר פונקציות: אלפביתי.
 * =====================================================================
 */

const ADMIN_EMAIL = 'AvishalomF@gmail.com';
const DEFAULT_EXPIRY_DAYS = 14;
const SHEET_LOCATIONS = 'Locations';
const SHEET_PACKAGES = 'Packages';
const SHEET_USERS = 'Users';

/**
 * מוסיף חבילה חדשה לגיליון Packages לאחר בדיקת כפילויות.
 * אם הוזנה נקודת איסוף חדשה שאינה ברשימה - שולח התראה במייל למנהל.
 * @param {Object} pkgData נתוני החבילה מהטופס
 * @return {Object} תוצאת השמירה
 */
function addPackage(pkgData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const pkgSheet = ss.getSheetByName(SHEET_PACKAGES);
  const locSheet = ss.getSheetByName(SHEET_LOCATIONS);
  if (!pkgSheet || !locSheet) {
    return { success: false, message: 'חסרות לשוניות Locations או Packages בגיליון.' };
  }

  const cleanCode = String(pkgData.pickupCode || '').trim();
  const cleanRef = String(pkgData.shipmentRef || '').trim();

  // בדיקת כפילויות מול חבילות ממתינות
  const existingData = pkgSheet.getDataRange().getValues();
  for (let i = 1; i < existingData.length; i++) {
    const row = existingData[i];
    const rowStatus = String(row[9] || '').trim();
    if (rowStatus !== 'ממתינה' && rowStatus !== 'בדרך') continue;

    const rowCode = String(row[4] || '').trim();
    const rowRef = String(row[5] || '').trim();

    const codeMatch = cleanCode && rowCode && (rowCode === cleanCode || rowCode.includes(cleanCode));
    const refMatch = cleanRef && rowRef && (rowRef === cleanRef || rowRef.includes(cleanRef));

    if (codeMatch || refMatch) {
      return {
        success: false,
        duplicate: true,
        message: 'החבילה כבר רשומה במערכת (ממתינה לאיסוף בנקודה: ' + row[3] + ', עבור: ' + row[2] + '). לא נוספה כפילות.'
      };
    }
  }

  // בדיקה אם נקודת האיסוף חדשה (לא קיימת ב-Locations)
  const locNames = getLocations().map(l => l.name);
  if (pkgData.isNewLocation && pkgData.location && !locNames.includes(pkgData.location)) {
    try {
      MailApp.sendEmail({
        to: ADMIN_EMAIL,
        subject: 'בקשה להוספת נקודת איסוף חדשה: ' + pkgData.location,
        body: 'שלום,\n\nהמשתמש ' + (pkgData.reporterName || 'לא ידוע') + ' (' + (pkgData.reporterPhone || '') + ') דיווח על חבילה במיקום חדש שאינו ברשימה:\n' +
              'שם הנקודה: ' + pkgData.location + '\n' +
              'תוכן המסרון המקורי:\n' + (pkgData.rawSms || 'לא סופק') + '\n\n' +
              'החבילה נשמרה ומופיעה לאיסוף תחת שם זה. ניתן להוסיף את הנקודה באופן קבוע בלשונית Locations בגיליון.'
      });
    } catch (e) {
      // ממשיכים גם אם שליחת המייל נכשלה
    }
  }

  const lastRow = pkgSheet.getLastRow();
  const nextNum = Math.max(1, lastRow);
  const newId = 'PKG-' + String(nextNum).padStart(3, '0');
  const today = new Date();
  const nextRowIdx = lastRow + 1;

  const newRow = [
    newId,
    pkgData.carrier || '',
    pkgData.recipientName || pkgData.reporterName || '',
    pkgData.location || '',
    cleanCode,
    cleanRef,
    today,
    '=G' + nextRowIdx + '+' + DEFAULT_EXPIRY_DAYS,
    '=IF(OR(J' + nextRowIdx + '="ממתינה",J' + nextRowIdx + '="בדרך"), H' + nextRowIdx + '-TODAY(), 0)',
    'ממתינה',
    '',
    '',
    pkgData.notes || '',
    pkgData.link || ''
  ];

  pkgSheet.appendRow(newRow);
  return { success: true, id: newId, message: 'החבילה נשמרה בהצלחה (מזהה: ' + newId + ').' };
}

/**
 * מבטל / מוחק דיווח חבילה שגוי (משנה סטטוס ל-'בוטל').
 * @param {string} pkgId מזהה החבילה
 * @return {Object} תוצאת העדכון
 */
function cancelPackage(pkgId) {
  const rowIndex = findPackageRow_(pkgId);
  if (rowIndex === -1) return { success: false, message: 'חבילה לא נמצאה.' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  sheet.getRange(rowIndex, 10).setValue('בוטל');
  return { success: true, message: 'הדיווח בוטל והוסר מרשימת האיסוף.' };
}

/**
 * פונקציית עזר יומית (לטריגר): מסמנת חבילות שעברו את תאריך התפוגה כ-'פג תוקף'.
 */
function checkExpiredPackages() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  const today = new Date();
  today.setHours(0, 0, 0, 0);

  for (let i = 1; i < data.length; i++) {
    const status = String(data[i][9] || '').trim();
    const expiryDate = data[i][7];
    if ((status === 'ממתינה' || status === 'בדרך') && expiryDate instanceof Date) {
      if (expiryDate < today) {
        sheet.getRange(i + 1, 10).setValue('פג תוקף');
      }
    }
  }
}

/**
 * מציג את דף ה-HTML הראשי של המערכת (Web App).
 * @return {HtmlOutput} דף הממשק
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('מערכת איסוף חבילות - נריה')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

/**
 * פונקציית עזר פנימית למציאת שורת חבילה לפי מזהה (PKG-xxx).
 * @param {string} pkgId מזהה החבילה
 * @return {number} מספר השורה (1-based) או -1 אם לא נמצאה
 */
function findPackageRow_(pkgId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  if (!sheet) return -1;
  const ids = sheet.getRange(1, 1, sheet.getLastRow(), 1).getValues();
  for (let i = 1; i < ids.length; i++) {
    if (String(ids[i][0]).trim() === String(pkgId).trim()) {
      return i + 1;
    }
  }
  return -1;
}

/**
 * מחזיר את כל הנתונים הדרושים לאתחול המסך הראשי בקריאה אחת מהירה.
 * @return {Object} רשימת מיקומים, חבילות פעילות ומשתמשים
 */
function getInitialData() {
  return {
    locations: getLocations(),
    packages: getPendingPackages(),
    users: getUsers_()
  };
}

/**
 * שולף את כל נקודות האיסוף הפעילות מלשונית Locations.
 * @return {Array<Object>} מערך מיקומים
 */
function getLocations() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOCATIONS);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const formulas = sheet.getDataRange().getFormulas();
  const list = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const name = String(row[0] || '').trim();
    const status = String(row[6] || '').trim();
    if (!name || status === 'לא פעילה' || status === 'מושבתת') continue;

    // חילוץ כתובת URL מתוך נוסחת HYPERLINK אם קיימת
    let wazeUrl = String(row[5] || '').trim();
    const f = String(formulas[i][5] || '');
    if (f && f.toUpperCase().includes('HYPERLINK(')) {
      const m = f.match(/HYPERLINK\("([^"]+)"/i);
      if (m && m[1]) wazeUrl = m[1];
    }

    list.push({
      name: name,
      city: String(row[1] || '').trim(),
      address: String(row[2] || '').trim(),
      hours: String(row[3] || '').trim(),
      keywords: String(row[4] || '').trim(),
      wazeUrl: wazeUrl
    });
  }
  return list;
}

/**
 * שולף את כל החבילות הפעילות (בסטטוס 'ממתינה' או 'בדרך').
 * @return {Array<Object>} מערך חבילות פעילות
 */
function getPendingPackages() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const list = [];

  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const status = String(row[9] || '').trim();
    if (status !== 'ממתינה' && status !== 'בדרך') continue;

    const repDate = row[6] instanceof Date
      ? Utilities.formatDate(row[6], Session.getScriptTimeZone(), 'dd/MM/yyyy')
      : String(row[6] || '');

    list.push({
      id: String(row[0] || '').trim(),
      carrier: String(row[1] || '').trim(),
      recipientName: String(row[2] || '').trim(),
      location: String(row[3] || '').trim(),
      pickupCode: String(row[4] || '').trim(),
      shipmentRef: String(row[5] || '').trim(),
      reportDate: repDate,
      daysLeft: row[8],
      status: status,
      onTheWay: String(row[10] || '').trim(),
      notes: String(row[12] || '').trim(),
      link: String(row[13] || '').trim()
    });
  }
  return list;
}

/**
 * פונקציית עזר פנימית לשליפת מאגר המשתמשים מלשונית Users.
 * @return {Array<Object>} מערך משתמשים
 */
function getUsers_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  const users = [];
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0] || '').trim();
    if (!name) continue;
    users.push({
      name: name,
      phone: String(data[i][1] || '').trim(),
      email: String(data[i][2] || '').trim()
    });
  }
  return users;
}

/**
 * מסמן חבילה אחת או יותר כ-'נאספה', שולח מייל לנמען (אם יש לו כתובת)
 * ומחזיר פרטי קשר לאוסף עבור כפתורי הוצפ.
 * @param {Array<string>} pkgIds מערך מזהי חבילות
 * @param {string} collectorName שם האוסף
 * @param {string} collectorPhone טלפון האוסף
 * @return {Object} תוצאת האיסוף ורשימת נמענים למשלוח וצפ
 */
function markPackagesCollected(pkgIds, collectorName, collectorPhone) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  const users = getUsers_();
  const notifyList = [];

  pkgIds.forEach(id => {
    const rowIdx = findPackageRow_(id);
    if (rowIdx === -1) return;
    const row = sheet.getRange(rowIdx, 1, 1, 14).getValues()[0];
    const recipientName = String(row[2] || '').trim();
    const location = String(row[3] || '').trim();
    const code = String(row[4] || '').trim();

    sheet.getRange(rowIdx, 10).setValue('נאספה');
    sheet.getRange(rowIdx, 11).setValue('');
    sheet.getRange(rowIdx, 12).setValue(collectorName + (collectorPhone ? ' (' + collectorPhone + ')' : ''));

    // איתור פרטי קשר של הנמען
    const matchedUser = users.find(u => u.name === recipientName || recipientName.includes(u.name));
    const recipientEmail = matchedUser ? matchedUser.email : '';
    const recipientPhone = matchedUser ? matchedUser.phone : '';

    if (recipientEmail && recipientName !== collectorName) {
      try {
        MailApp.sendEmail({
          to: recipientEmail,
          subject: 'החבילה שלך נאספה מ' + location + '!',
          body: 'שלום ' + recipientName + ',\n\n' +
                collectorName + ' אסף/ה עבורך את החבילה (קוד/משלוח: ' + code + ') מנקודת האיסוף ' + location + '.\n' +
                'ניתן ליצור קשר לתיאום איסוף בטלפון: ' + (collectorPhone || 'לא צוין') + '.\n\n' +
                'בברכה,\nמערכת איסוף חבילות - נריה'
        });
      } catch (e) {
        // התעלמות משגיאת מייל כדי לא לעצור את האיסוף
      }
    }

    if (recipientName !== collectorName) {
      notifyList.push({
        id: id,
        recipientName: recipientName,
        phone: recipientPhone,
        location: location,
        code: code
      });
    }
  });

  return { success: true, notifyList: notifyList };
}

/**
 * רושם משתמש חדש בלשונית Users (או מעדכן פרטים אם הטלפון כבר קיים).
 * @param {Object} userData {name, phone, email}
 * @return {Object} תוצאת הרישום
 */
function registerUser(userData) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_USERS);
  if (!sheet) return { success: false, message: 'לשונית Users לא נמצאה.' };

  const cleanPhone = String(userData.phone || '').replace(/\D/g, '');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const existingPhone = String(data[i][1] || '').replace(/\D/g, '');
    if (cleanPhone && existingPhone === cleanPhone) {
      sheet.getRange(i + 1, 1).setValue(userData.name);
      sheet.getRange(i + 1, 3).setValue(userData.email || '');
      return { success: true, user: userData, message: 'פרטיך עודכנו בהצלחה.' };
    }
  }

  sheet.appendRow([
    userData.name,
    userData.phone,
    userData.email || '',
    Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd')
  ]);
  return { success: true, user: userData, message: 'נרשמת בהצלחה!' };
}

/**
 * מחזיר חבילה מסומנת לסטטוס 'ממתינה' (ביטול איסוף שגוי).
 * @param {string} pkgId מזהה החבילה
 * @return {Object} תוצאת הפעולה
 */
function revertPackageToPending(pkgId) {
  const rowIndex = findPackageRow_(pkgId);
  if (rowIndex === -1) return { success: false, message: 'חבילה לא נמצאה.' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  sheet.getRange(rowIndex, 10).setValue('ממתינה');
  sheet.getRange(rowIndex, 12).setValue('');
  return { success: true, message: 'החבילה הוחזרה לרשימת הממתינות.' };
}

/**
 * מעדכן סטטוס "אני בדרך" עבור כל החבילות הממתינות בנקודת איסוף מסוימת.
 * @param {string} locationName שם נקודת האיסוף
 * @param {string} userName שם האוסף
 * @param {string} timing טקסט זמן ('בשעה הקרובה' / 'היום' / '')
 * @return {Object} תוצאת העדכון
 */
function setOnTheWay(locationName, userName, timing) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  const data = sheet.getDataRange().getValues();
  let updated = 0;

  for (let i = 1; i < data.length; i++) {
    const loc = String(data[i][3] || '').trim();
    const status = String(data[i][9] || '').trim();
    if (loc === locationName && (status === 'ממתינה' || status === 'בדרך')) {
      if (timing) {
        sheet.getRange(i + 1, 10).setValue('בדרך');
        sheet.getRange(i + 1, 11).setValue(userName + ' - ' + timing);
      } else {
        sheet.getRange(i + 1, 10).setValue('ממתינה');
        sheet.getRange(i + 1, 11).setValue('');
      }
      updated++;
    }
  }
  return { success: true, count: updated };
}

/**
 * מעדכן פרטי חבילה קיימת (כפתור "ערוך").
 * @param {Object} pkgData נתונים מעודכנים
 * @return {Object} תוצאת העדכון
 */
function updatePackage(pkgData) {
  const rowIndex = findPackageRow_(pkgData.id);
  if (rowIndex === -1) return { success: false, message: 'חבילה לא נמצאה.' };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PACKAGES);
  sheet.getRange(rowIndex, 3).setValue(pkgData.recipientName);
  sheet.getRange(rowIndex, 4).setValue(pkgData.location);
  sheet.getRange(rowIndex, 5).setValue(pkgData.pickupCode);
  sheet.getRange(rowIndex, 6).setValue(pkgData.shipmentRef);
  sheet.getRange(rowIndex, 13).setValue(pkgData.notes || '');
  return { success: true, message: 'פרטי החבילה עודכנו בהצלחה.' };
}