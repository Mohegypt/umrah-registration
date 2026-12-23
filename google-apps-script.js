/**
 * Google Apps Script لربط صفحة تسجيل رحلات العمرة مباشرة بجدول Google Sheets
 * (جمعية الدعوة بالطائف - نفس أعمدة نموذج جوجل الحالي)
 *
 * طريقة التركيب:
 * 1. افتح جدول البيانات (Google Sheet) الخاص بردود الرحلة.
 * 2. من القائمة العلوية: الإضافات (Extensions) -> Apps Script.
 * 3. احذف أي كود موجود والصق هذا الكود بالكامل، ثم اضغط حفظ (Ctrl+S).
 * 4. اضغط "نشر" (Deploy) -> "نشر جديد" (New deployment).
 * 5. اختر النوع: "تطبيق ويب" (Web app).
 * 6. اجعل "التنفيذ باسم": أنا (Me)، و"من يمكنه الوصول": أي شخص (Anyone).
 * 7. انسخ الرابط الناتج (Web App URL) وضعه في صفحة الويب داخل "إدارة الرحلة -> الربط مع Google Sheets"
 *    أو مباشرة داخل المتغير scriptUrl في ملف index.html قبل نشر الموقع.
 */

const SHEET_NAME = ''; // اتركه فارغاً لاستخدام الورقة الأولى تلقائياً
const MAX_SEATS = 50;  // عدّل السعة القصوى للحافلة حسب الحاجة
const IS_OPEN = true;  // اجعلها false لإغلاق التسجيل

const HEADERS = [
  'طابع زمني',
  'الاسم',
  'عدد المرافقين',
  'اسماء المرافقين',
  'الجنسية',
  'رقم الاقامة أو جواز السفر',
  'رقم الجوال (رقم الواتس)'
];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = SHEET_NAME ? ss.getSheetByName(SHEET_NAME) : ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
  }
  return sheet;
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function countReservedSeats_(sheet) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return 0;
  const values = sheet.getRange(2, 3, lastRow - 1, 1).getValues(); // العمود C: عدد المرافقين
  let total = 0;
  values.forEach(([comp]) => {
    const num = parseInt(String(comp || '0').replace(/[^\d]/g, ''), 10);
    total += 1 + (isNaN(num) ? 0 : num);
  });
  return total;
}

function doGet(e) {
  const sheet = getSheet_();
  const reserved = countReservedSeats_(sheet);
  const remaining = Math.max(0, MAX_SEATS - reserved);
  return jsonOut_({
    ok: true,
    capacity: MAX_SEATS,
    reserved,
    remaining,
    isOpen: IS_OPEN && remaining > 0
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!IS_OPEN) {
      return jsonOut_({ ok: false, error: 'نعتذر، التسجيل مغلق حالياً.' });
    }

    const payload = JSON.parse(e.postData.contents || '{}');
    const sheet = getSheet_();

    const fullName = String(payload.fullName || '').trim();
    const companionsCount = Math.max(0, parseInt(payload.companionsCount, 10) || 0);
    const companionsNames = String(payload.companionsNames || '').trim();
    const nationality = String(payload.nationality || '').trim();
    const idNumber = String(payload.idNumber || '').trim().toUpperCase();
    const phone = String(payload.phone || '').trim();

    if (!fullName || !nationality || !idNumber || !phone) {
      return jsonOut_({ ok: false, error: 'يرجى استكمال جميع الحقول الإلزامية.' });
    }

    // التحقق من توفر المقاعد
    const reserved = countReservedSeats_(sheet);
    const needed = 1 + companionsCount;
    if (reserved + needed > MAX_SEATS) {
      return jsonOut_({
        ok: false,
        error: `المقاعد المتبقية حالياً (${Math.max(0, MAX_SEATS - reserved)}) لا تكفي لهذا الطلب.`
      });
    }

    // منع تكرار رقم الإقامة أو الجواز
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) {
      const existingIds = sheet
        .getRange(2, 6, lastRow - 1, 1)
        .getValues()
        .map(([v]) => String(v || '').trim().toUpperCase());
      if (existingIds.includes(idNumber)) {
        return jsonOut_({ ok: false, error: 'رقم الإقامة أو الجواز مسجّل مسبقاً في هذه الرحلة.' });
      }
    }

    const timestamp = Utilities.formatDate(new Date(), 'Asia/Riyadh', 'yyyy/MM/dd HH:mm:ss');
    const ref = `UMR-${String(lastRow).padStart(3, '0')}`;

    sheet.appendRow([
      timestamp,
      fullName,
      companionsCount,
      companionsNames,
      nationality,
      idNumber,
      `'${phone}` // الحفاظ على الصفر الأول في رقم الجوال
    ]);

    return jsonOut_({
      ok: true,
      ref,
      remaining: Math.max(0, MAX_SEATS - (reserved + needed))
    });
  } catch (err) {
    return jsonOut_({ ok: false, error: 'حدث خطأ في الخادم: ' + err.message });
  } finally {
    lock.releaseLock();
  }
}
