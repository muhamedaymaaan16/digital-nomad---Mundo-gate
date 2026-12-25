/**
 * MUNDO GATE — ليدز صفحة Spain Digital Nomad → Google Sheets
 *
 * خطوات الربط:
 * 1) افتح script.new بحساب Google صاحب الشيت، والصق الكود ده.
 * 2) شغّل setup() مرة واحدة ووافق على الصلاحيات (هيعمل تبويب "DNV Assessments").
 * 3) Deploy > New deployment > Web app  |  Execute as: Me  |  Who has access: Anyone
 * 4) انسخ رابط /exec والصقه في GOOGLE_SHEETS_WEBHOOK_URL أول السكريبت داخل index.html.
 * بعد أي تعديل هنا: Deploy > Manage deployments > Edit > Version: New version.
 */
const SHEET_ID = "PUT_YOUR_SHEET_ID_HERE"; // نفس ملف الـ CRM الحالي
const SHEET_NAME = "DNV Assessments";   // تبويب مستقل، مش بيلمس "Travel Leads"
const NOTIFY_EMAIL = "";          // اكتب إيميل لو عايز إشعار مع كل ليد
const HEADERS = ["Submitted At", "Lead ID", "Full Name", "WhatsApp", "Work Type", "Monthly Income (EUR)", "Applicant Type", "Timeline",
  "Segment", "Language", "Source", "Status", "Email", "Nationality", "Residence", "Qualification / Experience", "Note"];

function setup() { tab(); }

function doGet() { return reply({ ok: true, message: "DNV form is connected" }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const d = JSON.parse(e.postData.contents);
    const wa = String(d.whatsapp || "");
    if (!d.full_name || !/^[1-9]\d{7,14}$/.test(wa) || d.consent_checkbox !== true) throw new Error("Invalid lead");
    const row = [new Date(), d.lead_id, d.full_name, wa, d.work_type, d.monthly_income, d.applicant_type, d.timeline,
      d.segment, d.lang, d.source, "New Lead", d.email, d.nationality, d.residence, d.qualification, d.note]
      .map(function (v) { return v instanceof Date ? v : clean(v); });
    tab().appendRow(row);
    if (NOTIFY_EMAIL) {
      try { MailApp.sendEmail(NOTIFY_EMAIL, "New DNV lead (" + clean(d.segment) + ")", "Open the DNV Assessments tab to follow up."); }
      catch (mailErr) { console.error(mailErr); } // الليد اتحفظ خلاص
    }
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false, error: String(err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function tab() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() <= 1) { // تبويب جديد أو لسه فاضي: اكتب العناوين الحالية
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

/** يقص القيم الطويلة ويمنع تشغيل أي نص كمعادلة داخل الشيت */
function clean(v) {
  const s = String(v === undefined || v === null ? "" : v).slice(0, 500);
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
