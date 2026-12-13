/**
 * @OnlyCurrentDoc
 */
const CONFIG = {
  SHEET_NAME: "Registrations",
  CAPACITY: 30 // Practice-only limit. Change if desired.
};

function doGet() {
  const sheet = getSheet_();
  const count = Math.max(0, sheet.getLastRow() - 1);
  return json_({ ok: true, count: count, capacity: CONFIG.CAPACITY });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const name = String(data.name || "").trim();
    const email = String(data.email || "").trim().toLowerCase();
    const interest = String(data.interest || "").trim();
    if (!name || name.length > 80) return json_({ ok: false, code: "NAME", message: "請輸入姓名（最多 80 字）。" });
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email) || email.length > 120) return json_({ ok: false, code: "EMAIL", message: "請輸入有效的 Email。" });
    if (!["調墨與印刷", "圖案設計", "認識印刷機具"].includes(interest)) return json_({ ok: false, code: "INTEREST", message: "自訂欄位內容無效。" });
    if (data.agree !== true) return json_({ ok: false, code: "CONSENT", message: "需要同意資料用途才能送出。" });
    lock.waitLock(10000);
    const sheet = getSheet_();
    const values = sheet.getDataRange().getValues();
    const existingEmails = values.slice(1).map(row => String(row[2] || "").toLowerCase());
    if (existingEmails.includes(email)) return json_({ ok: false, code: "DUPLICATE", message: "此 Email 已送出過。" });
    if (values.length - 1 >= CONFIG.CAPACITY) return json_({ ok: false, code: "FULL", message: "練習名額已滿。" });
    sheet.appendRow([new Date(), name, email, interest, "同意"]);
    return json_({ ok: true, message: "已收到練習資料。" });
  } catch (err) {
    return json_({ ok: false, code: "ERROR", message: "後端處理失敗，請稍後再試。" });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function getSheet_() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  if (!spreadsheet) throw new Error("This script must stay attached to its registration spreadsheet.");
  let sheet = spreadsheet.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) sheet = spreadsheet.insertSheet(CONFIG.SHEET_NAME);
  if (sheet.getLastRow() === 0) sheet.appendRow(["Timestamp", "Name", "Email", "Interest", "Consent"]);
  return sheet;
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
