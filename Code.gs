/**
 * GS25 POS label registration -> Google Sheets.
 *
 * 1) Open the private spreadsheet in Google Sheets.
 * 2) Extensions -> Apps Script. Replace Code.gs with this text.
 * 3) Set a NEW private APP_KEY below (do not use a password for another service).
 * 4) Deploy -> New deployment -> Web app.
 *    Execute as: Me; Who has access: Anyone.
 * 5) Paste the /exec URL and the same APP_KEY into your GS25 webpage settings.
 *
 * NOTE: Records PRINT REQUESTS, not verified physical prints.
 */
const SPREADSHEET_ID = "1ZwmrkBvfmIk4efaGezajByb5ftcIBy1OkZ5lDkUjvlc";
const APP_KEY = "CHANGE_TO_YOUR_OWN_LONG_PRIVATE_CODE";

const STEAMED_PRODUCTS = new Set([
  "Мантуун бууз / үхэр /",
  "Пеппероны бууз",
  "Мантуун бууз / булгуги /",
  "Мантуун бууз / кимчи /",
  "Дакгалби бууз",
  "Халуун ногоотой зайдастай ороомог",
  "Чийз ороомог",
  "Жигнэсэн ороомог"
]);
const SAMPLE_PRODUCTS = new Set(["Хотдог /Үхэр/","Хотдог тахиа"]);
const SAUCE_PRODUCTS = new Set(["Хотдог гич","Хотдог кепчуп","Хотдогны соус"]);

function doGet() {
  return ContentService.createTextOutput("GS25 POS logging endpoint");
}
function doPost(e) {
  try {
    const data = JSON.parse((e && e.parameter && e.parameter.payload) || "{}");
    if (APP_KEY === "CHANGE_TO_YOUR_OWN_LONG_PRIVATE_CODE" || !data.key || data.key !== APP_KEY) {
      return jsonResponse({ok:false,error:"Түлхүүр буруу эсвэл тохируулаагүй"});
    }
    const name = String(data.product || "");
    const tab = STEAMED_PRODUCTS.has(name) ? "Жигнэх бүтээгдэхүүн" :
                SAMPLE_PRODUCTS.has(name) ? "Хотдог дээж" :
                SAUCE_PRODUCTS.has(name) ? "Соус" : null;
    if (!tab) return jsonResponse({ok:false,error:"Барааны нэр танигдсангүй"});
    const date = String(data.date || "");
    const time = String(data.time || "");
    const ready = String(data.ready || "");
    const discard = String(data.discard || "");
    const id = String(data.eventId || "").slice(0,100);
    const employee = String(data.employee || "").trim().slice(0,80);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date) ||
        !/^\d{2}:\d{2}:\d{2}$/.test(time) ||
        !/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(discard) ||
        (tab === "Жигнэх бүтээгдэхүүн" && !/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$/.test(ready)) ||
        !id) {
      return jsonResponse({ok:false,error:"Өгөгдлийн формат буруу"});
    }
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(tab);
    if (!sheet) return jsonResponse({ok:false,error:"Sheet олдсонгүй: " + tab});
    const lock = LockService.getScriptLock();
    lock.waitLock(15000);
    try {
      sheet.appendRow([
        safeCell(id), name, date, time,
        tab === "Жигнэх бүтээгдэхүүн" ? ready : "",
        discard, safeCell(employee), "Хэвлэх хүсэлт",
        Utilities.formatDate(new Date(),"Asia/Ulaanbaatar","yyyy-MM-dd HH:mm:ss")
      ]);
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
    return jsonResponse({ok:true,tab:tab});
  } catch (err) {
    console.error(err);
    return jsonResponse({ok:false,error:String(err)});
  }
}
function safeCell(x) {
  const s = String(x || "");
  // Prevent formula injection through operator-entered fields.
  return /^[=+\-@\t\r]/.test(s) ? "'" + s : s;
}
function jsonResponse(x) {
  return ContentService.createTextOutput(JSON.stringify(x))
    .setMimeType(ContentService.MimeType.JSON);
}
