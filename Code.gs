/**
 * GS25 POS label registration -> Google Sheets.
 *
 * 1) Open the private spreadsheet in Google Sheets.
 * 2) Extensions -> Apps Script. Replace Code.gs with this text.
 * 3) Deploy -> Manage deployments -> Edit -> New version -> Deploy.
 *    Execute as: Me; Who has access: Anyone.
 * 4) GS25 website already has the deployed /exec URL hardcoded.
 *    No browser-by-browser configuration is required.
 *
 * SECURITY: PUBLIC, UNAUTHENTICATED endpoint, protected only by input validation
 * and a daily write cap. Anyone with the URL can submit valid-looking rows.
 * If you need staff identity/authentication, use an authenticated backend instead.
 *
 * NOTE: Records PRINT REQUESTS, not verified physical prints.
 */
const SPREADSHEET_ID = "1ZwmrkBvfmIk4efaGezajByb5ftcIBy1OkZ5lDkUjvlc";
const MAX_LOGS_PER_DAY = 5000; // shared cap for this spreadsheet, limits accidental/public spam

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
    const payload = (e && e.parameter && e.parameter.payload) || "";
    if (!payload || payload.length > 1500) return jsonResponse({ok:false,error:"Өгөгдөл буруу эсвэл хэт урт"});
    const data = JSON.parse(payload);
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
    if (!/^GS25-[a-z0-9]+-[a-z0-9]+$/i.test(id) || 
        !/^\d{4}-\d{2}-\d{2}$/.test(date) ||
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
      const cache = CacheService.getScriptCache();
      if (cache.get("printed_" + id)) return jsonResponse({ok:true,tab:tab,duplicate:true});
      // Daily cap is shared across all browsers. This is abuse reduction, not authentication.
      const today = Utilities.formatDate(new Date(),"Asia/Ulaanbaatar","yyyy-MM-dd");
      const countKey = "count_" + today;
      const properties = PropertiesService.getScriptProperties();
      const count = Number(properties.getProperty(countKey) || 0);
      if (count >= MAX_LOGS_PER_DAY) {
        return jsonResponse({ok:false,error:"Өдрийн бүртгэлийн хязгаарт хүрсэн"});
      }
      sheet.appendRow([
        safeCell(id), name, date, time,
        tab === "Жигнэх бүтээгдэхүүн" ? ready : "",
        discard, safeCell(employee), "Хэвлэх хүсэлт",
        Utilities.formatDate(new Date(),"Asia/Ulaanbaatar","yyyy-MM-dd HH:mm:ss")
      ]);
      properties.setProperty(countKey,String(count + 1));
      cache.put("printed_" + id,"1",21600);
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
