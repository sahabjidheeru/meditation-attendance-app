// ============================================================================
// MEDITATION ATTENDANCE PWA — UNIFIED PRODUCTION BACKEND (v5.1 - 4M Engine)
// Covers: 7 Rajasthan Districts (72 Tehsils), Govt & Private Schools/Colleges,
// Priority 1/2/3 Rolling 30d/120d Engine, Shadow Moderation, SafeSearch Hook,
// Dual-Server Auto-Failover, Google Sign-In Admin Verify, & 1-Click Seeder
// ============================================================================

const CONFIG = {
  BACKUP_EMAILS: ["primary.backup@example.com", "secondary.backup@example.com"],
  ADMIN_EMAILS: ["ss05012026@gmail.com"], // Google Sign-In Admin Allowlist
  ADMIN_PIN_FALLBACK: "9988", // Fallback only until Google Sign-In Client ID is configured
  BACKUP_SPREADSHEET_ID: "",  // Paste Backup Sheet ID for Auto-Mirroring
  PHOTO_FOLDER_NAME: "Meditation_Attendance_Photos",
  QUARANTINE_FOLDER_NAME: "Meditation_Quarantine_Photos",
  BACKUP_FOLDER_NAME: "Meditation_CSV_Backups",
  HISTORY_MONTHS: 4,
  HISTORY_DAYS: 120,
  LAST_MONTH_DAYS: 30,
  RETENTION_DAYS: 210,
  MAX_PDF_BYTES: 5 * 1024 * 1024,    // 5 MB strict PDF limit
  MAX_PHOTO_BYTES: 10 * 1024 * 1024, // 10 MB per image safety cap
  TZ: "Asia/Kolkata",
  CACHE_CHUNK_SIZE: 85000, // Safe under Apps Script 100 KB per-key CacheService limit
  VISION_API_KEY_PROP: "CLOUD_VISION_API_KEY" // Optional: set in Script Properties
};

const FORM_HEADERS = [
  "Entry_ID","Timestamp","Session_Type","Date","Session_Time","Center","District","Tehsil","Village",
  "Meditation_Place","Preceptor","Coordinator_Name","Coordinator_Mobile","Volunteers",
  "Total_Abhyasi","I_Day","II_Day","III_Day","Present_List","New_Abhyasi_List","File_IDs",
  "Moderation_Flag","Device_ID","Device_Info"
];

const SS = () => SpreadsheetApp.getActiveSpreadsheet();

// ============================================================================
// 1. GOOGLE SHEET CUSTOM MENU
// ============================================================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("🧘 Meditation Tools")
    .addItem("🚀 1-Click Setup & Seed All 7 Districts + Test Data", "setupAndSeed7DistrictsTestData")
    .addItem("🔄 Recalculate 4-Month Priorities Now", "recalculateAllPlacePriorities")
    .addSeparator()
    .addItem("📊 Update Monthly Summary", "generateMonthlySummary")
    .addItem("📧 Send Email CSV Backup Now (2 Emails)", "runDailyEmailAndDriveBackup")
    .addItem("⏰ Setup Daily 3–4 AM Backup & Priority Trigger", "setupNightlyTriggers")
    .addSeparator()
    .addItem("🔁 Mirror Master Data to Backup Sheet", "mirrorMasterToBackupSheet")
    .addItem("🔀 Merge Backup Sheet Entries", "mergeBackupEntries")
    .addItem("📦 Archive Entries Older Than 4 Months", "archiveOlderThan4Months")
    .addItem("🧹 Clear Server Cache", "clearServerCache")
    .addToUi();
}

function clearServerCache() {
  const cache = CacheService.getScriptCache();
  cache.removeAll(["META_V5_0", "META_V5_1", "META_V5_2", "META_V5_COUNT", "MOD_LIST_V5"]);
  try { SpreadsheetApp.getUi().alert("Server cache clear ho gaya hai."); } catch (e) {}
}

// ============================================================================
// 2. SAFE HELPERS (OWASP FORMULA SANITIZATION, OVERFLOW-SAFE DATES, CHUNK CACHE)
// ============================================================================
function safeCell_(val) {
  let s = (val === null || val === undefined) ? "" : String(val);
  s = s.replace(/<[^>]*>?/gm, "").replace(/[\r\n]+/g, " ").trim();
  if (/^[=+\-@\t]/.test(s)) s = "'" + s;
  return s;
}

function subtractMonthsSafe_(dateObj, months) {
  const y = dateObj.getFullYear();
  const m = dateObj.getMonth() - months;
  const d = dateObj.getDate();
  const first = new Date(y, m, 1);
  const lastDay = new Date(first.getFullYear(), first.getMonth() + 1, 0).getDate();
  return new Date(first.getFullYear(), first.getMonth(), Math.min(d, lastDay));
}

function toIsoDate_(val) {
  if (!val) return "";
  if (val instanceof Date) {
    return Utilities.formatDate(val, CONFIG.TZ, "yyyy-MM-dd");
  }
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  if (/^\d{2}-\d{2}-\d{4}$/.test(s)) {
    const p = s.split("-");
    return `${p[2]}-${p[1]}-${p[0]}`;
  }
  return "";
}

function isoToIndian_(iso) {
  if (!iso || !/^\d{4}-\d{2}-\d{2}$/.test(iso)) return iso || "";
  const p = iso.split("-");
  return `${p[2]}-${p[1]}-${p[0]}`;
}

function daysBetweenIso_(olderIso, newerIso) {
  if (!olderIso || !newerIso) return 9999;
  const d1 = new Date(olderIso + "T00:00:00");
  const d2 = new Date(newerIso + "T00:00:00");
  return Math.floor((d2.getTime() - d1.getTime()) / (24 * 60 * 60 * 1000));
}

function putChunkedCache_(prefix, jsonStr, ttlSec) {
  try {
    const cache = CacheService.getScriptCache();
    const size = CONFIG.CACHE_CHUNK_SIZE;
    const chunks = Math.ceil(jsonStr.length / size);
    if (chunks > 20) return;
    const map = {};
    map[prefix + "_COUNT"] = String(chunks);
    for (let i = 0; i < chunks; i++) {
      map[prefix + "_" + i] = jsonStr.substring(i * size, (i + 1) * size);
    }
    cache.putAll(map, ttlSec || 600);
  } catch (e) {}
}

function getChunkedCache_(prefix) {
  try {
    const cache = CacheService.getScriptCache();
    const countStr = cache.get(prefix + "_COUNT");
    if (!countStr) return null;
    const count = Number(countStr);
    if (!count || count < 1) return null;
    const keys = [];
    for (let i = 0; i < count; i++) keys.push(prefix + "_" + i);
    const parts = cache.getAll(keys);
    let out = "";
    for (let i = 0; i < count; i++) {
      if (parts[prefix + "_" + i] === undefined) return null;
      out += parts[prefix + "_" + i];
    }
    return out;
  } catch (e) {
    return null;
  }
}

// ============================================================================
// 3. SHADOW MODERATION ENGINE (UNICODE NFKC + LEETSPEAK + ALLOWLIST)
// ============================================================================
function getModerationLists_() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("MOD_LIST_V5");
  if (cached) {
    try { return JSON.parse(cached); } catch (e) {}
  }
  const ss = SS();
  const blocked = [];
  const allowed = [];
  const bSheet = ss.getSheetByName("Blocked_Words");
  if (bSheet && bSheet.getLastRow() >= 2) {
    const rows = bSheet.getRange(2, 1, bSheet.getLastRow() - 1, 2).getDisplayValues();
    rows.forEach(r => {
      const bw = String(r[0] || "").trim().toLowerCase();
      const aw = String(r[1] || "").trim().toLowerCase();
      if (bw) blocked.push(bw);
      if (aw) allowed.push(aw);
    });
  }
  const obj = { blocked, allowed };
  try { cache.put("MOD_LIST_V5", JSON.stringify(obj), 600); } catch (e) {}
  return obj;
}

function normalizeModerationText_(str) {
  let s = String(str || "").normalize("NFKC").toLowerCase();
  s = s.replace(/[\u200B-\u200F\u202A-\u202E\uFEFF\u00AD]/g, "");
  const map = { "@": "a", "0": "o", "1": "i", "3": "e", "4": "a", "5": "s", "$": "s", "7": "t", "!": "i" };
  s = s.replace(/[@01345$7!]/g, ch => map[ch] || ch);
  return s;
}

function isAbusiveText_(text, lists) {
  if (!text) return false;
  const mod = lists || getModerationLists_();
  if (!mod.blocked.length) return false;

  const norm = normalizeModerationText_(text);
  const words = norm.split(/[^a-z\u0900-\u097F]+/).filter(Boolean);
  const filteredWords = words.filter(w => !mod.allowed.includes(w));
  const cleanPhrase = filteredWords.join(" ");
  const collapsed = filteredWords.join("").replace(/(.)\1{2,}/g, "$1");

  for (let i = 0; i < mod.blocked.length; i++) {
    const bw = normalizeModerationText_(mod.blocked[i]);
    if (!bw) continue;
    const bwCollapsed = bw.replace(/[^a-z\u0900-\u097F]+/g, "").replace(/(.)\1{2,}/g, "$1");
    if (bw.length <= 4) {
      if (filteredWords.includes(bw)) return true;
    } else {
      if (cleanPhrase.indexOf(bw) !== -1 || (bwCollapsed.length >= 5 && collapsed.indexOf(bwCollapsed) !== -1)) {
        return true;
      }
    }
  }
  return false;
}

// ============================================================================
// 4. GOOGLE CLOUD VISION SAFESEARCH HOOK (OPTIONAL SERVER-SIDE NSFW GUARD)
// ============================================================================
function checkImageSafeSearch_(base64Data) {
  const apiKey = PropertiesService.getScriptProperties().getProperty(CONFIG.VISION_API_KEY_PROP);
  if (!apiKey) return { checked: false, safe: true };
  try {
    const url = "https://vision.googleapis.com/v1/images:annotate?key=" + encodeURIComponent(apiKey);
    const body = {
      requests: [{
        image: { content: base64Data },
        features: [{ type: "SAFE_SEARCH_DETECTION" }]
      }]
    };
    const resp = UrlFetchApp.fetch(url, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(body),
      muteHttpExceptions: true
    });
    const json = JSON.parse(resp.getContentText());
    const ann = json.responses && json.responses[0] && json.responses[0].safeSearchAnnotation;
    if (!ann) return { checked: true, safe: true };
    const badLevels = ["LIKELY", "VERY_LIKELY"];
    const flagged = badLevels.includes(ann.adult) || badLevels.includes(ann.racy);
    return { checked: true, safe: !flagged, detail: ann };
  } catch (e) {
    return { checked: false, safe: true, error: String(e) };
  }
}

// ============================================================================
// 5. ADMIN GOOGLE SIGN-IN ID TOKEN VERIFICATION
// ============================================================================
function verifyAdminAuth_(auth) {
  if (!auth) return { ok: false, email: "" };
  if (auth.idToken) {
    try {
      const resp = UrlFetchApp.fetch("https://oauth2.googleapis.com/tokeninfo?id_token=" + encodeURIComponent(auth.idToken), {
        muteHttpExceptions: true
      });
      if (resp.getResponseCode() === 200) {
        const info = JSON.parse(resp.getContentText());
        const email = String(info.email || "").toLowerCase();
        const verified = info.email_verified === true || info.email_verified === "true";
        if (verified && CONFIG.ADMIN_EMAILS.map(x => x.toLowerCase()).includes(email)) {
          return { ok: true, email };
        }
      }
    } catch (e) {}
  }
  if (auth.pin && String(auth.pin) === String(CONFIG.ADMIN_PIN_FALLBACK)) {
    return { ok: true, email: "pin-admin" };
  }
  return { ok: false, email: "" };
}

// ============================================================================
// 6. HTTP API ENDPOINTS (CORS-SAFE GET & text/plain POST)
// ============================================================================
function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    const action = p.action || "ping";

    if (action === "getMeta") {
      return jsonResponse_(getMetaPayload_());
    }
    if (action === "getDistrictBundle") {
      return jsonResponse_(getDistrictBundle_(p.district || "", p.center || ""));
    }
    if (action === "get4MonthHistory") {
      return jsonResponse_(get4MonthHistory_(p.center || "", p.preceptor || ""));
    }
    if (action === "getPhotoProxy") {
      return jsonResponse_(getPhotoProxy_(p.fileId || ""));
    }
    return jsonResponse_({ status: "OK", app: "Meditation Attendance API v5.1", historyMonths: CONFIG.HISTORY_MONTHS });
  } catch (err) {
    return jsonResponse_({ status: "ERROR", message: String(err) });
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = body.action || "";

    if (action === "submitAttendance") {
      return jsonResponse_(submitAttendance_(body.payload || {}));
    }
    if (action === "uploadFile") {
      return jsonResponse_(uploadFileToDrive_(body));
    }
    if (action === "updateContactStatus") {
      return jsonResponse_(updateContactStatus_(body.payload || {}));
    }
    if (action === "adminVerifyItem") {
      const auth = verifyAdminAuth_(body.auth);
      if (!auth.ok) return jsonResponse_({ status: "UNAUTHORIZED", message: "Admin Google Sign-In zaroori hai." });
      return jsonResponse_(adminApprovePlace_(body.payload, auth.email));
    }
    return jsonResponse_({ status: "ERROR", message: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse_({ status: "ERROR", message: String(err) });
  }
}

// ============================================================================
// 7. DATA FETCHERS (LIGHTWEIGHT META + DISTRICT-SCOPED LAZY BUNDLES)
// ============================================================================
function getMetaPayload_() {
  const cached = getChunkedCache_("META_V5");
  if (cached) return JSON.parse(cached);

  const ss = SS();
  const dtSheet = ss.getSheetByName("Districts_Tehsils");
  const cSheet = ss.getSheetByName("Centers");
  const pSheet = ss.getSheetByName("Preceptors");
  const sSheet = ss.getSheetByName("Shanti_Sandesh");
  const mod = getModerationLists_();

  const tehsilsByDistrict = {};
  if (dtSheet && dtSheet.getLastRow() >= 2) {
    dtSheet.getRange(2, 1, dtSheet.getLastRow() - 1, 3).getDisplayValues().forEach(r => {
      const d = r[0].trim();
      const t = r[2].trim();
      if (!d || !t) return;
      if (!tehsilsByDistrict[d]) tehsilsByDistrict[d] = [];
      if (!tehsilsByDistrict[d].includes(t)) tehsilsByDistrict[d].push(t);
    });
  }

  const centers = [];
  if (cSheet && cSheet.getLastRow() >= 2) {
    cSheet.getRange(2, 1, cSheet.getLastRow() - 1, 5).getDisplayValues().forEach(r => {
      const name = r[0].trim();
      if (!name) return;
      centers.push({
        name,
        code: r[1].trim(),
        district: r[2].trim(),
        tehsil: r[3].trim(),
        photo: r[4].trim()
      });
    });
  }

  const preceptors = [];
  if (pSheet && pSheet.getLastRow() >= 2) {
    pSheet.getRange(2, 1, pSheet.getLastRow() - 1, 7).getDisplayValues().forEach(r => {
      const name = r[0].trim();
      if (!name || isAbusiveText_(name, mod)) return;
      const mob = r[4].replace(/\D/g, "");
      preceptors.push({
        name,
        nameHi: r[1].trim(),
        id: r[2].trim(),
        centers: r[3].split(",").map(x => x.trim()).filter(Boolean),
        m3: mob ? mob.slice(-3) : "",
        photo: r[5].trim(),
        places: r[6].split(",").map(x => x.trim()).filter(Boolean)
      });
    });
  }

  const messages = [];
  if (sSheet && sSheet.getLastRow() >= 2) {
    const vals = sSheet.getRange(2, 1, sSheet.getLastRow() - 1, 4).getDisplayValues();
    vals.slice(-4).reverse().forEach(r => {
      if (r[1].trim()) messages.push({ date: r[0].trim(), text: r[1].trim(), author: r[2].trim(), photo: r[3].trim() });
    });
  }

  const payload = {
    status: "OK",
    serverTodayIso: Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy-MM-dd"),
    historyMonths: CONFIG.HISTORY_MONTHS,
    districts: Object.keys(tehsilsByDistrict),
    tehsilsByDistrict,
    centers,
    preceptors,
    shantiSandesh: messages,
    blockedWords: mod.blocked,
    allowedNames: mod.allowed
  };

  putChunkedCache_("META_V5", JSON.stringify(payload), 600);
  return payload;
}

// Compact array-of-arrays payload per District + Center (keeps 2G payload tiny!)
function getDistrictBundle_(district, center) {
  const ss = SS();
  const distLower = String(district || "").trim().toLowerCase();
  const cenLower = String(center || "").trim().toLowerCase();
  const mod = getModerationLists_();

  const places = [];
  const plSheet = ss.getSheetByName("Schools_Colleges_Places");
  if (plSheet && plSheet.getLastRow() >= 2) {
    const rows = plSheet.getRange(2, 1, plSheet.getLastRow() - 1, 14).getDisplayValues();
    rows.forEach(r => {
      const d = r[0].trim();
      const name = r[3].trim();
      if (!name) return;
      if (distLower && d.toLowerCase() !== distLower) return;
      if (isAbusiveText_(name, mod)) return;
      places.push([
        d, r[1].trim(), r[2].trim(), name, r[4].trim(), r[5].trim(), r[6].trim(),
        Number(r[7] || 0), Number(r[8] || 0), r[9].trim(), Number(r[10] || 0),
        Number(r[11] || 3), r[12].trim(), r[13].trim()
      ]);
    });
  }

  const abhyasis = [];
  const dSheet = ss.getSheetByName("Data");
  if (dSheet && dSheet.getLastRow() >= 2) {
    const rows = dSheet.getRange(2, 1, dSheet.getLastRow() - 1, 7).getDisplayValues();
    rows.forEach(r => {
      const id = r[0].trim();
      const name = r[1].trim();
      const cen = r[3].trim();
      if (!name) return;
      if (cenLower && cen.toLowerCase() !== cenLower) return;
      if (isAbusiveText_(name, mod)) return;
      const mob = r[5].replace(/\D/g, "");
      abhyasis.push([id, name, r[2].trim(), cen, r[4].trim(), mob ? mob.slice(-3) : "", mob ? 1 : 0]);
    });
  }

  const history = get4MonthHistory_(center, "").sessions;

  return {
    status: "OK",
    district,
    center,
    placesCols: ["d","t","v","p","it","cat","st","c4m","c1m","ld","lp","pr","hi","ph"],
    places,
    abhyasisCols: ["id","n","nh","c","ph","m3","hm"],
    abhyasis,
    history
  };
}

function get4MonthHistory_(center, preceptor) {
  const ss = SS();
  const rSheet = ss.getSheetByName("Form Responses");
  const mod = getModerationLists_();
  const sessions = [];
  if (!rSheet || rSheet.getLastRow() < 2) return { status: "OK", sessions };

  const todayIso = Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy-MM-dd");
  const cenLower = String(center || "").trim().toLowerCase();
  const precLower = String(preceptor || "").trim().toLowerCase();

  const lastRow = rSheet.getLastRow();
  const startRow = Math.max(2, lastRow - 4000);
  const rows = rSheet.getRange(startRow, 1, lastRow - startRow + 1, 22).getDisplayValues();

  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const dateIso = toIsoDate_(r[3]);
    if (!dateIso || daysBetweenIso_(dateIso, todayIso) > CONFIG.HISTORY_DAYS) continue;
    if (r[21] === "FLAGGED") continue;

    const cVal = r[5].trim();
    const pVal = r[10].trim();
    if (cenLower && cVal.toLowerCase() !== cenLower) continue;
    if (precLower && pVal.toLowerCase() !== precLower) continue;

    const place = r[9].trim();
    const coord = isAbusiveText_(r[11], mod) ? "" : r[11].trim();
    const vol = isAbusiveText_(r[13], mod) ? "" : r[13].trim();

    sessions.push({
      entryId: r[0],
      sessionType: r[2],
      dateIso,
      dateIndian: isoToIndian_(dateIso),
      sessionTime: r[4],
      center: cVal,
      district: r[6],
      tehsil: r[7],
      village: r[8],
      place,
      preceptor: pVal,
      coordinator: coord,
      volunteer: vol,
      total: Number(r[14] || 0),
      day1: r[15], day2: r[16], day3: r[17],
      presentIds: r[18] ? r[18].split(",").map(x => x.trim().split(" - ")[0]).filter(Boolean) : []
    });
  }
  return { status: "OK", sessions };
}

function getPhotoProxy_(fileId) {
  if (!fileId || !/^[a-zA-Z0-9_-]{10,60}$/.test(fileId)) {
    return { status: "ERROR", message: "Invalid fileId" };
  }
  try {
    const file = DriveApp.getFileById(fileId);
    const blob = file.getBlob();
    if (blob.getBytes().length > 2 * 1024 * 1024) {
      return { status: "ERROR", message: "File too large for inline proxy" };
    }
    return {
      status: "OK",
      mimeType: blob.getContentType(),
      dataUrl: "data:" + blob.getContentType() + ";base64," + Utilities.base64Encode(blob.getBytes())
    };
  } catch (e) {
    return { status: "ERROR", message: String(e) };
  }
}

// ============================================================================
// 8. FAST-LOCK ATTENDANCE SUBMISSION (<0.5s Lock Hold + Live Priority Update)
// ============================================================================
function submitAttendance_(p) {
  const entryId = safeCell_(p.entryId || ("ENT_" + Date.now()));
  const cache = CacheService.getScriptCache();
  if (cache.get("DEDUPE_" + entryId)) {
    return { status: "DUPLICATE", entryId };
  }

  const now = new Date();
  const todayIso = Utilities.formatDate(now, CONFIG.TZ, "yyyy-MM-dd");
  const minDateObj = subtractMonthsSafe_(now, CONFIG.HISTORY_MONTHS);
  const minIso = Utilities.formatDate(minDateObj, CONFIG.TZ, "yyyy-MM-dd");
  const timestampStr = Utilities.formatDate(now, CONFIG.TZ, "dd-MM-yyyy hh:mm:ss a");

  const errors = [];
  if (!p.dateIso || p.dateIso > todayIso) errors.push("Future date allowed nahi hai");
  else if (p.dateIso < minIso) errors.push("Sirf pichhle 4 mahine (120 din) ki date manya hai");
  if (!p.center) errors.push("Center khali hai");
  if (!p.meditationPlace || !String(p.meditationPlace).trim()) errors.push("Meditation Place bharna zaroori hai");

  const totalNum = Number(p.totalAbhyasi || 0);
  if (isNaN(totalNum) || totalNum < 0 || totalNum > 4999) errors.push("Total count 0–4999 ke beech hona chahiye");

  const rawNewNames = Array.isArray(p.newAbhyasis) ? p.newAbhyasis : [];
  if (rawNewNames.length > 200) errors.push("Max 200 naye naam allowed hain");
  const validNewNames = [];
  const overflowNewNames = [];
  const noIdCounts = {};
  const invalidNameRe = /[0-9\u{1F300}-\u{1FAFF}\u{2600}-\u{27BF}]/u;

  rawNewNames.forEach(item => {
    const clean = safeCell_(item);
    const nameOnly = clean.split(" (")[0].split(" - ").pop().trim();
    if (nameOnly.length < 3 || invalidNameRe.test(nameOnly)) {
      overflowNewNames.push(clean + " [Invalid]");
      return;
    }
    const hasId = clean.indexOf(" - ") !== -1;
    if (!hasId) {
      const k = nameOnly.toLowerCase();
      noIdCounts[k] = (noIdCounts[k] || 0) + 1;
      if (noIdCounts[k] > 7) {
        overflowNewNames.push(clean + " [8th+ No-ID Duplicate]");
        return;
      }
    }
    validNewNames.push(clean);
  });

  const mod = getModerationLists_();
  const flaggedFields = [];
  [["Place", p.meditationPlace], ["Preceptor", p.preceptor], ["Coordinator", p.coordinatorName], ["Volunteer", (p.volunteers || []).join(" ")], ["NewNames", validNewNames.join(" ")]]
    .forEach(pair => { if (isAbusiveText_(pair[1], mod)) flaggedFields.push(pair[0]); });
  const modFlag = flaggedFields.length ? "FLAGGED" : "CLEAN";

  const ss = SS();
  const devId = safeCell_(p.deviceId || "");
  const bDevSheet = ss.getSheetByName("Blocked_Devices");
  if (devId && bDevSheet && bDevSheet.getLastRow() >= 2) {
    const blockedDevs = bDevSheet.getRange(2, 1, bDevSheet.getLastRow() - 1, 1).getDisplayValues().map(r => r[0].trim());
    if (blockedDevs.includes(devId)) {
      errors.push("Device blocked by Admin: " + devId);
    }
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    return { status: "BUSY", message: "Server busy hai, auto-retry chalu hai." };
  }

  try {
    const respSheet = ss.getSheetByName("Form Responses") || ss.insertSheet("Form Responses");
    const errSheet = ss.getSheetByName("Incorrect_Data") || ss.insertSheet("Incorrect_Data");

    if (respSheet.getLastRow() === 0) {
      respSheet.getRange(1, 1, 1, FORM_HEADERS.length).setValues([FORM_HEADERS]);
      respSheet.getRange(1, 1, 1, FORM_HEADERS.length).setFontWeight("bold").setBackground("#F4ECD8");
    }
    if (errSheet.getLastRow() === 0) {
      errSheet.appendRow(["Entry_ID","Timestamp","Reason","Center","Device_ID","Raw_Data"]);
    }

    if (errors.length > 0) {
      errSheet.appendRow([entryId, timestampStr, errors.join(" | "), safeCell_(p.center), devId, JSON.stringify(p).substring(0, 45000)]);
      SpreadsheetApp.flush();
      return { status: "INVALID", message: errors.join(", ") };
    }

    const lastRow = respSheet.getLastRow();
    if (lastRow >= 2) {
      const checkStart = Math.max(2, lastRow - 250);
      const recentIds = respSheet.getRange(checkStart, 1, lastRow - checkStart + 1, 1).getDisplayValues();
      for (let i = recentIds.length - 1; i >= 0; i--) {
        if (recentIds[i][0] === entryId) {
          cache.put("DEDUPE_" + entryId, "1", 21600);
          return { status: "DUPLICATE", entryId };
        }
      }
    }

    if (overflowNewNames.length > 0) {
      errSheet.appendRow([entryId + "_OVR", timestampStr, "8th+ No-ID or Invalid New Names", safeCell_(p.center), devId, overflowNewNames.join(", ")]);
    }

    const isTwoDay = p.sessionType === "Two Days Meditation";
    const isThreeDay = p.sessionType === "Three Days Meditation";
    const d1 = (isTwoDay || isThreeDay) ? Number(p.day1 || 0) : "";
    const d2 = (isTwoDay || isThreeDay) ? Number(p.day2 || 0) : "";
    const d3 = isThreeDay ? Number(p.day3 || 0) : "";

    // Clean 1-row-per-session schema (24 cols — NO Pin Code, NO duplicate TOTAL row)
    const rowData = [
      entryId,
      timestampStr,
      safeCell_(p.sessionType || "Follow Up Session"),
      isoToIndian_(p.dateIso),
      safeCell_(p.sessionTime || "Morning"),
      safeCell_(p.center),
      safeCell_(p.district || ""),
      safeCell_(p.tehsil || ""),
      safeCell_(p.village || ""),
      safeCell_(p.meditationPlace),
      safeCell_(p.preceptor || "-"),
      safeCell_(p.coordinatorName || ""),
      safeCell_(p.coordinatorMobile || ""),
      safeCell_((p.volunteers || []).join(", ")),
      totalNum,
      d1, d2, d3,
      safeCell_((p.presentList || []).join(", ")).substring(0, 48000),
      safeCell_(validNewNames.join(", ")).substring(0, 48000),
      safeCell_((p.fileIds || []).join(" | ")),
      modFlag,
      devId,
      safeCell_(p.deviceInfo || "")
    ];

    respSheet.getRange(lastRow + 1, 1, 1, rowData.length).setValues([rowData]);
    SpreadsheetApp.flush();
    cache.put("DEDUPE_" + entryId, "1", 21600);

    if (modFlag === "CLEAN") {
      updateSinglePlacePriorityFast_(ss, p.district, p.tehsil, p.meditationPlace, p.dateIso, totalNum);
    }

    return { status: "SUCCESS", entryId, timestamp: timestampStr, modFlag };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function updateSinglePlacePriorityFast_(ss, district, tehsil, placeName, dateIso, totalPresent) {
  const plSheet = ss.getSheetByName("Schools_Colleges_Places");
  if (!plSheet || plSheet.getLastRow() < 2) return;
  const rows = plSheet.getRange(2, 1, plSheet.getLastRow() - 1, 12).getValues();
  const targetP = String(placeName || "").trim().toLowerCase();
  const targetT = String(tehsil || "").trim().toLowerCase();
  const todayIso = Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy-MM-dd");
  const isLastMonth = daysBetweenIso_(dateIso, todayIso) <= CONFIG.LAST_MONTH_DAYS;

  for (let i = 0; i < rows.length; i++) {
    const rPlace = String(rows[i][3] || "").trim().toLowerCase();
    const rTehsil = String(rows[i][1] || "").trim().toLowerCase();
    if (rPlace === targetP && (!targetT || rTehsil === targetT)) {
      const c4m = Number(rows[i][7] || 0) + 1;
      const c1m = Number(rows[i][8] || 0) + (isLastMonth ? 1 : 0);
      const prio = (c4m >= 1 && c1m >= 1) ? 1 : (c4m >= 1 ? 2 : 3);
      plSheet.getRange(i + 2, 8, 1, 5).setValues([[c4m, c1m, isoToIndian_(dateIso), totalPresent, prio]]);
      return;
    }
  }
}

// ============================================================================
// 9. FILE UPLOAD (5 MB PDF GUARD + SAFESEARCH NSFW QUARANTINE)
// ============================================================================
function uploadFileToDrive_(body) {
  try {
    const decoded = Utilities.base64Decode(body.base64 || "");
    const mime = body.mimeType || "image/jpeg";
    const isPdf = mime === "application/pdf";

    if (isPdf && decoded.length > CONFIG.MAX_PDF_BYTES) {
      return { status: "ERROR", message: "PDF file 5 MB se badi nahi ho sakti." };
    }
    if (!isPdf && decoded.length > CONFIG.MAX_PHOTO_BYTES) {
      return { status: "ERROR", message: "Photo 10 MB se badi hai." };
    }

    let quarantined = false;
    if (!isPdf) {
      const ssCheck = checkImageSafeSearch_(body.base64);
      if (ssCheck.checked && !ssCheck.safe) quarantined = true;
    }

    const rootName = quarantined ? CONFIG.QUARANTINE_FOLDER_NAME : CONFIG.PHOTO_FOLDER_NAME;
    const roots = DriveApp.getFoldersByName(rootName);
    const rootFolder = roots.hasNext() ? roots.next() : DriveApp.createFolder(rootName);

    const centerName = safeCell_((body.meta && body.meta.center) ? body.meta.center : "General");
    const subs = rootFolder.getFoldersByName(centerName);
    const targetFolder = subs.hasNext() ? subs.next() : rootFolder.createFolder(centerName);

    const ext = isPdf ? ".pdf" : (mime.indexOf("webp") !== -1 ? ".webp" : ".jpg");
    const clean = t => String(t || "").replace(/[\/\\:*?"<>|]+/g, "").replace(/\s+/g, "-").substring(0, 30);
    const m = body.meta || {};
    const finalName = [clean(m.dateIndian), clean(m.center), clean(m.place), m.index || 1].filter(Boolean).join("_") + ext;

    const file = targetFolder.createFile(Utilities.newBlob(decoded, mime, finalName));
    if (quarantined) {
      const errSheet = SS().getSheetByName("Incorrect_Data");
      if (errSheet) errSheet.appendRow(["PHOTO_" + Date.now(), new Date(), "Flagged NSFW Photo Quarantined", centerName, "", file.getId()]);
      return { status: "QUARANTINED", fileId: "" };
    }
    return { status: "OK", fileId: file.getId() };
  } catch (err) {
    return { status: "ERROR", message: String(err) };
  }
}

function updateContactStatus_(p) {
  const ss = SS();
  const sheet = ss.getSheetByName("Contact_Status") || ss.insertSheet("Contact_Status");
  if (sheet.getLastRow() === 0) sheet.appendRow(["Abhyasi_ID", "WhatsApp_Status", "Updated_By", "Updated_At"]);
  sheet.appendRow([safeCell_(p.abhyasiId), safeCell_(p.status), safeCell_(p.updatedBy), Utilities.formatDate(new Date(), CONFIG.TZ, "dd-MM-yyyy hh:mm a")]);
  return { status: "OK" };
}

function adminApprovePlace_(p, adminEmail) {
  const plSheet = SS().getSheetByName("Schools_Colleges_Places");
  plSheet.appendRow([
    safeCell_(p.district), safeCell_(p.tehsil), safeCell_(p.village), safeCell_(p.place),
    safeCell_(p.institutionType || "Place"), safeCell_(p.category || "Community"),
    safeCell_(p.sessionTypes || "Follow Up Session"), 0, 0, "", 0, 3, safeCell_(p.nameHi || ""), safeCell_(p.photoUrl || "")
  ]);
  clearServerCache();
  return { status: "OK", approvedBy: adminEmail };
}

// ============================================================================
// 10. NIGHTLY 4-MONTH PRIORITY RECALCULATION, BACKUPS, FAILOVER & ARCHIVE
// ============================================================================
function recalculateAllPlacePriorities() {
  const ss = SS();
  const plSheet = ss.getSheetByName("Schools_Colleges_Places");
  const rSheet = ss.getSheetByName("Form Responses");
  if (!plSheet || plSheet.getLastRow() < 2) return;

  const todayIso = Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy-MM-dd");
  const stats = {};

  if (rSheet && rSheet.getLastRow() >= 2) {
    const rRows = rSheet.getRange(2, 1, rSheet.getLastRow() - 1, 22).getDisplayValues();
    rRows.forEach(r => {
      if (r[21] === "FLAGGED") return;
      const dIso = toIsoDate_(r[3]);
      const diff = daysBetweenIso_(dIso, todayIso);
      if (diff < 0 || diff > CONFIG.HISTORY_DAYS) return;

      const key = `${r[7].trim().toLowerCase()}|${r[9].trim().toLowerCase()}`;
      if (!stats[key]) stats[key] = { c4m: 0, c1m: 0, lastIso: "", lastPres: 0 };
      stats[key].c4m++;
      if (diff <= CONFIG.LAST_MONTH_DAYS) stats[key].c1m++;
      if (!stats[key].lastIso || dIso >= stats[key].lastIso) {
        stats[key].lastIso = dIso;
        stats[key].lastPres = Number(r[14] || 0);
      }
    });
  }

  const numRows = plSheet.getLastRow() - 1;
  const placeRows = plSheet.getRange(2, 1, numRows, 4).getDisplayValues();
  const updates = [];

  placeRows.forEach(r => {
    const key = `${r[1].trim().toLowerCase()}|${r[3].trim().toLowerCase()}`;
    const st = stats[key];
    if (st && st.c4m > 0) {
      const prio = st.c1m >= 1 ? 1 : 2;
      updates.push([st.c4m, st.c1m, isoToIndian_(st.lastIso), st.lastPres, prio]);
    } else {
      updates.push([0, 0, "", 0, 3]);
    }
  });

  plSheet.getRange(2, 8, updates.length, 5).setValues(updates);
  SpreadsheetApp.flush();
  clearServerCache();
}

function runDailyEmailAndDriveBackup() {
  const ss = SS();
  const sheet = ss.getSheetByName("Form Responses");
  if (!sheet || sheet.getLastRow() < 1) return;

  const vals = sheet.getDataRange().getDisplayValues();
  const hdr = vals[0];
  const dropIdx = hdr.indexOf("File_IDs");
  const csvLines = vals.map(row =>
    row.filter((_, idx) => idx !== dropIdx)
       .map(cell => `"${String(cell).replace(/"/g, '""')}"`).join(",")
  );
  const csvContent = "\uFEFF" + csvLines.join("\r\n");
  const stamp = Utilities.formatDate(new Date(), CONFIG.TZ, "dd-MM-yyyy");
  const csvBlob = Utilities.newBlob(csvContent, "text/csv;charset=utf-8", `Form_Responses_${stamp}.csv`);
  const zipBlob = Utilities.zip([csvBlob], `Form_Responses_${stamp}.zip`);

  const folders = DriveApp.getFoldersByName(CONFIG.BACKUP_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(CONFIG.BACKUP_FOLDER_NAME);
  folder.createFile(zipBlob);

  const cutoff = Date.now() - (CONFIG.RETENTION_DAYS * 86400000);
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getDateCreated().getTime() < cutoff) f.setTrashed(true);
  }

  const attachment = csvBlob.getBytes().length > 5 * 1024 * 1024 ? zipBlob : csvBlob;
  CONFIG.BACKUP_EMAILS.forEach(email => {
    if (email && email.indexOf("@") !== -1 && email.indexOf("example.com") === -1) {
      MailApp.sendEmail({
        to: email,
        subject: `Meditation Attendance Daily Backup — ${stamp}`,
        body: `Namaste,\n\nAaj (${stamp}) ka Meditation Attendance backup attach hai.\nTotal Rows: ${vals.length - 1}\nWindow: 4 Months Active`,
        attachments: [attachment]
      });
    }
  });
}

function setupNightlyTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === "runDailyEmailAndDriveBackup" || fn === "recalculateAllPlacePriorities") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("recalculateAllPlacePriorities").timeBased().everyDays(1).atHour(2).inTimezone(CONFIG.TZ).create();
  ScriptApp.newTrigger("runDailyEmailAndDriveBackup").timeBased().everyDays(1).atHour(3).inTimezone(CONFIG.TZ).create();
  try { SpreadsheetApp.getUi().alert("Nightly 2 AM Priority + 3 AM Backup Triggers set ho gaye!"); } catch (e) {}
}

function mirrorMasterToBackupSheet() {
  if (!CONFIG.BACKUP_SPREADSHEET_ID) {
    try { SpreadsheetApp.getUi().alert("Pehle CONFIG.BACKUP_SPREADSHEET_ID set karein."); } catch (e) {}
    return;
  }
  const src = SS();
  const dst = SpreadsheetApp.openById(CONFIG.BACKUP_SPREADSHEET_ID);
  ["Districts_Tehsils", "Schools_Colleges_Places", "Centers", "Preceptors", "Data", "Shanti_Sandesh", "Blocked_Words"].forEach(name => {
    const s = src.getSheetByName(name);
    if (!s) return;
    let d = dst.getSheetByName(name) || dst.insertSheet(name);
    d.clear();
    const v = s.getDataRange().getValues();
    if (v.length) d.getRange(1, 1, v.length, v[0].length).setValues(v);
  });
}

function mergeBackupEntries() {
  if (!CONFIG.BACKUP_SPREADSHEET_ID) return;
  const mainResp = SS().getSheetByName("Form Responses");
  const bkResp = SpreadsheetApp.openById(CONFIG.BACKUP_SPREADSHEET_ID).getSheetByName("Form Responses");
  if (!mainResp || !bkResp || bkResp.getLastRow() < 2) return;

  const existing = new Set(mainResp.getRange(2, 1, Math.max(1, mainResp.getLastRow() - 1), 1).getDisplayValues().map(r => r[0]));
  const bkRows = bkResp.getRange(2, 1, bkResp.getLastRow() - 1, bkResp.getLastColumn()).getValues();
  const toAdd = bkRows.filter(r => r[0] && !existing.has(String(r[0])));
  if (toAdd.length) mainResp.getRange(mainResp.getLastRow() + 1, 1, toAdd.length, toAdd[0].length).setValues(toAdd);
  try { SpreadsheetApp.getUi().alert(`Merged ${toAdd.length} unique entries from Backup Sheet.`); } catch (e) {}
}

function archiveOlderThan4Months() {
  const ss = SS();
  const resp = ss.getSheetByName("Form Responses");
  if (!resp || resp.getLastRow() < 2) return;
  const todayIso = Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy-MM-dd");
  const all = resp.getDataRange().getValues();
  const hdr = all[0];
  const keep = [hdr];
  const archive = [];
  for (let i = 1; i < all.length; i++) {
    const dIso = toIsoDate_(all[i][3]);
    if (dIso && daysBetweenIso_(dIso, todayIso) > CONFIG.HISTORY_DAYS) archive.push(all[i]);
    else keep.push(all[i]);
  }
  if (!archive.length) {
    try { SpreadsheetApp.getUi().alert("4 mahine se purani koi entry nahi hai."); } catch (e) {}
    return;
  }
  const archName = "Archive_" + Utilities.formatDate(new Date(), CONFIG.TZ, "yyyy_MM");
  let archSheet = ss.getSheetByName(archName) || ss.insertSheet(archName);
  if (archSheet.getLastRow() === 0) archSheet.getRange(1, 1, 1, hdr.length).setValues([hdr]);
  archSheet.getRange(archSheet.getLastRow() + 1, 1, archive.length, hdr.length).setValues(archive);
  resp.clear();
  resp.getRange(1, 1, keep.length, hdr.length).setValues(keep);
  try { SpreadsheetApp.getUi().alert(`${archive.length} purani entries "${archName}" me shift ho gayin.`); } catch (e) {}
}

function generateMonthlySummary() {
  const ss = SS();
  const resp = ss.getSheetByName("Form Responses");
  if (!resp || resp.getLastRow() < 2) return;
  const rows = resp.getRange(2, 1, resp.getLastRow() - 1, 15).getDisplayValues();
  const map = {};
  rows.forEach(r => {
    const dIso = toIsoDate_(r[3]);
    if (!dIso) return;
    const ym = dIso.substring(0, 7);
    const key = `${ym}|${r[6]}|${r[5]}`;
    if (!map[key]) map[key] = { ym, dist: r[6], cen: r[5], sessions: 0, total: 0, schoolSess: 0 };
    map[key].sessions++;
    map[key].total += Number(r[14] || 0);
    if (r[2] === "School / College") map[key].schoolSess++;
  });
  let s = ss.getSheetByName("Monthly_Summary") || ss.insertSheet("Monthly_Summary");
  s.clear();
  const out = [["Month", "District", "Center", "Total_Sessions", "School_College_Sessions", "Total_Participants"]];
  Object.values(map).forEach(m => out.push([m.ym, m.dist, m.cen, m.sessions, m.schoolSess, m.total]));
  s.getRange(1, 1, out.length, 6).setValues(out);
  s.getRange(1, 1, 1, 6).setFontWeight("bold").setBackground("#F4ECD8");
}

// ============================================================================
// 11. 1-CLICK MASTER SEEDER — ALL 7 DISTRICTS (72 TEHSILS), GOVT & PRIVATE
//     SCHOOLS/COLLEGES + 4-MONTH PRIORITY 1/2/3 TESTING DATA
// ============================================================================
function setupAndSeed7DistrictsTestData() {
  const ss = SS();

  const DISTRICT_TEHSILS = {
    "Dausa": ["Bahrawanda","Baijupara","Bandikui","Baswa","Bhandarej","Dausa","Kundal","Lalsot","Lawan","Mahwa","Mandawar","Nangal Rajawatan","Nirjharna","Paparda","Rahuwas","Ramgarh Pachwara","Sainthal","Sikrai"],
    "Alwar": ["Alwar","Govindgarh","Kathumar","Laxmangarh","Malakhera","Naugawan","Pratapgarh","Rajgarh","Ramgarh","Reni","Tehla","Thanagazi"],
    "Karauli": ["Balghat","Hindaun","Karauli","Mandrail","Masalpur","Nadoti","Sapotra","ShriMahaveer Ji","Suroth","Todabhim"],
    "Bharatpur": ["Bayana","Bharatpur","Bhusawar","Nadbai","Rudawal","Rupbas","Uchchain","Weir"],
    "Kotputli-Behror": ["Bansur","Behror","Kotputli","Mandhan","Narayanpur","Neemrana","Paota","Viratnagar"],
    "Deeg": ["Deeg","Janoothar","Jurhara","Kaman","Kumher","Nagar","Pahari","Rarah","Sikri"],
    "Khairthal-Tijara": ["Harsoli","Khairthal","Kishangarhbas","Kotkasim","Mundawar","Tapukara","Tijara"]
  };

  const dtSheet = ss.getSheetByName("Districts_Tehsils") || ss.insertSheet("Districts_Tehsils");
  dtSheet.clear();
  const dtRows = [["District", "Tehsil_No", "Tehsil_Name", "Status_2026"]];
  Object.keys(DISTRICT_TEHSILS).forEach(dist => {
    DISTRICT_TEHSILS[dist].forEach((t, idx) => dtRows.push([dist, idx + 1, t, "Active (41-District Map)"]));
  });
  dtSheet.getRange(1, 1, dtRows.length, 4).setValues(dtRows);
  dtSheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#E8F0FE");

  const FLAGSHIP_PLACES = [
    ["Dausa","Bandikui","Bandikui","Govt Senior Secondary School Bandikui","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय बांदीकुई"],
    ["Dausa","Bandikui","Bandikui","St. Xavier Senior Secondary School Bandikui","School","Private","School / College, Follow Up Session","सेंट जेवियर्स सीनियर सेकेंडरी स्कूल बांदीकुई"],
    ["Dausa","Bandikui","Bandikui","Rajesh Pilot Govt PG College Bandikui","College","Government","School / College, Follow Up Session","राजेश पायलट राजकीय स्नातकोत्तर महाविद्यालय बांदीकुई"],
    ["Dausa","Bandikui","Bandikui","Shree Saraswati Vidya Mandir Bandikui","School","Private","School / College, Follow Up Session","श्री सरस्वती विद्या मंदिर बांदीकुई"],
    ["Dausa","Dausa","Dausa","Govt Senior Secondary School Dausa","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय दौसा"],
    ["Dausa","Dausa","Dausa","Kendriya Vidyalaya Dausa","School","Government","School / College, Follow Up Session","केंद्रीय विद्यालय दौसा"],
    ["Dausa","Dausa","Dausa","Pt. Naval Kishore Sharma Govt PG College Dausa","College","Government","School / College, Follow Up Session","पंडित नवल किशोर शर्मा राजकीय स्नातकोत्तर महाविद्यालय दौसा"],
    ["Dausa","Dausa","Dausa","Modern Public Senior Secondary School Dausa","School","Private","School / College, Follow Up Session","मॉडर्न पब्लिक सीनियर सेकेंडरी स्कूल दौसा"],
    ["Dausa","Dausa","Dausa","Government Medical College Dausa","College","Government","School / College, Follow Up Session","राजकीय मेडिकल कॉलेज दौसा"],
    ["Dausa","Dausa","Dausa","Rajasthan Engineering College Dausa","College","Private","School / College, Follow Up Session","राजस्थान इंजीनियरिंग कॉलेज दौसा"],
    ["Dausa","Bhandarej","Kherli","Jawahar Navodaya Vidyalaya Dausa (Kherli)","School","Government","School / College, Follow Up Session","जवाहर नवोदय विद्यालय दौसा खेरली"],
    ["Dausa","Lalsot","Lalsot","Govt College Lalsot","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय लालसोट"],
    ["Dausa","Lalsot","Lalsot","College of Agriculture Lalsot","College","Government","School / College, Follow Up Session","कृषि महाविद्यालय लालसोट"],
    ["Dausa","Mahwa","Mahwa","Govt College Mahwa","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय महुवा"],
    ["Dausa","Mahwa","Mahwa","Adarsh Vidya Niketan Mahwa","School","Private","School / College, Follow Up Session","आदर्श विद्या निकेतन महुवा"],
    ["Dausa","Sikrai","Sikrai","Govt College Sikrai","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय सिकराय"],
    ["Alwar","Alwar","Alwar","Govt Senior Secondary School Alwar","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय अलवर"],
    ["Alwar","Alwar","Alwar","Raj Rishi College Alwar","College","Government","School / College, Follow Up Session","राज ऋषि महाविद्यालय अलवर"],
    ["Alwar","Alwar","Alwar","Babu Shobharam Govt Arts College Alwar","College","Government","School / College, Follow Up Session","बाबू शोभाराम राजकीय कला महाविद्यालय अलवर"],
    ["Alwar","Alwar","Alwar","St. Anselm's Senior Secondary School Alwar","School","Private","School / College, Follow Up Session","सेंट एंसल्म्स सीनियर सेकेंडरी स्कूल अलवर"],
    ["Alwar","Alwar","Alwar","Alwar Public School","School","Private","School / College, Follow Up Session","अलवर पब्लिक स्कूल"],
    ["Alwar","Alwar","Alwar","Laxmi Devi Institute of Engineering and Technology Alwar","College","Private","School / College, Follow Up Session","लक्ष्मी देवी इंजीनियरिंग कॉलेज अलवर"],
    ["Alwar","Rajgarh","Rajgarh","Govt Girls College Rajgarh","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय राजगढ़"],
    ["Alwar","Kathumar","Kathumar","Govt College Kathumar","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय कठूमर"],
    ["Alwar","Laxmangarh","Laxmangarh","Govt College Laxmangarh","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय लक्ष्मणगढ़"],
    ["Alwar","Ramgarh","Ramgarh","Govt College Ramgarh","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय रामगढ़"],
    ["Alwar","Thanagazi","Thanagazi","Govt Senior Secondary School Thanagazi","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय थानागाजी"],
    ["Karauli","Karauli","Karauli","Govt Senior Secondary School Karauli","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय करौली"],
    ["Karauli","Karauli","Karauli","Govt PG College Karauli","College","Government","School / College, Follow Up Session","राजकीय स्नातकोत्तर महाविद्यालय करौली"],
    ["Karauli","Karauli","Karauli","Government Medical College Karauli","College","Government","School / College, Follow Up Session","राजकीय मेडिकल कॉलेज करौली"],
    ["Karauli","Karauli","Karauli","Engineering College Karauli","College","Government","School / College, Follow Up Session","इंजीनियरिंग कॉलेज करौली"],
    ["Karauli","Hindaun","Hindaun","Govt College Hindaun City","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय हिंडौन सिटी"],
    ["Karauli","Hindaun","Hindaun","Nehru College of Education Hindaun","College","Private","School / College, Follow Up Session","नेहरू शिक्षा महाविद्यालय हिंडौन"],
    ["Karauli","Todabhim","Todabhim","Government Girls College Todabhim","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय टोडाभीम"],
    ["Karauli","Sapotra","Sapotra","Government College Sapotra","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय सपोटरा"],
    ["Karauli","Suroth","Suroth","Government College Suroth","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय सूरौठ"],
    ["Karauli","Mandrail","Mandrail","Government College Mandrayal","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय मंडरायल"],
    ["Karauli","Masalpur","Masalpur","Govt College Masalpur","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय मासलपुर"],
    ["Karauli","Nadoti","Nadoti","Govt College Nadoti","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय नादौती"],
    ["Bharatpur","Bharatpur","Bharatpur","Govt Senior Secondary School Bharatpur","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय भरतपुर"],
    ["Bharatpur","Bharatpur","Bharatpur","MSJ Govt College Bharatpur","College","Government","School / College, Follow Up Session","एमएसजे राजकीय महाविद्यालय भरतपुर"],
    ["Bharatpur","Bharatpur","Bharatpur","Delhi Public School Bharatpur","School","Private","School / College, Follow Up Session","दिल्ली पब्लिक स्कूल भरतपुर"],
    ["Bharatpur","Nadbai","Nadbai","Government College Nadbai","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय नदबई"],
    ["Bharatpur","Nadbai","Nadbai","Adarsh Tagore Prem Shubhadra College Nadbai","College","Private","School / College, Follow Up Session","आदर्श टैगोर महाविद्यालय नदबई"],
    ["Bharatpur","Rudawal","Rudawal","Government Girls College Rudawal","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय रुदावल"],
    ["Bharatpur","Rudawal","Rudawal","Bajrang PG College Rudawal","College","Private","School / College, Follow Up Session","बजरंग स्नातकोत्तर महाविद्यालय रुदावल"],
    ["Bharatpur","Uchchain","Uchchain","Govt College Uchchain","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय उच्चैन"],
    ["Bharatpur","Weir","Weir","Govt College Weir","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय वैर"],
    ["Kotputli-Behror","Kotputli","Kotputli","Lal Bahadur Shastri Govt College Kotputli","College","Government","School / College, Follow Up Session","लाल बहादुर शास्त्री राजकीय महाविद्यालय कोटपूतली"],
    ["Kotputli-Behror","Behror","Behror","Government Girls College Behror","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय बहरोड़"],
    ["Kotputli-Behror","Bansur","Bansur","Government College Bansur","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय बानसूर"],
    ["Kotputli-Behror","Neemrana","Neemrana","Government College Neemrana","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय नीमराणा"],
    ["Kotputli-Behror","Neemrana","Neemrana","Neemrana Public School","School","Private","School / College, Follow Up Session","नीमराणा पब्लिक स्कूल"],
    ["Kotputli-Behror","Paota","Paota","Govt College Paota","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय पावटा"],
    ["Kotputli-Behror","Viratnagar","Viratnagar","Government PG College Viratnagar","College","Government","School / College, Follow Up Session","राजकीय स्नातकोत्तर महाविद्यालय विराटनगर"],
    ["Kotputli-Behror","Mandhan","Mandhan","Government Girls College Mandhan","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय मांढण"],
    ["Kotputli-Behror","Narayanpur","Narayanpur","Government Girls College Narayanpur","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय नारायणपुर"],
    ["Deeg","Deeg","Deeg","Govt Senior Secondary School Deeg","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय डीग"],
    ["Deeg","Deeg","Deeg","Govt College Deeg","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय डीग"],
    ["Deeg","Deeg","Deeg","Govt Girls College Deeg","College","Government","School / College, Follow Up Session","राजकीय कन्या महाविद्यालय डीग"],
    ["Khairthal-Tijara","Khairthal","Khairthal","Govt Senior Secondary School Khairthal","School","Government","School / College, Follow Up Session","राजकीय उच्च माध्यमिक विद्यालय खैरथल"],
    ["Khairthal-Tijara","Khairthal","Khairthal","Jawahar Navodaya Vidyalaya Khairthal","School","Government","School / College, Follow Up Session","जवाहर नवोदय विद्यालय खैरथल"],
    ["Khairthal-Tijara","Tijara","Tijara","Govt College Tijara","College","Government","School / College, Follow Up Session","राजकीय महाविद्यालय तिजारा"],
    ["Khairthal-Tijara","Tapukara","Tapukara","Modern Academy Senior Secondary School Tapukara","School","Private","School / College, Follow Up Session","मॉडर्न एकेडमी सीनियर सेकेंडरी स्कूल टपूकड़ा"]
  ];

  const seenKeys = new Set();
  const placeRows = [[
    "District","Tehsil","Village","Meditation_Place","Institution_Type","Category","Session_Types",
    "Sessions_4M_Count","Last_Month_Sessions","Last_Session_Date","Last_Total_Present","Suggestion_Priority","Place_Name_Hindi","Photo_URL"
  ]];

  const addPlace = (d, t, v, name, it, cat, st, hi) => {
    const k = `${d}|${t}|${name}`.toLowerCase();
    if (seenKeys.has(k)) return;
    seenKeys.add(k);
    placeRows.push([d, t, v, name, it, cat, st, 0, 0, "", 0, 3, hi, ""]);
  };

  FLAGSHIP_PLACES.forEach(p => addPlace(p[0], p[1], p[2], p[3], p[4], p[5], p[6], p[7]));

  Object.keys(DISTRICT_TEHSILS).forEach(dist => {
    DISTRICT_TEHSILS[dist].forEach(teh => {
      addPlace(dist, teh, teh, `Govt Senior Secondary School ${teh}`, "School", "Government", "School / College, Follow Up Session", `राजकीय उच्च माध्यमिक विद्यालय ${teh}`);
      addPlace(dist, teh, teh, `Adarsh Vidya Mandir ${teh}`, "School", "Private", "School / College, Follow Up Session", `आदर्श विद्या मंदिर ${teh}`);
    });
    const hq = dist.split("-")[0];
    addPlace(dist, hq, hq, `Ashram Prarthana Hall ${hq}`, "Ashram", "Community", "Sunday Satsang, Wednesday Satsang, Follow Up Session", `आश्रम प्रार्थना हॉल ${hq}`);
  });

  const plSheet = ss.getSheetByName("Schools_Colleges_Places") || ss.insertSheet("Schools_Colleges_Places");
  plSheet.clear();
  plSheet.getRange(1, 1, placeRows.length, 14).setValues(placeRows);
  plSheet.getRange(1, 1, 1, 14).setFontWeight("bold").setBackground("#F4ECD8");

  const cSheet = ss.getSheetByName("Centers") || ss.insertSheet("Centers");
  cSheet.clear();
  const centerRows = [
    ["Center_Name","Center_Code","District","Tehsil","Center_Photo"],
    ["Dausa","DAU-01","Dausa","Dausa",""],
    ["Bandikui","BDK-02","Dausa","Bandikui",""],
    ["Mahwa","MHW-03","Dausa","Mahwa",""],
    ["Lalsot","LST-04","Dausa","Lalsot",""],
    ["Alwar","ALW-01","Alwar","Alwar",""],
    ["Rajgarh","RJG-02","Alwar","Rajgarh",""],
    ["Karauli","KRL-01","Karauli","Karauli",""],
    ["Hindaun","HND-02","Karauli","Hindaun",""],
    ["Bharatpur","BHP-01","Bharatpur","Bharatpur",""],
    ["Bayana","BYN-02","Bharatpur","Bayana",""],
    ["Kotputli","KTP-01","Kotputli-Behror","Kotputli",""],
    ["Behror","BHR-02","Kotputli-Behror","Behror",""],
    ["Deeg","DEG-01","Deeg","Deeg",""],
    ["Kaman","KMN-02","Deeg","Kaman",""],
    ["Khairthal","KHT-01","Khairthal-Tijara","Khairthal",""],
    ["Tijara","TJR-02","Khairthal-Tijara","Tijara",""]
  ];
  cSheet.getRange(1, 1, centerRows.length, 5).setValues(centerRows);
  cSheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#E8F5E9");

  const pSheet = ss.getSheetByName("Preceptors") || ss.insertSheet("Preceptors");
  pSheet.clear();
  const precRows = [
    ["Name","Name_Hindi","ID","Centers","Mobile","Photo","Places"],
    ["Rajesh Kumar Sharma","राजेश कुमार शर्मा","PR101","Dausa, Bandikui","9829001101","","Ashram Prarthana Hall Dausa, Govt Senior Secondary School Bandikui"],
    ["Mohan Lal Meena","मोहन लाल मीणा","PR102","Mahwa, Lalsot","9829001102","","Govt College Mahwa"],
    ["Suresh Chand Gupta","सुरेश चंद गुप्ता","PR103","Alwar, Rajgarh","9829001103","","Raj Rishi College Alwar, St. Anselm's Senior Secondary School Alwar"],
    ["Dinesh Kumar Jain","दिनेश कुमार जैन","PR104","Karauli, Hindaun","9829001104","","Govt PG College Karauli"],
    ["Harishankar Verma","हरिशंकर वर्मा","PR105","Bharatpur, Bayana","9829001105","","MSJ Govt College Bharatpur"],
    ["Rameshwar Yadav","रामेश्वर यादव","PR106","Kotputli, Behror","9829001106","","Lal Bahadur Shastri Govt College Kotputli"],
    ["Gopal Singh Faujdar","गोपाल सिंह फौजदार","PR107","Deeg, Kaman","9829001107","","Govt College Deeg"],
    ["Satish Kumar Saini","सतीश कुमार सैनी","PR108","Khairthal, Tijara","9829001108","","Govt College Tijara"]
  ];
  pSheet.getRange(1, 1, precRows.length, 7).setValues(precRows);
  pSheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#E8F0FE");

  const dSheet = ss.getSheetByName("Data") || ss.insertSheet("Data");
  dSheet.clear();
  const abhRows = [
    ["ID","Name","Name_Hindi","Center","Photo","Mobile","Keypad_Tag"],
    ["IN100941","Ram Gopal Saini","राम गोपाल सैनी","Bandikui","","9829100941",""],
    ["IN100942","Kamla Devi Sharma","कमला देवी शर्मा","Bandikui","","9829100942",""],
    ["IN100943","Mahesh Chand Goyal","महेश चंद गोयल","Dausa","","9829100943",""],
    ["IN100944","Sunita Devi Meena","सुनीता देवी मीणा","Dausa","","9829100944","📞"],
    ["IN100945","Prakash Narayan","प्रकाश नारायण","Alwar","","9829100945",""],
    ["IN100946","Anita Khandelwal","अनीता खंडेलवाल","Alwar","","9829100946",""],
    ["IN100947","Brijmohan Sharma","बृजमोहन शर्मा","Karauli","","9829100947",""],
    ["IN100948","Radha Kishan","राधा किशन","Bharatpur","","9829100948",""],
    ["IN100949","Vikram Singh Yadav","विक्रम सिंह यादव","Kotputli","","9829100949",""],
    ["IN100950","Rekha Devi Jat","रेखा देवी जाट","Deeg","","9829100950",""],
    ["IN100951","Ashok Kumar Sharma","अशोक कुमार शर्मा","Khairthal","","9829100951",""],
    ["IN100952","Narendra Kumar","नरेंद्र कुमार","Tijara","","9829100952",""]
  ];
  dSheet.getRange(1, 1, abhRows.length, 7).setValues(abhRows);
  dSheet.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#F4ECD8");

  const rSheet = ss.getSheetByName("Form Responses") || ss.insertSheet("Form Responses");
  rSheet.clear();
  const today = new Date();
  const fmtAgo = days => isoToIndian_(Utilities.formatDate(new Date(today.getTime() - days * 86400000), CONFIG.TZ, "yyyy-MM-dd"));
  const ts = Utilities.formatDate(today, CONFIG.TZ, "dd-MM-yyyy hh:mm:ss a");

  const testResponses = [
    FORM_HEADERS,
    ["TEST_001", ts, "School / College", fmtAgo(7), "Morning", "Bandikui", "Dausa", "Bandikui", "Bandikui", "Govt Senior Secondary School Bandikui", "Rajesh Kumar Sharma", "Ram Gopal Saini", "9829100941", "Kamla Devi Sharma", 68, "", "", "", "IN100941 - Ram Gopal Saini", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_002", ts, "Follow Up Session", fmtAgo(12), "Morning", "Bandikui", "Dausa", "Bandikui", "Bandikui", "St. Xavier Senior Secondary School Bandikui", "Rajesh Kumar Sharma", "Kamla Devi Sharma", "9829100942", "Ram Gopal Saini", 54, "", "", "", "IN100942 - Kamla Devi Sharma", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_003", ts, "School / College", fmtAgo(10), "Morning", "Alwar", "Alwar", "Alwar", "Alwar", "St. Anselm's Senior Secondary School Alwar", "Suresh Chand Gupta", "Prakash Narayan", "9829100945", "Anita Khandelwal", 92, "", "", "", "IN100945 - Prakash Narayan", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_004", ts, "School / College", fmtAgo(5), "Morning", "Karauli", "Karauli", "Karauli", "Karauli", "Govt PG College Karauli", "Dinesh Kumar Jain", "Brijmohan Sharma", "9829100947", "", 75, "", "", "", "IN100947 - Brijmohan Sharma", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_005", ts, "School / College", fmtAgo(14), "Morning", "Bharatpur", "Bharatpur", "Bharatpur", "Bharatpur", "MSJ Govt College Bharatpur", "Harishankar Verma", "Radha Kishan", "9829100948", "", 110, "", "", "", "IN100948 - Radha Kishan", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_006", ts, "School / College", fmtAgo(9), "Morning", "Kotputli", "Kotputli-Behror", "Kotputli", "Kotputli", "Lal Bahadur Shastri Govt College Kotputli", "Rameshwar Yadav", "Vikram Singh Yadav", "9829100949", "", 84, "", "", "", "IN100949 - Vikram Singh Yadav", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_007", ts, "School / College", fmtAgo(6), "Morning", "Deeg", "Deeg", "Deeg", "Deeg", "Govt Senior Secondary School Deeg", "Gopal Singh Faujdar", "Rekha Devi Jat", "9829100950", "", 60, "", "", "", "IN100950 - Rekha Devi Jat", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_008", ts, "School / College", fmtAgo(11), "Morning", "Khairthal", "Khairthal-Tijara", "Khairthal", "Khairthal", "Govt Senior Secondary School Khairthal", "Satish Kumar Saini", "Ashok Kumar Sharma", "9829100951", "", 48, "", "", "", "IN100951 - Ashok Kumar Sharma", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_009", ts, "School / College", fmtAgo(65), "Morning", "Bandikui", "Dausa", "Bandikui", "Bandikui", "Rajesh Pilot Govt PG College Bandikui", "Rajesh Kumar Sharma", "Ram Gopal Saini", "9829100941", "", 42, "", "", "", "IN100941 - Ram Gopal Saini", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_010", ts, "School / College", fmtAgo(85), "Morning", "Dausa", "Dausa", "Dausa", "Dausa", "Modern Public Senior Secondary School Dausa", "Rajesh Kumar Sharma", "Mahesh Chand Goyal", "9829100943", "", 38, "", "", "", "IN100943 - Mahesh Chand Goyal", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_011", ts, "School / College", fmtAgo(95), "Morning", "Alwar", "Alwar", "Alwar", "Alwar", "Babu Shobharam Govt Arts College Alwar", "Suresh Chand Gupta", "Prakash Narayan", "9829100945", "", 64, "", "", "", "IN100945 - Prakash Narayan", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_012", ts, "School / College", fmtAgo(70), "Morning", "Tijara", "Khairthal-Tijara", "Tijara", "Tijara", "Govt College Tijara", "Satish Kumar Saini", "Narendra Kumar", "9829100952", "", 51, "", "", "", "IN100952 - Narendra Kumar", "", "", "CLEAN", "DEV-SEED01", "SeedScript"],
    ["TEST_013", ts, "School / College", fmtAgo(135), "Morning", "Bandikui", "Dausa", "Bandikui", "Bandikui", "Shree Saraswati Vidya Mandir Bandikui", "Rajesh Kumar Sharma", "Ram Gopal Saini", "9829100941", "", 30, "", "", "", "IN100941 - Ram Gopal Saini", "", "", "CLEAN", "DEV-SEED01", "SeedScript"]
  ];
  rSheet.getRange(1, 1, testResponses.length, FORM_HEADERS.length).setValues(testResponses);
  rSheet.getRange(1, 1, 1, FORM_HEADERS.length).setFontWeight("bold").setBackground("#F4ECD8");

  const errSheet = ss.getSheetByName("Incorrect_Data") || ss.insertSheet("Incorrect_Data");
  if (errSheet.getLastRow() === 0) errSheet.appendRow(["Entry_ID","Timestamp","Reason","Center","Device_ID","Raw_Data"]);

  const modSheet = ss.getSheetByName("Blocked_Words") || ss.insertSheet("Blocked_Words");
  if (modSheet.getLastRow() === 0) {
    modSheet.getRange(1, 1, 5, 2).setValues([
      ["Blocked_Term", "Allowed_Safe_Name"],
      ["spamword_demo", "bhandarej"],
      ["abuse_demo", "bandikui"],
      ["blocked_term_3", "bansur"],
      ["", "kundal"]
    ]);
    modSheet.getRange(1, 1, 1, 2).setFontWeight("bold").setBackground("#FDECEA");
  }

  const sandeshSheet = ss.getSheetByName("Shanti_Sandesh") || ss.insertSheet("Shanti_Sandesh");
  if (sandeshSheet.getLastRow() === 0) {
    sandeshSheet.getRange(1, 1, 3, 4).setValues([
      ["Date", "Message_Text", "Author", "Banner_Photo_URL"],
      [fmtAgo(0), "हृदय का खुलापन प्रेम और शांति को जन्म देता है।", "दैनिक शांति संदेश", ""],
      [fmtAgo(1), "सरलता और नियमित अभ्यास ही आध्यात्मिक उन्नति का आधार है।", "दैनिक शांति संदेश", ""]
    ]);
    sandeshSheet.getRange(1, 1, 1, 4).setFontWeight("bold").setBackground("#F4ECD8");
  }

  const bDev = ss.getSheetByName("Blocked_Devices") || ss.insertSheet("Blocked_Devices");
  if (bDev.getLastRow() === 0) bDev.appendRow(["Device_ID", "Reason", "Blocked_At"]);

  const cStat = ss.getSheetByName("Contact_Status") || ss.insertSheet("Contact_Status");
  if (cStat.getLastRow() === 0) cStat.appendRow(["Abhyasi_ID", "WhatsApp_Status", "Updated_By", "Updated_At"]);

  recalculateAllPlacePriorities();

  try {
    SpreadsheetApp.getUi().alert(
      `Setup Complete!\n• 7 Districts & 72 Official Tehsils loaded\n• ${placeRows.length - 1} Govt/Private Schools & Colleges seeded\n• 4-Month Priority 1/2/3 test entries & metrics calculated!`
    );
  } catch (e) {}
}