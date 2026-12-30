// ============================================================
// Meditation Attendance App v42 - Google Apps Script Backend
// Synced with District_Schools_Colleges_Places (All 7 Districts)
// Includes All Points 1 to 20 + Base Security & Backup Rules
// ============================================================
const TZ = "Asia/Kolkata";
const ADMIN_PASS = "admin123"; // Is password ko apni pasand se badal sakte hain
const PHOTO_FOLDER_NAME = "Meditation_Attendance_Photos";
const BACKUP_FOLDER_NAME = "Meditation_CSV_Backups";
const RETENTION_DAYS = 210; // 7 months auto-delete

// --------- POINT 1: GITHUB DIRECT MP3 UPLOAD (Admin se seedha audio/ folder mein) ---------
const GITHUB_OWNER  = "ss05012026-debug";
const GITHUB_REPO   = "Meditation-Attendance";
const GITHUB_BRANCH = "main";
const GITHUB_TOKEN  = "PASTE_YOUR_GITHUB_TOKEN_HERE"; // Fine-grained token (Contents: Read & Write)

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Meditation Tools")
    .addItem("Sabhi Zaroori Sheets Taiyar Karein", "setupAllSheets")
    .addItem("1-Click Manual CSV Backup", "runDailyCsvBackup")
    .addItem("Setup Daily 3-4 AM Backup Trigger", "setupDailyBackupTrigger")
    .addToUi();
}

function setupAllSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const defs = {
    "Form Responses": [
      "Entry_ID","Timestamp","Session_Type","Date","Session_Time","Center","Center_Code",
      "District","Tehsil","Village","Meditation_Place","Preceptor",
      "Coordinator_Name","Coordinator_ID","Coordinator_Mobile",
      "Volunteer_Name","Volunteer_ID","Volunteer_Mobile",
      "Total_Participants","I_Day","II_Day","III_Day",
      "Present_List","New_Abhyasi_List","Photo_Links","Device_ID","Device_Info"
    ],
    "Data": ["ID","Name","Name_Hindi","Center","Photo","Mobile","Keypad","Status"],
    "Preceptors": ["ID","Name","Name_Hindi","Center","Photo","Mobile","Status"],
    "Centers": ["Center_Name","Center_Code","District","Tehsil","Villages","Center_Name_Hindi","Photo_URL","Status"],
    "Places": ["Center","District","Tehsil","Place_Name","Place_Name_Hindi","Session_Types","Photo_URL","Status"],
    "Schools_Colleges_Places": [
      "District","Tehsil","Village","Meditation_Place","Institution_Type","Category",
      "Session_Types","Sessions_4M_Count","Last_Month_Sessions","Last_Session_Date",
      "Last_Total_Present","Suggestion_Priority","Place_Name_Hindi","Photo_URL"
    ],
    "Abhyasi_Sittings": ["Sitting_ID","Timestamp","Date","Center","Preceptor","Abhyasi_ID","Abhyasi_Name","Device_ID"],
    "Shanti_Sandesh": ["ID","Date","Title","Message","Author","Status","Image_URL"],
    "Audio_Literature": ["ID","Type","Title","Category","Audio_Or_Link","Message_Or_Keynote","Status"],
    "App_Settings": ["Key","Value","Updated_At"],
    "Photo_Pools": ["ID","Category","Photo_URL","Added_At","Status"],
    "App_Issues_Log": ["Issue_ID","Timestamp","Source","Category","Message","Preceptor","Center","Screen","Device_ID","Device_Info","Status"],
    "Preceptor_Settings": ["Preceptor_ID","Preceptor_Name","Language","Font_Size","Evening_Mode","Updated_At"],
    "Contact_Status": ["Abhyasi_ID","Name","Center","Status","Updated_By","Updated_At"],
    "Incorrect_Data": ["Entry_ID","Timestamp","Reason","Center","Raw_Data"]
  };
  Object.keys(defs).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.appendRow(defs[name]);
      sh.getRange(1, 1, 1, defs[name].length).setFontWeight("bold").setBackground("#F4ECD8");
    }
  });
  return { status: "OK", message: "Sabhi zaroori sheets taiyar ho gayi hain." };
}

function getOrCreateSheet_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    setupAllSheets();
    sh = ss.getSheetByName(name);
  }
  return sh;
}

function jsonOut_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? e.parameter.action : "init";
  if (action === "init") return jsonOut_(getInitialData_());
  if (action === "ping") return jsonOut_({ status: "OK", version: "42.0", time: new Date().toISOString() });
  return jsonOut_({ status: "OK", message: "Meditation Attendance API v42 Active" });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : "{}");
    const action = body.action || "";

    // Public User App actions
    if (action === "init") return jsonOut_(getInitialData_());
    if (action === "submitAttendance") return jsonOut_(submitAttendance_(body.payload || {}));
    if (action === "submitSittings") return jsonOut_(submitSittings_(body.payload || {}));
    if (action === "uploadEventPhoto") return jsonOut_(uploadEventPhoto_(body.payload || {}));
    if (action === "reportIssue") return jsonOut_(reportIssue_(body.payload || {}));
    if (action === "savePreceptorPrefs") return jsonOut_(savePreceptorPrefs_(body.payload || {}));
    if (action === "markNoWhatsapp") return jsonOut_(markNoWhatsapp_(body.payload || {}));

    // Admin actions (Password Protected)
    if (action.indexOf("admin") === 0) {
      if (String(body.pass || "") !== ADMIN_PASS) {
        return jsonOut_({ status: "ERROR", message: "Galat Admin Password." });
      }
      if (action === "adminGetAll") return jsonOut_(adminGetAll_());
      if (action === "adminUploadAudioToGithub") return jsonOut_(adminUploadAudioToGithub_(body.fileName || "", body.base64 || ""));
      if (action === "adminSaveLiterature") return jsonOut_(adminSaveLiterature_(body.item || {}));
      if (action === "adminSaveShanti") return jsonOut_(adminSaveShanti_(body.item || {}));
      if (action === "adminSaveBanner") return jsonOut_(adminSaveBanner_(body.key || "", body.value || ""));
      if (action === "adminSavePhotoPool") return jsonOut_(adminSavePhotoPool_(body.category || "", body.photoData || ""));
      if (action === "adminUpdateEntityPhoto") return jsonOut_(adminUpdateEntityPhoto_(body.entityType || "", body.nameOrId || "", body.photoData || ""));
      if (action === "adminSaveCenter") return jsonOut_(adminSaveCenter_(body.item || {}));
      if (action === "adminSavePlace") return jsonOut_(adminSavePlace_(body.item || {}));
      if (action === "adminSavePreceptor") return jsonOut_(adminSavePreceptor_(body.item || {}));
      if (action === "adminSaveAbhyasi") return jsonOut_(adminSaveAbhyasi_(body.item || {}));
      if (action === "adminResolveIssue") return jsonOut_(adminResolveIssue_(body.issueId || ""));
    }
    return jsonOut_({ status: "ERROR", message: "Unknown action: " + action });
  } catch (err) {
    return jsonOut_({ status: "ERROR", message: err.toString() });
  }
}

function sheetToObjects_(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  const vals = sh.getDataRange().getValues();
  const headers = vals[0].map(h => String(h).trim());
  const out = [];
  for (let i = 1; i < vals.length; i++) {
    const row = vals[i];
    if (row.every(c => String(c).trim() === "")) continue;
    const obj = { _row: i + 1 };
    headers.forEach((h, idx) => { obj[h] = row[idx]; });
    out.push(obj);
  }
  return out;
}

function getInitialData_() {
  // 1. Contact_Status (NO_WHATSAPP flags)
  const noWaSet = {};
  sheetToObjects_("Contact_Status").forEach(r => {
    if (String(r.Status || "").toUpperCase() === "NO_WHATSAPP" && r.Abhyasi_ID) {
      noWaSet[String(r.Abhyasi_ID).trim()] = true;
    }
  });

  // 2. Abhyasis (Data tab)
  const abhyasis = sheetToObjects_("Data")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => {
      const id = String(r.ID || "").trim();
      return {
        id: id,
        name: String(r.Name || "").trim(),
        nameHi: String(r.Name_Hindi || "").trim(),
        center: String(r.Center || "").trim(),
        mobile: String(r.Mobile || "").trim(),
        keypad: String(r.Keypad || "").toLowerCase() === "yes" || r.Keypad === true || Boolean(noWaSet[id]),
        photo: String(r.Photo_URL || r.Photo || "").trim()
      };
    });

  // 3. Preceptors
  const preceptors = sheetToObjects_("Preceptors")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => {
      const cRaw = String(r.Centers || r.Center || "");
      const cArr = cRaw.split(",").map(s => s.trim()).filter(Boolean);
      return {
        id: String(r.ID || r.Preceptor_ID || "").trim(),
        name: String(r.Name || "").trim(),
        nameHi: String(r.Name_Hindi || "").trim(),
        centers: cArr,
        center: cArr[0] || "",
        mobile: String(r.Mobile || "").trim(),
        photo: String(r.Photo_URL || r.Photo || "").trim()
      };
    });

  // 4. Centers
  const centers = sheetToObjects_("Centers")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => ({
      name: String(r.Center_Name || r.Center || "").trim(),
      nameHi: String(r.Center_Name_Hindi || "").trim(),
      code: String(r.Center_Code || "").trim(),
      district: String(r.District || "").trim(),
      tehsil: String(r.Tehsil || "").trim(),
      photo: String(r.Photo_URL || "").trim()
    }));

  // 5. Places (Combine regular Places + all 7 Districts' Schools_Colleges_Places!)
  const places = [];
  sheetToObjects_("Places")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .forEach(r => {
      const nm = String(r.Place_Name || "").trim();
      if (!nm) return;
      places.push({
        center: String(r.Center || "").trim(),
        district: String(r.District || "").trim(),
        tehsil: String(r.Tehsil || "").trim(),
        village: "",
        name: nm,
        nameHi: String(r.Place_Name_Hindi || "").trim(),
        institutionType: "Center",
        category: "Ashram",
        sessionTypes: String(r.Session_Types || "").split(",").map(s => s.trim()).filter(Boolean),
        sessions4m: 1,
        lastMonthSessions: 1,
        lastDate: "",
        lastTotal: 0,
        priority: 1,
        photo: String(r.Photo_URL || "").trim()
      });
    });

  sheetToObjects_("Schools_Colleges_Places").forEach(r => {
    const nm = String(r.Meditation_Place || r.Institution_Name || "").trim();
    if (!nm) return;
    const sTypes = String(r.Session_Types || "School / College, Follow Up Session")
      .split(",").map(s => s.trim()).filter(Boolean);
    if (sTypes.indexOf("School / College") === -1) sTypes.unshift("School / College");
    places.push({
      center: "",
      district: String(r.District || "").trim(),
      tehsil: String(r.Tehsil || "").trim(),
      village: String(r.Village || "").trim(),
      name: nm,
      nameHi: String(r.Place_Name_Hindi || "").trim(),
      institutionType: String(r.Institution_Type || "School").trim(),
      category: String(r.Category || "Government").trim(),
      sessionTypes: sTypes,
      sessions4m: Number(r.Sessions_4M_Count || 0),
      lastMonthSessions: Number(r.Last_Month_Sessions || 0),
      lastDate: String(r.Last_Session_Date || "").trim(),
      lastTotal: Number(r.Last_Total_Present || 0),
      priority: Number(r.Suggestion_Priority || 3),
      photo: String(r.Photo_URL || "").trim()
    });
  });

  // 6. Shanti Sandesh (Active last 4)
  const shanti = sheetToObjects_("Shanti_Sandesh")
    .filter(r => String(r.Status || "Active").toLowerCase() === "active")
    .slice(-4)
    .map(r => ({
      id: String(r.ID || ""),
      title: String(r.Title || "Dainik Shanti Sandesh").trim(),
      message: String(r.Message || "").trim(),
      author: String(r.Author || "Sahaj Marg Vichar").trim(),
      image: String(r.Image_URL || "").trim()
    }));

  // 7. Audio & Literature
  const literature = sheetToObjects_("Audio_Literature")
    .filter(r => String(r.Status || "Active").toLowerCase() === "active")
    .map(r => ({
      id: String(r.ID || ""),
      type: String(r.Type || "Audio").trim(),
      title: String(r.Title || "").trim(),
      category: String(r.Category || "").trim(),
      link: String(r.Audio_Or_Link || "").trim(),
      message: String(r.Message_Or_Keynote || "").trim()
    }));

  // 8. App Settings (Due/Sitting Banners)
  const settings = {};
  sheetToObjects_("App_Settings").forEach(r => {
    if (r.Key) settings[String(r.Key).trim()] = String(r.Value || "").trim();
  });

  // 9. Photo Pools (Admin Extra AI Photos)
  const photoPools = { Preceptor: [], Abhyasi: [], Place: [] };
  sheetToObjects_("Photo_Pools")
    .filter(r => String(r.Status || "Active").toLowerCase() === "active")
    .forEach(r => {
      const cat = String(r.Category || "").trim();
      if (photoPools[cat] && r.Photo_URL) photoPools[cat].push(String(r.Photo_URL).trim());
    });

  // 10. Preceptor Permanent Settings Backup
  const preceptorSettings = {};
  sheetToObjects_("Preceptor_Settings").forEach(r => {
    const k = String(r.Preceptor_Name || r.Preceptor_ID || "").trim();
    if (k) {
      preceptorSettings[k] = {
        lang: String(r.Language || "hi").trim(),
        fontSize: Number(r.Font_Size || 16),
        evening: String(r.Evening_Mode || "0") === "1"
      };
    }
  });

  // 11. Compute lastByPlace & regularity counts from Form Responses
  const responses = sheetToObjects_("Form Responses").slice(-500);
  const lastByPlace = {};
  const abhyasiFreq = {};
  responses.forEach(r => {
    const pl = String(r.Meditation_Place || "").trim().toLowerCase();
    if (pl) {
      lastByPlace[pl] = {
        date: String(r.Date || ""),
        total: Number(r.Total_Participants || 0),
        volunteer: String(r.Volunteer_Name || r.Volunteer_Preceptor || "").trim(),
        preceptor: String(r.Preceptor || "").trim()
      };
    }
    const pList = String(r.Present_List || "").split(",");
    pList.forEach(item => {
      const idMatch = item.trim().split(" - ")[0].trim();
      if (idMatch) abhyasiFreq[idMatch] = (abhyasiFreq[idMatch] || 0) + 1;
    });
  });

  // 12. Last Sitting By Abhyasi
  const sittings = sheetToObjects_("Abhyasi_Sittings").slice(-800);
  const lastSittingByAbhyasi = {};
  sittings.forEach(s => {
    const k = String(s.Abhyasi_ID || s.Abhyasi_Name || "").trim();
    if (k) lastSittingByAbhyasi[k] = String(s.Date || "");
  });

  return {
    status: "OK",
    abhyasis,
    preceptors,
    centers,
    places,
    shanti,
    literature,
    settings,
    photoPools,
    preceptorSettings,
    lastByPlace,
    abhyasiFreq,
    lastSittingByAbhyasi
  };
}

// Photo upload outside LockService for speed
function uploadEventPhoto_(p) {
  try {
    const folders = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME);
    const root = folders.hasNext() ? folders.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME);
    const safeCenter = String(p.center || "General").replace(/[^a-zA-Z0-9_-]/g, "_");
    const subIter = root.getFoldersByName(safeCenter);
    const sub = subIter.hasNext() ? subIter.next() : root.createFolder(safeCenter);
    const bytes = Utilities.base64Decode(p.base64 || "");
    const fname = String(p.fileName || ("photo_" + Date.now() + ".jpg"));
    const file = sub.createFile(Utilities.newBlob(bytes, "image/jpeg", fname));
    return { status: "OK", url: file.getUrl() };
  } catch (e) {
    return { status: "ERROR", message: e.toString() };
  }
}

function submitAttendance_(p) {
  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(30000)) return { status: "BUSY", message: "Server busy, retrying..." };
    const sh = getOrCreateSheet_("Form Responses");
    const errSh = getOrCreateSheet_("Incorrect_Data");
    const entryId = String(p.entryId || ("ENT_" + Date.now()));
    const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm:ss a");

    // Duplicate Entry_ID guard
    const existingIds = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String) : [];
    if (existingIds.indexOf(entryId) !== -1) {
      return { status: "DUPLICATE", message: "Entry pehle se save hai." };
    }

    // Basic validation -> Incorrect_Data if broken
    const errors = [];
    if (!p.center) errors.push("Center khali hai");
    if (!p.meditationPlace) errors.push("Meditation Place khali hai");
    if (Number(p.totalParticipants || 0) < 0 || Number(p.totalParticipants || 0) > 5000) errors.push("Total Participants out of limit");
    if (errors.length) {
      errSh.appendRow([entryId, ts, errors.join(" | "), p.center || "", JSON.stringify(p).substring(0, 40000)]);
      SpreadsheetApp.flush();
      return { status: "INVALID", message: errors.join(", ") };
    }

    sh.appendRow([
      entryId, ts, p.sessionType || "", p.dateDisplay || p.dateIso || "", p.sessionTime || "",
      p.center || "", p.centerCode || "", p.district || "", p.tehsil || "", p.village || "",
      p.meditationPlace || "", p.preceptor || "",
      p.coordinatorName || "", p.coordinatorId || "", p.coordinatorMobile || "",
      p.volunteerName || "", p.volunteerId || "", p.volunteerMobile || "",
      Number(p.totalParticipants || 0), p.day1 || "", p.day2 || "", p.day3 || "",
      (p.presentList || []).join(", "), (p.newAbhyasis || []).join(", "),
      (p.photoLinks || []).join(" | "), p.deviceId || "", p.deviceInfo || ""
    ]);
    SpreadsheetApp.flush();
    return { status: "SUCCESS", entryId: entryId, message: "Attendance safaltapoorvak save ho gayi!" };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function submitSittings_(p) {
  const sh = getOrCreateSheet_("Abhyasi_Sittings");
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm:ss a");
  const list = p.abhyasis || [];
  list.forEach(a => {
    sh.appendRow([
      "SIT_" + Date.now() + "_" + Math.floor(Math.random() * 1000),
      ts, p.dateDisplay || p.dateIso || "", p.center || "", p.preceptor || "",
      a.id || "", a.name || "", p.deviceId || ""
    ]);
  });
  return { status: "SUCCESS", count: list.length, message: list.length + " Abhyasi Sittings save ho gayi!" };
}

function savePreceptorPrefs_(p) {
  const sh = getOrCreateSheet_("Preceptor_Settings");
  const vals = sh.getDataRange().getValues();
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm a");
  const keyName = String(p.preceptorName || "").trim();
  if (!keyName) return { status: "OK" };
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][1]).trim().toLowerCase() === keyName.toLowerCase()) {
      sh.getRange(i + 1, 3, 1, 4).setValues([[p.lang || "hi", Number(p.fontSize || 16), p.evening ? "1" : "0", ts]]);
      return { status: "OK" };
    }
  }
  sh.appendRow([p.preceptorId || "", keyName, p.lang || "hi", Number(p.fontSize || 16), p.evening ? "1" : "0", ts]);
  return { status: "OK" };
}

function markNoWhatsapp_(p) {
  const sh = getOrCreateSheet_("Contact_Status");
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm a");
  sh.appendRow([p.id || "", p.name || "", p.center || "", "NO_WHATSAPP", p.preceptor || "", ts]);
  return { status: "OK", message: "Contact status update ho gaya." };
}

// --------- POINT 5: USER ISSUE TRACKER ---------
function reportIssue_(p) {
  const sh = getOrCreateSheet_("App_Issues_Log");
  const id = "ISS_" + Date.now();
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm:ss a");
  sh.appendRow([
    id, ts, p.source || "UserReport", p.category || "General", String(p.message || "").substring(0, 500),
    p.preceptor || "", p.center || "", p.screen || "", p.deviceId || "", p.deviceInfo || "", "Open"
  ]);
  return { status: "OK", issueId: id, message: "Aapki samasya Admin tak pahunch gayi hai." };
}

function adminResolveIssue_(issueId) {
  const sh = getOrCreateSheet_("App_Issues_Log");
  const vals = sh.getDataRange().getValues();
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(issueId)) {
      sh.getRange(i + 1, 11).setValue("Resolved");
      return { status: "OK", message: "Issue Resolved mark ho gaya." };
    }
  }
  return { status: "ERROR", message: "Issue nahi mila." };
}

function adminGetAll_() {
  const base = getInitialData_();
  base.issues = sheetToObjects_("App_Issues_Log").reverse().slice(0, 100);
  return base;
}

// --------- POINT 7 & 13: BANNERS, PHOTO POOLS & ENTITY PHOTOS ---------
function adminSaveBanner_(key, value) {
  const sh = getOrCreateSheet_("App_Settings");
  const vals = sh.getDataRange().getValues();
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm a");
  for (let i = 1; i < vals.length; i++) {
    if (String(vals[i][0]) === String(key)) {
      sh.getRange(i + 1, 2, 1, 2).setValues([[value, ts]]);
      return { status: "OK", message: "Banner update ho gaya!" };
    }
  }
  sh.appendRow([key, value, ts]);
  return { status: "OK", message: "Banner save ho gaya!" };
}

function adminSavePhotoPool_(category, photoData) {
  const sh = getOrCreateSheet_("Photo_Pools");
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm a");
  sh.appendRow(["POOL_" + Date.now(), category, photoData, ts, "Active"]);
  return { status: "OK", message: category + " Pool mein nayi photo add ho gayi!" };
}

function adminUpdateEntityPhoto_(entityType, nameOrId, photoData) {
  const target = String(nameOrId || "").trim().toLowerCase();
  const trySheet = (sheetName, nameCols, photoHeader) => {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return false;
    const vals = sh.getDataRange().getValues();
    const hdrs = vals[0].map(h => String(h).trim().toLowerCase());
    const pCol = hdrs.indexOf(photoHeader.toLowerCase());
    if (pCol < 0) return false;
    for (let i = 1; i < vals.length; i++) {
      for (const c of nameCols) {
        if (String(vals[i][c] || "").trim().toLowerCase() === target) {
          sh.getRange(i + 1, pCol + 1).setValue(photoData);
          return true;
        }
      }
    }
    return false;
  };

  let updated = false;
  if (entityType === "Preceptor") updated = trySheet("Preceptors", [0, 1], "Photo") || trySheet("Preceptors", [0, 1], "Photo_URL");
  else if (entityType === "Abhyasi") updated = trySheet("Data", [0, 1], "Photo") || trySheet("Data", [0, 1], "Photo_URL");
  else if (entityType === "Place") updated = trySheet("Places", [3], "Photo_URL") || trySheet("Schools_Colleges_Places", [3], "Photo_URL");

  return updated
    ? { status: "OK", message: entityType + " ki photo update ho gayi!" }
    : { status: "ERROR", message: entityType + " list mein nahi mila." };
}

function adminSaveCenter_(item) {
  const sh = getOrCreateSheet_("Centers");
  sh.appendRow([item.name || "", item.code || "", item.district || "", item.tehsil || "", "", item.nameHi || "", item.photo || "", "Active"]);
  return { status: "OK", message: "Center save ho gaya!" };
}

function adminSavePlace_(item) {
  const types = item.sessionTypes || [];
  if (types.indexOf("School / College") !== -1) {
    const sh = getOrCreateSheet_("Schools_Colleges_Places");
    sh.appendRow([
      item.district || "", item.tehsil || "", item.village || "", item.name || "",
      item.instType || "School", item.category || "Private", types.join(", "),
      0, 0, "", 0, 3, item.nameHi || "", item.photo || ""
    ]);
  } else {
    const sh = getOrCreateSheet_("Places");
    sh.appendRow([item.center || "", item.district || "", item.tehsil || "", item.name || "", item.nameHi || "", types.join(", "), item.photo || "", "Active"]);
  }
  return { status: "OK", message: "Meditation Place save ho gaya!" };
}

function adminSavePreceptor_(item) {
  const sh = getOrCreateSheet_("Preceptors");
  sh.appendRow([item.id || "", item.name || "", item.nameHi || "", item.centers || "", item.photo || "", item.mobile || "", "Active"]);
  return { status: "OK", message: "Preceptor save ho gaya!" };
}

function adminSaveAbhyasi_(item) {
  const sh = getOrCreateSheet_("Data");
  sh.appendRow([item.id || "", item.name || "", item.nameHi || "", item.center || "", item.photo || "", item.mobile || "", item.keypad ? "Yes" : "No", "Active"]);
  return { status: "OK", message: "Abhyasi save ho gaya!" };
}

function adminSaveShanti_(item) {
  const sh = getOrCreateSheet_("Shanti_Sandesh");
  const dt = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy");
  sh.appendRow(["SH_" + Date.now(), dt, item.title || "Dainik Shanti Sandesh", item.message || "", item.author || "Sahaj Marg Vichar", "Active", item.image || ""]);
  return { status: "OK", message: "Shanti Sandesh save ho gaya!" };
}

function adminSaveLiterature_(item) {
  const sh = getOrCreateSheet_("Audio_Literature");
  sh.appendRow(["LIT_" + Date.now(), item.type || "Audio", item.title || "", item.category || "", item.link || "", item.message || "", item.status || "Active"]);
  return { status: "OK", message: "Audio / Sahitya save ho gaya!" };
}

// --------- POINT 1: ADMIN DIRECT MP3 UPLOAD TO GITHUB audio/ FOLDER ---------
function adminUploadAudioToGithub_(fileName, base64Data) {
  try {
    if (!GITHUB_TOKEN || GITHUB_TOKEN.indexOf("PASTE_") === 0) {
      return { status: "ERROR", message: "Pehle Code.gs mein GITHUB_TOKEN paste karein." };
    }
    if (!base64Data) return { status: "ERROR", message: "Audio file khali hai." };

    let safeName = String(fileName || ("audio_" + Date.now() + ".mp3"))
      .trim().toLowerCase().replace(/[^a-z0-9._-]/g, "_");
    if (safeName.slice(-4) !== ".mp3") safeName += ".mp3";

    const apiUrl = "https://api.github.com/repos/" + GITHUB_OWNER + "/" + GITHUB_REPO + "/contents/audio/" + encodeURIComponent(safeName);
    const headers = {
      "Authorization": "Bearer " + GITHUB_TOKEN,
      "Accept": "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28"
    };

    let sha = "";
    const checkRes = UrlFetchApp.fetch(apiUrl + "?ref=" + encodeURIComponent(GITHUB_BRANCH), {
      method: "get", headers: headers, muteHttpExceptions: true
    });
    if (checkRes.getResponseCode() === 200) {
      const existing = JSON.parse(checkRes.getContentText());
      if (existing && existing.sha) sha = existing.sha;
    }

    const bodyObj = { message: "Admin audio upload: " + safeName, content: base64Data, branch: GITHUB_BRANCH };
    if (sha) bodyObj.sha = sha;

    const putRes = UrlFetchApp.fetch(apiUrl, {
      method: "put", contentType: "application/json", headers: headers,
      payload: JSON.stringify(bodyObj), muteHttpExceptions: true
    });

    const code = putRes.getResponseCode();
    if (code === 200 || code === 201) {
      return { status: "OK", fileName: safeName, message: safeName + " GitHub par upload ho gayi!" };
    }
    return { status: "ERROR", message: "GitHub error (" + code + "): " + putRes.getContentText().substring(0, 160) };
  } catch (e) {
    return { status: "ERROR", message: e.toString() };
  }
}

// --------- DAILY CSV BACKUP (3-4 AM + 7 Month Retention) ---------
function runDailyCsvBackup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName("Form Responses");
  if (!sh || sh.getLastRow() < 1) return;
  const vals = sh.getDataRange().getValues();
  const csv = "\uFEFF" + vals.map(r => r.map(c => '"' + String(c || "").replace(/"/g, '""') + '"').join(",")).join("\r\n");
  const stamp = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy_HH-mm");
  const folders = DriveApp.getFoldersByName(BACKUP_FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(BACKUP_FOLDER_NAME);
  folder.createFile("Meditation_Responses_" + stamp + ".csv", csv, MimeType.CSV);

  const cutoff = Date.now() - (RETENTION_DAYS * 86400000);
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getDateCreated().getTime() < cutoff) f.setTrashed(true);
  }
}

function setupDailyBackupTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === "runDailyCsvBackup") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("runDailyCsvBackup").timeBased().everyDays(1).atHour(3).inTimezone(TZ).create();
}
