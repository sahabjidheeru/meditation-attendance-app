// ============================================================
// Meditation Attendance App v41 - Google Apps Script Backend
// Includes Base v40 + Today's Points 1 to 17
// ============================================================
const TZ = "Asia/Kolkata";
const ADMIN_PASS = "admin123"; // Is password ko apni pasand se badal sakte hain

// --------- POINT 1: GITHUB DIRECT MP3 UPLOAD (Admin se seedha audio/ folder mein) ---------
const GITHUB_OWNER  = "ss05012026-debug";
const GITHUB_REPO   = "Meditation-Attendance";
const GITHUB_BRANCH = "main";
const GITHUB_TOKEN  = "PASTE_YOUR_GITHUB_TOKEN_HERE"; // Fine-grained token (Contents: Read & Write)

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Meditation Tools")
    .addItem("Sabhi Zaroori Sheets Taiyar Karein", "setupAllSheets")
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
    "Data": ["ID","Name","Name_Hindi","Center","Mobile","Keypad","Photo_URL","Status"],
    "Preceptors": ["ID","Name","Name_Hindi","Centers","Mobile","Photo_URL","Status"],
    "Centers": ["Center_Name","Center_Code","District","Tehsil","Photo_URL","Status"],
    "Places": ["Center","Place_Name","Session_Types","Photo_URL","Status"],
    "Abhyasi_Sittings": ["Sitting_ID","Timestamp","Date","Center","Preceptor","Abhyasi_ID","Abhyasi_Name","Device_ID"],
    "Shanti_Sandesh": ["ID","Message","Author","Image_URL","Status"],
    "Audio_Literature": ["ID","Type","Title","Category","Audio_Or_Link","Message_Or_Keynote","Status"],
    "App_Settings": ["Key","Value","Updated_At"],
    "Photo_Pools": ["ID","Category","Photo_URL","Added_At","Status"],
    "App_Issues_Log": ["Issue_ID","Timestamp","Source","Category","Message","Preceptor","Center","Screen","Device_ID","Device_Info","Status"],
    "Incorrect_Data": ["Timestamp","Reason","Raw_Payload"]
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
  if (action === "ping") return jsonOut_({ status: "OK", time: new Date().toISOString() });
  return jsonOut_({ status: "OK", message: "Meditation Attendance API v41 Active" });
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) ? e.postData.contents : "{}");
    const action = body.action || "";

    // Public User App actions
    if (action === "init") return jsonOut_(getInitialData_());
    if (action === "submitAttendance") return jsonOut_(submitAttendance_(body.payload || {}));
    if (action === "submitSittings") return jsonOut_(submitSittings_(body.payload || {}));
    if (action === "reportIssue") return jsonOut_(reportIssue_(body.payload || {}));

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
  const sh = getOrCreateSheet_(name);
  const vals = sh.getDataRange().getValues();
  if (vals.length < 2) return [];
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
  const abhyasis = sheetToObjects_("Data")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => ({
      id: String(r.ID || "").trim(),
      name: String(r.Name || "").trim(),
      nameHi: String(r.Name_Hindi || "").trim(),
      center: String(r.Center || "").trim(),
      mobile: String(r.Mobile || "").trim(),
      keypad: String(r.Keypad || "").toLowerCase() === "yes" || r.Keypad === true,
      photo: String(r.Photo_URL || "").trim()
    }));

  const preceptors = sheetToObjects_("Preceptors")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => ({
      id: String(r.ID || "").trim(),
      name: String(r.Name || "").trim(),
      nameHi: String(r.Name_Hindi || "").trim(),
      centers: String(r.Centers || "").split(",").map(s => s.trim()).filter(Boolean),
      center: String(r.Centers || "").split(",")[0].trim(),
      mobile: String(r.Mobile || "").trim(),
      photo: String(r.Photo_URL || "").trim()
    }));

  const centers = sheetToObjects_("Centers")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => ({
      name: String(r.Center_Name || "").trim(),
      code: String(r.Center_Code || "").trim(),
      district: String(r.District || "").trim(),
      tehsil: String(r.Tehsil || "").trim(),
      photo: String(r.Photo_URL || "").trim()
    }));

  const places = sheetToObjects_("Places")
    .filter(r => String(r.Status || "Active").toLowerCase() !== "inactive")
    .map(r => ({
      center: String(r.Center || "").trim(),
      name: String(r.Place_Name || "").trim(),
      sessionTypes: String(r.Session_Types || "").split(",").map(s => s.trim()).filter(Boolean),
      photo: String(r.Photo_URL || "").trim()
    }));

  const shanti = sheetToObjects_("Shanti_Sandesh")
    .filter(r => String(r.Status || "Active").toLowerCase() === "active")
    .slice(-4)
    .map(r => ({
      id: String(r.ID || ""),
      message: String(r.Message || "").trim(),
      author: String(r.Author || "").trim(),
      image: String(r.Image_URL || "").trim()
    }));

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

  const settings = {};
  sheetToObjects_("App_Settings").forEach(r => {
    if (r.Key) settings[String(r.Key).trim()] = String(r.Value || "").trim();
  });

  const photoPools = { Preceptor: [], Abhyasi: [], Place: [] };
  sheetToObjects_("Photo_Pools")
    .filter(r => String(r.Status || "Active").toLowerCase() === "active")
    .forEach(r => {
      const cat = String(r.Category || "").trim();
      if (photoPools[cat] && r.Photo_URL) photoPools[cat].push(String(r.Photo_URL).trim());
    });

  // Compute lastByPlace & lastSittingByAbhyasi from recent responses
  const responses = sheetToObjects_("Form Responses").slice(-300);
  const lastByPlace = {};
  responses.forEach(r => {
    const key = (String(r.Center || "").trim() + "::" + String(r.Meditation_Place || "").trim()).toLowerCase();
    if (key !== "::") {
      lastByPlace[key] = {
        date: String(r.Date || ""),
        total: Number(r.Total_Participants || 0),
        volunteer: String(r.Volunteer_Name || "").trim(),
        preceptor: String(r.Preceptor || "").trim()
      };
    }
  });

  const sittings = sheetToObjects_("Abhyasi_Sittings").slice(-500);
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
    lastByPlace,
    lastSittingByAbhyasi
  };
}

function submitAttendance_(p) {
  const sh = getOrCreateSheet_("Form Responses");
  const entryId = String(p.entryId || ("ENT_" + Date.now()));
  const existingIds = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().map(String) : [];
  if (existingIds.indexOf(entryId) !== -1) {
    return { status: "DUPLICATE", message: "Entry pehle se save hai." };
  }
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm:ss a");
  sh.appendRow([
    entryId, ts, p.sessionType || "", p.dateDisplay || p.dateIso || "", p.sessionTime || "",
    p.center || "", p.centerCode || "", p.district || "", p.tehsil || "", p.village || "",
    p.meditationPlace || "", p.preceptor || "",
    p.coordinatorName || "", p.coordinatorId || "", p.coordinatorMobile || "",
    p.volunteerName || "", p.volunteerId || "", p.volunteerMobile || "",
    Number(p.totalParticipants || 0), p.day1 || "", p.day2 || "", p.day3 || "",
    (p.presentList || []).join(", "), (p.newAbhyasis || []).join(", "),
    (p.photoLinks || []).join(", "), p.deviceId || "", p.deviceInfo || ""
  ]);
  return { status: "SUCCESS", entryId: entryId, message: "Attendance safaltapoorvak save ho gayi!" };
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

// --------- POINT 5: USER ISSUE TRACKER ---------
function reportIssue_(p) {
  const sh = getOrCreateSheet_("App_Issues_Log");
  const id = "ISS_" + Date.now();
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm:ss a");
  sh.appendRow([
    id, ts, p.source || "User", p.category || "General", String(p.message || "").substring(0, 500),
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

// --------- POINT 7: SAVE DUE / SITTING BANNERS ---------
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

// --------- POINT 13: EXTRA AI PHOTO POOL & INDIVIDUAL PHOTO UPDATE ---------
function adminSavePhotoPool_(category, photoData) {
  const sh = getOrCreateSheet_("Photo_Pools");
  const ts = Utilities.formatDate(new Date(), TZ, "dd-MM-yyyy hh:mm a");
  sh.appendRow(["POOL_" + Date.now(), category, photoData, ts, "Active"]);
  return { status: "OK", message: category + " Pool mein nayi photo add ho gayi!" };
}

function adminUpdateEntityPhoto_(entityType, nameOrId, photoData) {
  let sheetName = "Preceptors", matchCol = 1, photoCol = 6;
  if (entityType === "Abhyasi") { sheetName = "Data"; matchCol = 1; photoCol = 7; }
  else if (entityType === "Place") { sheetName = "Places"; matchCol = 2; photoCol = 4; }
  else if (entityType === "Preceptor") { sheetName = "Preceptors"; matchCol = 2; photoCol = 6; }

  const sh = getOrCreateSheet_(sheetName);
  const vals = sh.getDataRange().getValues();
  const target = String(nameOrId || "").trim().toLowerCase();
  for (let i = 1; i < vals.length; i++) {
    const c1 = String(vals[i][0] || "").trim().toLowerCase();
    const c2 = String(vals[i][1] || "").trim().toLowerCase();
    if (c1 === target || c2 === target) {
      sh.getRange(i + 1, photoCol).setValue(photoData);
      return { status: "OK", message: entityType + " ki photo update ho gayi!" };
    }
  }
  return { status: "ERROR", message: entityType + " list mein nahi mila." };
}

function adminSaveCenter_(item) {
  const sh = getOrCreateSheet_("Centers");
  sh.appendRow([item.name || "", item.code || "", item.district || "", item.tehsil || "", item.photo || "", "Active"]);
  return { status: "OK", message: "Center save ho gaya!" };
}

function adminSavePlace_(item) {
  const sh = getOrCreateSheet_("Places");
  sh.appendRow([item.center || "", item.name || "", (item.sessionTypes || []).join(", "), item.photo || "", "Active"]);
  return { status: "OK", message: "Meditation Place save ho gaya!" };
}

function adminSavePreceptor_(item) {
  const sh = getOrCreateSheet_("Preceptors");
  sh.appendRow([item.id || "", item.name || "", item.nameHi || "", item.centers || "", item.mobile || "", item.photo || "", "Active"]);
  return { status: "OK", message: "Preceptor save ho gaya!" };
}

function adminSaveAbhyasi_(item) {
  const sh = getOrCreateSheet_("Data");
  sh.appendRow([item.id || "", item.name || "", item.nameHi || "", item.center || "", item.mobile || "", item.keypad ? "Yes" : "No", item.photo || "", "Active"]);
  return { status: "OK", message: "Abhyasi save ho gaya!" };
}

function adminSaveShanti_(item) {
  const sh = getOrCreateSheet_("Shanti_Sandesh");
  sh.appendRow(["SH_" + Date.now(), item.message || "", item.author || "Sahaj Marg Vichar", item.image || "", "Active"]);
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
