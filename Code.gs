/**
 * FRONTLINE MODEL SCIENCE & TECHNOLOGY COLLEGE
 * Fresh Google Apps Script backend.
 *
 * SETUP:
 * 1. Paste this entire file into Code.gs in a NEW Apps Script project.
 * 2. Run setupSystem() once and approve Sheets + Drive permissions.
 * 3. Open the execution log and copy the temporary admin password.
 * 4. Deploy as Web app: Execute as Me; Who has access: Anyone.
 * 5. Put the deployed /exec URL in the API_URL constant in index.html.
 *
 * No passwords or API keys are stored in the public website.
 */

const APP = {
  title: "Frontline Model Science & Technology College",
  databaseName: "Frontline College Website Database",
  galleryFolder: "Frontline College Website Gallery",
  sessionSeconds: 21600,
  sheets: {
    Settings: ["key", "value"],
    Content: ["key", "value"],
    Gallery: ["id", "createdAt", "url", "title", "description"],
    Admissions: ["id", "createdAt", "parentName", "studentName", "classApplying", "phone", "email", "message", "status"],
    Enquiries: ["id", "createdAt", "name", "phone", "email", "subject", "message", "status"],
    News: ["id", "createdAt", "title", "date", "body", "imageUrl"],
    Events: ["id", "createdAt", "title", "date", "time", "venue", "description"],
    Chats: ["id", "createdAt", "visitor", "message", "reply"]
  }
};

/** Run manually once from the Apps Script editor. */
function setupSystem() {
  const props = PropertiesService.getScriptProperties();
  let dbId = props.getProperty("FRONTLINE_DB_ID");
  let db;

  if (dbId) {
    try { db = SpreadsheetApp.openById(dbId); } catch (e) { db = null; }
  }
  if (!db) {
    db = SpreadsheetApp.create(APP.databaseName);
    props.setProperty("FRONTLINE_DB_ID", db.getId());
  }

  Object.keys(APP.sheets).forEach(function(name) {
    let sheet = db.getSheetByName(name);
    if (!sheet) sheet = db.insertSheet(name);
    if (sheet.getLastRow() === 0) sheet.appendRow(APP.sheets[name]);
  });

  let folderId = props.getProperty("FRONTLINE_GALLERY_FOLDER_ID");
  let folder;
  if (folderId) {
    try { folder = DriveApp.getFolderById(folderId); folder.getName(); } catch (e) { folder = null; }
  }
  if (!folder) {
    folder = DriveApp.createFolder(APP.galleryFolder);
    props.setProperty("FRONTLINE_GALLERY_FOLDER_ID", folder.getId());
  }

  seedKeyValue_("Settings", {
    schoolName: APP.title,
    phone: "",
    whatsapp: "",
    email: "",
    address: "",
    motto: "Knowledge for Service and Self-Reliance"
  });
  seedKeyValue_("Content", {
    heroTitle: "Building Bright Minds for a Greater Future",
    heroText: "A supportive learning community where curiosity, character and innovation prepare students for tomorrow.",
    aboutText: "Frontline Model Science & Technology College is committed to academic excellence, practical learning and responsible leadership.",
    principalMessage: "",
    admissionsText: "Contact the school to learn about admission requirements and availability."
  });

  let password = props.getProperty("FRONTLINE_ADMIN_PASSWORD");
  if (!password) {
    password = "FL-" + Utilities.getUuid().replace(/-/g, "").slice(0, 12) + "!";
    props.setProperty("FRONTLINE_ADMIN_PASSWORD", password);
    Logger.log("TEMPORARY ADMIN PASSWORD (copy it now): " + password);
  }

  Logger.log("SETUP COMPLETE");
  Logger.log("Spreadsheet: " + db.getUrl());
  Logger.log("Gallery folder: " + folder.getUrl());
  Logger.log("If this is the first setup, copy the temporary admin password printed above.");
}

/** Public health check and public website data. */
function doGet(e) {
  const action = e && e.parameter && e.parameter.action;
  if (action === "health") {
    return json_({ success: true, message: "Frontline backend is running." });
  }
  return json_({ success: true, data: publicData_() });
}

/** All website writes and admin actions use this endpoint. */
function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) throw new Error("Empty request.");
    const req = JSON.parse(e.postData.contents);
    const action = String(req.action || "");
    const data = req.data || {};
    let result;

    switch (action) {
      case "adminLogin":
        result = adminLogin_(data);
        break;
      case "adminLogout":
        requireAdmin_(data.token);
        CacheService.getScriptCache().remove("FL_SESSION_" + data.token);
        result = { message: "Signed out." };
        break;
      case "getAdminData":
        requireAdmin_(data.token);
        result = adminData_();
        break;
      case "saveContent":
        requireAdmin_(data.token);
        saveMap_("Content", data.content || {});
        saveMap_("Settings", data.settings || {});
        result = { message: "Website content saved." };
        break;
      case "saveSettings":
        requireAdmin_(data.token);
        saveMap_("Settings", data.settings || {});
        result = { message: "Settings saved." };
        break;
      case "changeAdminPassword":
        requireAdmin_(data.token);
        result = changeAdminPassword_(data);
        break;
      case "uploadGalleryImage":
        requireAdmin_(data.token);
        result = uploadImage_(data);
        break;
      case "saveGalleryItem":
        requireAdmin_(data.token);
        result = saveGallery_(data);
        break;
      case "deleteGalleryItem":
        requireAdmin_(data.token);
        deleteById_("Gallery", data.id);
        result = { message: "Gallery item deleted." };
        break;
      case "submitAdmission":
        result = appendRecord_("Admissions", data, ["parentName","studentName","classApplying","phone","email","message"]);
        break;
      case "submitEnquiry":
        result = appendRecord_("Enquiries", data, ["name","phone","email","subject","message"]);
        break;
      case "saveNews":
        requireAdmin_(data.token);
        result = appendRecord_("News", data, ["title","date","body","imageUrl"]);
        break;
      case "deleteNews":
        requireAdmin_(data.token);
        deleteById_("News", data.id);
        result = { message: "News item deleted." };
        break;
      case "saveEvent":
        requireAdmin_(data.token);
        result = appendRecord_("Events", data, ["title","date","time","venue","description"]);
        break;
      case "deleteEvent":
        requireAdmin_(data.token);
        deleteById_("Events", data.id);
        result = { message: "Event deleted." };
        break;
      case "saveChatMessage":
        result = appendRecord_("Chats", data, ["visitor","message","reply"]);
        break;
      default:
        throw new Error("Unsupported action: " + action);
    }

    return json_({ success: true, data: result || {} });
  } catch (err) {
    return json_({ success: false, error: err && err.message ? err.message : String(err) });
  }
}

function adminLogin_(data) {
  const supplied = String(data.password || "");
  const saved = PropertiesService.getScriptProperties().getProperty("FRONTLINE_ADMIN_PASSWORD");
  if (!saved) throw new Error("Admin password is not configured. Run setupSystem() in Apps Script.");
  if (!supplied || !constantTimeEqual_(supplied, saved)) throw new Error("Incorrect administrator password.");
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put("FL_SESSION_" + token, "admin", APP.sessionSeconds);
  return { token: token, expiresIn: APP.sessionSeconds };
}

function requireAdmin_(token) {
  if (!token || CacheService.getScriptCache().get("FL_SESSION_" + token) !== "admin") {
    throw new Error("Your admin session has expired. Please sign in again.");
  }
}

function constantTimeEqual_(a, b) {
  if (a.length !== b.length) return false;
  let diff = 0;
  for (let i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

function publicData_() {
  const settings = readMap_("Settings");
  const content = readMap_("Content");
  return {
    settings: settings,
    content: content,
    gallery: readRecords_("Gallery").reverse(),
    news: readRecords_("News").reverse(),
    events: readRecords_("Events").reverse()
  };
}

function adminData_() {
  const data = publicData_();
  data.admissions = readRecords_("Admissions").reverse();
  data.enquiries = readRecords_("Enquiries").reverse();
  data.chats = readRecords_("Chats").reverse();
  return data;
}

function uploadImage_(data) {
  if (!data.base64) throw new Error("No image data was received.");
  const mime = String(data.mimeType || "image/jpeg").toLowerCase();
  const allowed = ["image/jpeg", "image/png", "image/webp"];
  if (allowed.indexOf(mime) < 0) throw new Error("Use a JPG, PNG or WEBP image.");
  const base64 = String(data.base64).replace(/^data:image\/[a-z0-9.+-]+;base64,/i, "").replace(/\s/g, "");
  const bytes = Utilities.base64Decode(base64);
  if (!bytes.length) throw new Error("The selected image is empty.");
  if (bytes.length > 5 * 1024 * 1024) throw new Error("Image exceeds the 5 MB limit. Choose a smaller image.");
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty("FRONTLINE_GALLERY_FOLDER_ID");
  if (!folderId) throw new Error("Gallery folder is missing. Run setupSystem() again.");
  const folder = DriveApp.getFolderById(folderId);
  const safeName = String(data.fileName || ("school-photo-" + Date.now())).replace(/[^a-zA-Z0-9._-]/g, "_").slice(0, 100);
  const file = folder.createFile(Utilities.newBlob(bytes, mime, safeName));
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { url: "https://drive.google.com/thumbnail?id=" + file.getId() + "&sz=w1600", fileId: file.getId() };
}

function saveGallery_(data) {
  if (!data.url) throw new Error("Image URL is missing.");
  return appendRecord_("Gallery", data, ["url","title","description"]);
}

function appendRecord_(sheetName, data, fields) {
  const sheet = sheet_(sheetName);
  const id = String(data.id || Utilities.getUuid());
  const createdAt = new Date().toISOString();
  const row = [id, createdAt].concat(fields.map(function(k) { return data[k] == null ? "" : data[k]; }));
  sheet.appendRow(row);
  return { id: id, createdAt: createdAt };
}

function deleteById_(sheetName, id) {
  if (!id) throw new Error("Record ID is missing.");
  const sheet = sheet_(sheetName);
  const values = sheet.getDataRange().getValues();
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return;
    }
  }
  throw new Error("Record was not found.");
}

function readRecords_(sheetName) {
  const values = sheet_(sheetName).getDataRange().getValues();
  if (values.length < 2) return [];
  const headers = values[0];
  return values.slice(1).filter(function(row) { return row[0] !== ""; }).map(function(row) {
    const item = {};
    headers.forEach(function(h, i) { item[h] = row[i]; });
    return item;
  });
}

function readMap_(sheetName) {
  const values = sheet_(sheetName).getDataRange().getValues();
  const out = {};
  values.slice(1).forEach(function(row) { if (row[0]) out[String(row[0])] = row[1]; });
  return out;
}

function saveMap_(sheetName, map) {
  Object.keys(map).forEach(function(key) {
    if (key === "adminPassword" || key === "token") return;
    const sheet = sheet_(sheetName);
    const values = sheet.getDataRange().getValues();
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][0]) === key) {
        sheet.getRange(i + 1, 2).setValue(map[key]);
        return;
      }
    }
    sheet.appendRow([key, map[key]]);
  });
}

function seedKeyValue_(sheetName, defaults) {
  const existing = readMap_(sheetName);
  const missing = {};
  Object.keys(defaults).forEach(function(k) { if (!(k in existing)) missing[k] = defaults[k]; });
  saveMap_(sheetName, missing);
}

function sheet_(name) {
  const id = PropertiesService.getScriptProperties().getProperty("FRONTLINE_DB_ID");
  if (!id) throw new Error("Database is not set up. Run setupSystem() first.");
  const sheet = SpreadsheetApp.openById(id).getSheetByName(name);
  if (!sheet) throw new Error("Missing database tab: " + name + ". Run setupSystem() again.");
  return sheet;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function changeAdminPassword_(data) {
  const password = String(data.newPassword || "");
  if (password.length < 12) throw new Error("Choose a password with at least 12 characters.");
  PropertiesService.getScriptProperties().setProperty("FRONTLINE_ADMIN_PASSWORD", password);
  return { message: "Administrator password changed. Sign in again with the new password." };
}
