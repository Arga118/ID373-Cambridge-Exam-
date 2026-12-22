const DEFAULT_SHEET_ID = "1YKc0SARfphllxa8-oNby-pJ0_3hZfTlTla0Liy-Uqns";

const SHEET_NAMES = [
  "Teachers",
  "Candidates",
  "ExamData",
  "SeatPlan",
  "Speaking",
  "Dispatches",
  "Guidelines",
  "Config",
  "Dashboard"
];

/**
 * Returns the globally saved Sheet ID (falls back to the default May–June 2027 sheet).
 */
function apiGetDefaultSheetId() {
  const props = PropertiesService.getScriptProperties();
  return props.getProperty("ACTIVE_SHEET_ID") || DEFAULT_SHEET_ID;
}

/**
 * Updates the global Sheet ID across all browsers/devices when changed in the UI.
 */
function apiSetDefaultSheetId(newSheetId, authCtx) {
  const cleanId = String(newSheetId || "").trim();
  if (!cleanId) return apiGetDefaultSheetId();

  const ss = SpreadsheetApp.openById(apiGetDefaultSheetId());
  requireAuthorizedUser_(ss, authCtx, true);

  const props = PropertiesService.getScriptProperties();
  props.setProperty("ACTIVE_SHEET_ID", cleanId);
  return cleanId;
}

const SERIES_LIST_PROP = "EXAM_SERIES_LIST_V1";

function sanitizeSeriesList_(rawList) {
  const defaultId = apiGetDefaultSheetId();
  const out = [];
  const seen = {};
  (Array.isArray(rawList) ? rawList : []).forEach(function (s) {
    if (!s || typeof s !== "object") return;
    const name = String(s.name || "").trim();
    if (!name) return;
    const id = String(s.id || name.toUpperCase().replace(/[^A-Z0-9]+/g, "_")).trim();
    if (!id || seen[id]) return;
    seen[id] = true;
    const sheetId = String(s.sheetId || "").trim();
    const sheetUrl = sheetId
      ? (String(s.sheetUrl || "").trim() || ("https://docs.google.com/spreadsheets/d/" + sheetId))
      : "";
    out.push({ id: id, name: name, sheetId: sheetId, sheetUrl: sheetUrl });
  });
  if (out.length === 0) {
    out.push({
      id: "MAY_JUNE_2027",
      name: "May–June 2027",
      sheetId: defaultId,
      sheetUrl: "https://docs.google.com/spreadsheets/d/" + defaultId
    });
  }
  return out;
}

function saveSeriesListInternal_(rawList) {
  const clean = sanitizeSeriesList_(rawList);
  const props = PropertiesService.getScriptProperties();
  props.setProperty(SERIES_LIST_PROP, JSON.stringify(clean));
  return clean;
}

/**
 * Returns the globally saved list of exam periods (accessible on the post-login period picker).
 */
function apiGetSeriesList() {
  const props = PropertiesService.getScriptProperties();
  const raw = props.getProperty(SERIES_LIST_PROP);
  if (raw) {
    try {
      const parsed = JSON.parse(raw);
      if (Array.isArray(parsed) && parsed.length > 0) {
        return sanitizeSeriesList_(parsed);
      }
    } catch (e) {}
  }
  const defaultId = apiGetDefaultSheetId();
  return [
    {
      id: "MAY_JUNE_2027",
      name: "May–June 2027",
      sheetId: defaultId,
      sheetUrl: "https://docs.google.com/spreadsheets/d/" + defaultId
    }
  ];
}

/**
 * Admin-only: saves the global exam period list across all browsers/devices.
 */
function apiSaveSeriesList(seriesList, authCtx) {
  const baseSs = SpreadsheetApp.openById(apiGetDefaultSheetId());
  requireAuthorizedUser_(baseSs, authCtx, true);
  return saveSeriesListInternal_(seriesList);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Supports both:
 *  - JSON REST API (?action=ping|getDefaultSheetId|getSeriesList|pull) for GitHub Pages
 *  - HtmlService UI when opened directly without ?action=
 */
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : "";
  if (action) {
    try {
      if (action === "ping") {
        return jsonResponse_({ ok: true, status: "connected", defaultSheetId: apiGetDefaultSheetId() });
      }
      if (action === "getDefaultSheetId") {
        return jsonResponse_({ ok: true, sheetId: apiGetDefaultSheetId() });
      }
      if (action === "getSeriesList") {
        return jsonResponse_({ ok: true, seriesList: apiGetSeriesList() });
      }
      if (action === "pull") {
        const sheetId = String(e.parameter.sheetId || apiGetDefaultSheetId()).trim();
        return jsonResponse_(apiPullAllPeriodData(sheetId, { role: "INVIGILATOR" }));
      }
      return jsonResponse_({ ok: false, message: "Unknown action: " + action });
    } catch (err) {
      return jsonResponse_({ ok: false, message: err && err.message ? err.message : String(err) });
    }
  }

  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Cambridge Exam Manager — Centre ID373")
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag("viewport", "width=device-width, initial-scale=1.0");
}

/**
 * JSON POST API endpoint for GitHub Pages frontend.
 * Expects Content-Type: text/plain;charset=utf-8 (avoids CORS preflight OPTIONS failure).
 */
function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = String(body.action || "").trim();

    if (action === "ping") {
      return jsonResponse_({ ok: true, status: "connected", defaultSheetId: apiGetDefaultSheetId() });
    }
    if (action === "verifyAdminPassword") {
      return jsonResponse_(apiVerifyAdminPassword(body.password));
    }
    if (action === "verifyTeacherLogin") {
      return jsonResponse_(apiVerifyTeacherLogin(body.email, body.sheetId, body.password));
    }
    if (action === "getDefaultSheetId") {
      return jsonResponse_({ ok: true, sheetId: apiGetDefaultSheetId() });
    }
    if (action === "setDefaultSheetId") {
      return jsonResponse_({ ok: true, sheetId: apiSetDefaultSheetId(body.sheetId, body.authCtx) });
    }
    if (action === "getSeriesList") {
      return jsonResponse_({ ok: true, seriesList: apiGetSeriesList() });
    }
    if (action === "saveSeriesList") {
      return jsonResponse_({ ok: true, seriesList: apiSaveSeriesList(body.seriesList, body.authCtx) });
    }
    if (action === "pull") {
      return jsonResponse_(apiPullAllPeriodData(body.sheetId, body.authCtx));
    }
    if (action === "push") {
      const ok = apiPushAllPeriodData(body.sheetId, body.payload, body.authCtx);
      return jsonResponse_({ ok: Boolean(ok) });
    }
    if (action === "syncTeachers") {
      const ok = apiSyncTeachersSheet(body.sheetId, body.accounts, body.authCtx);
      return jsonResponse_({ ok: Boolean(ok) });
    }
    if (action === "createSeries") {
      const created = apiCreateSeriesSpreadsheet(body.seriesName, body.payload, body.authCtx);
      return jsonResponse_(Object.assign({ ok: true }, created));
    }

    return jsonResponse_({ ok: false, message: "Unknown action: " + action });
  } catch (err) {
    return jsonResponse_({ ok: false, message: err && err.message ? err.message : String(err) });
  }
}

function apiGetActiveUserEmail() {
  try {
    return Session.getActiveUser().getEmail() || "";
  } catch (e) {
    return "";
  }
}

const ADMIN_PASSWORD_HASH_PROP = "ADMIN_PASSWORD_HASH";
const DEFAULT_ADMIN_PASSWORD = "admin373";

function hashPassword_(plain) {
  const raw = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(plain || ""),
    Utilities.Charset.UTF_8
  );
  return raw.map(function (b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function getExpectedAdminPasswordHash_() {
  const props = PropertiesService.getScriptProperties();
  const plainOverride = props.getProperty("ADMIN_PASSWORD");
  if (plainOverride) {
    return hashPassword_(plainOverride);
  }
  const savedHash = props.getProperty(ADMIN_PASSWORD_HASH_PROP);
  if (savedHash) return savedHash;
  return hashPassword_(DEFAULT_ADMIN_PASSWORD);
}

/**
 * Admin-only: update Admin login password stored as SHA-256 hash in Script Properties.
 */
function apiSetAdminPassword(newPassword, authCtx) {
  const baseSs = SpreadsheetApp.openById(apiGetDefaultSheetId());
  requireAuthorizedUser_(baseSs, authCtx, true);
  const clean = String(newPassword || "").trim();
  if (clean.length < 4) {
    throw new Error("Admin password must be at least 4 characters.");
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperty(ADMIN_PASSWORD_HASH_PROP, hashPassword_(clean));
  props.deleteProperty("ADMIN_PASSWORD");
  return { ok: true };
}

/**
 * Password-only Admin login (no email required).
 */
function apiVerifyAdminPassword(passwordInput) {
  const provided = String(passwordInput || "");
  if (!provided) {
    return { ok: false, message: "Please enter the Admin password." };
  }
  if (hashPassword_(provided) !== getExpectedAdminPasswordHash_()) {
    return { ok: false, message: "Incorrect Admin password. Please try again." };
  }
  return {
    ok: true,
    user: {
      name: "Exams Officer (Admin)",
      email: "",
      role: "ADMIN"
    }
  };
}

/**
 * Validates login using an email registered in the Teachers sheet.
 * - Invigilator: no password required.
 * - Admin: password required (verified against Script Properties hash).
 */
function apiVerifyTeacherLogin(emailInput, sheetId, passwordInput) {
  const targetSheetId = sheetId || apiGetDefaultSheetId();
  const ss = SpreadsheetApp.openById(targetSheetId);
  const sh = ss.getSheetByName("Teachers");

  if (!sh || sh.getLastRow() < 2) {
    return { ok: false, message: "Teachers sheet is not available." };
  }

  const targetEmail = String(emailInput || "").trim().toLowerCase();
  if (!targetEmail) {
    return { ok: false, message: "Please enter an email address." };
  }

  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    const name = String(data[i][0] || "").trim();
    const email = String(data[i][1] || "").trim().toLowerCase();
    const role = String(data[i][2] || "INVIGILATOR").trim().toUpperCase();

    if (email && email === targetEmail) {
      const normalizedRole = role === "ADMIN" ? "ADMIN" : "INVIGILATOR";
      const displayName = name || email.split("@")[0];

      // Invigilator enters directly without password
      if (normalizedRole !== "ADMIN") {
        return {
          ok: true,
          user: { name: displayName, email: email, role: "INVIGILATOR" }
        };
      }

      // Admin requires password
      const provided = String(passwordInput || "");
      if (!provided) {
        return {
          ok: false,
          requirePassword: true,
          role: "ADMIN",
          name: displayName,
          message: "Admin account detected. Enter the Admin password to continue."
        };
      }

      if (hashPassword_(provided) !== getExpectedAdminPasswordHash_()) {
        return {
          ok: false,
          requirePassword: true,
          role: "ADMIN",
          name: displayName,
          message: "Incorrect Admin password. Please try again."
        };
      }

      return {
        ok: true,
        user: { name: displayName, email: email, role: "ADMIN" }
      };
    }
  }

  return { ok: false, message: "Email is not registered in Teachers." };
}

/**
 * Server-side authorization check against the Teachers sheet.
 * Allows the action only if authCtx.email exists in Teachers (or if Teachers is still empty during initial setup).
 */
function requireAuthorizedUser_(ss, authCtx, requireAdmin) {
  // Password-verified Admin session (no email required)
  if (authCtx && authCtx.adminPassword && hashPassword_(authCtx.adminPassword) === getExpectedAdminPasswordHash_()) {
    return { email: String(authCtx.email || "admin").trim().toLowerCase(), role: "ADMIN" };
  }

  // Read-only Invigilator session (no email required)
  if (!requireAdmin && authCtx && String(authCtx.role || "").toUpperCase() === "INVIGILATOR") {
    return { email: String(authCtx.email || "invigilator").trim().toLowerCase(), role: "INVIGILATOR" };
  }

  const sh = ss.getSheetByName("Teachers");
  if (!sh || sh.getLastRow() < 2) {
    return { email: "", role: "ADMIN" };
  }

  let callerEmail = "";
  try {
    callerEmail = String(Session.getActiveUser().getEmail() || "").trim().toLowerCase();
  } catch (e) {}

  if (!callerEmail && authCtx && authCtx.email) {
    callerEmail = String(authCtx.email || "").trim().toLowerCase();
  }

  if (!callerEmail) {
    throw new Error("Unauthorized: sign in with a registered Google account.");
  }

  const data = sh.getRange(2, 1, sh.getLastRow() - 1, 3).getDisplayValues();
  for (let i = 0; i < data.length; i++) {
    const email = String(data[i][1] || "").trim().toLowerCase();
    const role = String(data[i][2] || "INVIGILATOR").trim().toUpperCase();
    if (email && email === callerEmail) {
      if (requireAdmin && role !== "ADMIN") {
        throw new Error("Forbidden: Admin role required for this action.");
      }
      return { email: email, role: role };
    }
  }

  throw new Error("Unauthorized: email " + callerEmail + " is not registered in Teachers.");
}

/**
 * Ensures all required sheet tabs exist in the target spreadsheet.
 */
function ensureSheets_(ss) {
  SHEET_NAMES.forEach(function (name) {
    if (!ss.getSheetByName(name)) {
      ss.insertSheet(name);
    }
  });
}

/**
 * Reads a sheet safely using display values so google.script.run never fails on Date objects.
 */
function readDisplayRows_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1 || sh.getLastColumn() < 1) return [];
  return sh.getDataRange().getDisplayValues();
}

/**
 * Primary pull endpoint matching Index.html (returns structured, JSON-safe objects).
 */
function apiPullAllPeriodData(sheetId, authCtx) {
  const targetSheetId = sheetId || apiGetDefaultSheetId();
  const ss = SpreadsheetApp.openById(targetSheetId);
  const tz = ss.getSpreadsheetTimeZone();

  if (authCtx && authCtx.email) {
    requireAuthorizedUser_(ss, authCtx, false);
  }

  // Teachers -> registeredAccounts
  const teacherRows = readDisplayRows_(ss, "Teachers");
  const registeredAccounts = [];
  for (let i = 1; i < teacherRows.length; i++) {
    const name = String(teacherRows[i][0] || "").trim();
    const email = String(teacherRows[i][1] || "").trim().toLowerCase();
    const role = String(teacherRows[i][2] || "INVIGILATOR").trim().toUpperCase();
    if (email) {
      registeredAccounts.push({
        name: name || email.split("@")[0],
        email: email,
        role: role === "ADMIN" ? "ADMIN" : "INVIGILATOR"
      });
    }
  }

  // Candidates -> structured candidate objects (supports both 11-col legacy and 20-col full profile)
  const candRows = readDisplayRows_(ss, "Candidates");
  const candidates = [];
  for (let i = 1; i < candRows.length; i++) {
    const r = candRows[i];
    const candNo = String(r[0] || "").trim();
    const name = String(r[1] || "").replace(/\s*,\s*/g, " ").trim();
    if (!candNo && !name) continue;
    candidates.push({
      candNo: candNo,
      name: name,
      examType: String(r[2] || "IGCSE").trim(),
      subjects: {
        Math: String(r[3] || "None").trim() || "None",
        ESL: String(r[4] || "None").trim() || "None",
        Bio: String(r[5] || "None").trim() || "None",
        Sci: String(r[6] || "None").trim() || "None",
        Phy: String(r[7] || "None").trim() || "None",
        Chem: String(r[8] || "None").trim() || "None",
        Eco: String(r[9] || "None").trim() || "None",
        BS: String(r[10] || "None").trim() || "None"
      },
      uci: String(r[11] || "").trim(),
      nid: String(r[12] || "").trim(),
      uln: String(r[13] || "").trim(),
      gender: String(r[14] || "Male").trim() || "Male",
      dob: String(r[15] || "").trim(),
      prevCentreNo: String(r[16] || "").trim(),
      prevCandNo: String(r[17] || "").trim(),
      firstLangEnglish: String(r[18] || "No").trim() || "No",
      schoolPrivate: String(r[19] || "School").trim() || "School"
    });
  }

  // ExamData -> exams
  const examRows = readDisplayRows_(ss, "ExamData");
  const exams = [];
  for (let i = 1; i < examRows.length; i++) {
    const r = examRows[i];
    const code = String(r[3] || "").trim();
    const subject = String(r[4] || "").trim();
    if (!code && !subject) continue;

    let meta = {};
    try {
      meta = JSON.parse(String(r[15] || "{}"));
    } catch (e) {
      meta = {};
    }

    const rawDate = String(r[7] || "").trim();
    const safeDate = (rawDate === "AM" || rawDate === "PM" || rawDate === "TBA") ? "" : rawDate;

    exams.push({
      id: Number(r[0]) || i,
      level: String(r[1] || "IGCSE").trim(),
      tier: String(r[2] || "All").trim(),
      code: code,
      subject: subject,
      subjectKey: String(r[5] || "").trim(),
      component: String(r[6] || "").trim(),
      date: safeDate,
      dateLabel: String(r[8] || safeDate).trim(),
      session: String(r[9] || "AM").trim().toUpperCase() === "PM" ? "PM" : "AM",
      duration: String(r[10] || "").trim(),
      start: String(r[11] || "").trim(),
      end: String(r[12] || "").trim() || computeEndTime_(r[11], String(r[10] || ""), tz),
      take: String(r[13] || "TRUE").trim().toUpperCase() !== "FALSE",
      fullSupv: String(r[14] || "N").trim().toUpperCase() === "Y" ? "Y" : "N",
      room: String(meta.room || "Exam Hall A").trim(),
      invigilator: String(meta.invigilator || "").trim()
    });
  }

  // SeatPlan -> seatAssignments
  const seatRows = readDisplayRows_(ss, "SeatPlan");
  const seatAssignments = {};
  for (let i = 1; i < seatRows.length; i++) {
    const key = String(seatRows[i][0] || "").trim();
    if (!key || key.startsWith("__")) continue;
    try {
      const parsed = JSON.parse(String(seatRows[i][1] || "[]"));
      if (Array.isArray(parsed)) {
        seatAssignments[key] = parsed;
      }
    } catch (e) {}
  }

  // Speaking -> speakingSlots
  const speakingRows = readDisplayRows_(ss, "Speaking");
  const speakingSlots = [];
  for (let i = 1; i < speakingRows.length; i++) {
    const r = speakingRows[i];
    if (!r[0] && !r[1]) continue;
    speakingSlots.push({
      candNo: String(r[0] || "").trim(),
      name: String(r[1] || "").trim(),
      code: String(r[2] || "0511/32").trim(),
      group: String(r[3] || "Group 1").trim(),
      date: String(r[4] || "").trim(),
      start: String(r[5] || "").trim(),
      end: String(r[6] || "").trim(),
      room: String(r[7] || "Speaking Room 1").trim(),
      examiner: String(r[8] || "").trim(),
      status: String(r[9] || "Scheduled").trim()
    });
  }

  // Dispatches -> dispatches
  const dispatchRows = readDisplayRows_(ss, "Dispatches");
  const dispatches = [];
  for (let i = 1; i < dispatchRows.length; i++) {
    const r = dispatchRows[i];
    if (!r[2] && !r[3]) continue;
    dispatches.push({
      date: String(r[0] || "").trim(),
      courier: String(r[1] || "DHL Express").trim(),
      waybill: String(r[2] || "").trim(),
      codes: String(r[3] || "").trim(),
      notes: String(r[4] || "").trim(),
      proof: String(r[5] || "").trim()
    });
  }

  // Guidelines -> guidelines
  const guideRows = readDisplayRows_(ss, "Guidelines");
  const guidelines = [];
  for (let i = 1; i < guideRows.length; i++) {
    const r = guideRows[i];
    if (!r[2]) continue;
    guidelines.push({
      id: String(r[0] || ("G-" + i)).trim(),
      categoryId: String(r[1] || "CAT-HANDBOOK").trim(),
      title: String(r[2] || "").trim(),
      desc: String(r[3] || "").trim(),
      url: String(r[4] || "").trim(),
      uploadedAt: String(r[5] || "").trim()
    });
  }

  // Config -> key/value JSON settings
  const configRows = readDisplayRows_(ss, "Config");
  const configMap = {};
  for (let i = 1; i < configRows.length; i++) {
    const k = String(configRows[i][0] || "").trim();
    const v = String(configRows[i][1] || "");
    if (!k) continue;
    try {
      configMap[k] = JSON.parse(v);
    } catch (e) {
      configMap[k] = v;
    }
  }

  return {
    ok: true,
    sheetId: targetSheetId,
    registeredAccounts: registeredAccounts,
    candidates: candidates,
    exams: exams,
    seatAssignments: seatAssignments,
    speakingSlots: speakingSlots,
    dispatches: dispatches,
    guidelines: guidelines,
    guidelineCategories: Array.isArray(configMap.guidelineCategories) ? configMap.guidelineCategories : [],
    subjectColors: (configMap.subjectColors && typeof configMap.subjectColors === "object") ? configMap.subjectColors : null,
    customHolidays: (configMap.customHolidays && typeof configMap.customHolidays === "object") ? configMap.customHolidays : null,
    schoolLogo: typeof configMap.schoolLogo === "string" ? configMap.schoolLogo : "",
    cambridgeLogo: typeof configMap.cambridgeLogo === "string" ? configMap.cambridgeLogo : ""
  };
}

function apiCreateSeriesSpreadsheet(seriesName, payload, authCtx) {
  const baseSs = SpreadsheetApp.openById(apiGetDefaultSheetId());
  requireAuthorizedUser_(baseSs, authCtx, true);

  const safeName = String(seriesName || "New_Series").replace(/[^a-zA-Z0-9_-]+/g, "_");
  const ss = SpreadsheetApp.create("Cambridge_ID373_" + safeName);
  const sheetId = ss.getId();
  const sheetUrl = ss.getUrl();
  ensureSheets_(ss);
  apiPushAllPeriodData(sheetId, payload || {}, authCtx);

  const cleanName = String(seriesName || "New Series").trim();
  const existing = apiGetSeriesList();
  const matchIdx = existing.findIndex(function (s) {
    return (s.sheetId && s.sheetId === sheetId) || s.name.toLowerCase() === cleanName.toLowerCase();
  });
  const newId = cleanName.toUpperCase().replace(/[^A-Z0-9]+/g, "_") + "_" + Date.now();
  if (matchIdx >= 0) {
    existing[matchIdx].sheetId = sheetId;
    existing[matchIdx].sheetUrl = sheetUrl;
  } else {
    existing.push({ id: newId, name: cleanName, sheetId: sheetId, sheetUrl: sheetUrl });
  }
  const updatedList = saveSeriesListInternal_(existing);
  return { sheetId: sheetId, sheetUrl: sheetUrl, seriesList: updatedList };
}

function apiSyncTeachersSheet(sheetId, accounts, authCtx) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = SpreadsheetApp.openById(sheetId || apiGetDefaultSheetId());
    requireAuthorizedUser_(ss, authCtx, true);

    let sh = ss.getSheetByName("Teachers");
    if (!sh) sh = ss.insertSheet("Teachers");
    sh.clearContents();

    const rows = [["Teacher Name", "Google Email", "Role"]];
    (accounts || []).forEach(function (a) {
      rows.push([
        a.name || a["Teacher Name"] || "",
        String(a.email || a["Google Email"] || "").trim().toLowerCase(),
        String(a.role || a["Role"] || "INVIGILATOR").trim().toUpperCase()
      ]);
    });

    sh.getRange(1, 1, rows.length, 3).setValues(rows);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Full two-way push of all period data to Google Sheets with LockService protection.
 */
function apiPushAllPeriodData(sheetId, payload, authCtx) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.openById(sheetId || apiGetDefaultSheetId());
    ensureSheets_(ss);
    requireAuthorizedUser_(ss, authCtx, true);

    const data = payload || {};

    // 1. Teachers
    if (Array.isArray(data.registeredAccounts) && data.registeredAccounts.length > 0) {
      const tSh = ss.getSheetByName("Teachers");
      const tRows = [["Teacher Name", "Google Email", "Role"]];
      data.registeredAccounts.forEach(function (a) {
        tRows.push([
          a.name || a["Teacher Name"] || "",
          String(a.email || a["Google Email"] || "").trim().toLowerCase(),
          String(a.role || a["Role"] || "INVIGILATOR").trim().toUpperCase()
        ]);
      });
      tSh.clearContents();
      tSh.getRange(1, 1, tRows.length, 3).setValues(tRows);
    }

    // 2. Candidates (columns A–K match legacy Dashboard layout; L–T store full Cambridge profile)
    if (Array.isArray(data.candidates)) {
      const candSh = ss.getSheetByName("Candidates");
      const candHeaders = [
        "CandNo", "CandidateName", "ExamType", "Math", "ESL", "Bio", "Sci", "Phy", "Chem", "Eco", "BS",
        "UCI", "NID", "ULN", "Gender", "DOB", "PrevCentreNo", "PrevCandNo", "FirstLangEnglish", "SchoolPrivate"
      ];
      const candRows = [candHeaders];
      data.candidates.forEach(function (c) {
        const subs = c.subjects || {};
        candRows.push([
          c.candNo || c.CandNo || "",
          String(c.name || c.CandidateName || "").replace(/\s*,\s*/g, " ").trim(),
          c.examType || c.ExamType || "IGCSE",
          subs.Math || c.Math || "None",
          subs.ESL || c.ESL || "None",
          subs.Bio || c.Bio || "None",
          subs.Sci || c.Sci || "None",
          subs.Phy || c.Phy || "None",
          subs.Chem || c.Chem || "None",
          subs.Eco || c.Eco || "None",
          subs.BS || c.BS || "None",
          c.uci || "",
          c.nid || "",
          c.uln || "",
          c.gender || "Male",
          c.dob || "",
          c.prevCentreNo || "",
          c.prevCandNo || "",
          c.firstLangEnglish || "No",
          c.schoolPrivate || "School"
        ]);
      });
      candSh.clearContents();
      candSh.getRange(1, 1, candRows.length, candHeaders.length).setValues(candRows);
    }

    // 3. ExamData (16 columns)
    if (Array.isArray(data.exams)) {
      const examSh = ss.getSheetByName("ExamData");
      const examHeaders = [
        "ID", "Level", "Tier", "Code", "Subject", "SubjectKey", "Component",
        "Date", "DateLabel", "Session", "Duration", "Start", "End", "Take", "FullSupv", "MetaJSON"
      ];
      const examRows = [examHeaders];
      data.exams.forEach(function (ex, idx) {
        examRows.push([
          ex.id || (idx + 1),
          ex.level || "IGCSE",
          ex.tier || "All",
          ex.code || "",
          ex.subject || "",
          ex.subjectKey || "Math",
          ex.component || "",
          ex.date || "TBA",
          ex.dateLabel || ex.date || "TBA",
          String(ex.session || "AM").toUpperCase() === "PM" ? "PM" : "AM",
          ex.duration || "",
          ex.start || "",
          ex.end || "",
          ex.take !== false ? "TRUE" : "FALSE",
          String(ex.fullSupv || "N").toUpperCase() === "Y" ? "Y" : "N",
          JSON.stringify({
            room: ex.room || "Exam Hall A",
            invigilator: ex.invigilator || ""
          })
        ]);
      });
      examSh.clearContents();
      examSh.getRange(1, 1, examRows.length, examHeaders.length).setValues(examRows);
    }

    // 4. SeatPlan (preserve existing "__" metadata rows)
    if (data.seatAssignments && typeof data.seatAssignments === "object") {
      const seatSh = ss.getSheetByName("SeatPlan");
      const preservedMetaRows = [];
      if (seatSh.getLastRow() >= 2) {
        const existing = seatSh.getRange(2, 1, seatSh.getLastRow() - 1, 2).getDisplayValues();
        existing.forEach(function (r) {
          const key = String(r[0] || "").trim();
          if (key && key.startsWith("__")) {
            preservedMetaRows.push([key, r[1] || ""]);
          }
        });
      }

      const seatRows = [["SessionKey", "SeatAssignmentsJSON"]];
      Object.keys(data.seatAssignments).forEach(function (key) {
        if (!key || key.startsWith("__")) return;
        seatRows.push([key, JSON.stringify(data.seatAssignments[key] || [])]);
      });
      preservedMetaRows.forEach(function (r) {
        seatRows.push(r);
      });

      seatSh.clearContents();
      seatSh.getRange(1, 1, seatRows.length, 2).setValues(seatRows);
    }

    // 5. Speaking
    if (Array.isArray(data.speakingSlots)) {
      const spkSh = ss.getSheetByName("Speaking");
      const spkRows = [["CandNo", "Name", "Code", "Group", "Date", "Start", "End", "Room", "Examiner", "Status"]];
      data.speakingSlots.forEach(function (s) {
        spkRows.push([
          s.candNo || "", s.name || "", s.code || "0511/32", s.group || "Group 1",
          s.date || "", s.start || "", s.end || "", s.room || "", s.examiner || "", s.status || "Scheduled"
        ]);
      });
      spkSh.clearContents();
      spkSh.getRange(1, 1, spkRows.length, 10).setValues(spkRows);
    }

    // 6. Dispatches
    if (Array.isArray(data.dispatches)) {
      const dSh = ss.getSheetByName("Dispatches");
      const dRows = [["Date", "Courier", "Waybill", "Codes", "Notes", "Proof"]];
      data.dispatches.forEach(function (d) {
        dRows.push([
          d.date || "", d.courier || "", d.waybill || "", d.codes || "", d.notes || "", d.proof || ""
        ]);
      });
      dSh.clearContents();
      dSh.getRange(1, 1, dRows.length, 6).setValues(dRows);
    }

    // 7. Guidelines
    if (Array.isArray(data.guidelines)) {
      const gSh = ss.getSheetByName("Guidelines");
      const gRows = [["ID", "CategoryID", "Title", "Description", "URL", "UploadedAt"]];
      data.guidelines.forEach(function (g) {
        gRows.push([
          g.id || "", g.categoryId || "", g.title || "", g.desc || "", g.url || "", g.uploadedAt || ""
        ]);
      });
      gSh.clearContents();
      gSh.getRange(1, 1, gRows.length, 6).setValues(gRows);
    }

    // 8. Config
    const cfgSh = ss.getSheetByName("Config");
    const cfgMap = {};
    if (cfgSh.getLastRow() >= 2) {
      cfgSh.getRange(2, 1, cfgSh.getLastRow() - 1, 2).getDisplayValues().forEach(function (r) {
        const k = String(r[0] || "").trim();
        if (k) cfgMap[k] = r[1];
      });
    }
    if (Array.isArray(data.guidelineCategories)) cfgMap.guidelineCategories = JSON.stringify(data.guidelineCategories);
    if (data.subjectColors) cfgMap.subjectColors = JSON.stringify(data.subjectColors);
    if (data.customHolidays) cfgMap.customHolidays = JSON.stringify(data.customHolidays);
    if (typeof data.schoolLogo === "string") {
      const sVal = JSON.stringify(data.schoolLogo);
      if (sVal.length > 49500) throw new Error("School logo exceeds Google Sheets 50,000-character cell limit. Please re-upload from the app.");
      cfgMap.schoolLogo = sVal;
    }
    if (typeof data.cambridgeLogo === "string") {
      const cVal = JSON.stringify(data.cambridgeLogo);
      if (cVal.length > 49500) throw new Error("Cambridge logo exceeds Google Sheets 50,000-character cell limit. Please re-upload from the app.");
      cfgMap.cambridgeLogo = cVal;
    }

    const cfgRows = [["Key", "ValueJSON"]];
    Object.keys(cfgMap).forEach(function (k) {
      cfgRows.push([k, cfgMap[k]]);
    });
    cfgSh.clearContents();
    cfgSh.getRange(1, 1, cfgRows.length, 2).setValues(cfgRows);

    syncEverythingInSpreadsheet(ss);
    return true;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Full cross-sheet synchronization.
 */
function syncEverythingInSpreadsheet(ssInstance) {
  const ss = ssInstance || SpreadsheetApp.openById(apiGetDefaultSheetId());
  syncCandidatesAndDashboard_(ss);
  fixAndSyncExamData_(ss);
  syncSeatPlanRooms_(ss);
  normalizeTeacherHeaders_(ss);
}

function syncCandidatesAndDashboard_(ss) {
  const candSh = ss.getSheetByName("Candidates");
  const dashSh = ss.getSheetByName("Dashboard");
  if (!candSh || !dashSh) return;

  const candLastRow = candSh.getLastRow();
  if (candLastRow < 2) return;

  const candData = candSh.getRange(2, 1, candLastRow - 1, 11).getValues();
  const cleanedCandData = candData.map(function (row) {
    const cleanName = String(row[1]).replace(/\s*,\s*/g, " ").trim();
    return [row[0], cleanName, row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9], row[10]];
  });
  candSh.getRange(2, 1, cleanedCandData.length, 11).setValues(cleanedCandData);

  const dashValues = dashSh.getDataRange().getDisplayValues();
  let headerRowIdx = -1;
  for (let i = 0; i < dashValues.length; i++) {
    if (String(dashValues[i][0]).trim() === "Candidate Number") {
      headerRowIdx = i + 1;
      break;
    }
  }

  if (headerRowIdx > 0) {
    // Only clear the contiguous candidate block (up to the first blank row) so footer/summary rows survive.
    let blockEnd = headerRowIdx;
    for (let r = headerRowIdx; r < dashValues.length; r++) {
      const hasContent = String(dashValues[r][0] || "").trim() !== "" || String(dashValues[r][1] || "").trim() !== "";
      if (!hasContent) break;
      blockEnd = r + 1;
    }
    const existingBlockLen = blockEnd - headerRowIdx;
    if (existingBlockLen > 0) {
      dashSh.getRange(headerRowIdx + 1, 1, existingBlockLen, 11).clearContent();
    }
    dashSh.getRange(headerRowIdx + 1, 1, cleanedCandData.length, 11).setValues(cleanedCandData);
  }
}

function fixAndSyncExamData_(ss) {
  const examSh = ss.getSheetByName("ExamData");
  if (!examSh) return;

  const lastRow = examSh.getLastRow();
  if (lastRow < 2) return;

  const tz = ss.getSpreadsheetTimeZone();
  const range = examSh.getRange(2, 1, lastRow - 1, 16);
  const values = range.getValues();

  for (let i = 0; i < values.length; i++) {
    const row = values[i];
    const dateVal = row[7];
    const dateLabel = row[8];
    const durationStr = String(row[10] || "");
    const startTimeVal = row[11];

    if (String(dateVal).trim() === "AM" || String(dateVal).trim() === "PM") {
      row[7] = "TBA";
      row[8] = "TBA";
    } else if (dateVal instanceof Date) {
      const isoDate = Utilities.formatDate(dateVal, tz, "yyyy-MM-dd");
      row[7] = isoDate;
      if (!dateLabel) row[8] = isoDate;
    } else if (dateVal && !dateLabel) {
      row[8] = String(dateVal).trim();
    }

    const calculatedEnd = computeEndTime_(startTimeVal, durationStr, tz);
    if (calculatedEnd) {
      row[12] = calculatedEnd;
    }
  }

  range.setValues(values);
}

function computeEndTime_(startTimeVal, durationStr, timeZone) {
  if (!startTimeVal || !durationStr) return "";

  let startHours = 0;
  let startMins = 0;

  if (startTimeVal instanceof Date) {
    const formatted = Utilities.formatDate(startTimeVal, timeZone || Session.getScriptTimeZone(), "HH:mm");
    const parts = formatted.split(":");
    startHours = parseInt(parts[0], 10);
    startMins = parseInt(parts[1], 10);
  } else {
    const parts = String(startTimeVal).trim().split(":");
    if (parts.length < 2) return "";
    startHours = parseInt(parts[0], 10);
    startMins = parseInt(parts[1], 10);
  }

  if (isNaN(startHours) || isNaN(startMins)) return "";

  let addMins = 0;
  const hMatch = String(durationStr).match(/(\d+)\s*h/i);
  const mMatch = String(durationStr).match(/(\d+)\s*m/i);
  if (hMatch) addMins += parseInt(hMatch[1], 10) * 60;
  if (mMatch) addMins += parseInt(mMatch[1], 10);

  if (addMins === 0) return "";

  const totalMins = startHours * 60 + startMins + addMins;
  const endH = Math.floor(totalMins / 60) % 24;
  const endM = totalMins % 60;

  return String(endH).padStart(2, "0") + ":" + String(endM).padStart(2, "0");
}

function syncSeatPlanRooms_(ss) {
  const examSh = ss.getSheetByName("ExamData");
  const seatSh = ss.getSheetByName("SeatPlan");
  if (!examSh || !seatSh || examSh.getLastRow() < 2) return;

  const tz = ss.getSpreadsheetTimeZone();
  const examData = examSh.getRange(2, 1, examSh.getLastRow() - 1, 16).getValues();
  const existingSeats = seatSh.getLastRow() >= 2
    ? seatSh.getRange(2, 1, seatSh.getLastRow() - 1, 2).getDisplayValues()
    : [];

  const seatMap = new Map();
  const preservedMetaRows = [];
  existingSeats.forEach(function (r) {
    const key = String(r[0] || "").trim();
    if (!key) return;
    if (key.startsWith("__")) {
      preservedMetaRows.push([key, r[1] || ""]);
    } else {
      seatMap.set(key, r[1] || "[]");
    }
  });

  examData.forEach(function (row) {
    const dateVal = row[7];
    const session = String(row[9] || "").trim();
    const jsonRaw = String(row[15] || "{}");

    if (!dateVal || dateVal === "TBA" || dateVal === "AM" || dateVal === "PM") return;

    let formattedDate = "";
    if (dateVal instanceof Date) {
      formattedDate = Utilities.formatDate(dateVal, tz, "yyyy-MM-dd");
    } else {
      formattedDate = String(dateVal).trim();
    }

    let roomName = "R301";
    try {
      const parsed = JSON.parse(jsonRaw);
      if (parsed.room) roomName = parsed.room;
    } catch (e) {}

    const sessionKey = formattedDate + "_" + session + "__" + roomName;
    if (!seatMap.has(sessionKey)) {
      seatMap.set(sessionKey, "[]");
    }
  });

  const updatedSeatRows = [["SessionKey", "SeatAssignmentsJSON"]];
  seatMap.forEach(function (jsonVal, key) {
    updatedSeatRows.push([key, jsonVal]);
  });
  preservedMetaRows.forEach(function (r) {
    updatedSeatRows.push(r);
  });

  seatSh.clearContents();
  seatSh.getRange(1, 1, updatedSeatRows.length, 2).setValues(updatedSeatRows);
}

function normalizeTeacherHeaders_(ss) {
  const sh = ss.getSheetByName("Teachers");
  if (!sh || sh.getLastRow() < 1) return;
  sh.getRange(1, 1, 1, 3).setValues([["Teacher Name", "Google Email", "Role"]]);
}

// ==================== GOOGLE SHEETS CUSTOM MENU BAR ====================

/**
 * Automatically adds the Cambridge Exam Manager menu bar when the connected Google Sheet is opened.
 */
function onOpen() {
  let ui;
  try {
    ui = SpreadsheetApp.getUi();
  } catch (e) {
    Logger.log("onOpen skipped (not bound to a spreadsheet UI): " + e.message);
    return;
  }
  ui.createMenu("🎓 Exam Manager ID373")
    .addItem("Open Web App", "menuOpenWebApp_")
    .addSeparator()
    .addItem("Sync & Rebuild All Tabs", "menuSyncAll_")
    .addItem("Sync Candidates & Dashboard", "menuSyncCandidates_")
    .addItem("Fix & Sync ExamData", "menuFixExamData_")
    .addItem("Sync Seat Plan Rooms", "menuSyncSeatPlan_")
    .addItem("Ensure All Required Tabs", "menuEnsureTabs_")
    .addSeparator()
    .addItem("Register This Sheet as Active Period", "menuRegisterActiveSheet_")
    .addItem("Set / Change Admin Password", "menuChangeAdminPassword_")
    .addSeparator()
    .addItem("Connection Status", "menuShowStatus_")
    .addToUi();
}

function menuOpenWebApp_() {
  const ui = SpreadsheetApp.getUi();
  let url = "";
  try {
    url = ScriptApp.getService().getUrl() || "";
  } catch (e) {}

  if (!url) {
    ui.alert(
      "Web App Not Deployed Yet",
      "Deploy this script first via Deploy > New deployment > Web app, then reopen this menu.",
      ui.ButtonSet.OK
    );
    return;
  }

  const safeUrl = url.replace(/"/g, "&quot;");
  const html = HtmlService.createHtmlOutput(
    '<div style="font-family:Inter,Arial,sans-serif;padding:18px;color:#0f172a;text-align:center;">' +
      '<div style="display:inline-block;background:#4f46e5;color:#fff;font-weight:800;font-size:11px;padding:4px 10px;border-radius:8px;margin-bottom:10px;">ID373</div>' +
      '<h3 style="margin:0 0 8px;font-size:16px;">Cambridge Exam Manager</h3>' +
      '<p style="margin:0 0 16px;font-size:12px;color:#475569;word-break:break-all;">' + safeUrl + '</p>' +
      '<a href="' + safeUrl + '" target="_blank" rel="noopener" ' +
      'style="display:inline-block;background:#4f46e5;color:#fff;text-decoration:none;font-weight:700;font-size:13px;padding:10px 20px;border-radius:10px;">' +
      'Open Web App ↗</a>' +
    '</div>'
  ).setWidth(420).setHeight(210);

  ui.showModalDialog(html, "Cambridge Exam Manager — ID373");
}

function menuSyncAll_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  syncEverythingInSpreadsheet(ss);
  ss.toast("All tabs synced successfully.", "Exam Manager ID373", 4);
}

function menuSyncCandidates_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  syncCandidatesAndDashboard_(ss);
  ss.toast("Candidates & Dashboard synced.", "Exam Manager ID373", 4);
}

function menuFixExamData_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  fixAndSyncExamData_(ss);
  ss.toast("ExamData fixed & synced.", "Exam Manager ID373", 4);
}

function menuSyncSeatPlan_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  syncSeatPlanRooms_(ss);
  ss.toast("SeatPlan rooms synced.", "Exam Manager ID373", 4);
}

function menuEnsureTabs_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  ss.toast("All 9 required tabs are ready.", "Exam Manager ID373", 4);
}

function menuRegisterActiveSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetId = ss.getId();
  const sheetUrl = ss.getUrl();
  const sheetName = ss.getName().replace(/^Cambridge_ID373_/i, "").replace(/_/g, " ").trim() || ss.getName();

  const props = PropertiesService.getScriptProperties();
  props.setProperty("ACTIVE_SHEET_ID", sheetId);

  const list = apiGetSeriesList();
  const idx = list.findIndex(function (s) {
    return (s.sheetId && s.sheetId === sheetId) || s.name.toLowerCase() === sheetName.toLowerCase();
  });
  if (idx >= 0) {
    list[idx].sheetId = sheetId;
    list[idx].sheetUrl = sheetUrl;
  } else {
    list.push({
      id: sheetName.toUpperCase().replace(/[^A-Z0-9]+/g, "_") + "_" + Date.now(),
      name: sheetName,
      sheetId: sheetId,
      sheetUrl: sheetUrl
    });
  }
  saveSeriesListInternal_(list);

  SpreadsheetApp.getUi().alert(
    "Sheet Registered",
    "This spreadsheet is now registered as an active Exam Period in the Web App.\n\n" +
    "Name: " + sheetName + "\nSheet ID: " + sheetId,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function menuChangeAdminPassword_() {
  const ui = SpreadsheetApp.getUi();
  const resp = ui.prompt(
    "Set / Change Admin Password",
    "Enter a new Admin password (minimum 4 characters):",
    ui.ButtonSet.OK_CANCEL
  );
  if (resp.getSelectedButton() !== ui.Button.OK) return;

  const newPw = String(resp.getResponseText() || "").trim();
  if (newPw.length < 4) {
    ui.alert("Invalid Password", "Admin password must be at least 4 characters.", ui.ButtonSet.OK);
    return;
  }
  const props = PropertiesService.getScriptProperties();
  props.setProperty(ADMIN_PASSWORD_HASH_PROP, hashPassword_(newPw));
  props.deleteProperty("ADMIN_PASSWORD");
  ui.alert("Password Updated", "Admin password has been updated securely (SHA-256 hash).", ui.ButtonSet.OK);
}

function menuShowStatus_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const activeId = apiGetDefaultSheetId();
  const list = apiGetSeriesList();
  const isDefault = ss.getId() === activeId ? "Yes" : "No";
  SpreadsheetApp.getUi().alert(
    "Exam Manager ID373 — Connection Status",
    "Current Sheet: " + ss.getName() + "\n" +
    "Sheet ID: " + ss.getId() + "\n" +
    "Active Default Sheet: " + isDefault + "\n" +
    "Registered Exam Periods: " + list.length,
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}
