const CREW_LOOKUP_SHEET_NAME = "Crew_id";
const STAFF_AUTH_SHEET_NAME = "Staff_Auth";
const TARGET_SPREADSHEET_ID = "15LbyIDfcHWKwggeN5wJ5WHGiQ3GJY_I2bXpCtM0nVJQ";
const TARGET_SHEET_NAME = "Dashboard";
const AUTH_LOG_SHEET_NAME = "Daily_Pass_Log";
const ACCESS_ATTEMPT_LOG_SHEET_NAME = "Access_Attempt_Log";
const DASHBOARD_DATA_START_ROW = 4;

const EMAIL_RECIPIENTS = [
  "kamleshv2425@gmail.com",
  "lm5204140@gmail.com",
  "rahultra020@gmail.com"
];

const CC_ADMIN_ON_OTP = false;
const ADMIN_ROTATE_KEY = "CHANGE_ADMIN_KEY_2026";
const PASS_TTL_MS = 24 * 60 * 60 * 1000; // 24 hours
const OTP_TTL_SEC = 86400; // 24 hours
const SESSION_TTL_SEC = 3600; // 1 hour

function toUpperSafe(val) {
  return val ? val.toString().trim().toUpperCase() : "";
}

function normalizeEmail(val) {
  return val ? val.toString().trim().toLowerCase() : "";
}

function isValidEmailFormat(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(normalizeEmail(email));
}

function formatDateSafe(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "dd-MM-yyyy");
  }
  return val.toString().trim();
}

function formatTimeSafe(val) {
  if (!val) return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
  }
  return val.toString().trim();
}

function sha256Hex(text) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text);
  return bytes.map(function (b) {
    var v = (b < 0 ? b + 256 : b).toString(16);
    return v.length === 1 ? "0" + v : v;
  }).join("");
}

function generate6DigitPassword() {
  var num = Math.floor(Math.random() * 1000000);
  return ("000000" + num).slice(-6);
}

function getNextUniqueId(sheet) {
  var lastRow = sheet.getLastRow();
  var maxId = 100;

  if (lastRow >= 2) {
    var colBValues = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
    for (var i = 0; i < colBValues.length; i++) {
      var rawVal = colBValues[i][0];
      if (rawVal !== "" && rawVal !== null) {
        var num = parseInt(rawVal.toString().trim(), 10);
        if (!isNaN(num) && num >= maxId) {
          maxId = num;
        }
      }
    }
  }
  return maxId + 1;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function syncMatchColumnsForRow(sheet, rowIndex) {
  if (!sheet || rowIndex < DASHBOARD_DATA_START_ROW) return;

  // Read columns A (1) through X (24) so W (index 22) and X (index 23) are included
  var rowValues = sheet.getRange(rowIndex, 1, 1, 24).getValues()[0];
  var crewId = rowValues[2] ? rowValues[2].toString().trim() : "";

  if (crewId === "") {
    sheet.getRange(rowIndex, 27, 1, 4).setValues([["", "", "", ""]]);
    return;
  }

  var jVal = toUpperSafe(rowValues[9]);   // J: Issue Walki Talki
  var kVal = toUpperSafe(rowValues[10]);  // K: Issue Detonator
  var lVal = toUpperSafe(rowValues[11]);  // L: Issue FSD
  var wVal = toUpperSafe(rowValues[22]);  // W: SPARE BA

  var pVal = toUpperSafe(rowValues[15]);  // P: Deposit Walki Talki
  var qVal = toUpperSafe(rowValues[16]);  // Q: Deposit Detonator
  var rVal = toUpperSafe(rowValues[17]);  // R: Deposit FSD
  var xVal = toUpperSafe(rowValues[23]);  // X: SPARE BOX

  var aaRes = (jVal === pVal) ? "YES" : "NO";
  var abRes = (kVal === qVal) ? "YES" : "NO";
  var acRes = (lVal === rVal) ? "YES" : "NO";
  var adRes = (wVal === xVal) ? "YES" : "NO";

  sheet.getRange(rowIndex, 27, 1, 4).setValues([[aaRes, abRes, acRes, adRes]]);
}

function backfillDashboardMatches() {
  var ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
  var sheet = ss.getSheetByName(TARGET_SHEET_NAME);
  if (!sheet) return;

  var lastRow = sheet.getLastRow();
  if (lastRow < DASHBOARD_DATA_START_ROW) return;

  for (var r = DASHBOARD_DATA_START_ROW; r <= lastRow; r++) {
    syncMatchColumnsForRow(sheet, r);
  }
}

function onEdit(e) {
  if (!e || !e.range) return;
  var sheet = e.range.getSheet();
  if (sheet.getName() !== TARGET_SHEET_NAME) return;

  var startRow = e.range.getRow();
  var numRows = e.range.getNumRows();
  var startCol = e.range.getColumn();
  var endCol = startCol + e.range.getNumColumns() - 1;

  var touchesRelevantCol =
    (startCol <= 3 && endCol >= 3) ||
    (startCol <= 12 && endCol >= 10) ||
    (startCol <= 18 && endCol >= 16) ||
    (startCol <= 24 && endCol >= 23);

  if (!touchesRelevantCol) return;

  for (var r = startRow; r < startRow + numRows; r++) {
    syncMatchColumnsForRow(sheet, r);
  }
}

function logAccessAttempt(email, actionLabel, statusLabel, reasonText) {
  try {
    var ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    var sheet = ss.getSheetByName(ACCESS_ATTEMPT_LOG_SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(ACCESS_ATTEMPT_LOG_SHEET_NAME);
      sheet.appendRow(["TIMESTAMP", "EMAIL", "ACTION", "STATUS", "REASON"]);
    }
    sheet.appendRow([
      new Date(),
      normalizeEmail(email) || "-",
      actionLabel || "OPEN_ATTEMPT",
      statusLabel || "INFO",
      reasonText || ""
    ]);
  } catch (err) {}
}

function getAdminEmails() {
  var seen = {};
  var list = [];

  function addEmail(val) {
    var e = normalizeEmail(val);
    if (isValidEmailFormat(e) && !seen[e]) {
      seen[e] = true;
      list.push(e);
    }
  }

  var ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
  var sheet = ss.getSheetByName(STAFF_AUTH_SHEET_NAME);
  if (sheet) {
    var rows = sheet.getDataRange().getValues();
    for (var i = 1; i < rows.length; i++) {
      var rawActive = rows[i][3];
      var isActive = (rawActive === "" || rawActive === null || rawActive === undefined)
        ? true
        : String(rawActive).trim().toUpperCase() === "TRUE";
      if (isActive) {
        addEmail(rows[i][0]);
      }
    }
  }

  for (var j = 0; j < EMAIL_RECIPIENTS.length; j++) {
    addEmail(EMAIL_RECIPIENTS[j]);
  }

  return list;
}

function sendOtpToEmail(targetEmail, otp) {
  var recipients = [targetEmail];
  if (CC_ADMIN_ON_OTP) {
    var admins = getAdminEmails();
    for (var i = 0; i < admins.length; i++) {
      if (recipients.indexOf(admins[i]) === -1) {
        recipients.push(admins[i]);
      }
    }
  }

  MailApp.sendEmail({
    to: targetEmail,
    bcc: recipients.slice(1).join(","),
    subject: "Crew Form Login OTP (24h Valid)",
    htmlBody:
      "<div style='font-family:Cambria,Arial,sans-serif;line-height:1.6;color:#222;'>" +
      "<h3 style='margin:0 0 8px;color:#0056b3;'>Login OTP Verification</h3>" +
      "<p style='margin:0 0 6px;'><strong>Email (ID):</strong> " + targetEmail + "</p>" +
      "<p style='margin:0 0 6px;'><strong>OTP (6 Digits):</strong> <span style='font-size:20px;letter-spacing:2px;background:#f0f6ff;padding:4px 10px;border-radius:4px;'>" + otp + "</span></p>" +
      "<p style='margin:0;'>Valid for <strong>24 hours</strong>.</p>" +
      "</div>"
  });

  return recipients.length;
}

function getStoredEmailOtp_(email) {
  var normalized = normalizeEmail(email);
  var key = "OTP_META_" + normalized;
  var props = PropertiesService.getScriptProperties();
  var raw = props.getProperty(key);
  if (!raw) return null;

  try {
    var meta = JSON.parse(raw);
    if (!meta || !meta.hash || !meta.expiresAt) return null;
    if (Date.now() > Number(meta.expiresAt)) {
      props.deleteProperty(key);
      return null;
    }
    return meta;
  } catch (e) {
    return null;
  }
}

function getOrCreate24hEmailOtp_(email, forceNew) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var normalized = normalizeEmail(email);
    var props = PropertiesService.getScriptProperties();
    var key = "OTP_META_" + normalized;

    if (!forceNew) {
      var existing = getStoredEmailOtp_(normalized);
      if (existing && existing.otp) {
        CacheService.getScriptCache().put(
          "OTP_" + normalized,
          existing.hash,
          Math.max(60, Math.min(21600, Math.floor((Number(existing.expiresAt) - Date.now()) / 1000)))
        );
        return { otp: existing.otp, expiresAt: Number(existing.expiresAt), reused: true };
      }
    }

    var otp = generate6DigitPassword();
    var expiresAt = Date.now() + (OTP_TTL_SEC * 1000);
    var hash = sha256Hex(normalized + "|" + otp);

    props.setProperty(key, JSON.stringify({
      otp: otp,
      hash: hash,
      expiresAt: expiresAt
    }));

    CacheService.getScriptCache().put("OTP_" + normalized, hash, 21600);

    return { otp: otp, expiresAt: expiresAt, reused: false };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function verifyStoredEmailOtp_(email, otp) {
  var normalized = normalizeEmail(email);
  var cleanOtp = String(otp || "").replace(/\D/g, "").trim();
  if (!isValidEmailFormat(normalized) || !/^\d{6}$/.test(cleanOtp)) {
    return { valid: false, reason: "Invalid email or 6-digit OTP" };
  }

  var computedHash = sha256Hex(normalized + "|" + cleanOtp);
  var meta = getStoredEmailOtp_(normalized);

  if (meta && meta.hash === computedHash) {
    return { valid: true, expiresAt: Number(meta.expiresAt), source: "PROPERTIES_24H" };
  }

  var cachedHash = CacheService.getScriptCache().get("OTP_" + normalized);
  if (cachedHash && cachedHash === computedHash) {
    return { valid: true, expiresAt: Date.now() + (OTP_TTL_SEC * 1000), source: "CACHE" };
  }

  return { valid: false, reason: "OTP गलत या समाप्त हो चुका है।" };
}

function sendEmailPassword(password, expiresDate, sourceLabel) {
  var tz = Session.getScriptTimeZone();
  var expText = Utilities.formatDate(expiresDate, tz, "dd-MM-yyyy HH:mm");
  var recipients = getAdminEmails();

  if (recipients.length === 0) {
    return { sent: false, summary: "NO_EMAIL_RECIPIENTS" };
  }

  MailApp.sendEmail({
    to: recipients.join(","),
    subject: "Daily Crew Form PIN (" + expText + ")",
    htmlBody:
      "<div style='font-family:Cambria,Arial,sans-serif;line-height:1.6;color:#222;'>" +
      "<h3 style='margin:0 0 8px;color:#0056b3;'>Crew Issue / Deposit Form PIN</h3>" +
      "<p style='margin:0 0 6px;'><strong>PIN (6 Digits):</strong> <span style='font-size:20px;letter-spacing:2px;background:#f0f6ff;padding:4px 10px;border-radius:4px;'>" + password + "</span></p>" +
      "<p style='margin:0 0 6px;'><strong>Validity:</strong> 24 hours (till " + expText + ")</p>" +
      "<p style='margin:0;'><strong>Source:</strong> " + (sourceLabel || "MANUAL") + "</p>" +
      "</div>"
  });

  return { sent: true, summary: "EMAIL_SENT:" + recipients.length };
}

function rotateDailyPassword(sourceLabel) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var now = new Date();
    var expiresMs = now.getTime() + PASS_TTL_MS;
    var pin = generate6DigitPassword();

    PropertiesService.getScriptProperties().setProperties({
      "ACTIVE_PIN": pin,
      "PIN_EXPIRES_AT": String(expiresMs),
      "PIN_SOURCE": sourceLabel || "MANUAL"
    });

    var ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    var logSheet = ss.getSheetByName(AUTH_LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = ss.insertSheet(AUTH_LOG_SHEET_NAME);
      logSheet.appendRow(["CREATED_AT", "EXPIRES_AT", "SOURCE", "PIN", "MAIL_STATUS"]);
    }

    var mailResult = sendEmailPassword(pin, new Date(expiresMs), sourceLabel);
    logSheet.appendRow([now, new Date(expiresMs), sourceLabel || "MANUAL", pin, mailResult.summary]);

    return {
      status: "success",
      expiresAt: new Date(expiresMs).toISOString(),
      mail: mailResult
    };
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function sendScheduledDailyPassword() {
  return rotateDailyPassword("SCHEDULED_11AM");
}

function generateOnDemandPassword() {
  return rotateDailyPassword("ON_DEMAND");
}

function verifyEmailPin(pin) {
  var clean = String(pin || "").trim();
  if (!/^\d{6}$/.test(clean)) {
    return { valid: false, reason: "6-digit PIN required" };
  }
  var props = PropertiesService.getScriptProperties();
  var activePin = String(props.getProperty("ACTIVE_PIN") || "").trim();
  var expiresAt = Number(props.getProperty("PIN_EXPIRES_AT") || "0");

  if (!activePin || Date.now() > expiresAt) {
    return { valid: false, reason: "PIN expired (24h)" };
  }
  if (clean !== activePin) {
    return { valid: false, reason: "Invalid PIN" };
  }
  return { valid: true, expiresAt: expiresAt };
}

function getStockSummary() {
  var ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
  var dashSheet = ss.getSheetByName(TARGET_SHEET_NAME);

  var supplied = { walkiTalki: 0, fsd: 0, detonator: 0 };
  var issued = { walkiTalki: 0, fsd: 0, detonator: 0 };
  var available = { walkiTalki: 0, fsd: 0, detonator: 0 };

  if (dashSheet && dashSheet.getLastRow() >= 2) {
    var row2 = dashSheet.getRange("B2:L2").getValues()[0];
    supplied = { walkiTalki: row2[1], fsd: row2[2], detonator: row2[0] };
    issued = { walkiTalki: row2[5], fsd: row2[6], detonator: row2[4] };
    available = { walkiTalki: row2[9], fsd: row2[10], detonator: row2[8] };
  }

  return { status: "success", supplied: supplied, issued: issued, available: available };
}

function doGet(e) {
  try {
    var params = (e && e.parameter) ? e.parameter : {};
    var action = params.action ? params.action.toString().trim() : "crewLookup";

    if (action === "stockSummary") {
      return jsonResponse(getStockSummary());
    }

    if (action === "sendOtp") {
      var email = normalizeEmail(params.email);
      var forceNew = String(params.force || "").toLowerCase() === "true";
      if (!isValidEmailFormat(email)) {
        logAccessAttempt(email, "SEND_OTP", "DENIED", "Invalid email format");
        return jsonResponse({ status: "error", message: "कृपया मान्य Email ID दर्ज करें।" });
      }
      var otpRecord = getOrCreate24hEmailOtp_(email, forceNew);
      var sentCount = 0;
      if (!otpRecord.reused || forceNew) {
        sentCount = sendOtpToEmail(email, otpRecord.otp);
      }
      logAccessAttempt(email, "SEND_OTP", otpRecord.reused && !forceNew ? "REUSED_24H" : "SENT", "Recipients:" + sentCount);
      return jsonResponse({
        status: "sent",
        email: email,
        reused: otpRecord.reused && !forceNew,
        expiresAt: otpRecord.expiresAt,
        recipientsCount: sentCount
      });
    }

    if (action === "verifyOtp") {
      var email = normalizeEmail(params.email);
      var otp = String(params.otp || "").trim();
      var otpCheck = verifyStoredEmailOtp_(email, otp);
      logAccessAttempt(email, "VERIFY_OTP", otpCheck.valid ? "VALID" : "INVALID", otpCheck.reason || "24h OTP verified");
      return jsonResponse(otpCheck);
    }

    if (action === "verifyOtpAndPin") {
      var email = normalizeEmail(params.email);
      var otp = String(params.otp || "").trim();
      var pin = String(params.pin || "").trim();

      var otpCheck = verifyStoredEmailOtp_(email, otp);
      if (!otpCheck.valid) {
        logAccessAttempt(email, "UNLOCK_FORM", "FAILED", otpCheck.reason);
        return jsonResponse({ valid: false, reason: otpCheck.reason });
      }

      var pinCheck = verifyEmailPin(pin);
      if (!pinCheck.valid) {
        logAccessAttempt(email, "UNLOCK_FORM", "FAILED", pinCheck.reason);
        return jsonResponse({ valid: false, reason: pinCheck.reason });
      }

      var sessionToken = Utilities.getUuid();
      CacheService.getScriptCache().put("SESS_" + sessionToken, email, SESSION_TTL_SEC);
      logAccessAttempt(email, "UNLOCK_FORM", "SUCCESS", "Session granted (24h OTP retained)");
      return jsonResponse({
        valid: true,
        sessionToken: sessionToken,
        email: email,
        otpExpiresAt: otpCheck.expiresAt,
        pinExpiresAt: pinCheck.expiresAt
      });
    }

    if (action === "generatePassword") {
      if ((params.adminKey || "") !== ADMIN_ROTATE_KEY) {
        logAccessAttempt(params.email || "", "ROTATE_PIN", "DENIED", "Unauthorized adminKey");
        return jsonResponse({ status: "error", message: "Unauthorized" });
      }
      var rotated = rotateDailyPassword("ON_DEMAND_API");
      logAccessAttempt("ADMIN", "ROTATE_PIN", "SUCCESS", "ON_DEMAND_API");
      return jsonResponse(rotated);
    }

    var crewId = params.id ? params.id.toString().trim().toLowerCase() : "";

    if (action === "depositRecordId") {
      var depositResult = {
        status: "not_found",
        recordId: "",
        designation: "",
        issuedWalkiTalki: "",
        issuedDetonator: "",
        issuedFsd: ""
      };
      if (crewId !== "") {
        var targetSheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID).getSheetByName(TARGET_SHEET_NAME);
        var lastRow = targetSheet.getLastRow();
        if (lastRow >= 2) {
          var rangeValues = targetSheet.getRange(2, 2, lastRow - 1, 11).getValues();
          for (var r = rangeValues.length - 1; r >= 0; r--) {
            var rowCrewId = rangeValues[r][1] ? rangeValues[r][1].toString().trim().toLowerCase() : "";
            if (rowCrewId === crewId) {
              depositResult = {
                status: "found",
                recordId: rangeValues[r][0] !== null && rangeValues[r][0] !== undefined ? rangeValues[r][0].toString().toUpperCase() : "",
                designation: toUpperSafe(rangeValues[r][3]),
                issuedWalkiTalki: toUpperSafe(rangeValues[r][8]),
                issuedDetonator: toUpperSafe(rangeValues[r][9]),
                issuedFsd: toUpperSafe(rangeValues[r][10])
              };
              break;
            }
          }
        }
      }
      return jsonResponse(depositResult);
    }

    if (action === "activeIssue") {
      var activeResult = {
        hasActiveIssue: false,
        recordId: "",
        designation: "",
        issueDate: "",
        toTime: "",
        walkiTalki: "",
        detonator: "",
        fsd: "",
        pendingItems: []
      };

      if (crewId !== "") {
        var ssDash = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
        var dashSheet = ssDash.getSheetByName(TARGET_SHEET_NAME);
        var crewLookupSheet = ssDash.getSheetByName(CREW_LOOKUP_SHEET_NAME);
        var crewDesignation = "";

        if (crewLookupSheet && crewLookupSheet.getLastRow() >= 2) {
          var crewRows = crewLookupSheet.getDataRange().getValues();
          for (var c = 1; c < crewRows.length; c++) {
            var lookupId = crewRows[c][1] ? crewRows[c][1].toString().trim().toLowerCase() : "";
            if (lookupId === crewId) {
              crewDesignation = toUpperSafe(crewRows[c][4]);
              break;
            }
          }
        }

        var dLastRow = dashSheet.getLastRow();
        if (dLastRow >= 2) {
          var rows = dashSheet.getRange(2, 1, dLastRow - 1, 24).getValues();
          for (var i = rows.length - 1; i >= 0; i--) {
            var rCrewId = rows[i][2] ? rows[i][2].toString().trim().toLowerCase() : "";
            if (rCrewId === crewId) {
              var rowDesig = crewDesignation || toUpperSafe(rows[i][4]);
              var issueWt  = toUpperSafe(rows[i][9]);   // J
              var issueDet = toUpperSafe(rows[i][10]);  // K
              var issueFsd = toUpperSafe(rows[i][11]);  // L
              var issueBa  = toUpperSafe(rows[i][22]);  // W

              var depWt    = toUpperSafe(rows[i][15]);  // P
              var depDet   = toUpperSafe(rows[i][16]);  // Q
              var depFsd   = toUpperSafe(rows[i][17]);  // R
              var depBox   = toUpperSafe(rows[i][23]);  // X

              var isFsdOnly = (rowDesig === "ALP" || rowDesig === "SALP");
              var isWtOnly  = (rowDesig === "GD" || rowDesig === "GDM" || rowDesig === "SGD" || rowDesig === "SGDP");
              var pending = [];

              if (isFsdOnly) {
                if (issueFsd && !depFsd) pending.push({ label: "FSD", value: issueFsd });
              } else if (isWtOnly) {
                if (issueWt && !depWt) pending.push({ label: "Walki Talki", value: issueWt });
              } else {
                if (issueWt && !depWt) pending.push({ label: "Walki Talki", value: issueWt });
                if (issueDet && !depDet) pending.push({ label: "Detonator", value: issueDet });
              }

              if (issueBa && !depBox) {
                pending.push({ label: "SPARE BA", value: issueBa });
              }

              activeResult = {
                hasActiveIssue: pending.length > 0,
                recordId: rows[i][1] ? rows[i][1].toString().toUpperCase() : "",
                designation: rowDesig,
                issueDate: formatDateSafe(rows[i][5]),
                toTime: formatTimeSafe(rows[i][6]),
                walkiTalki: pending.some(function (p) { return p.label === "Walki Talki"; }) ? issueWt : "",
                detonator: pending.some(function (p) { return p.label === "Detonator"; }) ? issueDet : "",
                fsd: pending.some(function (p) { return p.label === "FSD"; }) ? issueFsd : "",
                pendingItems: pending
              };
              break;
            }
          }
        }
      }
      return jsonResponse(activeResult);
    }

    var ss = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID);
    var sheet = ss.getSheetByName(CREW_LOOKUP_SHEET_NAME);
    if (!sheet) {
      return jsonResponse({ status: "error", message: "Sheet '" + CREW_LOOKUP_SHEET_NAME + "' not found" });
    }

    var data = sheet.getDataRange().getValues();
    var result = { status: "not_found" };
    if (crewId !== "") {
      for (var i = 1; i < data.length; i++) {
        var sheetId = data[i][1] ? data[i][1].toString().trim().toLowerCase() : "";
        if (sheetId === crewId) {
          result = {
            status: "found",
            name: data[i][2] ? data[i][2].toString().toUpperCase() : "",
            designation: data[i][4] ? data[i][4].toString().toUpperCase() : ""
          };
          break;
        }
      }
    }
    return jsonResponse(result);
  } catch (err) {
    return jsonResponse({ status: "error", message: err.toString() });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  var lockAcquired = false;
  try {
    lock.waitLock(10000);
    lockAcquired = true;

    var payload = JSON.parse(e.postData.contents);
    var formType = toUpperSafe(payload.formType || "ISSUE");

    var cache = CacheService.getScriptCache();
    var userEmail = cache.get("SESS_" + String(payload.sessionToken || ""));
    var pinCheck = verifyEmailPin(payload.accessPin);
    if (!userEmail || !pinCheck.valid) {
      logAccessAttempt(payload.email || "", "SUBMIT_" + formType, "DENIED", "Session or PIN invalid/expired");
      return jsonResponse({ status: "error", message: "Session or PIN invalid/expired" });
    }

    var targetSheet = SpreadsheetApp.openById(TARGET_SPREADSHEET_ID).getSheetByName(TARGET_SHEET_NAME);
    if (!targetSheet) throw new Error("Sheet '" + TARGET_SHEET_NAME + "' not found");

    if (formType === "DEPOSIT") {
      var targetRecordId = toUpperSafe(payload.recordId);
      var lastRow = targetSheet.getLastRow();
      var matchedRow = -1;
      if (lastRow >= 2 && targetRecordId !== "") {
        var colBValues = targetSheet.getRange(2, 2, lastRow - 1, 1).getValues();
        for (var r = colBValues.length - 1; r >= 0; r--) {
          if (toUpperSafe(colBValues[r][0]) === targetRecordId) {
            matchedRow = r + 2;
            break;
          }
        }
      }
      if (matchedRow === -1) throw new Error("Record ID '" + targetRecordId + "' not found in Column B");

      targetSheet.getRange(matchedRow, 13, 1, 6).setValues([[
        new Date(),
        toUpperSafe(payload.depositDate),
        toUpperSafe(payload.signOffTime),
        toUpperSafe(payload.walkiTalki),
        toUpperSafe(payload.detonator),
        toUpperSafe(payload.fsd)
      ]]);
      targetSheet.getRange(matchedRow, 19, 1, 4).setValues([[
        toUpperSafe(payload.walkiTalkiStatus || "-"),
        toUpperSafe(payload.walkiTalkiIssue || ""),
        toUpperSafe(payload.fsdStatus || "-"),
        toUpperSafe(payload.fsdIssue || "")
      ]]);
      // Column X (24) = SPARE BOX
      targetSheet.getRange(matchedRow, 24).setValue(toUpperSafe(payload.spareBox || ""));
      syncMatchColumnsForRow(targetSheet, matchedRow);
      logAccessAttempt(userEmail, "SUBMIT_DEPOSIT", "SUCCESS", "Record:" + targetRecordId);
      return jsonResponse({
        status: "success",
        formType: "DEPOSIT",
        recordId: targetRecordId,
        row: matchedRow,
        submittedBy: userEmail
      });
    }

    var uniqueId = getNextUniqueId(targetSheet);
    targetSheet.appendRow([
      new Date(),
      uniqueId,
      toUpperSafe(payload.crewId),
      toUpperSafe(payload.crewName),
      toUpperSafe(payload.crewDesignation),
      toUpperSafe(payload.issueDate),
      toUpperSafe(payload.toTime),
      toUpperSafe(payload.direction),
      toUpperSafe(payload.serviceType),
      toUpperSafe(payload.walkiTalki),
      toUpperSafe(payload.detonator),
      toUpperSafe(payload.fsd)
    ]);
    var newRow = targetSheet.getLastRow();
    // Column W (23) = SPARE BA
    targetSheet.getRange(newRow, 23).setValue(toUpperSafe(payload.spareBa || ""));
    syncMatchColumnsForRow(targetSheet, newRow);
    logAccessAttempt(userEmail, "SUBMIT_ISSUE", "SUCCESS", "UniqueId:" + uniqueId);
    return jsonResponse({
      status: "success",
      uniqueId: uniqueId,
      submittedBy: userEmail
    });
  } catch (err) {
    logAccessAttempt("", "SUBMIT_ERROR", "FAILED", err.toString());
    return jsonResponse({ status: "error", message: err.toString() });
  } finally {
    if (lockAcquired) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}