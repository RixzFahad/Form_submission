/************ CONFIG ************/
const SPREADSHEET_ID = "16pjvSdeymdcfLqjOXb2Jiw-c0OiVDfZ-NbzMDMbTZg";
const SHEET_NAME     = "Client_request";  // main data tab
const LOG_SHEET_NAME = "Submission_log";  // optional log tab (auto-created)
const NOTIFY_EMAIL   = "warmachine007ak@gmail.com";

// Drive folder for uploads. Leave empty to auto-create once.
const DRIVE_FOLDER_ID = "";

// Rate-limit: max submissions per window per IP
const RATE_LIMIT_MAX    = 5;
const RATE_LIMIT_WINDOW = 600; // seconds (10 minutes)
/********************************/


/* ─── Web App entry point ─── */

function doGet() {
  try {
    var tpl = HtmlService.createTemplateFromFile("Index");
    return tpl.evaluate()
      .setTitle("Submit Your Business Problem")
      .addMetaTag("viewport", "width=device-width, initial-scale=1")
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    log_("ERROR", "doGet failed: " + err);
    return HtmlService.createHtmlOutput(
      "<h2>Something went wrong. Please try again later.</h2>"
    );
  }
}


/* ─── Include partials (Styles.html, Script.html) ─── */

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


/* ─── Submit handler (called from frontend) ─── */

/**
 * Called from the frontend via google.script.run
 * data = { name, email, phone, businessType, urgency, problem, attachments[], voice, userAgent }
 * Always returns { ok: Boolean, message: String }
 */
function submitProblem(data) {
  try {
    // ── Guard: data must be an object ──
    if (!data || typeof data !== "object") {
      return fail_("Invalid submission data.");
    }

    // ── Sanitize inputs ──
    var name         = safe_(data.name,         2,   120);
    var email        = safe_(data.email,        5,   254);
    var phone        = safe_(data.phone,        8,   20);
    var businessType = safe_(data.businessType, 1,   60);
    var urgency      = safe_(data.urgency,      1,   30);
    var problem      = safe_(data.problem,      20,  2000);
    var userAgent    = (data.userAgent || "").toString().substring(0, 500);

    // ── Validate required fields ──
    if (!name)         return fail_("Name is required (min 2 characters).");
    if (!email || !isValidEmail_(email)) return fail_("A valid email is required.");
    if (!phone)        return fail_("Phone is required (min 8 characters).");
    if (!businessType) return fail_("Business type is required.");
    if (!urgency)      return fail_("Urgency is required.");
    if (!problem)      return fail_("Problem description is required (min 20 characters).");

    // ── Rate limiting by IP ──
    if (isRateLimited_()) {
      log_("WARN", "Rate-limited submission from " + email);
      return fail_("Too many submissions. Please wait a few minutes and try again.");
    }

    // ── Open sheet ──
    var ss    = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      throw new Error('Sheet tab "' + SHEET_NAME + '" not found.');
    }

    // ── Upload attachments to Drive ──
    var folder    = getOrCreateFolder_();
    var fileLinks = [];
    if (Array.isArray(data.attachments)) {
      data.attachments.forEach(function (att) {
        if (!att || !att.base64) return;
        try {
          var blob = Utilities.newBlob(
            Utilities.base64Decode(att.base64),
            att.mimeType || "application/octet-stream",
            att.name || "file-" + Date.now()
          );
          var file = folder.createFile(blob);
          fileLinks.push(file.getUrl());
        } catch (e) {
          log_("WARN", "Attachment upload failed: " + e);
        }
      });
    }

    // ── Upload voice note (optional) ──
    var voiceLink = "";
    if (data.voice && data.voice.base64) {
      try {
        var v     = data.voice;
        var vBlob = Utilities.newBlob(
          Utilities.base64Decode(v.base64),
          v.mimeType || "audio/webm",
          v.name || "voice-" + Date.now() + ".webm"
        );
        var vFile = folder.createFile(vBlob);
        voiceLink = vFile.getUrl();
      } catch (e) {
        log_("WARN", "Voice upload failed: " + e);
      }
    }

    // ── Write row to Google Sheet ──
    var timestamp = new Date();
    sheet.appendRow([
      timestamp,
      name,
      email,
      phone,
      businessType,
      urgency,
      problem,
      fileLinks.join(", "),
      voiceLink,
      userAgent,
      "new"          // status column
    ]);

    // ── Email notification (non-blocking) ──
    try {
      var subject = "New Business Request — " + name + " (" + urgency + ")";
      var body = [
        "New submission received:",
        "",
        "Name: "          + name,
        "Email: "         + email,
        "Phone: "         + phone,
        "Business Type: " + businessType,
        "Urgency: "       + urgency,
        "",
        "Problem:",
        problem,
        "",
        "Files:",
        fileLinks.length ? fileLinks.join("\n") : "None",
        "",
        "Voice:",
        voiceLink || "None",
        "",
        "Time: " + timestamp
      ].join("\n");

      MailApp.sendEmail(NOTIFY_EMAIL, subject, body);
    } catch (mailErr) {
      log_("WARN", "Email notification failed: " + mailErr);
    }

    log_("INFO", "Submission OK from " + email);
    return { ok: true, message: "✅ Submitted successfully! We'll contact you soon." };

  } catch (err) {
    log_("ERROR", "submitProblem: " + err);
    return fail_("Server error. Please try again or contact support.");
  }
}


/* ─── Helpers ─── */

/**
 * Sanitize and length-check a string.
 * Returns trimmed string if within bounds, or empty string on failure.
 */
function safe_(value, minLen, maxLen) {
  var s = (value || "").toString().trim();
  if (s.length < (minLen || 0)) return "";
  if (maxLen && s.length > maxLen) s = s.substring(0, maxLen);
  return s;
}

/** Basic email format check */
function isValidEmail_(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

/** Convenience: build a failure response */
function fail_(message) {
  return { ok: false, message: message || "Unknown error." };
}


/* ─── Rate Limiting (CacheService, per-IP approximation) ─── */

function isRateLimited_() {
  try {
    // In Apps Script web apps we don't have direct IP access,
    // but we can approximate per-session using Session.getActiveUser() or
    // a temporary user key. We use the effective user email as the key.
    var key = "rate_" + (Session.getTemporaryActiveUserKey() || "anon");
    var cache = CacheService.getScriptCache();
    var raw   = cache.get(key);
    var count = raw ? parseInt(raw, 10) : 0;

    if (count >= RATE_LIMIT_MAX) {
      return true; // blocked
    }

    cache.put(key, String(count + 1), RATE_LIMIT_WINDOW);
    return false;
  } catch (e) {
    // If CacheService fails, don't block the user
    log_("WARN", "Rate-limit check failed: " + e);
    return false;
  }
}


/* ─── Drive folder (upload destination) ─── */

function getOrCreateFolder_() {
  if (DRIVE_FOLDER_ID) return DriveApp.getFolderById(DRIVE_FOLDER_ID);

  var props    = PropertiesService.getScriptProperties();
  var existing = props.getProperty("UPLOAD_FOLDER_ID");
  if (existing) {
    try { return DriveApp.getFolderById(existing); } catch (_) { /* deleted? recreate */ }
  }

  var folder = DriveApp.createFolder("Business-Intake-Uploads");
  props.setProperty("UPLOAD_FOLDER_ID", folder.getId());
  return folder;
}


/* ─── Logging ─── */

/**
 * Log to console AND optionally to a "Submission_log" sheet tab.
 * @param {string} level  INFO | WARN | ERROR
 * @param {string} msg
 */
function log_(level, msg) {
  var line = "[" + level + "] " + new Date().toISOString() + " " + msg;
  console.log(line);

  try {
    var ss       = SpreadsheetApp.openById(SPREADSHEET_ID);
    var logSheet = ss.getSheetByName(LOG_SHEET_NAME);
    if (!logSheet) {
      logSheet = ss.insertSheet(LOG_SHEET_NAME);
      logSheet.appendRow(["Timestamp", "Level", "Message"]);
    }
    logSheet.appendRow([new Date(), level, msg]);
  } catch (_) {
    // If sheet logging fails, console.log is our fallback (already done above)
  }
}
