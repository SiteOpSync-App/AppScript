// Tabs used (row 1 = headers):
//  Users:    A Name | B PIN | C Status ("Active") | D Role | E-L invoice details | M Invoicing | N Invoice History
//  Sites:    A SiteID | B SiteName | C Latitude | D Longitude | E RadiusMetres (blank = default) | F Status ("Active" or "Inactive") | G Main Contractor | H Project Number | I Address / Postcode | J Installer | K Payment Setup (JSON: stages, rates per m2)
//  AuditLog: A Timestamp | B Name | C Action | D Site ID | E Site Name | F Status | G Reason | H Dist | I Google Maps Link
//            | J Check-Out Time | K Check-Out Dist | L Check-Out Map | M User Comments | N Admin Comments | O Check-In Method | P Check-Out Method
//  QAReports:   A Timestamp | B Inspector | C Site ID | D Site Name | E Overall | F Checks | G Photos | H Check Photos | I Additional Notes | J Report Type | K Main Contractor | L Project Number | M Installer | N Address | O Installation Ref | P Phase | Q Elevation / Level | R Drawings | S Ad Hoc | T Installation ID
//  QAQuestions: A ID | B Question | C Description | D Status | E Report | F Answer Type | G Mandatory | H Photo Required On
//  Installations: A ID | B Site ID | C Product | D Reference | E Phase | F Elevation / Level | G Drawings | H Status | I Length (mm) | J Height (mm) | K Price Override  (set up by the office)
//  InstallStages: A Install ID | B Stage ID | C Completed | D By   (one row per ticked payment stage)
//  Applications: A App ID | B Site ID | C No | D Created | E By | F Status | G Responded | H Notes
//  ProjectInvoices: A Invoice No | B Site ID | C App ID | D Date | E By | F Net | G Retention % | H Retention | I VAT % | J VAT | K CIS % | L CIS | M Total due | N Reverse charge | O Notes | P Status | Q Lines (JSON)
//  Diary: A Entry ID | B Date | C Person | D Site ID | E Site Name | F Status (Draft/Submitted) | G Notes | H Before photos (JSON of Drive file ids) | I After photos | J Created | K Submitted | L Updated
//  ApplicationLines: A Line ID | B App ID | C Install ID | D Stage ID | E Installation | F Product | G Stage | H Percent | I Amount | J Carried | K Agreed (blank/Yes/No) | L Invoice ID
//
// One row per successful check-in. The next successful check-out (same person, same site, same date)
// is written onto that same row (columns J-L, and P if method is provided). Failed attempts always get their own row.
// Anyone still checked in after 23:00 is closed automatically (see autoCloseOpenSessions).

var MAX_RADIUS_METRES = 125;      // DEFAULT radius, used when a site has no RadiusMetres set (Sites column E)
var AUTO_LOGOUT_TIME = "23:00";   // 24h HH:mm, script time zone
var ADMIN_CONTACT = "Emma";          // named in the "site inactive" message shown to people scanning
var DIARY_FOLDER = "Site Diary Photos";   // Drive folder for daily diary photos
var DIARY_REQUIRE_PHOTOS = true;         // a submitted diary entry needs at least one before and one after photo (set false to relax)
var PHOTO_FOLDER = "Site QA Photos";  // Drive folder for QA photos (give each client copy its own name if they share one Google account)
var SCRIPT_VERSION = "1.25.0";    // CURRENT RELEASE. Keep in step with APP_VERSION in app.js and admin.js (see README.md)
var foundRow_ = 0;                // Users sheet row of the person who just logged in
var foundRole_ = "Contractor";    // set by findUser_ (Users column D)

function doPost(e) {
  try {
    return handleRequest_(e);
  } catch (err) {
    // Return JSON instead of a Google error page so the app can show a message
    return json_({ status: "FAILED", reason: "Server error: " + err.message });
  }
}

function handleRequest_(e) {
  var data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ status: "FAILED", reason: "Bad request" });
  }

  if (data.type === "admin") return adminOp_(data);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var type = data.type || "log";
  var pinEntered = String(data.pin || "").trim();
  var action = data.action === "Check-Out" ? "Check-Out" : "Check-In";

  // 1. Verify PIN in 'Users' tab
  var contractorName = findUser_(ss, pinEntered);

  if (!contractorName) {
    return json_({ status: "FAILED", reason: "Invalid or Inactive PIN" });
  }

  var feat = features_(ss);   // which sections this client has switched on (see FEATURE SWITCHES at the end)

  // PIN-only check (used by the keypad screen)
  if (type === "verify") {
    if (foundRole_ === "Admin") {
      if (pinEntered.length < 6) {
        return json_({ status: "FAILED", reason: "Admin PINs must be at least 6 digits. Update it in the Users tab." });
      }
      var token = Utilities.getUuid() + Utilities.getUuid().replace(/-/g, "");
      CacheService.getScriptCache().put("admin:" + token, contractorName, 3600);
      return json_({ status: "SUCCESS", name: contractorName, role: "Admin", token: token });
    }
    var tz = Session.getScriptTimeZone();
    var today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    var auditSheet = ss.getSheetByName("AuditLog");
    var openRow = findOpenSession_(auditSheet, contractorName, "", today, tz);
    var checkedIn = openRow > 0;
    var checkedInSiteId = checkedIn ? String(auditSheet.getRange(openRow, 4).getValue()).trim() : "";
    return json_({ status: "SUCCESS", name: contractorName, role: foundRole_, checkedIn: checkedIn, checkedInSiteId: checkedInSiteId, sites: activeSites_(ss), canInvoice: userSettings_(ss, contractorName).invoicing, features: feat });
  }

  var needFeature = FEATURE_BY_TYPE[type];
  if (needFeature && !feat[needFeature]) return json_({ status: "FAILED", reason: "That feature isn't switched on for your account" });

  if (type === "hours" || type === "invoice" || type === "myInvoices" || type === "myDetails" || type === "saveDetails") {
    if (foundRole_ !== "Contractor" && foundRole_ !== "Contractor/QA") {
      return json_({ status: "FAILED", reason: "Your account doesn't have access to hours and invoices" });
    }
    if (type === "myInvoices") return handleMyInvoices_(ss, contractorName);
    if (type === "myDetails") return json_({ status: "SUCCESS", details: detailsAt_(ss, foundRow_) });
    if (type === "saveDetails") return handleSaveDetails_(ss, data);
    return type === "hours" ? handleHours_(ss, data, contractorName) : handleInvoice_(ss, data, contractorName);
  }

  // Installation progress (payment stages): open to every non-admin role. No prices are ever sent to the phone.
  if (type === "progressList") return json_(progressList_(ss, String(data.siteId || "").trim()));
  if (type === "stageSet") return handleStageSet_(ss, data, contractorName);

  // Daily diary: open to every non-admin role (including QA-only people)
  if (type === "diaryToday") return json_(diaryToday_(ss, contractorName));
  if (type === "diarySave") return handleDiarySave_(ss, data, contractorName);
  if (type === "diaryPhotos") return json_(diaryPhotosFor_(ss, data, contractorName));
  if (type === "diaryDiscard") return handleDiaryDiscard_(ss, data, contractorName);

  // Role limits are enforced here as well as in the app
  var isQa = type === "qa" || type === "qaQuestions" || type === "qaInstalls";
  if (isQa && foundRole_ === "Contractor") {
    return json_({ status: "FAILED", reason: "Your account doesn't have QA access" });
  }
  if (!isQa && foundRole_ === "QA") {
    return json_({ status: "FAILED", reason: "Your account doesn't have site attendance access" });
  }
  if (type === "qaQuestions") {
    if (data.viaProgress) {   // the Progress page only opens the questions once every stage is ticked
      var gateMsg = progressGate_(ss, String(data.installId || "").trim());
      if (gateMsg) return json_({ status: "FAILED", reason: gateMsg });
    }
    return json_({ status: "SUCCESS", questions: activeQuestions_(ss, String(data.reportType || "")) });
  }
  if (type === "qaInstalls") return json_({ status: "SUCCESS", installs: activeInstalls_(ss, String(data.siteId || "").trim()) });
  if (type === "qa") return handleQa_(ss, data, contractorName);

  // Scans saved on the phone while it had no signal, sent later
  var qid = data.queueId ? "q:" + String(data.queueId).slice(0, 60) : "";
  if (qid && CacheService.getScriptCache().get(qid)) {
    return json_({ status: "SUCCESS", reason: "", name: contractorName, duplicate: true });   // already recorded, the reply was lost
  }
  var when = null;
  if (data.queued) {
    var ct = Number(data.clientTime), nowMs = Date.now();
    if (!isFinite(ct) || ct > nowMs + 120000 || ct < nowMs - 864e5) {
      return json_({ status: "FAILED", reason: "This saved scan is over 24 hours old or has an invalid time, so it was not recorded" });
    }
    when = new Date(ct);
  }

  // Lock so two scans can't pair up with the same row at the same time
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return processScan_(ss, data, contractorName, action, when, qid);
  } finally {
    lock.releaseLock();
  }
}

function scanMethod_(data) {
  var m = String((data && data.method) || "").trim().toLowerCase();
  if (m === "qr") return "QR";
  if (m === "dropdown") return "Dropdown";
  return "";
}

function ensureAuditMethodHeaders_(sheet) {
  if (sheet.getRange(1, 15).getValue() === "" && sheet.getRange(1, 16).getValue() === "") {
    sheet.getRange(1, 15, 1, 2).setValues([["Check-In Method", "Check-Out Method"]]);
  }
}

function processScan_(ss, data, contractorName, action, when, qid) {
  var tz = Session.getScriptTimeZone();
  var now = when || new Date();   // queued scans use the time they were actually scanned
  var mark = function () { if (qid) CacheService.getScriptCache().put(qid, "1", 21600); };
  var status = "SUCCESS";
  var failureReason = "";
  var distanceText = "N/A";
  var mapsFormula = "N/A";
  var scannedSiteId = String(data.siteId || "").trim();
  var siteName = "N/A";
  var method = scanMethod_(data);

  // 2. Verify Site ID, site active, and distance from site
  var siteData = ss.getSheetByName("Sites").getDataRange().getValues();
  var siteFound = false;

  for (var j = 1; j < siteData.length; j++) {
    if (String(siteData[j][0]).trim() === scannedSiteId) {
      siteFound = true;
      siteName = String(siteData[j][1]).trim();
      var targetLat = Number(siteData[j][2]);
      var targetLng = Number(siteData[j][3]);
      var siteActive = String(siteData[j][5]).trim().toLowerCase();
      var radius = Number(siteData[j][4]);               // each site sets its own radius (column E)
      if (!isFinite(radius) || radius <= 0) radius = MAX_RADIUS_METRES;

      var userLat = data.latitude;
      var userLng = data.longitude;
      var hasGps = typeof userLat === "number" && typeof userLng === "number";
      var distMeters = 0;

      // Always record where they were, even if the attempt fails
      if (hasGps) {
        distMeters = Math.round(calculateDistance(userLat, userLng, targetLat, targetLng));
        distanceText = distMeters + "m";
        var rawUrl = "https://www.google.com/maps?q=" + userLat + "," + userLng;
        mapsFormula = '=HYPERLINK("' + rawUrl + '", "📍 View Location")';
      }

      if (siteActive !== "active" && siteActive !== "true") {
        status = "FAILED";
        failureReason = "Site inactive, please speak to " + ADMIN_CONTACT + " if this is incorrect";
      } else if (!hasGps) {
        status = "FAILED";
        failureReason = "GPS Location Disabled";
      } else if (distMeters > radius) {
        status = "FAILED";
        failureReason = "Out of Bounds (" + distMeters + "m from site, limit " + radius + "m)";
      }
      break;
    }
  }

  if (!siteFound) {
    status = "FAILED";
    failureReason = "Unrecognised Site QR Code";
  }

  // 3. Pair check-outs with the open check-in; block double check-ins
  if (status === "SUCCESS") {
    var sheet = ss.getSheetByName("AuditLog");
    var today = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    var openRow = findOpenSession_(sheet, contractorName, scannedSiteId, today, tz);

    if (action === "Check-Out") {
      if (openRow) {
        var inTime = sheet.getRange(openRow, 1).getValue();
        if (inTime instanceof Date && now <= inTime) {
          return json_({ status: "FAILED", reason: "The check-out time is before the check-in time" });
        }
        // Same line as the check-in: J Check-Out Time, K Check-Out Dist, L Check-Out Map, P Check-Out Method
        sheet.getRange(openRow, 10, 1, 3).setValues([[now, distanceText, mapsFormula]]);
        if (method) {
          ensureAuditMethodHeaders_(sheet);
          sheet.getRange(openRow, 16).setValue(method);
        }
        if (when) {
          var cm = sheet.getRange(openRow, 13);
          cm.setValue((String(cm.getValue()) + " Checked out offline, sent later.").trim());
        }
        mark();
        return json_({ status: "SUCCESS", reason: "", name: contractorName });
      }
      if (data.manual) {
        // "I forgot to check in": record the check-out on its own row, flagged as manual
        return logManualCheckout_(sheet, data, contractorName, scannedSiteId, siteName, distanceText, mapsFormula, tz);
      }
      // Nothing is logged here: the app asks "did you mean to check in?"
      return json_({ status: "NO_CHECK_IN", reason: "Not checked in at this site today", name: contractorName });
    } else if (openRow) {
      // Nothing is logged here: the app asks "did you mean to check out?"
      return json_({ status: "ALREADY_CHECKED_IN", reason: "Already checked in at this site today", name: contractorName });
    }
  }

  // 4. Record audit log row (new check-ins, and every failed attempt)
  if (when && status === "SUCCESS" && action === "Check-In") {
    failureReason = "Scanned offline, sent later (scan time " + Utilities.formatDate(when, tz, "HH:mm") + ")";
  }
  // Successful hours AND failed scans (out of range, GPS off, unknown or inactive site) go in the AuditLog.
  // Wrong PIN entries are not stored.
  appendLog_(ss, contractorName, action, scannedSiteId, siteName, status, failureReason, distanceText, mapsFormula, when, method);
  mark();

  return json_({ status: status, reason: failureReason, name: contractorName, logged: true });
}

// Check-out with no check-in. Location has already been verified by the QR or dropdown scan.
// Row is flagged MANUAL so it stands out from normal check-ins. The person's comment
// (which should include their check-in time and the reason) goes in the Comment column.
function logManualCheckout_(sheet, data, name, siteId, siteName, distanceText, mapsFormula, tz) {
  var comment = String(data.comment || "").trim().slice(0, 300);
  if (!comment) {
    return json_({ status: "FAILED", reason: "Please explain why you didn't check in" });
  }

  var now = new Date();
  var checkInValue = "Not recorded";
  var reason = "No check-in recorded (forgot to scan)";
  var outMethod = scanMethod_(data);

  ensureAuditMethodHeaders_(sheet);
  // A "Not recorded" | ... | F MANUAL | G reason | H,I n/a | J-L check-out | M comment | N admin | O in-method | P out-method
  sheet.appendRow([
    checkInValue, name, "Check-In (manual)", safe_(siteId), safe_(siteName),
    "MANUAL", reason, "N/A", "N/A", now, distanceText, mapsFormula, safe_(comment), "", "", outMethod
  ]);
  return json_({ status: "SUCCESS", reason: "", name: name });
}

// Most recent successful check-in today, for this person (and site, unless siteId is blank), with no check-out yet.
// Returns the sheet row number, or 0 if none.
function findOpenSession_(sheet, name, siteId, todayStr, tz) {
  var last = sheet.getLastRow();
  if (last < 2) return 0;

  var start = Math.max(2, last - 499);            // only look at the latest 500 rows
  var rows = sheet.getRange(start, 1, last - start + 1, 10).getValues();

  for (var i = rows.length - 1; i >= 0; i--) {
    var r = rows[i];
    if (!(r[0] instanceof Date)) continue;
    var rowDay = Utilities.formatDate(r[0], tz, "yyyy-MM-dd");
    if (rowDay < todayStr) break;                 // older than today: nothing further up can match
    if (rowDay === todayStr &&
        String(r[1]).trim() === name &&
        r[2] === "Check-In" &&
        (!siteId || String(r[3]).trim() === siteId) &&
        r[5] === "SUCCESS" &&
        r[9] === "") {
      return start + i;
    }
  }
  return 0;
}

// Runs automatically every night (see setupAutoLogoutTrigger).
// Closes any check-in with no check-out once its day's 23:00 cut-off has passed.
function autoCloseOpenSessions() {
  var tz = Session.getScriptTimeZone();
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("AuditLog");

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var last = sheet.getLastRow();
    if (last < 2) return;

    var start = Math.max(2, last - 999);          // latest 1000 rows
    var rows = sheet.getRange(start, 1, last - start + 1, 10).getValues();
    var now = new Date();

    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      if (!(r[0] instanceof Date)) continue;
      if (r[2] !== "Check-In" || r[5] !== "SUCCESS" || r[9] !== "") continue;

      var day = Utilities.formatDate(r[0], tz, "yyyy-MM-dd");
      var cutoff = Utilities.parseDate(day + " " + AUTO_LOGOUT_TIME, tz, "yyyy-MM-dd HH:mm");
      if (now < cutoff) continue;                 // that day's cut-off hasn't happened yet

      var closeTime = r[0] > cutoff ? r[0] : cutoff;   // never earlier than the check-in itself
      sheet.getRange(start + i, 10, 1, 4).setValues([[
        closeTime, "N/A", "N/A", "Failed to log out - auto logged out at " + AUTO_LOGOUT_TIME
      ]]);
    }
  } finally {
    lock.releaseLock();
  }
}

// Run this ONCE by hand from the editor to schedule the nightly auto log-out.
// Google runs it at some point between 23:00 and 23:30.
function setupAutoLogoutTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === "autoCloseOpenSessions") ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("autoCloseOpenSessions")
    .timeBased()
    .everyDays(1)
    .atHour(23)
    .nearMinute(15)
    .create();
}

function findUser_(ss, pin) {
  if (!/^\d{4,8}$/.test(pin)) return null;
  var rows = ss.getSheetByName("Users").getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    // Sheets drops leading zeros on numeric PINs, so pad back to 4 digits
    var stored = String(rows[i][1]).trim().padStart(4, "0");
    var active = String(rows[i][2]).trim().toLowerCase() === "active";
    if (stored === pin && active) {
      var role = String(rows[i][3]).toLowerCase().replace(/\s+/g, "");
      foundRow_ = i + 1;
      foundRole_ = role === "admin" ? "Admin"
                 : role === "qa" ? "QA"
                 : (role === "contractor/qa" || role === "qa/contractor") ? "Contractor/QA"
                 : "Contractor";   // blank or anything else = Contractor
      return String(rows[i][0]).trim();
    }
  }
  return null;
}

function appendLog_(ss, name, action, siteId, siteName, status, reason, distance, mapsFormula, when, method) {
  // The PIN is deliberately not logged
  var sheet = ss.getSheetByName("AuditLog");
  var m = method || "";
  var inMethod = action === "Check-In" ? m : "";
  var outMethod = action === "Check-Out" ? m : "";
  if (inMethod || outMethod) ensureAuditMethodHeaders_(sheet);
  sheet.appendRow([
    when || new Date(), name, action, safe_(siteId), safe_(siteName), status, reason, distance, mapsFormula,
    "", "", "", "", "", inMethod, outMethod
  ]);
}

// Stops scanned text starting with = + - @ being run as a formula in the sheet
function safe_(v) {
  v = String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function json_(obj) {
  obj.version = SCRIPT_VERSION;
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Haversine distance (metres)
function calculateDistance(lat1, lon1, lat2, lon2) {
  var R = 6371000;
  var dLat = (lat2 - lat1) * Math.PI / 180;
  var dLon = (lon2 - lon1) * Math.PI / 180;
  var a = Math.sin(dLat / 2) * Math.sin(dLat / 2) +
          Math.cos(lat1 * Math.PI / 180) * Math.cos(lat2 * Math.PI / 180) *
          Math.sin(dLon / 2) * Math.sin(dLon / 2);
  var c = 2 * Math.atan2(Math.sqrt(a), Math.sqrt(1 - a));
  return R * c;
}

// ===================== ADMIN API =====================
// Every admin request carries a session token issued at PIN login (valid 1 hour, refreshed on use).

function adminOp_(data) {
  var cache = CacheService.getScriptCache();
  var admin = cache.get("admin:" + data.token);
  if (!admin) return json_({ status: "FAILED", reason: "Session expired, please log in again", expired: true });
  cache.put("admin:" + data.token, admin, 3600);
  var needAdmin = FEATURE_BY_OP[data.op];
  if (needAdmin && !features_(SpreadsheetApp.getActiveSpreadsheet())[needAdmin]) return json_({ status: "FAILED", reason: "That feature isn't switched on for this account" });

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return json_(adminDispatch_(SpreadsheetApp.getActiveSpreadsheet(), data, admin));
  } finally {
    lock.releaseLock();
  }
}

function fail_(msg) { return { status: "FAILED", reason: msg }; }

function adminDispatch_(ss, d, admin) {
  var tz = Session.getScriptTimeZone();
  var fmt = "yyyy-MM-dd HH:mm";

  if (["qList", "qSave", "qDelete", "qMove"].indexOf(d.op) >= 0) return qaAdminOp_(ss, d);
  if (["iList", "iSave", "iDelete"].indexOf(d.op) >= 0) return installAdminOp_(ss, d);
  if (d.op === "paySave") return paySave_(ss, d);
  if (["diaryList", "diaryView", "diaryDelete"].indexOf(d.op) >= 0) return diaryAdminOp_(ss, d);
  if (["appList", "appGenerate", "appRespond", "appDelete", "invCreate", "invCancel"].indexOf(d.op) >= 0) return appAdminOp_(ss, d, admin);
  if (d.op === "stageSet") return stageSetCore_(ss, String(d.installId || "").trim(), String(d.stageId || "").trim(), d.done === true, admin);

  if (d.op === "list") {
    var read = function (name, n) {
      var vals = ss.getSheetByName(name).getDataRange().getValues();
      return vals.slice(1).map(function (r, i) {
        var a = r.slice(0, n).map(String);
        while (a.length < n) a.push("");
        return { row: i + 2, v: a };
      }).filter(function (x) { return x.v[0] !== ""; });
    };
    return { status: "SUCCESS", Users: read("Users", 14), Sites: read("Sites", 11), features: features_(ss) };
  }

  if (d.op === "save" || d.op === "delete") {
    var tab = d.tab, ncols = tab === "Users" ? 14 : tab === "Sites" ? 11 : 0;
    if (!ncols) return fail_("Unknown tab");
    var sh = ss.getSheetByName(tab);

    if (d.op === "delete") {
      if (String(sh.getRange(d.row, 1).getValue()).trim() !== d.key) return fail_("Row has changed, refresh and try again");
      if (tab === "Users") {
        var all = sh.getDataRange().getValues().slice(1);
        var admins = all.filter(function (r) { return String(r[3]).trim().toLowerCase() === "admin"; }).length;
        if (String(sh.getRange(d.row, 4).getValue()).trim().toLowerCase() === "admin" && admins <= 1) return fail_("You can't delete the last admin");
      }
      sh.deleteRow(d.row);
      return { status: "SUCCESS" };
    }

    var v = (d.values || []).slice(0, ncols).map(function (x) { return String(x).trim(); });
    while (v.length < ncols) v.push("");
    if (tab === "Sites" && !v[0]) v[0] = v[1];   // new sites: the Site ID is filled in automatically from the name
    if (tab === "Users") { v[12] = v[12] === "Off" ? "Off" : "On"; v[13] = v[13] === "Off" ? "Off" : "On"; }
    var err = validate_(sh, tab, v, d.row || 0);
    if (err) return fail_(err);
    if (tab === "Sites") { v[2] = Number(v[2]); v[3] = Number(v[3]); v[4] = v[4] === "" ? MAX_RADIUS_METRES : Number(v[4]); }
    v = v.map(function (x) { return typeof x === "string" ? safe_(x) : x; });

    var row = d.row || sh.getLastRow() + 1;
    if (tab === "Users") {
      sh.getRange(row, 2).setNumberFormat("@");        // keep PIN as text (leading zeros)
      sh.getRange(row, 5, 1, 8).setNumberFormat("@");  // keep company numbers, phone etc. as text
      if (sh.getRange(1, 5).getValue() === "") {
        sh.getRange(1, 5, 1, 8).setValues([["Business Name", "Address", "Company Reg No", "VAT No", "UTR (CIS)", "Email", "Phone", "Payment Details"]]);
      }
      if (sh.getRange(1, 13).getValue() === "") sh.getRange(1, 13, 1, 2).setValues([["Invoicing", "Invoice History"]]);
    }
    if (tab === "Sites" && sh.getRange(1, 7).getValue() === "") sh.getRange(1, 7, 1, 5).setValues([["Main Contractor", "Project Number", "Address / Postcode", "Installer", "Payment Setup"]]);
    sh.getRange(row, 1, 1, ncols).setValues([v]);
    return { status: "SUCCESS" };
  }

  if (d.op === "logs") {
    var sheet = ss.getSheetByName("AuditLog"), last = sheet.getLastRow();
    if (last < 2) return { status: "SUCCESS", rows: [] };
    var start = Math.max(2, last - 2999);
    var vals = sheet.getRange(start, 1, last - start + 1, 16).getValues();
    var forms = sheet.getRange(start, 1, last - start + 1, 16).getFormulas();   // map links are HYPERLINK formulas
    var rows = [];
    vals.forEach(function (r, i) {
      var f = r.map(function (c) { return c instanceof Date ? Utilities.formatDate(c, tz, fmt) : String(c === undefined ? "" : c); });
      f[8] = mapUrl_(forms[i][8], f[8]);     // check-in map link
      f[11] = mapUrl_(forms[i][11], f[11]);  // check-out map link
      var day = (f[0].match(/^\d{4}-\d\d-\d\d/) || f[9].match(/^\d{4}-\d\d-\d\d/) || [""])[0];
      if (day && day >= d.from && day <= d.to) rows.push({ row: start + i, v: f });
    });
    return { status: "SUCCESS", rows: rows };
  }

  // Shifts with no check-out, or closed automatically at the nightly cut-off
  if (d.op === "attention") {
    var asheet = ss.getSheetByName("AuditLog"), alast = asheet.getLastRow();
    if (alast < 2) return { status: "SUCCESS", rows: [] };
    var astart = Math.max(2, alast - 2999);
    var avals = asheet.getRange(astart, 1, alast - astart + 1, 16).getValues();
    var todayStr = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
    var aout = [];
    avals.forEach(function (r, i) {
      if (!(r[0] instanceof Date) || r[2] !== "Check-In" || r[5] !== "SUCCESS") return;
      var issue = "";
      if (r[9] === "") {
        if (Utilities.formatDate(r[0], tz, "yyyy-MM-dd") < todayStr) issue = "No check-out";
      } else if (String(r[12]).indexOf("Failed to log out") === 0) {
        issue = "Auto logged out at " + AUTO_LOGOUT_TIME;
      }
      if (!issue) return;
      var f = r.map(function (c) { return c instanceof Date ? Utilities.formatDate(c, tz, fmt) : String(c === undefined ? "" : c); });
      aout.push({ row: astart + i, v: f, issue: issue });
    });
    return { status: "SUCCESS", rows: aout };
  }

  if (d.op === "addShift") {
    var ush = ss.getSheetByName("Users").getDataRange().getValues().slice(1);
    var who = String(d.name || "").trim();
    if (!ush.some(function (r) { return String(r[0]).trim() === who; })) return fail_("Choose an employee");
    var site = null;
    ss.getSheetByName("Sites").getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[0]).trim() === String(d.siteId)) site = { id: String(r[0]).trim(), name: String(r[1]).trim() };
    });
    if (!site) return fail_("Choose a site");
    if (!d.checkIn || !d.checkOut) return fail_("Enter both the check-in and check-out time");
    var sIn = Utilities.parseDate(d.checkIn, tz, fmt), sOut = Utilities.parseDate(d.checkOut, tz, fmt);
    if (sOut <= sIn) return fail_("Check-out must be after check-in");
    var sNote = "[Added by " + admin + " " + Utilities.formatDate(new Date(), tz, fmt) + "]";
    var sExtra = String(d.adminComment || "").trim().slice(0, 300);
    var logSh = ss.getSheetByName("AuditLog");
    ensureAuditMethodHeaders_(logSh);
    logSh.appendRow([
      sIn, who, "Check-In", safe_(site.id), safe_(site.name), "ADMIN UPDATED", "Shift added by admin", "N/A", "N/A",
      sOut, "N/A", "N/A", "", safe_(sNote + (sExtra ? " - " + sExtra : "")), "Admin", "Admin"
    ]);
    return { status: "SUCCESS" };
  }

  if (d.op === "editLog" || d.op === "deleteLog") {
    var log = ss.getSheetByName("AuditLog");
    if (String(log.getRange(d.row, 2).getValue()).trim() !== d.key) return fail_("Row has changed, refresh and try again");
    if (d.op === "deleteLog") {
      log.deleteRow(d.row);
      return { status: "SUCCESS" };
    }
    var inT = d.checkIn ? Utilities.parseDate(d.checkIn, tz, fmt) : null;
    var outT = d.checkOut ? Utilities.parseDate(d.checkOut, tz, fmt) : null;
    if (inT && outT && outT <= inT) return fail_("Check-out must be after check-in");
    if (inT) {
      log.getRange(d.row, 1).setValue(inT);
      ensureAuditMethodHeaders_(log);
      log.getRange(d.row, 15).setValue("Admin");
    }
    if (outT) {
      log.getRange(d.row, 10).setValue(outT);
      ensureAuditMethodHeaders_(log);
      log.getRange(d.row, 16).setValue("Admin");
    }
    // Once a finished row has been edited by an admin its status becomes ADMIN UPDATED.
    // (Rows still open keep their status so QR check-out and the 23:00 auto log-out keep working.)
    var curStatus = String(log.getRange(d.row, 6).getValue());
    if ((curStatus === "SUCCESS" || curStatus === "MANUAL") && log.getRange(d.row, 10).getValue() !== "") {
      log.getRange(d.row, 6).setValue("ADMIN UPDATED");
    }
    // Column N (Admin Comments): "[Edited by Name yyyy-MM-dd HH:mm] - whatever the admin typed"
    var extra = String(d.adminComment || "").trim().slice(0, 300);
    var note = "[Edited by " + admin + " " + Utilities.formatDate(new Date(), tz, fmt) + "]" + (extra ? " - " + extra : "");
    log.getRange(d.row, 14).setValue(safe_(note));
    return { status: "SUCCESS" };
  }

  if (d.op === "invList") {
    var ish = ss.getSheetByName("Invoices");
    if (!ish || ish.getLastRow() < 2) return { status: "SUCCESS", rows: [] };
    var iout = [];
    ish.getDataRange().getValues().slice(1).forEach(function (r, i) {
      var f = [];
      for (var k = 0; k < 10; k++) f.push(r[k] instanceof Date ? Utilities.formatDate(r[k], tz, k === 1 ? fmt : "yyyy-MM-dd") : String(r[k] === undefined ? "" : r[k]));
      var day = f[1].slice(0, 10);
      if (day && day >= d.from && day <= d.to) iout.push({ row: i + 2, v: f });
    });
    return { status: "SUCCESS", rows: iout };
  }

  if (d.op === "delInvoice") {
    var dsh = ss.getSheetByName("Invoices");
    if (!dsh || d.row < 2 || d.row > dsh.getLastRow() || String(dsh.getRange(d.row, 1).getValue()).trim() !== String(d.key)) {
      return fail_("Invoice has changed, refresh and try again");
    }
    dsh.deleteRow(d.row);
    return { status: "SUCCESS" };
  }

  // Project overview: every installation with the latest QA report against it, plus reports not tied to a listed installation
  if (d.op === "projectOverview") {
    var psite = String(d.siteId || "").trim();
    var pinst = allInstalls_(ss).filter(function (i) { return i.siteId === psite; });
    var preps = [], psh = ss.getSheetByName("QAReports");
    if (psh && psh.getLastRow() >= 2) {
      var pl = psh.getLastRow(), pst = Math.max(2, pl - 1999);
      psh.getRange(pst, 1, pl - pst + 1, 20).getValues().forEach(function (r, i) {
        if (String(r[2]).trim() !== psite) return;
        preps.push({ row: pst + i, v: qaRowV_(r, tz), pid: String(r[19] || "").trim(), prod: String(r[9] || "Windows").trim(), ref: String(r[14] || "").trim().toLowerCase() });
      });
    }
    var used = {};
    var pOut = pinst.map(function (i) {
      var mine = preps.filter(function (p) {
        return p.pid ? p.pid === i.id : (p.prod === i.product && p.ref && p.ref === i.ref.toLowerCase());   // reports from before installation ids are matched on product + reference
      });
      mine.forEach(function (p) { used[p.row] = true; });
      var last = mine.length ? mine[mine.length - 1] : null;
      return { id: i.id, product: i.product, ref: i.ref, phase: i.phase, level: i.level, drawings: i.drawings, active: i.active,
               count: mine.length, last: last ? { row: last.row, v: last.v } : null };
    });
    var other = preps.filter(function (p) { return !used[p.row]; }).map(function (p) { return { row: p.row, v: p.v }; });
    return { status: "SUCCESS", installs: pOut, other: other.reverse() };
  }

  if (d.op === "qaList") {
    var qs = ss.getSheetByName("QAReports");
    if (!qs || qs.getLastRow() < 2) return { status: "SUCCESS", rows: [] };
    var qLast = qs.getLastRow(), qStart = Math.max(2, qLast - 999);
    var qv = qs.getRange(qStart, 1, qLast - qStart + 1, 19).getValues();
    var qOut = [];
    qv.forEach(function (r, i) {
      var ts = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, fmt) : String(r[0]);
      var day = ts.slice(0, 10);
      if (day >= d.from && day <= d.to) {
        var n = (String(r[6]).match(/\/d\/[\w-]+/g) || []).length;
        try { JSON.parse(String(r[7] || "[]")).forEach(function (a) { n += (a || []).length; }); } catch (err) {}
        qOut.push({ row: qStart + i, v: [ts, String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5]), n, String(r[8] || ""), String(r[9] || ""), String(r[10] || ""), String(r[11] || ""), String(r[12] || ""), String(r[13] || ""), String(r[14] || ""), String(r[15] || ""), String(r[16] || ""), String(r[17] || ""), String(r[18] || "")] });
      }
    });
    return { status: "SUCCESS", rows: qOut };
  }

  if (d.op === "qaPhotos") {
    // Photos are read with the script owner's Drive access, so admins don't need Drive sharing to see them
    var ps = ss.getSheetByName("QAReports");
    if (!ps || d.row < 2 || d.row > ps.getLastRow()) return fail_("Report not found");
    var pid = qaPhotoIds_(ps, d.row);
    var general = [], perCheck = [], found = 0;
    pid.general.slice(0, 6).forEach(function (id) { var u = qaReadPhoto_(id); if (u) { general.push(u); found++; } });
    pid.perCheck.slice(0, 40).forEach(function (arr) {
      var list = [];
      (arr || []).slice(0, 3).forEach(function (id) { var u = qaReadPhoto_(id); if (u) { list.push(u); found++; } });
      perCheck.push(list);
    });
    if (!found) return fail_("The photos could not be opened. Check the Site QA Photos folder in Drive.");
    return { status: "SUCCESS", photos: general, checkPhotos: perCheck };
  }

  if (d.op === "delQa" || d.op === "delQaPhotos") {
    // Deleting a report (or just its photos) moves the photo files to the Drive bin, which frees the space once the bin empties
    var qsh = ss.getSheetByName("QAReports");
    if (!qsh || d.row < 2 || d.row > qsh.getLastRow() || String(qsh.getRange(d.row, 2).getValue()).trim() !== String(d.key)) {
      return fail_("Report has changed, refresh and try again");
    }
    var qp = qaPhotoIds_(qsh, d.row), qIds = qp.general.slice();
    qp.perCheck.forEach(function (arr) { (arr || []).forEach(function (id) { qIds.push(id); }); });
    var trashed = 0;
    qIds.forEach(function (id) { try { DriveApp.getFileById(id).setTrashed(true); trashed++; } catch (err) {} });
    if (d.op === "delQa") qsh.deleteRow(d.row);
    else {
      qsh.getRange(d.row, 7).setValue("Photos deleted by " + admin + " on " + Utilities.formatDate(new Date(), tz, "yyyy-MM-dd"));
      qsh.getRange(d.row, 8).setValue("[]");
    }
    return { status: "SUCCESS", trashed: trashed };
  }

  return fail_("Unknown request");
}

// Pull the web address out of =HYPERLINK("url", "label"); otherwise return the cell text (e.g. "N/A")
function mapUrl_(formula, shown) {
  var m = String(formula).match(/HYPERLINK\("([^"]+)"/);
  return m ? m[1] : shown;
}

function validate_(sh, tab, v, row) {
  var existing = sh.getDataRange().getValues();
  if (tab === "Sites" ? !v[1] : !v[0]) return tab === "Sites" ? "Site name is required" : "Name is required";
  var valid = ["Active", "Inactive"];
  if (tab === "Users") {
    if (!/^\d{4,8}$/.test(v[1])) return "PIN must be 4 to 8 digits";
    if (valid.indexOf(v[2]) < 0) return "Status must be Active or Inactive";
    if (!v[3]) return "Choose at least one role";
    if (["Contractor", "QA", "Contractor/QA", "Admin"].indexOf(v[3]) < 0) return "Role must be Contractor, QA, Contractor/QA or Admin";
    for (var k = 4; k < 12; k++) {
      if (String(v[k] || "").length > (k === 5 || k === 11 ? 300 : 80)) return "One of the details is too long";
    }
    if (v[9] && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v[9])) return "That email address doesn't look right";
    if (v[3] === "Admin" && v[1].length < 6) return "Admin PINs must be at least 6 digits";
    for (var i = 1; i < existing.length; i++) {
      if (i + 1 !== row && String(existing[i][1]).trim().padStart(4, "0") === v[1].padStart(4, "0")) return "That PIN is already used";
    }
  } else {
    var lat = Number(v[2]), lng = Number(v[3]);
    if (v[2] === "" || v[3] === "" || !isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) return "Latitude and longitude must be valid numbers";
    if (valid.indexOf(v[5]) < 0) return "Status must be Active or Inactive";
    for (var m = 6; m < 10; m++) {
      if (String(v[m] || "").length > (m === 8 ? 200 : 80)) return "One of the project details is too long";
    }
    if (String(v[10] || "").length > 8000) return "Payment setup is too long";
    var rad = v[4] === "" ? MAX_RADIUS_METRES : Number(v[4]);
    if (!isFinite(rad) || rad < 20 || rad > 5000) return "Radius must be between 20 and 5000 metres";
    for (var j = 1; j < existing.length; j++) {
      if (j + 1 !== row && (String(existing[j][0]).trim() === v[0] || String(existing[j][1]).trim().toLowerCase() === v[1].toLowerCase())) return "A site with that name already exists";
    }
  }
  return "";
}

// ===================== QUALITY ASSURANCE =====================
// Reports go to the "QAReports" tab (created automatically); photos go to a Drive folder "Site QA Photos".
// Run setupQaFolder once from the editor to grant Drive permission, then deploy a new version.

function activeSites_(ss) {
  return ss.getSheetByName("Sites").getDataRange().getValues().slice(1)
    .filter(function (r) { return String(r[0]).trim() && ["active", "true"].indexOf(String(r[5]).trim().toLowerCase()) >= 0; })
    .map(function (r) { return { id: String(r[0]).trim(), name: String(r[1]).trim() || String(r[0]).trim(), contractor: String(r[6] || "").trim(), projectNo: String(r[7] || "").trim(), address: String(r[8] || "").trim(), installer: String(r[9] || "").trim() }; });
}

function qaFolder_() {
  var it = DriveApp.getFoldersByName(PHOTO_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
}

function setupQaFolder() {
  Logger.log("Photos folder: " + qaFolder_().getUrl());
}

function handleQa_(ss, data, name) {
  var siteId = String(data.siteId || "").trim();
  var site = activeSites_(ss).filter(function (s) { return s.id === siteId; })[0];
  if (!site) return json_({ status: "FAILED", reason: "Please choose a valid, active project" });

  // A listed installation (set up by the office) decides the product and details; otherwise it is an ad hoc entry typed by the inspector
  var inst = null, instId = String(data.installId || "").trim();
  if (instId) {
    inst = allInstalls_(ss).filter(function (i) { return i.id === instId && i.siteId === siteId; })[0];
    if (!inst) return json_({ status: "FAILED", reason: "That installation is no longer available, please choose it again" });
  }
  var reportType = inst ? inst.product : String(data.reportType || "");
  if (QA_REPORTS.indexOf(reportType) < 0) return json_({ status: "FAILED", reason: "Please choose the report type" });
  var clip = function (x, n) { return String(x || "").replace(/\s+/g, " ").trim().slice(0, n); };
  var det = inst ? { ref: inst.ref, phase: inst.phase, level: inst.level, drawings: inst.drawings }
                 : { ref: clip(data.ref, 80), phase: clip(data.phase, 40), level: clip(data.level, 60), drawings: clip(data.drawings, 200) };
  if (!det.ref) return json_({ status: "FAILED", reason: "Please enter a reference for the installation" });
  if (data.viaProgress) {   // QA from the Progress page needs every stage ticked first
    var gate = progressGate_(ss, inst ? inst.id : "");
    if (gate) return json_({ status: "FAILED", reason: gate });
  }

  var checks = Array.isArray(data.checks) ? data.checks.slice(0, 40) : [];
  if (!checks.length) return json_({ status: "FAILED", reason: "No checks were submitted" });

  var qdef = {};
  allQuestions_(ss).forEach(function (q) { qdef[q.id] = q; });
  var overall = "PASS", lines = [], checkPhotos = [], seen = {};
  for (var i = 0; i < checks.length; i++) {
    var c = checks[i], q = qdef[String(c.qid || "")], res = String(c.result || "");
    var type = q ? q.type : "PASSFAIL";
    var allowed = type === "ACCEPT" ? ["ACCEPT", "DECLINE"] : type === "TEXT" ? ["TEXT"] : ["PASS", "FAIL", "NA"];
    if (allowed.indexOf(res) < 0) return json_({ status: "FAILED", reason: "Invalid check result" });
    if (res === "FAIL" || res === "DECLINE") overall = "FAIL";
    var title = q ? q.title : String(c.item || "").slice(0, 80);   // a question deleted while the form was open keeps the wording the person saw
    var notes = String(c.notes || "").replace(/\s+/g, " ").trim().slice(0, type === "TEXT" ? 500 : 300);
    if (type === "TEXT" && !notes) return json_({ status: "FAILED", reason: "Please answer \"" + title + "\"" });
    var photoOn = q ? q.photoOn : ["PASS", "FAIL"];
    var cp = res === "NA" ? [] : (Array.isArray(c.photos) ? c.photos.slice(0, 3) : []);
    if (res !== "NA" && photoOn.indexOf(res) >= 0 && !cp.length) return json_({ status: "FAILED", reason: "Please add a photo for \"" + title + "\"" });
    seen[String(c.qid || "")] = true;
    checkPhotos.push(cp);
    lines.push(title + ": " + (res === "NA" ? "N/A" : res) + (notes ? " - " + notes : ""));
  }
  var missing = activeQuestions_(ss, reportType).filter(function (q) { return q.mandatory && !seen[q.id]; })[0];
  if (missing) return json_({ status: "FAILED", reason: "Please answer \"" + missing.title + "\"" });

  var extra = String(data.extra || "").trim().slice(0, 500);
  var general = Array.isArray(data.photos) ? data.photos.slice(0, 6) : [];

  // check every photo before saving any of them
  var everyPhoto = general.slice();
  checkPhotos.forEach(function (arr) { everyPhoto = everyPhoto.concat(arr); });
  for (var p = 0; p < everyPhoto.length; p++) {
    var ph = everyPhoto[p];
    if (typeof ph !== "string" || ph.indexOf("data:image/jpeg;base64,") !== 0 || ph.length > 3000000) {
      return json_({ status: "FAILED", reason: "One of the photos could not be read" });
    }
  }

  var tz = Session.getScriptTimeZone(), stamp = Utilities.formatDate(new Date(), tz, "yyyyMMdd-HHmm");
  var checkIds = [], urls = [];
  if (everyPhoto.length) {
    var folder = qaFolder_();
    checkIds = checkPhotos.map(function (arr, i) {
      return arr.map(function (photo, n) { return qaSaveJpeg_(folder, photo, stamp, siteId, "Q" + (i + 1) + "_" + (n + 1)).getId(); });
    });
    urls = general.map(function (photo, n) { return qaSaveJpeg_(folder, photo, stamp, siteId, "extra_" + (n + 1)).getUrl(); });
  } else {
    checkIds = checkPhotos.map(function () { return []; });
  }

  var sh = ss.getSheetByName("QAReports");
  if (!sh) {
    sh = ss.insertSheet("QAReports");
    sh.appendRow(["Timestamp", "Inspector", "Site ID", "Site Name", "Overall", "Checks", "Photos", "Check Photos", "Additional Notes", "Report Type", "Main Contractor", "Project Number", "Installer", "Address", "Installation Ref", "Phase", "Elevation / Level", "Drawings", "Ad Hoc", "Installation ID"]);
    sh.setFrozenRows(1);
  }
  if (sh.getRange(1, 8).getValue() === "") sh.getRange(1, 8, 1, 2).setValues([["Check Photos", "Additional Notes"]]);
  if (sh.getRange(1, 10).getValue() === "") sh.getRange(1, 10).setValue("Report Type");
  if (sh.getRange(1, 11).getValue() === "") sh.getRange(1, 11, 1, 4).setValues([["Main Contractor", "Project Number", "Installer", "Address"]]);
  if (sh.getRange(1, 15).getValue() === "") sh.getRange(1, 15, 1, 5).setValues([["Installation Ref", "Phase", "Elevation / Level", "Drawings", "Ad Hoc"]]);
  if (sh.getRange(1, 20).getValue() === "") sh.getRange(1, 20).setValue("Installation ID");
  // G = extra photos (links), H = one list of photo file ids per check, I = additional notes, J = report type, K = main contractor (as it was when submitted)
  sh.appendRow([new Date(), name, safe_(siteId), safe_(site.name), overall, safe_(lines.join("\n")), urls.join("\n"), JSON.stringify(checkIds), safe_(extra), reportType, safe_(site.contractor), safe_(site.projectNo), safe_(site.installer), safe_(site.address),
                safe_(det.ref), safe_(det.phase), safe_(det.level), safe_(det.drawings), inst ? "No" : "Yes", inst ? inst.id : ""]);
  return json_({ status: "SUCCESS", reason: "", name: name });
}

function qaSaveJpeg_(folder, dataUrl, stamp, siteId, label) {
  var blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.split(",")[1]), "image/jpeg",
    "QA_" + stamp + "_" + siteId.replace(/[^\w-]/g, "_") + "_" + label + ".jpg");
  return folder.createFile(blob);
}

function qaReadPhoto_(id) {
  try {
    var b = DriveApp.getFileById(id).getBlob();
    return "data:" + b.getContentType() + ";base64," + Utilities.base64Encode(b.getBytes());
  } catch (err) { return null; }
}

// every photo file id on a report row: extra photos (column G) and the per-check photos (column H)
function qaPhotoIds_(sh, row) {
  var ids = (String(sh.getRange(row, 7).getValue()).match(/\/d\/[\w-]+/g) || []).map(function (m) { return m.slice(3); });
  var perCheck = [];
  try { perCheck = JSON.parse(String(sh.getRange(row, 8).getValue() || "[]")); } catch (err) {}
  return { general: ids, perCheck: perCheck };
}

// ===================== CONTRACTOR HOURS & INVOICES =====================
// Hours come from the AuditLog (completed shifts only). Invoices are saved on the "Invoices" tab.
// Shifts with no check-out, or auto-closed at 23:00 ("Failed to log out"), are not billable until an admin corrects them.

function validRange_(from, to) {
  var re = /^\d{4}-\d\d-\d\d$/;
  if (!re.test(from) || !re.test(to) || from > to) return false;
  return (new Date(to) - new Date(from)) / 864e5 <= 31;
}

function cell_(v, tz) {
  return v instanceof Date ? Utilities.formatDate(v, tz, "yyyy-MM-dd") : String(v);
}

function shiftsFor_(ss, name, from, to) {
  var tz = Session.getScriptTimeZone();
  var sh = ss.getSheetByName("AuditLog"), last = sh.getLastRow();
  var out = { shifts: [], incomplete: 0 };
  if (last < 2) return out;
  var start = Math.max(2, last - 2999);
  var vals = sh.getRange(start, 1, last - start + 1, 13).getValues();
  vals.forEach(function (r) {
    if (String(r[1]).trim() !== name) return;
    var status = String(r[5]);
    if (["SUCCESS", "MANUAL", "ADMIN UPDATED"].indexOf(status) < 0) return;
    if (!(r[0] instanceof Date)) return;
    var day = Utilities.formatDate(r[0], tz, "yyyy-MM-dd");
    if (day < from || day > to) return;
    var autoClosed = status === "SUCCESS" && String(r[12]).indexOf("Failed to log out") === 0;
    if (!(r[9] instanceof Date) || autoClosed) { out.incomplete++; return; }
    var mins = Math.round((r[9] - r[0]) / 60000);
    if (mins <= 0) return;
    out.shifts.push({
      day: day, site: String(r[4]) || String(r[3]),
      inT: Utilities.formatDate(r[0], tz, "HH:mm"), outT: Utilities.formatDate(r[9], tz, "HH:mm"), mins: mins
    });
  });
  return out;
}

function findInvoice_(ss, name, from, to) {
  var sh = ss.getSheetByName("Invoices");
  if (!sh || sh.getLastRow() < 2) return null;
  var tz = Session.getScriptTimeZone();
  var vals = sh.getDataRange().getValues();
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (String(r[2]).trim() === name && cell_(r[3], tz) === from && cell_(r[4], tz) === to) {
      var days = [];
      try { days = JSON.parse(String(r[8])); } catch (err) {}
      return { row: i + 1, id: String(r[0]), submitted: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, "yyyy-MM-dd HH:mm") : String(r[1]), days: days };
    }
  }
  return null;
}

function userDetails_(ss, name) {
  var rows = ss.getSheetByName("Users").getDataRange().getValues().slice(1);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === name) {
      var r = rows[i].map(String);
      return { business: r[4] || "", address: r[5] || "", regNo: r[6] || "", vat: r[7] || "", utr: r[8] || "", email: r[9] || "", phone: r[10] || "", payment: r[11] || "" };
    }
  }
  return {};
}

// Users columns M (Invoicing) and N (Invoice History): anything other than "Off" means on
function userSettings_(ss, name) {
  var rows = ss.getSheetByName("Users").getDataRange().getValues().slice(1);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === name) {
      return {
        invoicing: String(rows[i][12] || "").trim().toLowerCase() !== "off",
        history: String(rows[i][13] || "").trim().toLowerCase() !== "off"
      };
    }
  }
  return { invoicing: true, history: true };
}

function handleHours_(ss, data, name) {
  var from = String(data.from || ""), to = String(data.to || "");
  if (!validRange_(from, to)) return json_({ status: "FAILED", reason: "Invalid dates" });
  var res = shiftsFor_(ss, name, from, to);
  return json_({ status: "SUCCESS", shifts: res.shifts, incomplete: res.incomplete, invoice: findInvoice_(ss, name, from, to), details: userDetails_(ss, name), canInvoice: userSettings_(ss, name).invoicing, history: userSettings_(ss, name).history });
}

function handleInvoice_(ss, data, name) {
  if (!userSettings_(ss, name).invoicing) return json_({ status: "FAILED", reason: "Invoicing is switched off for your account" });
  var tz = Session.getScriptTimeZone();
  var from = String(data.from || ""), to = String(data.to || "");
  if (!validRange_(from, to)) return json_({ status: "FAILED", reason: "Invalid dates" });

  var perDay = {};
  shiftsFor_(ss, name, from, to).shifts.forEach(function (s) { perDay[s.day] = (perDay[s.day] || 0) + s.mins; });

  var rates = data.rates || {}, days = [], totalHours = 0, totalAmount = 0;
  var t0 = new Date(from + "T12:00:00Z").getTime();
  var n = Math.round((new Date(to + "T12:00:00Z").getTime() - t0) / 864e5) + 1;
  for (var i = 0; i < n; i++) {
    var day = new Date(t0 + i * 864e5).toISOString().slice(0, 10);
    var hours = Math.round((perDay[day] || 0) / 60 * 100) / 100;
    if (!hours) continue;
    var rate = Number(rates[day]);
    if (!isFinite(rate) || rate <= 0 || rate > 1000) {
      return json_({ status: "FAILED", reason: "Please enter an hourly rate for " + day.slice(8, 10) + "/" + day.slice(5, 7) });
    }
    rate = Math.round(rate * 100) / 100;
    var total = Math.round(hours * rate * 100) / 100;
    days.push({ date: day, hours: hours, rate: rate, total: total });
    totalHours += hours;
    totalAmount += total;
  }
  if (!days.length) return json_({ status: "FAILED", reason: "There are no completed hours in this period to invoice" });
  totalHours = Math.round(totalHours * 100) / 100;
  totalAmount = Math.round(totalAmount * 100) / 100;

  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sh = ss.getSheetByName("Invoices");
    if (!sh) {
      sh = ss.insertSheet("Invoices");
      sh.appendRow(["Invoice ID", "Submitted", "Contractor", "Period From", "Period To", "Total Hours", "Total Amount", "Status", "Breakdown", "Details"]);
      sh.setFrozenRows(1);
    }
    var now = new Date();
    var existing = findInvoice_(ss, name, from, to);   // resubmitting the same period updates that invoice
    var id = existing ? existing.id : "INV-" + Utilities.formatDate(now, tz, "yyMMdd-HHmmss");
    var row = existing ? existing.row : sh.getLastRow() + 1;
    sh.getRange(row, 4, 1, 2).setNumberFormat("@");   // keep period dates as text
    var details = userDetails_(ss, name);   // snapshot, so later edits to the user don't change past invoices
    if (sh.getRange(1, 10).getValue() === "") sh.getRange(1, 10).setValue("Details");
    sh.getRange(row, 1, 1, 10).setValues([[id, now, safe_(name), from, to, totalHours, totalAmount, "Submitted", JSON.stringify(days), JSON.stringify(details)]]);
    return json_({
      status: "SUCCESS",
      invoice: { id: id, contractor: name, from: from, to: to, submitted: Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm"), days: days, totalHours: totalHours, totalAmount: totalAmount, details: details }
    });
  } finally {
    lock.releaseLock();
  }
}

// UK tax year runs 6 April to 5 April. Contractors see the current and the previous tax year of invoices
// (so they can do year-to-date totals and still have last year's figures for their tax return).
function taxYearStart_(day) {
  var y = Number(day.slice(0, 4));
  return (day.slice(5) >= "04-06" ? y : y - 1) + "-04-06";
}

function handleMyInvoices_(ss, name) {
  var tz = Session.getScriptTimeZone();
  var set = userSettings_(ss, name);
  if (!set.invoicing) return json_({ status: "FAILED", reason: "Invoicing is switched off for your account" });

  var list = [];
  var sh = ss.getSheetByName("Invoices");
  if (sh && sh.getLastRow() > 1) {
    sh.getDataRange().getValues().slice(1).forEach(function (r) {
      if (String(r[2]).trim() !== name) return;
      var days = [], details = {};
      try { days = JSON.parse(String(r[8])); } catch (err) {}
      try { details = JSON.parse(String(r[9] || "{}")); } catch (err) {}
      list.push({
        id: String(r[0]),
        submitted: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, "yyyy-MM-dd HH:mm") : String(r[1]),
        contractor: name, from: cell_(r[3], tz), to: cell_(r[4], tz),
        totalHours: Number(r[5]), totalAmount: Number(r[6]), status: String(r[7]), days: days, details: details
      });
    });
  }
  list.sort(function (a, b) { return a.submitted < b.submitted ? 1 : -1; });   // newest first

  if (!set.history) {   // history switched off for this person: show the most recent invoice only
    return json_({ status: "SUCCESS", history: false, invoices: list.slice(0, 1) });
  }

  var thisStart = taxYearStart_(Utilities.formatDate(new Date(), tz, "yyyy-MM-dd"));
  var lastStart = (Number(thisStart.slice(0, 4)) - 1) + "-04-06";
  var out = { thisStart: thisStart, lastStart: lastStart, thisHours: 0, thisTotal: 0, lastHours: 0, lastTotal: 0 };
  var shown = list.filter(function (inv) { return inv.to >= lastStart; });
  shown.forEach(function (inv) {
    if (inv.to >= thisStart) { out.thisHours += inv.totalHours; out.thisTotal += inv.totalAmount; }
    else { out.lastHours += inv.totalHours; out.lastTotal += inv.totalAmount; }
  });
  ["thisHours", "thisTotal", "lastHours", "lastTotal"].forEach(function (k) { out[k] = Math.round(out[k] * 100) / 100; });
  return json_({ status: "SUCCESS", history: true, invoices: shown, taxYear: out });
}

// ===================== CONTRACTOR'S OWN DETAILS =====================
// A contractor can edit the invoice details in Users columns E-L for their own row only.
// Name, PIN, status, roles and invoicing settings can only be changed by an admin.

function detailsAt_(ss, row) {
  var r = ss.getSheetByName("Users").getRange(row, 1, 1, 14).getValues()[0].map(String);
  return { business: r[4] || "", address: r[5] || "", regNo: r[6] || "", vat: r[7] || "", utr: r[8] || "", email: r[9] || "", phone: r[10] || "", payment: r[11] || "" };
}

function handleSaveDetails_(ss, data) {
  if (!foundRow_) return json_({ status: "FAILED", reason: "Could not find your record" });
  var d = data.details || {};
  var vals = [d.business, d.address, d.regNo, d.vat, d.utr, d.email, d.phone, d.payment].map(function (x) { return String(x || "").trim(); });
  for (var k = 0; k < 8; k++) {
    if (vals[k].length > (k === 1 || k === 7 ? 300 : 80)) return json_({ status: "FAILED", reason: "One of the details is too long" });
  }
  if (vals[5] && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(vals[5])) return json_({ status: "FAILED", reason: "That email address doesn't look right" });

  var sh = ss.getSheetByName("Users");
  var rng = sh.getRange(foundRow_, 5, 1, 8);
  rng.setNumberFormat("@");
  rng.setValues([vals.map(safe_)]);
  if (sh.getRange(1, 5).getValue() === "") {
    sh.getRange(1, 5, 1, 8).setValues([["Business Name", "Address", "Company Reg No", "VAT No", "UTR (CIS)", "Email", "Phone", "Payment Details"]]);
  }
  return json_({ status: "SUCCESS", details: detailsAt_(ss, foundRow_) });
}

// ===================== QA CHECKLIST (editable by admins) =====================
// QAQuestions tab: A ID | B Question | C Description | D Status | E Report | F Answer type | G Mandatory | H Photo required on
// Report = Windows / Curtain Walling. Answer type = PASSFAIL / ACCEPT / TEXT. Photo required on = e.g. "PASS,FAIL" or "NONE".
// Blank cells in E-H on older rows mean: Windows, PASSFAIL, mandatory, photo on PASS and FAIL.
// A submitted report stores the question wording as plain text at the time it was completed,
// so editing, re-ordering or deleting questions never changes reports that already exist.

var QA_REPORTS = ["Windows", "Doors", "Curtain Walling"];
var QA_PHOTO_VALUES = { PASSFAIL: ["PASS", "FAIL"], ACCEPT: ["ACCEPT", "DECLINE"], TEXT: ["TEXT"] };

function qaQuestionsSheet_(ss) {
  var sh = ss.getSheetByName("QAQuestions");
  if (!sh) {
    sh = ss.insertSheet("QAQuestions");
    sh.appendRow(["ID", "Question", "Description", "Status", "Report", "Answer Type", "Mandatory", "Photo Required On"]);
    sh.setFrozenRows(1);
    [["frame", "Frame Installation Check", "Verify frame plumb, level, and square.", "Active", "Windows", "PASSFAIL", "Yes", "PASS,FAIL"],
     ["seals", "Weather Seals & Gaskets", "Inspect external and internal seals for integrity.", "Active", "Windows", "PASSFAIL", "Yes", "PASS,FAIL"],
     ["hardware", "Hardware Functionality", "Confirm correct operation of all window/door hardware.", "Active", "Windows", "PASSFAIL", "Yes", "PASS,FAIL"]
    ].forEach(function (r) { sh.appendRow(r); });
  }
  if (sh.getRange(1, 5).getValue() === "") {
    sh.getRange(1, 5, 1, 4).setValues([["Report", "Answer Type", "Mandatory", "Photo Required On"]]);
  }
  return sh;
}

function qDef_(r, row) {
  var type = String(r[5] || "").trim().toUpperCase();
  if (!QA_PHOTO_VALUES[type]) type = "PASSFAIL";
  var report = String(r[4] || "").trim();
  if (QA_REPORTS.indexOf(report) < 0) report = "Windows";
  var ph = String(r[7] || "").trim().toUpperCase(), photoOn;
  if (ph === "NONE") photoOn = [];
  else if (ph) photoOn = ph.split(",").map(function (x) { return x.trim(); }).filter(function (x) { return QA_PHOTO_VALUES[type].indexOf(x) >= 0; });
  else photoOn = type === "TEXT" ? [] : QA_PHOTO_VALUES[type].slice();
  return { row: row, id: String(r[0]).trim(), title: String(r[1]).trim(), desc: String(r[2] || "").trim(),
           active: String(r[3] || "").trim().toLowerCase() !== "inactive", report: report, type: type,
           mandatory: String(r[6] || "").trim().toLowerCase() !== "no", photoOn: photoOn };
}

function allQuestions_(ss) {
  var rows = qaQuestionsSheet_(ss).getDataRange().getValues().slice(1), out = [];
  rows.forEach(function (r, i) {
    if (!String(r[0]).trim() || !String(r[1]).trim()) return;
    out.push(qDef_(r, i + 2));
  });
  return out;
}

function activeQuestions_(ss, report) {
  return allQuestions_(ss).filter(function (q) { return q.active && (!report || q.report === report); })
    .map(function (q) { return { id: q.id, title: q.title, desc: q.desc, type: q.type, mandatory: q.mandatory, photoOn: q.photoOn }; });
}

function qaAdminOp_(ss, d) {
  var sh = qaQuestionsSheet_(ss);

  if (d.op === "qList") {
    var out = [];
    sh.getDataRange().getValues().slice(1).forEach(function (r, i) {
      if (!String(r[0]).trim()) return;
      var q = qDef_(r, i + 2);
      out.push({ row: i + 2, v: [q.id, q.title, q.desc, q.active ? "Active" : "Inactive", q.report, q.type, q.mandatory ? "Yes" : "No", q.photoOn.join(",") || "NONE"] });
    });
    return { status: "SUCCESS", rows: out };
  }

  if (d.op === "qSave") {
    var title = String(d.title || "").trim().slice(0, 80);
    if (!title) return fail_("Question is required");
    var report = String(d.report || ""), type = String(d.qtype || "");
    if (QA_REPORTS.indexOf(report) < 0) return fail_("Choose a report");
    if (!QA_PHOTO_VALUES[type]) return fail_("Choose an answer type");
    var photo = String(d.photo || "").split(",").filter(function (x) { return QA_PHOTO_VALUES[type].indexOf(x) >= 0; }).join(",") || "NONE";
    var rowVals = [null, safe_(title), safe_(String(d.desc || "").trim().slice(0, 200)),
                   d.status === "Inactive" ? "Inactive" : "Active", report, type, d.mandatory === "No" ? "No" : "Yes", photo];
    if (d.row) {
      if (String(sh.getRange(d.row, 1).getValue()).trim() !== String(d.key)) return fail_("Question has changed, refresh and try again");
      rowVals[0] = String(d.key);
    } else {
      rowVals[0] = (title.toLowerCase().replace(/[^a-z0-9]+/g, "-").slice(0, 20) || "q") + "-" + Date.now().toString(36);
    }
    sh.getRange(d.row || sh.getLastRow() + 1, 1, 1, 8).setValues([rowVals]);
    return { status: "SUCCESS" };
  }

  if (d.op === "qDelete") {
    if (!d.row || d.row < 2 || String(sh.getRange(d.row, 1).getValue()).trim() !== String(d.key)) return fail_("Question has changed, refresh and try again");
    sh.deleteRow(d.row);
    return { status: "SUCCESS" };
  }

  if (d.op === "qMove") {
    var vals = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 8).getValues();
    var idx = d.row - 2;
    if (idx < 0 || idx >= vals.length) return fail_("Question not found");
    var rep = qDef_(vals[idx], d.row).report, step = Number(d.dir) < 0 ? -1 : 1, j = idx + step;
    while (j >= 0 && j < vals.length && qDef_(vals[j], j + 2).report !== rep) j += step;   // swap with the next question in the same report
    if (j < 0 || j >= vals.length) return { status: "SUCCESS" };
    sh.getRange(d.row, 1, 1, 8).setValues([vals[j]]);
    sh.getRange(j + 2, 1, 1, 8).setValues([vals[idx]]);
    return { status: "SUCCESS" };
  }

  return fail_("Unknown request");
}

// ===================== INSTALLATIONS (set up by the office, chosen in the QA form) =====================
// Installations tab: A ID | B Site ID | C Product | D Reference | E Phase | F Elevation / Level | G Drawings | H Status
// Submitted reports keep a copy of these details, so editing or deleting an installation never changes old reports.

function installSheet_(ss) {
  var sh = ss.getSheetByName("Installations");
  if (!sh) {
    sh = ss.insertSheet("Installations");
    sh.appendRow(["ID", "Site ID", "Product", "Reference", "Phase", "Elevation / Level", "Drawings", "Status", "Length (mm)", "Height (mm)", "Price Override"]);
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 8).setNumberFormat("@");   // keep references like 4404 as text
  }
  if (sh.getRange(1, 9).getValue() === "") sh.getRange(1, 9, 1, 3).setValues([["Length (mm)", "Height (mm)", "Price Override"]]);
  return sh;
}

function allInstalls_(ss) {
  var out = [];
  installSheet_(ss).getDataRange().getValues().slice(1).forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    out.push({ row: i + 2, id: String(r[0]).trim(), siteId: String(r[1]).trim(), product: String(r[2]).trim(),
               ref: String(r[3]).trim(), phase: String(r[4]).trim(), level: String(r[5]).trim(), drawings: String(r[6]).trim(),
               active: String(r[7] || "").trim().toLowerCase() !== "inactive",
               lenMm: Number(r[8]) || 0, hgtMm: Number(r[9]) || 0, override: Number(r[10]) || 0 });
  });
  return out;
}

function activeInstalls_(ss, siteId) {
  return allInstalls_(ss).filter(function (i) { return i.active && i.siteId === siteId && QA_REPORTS.indexOf(i.product) >= 0; })
    .map(function (i) { return { id: i.id, product: i.product, ref: i.ref, phase: i.phase, level: i.level, drawings: i.drawings }; });
}

function installAdminOp_(ss, d) {
  var sh = installSheet_(ss);

  if (d.op === "iList") {
    var setups = {}, done = doneStages_(ss), out = [];
    allInstalls_(ss).forEach(function (inst) {
      if (!(inst.siteId in setups)) setups[inst.siteId] = siteSetup_(ss, inst.siteId);
      var calc = calcInstall_(inst, setups[inst.siteId]);
      out.push({ row: inst.row, area: calc.area, price: calc.price, done: done[inst.id] || [],
                 v: [inst.id, inst.siteId, inst.product, inst.ref, inst.phase, inst.level, inst.drawings, inst.active ? "Active" : "Inactive",
                     inst.lenMm || "", inst.hgtMm || "", inst.override || ""] });
    });
    return { status: "SUCCESS", rows: out };
  }

  if (d.op === "iSave") {
    var siteId = String(d.siteId || "").trim();
    var siteOk = ss.getSheetByName("Sites").getDataRange().getValues().slice(1).some(function (r) { return String(r[0]).trim() === siteId; });
    if (!siteOk) return fail_("Choose a project");
    var product = String(d.product || "");
    if (QA_REPORTS.indexOf(product) < 0) return fail_("Choose a product");
    var ref = String(d.ref || "").trim(), phase = String(d.phase || "").trim(), level = String(d.level || "").trim(), drawings = String(d.drawings || "").trim();
    if (!ref) return fail_("Reference is required");
    if (ref.length > 80 || phase.length > 40 || level.length > 60 || drawings.length > 200) return fail_("One of the details is too long");
    var num = function (x) { return String(x === undefined || x === null ? "" : x).trim() === "" ? 0 : Number(x); };
    var lenMm = num(d.lenMm), hgtMm = num(d.hgtMm), override = num(d.override);
    if (!isFinite(lenMm) || !isFinite(hgtMm) || lenMm < 0 || hgtMm < 0 || lenMm > 30000 || hgtMm > 30000) return fail_("Length and height must be in millimetres, up to 30000");
    if (!isFinite(override) || override < 0 || override > 10000000) return fail_("Price override must be a number");
    var vals = [null, siteId, product, safe_(ref), safe_(phase), safe_(level), safe_(drawings), d.status === "Inactive" ? "Inactive" : "Active",
                lenMm || "", hgtMm || "", override || ""];
    if (d.row) {
      if (d.row < 2 || String(sh.getRange(d.row, 1).getValue()).trim() !== String(d.key)) return fail_("Installation has changed, refresh and try again");
      vals[0] = String(d.key);
    } else {
      vals[0] = "inst-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    }
    var row = d.row || sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 8).setNumberFormat("@");
    sh.getRange(row, 9, 1, 3).setNumberFormat("0.##");
    sh.getRange(row, 1, 1, 11).setValues([vals]);
    return { status: "SUCCESS" };
  }

  if (d.op === "iDelete") {
    if (!d.row || d.row < 2 || String(sh.getRange(d.row, 1).getValue()).trim() !== String(d.key)) return fail_("Installation has changed, refresh and try again");
    sh.deleteRow(d.row);
    return { status: "SUCCESS" };
  }

  return fail_("Unknown request");
}

// One QAReports row as the list the dashboard uses: [time, inspector, site id, site name, overall, checks, photo count, notes,
// report type, contractor, project no, installer, address, installation ref, phase, level, drawings, ad hoc, installation id]
function qaRowV_(r, tz) {
  var ts = r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "yyyy-MM-dd HH:mm") : String(r[0]);
  var n = (String(r[6]).match(/\/d\/[\w-]+/g) || []).length;
  try { JSON.parse(String(r[7] || "[]")).forEach(function (a) { n += (a || []).length; }); } catch (err) {}
  var v = [ts, String(r[1]), String(r[2]), String(r[3]), String(r[4]), String(r[5]), n];
  for (var k = 8; k <= 19; k++) v.push(String(r[k] === undefined ? "" : r[k]));
  return v;
}

// ===================== PAYMENT STAGES & PRICING =====================
// Sites column K holds each project's payment setup as JSON: {"stages":[{"id","name","pct"}],"rates":{"Windows":n,"Doors":n,"Curtain Walling":n}}
// InstallStages tab: A Install ID | B Stage ID | C Completed | D By   (one row per ticked stage; unticking removes the row)
// Price = length x height (mm -> m2) x the project's rate for that product, unless the installation has a price override.

function stagesSheet_(ss) {
  var sh = ss.getSheetByName("InstallStages");
  if (!sh) {
    sh = ss.insertSheet("InstallStages");
    sh.appendRow(["Install ID", "Stage ID", "Completed", "By"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

// { installId: [stageId, ...] }
function doneStages_(ss) {
  var map = {}, sh = stagesSheet_(ss);
  if (sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var i = String(r[0]).trim(), s = String(r[1]).trim();
    if (!i || !s) return;
    if (!map[i]) map[i] = [];
    if (map[i].indexOf(s) < 0) map[i].push(s);
  });
  return map;
}

// The project's stages and rates, or null when stage tracking isn't set up for it
function siteSetup_(ss, siteId) {
  var rows = ss.getSheetByName("Sites").getDataRange().getValues().slice(1);
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i][0]).trim() !== siteId) continue;
    try {
      var s = JSON.parse(String(rows[i][10] || ""));
      if (s && Array.isArray(s.stages) && s.stages.length) return { stages: s.stages, rates: s.rates || {}, row: i + 2 };
    } catch (err) {}
    return null;
  }
  return null;
}

function calcInstall_(inst, setup) {
  var area = inst.lenMm > 0 && inst.hgtMm > 0 ? inst.lenMm * inst.hgtMm / 1e6 : 0;
  var price = inst.override > 0 ? inst.override : (setup && area ? area * (Number(setup.rates[inst.product]) || 0) : 0);
  return { area: Math.round(area * 10000) / 10000, price: Math.round(price * 100) / 100 };
}

// "" when every stage is ticked, otherwise the reason the QA inspection isn't available yet
function progressGate_(ss, installId) {
  var inst = allInstalls_(ss).filter(function (i) { return i.id === installId; })[0];
  if (!inst) return "Choose a listed installation";
  var setup = siteSetup_(ss, inst.siteId);
  if (!setup) return "Progress tracking isn't set up for this project";
  var done = doneStages_(ss)[inst.id] || [];
  var missing = setup.stages.filter(function (s) { return done.indexOf(s.id) < 0; });
  return missing.length ? "All stages must be ticked before the QA inspection" : "";
}

// What the phone shows: stages and ticks only, never prices
function progressList_(ss, siteId) {
  var site = activeSites_(ss).filter(function (s) { return s.id === siteId; })[0];
  if (!site) return { status: "FAILED", reason: "Please choose a valid, active project" };
  var setup = siteSetup_(ss, siteId);
  if (!setup) return { status: "SUCCESS", hasSetup: false, stages: [], installs: [] };
  var done = doneStages_(ss), qa = {}, tz = Session.getScriptTimeZone();
  var qsh = ss.getSheetByName("QAReports");
  if (qsh && qsh.getLastRow() >= 2) {
    var last = qsh.getLastRow(), st = Math.max(2, last - 1999);
    qsh.getRange(st, 1, last - st + 1, 20).getValues().forEach(function (r) {
      var id = String(r[19] || "").trim();
      if (id && String(r[2]).trim() === siteId) {
        qa[id] = { overall: String(r[4]), ts: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, "yyyy-MM-dd") : String(r[0]).slice(0, 10) };
      }
    });
  }
  var installs = allInstalls_(ss).filter(function (i) { return i.active && i.siteId === siteId && QA_REPORTS.indexOf(i.product) >= 0; })
    .map(function (i) { return { id: i.id, product: i.product, ref: i.ref, phase: i.phase, level: i.level, drawings: i.drawings, done: done[i.id] || [], qa: qa[i.id] || null }; });
  return { status: "SUCCESS", hasSetup: true, stages: setup.stages.map(function (s) { return { id: s.id, name: s.name }; }), installs: installs };
}

function stageSetCore_(ss, installId, stageId, done, who) {
  var inst = allInstalls_(ss).filter(function (i) { return i.id === installId; })[0];
  if (!inst || !inst.active) return fail_("That installation isn't available");
  var setup = siteSetup_(ss, inst.siteId);
  if (!setup) return fail_("Progress tracking isn't set up for this project");
  if (!setup.stages.some(function (s) { return s.id === stageId; })) return fail_("That stage no longer exists");
  var sh = stagesSheet_(ss), found = [];
  var vals = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues() : [];
  vals.forEach(function (r, i) { if (String(r[0]).trim() === installId && String(r[1]).trim() === stageId) found.push(i + 2); });
  if (!done && found.length) {   // a stage that is on an application (awaiting response or agreed) can't be unticked
    var appNo = {};
    allApps_(ss).forEach(function (a) { appNo[a.id] = a.no; });
    var hit = allAppLines_(ss).filter(function (l) { return l.installId === installId && l.stageId === stageId && l.agreed !== "No"; })[0];
    if (hit) return fail_("This stage is on Application " + (appNo[hit.appId] || "?") + " (" + (hit.agreed === "Yes" ? "agreed" : "awaiting a response") + "), so it can't be unticked");
  }
  if (done && !found.length) sh.appendRow([installId, stageId, new Date(), who]);
  if (!done) found.reverse().forEach(function (r) { sh.deleteRow(r); });
  return { status: "SUCCESS", done: doneStages_(ss)[installId] || [] };
}

function handleStageSet_(ss, data, name) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return json_(stageSetCore_(ss, String(data.installId || "").trim(), String(data.stageId || "").trim(), data.done === true, name));
  } finally {
    lock.releaseLock();
  }
}

function paySave_(ss, d) {
  var siteId = String(d.siteId || "").trim();
  var sh = ss.getSheetByName("Sites"), rows = sh.getDataRange().getValues(), row = 0;
  for (var i = 1; i < rows.length; i++) { if (String(rows[i][0]).trim() === siteId) row = i + 1; }
  if (!row) return fail_("Project not found");

  var stages = [], total = 0, seen = {};
  (Array.isArray(d.stages) ? d.stages : []).slice(0, 8).forEach(function (s) {
    var name = String(s.name || "").trim().slice(0, 40), pct = Math.round(Number(s.pct) * 100) / 100;
    if (!name) return;
    if (!isFinite(pct) || pct <= 0 || pct > 100) { stages = null; return; }
    if (stages === null) return;
    var sid = /^[\w-]{3,30}$/.test(String(s.id || "")) && !seen[s.id] ? String(s.id) : "st-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    seen[sid] = true;
    stages.push({ id: sid, name: safe_(name), pct: pct });
    total += pct;
  });
  if (stages === null) return fail_("Each stage needs a name and a percentage between 0 and 100");

  var value = "";
  if (stages.length) {
    if (Math.abs(total - 100) > 0.005) return fail_("The stage percentages must total 100 (they total " + Math.round(total * 100) / 100 + ")");
    var rates = {};
    for (var k = 0; k < QA_REPORTS.length; k++) {
      var rt = String((d.rates || {})[QA_REPORTS[k]] === undefined ? "" : d.rates[QA_REPORTS[k]]).trim();
      var rn = rt === "" ? 0 : Number(rt);
      if (!isFinite(rn) || rn < 0 || rn > 100000) return fail_("Rates must be numbers (pounds per square metre)");
      rates[QA_REPORTS[k]] = rn;
    }
    value = JSON.stringify({ stages: stages, rates: rates });
  }
  if (sh.getRange(1, 11).getValue() === "") sh.getRange(1, 11).setValue("Payment Setup");
  sh.getRange(row, 11).setNumberFormat("@").setValue(value);
  return { status: "SUCCESS" };
}

// ===================== APPLICATIONS FOR PAYMENT =====================
// Applications tab: A App ID | B Site ID | C No | D Created | E By | F Status ("Awaiting response" / "Responded") | G Responded | H Notes
// ApplicationLines tab: one row per claimed stage. Names, percentages and amounts are frozen when the application is generated.
// K Agreed: blank = awaiting the main contractor, Yes = agreed, No = declined (the stage is offered again on the next application).
// A new application takes every ticked stage that is not already awaiting a response or agreed.

function appSheets_(ss) {
  var a = ss.getSheetByName("Applications");
  if (!a) {
    a = ss.insertSheet("Applications");
    a.appendRow(["App ID", "Site ID", "No", "Created", "By", "Status", "Responded", "Notes"]);
    a.setFrozenRows(1);
  }
  var l = ss.getSheetByName("ApplicationLines");
  if (!l) {
    l = ss.insertSheet("ApplicationLines");
    l.appendRow(["Line ID", "App ID", "Install ID", "Stage ID", "Installation", "Product", "Stage", "Percent", "Amount", "Carried", "Agreed", "Invoice ID"]);
    l.setFrozenRows(1);
  }
  return { apps: a, lines: l };
}

function allAppLines_(ss) {
  var sh = appSheets_(ss).lines, out = [];
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    out.push({ row: i + 2, id: String(r[0]).trim(), appId: String(r[1]).trim(), installId: String(r[2]).trim(), stageId: String(r[3]).trim(),
               ref: String(r[4]), product: String(r[5]), stage: String(r[6]), pct: Number(r[7]) || 0, amount: Number(r[8]) || 0,
               carried: String(r[9]) === "Yes", agreed: String(r[10] || "").trim(), invoiceId: String(r[11] || "").trim() });
  });
  return out;
}

function allApps_(ss) {
  var sh = appSheets_(ss).apps, out = [], tz = Session.getScriptTimeZone();
  if (sh.getLastRow() < 2) return out;
  var fd = function (x) { return x instanceof Date ? Utilities.formatDate(x, tz, "yyyy-MM-dd HH:mm") : String(x || ""); };
  sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    out.push({ row: i + 2, id: String(r[0]).trim(), siteId: String(r[1]).trim(), no: Number(r[2]) || 0, created: fd(r[3]), by: String(r[4] || ""),
               status: String(r[5] || "") || "Awaiting response", responded: fd(r[6]), notes: String(r[7] || "") });
  });
  return out;
}

// Same split as the dashboard: the last stage takes any rounding pence
function stageAmounts_(price, stages) {
  var total = Math.round(price * 100), left = total;
  return stages.map(function (s, i) {
    var c = i === stages.length - 1 ? left : Math.round(total * s.pct / 100);
    left -= c;
    return c / 100;
  });
}

// Everything ticked that a new application would claim, plus ticked stages skipped because they have no price yet
function eligibleLines_(ss, siteId) {
  var setup = siteSetup_(ss, siteId);
  if (!setup) return null;
  var done = doneStages_(ss), claim = {}, out = [], skipped = [];
  allAppLines_(ss).forEach(function (l) { claim[l.installId + "|" + l.stageId] = l; });   // the latest claim on each stage wins
  allInstalls_(ss).filter(function (i) { return i.siteId === siteId && i.active; }).forEach(function (inst) {
    var amounts = stageAmounts_(calcInstall_(inst, setup).price, setup.stages);
    setup.stages.forEach(function (st, k) {
      if ((done[inst.id] || []).indexOf(st.id) < 0) return;
      var prev = claim[inst.id + "|" + st.id];
      if (prev && prev.agreed !== "No") return;   // already awaiting a response or agreed
      if (!(amounts[k] > 0)) { skipped.push(inst.ref + " - " + st.name); return; }
      out.push({ installId: inst.id, stageId: st.id, ref: inst.ref, product: inst.product, stage: st.name, pct: st.pct, amount: amounts[k], carried: !!prev });
    });
  });
  return { lines: out, skipped: skipped };
}

function appAdminOp_(ss, d, admin) {
  var tz = Session.getScriptTimeZone();

  if (d.op === "appList") {
    var siteId = String(d.siteId || "").trim();
    var setup = siteSetup_(ss, siteId);
    var lines = allAppLines_(ss);
    var apps = allApps_(ss).filter(function (a) { return a.siteId === siteId; }).sort(function (a, b) { return a.no - b.no; })
      .map(function (a) {
        a.lines = lines.filter(function (l) { return l.appId === a.id; });
        return a;
      });
    var next = { count: 0, total: 0, carried: 0, skipped: [] }, contract = 0;
    if (setup) {
      var el = eligibleLines_(ss, siteId);
      el.lines.forEach(function (l) { next.count++; next.total += l.amount; if (l.carried) next.carried++; });
      next.total = Math.round(next.total * 100) / 100;
      next.skipped = el.skipped;
      allInstalls_(ss).filter(function (i) { return i.siteId === siteId && i.active; }).forEach(function (i) { contract += calcInstall_(i, setup).price; });
    }
    return { status: "SUCCESS", hasSetup: !!setup, contract: Math.round(contract * 100) / 100, apps: apps, next: next,
             invoices: allProjInvoices_(ss).filter(function (iv) { return iv.siteId === siteId; }) };
  }

  if (d.op === "appGenerate") {
    var site = String(d.siteId || "").trim();
    var elig = eligibleLines_(ss, site);
    if (!elig) return fail_("Progress tracking isn't set up for this project");
    if (!elig.lines.length) {
      return fail_(elig.skipped.length
        ? "Nothing can be applied for yet: " + elig.skipped.length + " ticked stage(s) have no price. Add a size and a rate (or a price override) first."
        : "Nothing new to apply for: no ticked stages are waiting.");
    }
    var no = 0;
    allApps_(ss).forEach(function (a) { if (a.siteId === site && a.no > no) no = a.no; });
    no++;
    var id = "app-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
    var sh = appSheets_(ss);
    sh.apps.appendRow([id, site, no, new Date(), admin, "Awaiting response", "", ""]);
    var rows = elig.lines.map(function (l, i) {
      return ["ln-" + id.slice(4) + "-" + i, id, l.installId, l.stageId, safe_(l.ref), l.product, safe_(l.stage), l.pct, l.amount, l.carried ? "Yes" : "No", "", ""];
    });
    sh.lines.getRange(sh.lines.getLastRow() + 1, 1, rows.length, 12).setValues(rows);
    return { status: "SUCCESS", appId: id, no: no, count: rows.length, skipped: elig.skipped };
  }

  var r2 = function (x) { return Math.round(x * 100) / 100; };

  if (d.op === "invCreate") {
    var iapp = allApps_(ss).filter(function (a) { return a.id === String(d.appId || "").trim(); })[0];
    if (!iapp) return fail_("Application not found, refresh and try again");
    if (iapp.status !== "Responded") return fail_("Record the main contractor's response first");
    var ilines = allAppLines_(ss).filter(function (l) { return l.appId === iapp.id; });
    if (ilines.some(function (l) { return l.invoiceId; })) return fail_("An invoice has already been raised from this application");
    var agreedL = ilines.filter(function (l) { return l.agreed === "Yes"; });
    if (!agreedL.length) return fail_("No lines were agreed on this application");
    var pct = function (x) { var t = String(x === undefined || x === null ? "" : x).trim(), n = t === "" ? 0 : Number(t); return isFinite(n) && n >= 0 && n <= 100 ? n : NaN; };
    var vatPct = pct(d.vat), cisPct = pct(d.cis), retPct = pct(d.retention), reverse = d.reverse === true;
    if (isNaN(vatPct) || isNaN(cisPct) || isNaN(retPct)) return fail_("VAT, retention and CIS must be percentages between 0 and 100");
    if (reverse) vatPct = 0;
    var net = r2(agreedL.reduce(function (t, l) { return t + l.amount; }, 0));
    var ret = r2(net * retPct / 100), taxable = r2(net - ret), vat = reverse ? 0 : r2(taxable * vatPct / 100), cis = r2(taxable * cisPct / 100), total = r2(taxable + vat - cis);
    var maxN = 0;
    allProjInvoices_(ss).forEach(function (iv) { var m = iv.id.match(/(\d+)$/); if (m && Number(m[1]) > maxN) maxN = Number(m[1]); });   // cancelled numbers are never reused
    var invId = INVOICE_PREFIX + String(maxN + 1).padStart(4, "0");
    var snap = agreedL.map(function (l) { return { product: l.product, ref: l.ref, stage: l.stage, pct: l.pct, amount: l.amount }; });
    projInvSheet_(ss).appendRow([invId, iapp.siteId, iapp.id, new Date(), admin, net, retPct, ret, vatPct, vat, cisPct, cis, total, reverse ? "Yes" : "No",
                                 safe_(String(d.notes || "").trim().slice(0, 500)), "Issued", JSON.stringify(snap)]);
    var lsh = appSheets_(ss).lines;
    agreedL.forEach(function (l) { lsh.getRange(l.row, 12).setValue(invId); });
    return { status: "SUCCESS", invoiceId: invId };
  }

  if (d.op === "invCancel") {
    var inv = allProjInvoices_(ss).filter(function (iv) { return iv.id === String(d.invoiceId || "").trim(); })[0];
    if (!inv) return fail_("Invoice not found, refresh and try again");
    if (inv.status === "Cancelled") return fail_("That invoice is already cancelled");
    projInvSheet_(ss).getRange(inv.row, 16).setValue("Cancelled");
    var csh = appSheets_(ss).lines;
    allAppLines_(ss).forEach(function (l) { if (l.invoiceId === inv.id) csh.getRange(l.row, 12).setValue(""); });
    return { status: "SUCCESS" };
  }

  var app = allApps_(ss).filter(function (a) { return a.id === String(d.appId || "").trim(); })[0];
  if (!app) return fail_("Application not found, refresh and try again");
  var mine = allAppLines_(ss).filter(function (l) { return l.appId === app.id; });
  if (mine.some(function (l) { return l.invoiceId; })) return fail_("An invoice has already been raised from this application");
  var shs = appSheets_(ss);

  if (d.op === "appRespond") {
    var agreed = {};
    (Array.isArray(d.agreed) ? d.agreed : []).forEach(function (x) { agreed[String(x)] = true; });
    mine.forEach(function (l) { shs.lines.getRange(l.row, 11).setValue(agreed[l.id] ? "Yes" : "No"); });
    shs.apps.getRange(app.row, 6, 1, 3).setValues([["Responded", new Date(), safe_(String(d.notes || "").trim().slice(0, 500))]]);
    return { status: "SUCCESS" };
  }

  if (d.op === "appDelete") {
    if (String(d.key) !== app.id) return fail_("Application has changed, refresh and try again");
    mine.map(function (l) { return l.row; }).sort(function (a, b) { return b - a; }).forEach(function (r) { shs.lines.deleteRow(r); });
    shs.apps.deleteRow(app.row);
    return { status: "SUCCESS" };
  }

  return fail_("Unknown request");
}

// ===================== PROJECT INVOICES (raised once the main contractor has agreed an application) =====================
// ProjectInvoices tab: A Invoice No | B Site ID | C App ID | D Date | E By | F Net | G Retention % | H Retention | I VAT % | J VAT | K CIS % | L CIS | M Total due | N Reverse charge | O Notes | P Status | Q Lines (JSON)
// One invoice per application, made from its agreed lines. Totals and lines are frozen on the invoice. A cancelled invoice keeps its number
// (numbers are never reused) and frees its lines so the application can be corrected and invoiced again.
// Total due = (net - retention) + VAT - CIS. Check the VAT / CIS treatment with the client before relying on these figures.

var INVOICE_PREFIX = "IGL-";   // invoice numbers run IGL-0001, IGL-0002 ... across all projects

function projInvSheet_(ss) {
  var sh = ss.getSheetByName("ProjectInvoices");
  if (!sh) {
    sh = ss.insertSheet("ProjectInvoices");
    sh.appendRow(["Invoice No", "Site ID", "App ID", "Date", "By", "Net", "Retention %", "Retention", "VAT %", "VAT", "CIS %", "CIS", "Total Due", "Reverse Charge", "Notes", "Status", "Lines"]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function allProjInvoices_(ss) {
  var sh = projInvSheet_(ss), out = [], tz = Session.getScriptTimeZone();
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 17).getValues().forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    var lines = [];
    try { lines = JSON.parse(String(r[16] || "[]")); } catch (err) {}
    out.push({ row: i + 2, id: String(r[0]).trim(), siteId: String(r[1]).trim(), appId: String(r[2]).trim(),
               date: r[3] instanceof Date ? Utilities.formatDate(r[3], tz, "yyyy-MM-dd") : String(r[3]), by: String(r[4] || ""),
               net: Number(r[5]) || 0, retPct: Number(r[6]) || 0, ret: Number(r[7]) || 0, vatPct: Number(r[8]) || 0, vat: Number(r[9]) || 0,
               cisPct: Number(r[10]) || 0, cis: Number(r[11]) || 0, total: Number(r[12]) || 0, reverse: String(r[13]) === "Yes",
               notes: String(r[14] || ""), status: String(r[15] || "") || "Issued", lines: lines });
  });
  return out;
}

// ===================== FEATURE SWITCHES (set per client from the superadmin) =====================
// Which sections a client has: attendance, qa, progress (installations, stages & rates, Progress page), applications (applications + project invoices),
// hours (contractor hours & invoices), qr (QR generator). "applications" only works when "progress" is on.
// Source: the superadmin registry when the Script Properties REGISTRY_URL, CLIENT_ID and CLIENT_KEY are set (cached 5 minutes, with the last
// known answer used if the registry can't be reached), otherwise the "Settings" tab in this sheet (Feature | On/Off). Nothing configured = everything on.
// The app hides switched-off sections AND this script refuses their requests.

var FEATURE_KEYS = ["attendance", "qa", "progress", "applications", "hours", "qr", "diary"];

var FEATURE_BY_TYPE = { log: "attendance", hours: "hours", invoice: "hours", myInvoices: "hours", myDetails: "hours", saveDetails: "hours",
                        qa: "qa", qaQuestions: "qa", qaInstalls: "qa", progressList: "progress", stageSet: "progress",
                        diaryToday: "diary", diarySave: "diary", diaryPhotos: "diary", diaryDiscard: "diary" };

var FEATURE_BY_OP = { logs: "attendance", attention: "attendance", addShift: "attendance", editLog: "attendance", deleteLog: "attendance",
                      invList: "hours", delInvoice: "hours",
                      qaList: "qa", qaPhotos: "qa", delQa: "qa", delQaPhotos: "qa", qList: "qa", qSave: "qa", qDelete: "qa", qMove: "qa", projectOverview: "qa",
                      iList: "progress", iSave: "progress", iDelete: "progress", paySave: "progress", stageSet: "progress",
                      appList: "applications", appGenerate: "applications", appRespond: "applications", appDelete: "applications", invCreate: "applications", invCancel: "applications",
                      diaryList: "diary", diaryView: "diary", diaryDelete: "diary" };

function features_(ss) {
  var cache = CacheService.getScriptCache(), raw = null, hit = cache.get("features");
  if (hit) { try { raw = JSON.parse(hit); } catch (err) {} }
  if (!raw) {
    var p = PropertiesService.getScriptProperties();
    var url = p.getProperty("REGISTRY_URL"), id = p.getProperty("CLIENT_ID"), key = p.getProperty("CLIENT_KEY");
    if (url && id && key) {
      try {
        var res = UrlFetchApp.fetch(url.replace(/\/+$/, "") + "/api/features?client=" + encodeURIComponent(id), { headers: { "X-Client-Key": key }, muteHttpExceptions: true });
        if (res.getResponseCode() === 200) raw = JSON.parse(res.getContentText()).features || null;
      } catch (err) {}
      if (raw) cache.put("features_last", JSON.stringify(raw), 21600);
      else {
        var last = cache.get("features_last");
        if (last) { try { raw = JSON.parse(last); } catch (err) {} }
      }
    }
    if (!raw) raw = featuresFromSheet_(ss);
    cache.put("features", JSON.stringify(raw), 300);
  }
  var f = {};
  FEATURE_KEYS.forEach(function (k) { f[k] = !(raw && (raw[k] === false || String(raw[k]).toLowerCase() === "off")); });
  if (!f.progress) f.applications = false;
  return f;
}

function featuresFromSheet_(ss) {
  var sh = ss.getSheetByName("Settings");
  if (!sh) {
    sh = ss.insertSheet("Settings");
    sh.appendRow(["Feature", "On", "Notes"]);
    FEATURE_KEYS.forEach(function (k) { sh.appendRow([k, "On"]); });
    sh.setFrozenRows(1);
  }
  var out = {};
  sh.getDataRange().getValues().slice(1).forEach(function (r) {
    var k = String(r[0]).trim();
    if (k) out[k] = String(r[1]).trim().toLowerCase() !== "off";
  });
  return out;
}

// Run this once by hand from the editor (select testFeatures, Run). It asks Google for permission to contact the superadmin
// (a web app can't do that itself, so without this step the switches silently never apply) and logs the switches it found.
function testFeatures() {
  CacheService.getScriptCache().remove("features");
  CacheService.getScriptCache().remove("features_last");
  var p = PropertiesService.getScriptProperties();
  Logger.log("REGISTRY_URL=" + p.getProperty("REGISTRY_URL") + " CLIENT_ID=" + p.getProperty("CLIENT_ID") + " CLIENT_KEY set=" + !!p.getProperty("CLIENT_KEY"));
  if (p.getProperty("REGISTRY_URL")) {
    var res = UrlFetchApp.fetch(p.getProperty("REGISTRY_URL").replace(/\/+$/, "") + "/api/features?client=" + encodeURIComponent(p.getProperty("CLIENT_ID") || ""),
                                { headers: { "X-Client-Key": p.getProperty("CLIENT_KEY") || "" }, muteHttpExceptions: true });
    Logger.log("Superadmin answered " + res.getResponseCode() + ": " + res.getContentText());
  }
  CacheService.getScriptCache().remove("features");
  Logger.log("Switches in use: " + JSON.stringify(features_(SpreadsheetApp.getActiveSpreadsheet())));
}

// ===================== DAILY DIARY =====================
// Diary tab: A Entry ID | B Date | C Person | D Site ID | E Site Name | F Status (Draft / Submitted) | G Notes | H Before (JSON of Drive file ids) | I After (JSON) | J Created | K Submitted | L Updated
// One entry per person, site and day. Drafts are kept on the server (photos go to Drive straight away), so a before photo taken in the
// morning can be completed with after photos later. A submitted entry can't be changed by the person; admins can delete it.

function diarySheet_(ss) {
  var sh = ss.getSheetByName("Diary");
  if (!sh) {
    sh = ss.insertSheet("Diary");
    sh.appendRow(["Entry ID", "Date", "Person", "Site ID", "Site Name", "Status", "Notes", "Before Photos", "After Photos", "Created", "Submitted", "Updated"]);
    sh.setFrozenRows(1);
    sh.getRange(2, 1, sh.getMaxRows() - 1, 12).setNumberFormat("@");   // keep dates and ids as text
  }
  return sh;
}

function diaryFolder_() {
  var it = DriveApp.getFoldersByName(DIARY_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(DIARY_FOLDER);
}

function allDiary_(ss) {
  var sh = diarySheet_(ss), out = [], tz = Session.getScriptTimeZone();
  if (sh.getLastRow() < 2) return out;
  var start = Math.max(2, sh.getLastRow() - 4999);
  sh.getRange(start, 1, sh.getLastRow() - start + 1, 12).getValues().forEach(function (r, i) {
    if (!String(r[0]).trim()) return;
    var b = [], a = [];
    try { b = JSON.parse(String(r[7] || "[]")); } catch (err) {}
    try { a = JSON.parse(String(r[8] || "[]")); } catch (err) {}
    out.push({ row: start + i, id: String(r[0]).trim(), date: cell_(r[1], tz), person: String(r[2]).trim(), siteId: String(r[3]).trim(), siteName: String(r[4]),
               status: String(r[5]).trim() || "Draft", notes: String(r[6] || ""), before: b, after: a,
               created: String(r[9] || ""), submitted: String(r[10] || ""), updated: String(r[11] || "") });
  });
  return out;
}

function diaryPublic_(e) {
  return { id: e.id, date: e.date, siteId: e.siteId, siteName: e.siteName, status: e.status, notes: e.notes, before: e.before, after: e.after };
}

function diarySaveJpeg_(folder, dataUrl, stamp, tag, label) {
  var blob = Utilities.newBlob(Utilities.base64Decode(dataUrl.split(",")[1]), "image/jpeg", "DIARY_" + stamp + "_" + tag + "_" + label + ".jpg");
  return folder.createFile(blob);
}

function diaryReadList_(ids) {
  return (ids || []).slice(0, 6).map(function (id) { return qaReadPhoto_(id); });   // null where a file can't be opened, so positions still match
}

function diaryTrash_(ids) {
  (ids || []).forEach(function (id) { try { DriveApp.getFileById(id).setTrashed(true); } catch (err) {} });
}

// This person's entries for today and any unfinished drafts from the last week, plus the sites they checked in at today
function diaryToday_(ss, name) {
  var tz = Session.getScriptTimeZone(), today = Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  var minDay = Utilities.formatDate(new Date(Date.now() - 7 * 864e5), tz, "yyyy-MM-dd");
  var entries = allDiary_(ss).filter(function (e) {
    return e.person === name && (e.date === today || (e.status === "Draft" && e.date >= minDay && e.date < today));
  }).sort(function (a, b) { return a.date < b.date ? 1 : a.date > b.date ? -1 : 0; }).map(diaryPublic_);

  var checkins = [], seen = {}, sh = ss.getSheetByName("AuditLog"), last = sh.getLastRow();
  if (last >= 2) {
    var st = Math.max(2, last - 499);
    sh.getRange(st, 1, last - st + 1, 6).getValues().forEach(function (r) {
      if (!(r[0] instanceof Date) || String(r[1]).trim() !== name || r[2] !== "Check-In") return;
      if (["SUCCESS", "ADMIN UPDATED"].indexOf(String(r[5])) < 0) return;
      if (Utilities.formatDate(r[0], tz, "yyyy-MM-dd") !== today) return;
      var sid = String(r[3]).trim();
      if (sid && !seen[sid]) { seen[sid] = true; checkins.push({ siteId: sid, siteName: String(r[4]).trim() || sid }); }
    });
  }
  return { status: "SUCCESS", today: today, entries: entries, checkins: checkins };
}

function handleDiarySave_(ss, data, name) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return json_(diarySave_(ss, data, name)); } finally { lock.releaseLock(); }
}

function diarySave_(ss, data, name) {
  var tz = Session.getScriptTimeZone(), now = new Date();
  var nowStr = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm"), today = Utilities.formatDate(now, tz, "yyyy-MM-dd");
  var entries = allDiary_(ss), existing = null, entryId = String(data.entryId || "").trim();

  if (entryId) {
    existing = entries.filter(function (e) { return e.id === entryId && e.person === name; })[0];
    if (!existing) return fail_("That diary entry wasn't found");
    if (existing.status === "Submitted") return fail_("This entry has already been submitted");
  }
  var site;
  if (existing) site = { id: existing.siteId, name: existing.siteName };
  else {
    var sid = String(data.siteId || "").trim();
    site = activeSites_(ss).filter(function (s) { return s.id === sid; })[0];
    if (!site) return fail_("Please choose a valid, active project");
    var dup = entries.filter(function (e) { return e.person === name && e.siteId === site.id && e.date === today; })[0];
    if (dup) {
      if (dup.status === "Submitted") return fail_("You've already submitted today's diary for that project");
      existing = dup;
    }
  }

  var notes = String(data.notes || "").replace(/\r/g, "").trim().slice(0, 1000);
  var prevB = existing ? existing.before : [], prevA = existing ? existing.after : [];
  var keepOnly = function (arr, list) { return (Array.isArray(arr) ? arr : []).map(String).filter(function (id) { return list.indexOf(id) >= 0; }); };
  var keepB = keepOnly(data.keepBefore, prevB), keepA = keepOnly(data.keepAfter, prevA);
  var addB = Array.isArray(data.addBefore) ? data.addBefore.slice(0, 6) : [], addA = Array.isArray(data.addAfter) ? data.addAfter.slice(0, 6) : [];
  if (keepB.length + addB.length > 6 || keepA.length + addA.length > 6) return fail_("Up to 6 photos in each section");
  var bad = addB.concat(addA).some(function (p) { return typeof p !== "string" || p.indexOf("data:image/jpeg;base64,") !== 0 || p.length > 3000000; });
  if (bad) return fail_("One of the photos could not be read");

  var submit = data.submit === true;
  if (submit) {
    if (!notes) return fail_("Please write what was done today");
    if (DIARY_REQUIRE_PHOTOS && (!(keepB.length + addB.length) || !(keepA.length + addA.length))) return fail_("Please add at least one before photo and one after photo");
  }

  // save the new photos first, then remove the ones taken out
  var folder = (addB.length || addA.length) ? diaryFolder_() : null;
  var stamp = Utilities.formatDate(now, tz, "yyyyMMdd-HHmmss"), tag = (name + "_" + site.id).replace(/[^\w-]/g, "_");
  var saveAll = function (list, label) { return list.map(function (p, n) { return diarySaveJpeg_(folder, p, stamp, tag, label + (n + 1)).getId(); }); };
  var newB = keepB.concat(saveAll(addB, "before_")), newA = keepA.concat(saveAll(addA, "after_"));
  diaryTrash_(prevB.concat(prevA).filter(function (id) { return newB.indexOf(id) < 0 && newA.indexOf(id) < 0; }));

  var id = existing ? existing.id : "dy-" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5);
  var date = existing ? existing.date : today;
  var row = [id, date, name, site.id, safe_(site.name), submit ? "Submitted" : "Draft", safe_(notes), JSON.stringify(newB), JSON.stringify(newA),
             existing ? existing.created : nowStr, submit ? nowStr : "", nowStr];
  var sh = diarySheet_(ss);
  var target = existing ? existing.row : sh.getLastRow() + 1;
  sh.getRange(target, 1, 1, 12).setNumberFormat("@").setValues([row]);
  return { status: "SUCCESS", entry: { id: id, date: date, siteId: site.id, siteName: site.name, status: row[5], notes: notes, before: newB, after: newA } };
}

// The person's own photos for one entry (positions match the ids, null where a file can't be read)
function diaryPhotosFor_(ss, data, name) {
  var e = allDiary_(ss).filter(function (x) { return x.id === String(data.entryId || "").trim() && x.person === name; })[0];
  if (!e) return fail_("That diary entry wasn't found");
  return { status: "SUCCESS", before: diaryReadList_(e.before), after: diaryReadList_(e.after) };
}

function handleDiaryDiscard_(ss, data, name) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var e = allDiary_(ss).filter(function (x) { return x.id === String(data.entryId || "").trim() && x.person === name; })[0];
    if (!e) return json_(fail_("That diary entry wasn't found"));
    if (e.status === "Submitted") return json_(fail_("A submitted entry can't be deleted"));
    diaryTrash_(e.before.concat(e.after));
    diarySheet_(ss).deleteRow(e.row);
    return json_({ status: "SUCCESS" });
  } finally { lock.releaseLock(); }
}

// Admin: the calendar list (no photos), one entry's photos, and delete
function diaryAdminOp_(ss, d) {
  if (d.op === "diaryList") {
    var from = String(d.from || ""), to = String(d.to || "");
    if (!/^\d{4}-\d\d-\d\d$/.test(from) || !/^\d{4}-\d\d-\d\d$/.test(to)) return fail_("Invalid dates");
    var out = allDiary_(ss).filter(function (e) { return e.date >= from && e.date <= to; }).map(function (e) {
      return { id: e.id, date: e.date, person: e.person, siteId: e.siteId, siteName: e.siteName, status: e.status, notes: e.notes, nBefore: e.before.length, nAfter: e.after.length };
    });
    return { status: "SUCCESS", entries: out };
  }
  var e = allDiary_(ss).filter(function (x) { return x.id === String(d.entryId || "").trim(); })[0];
  if (!e) return fail_("That diary entry wasn't found, refresh and try again");
  if (d.op === "diaryView") return { status: "SUCCESS", before: diaryReadList_(e.before), after: diaryReadList_(e.after) };
  if (d.op === "diaryDelete") {
    diaryTrash_(e.before.concat(e.after));
    diarySheet_(ss).deleteRow(e.row);
    return { status: "SUCCESS" };
  }
  return fail_("Unknown request");
}
