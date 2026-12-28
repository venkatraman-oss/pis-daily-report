/**
 * Google Apps Script Web App — Open-Access Relay + Google Drive Single-Sheet Daily Report
 *
 * Setup / Update Steps:
 * 1. Open your existing Apps Script project at https://script.google.com
 * 2. Replace Code.gs with this entire file and click Save (Ctrl+S).
 * 3. Select "setupDriveSheet" in the top function dropdown and click Run once
 *    to authorize Google Drive + Google Sheets and create the folder & sheet:
 *      Google Drive / pis-daily-report / pis-daily-report  (tab: "Daily Report")
 * 4. Click Deploy -> Manage deployments -> Edit (pencil icon)
 *    -> Version: "New version" -> Deploy (keeps your exact same /exec URL!).
 */

const GITHUB_OWNER = "venkatraman-oss";
const GITHUB_REPO = "pis-daily-report";
const GITHUB_BRANCH = "main";
const WORKFLOW_FILE = "save-entry.yml";

// Google Drive folder and single Google Sheet settings
const DRIVE_FOLDER_NAME = "pis-daily-report";
const SHEET_FILE_NAME = "pis-daily-report";
const SHEET_TAB_NAME = "Daily Report";

const COLUMNS = [
  "Submitted At (IST)",
  "Date",
  "In Time",
  "Out Time",
  "PIS Type",
  "Component Type",
  "PIS MAC ID",
  "PIS Location name",
  "Issues Types",
  "Action Taken",
  "PIS Complain Status",
  "PIS Call Status",
  "Fault Component S/N",
  "Spare used if any",
  "Spare S/N number",
  "Engineer Names",
  "Remarks",
  "Work Type",
];

function formatTimestampIST(dateObj) {
  const tz = "Asia/Kolkata";
  const timePart = Utilities.formatDate(dateObj, tz, "h:mm:ss a").toLowerCase();
  const datePart = Utilities.formatDate(dateObj, tz, "EEEE, dd MMMM yyyy");
  return timePart + ", " + datePart + " (IST)";
}

function getOrCreateFolder(name) {
  const folders = DriveApp.getFoldersByName(name);
  if (folders.hasNext()) {
    return folders.next();
  }
  return DriveApp.createFolder(name);
}

function getOrCreateSheet() {
  const props = PropertiesService.getScriptProperties();
  const cachedId = props.getProperty("SHEET_ID");
  let ss = null;

  if (cachedId) {
    try {
      ss = SpreadsheetApp.openById(cachedId);
    } catch (_) {
      ss = null;
    }
  }

  if (!ss) {
    const folder = getOrCreateFolder(DRIVE_FOLDER_NAME);
    const files = folder.getFilesByName(SHEET_FILE_NAME);
    if (files.hasNext()) {
      ss = SpreadsheetApp.open(files.next());
    } else {
      ss = SpreadsheetApp.create(SHEET_FILE_NAME);
      const createdFile = DriveApp.getFileById(ss.getId());
      folder.addFile(createdFile);
      DriveApp.getRootFolder().removeFile(createdFile);
    }
    props.setProperty("SHEET_ID", ss.getId());
  }

  let sheet = ss.getSheetByName(SHEET_TAB_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_TAB_NAME);
  }

  if (sheet.getLastRow() === 0) {
    const headerRange = sheet.getRange(1, 1, 1, COLUMNS.length);
    headerRange.setValues([COLUMNS]);
    headerRange.setBackground("#1E3A5F");
    headerRange.setFontColor("#FFFFFF");
    headerRange.setFontWeight("bold");
    headerRange.setHorizontalAlignment("left");
    sheet.setFrozenRows(1);
    sheet.setRowHeight(1, 28);
  }

  return sheet;
}

function appendToDriveSheet(entry) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheet = getOrCreateSheet();
    const timestamp = formatTimestampIST(new Date());
    const row = COLUMNS.map(function (col) {
      if (col === "Submitted At (IST)") return timestamp;
      if (col === "Engineer Names") {
        return String(entry["Engineer Names"] || entry["Team"] || "").trim();
      }
      return String(entry[col] || "").trim();
    });
    sheet.appendRow(row);
    return { ok: true, sheetUrl: sheet.getParent().getUrl() };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Run this once manually in the Apps Script editor to authorize permissions
 * and create the Google Drive folder & single sheet immediately.
 */
function setupDriveSheet() {
  const sheet = getOrCreateSheet();
  Logger.log("Ready! Single sheet URL: " + sheet.getParent().getUrl());
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    if (!raw) {
      return jsonOut({ ok: false, error: "Empty request body" });
    }

    let entry = {};
    try {
      entry = JSON.parse(raw);
    } catch (_) {
      return jsonOut({ ok: false, error: "Invalid JSON payload" });
    }

    // 1. Append to the single Google Sheet inside Drive folder "pis-daily-report"
    let driveSaved = false;
    let driveError = "";
    try {
      appendToDriveSheet(entry);
      driveSaved = true;
    } catch (dErr) {
      driveError = String(dErr);
    }

    // 2. Also forward to GitHub Actions (keeps Excel backups in sync)
    let githubOk = false;
    let githubStatus = 0;
    let githubError = "";
    const token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
    if (token) {
      const url =
        "https://api.github.com/repos/" +
        GITHUB_OWNER + "/" + GITHUB_REPO +
        "/actions/workflows/" + WORKFLOW_FILE + "/dispatches";

      const res = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json",
        headers: {
          Authorization: "Bearer " + token,
          Accept: "application/vnd.github+json",
          "X-GitHub-Api-Version": "2022-11-28"
        },
        payload: JSON.stringify({
          ref: GITHUB_BRANCH,
          inputs: { payload: raw }
        }),
        muteHttpExceptions: true
      });

      githubStatus = res.getResponseCode();
      githubOk = githubStatus >= 200 && githubStatus < 300;
      if (!githubOk) githubError = res.getContentText();
    } else {
      githubError = "GITHUB_TOKEN not set in Script Properties";
    }

    if (driveSaved || githubOk) {
      return jsonOut({
        ok: true,
        driveSaved: driveSaved,
        driveError: driveError || undefined,
        githubOk: githubOk,
        githubStatus: githubStatus || undefined,
        githubError: githubError || undefined
      });
    }

    return jsonOut({
      ok: false,
      error: driveError || githubError || "Submission failed"
    });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doGet() {
  return jsonOut({
    ok: true,
    message: "PIS Daily Report Relay is active (Google Drive single sheet enabled)"
  });
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
