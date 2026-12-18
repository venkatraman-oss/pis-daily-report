/**
 * Google Apps Script Web App — Open-Access Relay for PIS Daily Report
 *
 * Setup (takes ~1 minute):
 * 1. Open https://script.google.com -> New project
 * 2. Paste this entire file into Code.gs
 * 3. Click Project Settings (gear icon) -> Script Properties -> Add:
 *      Property: GITHUB_TOKEN
 *      Value:    <YOUR_GITHUB_PAT>
 * 4. Click Deploy -> New deployment -> Type: Web app
 *      Execute as: Me
 *      Who has access: Anyone
 * 5. Copy the Web App URL (https://script.google.com/macros/s/.../exec)
 *    and set RELAY_URL in app.js (or share it to update app.js).
 */

const GITHUB_OWNER = "venkatraman-oss";
const GITHUB_REPO = "pis-daily-report";
const GITHUB_BRANCH = "main";
const WORKFLOW_FILE = "save-entry.yml";

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "";
    if (!raw) {
      return jsonOut({ ok: false, error: "Empty request body" });
    }

    const token = PropertiesService.getScriptProperties().getProperty("GITHUB_TOKEN");
    if (!token) {
      return jsonOut({ ok: false, error: "GITHUB_TOKEN not set in Script Properties" });
    }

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

    const code = res.getResponseCode();
    if (code >= 200 && code < 300) {
      return jsonOut({ ok: true });
    }
    return jsonOut({ ok: false, status: code, error: res.getContentText() });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err) });
  }
}

function doGet() {
  return jsonOut({ ok: true, message: "PIS Daily Report Relay is active" });
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
