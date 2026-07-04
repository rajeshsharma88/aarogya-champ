/**
 * Aarogya Champ — Lead Capture Web App
 * ------------------------------------
 * Receives lead submissions (POST JSON) from the landing pages
 * (index.html / index-hindi.html) and appends each one as a row
 * in a "Leads" sheet in the bound Google Sheet.
 *
 * SETUP
 * 1. Open (or create) the Google Sheet you want leads saved to.
 * 2. Extensions > Apps Script.
 * 3. Delete any boilerplate code and paste this whole file in.
 * 4. Click Deploy > New deployment.
 *      - Select type: Web app
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 5. Click Deploy, authorize the requested permissions, and copy
 *    the Web App URL it gives you (ends in /exec).
 * 6. Paste that URL into LEAD_WEBHOOK_URL near the top of the
 *    <script> block in index.html and index-hindi.html.
 *
 * NOTE: Whenever you edit this script after the first deploy,
 * you must create a "New deployment" (or "Manage deployments" >
 * edit > New version) for the changes to go live at the same URL.
 */

var SHEET_NAME = "Leads";

var HEADERS = [
  "Server Timestamp",
  "Name",
  "Phone",
  "City",
  "Source",
  "UTM Source",
  "UTM Medium",
  "UTM Campaign",
  "Landing URL",
  "Referrer",
  "Device",
  "Browser",
  "Client Timestamp"
];

var PHONE_COLUMN = 3; // 1-indexed position of "Phone" in HEADERS above

function doPost(e) {
  try {
    var data = parseRequestBody_(e);
    var sheet = getOrCreateSheet_();
    ensureHeaderRow_(sheet);

    sheet.appendRow([
      new Date(),
      data.name || "",
      data.phone || "",
      data.city || "",
      data.source || "",
      data.utm_source || "",
      data.utm_medium || "",
      data.utm_campaign || "",
      data.landing_url || "",
      data.referrer || "",
      data.device || "",
      data.browser || "",
      data.timestamp || ""
    ]);

    // Force the phone number to render as plain text, not scientific notation
    var lastRow = sheet.getLastRow();
    sheet.getRange(lastRow, PHONE_COLUMN).setNumberFormat("@").setValue(data.phone || "");

    return jsonResponse_({ status: "success", message: "Lead saved" });
  } catch (err) {
    return jsonResponse_({ status: "error", message: err.message });
  }
}

function doGet(e) {
  return jsonResponse_({ status: "ok", message: "Aarogya Champ lead endpoint is live." });
}

function getOrCreateSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  return sheet;
}

function ensureHeaderRow_(sheet) {
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
}

function parseRequestBody_(e) {
  if (!e || !e.postData || !e.postData.contents) {
    throw new Error("No data received in request body.");
  }
  return JSON.parse(e.postData.contents);
}

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
