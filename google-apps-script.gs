/**
 * Google Apps Script backend for Swapnil & Simran Wedding Invitation
 *
 * Setup (takes ~60 seconds):
 * 1. Go to https://sheets.new to create a Google Sheet.
 * 2. Click Extensions -> Apps Script, delete any default code, and paste this file.
 * 3. Click Deploy -> New deployment -> Select type: Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Click Deploy, authorize, and copy the Web App URL (ends in /exec).
 * 5. Paste that URL into INVITE_CONFIG.wishes.apiUrl inside index.html.
 */

const WISHES_SHEET = "Wishes";
const RSVP_SHEET = "RSVPs";

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold");
  }
  return sheet;
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  const sheet = getOrCreateSheet(WISHES_SHEET, [
    "Timestamp",
    "Name",
    "Relation",
    "Wish",
    "Approved"
  ]);
  const rows = sheet.getDataRange().getValues();
  const wishes = [];

  for (let i = rows.length - 1; i >= 1; i--) {
    const [timestamp, name, relation, wish, approved] = rows[i];
    const isApproved = String(approved).toUpperCase() !== "FALSE";
    if (isApproved && name && wish) {
      wishes.push({
        timestamp: timestamp ? String(timestamp) : "",
        name: String(name),
        relation: relation ? String(relation) : "Well-Wisher",
        wish: String(wish)
      });
    }
  }

  return jsonResponse({ ok: true, wishes });
}

function doPost(e) {
  try {
    const payload = JSON.parse((e.postData && e.postData.contents) || "{}");

    if (payload.type === "rsvp") {
      const rsvpSheet = getOrCreateSheet(RSVP_SHEET, [
        "Timestamp",
        "Name",
        "Guests",
        "Status",
        "Note"
      ]);
      rsvpSheet.appendRow([
        new Date(),
        String(payload.name || "").slice(0, 80),
        String(payload.guests || "1").slice(0, 20),
        String(payload.status || "").slice(0, 40),
        String(payload.note || "").slice(0, 400)
      ]);
      return jsonResponse({ ok: true, saved: "rsvp" });
    }

    const name = String(payload.name || "").trim().slice(0, 80);
    const relation = String(payload.relation || "Well-Wisher").trim().slice(0, 60);
    const wish = String(payload.wish || "").trim().slice(0, 320);

    if (!name || !wish) {
      return jsonResponse({ ok: false, error: "Name and wish are required." });
    }

    const wishesSheet = getOrCreateSheet(WISHES_SHEET, [
      "Timestamp",
      "Name",
      "Relation",
      "Wish",
      "Approved"
    ]);
    wishesSheet.appendRow([new Date(), name, relation, wish, true]);

    return jsonResponse({ ok: true, saved: "wish" });
  } catch (err) {
    return jsonResponse({ ok: false, error: String(err) });
  }
}
