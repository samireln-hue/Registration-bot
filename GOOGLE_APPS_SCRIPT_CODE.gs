/**
 * Registration Bot Google Sheets Bridge — Version 1.5.0
 * Configure BRIDGE_SECRET in Project Settings > Script properties.
 * Script property name: BRIDGE_SECRET
 */
function doGet() {
  return jsonOutput({success: true, status: "ready", version: "1.5.0"});
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return jsonOutput({success: false, error: "empty_request"});
    }
    var body = JSON.parse(e.postData.contents);
    var expected = PropertiesService.getScriptProperties().getProperty("BRIDGE_SECRET");
    if (!expected || String(body.secret || "") !== String(expected)) {
      return jsonOutput({success: false, error: "unauthorized"});
    }
    var type = String(body.type || "");
    if (type !== "students" && type !== "supervisors") {
      return jsonOutput({success: false, error: "invalid_type"});
    }
    var spreadsheetId = String(body.spreadsheet_id || body.sheet_id || "");
    if (!spreadsheetId) return jsonOutput({success: false, error: "missing_spreadsheet_id"});
    var data = body.data || {};
    if (data.telegram_id === undefined || data.telegram_id === null || data.telegram_id === "") {
      return jsonOutput({success: false, error: "missing_telegram_id"});
    }

    var ss = SpreadsheetApp.openById(spreadsheetId);
    var tabName = type === "students" ? "الطلاب" : "المشرفون";
    var sheet = ss.getSheetByName(tabName) || ss.insertSheet(tabName);
    var incomingKeys = Object.keys(data);
    var lastCol = sheet.getLastColumn();
    var headers = lastCol > 0
      ? sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(String)
      : [];
    if (headers.length === 0 || (headers.length === 1 && headers[0] === "")) {
      headers = incomingKeys.slice();
      sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    } else {
      incomingKeys.forEach(function(key) {
        if (headers.indexOf(key) === -1) {
          headers.push(key);
          sheet.getRange(1, headers.length).setValue(key);
        }
      });
    }

    var keyColumn = headers.indexOf("telegram_id") + 1;
    var rowNumber = 0;
    var lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      var ids = sheet.getRange(2, keyColumn, lastRow - 1, 1).getDisplayValues();
      var wanted = String(data.telegram_id);
      for (var i = 0; i < ids.length; i++) {
        if (String(ids[i][0]) === wanted) { rowNumber = i + 2; break; }
      }
    }
    var row = headers.map(function(key) {
      var value = data[key];
      if (value === null || value === undefined) return "";
      if (typeof value === "object") return JSON.stringify(value);
      return value;
    });
    if (rowNumber) {
      sheet.getRange(rowNumber, 1, 1, headers.length).setValues([row]);
    } else {
      sheet.appendRow(row);
      rowNumber = sheet.getLastRow();
    }
    return jsonOutput({success: true, type: type, row: rowNumber, operation: body.action || "upsert"});
  } catch (err) {
    return jsonOutput({success: false, error: String(err && err.message ? err.message : err)});
  }
}

function jsonOutput(value) {
  return ContentService.createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
