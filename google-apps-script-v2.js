// ── PASTE THIS IN GOOGLE APPS SCRIPT (Extensions → Apps Script) ──────────────
// Sheet columns: Date | Time | Quantity | Rate | Amount
// Row 1 = headers (add manually)

function doPost(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data  = JSON.parse(e.postData.contents);

    // ── DELETE action ──────────────────────────────────────────────
    if (data.action === 'delete') {
      var values = sheet.getDataRange().getValues();
      for (var i = values.length - 1; i >= 1; i--) {
        var row = values[i];
        // Match by date, time, quantity, rate (all 4 must match)
        var rowDate = String(row[0]).trim();
        var rowTime = String(row[1]).trim();
        var rowQty  = parseFloat(row[2]);
        var rowRate = parseFloat(row[3]);
        if (
          rowDate     === String(data.date).trim() &&
          rowTime     === String(data.time).trim() &&
          rowQty      === parseFloat(data.quantity) &&
          rowRate     === parseFloat(data.rate)
        ) {
          sheet.deleteRow(i + 1); // Sheets rows are 1-indexed
          return ContentService
            .createTextOutput(JSON.stringify({ status: "deleted" }))
            .setMimeType(ContentService.MimeType.JSON);
        }
      }
      return ContentService
        .createTextOutput(JSON.stringify({ status: "not_found" }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    // ── INSERT (default) ──────────────────────────────────────────
    var now     = new Date();
    var dateStr = Utilities.formatDate(now, "Asia/Kolkata", "dd/MM/yyyy");
    var timeStr = Utilities.formatDate(now, "Asia/Kolkata", "HH:mm");

    sheet.appendRow([
      dateStr,
      timeStr,
      data.quantity,
      data.rate,
      data.quantity * data.rate
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    var sheet  = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var values = sheet.getDataRange().getValues();

    var rows = [];
    // Start from row 2 (skip header row 1)
    for (var i = 1; i < values.length; i++) {
      var row = values[i];
      // Skip empty rows
      if (!row[0]) continue;
      rows.push({
        date:     row[0],   // dd/MM/yyyy
        time:     row[1],   // HH:mm
        quantity: row[2],
        rate:     row[3],
        amount:   row[4]
      });
    }

    return ContentService
      .createTextOutput(JSON.stringify(rows))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
