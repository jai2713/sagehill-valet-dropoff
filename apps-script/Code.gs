// ============================================================
// Manny's Valet Dropoff — Google Apps Script API
// Sheet ID: 1XQex6T3HN2Fr78Sgg7H1BM_-aT-mHkEyRsvTi4MNUaY
// Deployed as Web App (Execute as: Me, Access: Anyone)
// ============================================================

var SHEET_ID = "1XQex6T3HN2Fr78Sgg7H1BM_-aT-mHkEyRsvTi4MNUaY";
var BOOKINGS_SHEET = "BOOKINGS";
var LOG_SHEET = "STAFF_LOG";
var CONFIG_SHEET = "CONFIG";

// ── Column index map (1-based) ──────────────────────────────
var COL = {
  booking_id:         1,
  created_at:         2,
  customer_name:      3,
  customer_email:     4,
  customer_phone:     5,
  dropoff_date:       6,
  dropoff_time:       7,
  status:             8,
  status_updated_at:  9,
  cal_event_id:       10,
  confirmation_sent:  11,
  refund_amount:      12,
  payment_sent_at:    13,
  payment_method:     14,
  notes:              15,
  source:             16,
  staff_notes:        17,
  last_updated:       18
};

// ── CORS helper ─────────────────────────────────────────────
function corsResponse(data) {
  var output = ContentService.createTextOutput(JSON.stringify(data));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

// ── Entry Points ─────────────────────────────────────────────
function doGet(e) {
  var action = e.parameter.action || "";
  try {
    if (action === "getBookings")     return corsResponse(getBookings(e));
    if (action === "getBooking")      return corsResponse(getBooking(e));
    if (action === "getConfig")       return corsResponse(getConfig());
    return corsResponse({ error: "Unknown GET action: " + action });
  } catch(err) {
    return corsResponse({ error: err.message });
  }
}

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch(err) {}
  var action = body.action || e.parameter.action || "";
  try {
    if (action === "createBooking")   return corsResponse(createBooking(body));
    if (action === "updateStatus")    return corsResponse(updateStatus(body));
    if (action === "updateBooking")   return corsResponse(updateBooking(body));
    if (action === "deleteBooking")   return corsResponse(deleteBooking(body));
    return corsResponse({ error: "Unknown POST action: " + action });
  } catch(err) {
    return corsResponse({ error: err.message });
  }
}

// ── ID Generator ─────────────────────────────────────────────
function generateBookingId() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(BOOKINGS_SHEET);
  var lastRow = sheet.getLastRow();
  // Count actual bookings (skip header + example row)
  var num = Math.max(lastRow - 1, 1);
  return "MVD-" + String(num).padStart(4, "0");
}

// ── CREATE BOOKING ───────────────────────────────────────────
function createBooking(data) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(BOOKINGS_SHEET);

  var now = new Date();
  var bookingId = generateBookingId();

  var row = [
    bookingId,                                    // A booking_id
    Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss"),  // B created_at
    data.customer_name   || "",                   // C customer_name
    data.customer_email  || "",                   // D customer_email
    data.customer_phone  || "",                   // E customer_phone
    data.dropoff_date    || "",                   // F dropoff_date
    data.dropoff_time    || "",                   // G dropoff_time
    "Booked",                                     // H status
    Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss"),  // I status_updated_at
    data.cal_event_id    || "",                   // J cal_event_id
    "FALSE",                                      // K confirmation_sent
    "",                                           // L refund_amount
    "",                                           // M payment_sent_at
    "Interac e-Transfer",                         // N payment_method
    data.notes           || "",                   // O notes
    data.source          || "Landing Page",       // P source
    "",                                           // Q staff_notes
    Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss")   // R last_updated
  ];

  sheet.appendRow(row);
  logActivity(bookingId, "CREATED", "New booking created for " + data.customer_name);

  return {
    success: true,
    booking_id: bookingId,
    message: "Booking created successfully"
  };
}

// ── GET ALL BOOKINGS ─────────────────────────────────────────
function getBookings(e) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(BOOKINGS_SHEET);
  var data = sheet.getDataRange().getValues();

  if (data.length <= 2) return { bookings: [] }; // only header + example

  var headers = data[0];
  var bookings = [];

  for (var i = 2; i < data.length; i++) {  // skip row 1 (header) and row 2 (example)
    var row = data[i];
    if (!row[0]) continue; // skip empty rows
    var booking = {};
    for (var j = 0; j < headers.length; j++) {
      booking[headers[j]] = row[j];
    }
    bookings.push(booking);
  }

  // Optional filter by status
  var statusFilter = e && e.parameter && e.parameter.status;
  if (statusFilter) {
    bookings = bookings.filter(function(b) {
      return b.status === statusFilter;
    });
  }

  return { bookings: bookings, total: bookings.length };
}

// ── GET SINGLE BOOKING ───────────────────────────────────────
function getBooking(e) {
  var bookingId = e.parameter.booking_id;
  if (!bookingId) return { error: "booking_id required" };

  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(BOOKINGS_SHEET);
  var data = sheet.getDataRange().getValues();
  var headers = data[0];

  for (var i = 2; i < data.length; i++) {
    if (data[i][0] === bookingId) {
      var booking = {};
      for (var j = 0; j < headers.length; j++) {
        booking[headers[j]] = data[i][j];
      }
      return { booking: booking };
    }
  }
  return { error: "Booking not found: " + bookingId };
}

// ── UPDATE STATUS (Kanban stage change) ──────────────────────
// Valid statuses: Booked, En Route, Arrived, Processing, Completed, Cancelled
function updateStatus(data) {
  var validStatuses = ["Booked", "En Route", "Arrived", "Processing", "Completed", "Cancelled"];
  if (!data.booking_id) return { error: "booking_id required" };
  if (!data.status) return { error: "status required" };
  if (validStatuses.indexOf(data.status) === -1) {
    return { error: "Invalid status. Must be one of: " + validStatuses.join(", ") };
  }

  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(BOOKINGS_SHEET);
  var data_rows = sheet.getDataRange().getValues();
  var now = new Date();

  for (var i = 2; i < data_rows.length; i++) {
    if (data_rows[i][0] === data.booking_id) {
      var rowNum = i + 1; // 1-indexed
      var oldStatus = data_rows[i][COL.status - 1];
      sheet.getRange(rowNum, COL.status).setValue(data.status);
      sheet.getRange(rowNum, COL.status_updated_at).setValue(
        Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss")
      );
      sheet.getRange(rowNum, COL.last_updated).setValue(
        Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss")
      );

      // If completed, note refund amount if provided
      if (data.status === "Completed" && data.refund_amount) {
        sheet.getRange(rowNum, COL.refund_amount).setValue(data.refund_amount);
      }
      if (data.status === "Completed" && !data_rows[i][COL.payment_sent_at - 1]) {
        sheet.getRange(rowNum, COL.payment_sent_at).setValue(
          Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss")
        );
      }

      logActivity(data.booking_id, "STATUS_CHANGE", oldStatus + " → " + data.status);

      return {
        success: true,
        booking_id: data.booking_id,
        old_status: oldStatus,
        new_status: data.status
      };
    }
  }
  return { error: "Booking not found: " + data.booking_id };
}

// ── UPDATE BOOKING (generic field update) ───────────────────
function updateBooking(data) {
  if (!data.booking_id) return { error: "booking_id required" };

  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(BOOKINGS_SHEET);
  var data_rows = sheet.getDataRange().getValues();
  var now = new Date();

  for (var i = 2; i < data_rows.length; i++) {
    if (data_rows[i][0] === data.booking_id) {
      var rowNum = i + 1;
      var updatedFields = [];

      // Update any provided fields
      var fieldMap = {
        customer_name:     COL.customer_name,
        customer_email:    COL.customer_email,
        customer_phone:    COL.customer_phone,
        dropoff_date:      COL.dropoff_date,
        dropoff_time:      COL.dropoff_time,
        cal_event_id:      COL.cal_event_id,
        confirmation_sent: COL.confirmation_sent,
        refund_amount:     COL.refund_amount,
        payment_sent_at:   COL.payment_sent_at,
        notes:             COL.notes,
        staff_notes:       COL.staff_notes,
        source:            COL.source
      };

      for (var field in fieldMap) {
        if (data[field] !== undefined) {
          sheet.getRange(rowNum, fieldMap[field]).setValue(data[field]);
          updatedFields.push(field);
        }
      }

      sheet.getRange(rowNum, COL.last_updated).setValue(
        Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss")
      );

      logActivity(data.booking_id, "UPDATED", "Fields updated: " + updatedFields.join(", "));
      return { success: true, booking_id: data.booking_id, updated_fields: updatedFields };
    }
  }
  return { error: "Booking not found: " + data.booking_id };
}

// ── DELETE / CANCEL BOOKING ──────────────────────────────────
function deleteBooking(data) {
  // Soft delete — just set status to Cancelled
  return updateStatus({ booking_id: data.booking_id, status: "Cancelled" });
}

// ── GET CONFIG ───────────────────────────────────────────────
function getConfig() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(CONFIG_SHEET);
  if (!sheet) return { error: "CONFIG sheet not found" };
  var data = sheet.getDataRange().getValues();
  var config = {};
  for (var i = 1; i < data.length; i++) {
    if (data[i][0]) config[data[i][0]] = data[i][1];
  }
  return { config: config };
}

// ── ACTIVITY LOG ─────────────────────────────────────────────
function logActivity(bookingId, action, details) {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sheet = ss.getSheetByName(LOG_SHEET);
  if (!sheet) return;
  var now = new Date();
  sheet.appendRow([
    Utilities.formatDate(now, "America/Edmonton", "yyyy-MM-dd HH:mm:ss"),
    bookingId,
    action,
    details
  ]);
}

// ── SETUP: run once to create all sheets ────────────────────
function setupSheets() {
  var ss = SpreadsheetApp.openById(SHEET_ID);

  // Rename default Sheet1 to BOOKINGS
  var defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet) defaultSheet.setName(BOOKINGS_SHEET);

  // Create STAFF_LOG sheet
  if (!ss.getSheetByName(LOG_SHEET)) {
    var logSheet = ss.insertSheet(LOG_SHEET);
    logSheet.getRange("A1:D1").setValues([["timestamp", "booking_id", "action", "details"]]);
  }

  // Create CONFIG sheet
  if (!ss.getSheetByName(CONFIG_SHEET)) {
    var configSheet = ss.insertSheet(CONFIG_SHEET);
    configSheet.getRange("A1:B1").setValues([["key", "value"]]);
    configSheet.getRange("A2:B8").setValues([
      ["business_name",       "Sage Hill Bottle Depot"],
      ["business_email",      "info@sagehillbottledepot.ca"],
      ["manny_notify_email",  "info@sagehillbottledepot.ca"],
      ["timezone",            "America/Edmonton"],
      ["payment_method",      "Interac e-Transfer"],
      ["booking_window_days", "14"],
      ["slot_duration_mins",  "10"]
    ]);
  }

  return "Setup complete!";
}
