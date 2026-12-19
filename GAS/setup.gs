/**
 * Student Registration System — Sheet Setup Script
 * 
 * Run this ONCE from the Apps Script editor to create:
 *   - Main sheet: "Registrations" (all registration data)
 *   - Sub-sheet 1: "Email_Log" (email send history / retry tracking)
 *   - Sub-sheet 2: "Stats" (auto-calculated summary)
 *   - Sub-sheet 3: "Config" (admin settings / dropdown values)
 *   - Sub-sheet 4: "Errors" (failed email / error log)
 *
 * HOW TO RUN:
 *   1. Open your Google Sheet → Extensions → Apps Script
 *   2. Paste this file as Setup.gs
 *   3. Set SPREADSHEET_ID in Script Properties (or use active sheet)
 *   4. Run function: setupAllSheets()
 *   5. Authorize when prompted
 */

var TIMEZONE = "Asia/Kolkata";

// ============================================================
// MAIN SETUP FUNCTION — Run this once
// ============================================================
function setupAllSheets() {
  var ss = getSpreadsheet();
  ss.setSpreadsheetTimeZone(TIMEZONE);

  createRegistrationsSheet(ss);
  createEmailLogSheet(ss);
  createStatsSheet(ss);
  createConfigSheet(ss);
  createErrorsSheet(ss);

  // Remove default "Sheet1" if it exists and is empty
  removeDefaultSheet(ss);

  SpreadsheetApp.getUi().alert(
    "✅ Setup Complete!\n\n" +
    "Sheets created:\n" +
    "• Registrations (main data)\n" +
    "• Email_Log (email history)\n" +
    "• Stats (summary)\n" +
    "• Config (settings)\n" +
    "• Errors (error log)\n\n" +
    "Ab aap form submit kar sakte hain."
  );
}

// ============================================================
// Helper: Get spreadsheet by ID or active
// ============================================================
function getSpreadsheet() {
  var ssId = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (ssId) {
    return SpreadsheetApp.openById(ssId);
  }
  // Fallback: active spreadsheet (if script is bound to sheet)
  var active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) {
    PropertiesService.getScriptProperties().setProperty("SPREADSHEET_ID", active.getId());
    return active;
  }
  throw new Error("SPREADSHEET_ID not set and no active spreadsheet found.");
}

// ============================================================
// 1. Registrations (Main Sheet)
// ============================================================
function createRegistrationsSheet(ss) {
  var name = "Registrations";
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }

  var headers = [
    "Registration ID", "Request ID", "Created At",
    "Full Name", "Email", "Mobile", "WhatsApp", "City",
    "College", "Course", "Branch", "Academic Year",
    "Skills", "Referral Source", "Message", "Declaration",
    "Registration Status", "Admin Email Status", "Student Email Status",
    "Last Email Attempt", "Error Summary"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, headers.length, 140);

  // Header styling
  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground("#2563eb");
  headerRange.setFontColor("#ffffff");
  headerRange.setFontWeight("bold");
  headerRange.setHorizontalAlignment("center");
  headerRange.setVerticalAlignment("middle");
  sheet.setRowHeight(1, 32);

  // Text format for all data cells (prevents formula injection)
  sheet.getRange(2, 1, sheet.getMaxRows() - 1, headers.length).setNumberFormat("@");

  // Status dropdowns
  var statusRange = sheet.getRange(2, 18, sheet.getMaxRows() - 1, 1); // Admin Email Status
  statusRange.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(["pending", "sent", "failed"], true).build());

  var studentStatusRange = sheet.getRange(2, 19, sheet.getMaxRows() - 1, 1); // Student Email Status
  studentStatusRange.setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(["pending", "sent", "failed"], true).build());

  sheet.autoResizeColumns(3, 3); // Created At column wider
}

// ============================================================
// 2. Email_Log (Sub-sheet for email history)
// ============================================================
function createEmailLogSheet(ss) {
  var name = "Email_Log";
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }

  var headers = [
    "Timestamp", "Registration ID", "Email Type",
    "Recipient", "Status", "Error Message", "Attempt Number"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, headers.length, 150);

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground("#0ea5e9");
  headerRange.setFontColor("#ffffff");
  headerRange.setFontWeight("bold");
  headerRange.setHorizontalAlignment("center");
  sheet.setRowHeight(1, 32);

  sheet.getRange(2, 1, sheet.getMaxRows() - 1, headers.length).setNumberFormat("@");

  // Email Type dropdown
  sheet.getRange(2, 3, sheet.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["Admin Notification", "Student Acknowledgement"], true).build()
  );

  // Status dropdown
  sheet.getRange(2, 5, sheet.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["sent", "failed"], true).build()
  );
}

// ============================================================
// 3. Stats (Sub-sheet with live formulas)
// ============================================================
function createStatsSheet(ss) {
  var name = "Stats";
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }

  // Title
  sheet.getRange("A1").setValue("📊 Registration Statistics").setFontSize(14).setFontWeight("bold");
  sheet.getRange("A1:C1").merge();
  sheet.getRange("A1").setHorizontalAlignment("center");

  // Labels and formulas
  var rows = [
    ["Metric", "Value", "Notes"],
    ["Total Registrations", '=COUNTA(Registrations!A2:A)', "All registered students"],
    ["Today's Registrations", '=COUNTIF(Registrations!C2:C, TODAY())', "Registered today"],
    ["This Week", '=COUNTIFS(Registrations!C2:C, ">="&TODAY()-7)', "Last 7 days"],
    ["This Month", '=COUNTIFS(Registrations!C2:C, ">="&EOMONTH(TODAY(),-1)+1)', "Current month"],
    ["Admin Emails Sent", '=COUNTIF(Registrations!R2:R, "sent")', "Successful admin emails"],
    ["Admin Emails Failed", '=COUNTIF(Registrations!R2:R, "failed")', "Failed admin emails"],
    ["Student Emails Sent", '=COUNTIF(Registrations!S2:S, "sent")', "Successful student emails"],
    ["Student Emails Failed", '=COUNTIF(Registrations!S2:S, "failed")', "Failed student emails"],
    ["Pending Emails", '=COUNTIF(Registrations!R2:R, "pending") + COUNTIF(Registrations!S2:S, "pending")', "Awaiting send"],
    ["Unique Colleges", '=SUMPRODUCT((Registrations!I2:I<>"")/COUNTIF(Registrations!I2:I, Registrations!I2:I&""))', "Distinct colleges"],
    ["Unique Courses", '=SUMPRODUCT((Registrations!J2:J<>"")/COUNTIF(Registrations!J2:J, Registrations!J2:J&""))', "Distinct courses"],
    ["Last Updated", '=NOW()', "Auto-refreshes"]
  ];

  sheet.getRange(3, 1, rows.length, 3).setValues(rows);

  // Style header row
  var headerRange = sheet.getRange(3, 1, 1, 3);
  headerRange.setBackground("#2563eb").setFontColor("#ffffff").setFontWeight("bold");

  // Style metric labels
  sheet.getRange(4, 1, rows.length - 1, 1).setFontWeight("bold");

  // Column widths
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 120);
  sheet.setColumnWidth(3, 220);

  // Freeze
  sheet.setFrozenRows(3);

  // Format date/time row
  sheet.getRange(3 + rows.length - 1, 2).setNumberFormat("dd MMM yyyy, HH:mm:ss");
}

// ============================================================
// 4. Config (Sub-sheet for settings / dropdown options)
// ============================================================
function createConfigSheet(ss) {
  var name = "Config";
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }

  sheet.getRange("A1").setValue("⚙️ Configuration").setFontSize(14).setFontWeight("bold");
  sheet.getRange("A1:C1").merge();

  // Section 1: Admin settings
  sheet.getRange("A3").setValue("Setting").setFontWeight("bold");
  sheet.getRange("B3").setValue("Value").setFontWeight("bold");
  sheet.getRange("A3:B3").setBackground("#2563eb").setFontColor("#ffffff");

  var settings = [
    ["Administrator Email", PropertiesService.getScriptProperties().getProperty("ADMIN_EMAIL") || "admin@example.com"],
    ["Spreadsheet ID", ss.getId()],
    ["Time Zone", TIMEZONE],
    ["Form Version", "1.0"]
  ];
  sheet.getRange(4, 1, settings.length, 2).setValues(settings);

  // Section 2: Academic Year options
  sheet.getRange("A10").setValue("Academic Year Options").setFontWeight("bold");
  var years = [["1st"], ["2nd"], ["3rd"], ["4th"], ["Graduated"], ["Other"]];
  sheet.getRange(11, 1, years.length, 1).setValues(years);

  // Section 3: Referral options
  sheet.getRange("C10").setValue("Referral Source Options").setFontWeight("bold");
  var referrals = [["Instagram"], ["WhatsApp"], ["Friends"], ["College"], ["Other"]];
  sheet.getRange(11, 3, referrals.length, 1).setValues(referrals);

  // Section 4: Email templates (info)
  sheet.getRange("A20").setValue("Email Templates").setFontWeight("bold");
  sheet.getRange("A21").setValue("Admin Subject").setFontWeight("bold");
  sheet.getRange("B21").setValue("New Student Registration – [REG-ID]");
  sheet.getRange("A22").setValue("Student Subject").setFontWeight("bold");
  sheet.getRange("B22").setValue("Registration Successful – [REG-ID]");

  sheet.setColumnWidth(1, 220);
  sheet.setColumnWidth(2, 300);
  sheet.setColumnWidth(3, 220);
  sheet.setFrozenRows(3);
}

// ============================================================
// 5. Errors (Sub-sheet for error log)
// ============================================================
function createErrorsSheet(ss) {
  var name = "Errors";
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  } else {
    sheet.clear();
  }

  var headers = [
    "Timestamp", "Registration ID", "Error Type",
    "Error Message", "Stack Trace", "Resolved?"
  ];

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.setFrozenRows(1);
  sheet.setColumnWidths(1, headers.length, 180);

  var headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground("#dc2626").setFontColor("#ffffff").setFontWeight("bold");
  headerRange.setHorizontalAlignment("center");
  sheet.setRowHeight(1, 32);

  sheet.getRange(2, 1, sheet.getMaxRows() - 1, headers.length).setNumberFormat("@");

  // Resolved dropdown
  sheet.getRange(2, 6, sheet.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(["No", "Yes"], true).build()
  );
}

// ============================================================
// Helper: Remove default Sheet1 if empty
// ============================================================
function removeDefaultSheet(ss) {
  var defaultSheet = ss.getSheetByName("Sheet1");
  if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }
}

// ============================================================
// BONUS: Delete all sub-sheets (reset)
// ============================================================
function resetAllSheets() {
  var ui = SpreadsheetApp.getUi();
  var response = ui.alert(
    "⚠️ Reset All Sheets?",
    "This will DELETE all data in Registrations, Email_Log, Stats, Config, and Errors sheets. Are you sure?",
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  var ss = getSpreadsheet();
  ["Registrations", "Email_Log", "Stats", "Config", "Errors"].forEach(function (name) {
    var sheet = ss.getSheetByName(name);
    if (sheet) ss.deleteSheet(sheet);
  });

  setupAllSheets();
}

// ============================================================
// BONUS: Quick check — list all sheets
// ============================================================
function listAllSheets() {
  var ss = getSpreadsheet();
  var sheets = ss.getSheets();
  var names = sheets.map(function (s) {
    return "• " + s.getName() + " (" + s.getLastRow() + " rows, " + s.getLastColumn() + " cols)";
  }).join("\n");
  SpreadsheetApp.getUi().alert("📋 Sheets in this spreadsheet:\n\n" + names);
}