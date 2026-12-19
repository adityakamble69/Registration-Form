/**
 * Student Registration System — Google Apps Script backend
 * Deploy as Web App: Execute as script owner, access as needed by relay.
 *
 * Script Properties required:
 *   SPREADSHEET_ID
 *   ADMIN_EMAIL
 *   RELAY_SECRET
 */

var SHEET_NAME = "Registrations";
var TIMEZONE = "Asia/Kolkata";

// ---------- Entry point ----------
function doPost(e) {
  var lock = null;
  try {
    // Parse JSON body
    var body = parseRequestBody(e);
    if (!body) {
      return jsonResponse({ ok: false, code: "VALIDATION_ERROR", message: "Invalid request body." });
    }

    // Verify relay secret
    var expectedSecret = PropertiesService.getScriptProperties().getProperty("RELAY_SECRET");
    if (!expectedSecret || body.relaySecret !== expectedSecret) {
      return jsonResponse({ ok: false, code: "SERVER_ERROR", message: "Unauthorized." });
    }

    // Rate limiting / anti-spam (simple per-email cooldown via CacheService)
    if (isRateLimited(body.email)) {
      return jsonResponse({ ok: false, code: "RATE_LIMITED", message: "Too many attempts. Please wait and try again." });
    }

    // Validate
    var validation = validatePayload(body);
    if (!validation.valid) {
      return jsonResponse({ ok: false, code: "VALIDATION_ERROR", message: validation.message });
    }

    // Acquire lock for duplicate check + ID allocation + sheet write
    lock = LockService.getScriptLock();
    lock.waitLock(30000);

    var sheet = getSheet();

    // Idempotency: check requestId
    var existingByRequest = findByRequestId(sheet, body.requestId);
    if (existingByRequest) {
      lock.releaseLock();
      lock = null;
      return jsonResponse({ ok: true, registrationId: existingByRequest.registrationId });
    }

    // Duplicate email check
    var existingByEmail = findByEmail(sheet, body.email);
    if (existingByEmail) {
      lock.releaseLock();
      lock = null;
      return jsonResponse({ ok: false, code: "DUPLICATE_EMAIL", message: "This email is already registered." });
    }

    // Allocate registration ID
    var registrationId = allocateRegistrationId(sheet);

    // Build row
    var now = new Date();
    var row = [
      registrationId,                 // Registration ID
      body.requestId,                 // Request ID
      now,                            // Created At
      body.fullName,                  // Full Name
      body.email,                     // Email
      body.mobile,                    // Mobile
      body.whatsapp || "",            // WhatsApp
      body.city,                      // City
      body.college,                   // College
      body.course,                    // Course
      body.branch,                    // Branch
      body.academicYear,              // Academic Year
      body.skills || "",              // Skills
      body.referral || "",            // Referral Source
      body.message || "",             // Message
      body.declaration ? "Yes" : "No",// Declaration
      "Registered",                   // Registration Status
      "pending",                      // Admin Email Status
      "pending",                      // Student Email Status
      "",                             // Last Email Attempt
      ""                              // Error Summary
    ];

    // Write as literal text to prevent formula injection
    var range = sheet.getRange(sheet.getLastRow() + 1, 1, 1, row.length);
    range.setNumberFormat("@"); // Set text format before writing
    range.setValues([row]);

    // Release lock before sending email
    lock.releaseLock();
    lock = null;

    // Send emails independently
    var adminStatus = "pending";
    var studentStatus = "pending";
    var errorSummary = "";
    var lastAttempt = new Date();

    try {
      sendAdminEmail(registrationId, now, body);
      adminStatus = "sent";
    } catch (adminErr) {
      adminStatus = "failed";
      errorSummary += "Admin email failed: " + adminErr.message + "; ";
    }

    try {
      sendStudentEmail(registrationId, body);
      studentStatus = "sent";
    } catch (studentErr) {
      studentStatus = "failed";
      errorSummary += "Student email failed: " + studentErr.message + "; ";
    }

    // Update email statuses in the row
    updateEmailStatuses(sheet, registrationId, adminStatus, studentStatus, lastAttempt, errorSummary);

    return jsonResponse({ ok: true, registrationId: registrationId });
  } catch (err) {
    if (lock) {
      try { lock.releaseLock(); } catch (e) {}
    }
    return jsonResponse({ ok: false, code: "SERVER_ERROR", message: "An unexpected error occurred." });
  }
}

// ---------- Helpers ----------
function parseRequestBody(e) {
  if (!e || !e.postData || !e.postData.contents) return null;
  try {
    return JSON.parse(e.postData.contents);
  } catch (err) {
    return null;
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet() {
  var ssId = PropertiesService.getScriptProperties().getProperty("SPREADSHEET_ID");
  if (!ssId) throw new Error("SPREADSHEET_ID not configured.");
  var ss = SpreadsheetApp.openById(ssId);
  ss.setSpreadsheetTimeZone(TIMEZONE);
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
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
  }
  return sheet;
}

function findByRequestId(sheet, requestId) {
  if (!requestId) return null;
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (data[i][1] === requestId) {
      return { row: i + 1, registrationId: data[i][0] };
    }
  }
  return null;
}

function findByEmail(sheet, email) {
  if (!email) return null;
  var normalized = String(email).trim().toLowerCase();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][4]).trim().toLowerCase() === normalized) {
      return { row: i + 1, registrationId: data[i][0] };
    }
  }
  return null;
}

function allocateRegistrationId(sheet) {
  var data = sheet.getDataRange().getValues();
  var maxNum = 0;
  for (var i = 1; i < data.length; i++) {
    var id = String(data[i][0] || "");
    var match = id.match(/^REG-(\d+)$/);
    if (match) {
      var num = parseInt(match[1], 10);
      if (num > maxNum) maxNum = num;
    }
  }
  var next = maxNum + 1;
  return "REG-" + ("0000" + next).slice(-4);
}

function validatePayload(body) {
  function isStr(v) { return typeof v === "string"; }
  function trimmed(v) { return isStr(v) ? v.trim() : ""; }

  var fullName = trimmed(body.fullName);
  if (fullName.length < 2 || fullName.length > 100) {
    return { valid: false, message: "Full name must be 2–100 characters." };
  }

  var email = trimmed(body.email).toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
    return { valid: false, message: "Invalid email address." };
  }

  var mobile = trimmed(body.mobile).replace(/[\s\-()]/g, "");
  if (!/^(\+91)?[6-9]\d{9}$/.test(mobile)) {
    return { valid: false, message: "Invalid mobile number." };
  }

  var whatsapp = trimmed(body.whatsapp).replace(/[\s\-()]/g, "");
  if (whatsapp && !/^(\+91)?[6-9]\d{9}$/.test(whatsapp)) {
    return { valid: false, message: "Invalid WhatsApp number." };
  }

  var city = trimmed(body.city);
  if (city.length < 2 || city.length > 100) {
    return { valid: false, message: "City must be 2–100 characters." };
  }

  var college = trimmed(body.college);
  if (college.length < 2 || college.length > 150) {
    return { valid: false, message: "College must be 2–150 characters." };
  }

  var course = trimmed(body.course);
  if (!course) {
    return { valid: false, message: "Course is required." };
  }

  var branch = trimmed(body.branch);
  if (!branch) {
    return { valid: false, message: "Branch is required." };
  }

  var academicYear = trimmed(body.academicYear);
  var allowedYears = ["1st", "2nd", "3rd", "4th", "Graduated", "Other"];
  if (allowedYears.indexOf(academicYear) === -1) {
    return { valid: false, message: "Invalid academic year." };
  }

  var skills = trimmed(body.skills);
  if (skills.length > 300) {
    return { valid: false, message: "Skills must be 300 characters or fewer." };
  }

  var message = trimmed(body.message);
  if (message.length > 1000) {
    return { valid: false, message: "Message must be 1,000 characters or fewer." };
  }

  if (body.declaration !== true) {
    return { valid: false, message: "Declaration must be accepted." };
  }

  // Sanitize returned values
  body.fullName = fullName;
  body.email = email;
  body.mobile = mobile;
  body.whatsapp = whatsapp;
  body.city = city;
  body.college = college;
  body.course = course;
  body.branch = branch;
  body.academicYear = academicYear;
  body.skills = skills;
  body.message = message;

  return { valid: true };
}

function isRateLimited(email) {
  try {
    var cache = CacheService.getScriptCache();
    var key = "rl_" + String(email).trim().toLowerCase();
    var existing = cache.get(key);
    if (existing) return true;
    cache.put(key, "1", 60); // 60-second cooldown
    return false;
  } catch (e) {
    return false;
  }
}

function updateEmailStatuses(sheet, registrationId, adminStatus, studentStatus, lastAttempt, errorSummary) {
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(registrationId)) {
      var row = i + 1;
      sheet.getRange(row, 18).setValue(adminStatus);       // Admin Email Status
      sheet.getRange(row, 19).setValue(studentStatus);     // Student Email Status
      sheet.getRange(row, 20).setValue(lastAttempt);       // Last Email Attempt
      sheet.getRange(row, 21).setValue(errorSummary);      // Error Summary
      break;
    }
  }
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function sendAdminEmail(registrationId, timestamp, body) {
  var adminEmail = PropertiesService.getScriptProperties().getProperty("ADMIN_EMAIL");
  if (!adminEmail) throw new Error("ADMIN_EMAIL not configured.");

  // Quota check
  if (MailApp.getRemainingDailyQuota() < 1) {
    throw new Error("Email quota exhausted.");
  }

  var tz = TIMEZONE;
  var ts = Utilities.formatDate(timestamp, tz, "dd MMM yyyy, HH:mm:ss z");

  var subject = "New Student Registration – " + registrationId;

  var plain = [
    "Hello Admin,",
    "",
    "A new student has registered.",
    "",
    "Registration ID: " + registrationId,
    "Timestamp: " + ts,
    "",
    "Student Details:",
    "Full Name: " + body.fullName,
    "Email: " + body.email,
    "Mobile: " + body.mobile,
    "WhatsApp: " + (body.whatsapp || "N/A"),
    "City: " + body.city,
    "",
    "Academic Details:",
    "College: " + body.college,
    "Course: " + body.course,
    "Branch: " + body.branch,
    "Academic Year: " + body.academicYear,
    "",
    "Skills: " + (body.skills || "N/A"),
    "Referral Source: " + (body.referral || "N/A"),
    "Message: " + (body.message || "N/A"),
    "",
    "Regards,",
    "Registration System"
  ].join("\n");

  var html = [
    "<p>Hello Admin,</p>",
    "<p>A new student has registered.</p>",
    "<p><strong>Registration ID:</strong> " + escapeHtml(registrationId) + "<br>",
    "<strong>Timestamp:</strong> " + escapeHtml(ts) + "</p>",
    "<h4>Student Details</h4>",
    "<p><strong>Full Name:</strong> " + escapeHtml(body.fullName) + "<br>",
    "<strong>Email:</strong> " + escapeHtml(body.email) + "<br>",
    "<strong>Mobile:</strong> " + escapeHtml(body.mobile) + "<br>",
    "<strong>WhatsApp:</strong> " + escapeHtml(body.whatsapp || "N/A") + "<br>",
    "<strong>City:</strong> " + escapeHtml(body.city) + "</p>",
    "<h4>Academic Details</h4>",
    "<p><strong>College:</strong> " + escapeHtml(body.college) + "<br>",
    "<strong>Course:</strong> " + escapeHtml(body.course) + "<br>",
    "<strong>Branch:</strong> " + escapeHtml(body.branch) + "<br>",
    "<strong>Academic Year:</strong> " + escapeHtml(body.academicYear) + "</p>",
    "<p><strong>Skills:</strong> " + escapeHtml(body.skills || "N/A") + "<br>",
    "<strong>Referral Source:</strong> " + escapeHtml(body.referral || "N/A") + "<br>",
    "<strong>Message:</strong> " + escapeHtml(body.message || "N/A") + "</p>",
    "<p>Regards,<br>Registration System</p>"
  ].join("");

  MailApp.sendEmail({
    to: adminEmail,
    subject: subject,
    body: plain,
    htmlBody: html
  });
}

function sendStudentEmail(registrationId, body) {
  if (MailApp.getRemainingDailyQuota() < 1) {
    throw new Error("Email quota exhausted.");
  }

  var subject = "🎓 Registration Confirmed – " + registrationId;

  // ---------- PLAIN TEXT VERSION (fallback) ----------
  var plain = [
    "Dear " + body.fullName + ",",
    "",
    "Congratulations! Your registration has been successfully confirmed.",
    "",
    "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━",
    "REGISTRATION ID: " + registrationId,
    "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━",
    "",
    "Here are your registered details:",
    "• Full Name: " + body.fullName,
    "• Email: " + body.email,
    "• Mobile: " + body.mobile,
    "• City: " + body.city,
    "• College: " + body.college,
    "• Course: " + body.course + " (" + body.branch + ")",
    "• Academic Year: " + body.academicYear,
    "",
    "What happens next?",
    "1. Our team will review your registration.",
    "2. We will contact you shortly on your registered email/mobile.",
    "3. Keep your Registration ID safe for future reference.",
    "",
    "If you have any questions, simply reply to this email.",
    "",
    "Best regards,",
    "Registration Team"
  ].join("\n");

  // ---------- BRANDED HTML VERSION ----------
  var html = [
    '<!DOCTYPE html>',
    '<html>',
    '<head>',
    '<meta charset="UTF-8">',
    '<meta name="viewport" content="width=device-width, initial-scale=1.0">',
    '</head>',
    '<body style="margin:0; padding:0; background-color:#f5f7fb; font-family:Segoe UI, Roboto, Helvetica, Arial, sans-serif; color:#1f2937;">',

    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background-color:#f5f7fb; padding:24px 12px;">',
    '<tr><td align="center">',

    // Main Card
    '<table role="presentation" width="600" cellpadding="0" cellspacing="0" style="max-width:600px; width:100%; background-color:#ffffff; border-radius:16px; overflow:hidden; box-shadow:0 8px 30px rgba(0,0,0,0.08);">',

    // Header (Green)
    '<tr>',
    '<td style="background:linear-gradient(135deg,#0b3b2e 0%,#14664d 100%); padding:32px 28px; text-align:center;">',
    '<div style="font-size:42px; line-height:1; margin-bottom:10px;">🎓</div>',
    '<h1 style="margin:0; color:#ffffff; font-size:22px; font-weight:700; letter-spacing:-0.3px;">Registration Confirmed!</h1>',
    '<p style="margin:8px 0 0; color:#d1fae5; font-size:14px;">Welcome aboard — your seat is booked.</p>',
    '</td>',
    '</tr>',

    // Greeting
    '<tr>',
    '<td style="padding:28px 28px 8px;">',
    '<p style="margin:0 0 6px; font-size:16px; color:#111827;">Dear <strong>' + escapeHtml(body.fullName) + '</strong>,</p>',
    '<p style="margin:0; font-size:15px; color:#4b5563; line-height:1.6;">Thank you for registering with us. Your registration has been <strong style="color:#16a34a;">successfully received</strong> and our team is excited to connect with you!</p>',
    '</td>',
    '</tr>',

    // Registration ID Highlight Box
    '<tr>',
    '<td style="padding:20px 28px;">',
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background-color:#f0fdf4; border:2px dashed #86efac; border-radius:12px;">',
    '<tr><td style="padding:18px; text-align:center;">',
    '<p style="margin:0 0 4px; font-size:12px; color:#166534; text-transform:uppercase; letter-spacing:1px; font-weight:700;">Your Registration ID</p>',
    '<p style="margin:0; font-size:26px; font-weight:800; color:#0b3b2e; letter-spacing:1.5px;">' + escapeHtml(registrationId) + '</p>',
    '<p style="margin:8px 0 0; font-size:12px; color:#166534;">Please save this ID for future reference.</p>',
    '</td></tr>',
    '</table>',
    '</td>',
    '</tr>',

    // Details Summary
    '<tr>',
    '<td style="padding:8px 28px 20px;">',
    '<h2 style="margin:0 0 12px; font-size:15px; color:#0b3b2e; font-weight:700;">📋 Your Registration Details</h2>',
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="border:1px solid #e5e7eb; border-radius:10px; overflow:hidden; font-size:14px;">',

    detailRow("Full Name", body.fullName),
    detailRow("Email", body.email),
    detailRow("Mobile", body.mobile),
    detailRow("City", body.city),
    detailRow("College / University", body.college),
    detailRow("Course / Degree", body.course),
    detailRow("Branch / Specialization", body.branch),
    detailRow("Academic Year", body.academicYear),

    '</table>',
    '</td>',
    '</tr>',

    // Next Steps
    '<tr>',
    '<td style="padding:0 28px 24px;">',
    '<h2 style="margin:0 0 12px; font-size:15px; color:#0b3b2e; font-weight:700;">🚀 What happens next?</h2>',
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="font-size:14px; color:#4b5563;">',
    '<tr><td style="padding:6px 0;"><span style="display:inline-block; width:24px; height:24px; background:#14664d; color:#fff; border-radius:50%; text-align:center; line-height:24px; font-weight:700; font-size:12px; margin-right:10px;">1</span>Our team will review your registration details.</td></tr>',
    '<tr><td style="padding:6px 0;"><span style="display:inline-block; width:24px; height:24px; background:#14664d; color:#fff; border-radius:50%; text-align:center; line-height:24px; font-weight:700; font-size:12px; margin-right:10px;">2</span>We will contact you shortly on your registered email or mobile.</td></tr>',
    '<tr><td style="padding:6px 0;"><span style="display:inline-block; width:24px; height:24px; background:#14664d; color:#fff; border-radius:50%; text-align:center; line-height:24px; font-weight:700; font-size:12px; margin-right:10px;">3</span>Keep your Registration ID safe for future communication.</td></tr>',
    '</table>',
    '</td>',
    '</tr>',

    // CTA / Contact Box
    '<tr>',
    '<td style="padding:0 28px 28px;">',
    '<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background-color:#f8fafc; border-left:4px solid #14664d; border-radius:6px;">',
    '<tr><td style="padding:14px 16px; font-size:13px; color:#4b5563; line-height:1.6;">',
    '<strong style="color:#0b3b2e;">Need help?</strong> If you have any questions or need to update your details, simply reply to this email. Our team will be happy to assist you.',
    '</td></tr>',
    '</table>',
    '</td>',
    '</tr>',

    // Footer
    '<tr>',
    '<td style="background-color:#0b3b2e; padding:20px 28px; text-align:center;">',
    '<p style="margin:0 0 4px; color:#ffffff; font-size:14px; font-weight:600;">Best regards,</p>',
    '<p style="margin:0; color:#d1fae5; font-size:13px;">Registration Team</p>',
    '<p style="margin:12px 0 0; color:#86efac; font-size:11px;">This is an automated confirmation email. Please do not share your Registration ID publicly.</p>',
    '</td>',
    '</tr>',

    '</table>',
    // End Main Card

    '</td></tr>',
    '</table>',
    '</body>',
    '</html>'
  ].join("");

  MailApp.sendEmail({
    to: body.email,
    subject: subject,
    body: plain,
    htmlBody: html,
    name: "Registration Team"
  });
}

// ---------- Helper: Row builder for detail table ----------
function detailRow(label, value) {
  return '<tr>' +
    '<td style="padding:9px 14px; background:#f9fafb; border-bottom:1px solid #e5e7eb; color:#6b7280; font-size:13px; width:42%;">' + escapeHtml(label) + '</td>' +
    '<td style="padding:9px 14px; border-bottom:1px solid #e5e7eb; color:#111827; font-size:13px; font-weight:600;">' + escapeHtml(value || "—") + '</td>' +
    '</tr>';
}

// ---------- Administrator-only retry (optional utility) ----------
// Run manually from the Apps Script editor or a time-driven trigger.
function retryFailedEmails() {
  var sheet = getSheet();
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var adminStatus = String(data[i][17] || "");
    var studentStatus = String(data[i][18] || "");
    if (adminStatus !== "failed" && studentStatus !== "failed") continue;

    var registrationId = data[i][0];
    var body = {
      fullName: data[i][3],
      email: data[i][4],
      mobile: data[i][5],
      whatsapp: data[i][6],
      city: data[i][7],
      college: data[i][8],
      course: data[i][9],
      branch: data[i][10],
      academicYear: data[i][11],
      skills: data[i][12],
      referral: data[i][13],
      message: data[i][14]
    };

    var newAdminStatus = adminStatus;
    var newStudentStatus = studentStatus;
    var errors = "";

    if (adminStatus === "failed") {
      try {
        sendAdminEmail(registrationId, data[i][2], body);
        newAdminStatus = "sent";
      } catch (e) {
        newAdminStatus = "failed";
        errors += "Admin retry failed: " + e.message + "; ";
      }
    }

    if (studentStatus === "failed") {
      try {
        sendStudentEmail(registrationId, body);
        newStudentStatus = "sent";
      } catch (e) {
        newStudentStatus = "failed";
        errors += "Student retry failed: " + e.message + "; ";
      }
    }

    sheet.getRange(i + 1, 18).setValue(newAdminStatus);
    sheet.getRange(i + 1, 19).setValue(newStudentStatus);
    sheet.getRange(i + 1, 20).setValue(new Date());
    sheet.getRange(i + 1, 21).setValue(errors);
  }
}