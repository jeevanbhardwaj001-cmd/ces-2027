const CONFIG = {
  spreadsheetId: "1JSBx61FDg5TlRnmCXyHu1eizU1a38q8dJf0NPVZst0U",
  sheetName: "CES 2027 Leads",
  recipients: ["jeevan.kumar@novushitech.com"]
};

const HEADERS = [
  "Received at",
  "Name",
  "Email",
  "Company",
  "Role",
  "Preferred day",
  "Equipment",
  "Source",
  "Medium",
  "Campaign"
];

function doPost(event) {
  try {
    const data = event && event.parameter ? event.parameter : {};
    const name = String(data.name || "").trim();
    const email = String(data.email || "").trim();
    const company = String(data.company || "").trim();
    const role = String(data.role || "").trim();

    if (!name || !company || !role || !isValidEmail(email)) {
      return jsonResponse({
        ok: false,
        message: "Please provide a name, valid email, company, and role."
      });
    }

    const spreadsheet = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    const sheet = spreadsheet.getSheetByName(CONFIG.sheetName) ||
      spreadsheet.insertSheet(CONFIG.sheetName);
    const row = [
      new Date(),
      safeCell(name),
      safeCell(email),
      safeCell(company),
      safeCell(role),
      safeCell(data.preferred_day),
      safeCell(data.equipment),
      safeCell(data.source),
      safeCell(data.medium),
      safeCell(data.campaign)
    ];

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(HEADERS);
      }
      sheet.appendRow(row);
    } finally {
      lock.releaseLock();
    }

    const subject = "CES 2027 meeting request";
    try {
      MailApp.sendEmail({
        to: CONFIG.recipients.join(","),
        subject,
        body: createEmailBody(data, email)
      });
      return jsonResponse({ ok: true, emailSent: true });
    } catch (emailError) {
      console.error("The request was saved, but its notification email failed.", emailError);
      return jsonResponse({ ok: true, emailSent: false });
    }
  } catch (error) {
    console.error("Could not process the CES 2027 booking request.", error);
    return jsonResponse({
      ok: false,
      message: "We couldn't save your booking request. Please try again."
    });
  }
}

function createEmailBody(data, email) {
  const fields = [
    ["Name", data.name],
    ["Work email", email],
    ["Company", data.company],
    ["Role", data.role],
    ["Preferred day", data.preferred_day],
    ["What they run today", data.equipment],
    ["Source", data.source],
    ["Medium", data.medium],
    ["Campaign", data.campaign]
  ];

  const submission = fields
    .filter(([, value]) => value)
    .map(([label, value]) => label + ": " + value)
    .join("\n");

  return `${submission}\n\nCES 2027 visit details:\nLas Vegas Convention Center\nSouth Hall 3, Robotics & Components\nBooth 40779\n25-minute meeting. Agree on a time with the attendee, then send a calendar invitation.`;
}

function isValidEmail(email) {
  return /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email);
}

function safeCell(value) {
  const text = String(value == null ? "" : value).trim();
  return /^[\s]*[=+\-@]/.test(text) ? "'" + text : text;
}

function jsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}
