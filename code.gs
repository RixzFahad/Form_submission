/************ CONFIG ************/
const SPREADSHEET_ID = "16pjvSdeymdcfLqjOXb2Jiw-c0OiVJDfZ-NbzMDMbTZg";
const SHEET_NAME = "Client_request"; // your tab name
const NOTIFY_EMAIL = "warmachine007ak@gmail.com"; // where you want email alerts

// Optional: put a Drive Folder ID to store uploads.
// If empty, script will auto-create a folder once and reuse it.
const DRIVE_FOLDER_ID = "";
/********************************/

function doGet() {
  return HtmlService.createHtmlOutputFromFile("Index")
    .setTitle("Submit Your Business Problem")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

/**
 * Called from the frontend via google.script.run
 * data = { name, email, phone, businessType, urgency, problem, attachments[], voice, userAgent }
 */
function submitProblem(data) {
  try {
    const sheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error(`Sheet tab "${SHEET_NAME}" not found.`);

    const folder = getOrCreateFolder_();

    const timestamp = new Date();
    const name = safe_(data.name);
    const email = safe_(data.email);
    const phone = safe_(data.phone);
    const businessType = safe_(data.businessType);
    const urgency = safe_(data.urgency);
    const problem = safe_(data.problem);
    const userAgent = safe_(data.userAgent);

    // Save attachments (base64) to Drive
    const fileLinks = [];
    if (Array.isArray(data.attachments)) {
      data.attachments.forEach(att => {
        if (!att || !att.base64) return;
        const blob = Utilities.newBlob(
          Utilities.base64Decode(att.base64),
          att.mimeType || "application/octet-stream",
          att.name || `file-${Date.now()}`
        );
        const file = folder.createFile(blob);
        fileLinks.push(file.getUrl());
      });
    }

    // Save voice note (optional)
    let voiceLink = "";
    if (data.voice && data.voice.base64) {
      const v = data.voice;
      const vBlob = Utilities.newBlob(
        Utilities.base64Decode(v.base64),
        v.mimeType || "audio/webm",
        v.name || `voice-${Date.now()}.webm`
      );
      const vFile = folder.createFile(vBlob);
      voiceLink = vFile.getUrl();
    }

    // Write to Google Sheet (priority)
    sheet.appendRow([
      timestamp,
      name,
      email,
      phone,
      businessType,
      urgency,
      problem,
      fileLinks.join(", "),
      voiceLink,
      userAgent
    ]);

    // Email notification
    const subject = `New Business Request — ${name} (${urgency})`;
    const body =
`New submission received:

Name: ${name}
Email: ${email}
Phone: ${phone}
Business Type: ${businessType}
Urgency: ${urgency}

Problem:
${problem}

Files:
${fileLinks.length ? fileLinks.join("\n") : "None"}

Voice:
${voiceLink || "None"}

Time: ${timestamp}
`;

    MailApp.sendEmail(NOTIFY_EMAIL, subject, body);

    return { ok: true, message: "✅ Submitted successfully! We’ll contact you soon." };
  } catch (err) {
    return { ok: false, message: String(err) };
  }
}

function safe_(v) {
  return (v || "").toString().trim();
}

function getOrCreateFolder_() {
  if (DRIVE_FOLDER_ID) return DriveApp.getFolderById(DRIVE_FOLDER_ID);

  const props = PropertiesService.getScriptProperties();
  const existing = props.getProperty("UPLOAD_FOLDER_ID");
  if (existing) return DriveApp.getFolderById(existing);

  const folder = DriveApp.createFolder("Business-Intake-Uploads");
  props.setProperty("UPLOAD_FOLDER_ID", folder.getId());
  return folder;
}