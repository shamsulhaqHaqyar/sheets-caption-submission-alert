
// === CONFIGURATION ===

const CONFIG = {

  sheetName: "Captions",

  // Email address of NuWave company that must submit
  companyEmail: "example@gmail.com",

  // Your own "from" / sender name (shown in the From field)
  senderName: "Technology Team",

  // to the team-lead email that should be CC'd.
  subjectLeads: {
    "Biology" : "example@gmail.com",
    "Physics"  : "example@gmail.com",
    "Chemistry": "example@gmail.com",
    "Math"     : "example@gmail.com",
    "Islamic Studies"  : "example@gmail.com",
    // Add more subjects here …
  },

  // Fallback CC if a subject is not listed in subjectLeads above
  defaultCcEmail: "saani.shah93@gmail.com",

  // Column indexes (1-based, A=1)
  columns: {
    subject  : 2,   // B – Subject
    grade    : 3,   // C – GR
    ep       : 4,   // D – EP
    language : 5,   // E – Language
    committed: 6,   // F – Committed date
    submitted: 7,   // G – Submitted date
  },

  // First data row (skip header rows)
  firstDataRow: 3,
};


// === MAIN FUNCTION ===

function sendMissedSubmissionAlerts() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const sheet  = ss.getSheetByName(CONFIG.sheetName);

  if (!sheet) {
    Logger.log(`Sheet "${CONFIG.sheetName}" not found.`);
    return;
  }

  const today      = new Date();
  today.setHours(0, 0, 0, 0);                    // compare dates only

  const lastRow    = sheet.getLastRow();
  const firstRow   = CONFIG.firstDataRow;
  const numRows    = lastRow - firstRow + 1;

  if (numRows < 1) {
    Logger.log("No data rows found.");
    return;
  }

  const numCols  = Math.max(...Object.values(CONFIG.columns));
  const data     = sheet.getRange(firstRow, 1, numRows, numCols).getValues();

  const missedBySubject = {};

  data.forEach((row, i) => {
    const subject   = String(row[CONFIG.columns.subject   - 1] || "").trim();
    const grade     = row[CONFIG.columns.grade    - 1];
    const ep        = row[CONFIG.columns.ep       - 1];
    const language  = String(row[CONFIG.columns.language  - 1] || "").trim();
    const committed = row[CONFIG.columns.committed - 1];
    const submitted = row[CONFIG.columns.submitted - 1];

    if (!committed || committed === "") return;

    if (submitted && submitted !== "") return;

    const committedDate = new Date(committed);
    committedDate.setHours(0, 0, 0, 0);

    if (committedDate > today) return;

    if (!missedBySubject[subject]) missedBySubject[subject] = [];
    missedBySubject[subject].push({
      rowNum   : firstRow + i,
      grade,
      ep,
      language,
      committed: Utilities.formatDate(committedDate, ss.getSpreadsheetTimeZone(), "dd MMM yyyy"),
    });
  });

  if (Object.keys(missedBySubject).length === 0) {
    Logger.log("No missed submissions found today.");
    return;
  }

  Object.entries(missedBySubject).forEach(([subject, rows]) => {
    sendAlertEmail(subject, rows);
  });
}


// === EMAIL BUILDER ===

function sendAlertEmail(subject, rows) {
  const subjectCc = CONFIG.subjectLeads[subject] || CONFIG.defaultCcEmail;
  const ccEmail = `${subjectCc},example@gmail.com`;
  const count   = rows.length;

  const emailSubject =
    `⚠️ ${count} Unsubmitted Caption EP${count > 1 ? "s" : ""} — ${subject} (Committed date passed)`;

  let textBody = `Dear Team,\n\n`;
  textBody += `This is an automated reminder. The following ${subject} caption `;
  textBody += `episode${count > 1 ? "s have" : " has"} passed their committed submission date `;
  textBody += `but ${count > 1 ? "have" : "has"} not yet been submitted:\n\n`;

  rows.forEach(r => {
    textBody += `  • Subject: ${subject} | Grade: ${r.grade} | EP: ${r.ep} | Language: ${r.language} | Committed: ${r.committed}\n`;
  });

  textBody += `\nTotal missed: ${count} EP${count > 1 ? "s" : ""}\n\n`;
  textBody += `Please submit these captions as soon as possible or update the sheet with the submission date.\n\n`;
  textBody += `Best regards,\n${CONFIG.senderName}`;

  let tableRows = rows.map(r => `
    <tr>
      <td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;">${subject}</td>
      <td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;text-align:center;">${r.grade}</td>
      <td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;text-align:center;">${r.ep}</td>
      <td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;">${r.language}</td>
      <td style="padding:8px 12px;border-bottom:1px solid #e2e8f0;color:#c0392b;font-weight:600;">${r.committed}</td>
    </tr>`).join("");

  const htmlBody = `
  <div style="font-family:Arial,sans-serif;max-width:700px;margin:0 auto;color:#2d3748;">

    <div style="background:#c0392b;padding:20px 28px;border-radius:8px 8px 0 0;">
      <h2 style="margin:0;color:#fff;font-size:18px;">⚠️ Captions Submission Alert</h2>
      <p style="margin:4px 0 0;color:#fbd5d5;font-size:13px;">
        Automated daily check — ${Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd MMM yyyy, hh:mm a")}
      </p>
    </div>

    <div style="background:#fff;padding:24px 28px;border:1px solid #e2e8f0;border-top:none;">
      <p>Dear Team,</p>
      <p>
        The following <strong>${subject}</strong> caption episode${count > 1 ? "s have" : " has"}
        passed ${count > 1 ? "their" : "its"} committed submission date but
        ${count > 1 ? "have" : "has"} <strong style="color:#c0392b;">not yet been submitted</strong>:
      </p>

      <table style="width:100%;border-collapse:collapse;margin:16px 0;font-size:14px;">
        <thead>
          <tr style="background:#f7fafc;">
            <th style="padding:10px 12px;text-align:left;border-bottom:2px solid #cbd5e0;color:#4a5568;">Subject</th>
            <th style="padding:10px 12px;text-align:center;border-bottom:2px solid #cbd5e0;color:#4a5568;">Grade</th>
            <th style="padding:10px 12px;text-align:center;border-bottom:2px solid #cbd5e0;color:#4a5568;">EP</th>
            <th style="padding:10px 12px;text-align:left;border-bottom:2px solid #cbd5e0;color:#4a5568;">Language</th>
            <th style="padding:10px 12px;text-align:left;border-bottom:2px solid #cbd5e0;color:#4a5568;">Committed Date</th>
          </tr>
        </thead>
        <tbody>
          ${tableRows}
        </tbody>
      </table>

      <div style="background:#fff5f5;border-left:4px solid #c0392b;padding:12px 16px;border-radius:0 6px 6px 0;margin-top:8px;">
        <strong>Total missed:</strong> ${count} EP${count > 1 ? "s" : ""}
      </div>

      <p style="margin-top:20px;">
        Please submit these captions as soon as possible or update the sheet with the correct submission date.
      </p>

      <p style="color:#718096;font-size:13px;margin-top:24px;border-top:1px solid #e2e8f0;padding-top:16px;">
        This is an automated message sent by Shams Haqyar.<br>
        Do not reply directly to this email.
      </p>
    </div>
  </div>`;

  GmailApp.sendEmail(CONFIG.companyEmail, emailSubject, textBody, {
    cc      : ccEmail,
    name    : CONFIG.senderName,
    htmlBody: htmlBody,
  });

  Logger.log(`Email sent for subject "${subject}" — ${count} missed EP(s). CC: ${ccEmail} + fixed CCs`);
}


// === TRIGGER SETUP ===
// run installDailyTrigger() once to set up the schedule

function installDailyTrigger() {
  // Remove any existing triggers for this function to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(trigger => {
    if (trigger.getHandlerFunction() === "sendMissedSubmissionAlerts") {
      ScriptApp.deleteTrigger(trigger);
    }
  });

  // Create a new daily trigger at 12:00 noon
  ScriptApp.newTrigger("sendMissedSubmissionAlerts")
    .timeBased()
    .everyDays(1)
    .atHour(12)           // 12:00 PM in the script's timezone
    .create();

  Logger.log("Daily trigger set — runs at 12:00 PM every day.");
}


// === PREVIEW / TEST ===

function previewAlerts() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.sheetName);
  if (!sheet) { Logger.log(`Sheet "${CONFIG.sheetName}" not found.`); return; }

  const today   = new Date(); today.setHours(0, 0, 0, 0);
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - CONFIG.firstDataRow + 1;
  if (numRows < 1) { Logger.log("No data rows."); return; }

  const numCols = Math.max(...Object.values(CONFIG.columns));
  const data    = sheet.getRange(CONFIG.firstDataRow, 1, numRows, numCols).getValues();

  const missed = {};
  data.forEach((row, i) => {
    const subject   = String(row[CONFIG.columns.subject   - 1] || "").trim();
    const grade     = row[CONFIG.columns.grade    - 1];
    const ep        = row[CONFIG.columns.ep       - 1];
    const language  = String(row[CONFIG.columns.language  - 1] || "").trim();
    const committed = row[CONFIG.columns.committed - 1];
    const submitted = row[CONFIG.columns.submitted - 1];

    if (!committed || committed === "") return;
    if (submitted && submitted !== "") return;

    const committedDate = new Date(committed); committedDate.setHours(0,0,0,0);
    if (committedDate > today) return;

    if (!missed[subject]) missed[subject] = [];
    missed[subject].push({ row: CONFIG.firstDataRow + i, grade, ep, language,
      committed: committedDate.toDateString() });
  });

  if (Object.keys(missed).length === 0) {
    Logger.log("No missed submissions found.");
    return;
  }

  Object.entries(missed).forEach(([subj, rows]) => {
    const cc = CONFIG.subjectLeads[subj] || CONFIG.defaultCcEmail;
    Logger.log(`\nWould email → TO: ${CONFIG.companyEmail}  CC: ${cc}`);
    Logger.log(`   Subject: ${rows.length} Unsubmitted EP(s) — ${subj}`);
    rows.forEach(r =>
      Logger.log(`   Row ${r.row}: Grade ${r.grade} | EP ${r.ep} | ${r.language} | Committed: ${r.committed}`)
    );
  });
}
