/***** CONFIG *****/
const SHEET_ID = "1FAq7lw5Y36ScM_sbXwjb6LP5Dbk-c_5QFbfHvERlTgU"; // your spreadsheet
const LINKS_TAB_NAME = "Monthly_Site_Photo_Links";                // expects: Month | Location | URL | Emails
const COUNTS_GRID_TAB = "CountsGrid";                             // output grid tab
const LOG_TAB_NAME = "SentLog";                                   // append-only email log
const TIMEZONE = "America/Chicago";

/***** MENU *****/
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Monthly Site Photos")
    .addItem("Build counts grid now", "buildCountsGrid_")
    .addSeparator()
    .addItem("Send THIS MONTH now", "sendCurrentMonthBatch")
    .addSeparator()
    .addItem("Schedule monthly emails (1st 9am)", "installMonthlyEmailTrigger")
    .addItem("Stop scheduled monthly emails", "removeMonthlyEmailTrigger")
    .addSeparator()
    .addItem("List scheduled triggers (log)", "listTriggers")
    .addToUi();
}

/***** ENTRY POINTS (EMAIL & SHARING) *****/
function sendCurrentMonthBatch() {
  const now = new Date();
  const targetMonth = toYYYYMM_(now); // robust for Date objects
  const processed = shareAndEmail_forMonth(targetMonth);
  noteLastRun_(COUNTS_GRID_TAB, `Last email batch: ${targetMonth} @ ${now.toLocaleString()}`);
  SpreadsheetApp.getActive().toast(`Monthly Site Photos: processed ${processed} row(s) for ${targetMonth}`, "Done", 7);
}

function installMonthlyEmailTrigger() {
  removeMonthlyEmailTrigger(); // avoid duplicates
  ScriptApp.newTrigger("sendCurrentMonthBatch")
    .timeBased()
    .onMonthDay(1)
    .atHour(9)
    .inTimezone(TIMEZONE)
    .create();
  Logger.log("📅 Installed monthly trigger: 1st @ 9:00 AM (" + TIMEZONE + ")");
}

function removeMonthlyEmailTrigger() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction && t.getHandlerFunction() === "sendCurrentMonthBatch") {
      ScriptApp.deleteTrigger(t);
    }
  });
  Logger.log("🛑 Removed monthly trigger(s) for sendCurrentMonthBatch (if any).");
}

function listTriggers() {
  ScriptApp.getProjectTriggers().forEach(t => {
    const fn = t.getHandlerFunction && t.getHandlerFunction();
    const src = t.getTriggerSource && t.getTriggerSource();
    const et  = t.getEventType && t.getEventType();
    Logger.log(`${fn} – ${src} – ${et}`);
  });
}

/***** CORE: Share + Email for a given yyyy-MM (with logging) *****/
function shareAndEmail_forMonth(targetMonth) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(LINKS_TAB_NAME);
  if (!sh) throw new Error(`Missing tab: ${LINKS_TAB_NAME}`);

  const data = sh.getDataRange().getValues();
  if (data.length < 2) throw new Error("No data rows.");

  const headers = data[0].map(h => String(h || "").trim().toLowerCase());
  const cMonth  = headers.indexOf("month");
  const cLoc    = headers.indexOf("location");
  const cUrl    = headers.indexOf("url");
  const cEmails = headers.indexOf("emails");
  if ([cMonth, cLoc, cUrl, cEmails].some(i => i < 0)) {
    throw new Error('Expected headers: Month, Location, URL, Emails');
  }

  const logSheet = getOrCreateSheet_(ss, LOG_TAB_NAME, [
    "Timestamp (Local)", "Month", "Location", "Recipients", "Subject", "URL", "FolderId", "ShareStatus", "SendStatus", "Error"
  ]);

  let processed = 0;
  let totalRows = data.length - 1;
  let monthMatches = 0, missingData = 0;

  for (let r = 1; r < data.length; r++) {
    const monthRaw = data[r][cMonth];
    const month    = toYYYYMM_(monthRaw); // normalize the row value
    const location = String(data[r][cLoc] || "").trim();
    const url      = String(data[r][cUrl] || "").trim();
    const emails   = normalizeEmails_(String(data[r][cEmails] || ""));

    if (month !== targetMonth) continue;
    monthMatches++;

    if (!month || !location || !url || !emails.length) { 
      missingData++;
      continue; 
    }

    const folderId = extractFolderIdFromUrl_(url);
    if (!folderId) {
      appendLogRow_(logSheet, month, location, emails, "", url, "", "SKIP: bad URL", "NOT SENT", "");
      continue;
    }

    // Subject with full month name, e.g., "September 2025"
    const subjectBase = `Monthly 5 Site Photos – MSP ${location}`;
    const monthName = formatMonthName_(month); // "MMMM yyyy"
    const subject = `${subjectBase} ${monthName}`;

    const bodyText = buildEmailBodyText_(url);
    const bodyHtml = buildEmailBodyHtml_(url);

    let shareStatus = "OK";
    let sendStatus  = "OK";
    let errMsg = "";

    // 1) Grant Editor access
    try {
      grantEditors_(folderId, emails);
    } catch (e) {
      shareStatus = "ERROR";
      errMsg = "Share: " + e.message;
      // still attempt to send
    }

    // 2) Send the email (MailApp to keep scopes simple)
    try {
      MailApp.sendEmail(
        emails.join(","),
        subject,
        bodyText, // plain text fallback
        {
          htmlBody: bodyHtml,
          name: "FRE Insurance & Admin",
          replyTo: "admin@freatx.com",
          cc: "admin@freatx.com",
          bcc: "admin@freatx.com"
        }
      );
    } catch (e) {
      sendStatus = "ERROR";
      errMsg = errMsg ? (errMsg + " | Send: " + e.message) : ("Send: " + e.message);
    }

    appendLogRow_(logSheet, month, location, emails, subject, url, folderId, shareStatus, sendStatus, errMsg);

    processed++;
    Utilities.sleep(150);
  }

  Logger.log(`Scanned ${totalRows} rows. Matching month (${targetMonth}): ${monthMatches}. Skipped (missing URL/Emails/Location): ${missingData}. Processed: ${processed}.`);
  Logger.log(`✅ Completed ${processed} row(s) for ${targetMonth}.`);
  return processed;
}

/***** SUMMARY GRID (CountsGrid) *****/
function buildCountsGrid_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const links = ss.getSheetByName(LINKS_TAB_NAME);
  if (!links) throw new Error(`Missing tab: ${LINKS_TAB_NAME}`);

  const data = links.getDataRange().getValues();
  if (!data || data.length < 2) throw new Error(`No data rows in ${LINKS_TAB_NAME}`);

  const headers = data[0].map(h => String(h || "").trim().toLowerCase());
  const monthCol = headers.indexOf("month");
  const locCol   = headers.indexOf("location");
  const urlCol   = headers.indexOf("url");
  if (monthCol < 0 || locCol < 0 || urlCol < 0) {
    throw new Error(`Headers must include Month, Location, URL (any case) in ${LINKS_TAB_NAME}`);
  }

  const monthSet = new Set();
  const locSet   = new Set();
  const rows = [];

  for (let r = 1; r < data.length; r++) {
    const m = toYYYYMM_(data[r][monthCol]);
    const l = String(data[r][locCol]   ?? "").trim();
    const u = String(data[r][urlCol]   ?? "").trim();
    if (!m || !l || !u) continue;
    monthSet.add(m);
    locSet.add(l);
    rows.push({ m, l, u });
  }

  const months = Array.from(monthSet);
  months.sort((a,b) => a.localeCompare(b)); // yyyy-MM sorts correctly

  const locs = Array.from(locSet).sort((a,b) => {
    const na = Number(a), nb = Number(b);
    if (!Number.isNaN(na) && !Number.isNaN(nb)) return na - nb;
    return String(a).localeCompare(String(b), undefined, { numeric: true });
  });

  const counts = {};
  rows.forEach(({ m, l, u }) => {
    const id = extractFolderIdFromUrl_(u);
    const n = id ? countFilesInFolder_(id) : "";
    counts[`${m}||${l}`] = (typeof n === "number") ? n : "";
    Utilities.sleep(15);
  });

  const out = [];
  out.push(["Month", ...locs]);
  months.forEach(m => {
    const row = [m];
    locs.forEach(l => row.push(counts[`${m}||${l}`] ?? ""));
    out.push(row);
  });

  let grid = ss.getSheetByName(COUNTS_GRID_TAB);
  if (!grid) grid = ss.insertSheet(COUNTS_GRID_TAB);
  grid.clear();
  grid.getRange(1, 1, out.length, out[0].length).setValues(out);
  grid.autoResizeColumns(1, out[0].length);

  const numRows = Math.max(2, out.length);
  const numCols = Math.max(2, out[0].length);
  const dataRange = grid.getRange(2, 2, numRows - 1, numCols - 1);
  const rules = [
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(5).setBackground("#ffd6d6").setRanges([dataRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThanOrEqualTo(5).setBackground("#d9f2d9").setRanges([dataRange]).build(),
  ];
  grid.setConditionalFormatRules(rules);

  SpreadsheetApp.flush();
  Logger.log("✅ CountsGrid built/updated.");
}

/***** EMAIL BODY BUILDERS (single source of truth) *****/
function buildEmailBodyText_(URL) {
  return [
    "Hi,",
    "",
    "To help us stay on top of maintenance needs, please upload five photos this month using your secure link below:",
    "",
    URL,
    "",
    "Five Required Monthly Photos:",
    "",
    "Both sides of the sign during daylight (2 photos)",
    "Both sides of the sign after dark (2 photos)",
    "The underside of each canopy at night (1 photo per canopy)",
    "Keeping this documentation up to date ensures we can address maintenance needs promptly and keep your site in excellent condition.",
    "",
    "If you have any questions, reply directly to this email.",
    "",
    "Thank you for your continued cooperation.",
    "",
    "Best regards,",
    "FRE Admin Team",
    "",
    "--",
    "FRE ATX - Insurance",
    "FRE Enterprises LLC",
    "P.O. Box 90964",
    "Austin, TX 78709",
    "",
    "admin@freatx.com",
    "https://www.freatx.com/"
  ].join("\n");
}

function buildEmailBodyHtml_(URL) {
  return ''
    + '<div style="font-family:Arial,Helvetica,sans-serif;line-height:1.5">'
    +   '<p>Hi,</p>'
    +   '<p>To help us stay on top of maintenance needs, please upload five photos this month using your secure link below:</p>'
    +   '<p><a href="' + URL + '" target="_blank">' + URL + '</a></p>'
    +   '<p><strong>Five Required Monthly Photos:</strong></p>'
    +   '<ul>'
    +     '<li>Both sides of the sign during daylight (2 photos)</li>'
    +     '<li>Both sides of the sign after dark (2 photos)</li>'
    +     '<li>The underside of each canopy at night (1 photo per canopy)</li>'
    +   '</ul>'
    +   '<p>Keeping this documentation up to date ensures we can address maintenance needs promptly and keep your site in excellent condition.</p>'
    +   '<p>If you have any questions, reply directly to this email.</p>'
    +   '<p>Thank you for your continued cooperation.</p>'
    +   '<p>Best regards,<br/>FRE Admin Team</p>'
    +   '<hr/>'
    +   '<p>'
    +     'FRE ATX - Insurance<br/>'
    +     'FRE Enterprises LLC<br/>'
    +     'P.O. Box 90964<br/>'
    +     'Austin, TX 78709'
    +   '</p>'
    +   '<p>'
    +     '<a href="mailto:admin@freatx.com">admin@freatx.com</a><br/>'
    +     '<a href="https://www.freatx.com/" target="_blank">https://www.freatx.com/</a>'
    +   '</p>'
    + '</div>';
}

/***** HELPERS *****/
function normalizeEmails_(cell) {
  return String(cell || "")
    .split(/[;,]/)
    .map(s => s.trim())
    .filter(Boolean)
    .map(e => e.toLowerCase())
    .filter(e => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(e))
    .filter((e, i, arr) => arr.indexOf(e) === i);
}

function extractFolderIdFromUrl_(url) {
  if (!url) return "";
  const i = url.indexOf("/folders/");
  if (i === -1) return "";
  return url.substring(i + 9).split(/[?#]/)[0].trim();
}

function countFilesInFolder_(folderId) {
  try {
    const folder = DriveApp.getFolderById(folderId);
    let n = 0, it = folder.getFiles();
    while (it.hasNext()) { it.next(); n++; }
    return n;
  } catch (e) {
    Logger.log(`countFilesInFolder_(${folderId}) error: ${e}`);
    return "";
  }
}

function grantEditors_(folderId, emails) {
  const folder = DriveApp.getFolderById(folderId);
  folder.addEditors(emails); // adds without Drive's default invite email
}

function noteLastRun_(sheetName, noteText) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    const sh = ss.getSheetByName(sheetName) || ss.getSheetByName(COUNTS_GRID_TAB);
    if (!sh) return;
    sh.getRange(1,1).setNote(noteText);
  } catch(e) { /* ignore */ }
}

function getOrCreateSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) {
      sh.getRange(1,1,1,headers.length).setValues([headers]);
      sh.setFrozenRows(1);
    }
  } else if (headers && sh.getLastRow() === 0) {
    sh.getRange(1,1,1,headers.length).setValues([headers]);
    sh.setFrozenRows(1);
  }
  return sh;
}

function appendLogRow_(logSheet, month, location, emailsArr, subject, url, folderId, shareStatus, sendStatus, errMsg) {
  const ts = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  const row = [
    ts,
    month,
    location,
    emailsArr.join(", "),
    subject,
    url,
    folderId,
    shareStatus,
    sendStatus,
    errMsg || ""
  ];
  logSheet.appendRow(row);
}

/***** Month helpers *****/
function toYYYYMM_(val) {
  if (val == null || val === "") return "";
  if (Object.prototype.toString.call(val) === "[object Date]" && !isNaN(val)) {
    const y = val.getFullYear();
    const m = (val.getMonth() + 1).toString().padStart(2, "0");
    return `${y}-${m}`;
  }
  const s = String(val).trim();
  let m = s.match(/^(\d{4})[-\/](\d{1,2})/);
  if (m) return `${m[1]}-${m[2].padStart(2, "0")}`;
  const d = new Date(s);
  if (!isNaN(d)) {
    const y = d.getFullYear();
    const mo = (d.getMonth() + 1).toString().padStart(2, "0");
    return `${y}-${mo}`;
  }
  return "";
}

function formatMonthName_(yyyyMM) {
  const [year, month] = String(yyyyMM).split("-");
  const d = new Date(Number(year), Number(month) - 1, 1);
  return Utilities.formatDate(d, TIMEZONE, "MMMM yyyy"); // e.g., "September 2025"
}
