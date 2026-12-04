const CFG = {
  deadline: "2026-12-15",
  tz: "Asia/Kuala_Lumpur",
  website: "https://jeetheish-birthday.vercel.app/",
  event: {
    name: "Jeetheish Deva",
    title: "1st Birthday Celebration",
    date: "Saturday, 19 December 2026",
    time: "6:30 PM – 11:00 PM",
    venue: "Maraz Banquet Hall, Brickfields",
    deadline: "15 December 2026",
  },
};
const TOKEN_REGEX =
  /^(?:[a-f0-9]{32}|(?:[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}){2})$/i;

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty("SS_ID", ss.getId());
  ss.setSpreadsheetTimeZone(CFG.tz);
  const s = ss.getSheetByName("Guests") || ss.insertSheet("Guests");
  if (!s.getLastRow())
    s.appendRow([
      "Guest name",
      "Mobile (60...)",
      "Token",
      "RSVP link",
      "Status",
      "Adults",
      "Children",
      "Total",
      "Updated",
      "WhatsApp",
    ]);
  s.setFrozenRows(1);
  s.getRange("A1:J1")
    .setBackground("#14294F")
    .setFontColor("#ffffff")
    .setFontWeight("bold");
  s.getRange("B2:C").setNumberFormat("@");
  s.getRange("F2:H").setNumberFormat("0");
  s.getRange("I2:I").setNumberFormat("dd/MM/yyyy HH:mm:ss");
  s.setColumnWidths(1, 10, 145);
  const d = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard");
  d.getRange("A1:B8").setValues([
    ["RSVP summary", "Count"],
    ["Invitations", "=COUNTA(Guests!A2:A)"],
    ["Attending", '=COUNTIF(Guests!E2:E,"Attending")'],
    ["Declined", '=COUNTIF(Guests!E2:E,"Declined")'],
    ["Pending", "=B2-B3-B4"],
    ["Adults", '=SUMIF(Guests!E2:E,"Attending",Guests!F2:F)'],
    ["Children", '=SUMIF(Guests!E2:E,"Attending",Guests!G2:G)'],
    ["Total pax", "=B6+B7"],
  ]);
  d.getRange("A1:B1")
    .setBackground("#14294F")
    .setFontColor("#ffffff")
    .setFontWeight("bold");
  d.getRange("A8:B8").setBackground("#D4AF37").setFontWeight("bold");
  d.autoResizeColumns(1, 2);
}
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Birthday RSVP")
    .addItem("Setup sheets", "setup")
    .addItem("Generate invitation links", "generateLinks")
    .addItem("Test connection", "testConnection")
    .addToUi();
}
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty("SS_ID");
  if (!id) throw Error("Spreadsheet ID missing. Run setup first.");
  const s = SpreadsheetApp.openById(id).getSheetByName("Guests");
  if (!s) throw Error("Guests sheet not found.");
  return s;
}
function generateLinks() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const s = sheet_(),
      rows = s.getDataRange().getValues(),
      used = new Set();
    // Check existing tokens before modifying any rows.
    for (let i = 1; i < rows.length; i++) {
      if (!rows[i][0] || !rows[i][2]) continue;
      const token = String(rows[i][2]).trim();
      if (!TOKEN_REGEX.test(token))
        throw Error("Invalid existing token at row " + (i + 1));
      if (used.has(token)) throw Error("Duplicate token at row " + (i + 1));
      used.add(token);
    }
    for (let i = 1; i < rows.length; i++) {
      const [name, mobile, existing] = rows[i];
      if (!name) continue;
      let token = String(existing || "").trim();
      if (!token) {
        do {
          token = Utilities.getUuid().replace(/-/g, "");
        } while (used.has(token));
        used.add(token);
      }
      const link = CFG.website + "?token=" + encodeURIComponent(token);
      s.getRange(i + 1, 3, 1, 2).setValues([[token, link]]);
      if (!rows[i][4]) s.getRange(i + 1, 5).setValue("Pending");
      const phone = String(mobile).replace(/\D/g, "").replace(/^0/, "60");
      const msg = `Dear ${name},\n\nWe are delighted to invite you to Jeetheish Deva's 1st Birthday Celebration!\n\n${CFG.event.date}\n${CFG.event.time}\n${CFG.event.venue}\n\nKindly RSVP by ${CFG.event.deadline}:\n${link}\n\nWith love,\nJeetheish & Family`;
      s.getRange(i + 1, 10).setValue(
        phone
          ? "https://wa.me/" + phone + "?text=" + encodeURIComponent(msg)
          : "",
      );
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
function lookup_(token) {
  if (typeof token !== "string" || !TOKEN_REGEX.test(token))
    throw Error("Invalid invitation link.");
  const s = sheet_(),
    rows = s.getDataRange().getValues();
  const matches = [];
  for (let i = 1; i < rows.length; i++)
    if (rows[i][0] && String(rows[i][2]).trim() === token) matches.push(i);
  if (!matches.length) throw Error("Invitation not found.");
  if (matches.length !== 1) throw Error("Duplicate guest token.");
  const i = matches[0];
  return { s, row: i + 1, data: rows[i] };
}
function closed_() {
  return Utilities.formatDate(new Date(), CFG.tz, "yyyy-MM-dd") > CFG.deadline;
}
function getGuest_(token) {
  const r = lookup_(token).data;
  return {
    name: String(r[0]),
    status: String(r[4] || "Pending"),
    adults: Number(r[5]) || 0,
    children: Number(r[6]) || 0,
    closed: closed_(),
    event: CFG.event,
  };
}
function submitRsvp_(token, status, adults, children) {
  if (closed_()) throw Error("RSVP has closed.");
  if (!["Attending", "Declined"].includes(status))
    throw Error("Please select your attendance.");
  if (status === "Declined") {
    adults = 0;
    children = 0;
  }
  if (
    ![adults, children].every((n) => Number.isSafeInteger(n) && n >= 0) ||
    !Number.isSafeInteger(adults + children)
  )
    throw Error("Please enter valid guest counts.");
  if (status === "Attending" && adults + children === 0)
    throw Error("Please enter at least one guest.");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (closed_()) throw Error("RSVP has closed.");
    const r = lookup_(token);
    r.s
      .getRange(r.row, 5, 1, 5)
      .setValues([[status, adults, children, adults + children, new Date()]]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
function doGet() {
  return jsonResponse_({
    success: true,
    message: "API is running.",
    version: "3.0",
  });
}
function doPost(e) {
  try {
    const request = JSON.parse(e.postData.contents);
    const secret =
      PropertiesService.getScriptProperties().getProperty("RSVP_API_SECRET");
    if (!secret || !request || request.secret !== secret)
      return jsonResponse_({
        success: false,
        message: "Unauthorized request.",
      });
    if (request.action === "getGuest")
      return jsonResponse_({ success: true, guest: getGuest_(request.token) });
    if (request.action === "submitRsvp") {
      submitRsvp_(
        request.token,
        request.status,
        request.adults,
        request.children,
      );
      return jsonResponse_({
        success: true,
        message: "RSVP successfully saved.",
      });
    }
    return jsonResponse_({ success: false, message: "Invalid action." });
  } catch (error) {
    const allowed = [
      "Invalid invitation link.",
      "Invitation not found.",
      "RSVP has closed.",
      "Please select your attendance.",
      "Please enter valid guest counts.",
      "Please enter at least one guest.",
    ];
    console.error("RSVP processing failed");
    return jsonResponse_({
      success: false,
      message: allowed.includes(error.message)
        ? error.message
        : "Unable to process RSVP. Please contact the host.",
    });
  }
}
function jsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(
    ContentService.MimeType.JSON,
  );
}
function testConnection() {
  const s = sheet_();
  Logger.log(
    JSON.stringify({
      spreadsheetConnected: true,
      sheetName: s.getName(),
      totalRows: s.getLastRow(),
      apiSecretConfigured: Boolean(
        PropertiesService.getScriptProperties().getProperty("RSVP_API_SECRET"),
      ),
    }),
  );
}


function onEdit(e) {

  if (!e || !e.range) return;

  const sheet = e.range.getSheet();

  // Only monitor the Guests sheet
  if (sheet.getName() !== 'Guests') return;

  // Only monitor columns A and B
  if (e.range.getColumn() > 2) return;

  const startRow = Math.max(2, e.range.getRow());
  const endRow = e.range.getLastRow();

  if (endRow < 2) return;

  const lock = LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    for (let row = startRow; row <= endRow; row++) {

      const data = sheet
        .getRange(row, 1, 1, 10)
        .getValues()[0];

      const name = String(data[0]).trim();
      const mobile = String(data[1]).trim();

      // Wait until both fields are entered
      if (!name || !mobile) continue;

      let phone = mobile.replace(/\D/g, '');

      // Convert Malaysian local number to 60 format
      if (phone.startsWith('0')) {
        phone = '60' + phone.substring(1);
      }

      if (!/^60\d{8,10}$/.test(phone)) {
        continue;
      }

      // Preserve existing token
      const token = data[2] ||
        Utilities.getUuid().replace(/-/g, '');

      const link =
        'https://jeetheish-birthday.vercel.app/?token=' +
        encodeURIComponent(token);

      // Preserve existing RSVP information
      const status = data[4] || 'Pending';

      const adults = Number(data[5]) || 0;
      const children = Number(data[6]) || 0;

      const total = adults + children;

      const updated = data[8] || '';

      // Personalised WhatsApp invitation
      const message =
        `Dear ${name},\n\n` +
        `We are delighted to invite you to Jeetheish Deva's 1st Birthday Celebration!\n\n` +
        `Please view your personalised invitation and RSVP using the link below:\n` +
        `${link}\n` +
        `Kindly RSVP by 15 December 2026.\n\n` +
        `With love,\n` +
        `Lavanyadeva Sivananda & Dr. Theebarani Gunasagar`;

      const whatsapp =
        'https://wa.me/' + phone +
        '?text=' + encodeURIComponent(message);

      // Save formatted mobile number
      sheet.getRange(row, 2)
        .setNumberFormat('@')
        .setValue(phone);

      // Save token as text
      sheet.getRange(row, 3)
        .setNumberFormat('@');

      // Populate columns C to J
      sheet.getRange(row, 3, 1, 8)
        .setValues([[
          token,
          link,
          status,
          adults,
          children,
          total,
          updated,
          whatsapp
        ]]);

    }

    SpreadsheetApp.flush();

  } finally {

    lock.releaseLock();

  }
}

