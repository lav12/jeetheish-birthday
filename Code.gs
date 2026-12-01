const CFG = { deadline: "2026-12-15", tz: "Asia/Kuala_Lumpur" };
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty("SS_ID", ss.getId());
  ss.setSpreadsheetTimeZone(CFG.tz);
  let s = ss.getSheetByName("Guests") || ss.insertSheet("Guests");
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
    .setBackground("#31543a")
    .setFontColor("#ffffff")
    .setFontWeight("bold");
  s.getRange("B2:B").setNumberFormat("@");
  s.setColumnWidths(1, 10, 145);
  let d = ss.getSheetByName("Dashboard") || ss.insertSheet("Dashboard");
  d.getRange("A1:B7").setValues([
    ["RSVP summary", "Count"],
    ["Invitations", "=COUNTA(Guests!A2:A)"],
    ["Attending", '=COUNTIF(Guests!E2:E,"Attending")'],
    ["Declined", '=COUNTIF(Guests!E2:E,"Declined")'],
    ["Pending", "=B2-B3-B4"],
    ["Adults", '=SUMIF(Guests!E2:E,"Attending",Guests!F2:F)'],
    ["Children", '=SUMIF(Guests!E2:E,"Attending",Guests!G2:G)'],
  ]);
  d.getRange("A8:B8").setValues([["Total pax", "=B6+B7"]]);
  d.getRange("A1:B1")
    .setBackground("#31543a")
    .setFontColor("#ffffff")
    .setFontWeight("bold");
  d.autoResizeColumns(1, 2);
}
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("Birthday RSVP")
    .addItem("Setup sheets", "setup")
    .addItem("Generate invitation links", "generateLinks")
    .addToUi();
}
function sheet_() {
  return SpreadsheetApp.openById(
    PropertiesService.getScriptProperties().getProperty("SS_ID"),
  ).getSheetByName("Guests");
}
function generateLinks() {
  const s = sheet_(),
    url = ScriptApp.getService().getUrl();
  if (!url) throw Error("Deploy the web app first.");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = s.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      let [name, mobile, token] = rows[i];
      if (!name) continue;
      token = token || Utilities.getUuid() + Utilities.getUuid();
      let link = url + "?t=" + encodeURIComponent(token);
      s.getRange(i + 1, 3, 1, 2).setValues([[token, link]]);
      if (!rows[i][4]) s.getRange(i + 1, 5).setValue("Pending");
      let phone = String(mobile).replace(/\D/g, "").replace(/^0/, "60");
      let msg = `Dear ${name}, you are invited to Jeetheish's 1st birthday! 19 December 2026, 6:30 PM – 11:00 PM, Maraz Banquet Hall, Brickfields. Please RSVP by 15 December: ${link}`;
      s.getRange(i + 1, 10).setValue(
        phone
          ? "https://wa.me/" + phone + "?text=" + encodeURIComponent(msg)
          : "",
      );
    }
  } finally {
    lock.releaseLock();
  }
}
function lookup_(token) {
  if (typeof token !== "string" || !/^[a-f0-9-]{72}$/i.test(token))
    throw Error("Invalid invitation link.");
  const s = sheet_(),
    rows = s.getDataRange().getValues();
  const i = rows.findIndex((r, j) => j > 0 && r[0] && r[2] === token);
  if (i < 1) throw Error("Invitation not found.");
  return { s, row: i + 1, data: rows[i] };
}
function closed_() {
  return Utilities.formatDate(new Date(), CFG.tz, "yyyy-MM-dd") > CFG.deadline;
}
function doGet(e) {
  const t = HtmlService.createTemplateFromFile("Index");
  try {
    const r = lookup_(e.parameter.t).data;
    t.guest = {
      name: String(r[0]),
      token: String(r[2]),
      status: String(r[4]),
      adults: Number(r[5]) || 0,
      children: Number(r[6]) || 0,
      closed: closed_(),
    };
  } catch (err) {
    t.guest = null;
  }
  return t
    .evaluate()
    .setTitle("Jeetheish | Birthday RSVP")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}
function submitRsvp(token, status, adults, children) {
  if (closed_()) throw Error("RSVP has closed.");
  if (!["Attending", "Declined"].includes(status))
    throw Error("Choose attendance.");
  if (status === "Declined") {
    adults = 0;
    children = 0;
  }
  if (
    ![adults, children].every((n) => Number.isSafeInteger(n) && n >= 0) ||
    !Number.isSafeInteger(adults + children) ||
    (status === "Attending" && adults + children === 0)
  )
    throw Error("Enter valid guest counts.");
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const r = lookup_(token);
    r.s
      .getRange(r.row, 5, 1, 5)
      .setValues([[status, adults, children, adults + children, new Date()]]);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}



function doPost(e) {

    try {

        const request = JSON.parse(e.postData.contents);

        const secret = PropertiesService
            .getScriptProperties()
            .getProperty('RSVP_API_SECRET');

        if (!secret || request.secret !== secret) {
            return jsonResponse_({
                success: false,
                message: 'Unauthorized request.'
            });
        }

        if (request.action === 'getGuest') {

            const guest = lookup_(request.token).data;

            return jsonResponse_({
                success: true,
                guest: {
                    name: String(guest[0]),
                    status: String(guest[4]),
                    adults: Number(guest[5]) || 0,
                    children: Number(guest[6]) || 0,
                    closed: closed_()
                }
            });
        }

        if (request.action === 'submitRsvp') {

            submitRsvp(
                request.token,
                request.status,
                request.adults,
                request.children
            );

            return jsonResponse_({
                success: true,
                message: 'RSVP successfully saved.'
            });
        }

        return jsonResponse_({
            success: false,
            message: 'Invalid action.'
        });

    } catch (error) {

        return jsonResponse_({
            success: false,
            message: error.message
        });
    }
}

function jsonResponse_(data) {

    return ContentService
        .createTextOutput(JSON.stringify(data))
        .setMimeType(ContentService.MimeType.JSON);
}
