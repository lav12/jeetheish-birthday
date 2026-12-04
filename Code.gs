const CFG = {
  deadline: '2026-12-15',
  tz: 'Asia/Kuala_Lumpur',
  website: 'https://jeetheish-birthday.vercel.app/',
  event: {
    name: 'Jeetheish Deva',
    title: '1st Birthday Celebration',
    date: 'Saturday, 19 December 2026',
    time: '6:30 PM – 11:00 PM',
    venue: 'Maraz Banquet Hall, Brickfields',
    deadline: '15 December 2026',
    family: 'Lavanyadeva Sivananda & Dr. Theebarani Gunasagar & Family',
    mapLocation: 'Maraz Banquet Hall, Brickfields, Kuala Lumpur, Malaysia'
  }
};
const TOKEN_REGEX = /^(?:[a-f0-9]{32}|(?:[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}){2})$/i;

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SS_ID', ss.getId());
  ss.setSpreadsheetTimeZone(CFG.tz);
  const s = ss.getSheetByName('Guests') || ss.insertSheet('Guests');
  if (!s.getLastRow()) s.appendRow(['Guest name','Mobile (60...)','Token','RSVP link','Status','Adults','Children','Total','Updated','WhatsApp']);
  s.setFrozenRows(1);
  s.getRange('A1:J1').setBackground('#14294F').setFontColor('#ffffff').setFontWeight('bold');
  s.getRange('B2:C').setNumberFormat('@');
  s.getRange('F2:H').setNumberFormat('0');
  s.getRange('I2:I').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  s.setColumnWidths(1, 10, 145);
  const d = ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard');
  d.getRange('A1:B8').setValues([
    ['RSVP summary','Count'],
    ['Invitations','=COUNTA(Guests!A2:A)'],
    ['Attending','=COUNTIF(Guests!E2:E,"Attending")'],
    ['Declined','=COUNTIF(Guests!E2:E,"Declined")'],
    ['Pending','=B2-B3-B4'],
    ['Adults','=SUMIF(Guests!E2:E,"Attending",Guests!F2:F)'],
    ['Children','=SUMIF(Guests!E2:E,"Attending",Guests!G2:G)'],
    ['Total pax','=B6+B7']
  ]);
  d.getRange('A1:B1').setBackground('#14294F').setFontColor('#ffffff').setFontWeight('bold');
  d.getRange('A8:B8').setBackground('#D4AF37').setFontWeight('bold');
  d.autoResizeColumns(1,2);
}
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Birthday RSVP').addItem('Setup sheets','setup').addItem('Generate invitation links','generateLinks').addItem('Test connection','testConnection').addToUi();
}
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SS_ID');
  if (!id) throw Error('Spreadsheet ID missing. Run setup first.');
  const s = SpreadsheetApp.openById(id).getSheetByName('Guests');
  if (!s) throw Error('Guests sheet not found.');
  return s;
}
// Runs automatically on manual edits and multi-row pastes in columns A/B.
function onEdit(e) {
  if (!e || !e.range) return;
  const s = e.range.getSheet();
  if (s.getName() !== 'Guests' || e.range.getColumn() > 2 || e.range.getLastRow() < 2) return;
  updateLinks_(s, Math.max(2, e.range.getRow()), e.range.getLastRow());
}

// Menu action: refresh all existing invitations without changing tokens or RSVP responses.
function generateLinks() {
  const s = sheet_();
  updateLinks_(s, 2, s.getLastRow());
}

function updateLinks_(s, first, last) {
  if (last < first) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = s.getRange(2, 1, Math.max(1, s.getLastRow()-1), 10).getValues();
    const used = new Set();
    rows.forEach((r, i) => {
      const token = String(r[2] || '').trim();
      if (!token) return;
      if (!TOKEN_REGEX.test(token)) throw Error('Invalid existing token at row ' + (i+2));
      if (used.has(token.toLowerCase())) throw Error('Duplicate token at row ' + (i+2));
      used.add(token.toLowerCase());
    });
    for (let row = first; row <= Math.min(last, rows.length+1); row++) {
      const r = rows[row-2];
      const name = String(r[0] || '').trim();
      let phone = String(r[1] || '').replace(/\D/g, '').replace(/^0/, '60');
      if (!name || !/^60\d{8,10}$/.test(phone)) continue;
      let token = String(r[2] || '').trim();
      if (!token) {
        do { token = Utilities.getUuid().replace(/-/g, ''); } while (used.has(token.toLowerCase()));
        used.add(token.toLowerCase());
      }
      const link = CFG.website + '?token=' + encodeURIComponent(token);
      const message = `Dear ${name},\n\n` +
        `We are delighted to invite you to ${CFG.event.name}'s ${CFG.event.title}!\n\n` +
        `Please view your personalised invitation and RSVP using the link below:\n` +
        `${link}\n` +
        `Kindly RSVP by ${CFG.event.deadline}.\n\n` +
        `With love,\n${CFG.event.family}`;
      const whatsapp = 'https://wa.me/' + phone + '?text=' + encodeURIComponent(message);
      s.getRange(row, 2, 1, 2).setNumberFormat('@').setValues([[phone, token]]);
      s.getRange(row, 4).setValue(link);
      if (!r[4]) s.getRange(row, 5).setValue('Pending');
      if (r[5] === '') s.getRange(row, 6).setValue(0);
      if (r[6] === '') s.getRange(row, 7).setValue(0);
      if (r[7] === '') s.getRange(row, 8).setValue((Number(r[5]) || 0) + (Number(r[6]) || 0));
      s.getRange(row, 10).setValue(whatsapp);
    }
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}
function lookup_(token) {
  if (typeof token !== 'string' || !TOKEN_REGEX.test(token)) throw Error('Invalid invitation link.');
  const s = sheet_(), rows = s.getDataRange().getValues();
  const matches = [];
  for (let i=1;i<rows.length;i++) if (rows[i][0] && String(rows[i][2]).trim() === token) matches.push(i);
  if (!matches.length) throw Error('Invitation not found.');
  if (matches.length !== 1) throw Error('Duplicate guest token.');
  const i = matches[0];
  return {s, row:i+1, data:rows[i]};
}
function closed_() {
  return Utilities.formatDate(new Date(),CFG.tz,'yyyy-MM-dd') > CFG.deadline;
}
function getGuest_(token) {
  const r = lookup_(token).data;
  return {name:String(r[0]),status:String(r[4] || 'Pending'),adults:Number(r[5]) || 0,children:Number(r[6]) || 0,closed:closed_(),event:CFG.event};
}
function submitRsvp_(token,status,adults,children) {
  if (closed_()) throw Error('RSVP has closed.');
  if (!['Attending','Declined'].includes(status)) throw Error('Please select your attendance.');
  if (status === 'Declined') { adults=0; children=0; }
  if (![adults,children].every(n=>Number.isSafeInteger(n)&&n>=0) || !Number.isSafeInteger(adults+children)) throw Error('Please enter valid guest counts.');
  if (status === 'Attending' && adults+children===0) throw Error('Please enter at least one guest.');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (closed_()) throw Error('RSVP has closed.');
    const r=lookup_(token);
    r.s.getRange(r.row,5,1,5).setValues([[status,adults,children,adults+children,new Date()]]);
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }
}
function doGet() {
  return jsonResponse_({success:true,message:'API is running.',version:'3.1'});
}
function doPost(e) {
  try {
    const request=JSON.parse(e.postData.contents);
    const secret=PropertiesService.getScriptProperties().getProperty('RSVP_API_SECRET');
    if (!secret || !request || request.secret!==secret) return jsonResponse_({success:false,message:'Unauthorized request.'});
    if (request.action==='getGuest') return jsonResponse_({success:true,guest:getGuest_(request.token)});
    if (request.action==='submitRsvp') {
      submitRsvp_(request.token,request.status,request.adults,request.children);
      return jsonResponse_({success:true,message:'RSVP successfully saved.'});
    }
    return jsonResponse_({success:false,message:'Invalid action.'});
  } catch(error) {
    const allowed=['Invalid invitation link.','Invitation not found.','RSVP has closed.','Please select your attendance.','Please enter valid guest counts.','Please enter at least one guest.'];
    console.error('RSVP processing failed');
    return jsonResponse_({success:false,message:allowed.includes(error.message)?error.message:'Unable to process RSVP. Please contact the host.'});
  }
}
function jsonResponse_(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function testConnection() {
  const s=sheet_();
  Logger.log(JSON.stringify({spreadsheetConnected:true,sheetName:s.getName(),totalRows:s.getLastRow(),apiSecretConfigured:Boolean(PropertiesService.getScriptProperties().getProperty('RSVP_API_SECRET'))}));
}
