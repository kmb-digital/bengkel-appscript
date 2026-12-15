/**
 * Pendaftaran Bengkel "From Sheet to Web App" — KMB
 * Backend: Google Apps Script + Google Sheet
 * Developed by Digitalization in Teaching & Learning Unit
 *
 * Cara pasang: buka Google Sheet baharu → Extensions › Apps Script →
 * tampal fail ini → jalankan setup() sekali → Deploy sebagai Web app.
 */

// ===== TETAPAN =====
const CAPACITY = 15;                         // had tempat
const SHEET_NAME = 'PENDAFTARAN';
const REG_DEADLINE = '2026-12-28T23:59:00+08:00'; // tarikh tutup; '' = tiada had tarikh
const SEND_EMAIL = true;                     // hantar emel pengesahan kepada peserta
const WORKSHOP = {
  title: 'From Sheet to Web App: Google Apps Script + AI',
  date: 'Wednesday, 30 December 2026',
  time: '9.00 am – 1.00 pm',
  venue: 'COMP LAB 2'
};

const HEADERS = ['Timestamp', 'Nama Penuh', 'Emel', 'Jabatan / Unit', 'No. Telefon',
                 'Pengalaman Apps Script', 'Idea Tugasan', 'Batal', 'Status'];
// Lajur "Batal": taip YA untuk batalkan peserta. Status dikira semula secara automatik
// dan orang pertama dalam senarai menunggu akan naik.

// ===== SETUP (jalankan sekali) =====
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#14213D').setFontColor('#FBF6EC');
  sh.setFrozenRows(1);
  sh.getRange('E:E').setNumberFormat('@'); // simpan no. telefon sebagai teks
  sh.getRange(2, 8, sh.getMaxRows() - 1, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['', 'YA'], true).setAllowInvalid(false).build());
  refreshStatuses_();
}

// ===== ROUTER =====
function doGet() {
  return json_({ ok: true, ...stats_() });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    switch (req.action) {
      case 'stats':    return json_({ ok: true, ...stats_() });
      case 'register': return json_(register_(req));
      case 'status':   return json_(checkStatus_(req.email));
      default:         return json_({ ok: false, error: 'Unknown action.' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'Server error. Please try again.' });
  }
}

// Kemas kini status bila admin ubah lajur "Batal" dalam Sheet
function onEdit(e) {
  if (!e || e.range.getSheet().getName() !== SHEET_NAME) return;
  if (e.range.getColumn() === 8) refreshStatuses_();
}

// ===== LOGIK =====
function register_(req) {
  const d = {
    name: clean_(req.name, 120),
    email: clean_(req.email, 120).toLowerCase(),
    dept: clean_(req.dept, 80),
    phone: clean_(req.phone, 20),
    level: clean_(req.level, 40),
    idea: clean_(req.idea, 500)
  };
  if (!d.name || !d.email || !d.dept || !d.phone || !d.level)
    return { ok: false, error: 'Please fill in all required fields.' };
  if (!/^[^\s@]+@mara\.gov\.my$/.test(d.email))
    return { ok: false, error: 'Please use your MARA email (@mara.gov.my).' };
  if (!/^[0-9+\-\s]{9,15}$/.test(d.phone))
    return { ok: false, error: 'Please enter a valid phone number.' };
  if (REG_DEADLINE && new Date() > new Date(REG_DEADLINE))
    return { ok: false, error: 'Registration is now closed.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const rows = rows_(sh);
    const existing = rows.find(r => r.email === d.email && !r.cancelled);
    if (existing) {
      return { ok: true, duplicate: true, ...positionOf_(rows, existing.email), ...stats_(rows) };
    }
    sh.appendRow([new Date(), d.name, d.email, d.dept, "'" + d.phone, d.level, d.idea, '', '']);
    SpreadsheetApp.flush();
    refreshStatuses_();
    const fresh = rows_(sh);
    const pos = positionOf_(fresh, d.email);
    if (SEND_EMAIL) sendConfirmation_(d, pos);
    return { ok: true, duplicate: false, ...pos, ...stats_(fresh) };
  } finally {
    lock.releaseLock();
  }
}

function checkStatus_(email) {
  email = clean_(email, 120).toLowerCase();
  if (!email) return { ok: false, error: 'Please enter your email.' };
  const rows = rows_(sheet_());
  const r = rows.find(x => x.email === email && !x.cancelled);
  if (!r) return { ok: true, found: false, ...stats_(rows) };
  return { ok: true, found: true, ...positionOf_(rows, email), ...stats_(rows) };
}

function stats_(rows) {
  rows = rows || rows_(sheet_());
  const active = rows.filter(r => !r.cancelled).length;
  const confirmed = Math.min(active, CAPACITY);
  const closed = !!(REG_DEADLINE && new Date() > new Date(REG_DEADLINE));
  return { capacity: CAPACITY, confirmed: confirmed, waiting: Math.max(0, active - CAPACITY),
           seatsLeft: CAPACITY - confirmed, closed: closed };
}

function positionOf_(rows, email) {
  const active = rows.filter(r => !r.cancelled);
  const i = active.findIndex(r => r.email === email);
  if (i < 0) return { status: 'NONE' };
  return i < CAPACITY
    ? { status: 'CONFIRMED', seat: i + 1, name: active[i].name }
    : { status: 'WAITING', waitNo: i - CAPACITY + 1, name: active[i].name };
}

function refreshStatuses_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const vals = sh.getRange(2, 1, n, HEADERS.length).getValues();
  let k = 0;
  const out = vals.map(v => {
    if (!v[1]) return [''];
    if (String(v[7]).toUpperCase() === 'YA') return ['BATAL'];
    k++;
    return [k <= CAPACITY ? 'BERJAYA (#' + k + ')' : 'MENUNGGU (#' + (k - CAPACITY) + ')'];
  });
  sh.getRange(2, 9, n, 1).setValues(out);
}

function sendConfirmation_(d, pos) {
  try {
    const ok = pos.status === 'CONFIRMED';
    const subject = (ok ? 'Registration confirmed: ' : 'Waiting list: ') + WORKSHOP.title;
    const body = 'Dear ' + d.name + ',\n\n' +
      (ok ? 'Your seat for this workshop is confirmed.'
          : 'The workshop is now full, so you are on the waiting list (#' + pos.waitNo +
            '). We will let you know if a seat becomes available.') +
      '\n\nDate: ' + WORKSHOP.date + '\nTime: ' + WORKSHOP.time + '\nVenue: ' + WORKSHOP.venue +
      '\n\nPlease bring: a laptop and charger, a Google (Gmail) account, and an AI tool account ' +
      '(Claude / ChatGPT / Gemini; the free plan is fine). Please sign up before the workshop.' +
      '\n\nDigitalization in Teaching & Learning Unit\nKolej MARA Banting';
    MailApp.sendEmail(d.email, subject, body);
  } catch (err) { /* a failed email does not block the registration */ }
}

// ===== UTILITI =====
function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) throw new Error('Jalankan setup() dahulu.');
  return sh;
}

function rows_(sh) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEADERS.length).getValues()
    .filter(v => v[1])
    .map(v => ({ name: String(v[1]), email: String(v[2]).toLowerCase(),
                 cancelled: String(v[7]).toUpperCase() === 'YA' }));
}

function clean_(v, max) {
  return String(v == null ? '' : v).replace(/[<>]/g, '').trim().slice(0, max);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
