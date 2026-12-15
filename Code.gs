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
  date: 'Rabu, 30 Disember 2026',
  time: '9.00 pagi – 1.00 petang',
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
      default:         return json_({ ok: false, error: 'Tindakan tidak dikenali.' });
    }
  } catch (err) {
    return json_({ ok: false, error: 'Ralat pelayan. Sila cuba lagi.' });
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
    return { ok: false, error: 'Sila lengkapkan semua medan wajib.' };
  if (!/^[^\s@]+@mara\.gov\.my$/.test(d.email))
    return { ok: false, error: 'Sila guna emel MARA (@mara.gov.my).' };
  if (!/^[0-9+\-\s]{9,15}$/.test(d.phone))
    return { ok: false, error: 'No. telefon tidak sah.' };
  if (REG_DEADLINE && new Date() > new Date(REG_DEADLINE))
    return { ok: false, error: 'Pendaftaran telah ditutup.' };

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
  if (!email) return { ok: false, error: 'Sila masukkan emel.' };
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
    const subject = (ok ? 'Pendaftaran berjaya: ' : 'Senarai menunggu: ') + WORKSHOP.title;
    const body = 'Salam ' + d.name + ',\n\n' +
      (ok ? 'Tempat anda untuk bengkel ini telah disahkan (tempat #' + pos.seat + ' daripada ' + CAPACITY + ').'
          : 'Bengkel ini telah penuh. Anda berada di senarai menunggu #' + pos.waitNo +
            '. Kami akan maklumkan jika ada tempat kosong.') +
      '\n\nTarikh: ' + WORKSHOP.date + '\nMasa: ' + WORKSHOP.time + '\nTempat: ' + WORKSHOP.venue +
      '\n\nSila bawa: laptop & charger, akaun Google (Gmail) dan akaun Claude (daftar di claude.ai sebelum hari bengkel).' +
      '\n\nDigitalization in Teaching & Learning Unit\nKolej MARA Banting';
    MailApp.sendEmail(d.email, subject, body);
  } catch (err) { /* emel gagal tidak menghalang pendaftaran */ }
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
