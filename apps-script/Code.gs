/**
 * Meeting Room Booking System
 * Data disimpan dalam Google Sheet ini: tab "Bookings", "Holidays" dan "Admins".
 * Kali pertama: pilih fungsi "setup" di atas dan tekan Run.
 */

// ---------- TETAPAN (boleh diubah) ----------
const TITLE = 'Meeting Room Booking System';
const ROOMS = {                       // bilik bagi setiap subsidiary
  'Medilaund TPG': ['Conference room', 'Discussion room'],
  'Clinwaste TPG': ['Conference room', 'Discussion room'],
};
// true  = setiap subsidiary ada bilik sendiri, tempahan tidak menjejaskan subsidiary lain.
// false = bilik dikongsi, jadi satu tempahan menutup slot untuk semua subsidiary.
const SEPARATE_ROOMS = true;
const SLOTS = [                       // [label, mula, tamat] dalam format 24 jam
  ['8.30am-10.30am', '08:30', '10:30'],
  ['10.30am-12.30pm', '10:30', '12:30'],
  ['2.30pm-4.30pm', '14:30', '16:30'],
  ['8.30am-1.00pm', '08:30', '13:00'],
  ['8.30am-5.00pm', '08:30', '17:00'],
];
const PURPOSES = ['Meeting', 'Visitor', 'Training', 'Audit', 'Discussion', 'Etc'];
const DAYS_IN_ADVANCE = 3;            // tempah sekurang-kurangnya 3 hari awal
const LAST_DATE = '2027-12-31';       // tarikh terakhir yang boleh ditempah
const TIMEZONE = 'Asia/Kuala_Lumpur';

// Cuti yang jatuh pada hari bekerja. Selepas setup, ubah di tab "Holidays".
const START_HOLIDAYS = [
  ['2027-01-01', 'New Year'],
  ['2027-02-08', 'Chinese New Year (replacement)'],
  ['2027-03-10', 'Hari Raya Aidilfitri'],
  ['2027-03-11', 'Hari Raya Aidilfitri'],
  ['2027-05-17', 'Hari Raya Haji'],
  ['2027-05-20', 'Wesak Day'],
  ['2027-06-07', "Agong's Birthday"],
  ['2027-08-16', 'Maulidur Rasul (replacement)'],
  ['2027-08-31', 'National Day'],
  ['2027-09-16', 'Malaysia Day'],
  ['2027-10-28', 'Deepavali'],
];
// --------------------------------------------

const SUBSIDIARIES = Object.keys(ROOMS);
const HEADERS = ['Booking ID', 'Submitted', 'Full name', 'Staff ID', 'Email', 'Date',
  'Room', 'Time', 'Purpose', 'Remarks', 'Status', 'Last status', 'Subsidiary'];
const COL = { id: 0, name: 2, email: 4, date: 5, room: 6, time: 7, status: 10, last: 11, subsidiary: 12 };

/** Jalankan sekali sahaja: sediakan tab dan minta kebenaran Google. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TIMEZONE);
  if (!ss.getSheetByName('Bookings')) {
    const s = ss.insertSheet('Bookings');
    s.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
    s.setFrozenRows(1);
    const n = s.getMaxRows() - 1;
    const list = v => SpreadsheetApp.newDataValidation().requireValueInList(v, true).setAllowInvalid(false).build();
    s.getRange(2, 4, n, 1).setNumberFormat('@');
    s.getRange(2, 6, n, 1).setNumberFormat('yyyy-mm-dd')
      .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().setAllowInvalid(false).build());
    s.getRange(2, 7, n, 1).setDataValidation(list(SUBSIDIARIES.reduce((a, s) => a.concat(ROOMS[s].filter(r => a.indexOf(r) < 0)), [])));
    s.getRange(2, 8, n, 1).setDataValidation(list(SLOTS.map(x => x[0])));
    s.getRange(2, 11, n, 1).setDataValidation(list(['Pending', 'Approved', 'Rejected', 'Cancelled']));
  }
  // Lajur Subsidiary: ditambah juga jika tab "Bookings" sudah wujud dari versi lama.
  const bk = ss.getSheetByName('Bookings');
  bk.getRange(1, COL.subsidiary + 1).setValue('Subsidiary');
  bk.getRange(2, COL.subsidiary + 1, bk.getMaxRows() - 1, 1)
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(SUBSIDIARIES, true).setAllowInvalid(false).build());
  if (!ss.getSheetByName('Admins')) {
    const a = ss.insertSheet('Admins');
    a.getRange(1, 1, 1, 2).setValues([['Subsidiary', 'Admin email (separate several with a comma)']]).setFontWeight('bold');
    a.getRange(2, 1, SUBSIDIARIES.length, 2).setValues(SUBSIDIARIES.map(s => [s, '']));
    a.setFrozenRows(1);
  }
  if (!ss.getSheetByName('Holidays')) {
    const h = ss.insertSheet('Holidays');
    h.getRange(1, 1, 1, 2).setValues([['Date', 'Holiday']]).setFontWeight('bold');
    h.getRange(2, 1, h.getMaxRows() - 1, 1).setNumberFormat('yyyy-mm-dd');
    h.getRange(2, 1, START_HOLIDAYS.length, 2).setValues(START_HOLIDAYS);
    h.setFrozenRows(1);
  }
  if (!ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'onStatusEdit')) {
    ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  }
  MailApp.getRemainingDailyQuota();   // supaya kebenaran email diminta sekarang
}

/** Halaman di Netlify memanggil fungsi ini. Hanya dua fungsi dibenarkan. */
function doPost(e) {
  let out;
  try {
    const q = JSON.parse(e.postData.contents);
    out = q.fn === 'getState' ? getState() : q.fn === 'book' ? book(q.arg) : { error: 'Unknown request' };
  } catch (err) {
    console.error(err);
    out = { error: 'Server error' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/** Buka link ini dalam browser untuk semak sama ada ia berfungsi. */
function doGet() {
  return ContentService.createTextOutput('OK: ' + TITLE + ', ' + getState().busy.length + ' upcoming bookings');
}

/** Dipanggil oleh halaman. Tidak menghantar nama atau butiran penempah lain. */
function getState() {
  const today = Utilities.formatDate(new Date(), TIMEZONE, 'yyyy-MM-dd');
  return {
    title: TITLE, rooms: ROOMS, separate: SEPARATE_ROOMS, slots: SLOTS, purposes: PURPOSES, subsidiaries: SUBSIDIARIES, advance: DAYS_IN_ADVANCE,
    today: today, minDate: addDays_(today, DAYS_IN_ADVANCE), maxDate: LAST_DATE,
    holidays: holidays_(),
    busy: activeBookings_().filter(b => b.date >= today).map(b => [b.date, b.room, b.start, b.end, b.subsidiary]),
  };
}

/** Simpan tempahan. Semakan dibuat semula di sini, seorang demi seorang. */
function book(f) {
  f = f || {};
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) {
    return { ok: false, message: 'The system is busy. Please try again.' };
  }
  let b;
  try {
    const st = getState();
    const text = (v, max) => String(v == null ? '' : v).trim().slice(0, max);
    b = {
      name: text(f.name, 100), staffId: text(f.staffId, 40), email: text(f.email, 120),
      date: text(f.date, 10), room: text(f.room, 60), time: text(f.time, 40),
      subsidiary: text(f.subsidiary, 60), purpose: text(f.purpose, 40), remarks: text(f.remarks, 500),
    };
    const slot = SLOTS.find(s => s[0] === b.time);
    const fail = m => ({ ok: false, message: m, state: st });

    if (!b.name || !b.staffId) return fail('Please fill in your full name and staff ID.');
    if (SUBSIDIARIES.indexOf(b.subsidiary) < 0) return fail('Please choose a subsidiary.');
    if (!/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(b.email)) return fail('Please enter a valid email address.');
    if (ROOMS[b.subsidiary].indexOf(b.room) < 0 || !slot || PURPOSES.indexOf(b.purpose) < 0) return fail('Please choose a room, time and purpose.');
    if (!isDate_(b.date)) return fail('Please choose a date.');
    if (b.date < st.minDate) return fail('Please book at least ' + DAYS_IN_ADVANCE + ' days in advance.');
    if (b.date > st.maxDate) return fail('Bookings are not open for that date yet.');
    if (isWeekend_(b.date)) return fail('Bookings are for Monday to Friday only.');
    if (st.holidays[b.date]) return fail('That date is a public holiday (' + st.holidays[b.date] + ').');
    if (st.busy.some(x => x[0] === b.date && sameRoom_(x[1], x[4], b.room, b.subsidiary) && x[2] < slot[2] && slot[1] < x[3])) {
      return fail('Sorry, that time has just been requested by someone else. Please choose another time.');
    }

    b.id = 'B' + b.date.slice(2).replace(/-/g, '') + '-' + Utilities.getUuid().slice(0, 4).toUpperCase();
    const s = sheet_('Bookings');
    s.appendRow([b.id, new Date(), safe_(b.name), safe_(b.staffId), safe_(b.email), b.date,
      b.room, b.time, b.purpose, safe_(b.remarks), 'Pending', 'Pending', b.subsidiary]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  const mailed = mail_(b, 'Pending');
  mailAdmin_(b);
  return { ok: true, id: b.id, mailed: mailed, state: getState() };
}

/**
 * Berjalan sendiri apabila admin menukar Status dalam tab "Bookings".
 * Hantar email keputusan. Rejected dan Cancelled membuka semula slot.
 */
function onStatusEdit(e) {
  const s = e.range.getSheet();
  const c = COL.status + 1;
  if (s.getName() !== 'Bookings' || e.range.getColumn() > c || e.range.getLastColumn() < c) return;
  const ss = SpreadsheetApp.getActive();
  const toSend = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    for (let row = Math.max(2, e.range.getRow()); row <= e.range.getLastRow(); row++) {
      const v = s.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      const status = v[COL.status], last = v[COL.last];
      if (!v[COL.date] || !status || status === last) continue;
      if (isActive_(status) && !isActive_(last || 'Pending')) {
        // Slot ini pernah dibuka semula: pastikan belum diambil orang lain.
        const all = activeBookings_();
        const me = all.find(b => b.row === row);
        if (me && all.some(b => b.row !== row && b.date === me.date && sameRoom_(b.room, b.subsidiary, me.room, me.subsidiary) && b.start < me.end && me.start < b.end)) {
          s.getRange(row, c).setValue(last);
          ss.toast('Row ' + row + ': that time is now held by another booking, so the status was changed back to ' + last + '.', 'Booking', 15);
          continue;
        }
      }
      s.getRange(row, COL.last + 1).setValue(status);
      if (status !== 'Pending' && v[COL.email]) {
        toSend.push([{ id: v[COL.id], name: v[COL.name], staffId: v[3], email: v[COL.email], date: toIso_(v[COL.date]),
          room: v[COL.room], time: v[COL.time], purpose: v[8], remarks: v[9], subsidiary: v[COL.subsidiary] }, status]);
      }
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  toSend.forEach(x => {
    ss.toast(mail_(x[0], x[1]) ? x[1] + ': email sent to ' + x[0].email + '.'
      : 'The email to ' + x[0].email + ' could not be sent. Please inform them.', 'Booking', 10);
  });
}

// ---------- fungsi dalaman ----------
function sheet_(name) {
  const s = SpreadsheetApp.getActive().getSheetByName(name);
  if (!s) throw new Error('Tab "' + name + '" tidak dijumpai. Jalankan fungsi setup dahulu.');
  return s;
}

function activeBookings_() {
  const slots = {};
  SLOTS.forEach(s => { slots[s[0]] = s; });
  return sheet_('Bookings').getDataRange().getValues()
    .map((r, i) => ({ r: r, row: i + 1 })).slice(1)
    .filter(x => x.r[COL.date] && x.r[COL.room] && isActive_(x.r[COL.status]))
    .map(x => {
      const r = x.r;
      // Masa yang tidak dikenali dianggap sepanjang hari, supaya tidak berlaku pertindihan.
      const s = slots[r[COL.time]] || ['', '00:00', '24:00'];
      return { row: x.row, date: toIso_(r[COL.date]), room: r[COL.room], subsidiary: r[COL.subsidiary] || '', start: s[1], end: s[2] };
    });
}

function holidays_() {
  const out = {};
  sheet_('Holidays').getDataRange().getValues().slice(1).forEach(r => {
    if (r[0]) out[toIso_(r[0])] = String(r[1] || 'Public holiday');
  });
  return out;
}

/** Baris tanpa subsidiary menutup bilik itu untuk semua, supaya tidak berlaku pertindihan. */
function sameRoom_(room1, sub1, room2, sub2) {
  return room1 === room2 && (!SEPARATE_ROOMS || !sub1 || !sub2 || sub1 === sub2);
}

function isActive_(status) { return status !== 'Rejected' && status !== 'Cancelled'; }

function place_(b) { return b.room + (b.subsidiary ? ' (' + b.subsidiary + ')' : ''); }

function owner_() { return Session.getEffectiveUser().getEmail(); }

/** Email admin bagi subsidiary itu, dari tab "Admins". Jika kosong, guna email pemilik Sheet. */
function admins_(subsidiary) {
  const s = SpreadsheetApp.getActive().getSheetByName('Admins');
  const row = s && s.getDataRange().getValues().slice(1).find(r => String(r[0]).trim() === subsidiary);
  const list = String(row ? row[1] : '').split(/[,;\s]+/).filter(x => x.indexOf('@') > 0);
  return list.length ? list : [owner_()];
}

function details_(b) {
  return ['Booking ID: ' + b.id, 'Name: ' + b.name, 'Staff ID: ' + b.staffId, 'Subsidiary: ' + (b.subsidiary || '-'), 'Room: ' + b.room, 'Date: ' + b.date,
    'Time: ' + b.time, 'Purpose: ' + b.purpose, 'Remarks: ' + (b.remarks || '-')].join('\n');
}

/** Email kepada penempah. */
function mail_(b, status) {
  const line = {
    Pending: 'We have received your room booking request. It is waiting for approval, and you will receive another email with the result.',
    Approved: 'Your room booking has been approved.',
    Rejected: 'Sorry, your room booking request was not approved.',
    Cancelled: 'Your room booking has been cancelled.',
  }[status];
  const end = isActive_(status) ? 'To cancel the booking, please contact Admin Executive.' : 'Please contact Admin Executive if you have any questions.';
  return send_(b.email, 'Room booking ' + status.toLowerCase() + ': ' + place_(b) + ', ' + b.date,
    'Hi ' + b.name + ',\n\n' + line + '\n\n' + details_(b) + '\n\n' + end, admins_(b.subsidiary)[0]);
}

/** Email kepada admin apabila ada permintaan baru. */
function mailAdmin_(b) {
  const subject = 'Approval needed: ' + place_(b) + ', ' + b.date + ', ' + b.time;
  const body = 'A new room booking request is waiting for your approval.\n\n' + details_(b) + '\nEmail: ' + b.email +
    '\n\nOpen the Sheet and change Status to Approved or Rejected:\n' + SpreadsheetApp.getActive().getUrl();
  // Jika alamat dalam tab "Admins" gagal, hantar kepada pemilik Sheet supaya permintaan tidak terlepas.
  return send_(admins_(b.subsidiary).join(','), subject, body, b.email) || send_(owner_(), subject, body, b.email);
}

function send_(to, subject, body, replyTo) {
  try {
    const m = { to: to, subject: subject, body: body };
    if (replyTo) m.replyTo = replyTo;
    MailApp.sendEmail(m);
    return true;
  } catch (e) {
    console.error(e);
    return false;
  }
}

/** Elak teks bermula = + - @ dibaca sebagai formula dalam Sheet. */
function safe_(v) { return /^[=+\-@]/.test(v) ? "'" + v : v; }

function toIso_(v) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);   // hari/bulan/tahun
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : String(v).trim();
}

function isDate_(iso) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(iso)) return false;
  const d = new Date(iso + 'T00:00:00Z');
  return !isNaN(d) && d.toISOString().slice(0, 10) === iso;
}
function isWeekend_(iso) { return new Date(iso + 'T00:00:00Z').getUTCDay() % 6 === 0; }
function addDays_(iso, n) {
  const d = new Date(iso + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}
