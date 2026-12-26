/**
 * LAMARAN TRACKER — Backend (Google Apps Script)
 * Terhubung langsung ke spreadsheet "Until 100 Companies? I'm Ready".
 *
 * Cara kerja singkat:
 *  - Header tabel dicari otomatis (kolom PERUSAHAAN + POSISI), jadi urutan kolom
 *    dan nama tab (mis. "pipow") tidak perlu diatur manual.
 *  - Semua perubahan dari web langsung tertulis ke sheet yang sama.
 *  - Kolom tambahan (LINK LOWONGAN, KONTAK HRD, GAJI, TINDAK LANJUT) dibuat otomatis
 *    di sebelah kanan tabel saat pertama kali dibutuhkan. Kolom lamamu tidak diubah.
 */

var APP = {
  SPREADSHEET_ID: '11wiC-xliZ1cbdC1qAfemW-BbZDJJGa8tqn3guWSZlkQ',
  SHEET_NAME: '', // kosong = cari otomatis. Isi mis. 'pipow' bila ingin dikunci ke satu tab.
  TITLE: 'Lamaran Tracker',
  EXTRA: { link: 'LINK LOWONGAN', contact: 'KONTAK HRD', salary: 'GAJI', followup: 'TINDAK LANJUT' },
  STATUSES: ['Pendaftaran', 'Tanpa Kabar', 'Screening', 'Psikotes/Assessment', 'Interview', 'Offering', 'Accepted', 'Got Rejected', 'Saya Tolak'],
  FINAL: ['Accepted', 'Got Rejected', 'Saya Tolak']
};

var DEFAULT_SETTINGS = {
  name: 'Revi',
  target: 100,
  deadline: '',
  ghostDays: 21,   // sesuai catatan di sheetmu: 21–30 hari tanpa kabar = dianggap tidak ada kabar
  followDays: 14,  // mulai disarankan follow-up
  theme: 'auto',
  digest: false
};

var BULAN = ['Januari', 'Februari', 'Maret', 'April', 'Mei', 'Juni', 'Juli', 'Agustus', 'September', 'Oktober', 'November', 'Desember'];
var HARI = ['Minggu', 'Senin', 'Selasa', 'Rabu', 'Kamis', 'Jumat', 'Sabtu'];
var BULAN_MAP = {
  januari: 0, jan: 0, februari: 1, feb: 1, maret: 2, mar: 2, april: 3, apr: 3, mei: 4, juni: 5, jun: 5,
  juli: 6, jul: 6, agustus: 7, agu: 7, agt: 7, aug: 7, september: 8, sep: 8, sept: 8,
  oktober: 9, okt: 9, oct: 9, november: 10, nov: 10, desember: 11, des: 11, dec: 11
};

/* ============ WEB APP ============ */

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle(APP.TITLE)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu('Lamaran Tracker')
      .addItem('Siapkan kolom tambahan', 'setupExtras')
      .addItem('Aktifkan ringkasan email harian', 'menuDigestOn')
      .addItem('Matikan ringkasan email harian', 'menuDigestOff')
      .addToUi();
  } catch (e) { /* skrip standalone: abaikan */ }
}

/* ============ API UNTUK FRONTEND ============ */

function getBootstrap() {
  var data = readRows_();
  return {
    rows: data.rows,
    meta: metaOf_(data.L),
    settings: getSettings_(),
    progress: getProgress_(),
    statuses: APP.STATUSES,
    today: todayIso_()
  };
}

function saveRow(p) {
  return withLock_(function () {
    p = p || {};
    var company = String(p.company || '').trim();
    var position = String(p.position || '').trim();
    if (!company || !position) throw new Error('Perusahaan dan posisi wajib diisi.');

    var L = getLayout_(true);
    var sh = L.sh, c = L.cols;
    var row = Number(p.id) || 0;

    if (!row) {
      var info = lastDataRow_(L);
      row = info.last + 1;
      if (info.last > L.headerRow) {
        sh.getRange(info.last, 1, 1, sh.getLastColumn())
          .copyTo(sh.getRange(row, 1, 1, sh.getLastColumn()), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
      }
      put_(sh, row, c.no, info.count + 1);
    } else {
      assertDataRow_(L, row);
    }

    var status = normalizeStatusInput_(p.status);
    var resp = String(p.respDate || '');
    if (APP.FINAL.indexOf(status) > -1 && !resp) resp = todayIso_();

    put_(sh, row, c.jenis, p.jenis || 'Pekerjaan');
    putDate_(sh, row, c.applied, p.appliedDate || todayIso_());
    put_(sh, row, c.info, p.info || '');
    put_(sh, row, c.company, company);
    put_(sh, row, c.position, position);
    put_(sh, row, c.status, status);
    putDate_(sh, row, c.responded, resp);
    put_(sh, row, c.notes, p.notes || '');
    put_(sh, row, c.link, p.link || '');
    put_(sh, row, c.contact, p.contact || '');
    put_(sh, row, c.salary, p.salary || '');
    putDate_(sh, row, c.followup, p.followup || '');
    SpreadsheetApp.flush();
    return { rows: readRows_().rows, savedId: row };
  });
}

function updateStatus(id, status) {
  return withLock_(function () {
    var L = getLayout_(false);
    var row = Number(id);
    assertDataRow_(L, row);
    status = normalizeStatusInput_(status);
    put_(L.sh, row, L.cols.status, status);
    if (APP.FINAL.indexOf(status) > -1 && L.cols.responded) {
      var cur = parseDate_(L.sh.getRange(row, L.cols.responded).getValue());
      if (!cur) putDate_(L.sh, row, L.cols.responded, todayIso_());
    }
    SpreadsheetApp.flush();
    return { rows: readRows_().rows };
  });
}

function deleteRow(id) {
  return withLock_(function () {
    var L = getLayout_(false);
    var row = Number(id);
    assertDataRow_(L, row);
    L.sh.deleteRow(row);
    SpreadsheetApp.flush();
    return { rows: readRows_().rows };
  });
}

function setupExtras() {
  var L = getLayout_(true);
  return metaOf_(L);
}

function saveSettings(s) {
  var cur = getSettings_();
  var next = {
    name: String(s.name || cur.name).slice(0, 40),
    target: Math.max(1, Math.min(1000, Number(s.target) || cur.target)),
    deadline: /^\d{4}-\d{2}-\d{2}$/.test(s.deadline || '') ? s.deadline : '',
    ghostDays: Math.max(7, Math.min(90, Number(s.ghostDays) || cur.ghostDays)),
    followDays: Math.max(3, Math.min(60, Number(s.followDays) || cur.followDays)),
    theme: ['auto', 'light', 'dark'].indexOf(s.theme) > -1 ? s.theme : cur.theme,
    digest: cur.digest
  };
  PropertiesService.getUserProperties().setProperty('settings', JSON.stringify(next));
  return next;
}

function saveProgress(p) {
  var clean = { done: {}, quiz: {} };
  var src = p || {};
  Object.keys(src.done || {}).forEach(function (k) {
    if (Array.isArray(src.done[k])) clean.done[k] = src.done[k].map(Number).filter(function (n) { return n >= 0 && n < 50; });
  });
  Object.keys(src.quiz || {}).forEach(function (k) {
    var q = src.quiz[k] || {};
    clean.quiz[k] = { best: Number(q.best) || 0, total: Number(q.total) || 0, at: String(q.at || '').slice(0, 10) };
  });
  PropertiesService.getUserProperties().setProperty('progress', JSON.stringify(clean));
  return clean;
}

/* ============ EMAIL HARIAN (opsional) ============ */

function setDigest(on) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'sendDailyDigest') ScriptApp.deleteTrigger(t);
  });
  if (on) {
    ScriptApp.newTrigger('sendDailyDigest').timeBased().everyDays(1).atHour(7).inTimezone('Asia/Jakarta').create();
  }
  var s = getSettings_();
  s.digest = !!on;
  PropertiesService.getUserProperties().setProperty('settings', JSON.stringify(s));
  return s;
}
function menuDigestOn() { setDigest(true); SpreadsheetApp.getActive().toast('Ringkasan email harian aktif (±07.00 WIB).'); }
function menuDigestOff() { setDigest(false); SpreadsheetApp.getActive().toast('Ringkasan email harian dimatikan.'); }

function sendDailyDigest() {
  var data = readRows_();
  var s = getSettings_();
  var today = todayIso_();
  var follow = [], ghost = [], due = [];
  data.rows.forEach(function (r) {
    var pending = r.status === 'Pendaftaran' || r.status === 'Tanpa Kabar';
    var days = r.appliedDate ? daysBetween_(r.appliedDate, today) : null;
    if (pending && days !== null) {
      if (days >= s.ghostDays) ghost.push(r);
      else if (days >= s.followDays) follow.push(r);
    }
    if (r.followup && r.followup <= today && !isClosed_(r.status)) due.push(r);
  });
  if (!follow.length && !ghost.length && !due.length) return;
  var li = function (r) { return '<li><b>' + esc_(r.company) + '</b> — ' + esc_(r.position) + '</li>'; };
  var html = '<div style="font-family:Arial,sans-serif;font-size:14px;color:#13283B">' +
    '<h3>Ringkasan lamaran hari ini</h3>' +
    (due.length ? '<p><b>Jadwal tindak lanjut jatuh tempo (' + due.length + ')</b></p><ul>' + due.map(li).join('') + '</ul>' : '') +
    (follow.length ? '<p><b>Saatnya follow-up (' + follow.length + ')</b> — sudah ≥ ' + s.followDays + ' hari tanpa kabar</p><ul>' + follow.map(li).join('') + '</ul>' : '') +
    (ghost.length ? '<p><b>Dianggap hangus (' + ghost.length + ')</b> — ≥ ' + s.ghostDays + ' hari tanpa kabar</p><ul>' + ghost.map(li).join('') + '</ul>' : '') +
    '</div>';
  MailApp.sendEmail({
    to: Session.getEffectiveUser().getEmail(),
    subject: 'Lamaran Tracker: ' + (due.length + follow.length) + ' hal perlu ditindaklanjuti',
    htmlBody: html
  });
}

/* ============ LAYOUT SHEET ============ */

function getSpreadsheet_() {
  return SpreadsheetApp.openById(APP.SPREADSHEET_ID);
}

function getLayout_(createExtras) {
  var ss = getSpreadsheet_();
  var sheets = APP.SHEET_NAME ? [ss.getSheetByName(APP.SHEET_NAME)] : ss.getSheets();
  for (var s = 0; s < sheets.length; s++) {
    var sh = sheets[s];
    if (!sh) continue;
    var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
    if (lastRow < 1 || lastCol < 1) continue;
    var scan = Math.min(lastRow, 20);
    var vals = sh.getRange(1, 1, scan, lastCol).getDisplayValues();
    for (var r = 0; r < scan; r++) {
      var up = vals[r].map(function (v) { return String(v).trim().toUpperCase(); });
      if (up.indexOf('PERUSAHAAN') > -1 && up.indexOf('POSISI') > -1) {
        var cols = {}, tgl = [];
        up.forEach(function (h, i) {
          var col = i + 1;
          if (h === 'NO') cols.no = col;
          else if (h === 'JENIS') cols.jenis = col;
          else if (h === 'TANGGAL') tgl.push(col);
          else if (h === 'INFO' || h === 'SUMBER') cols.info = col;
          else if (h === 'PERUSAHAAN') cols.company = col;
          else if (h === 'POSISI') cols.position = col;
          else if (h === 'STATUS') cols.status = col;
          else if (h === 'NOTES' || h === 'NOTE' || h === 'CATATAN') cols.notes = col;
        });
        cols.applied = tgl[0];
        cols.responded = tgl[1];
        var keys = Object.keys(APP.EXTRA), maxExtra = 0, missing = [];
        keys.forEach(function (k) {
          var idx = up.indexOf(APP.EXTRA[k]);
          if (idx > -1) { cols[k] = idx + 1; maxExtra = Math.max(maxExtra, idx + 1); }
          else missing.push(k);
        });
        var L = { sh: sh, headerRow: r + 1, cols: cols };
        if (createExtras && missing.length) {
          var next = maxExtra > 0 ? maxExtra + 1 : lastCol + 2;
          var styleSrc = sh.getRange(L.headerRow, cols.notes || cols.status);
          missing.forEach(function (k) {
            var cell = sh.getRange(L.headerRow, next);
            styleSrc.copyTo(cell, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
            cell.setValue(APP.EXTRA[k]);
            cols[k] = next++;
          });
          SpreadsheetApp.flush();
        }
        return L;
      }
    }
  }
  throw new Error('Header tabel tidak ditemukan. Pastikan ada kolom "PERUSAHAAN" dan "POSISI" pada 20 baris pertama.');
}

function metaOf_(L) {
  var ready = Object.keys(APP.EXTRA).every(function (k) { return !!L.cols[k]; });
  return {
    sheetName: L.sh.getName(),
    headerRow: L.headerRow,
    extrasReady: ready,
    url: getSpreadsheet_().getUrl() + '#gid=' + L.sh.getSheetId()
  };
}

function lastDataRow_(L) {
  var lastRow = L.sh.getLastRow();
  if (lastRow <= L.headerRow) return { last: L.headerRow, count: 0 };
  var vals = L.sh.getRange(L.headerRow + 1, L.cols.company, lastRow - L.headerRow, 1).getValues();
  var last = L.headerRow, count = 0;
  vals.forEach(function (v, i) {
    if (String(v[0]).trim()) { last = L.headerRow + 1 + i; count++; }
  });
  return { last: last, count: count };
}

function assertDataRow_(L, row) {
  if (!row || row <= L.headerRow || row > L.sh.getLastRow()) throw new Error('Baris tidak valid.');
  if (!String(L.sh.getRange(row, L.cols.company).getValue()).trim()) {
    throw new Error('Baris ' + row + ' kosong atau sudah berubah. Muat ulang data.');
  }
}

/* ============ BACA DATA ============ */

function readRows_() {
  var L = getLayout_(false);
  var sh = L.sh, c = L.cols;
  var lastRow = sh.getLastRow(), lastCol = sh.getLastColumn();
  var rows = [];
  if (lastRow > L.headerRow) {
    var vals = sh.getRange(L.headerRow + 1, 1, lastRow - L.headerRow, lastCol).getValues();
    vals.forEach(function (v, i) {
      var g = function (k) { return c[k] ? v[c[k] - 1] : ''; };
      var company = String(g('company')).trim();
      if (!company) return;

      var statusRaw = String(g('status')).trim();
      var notes = String(g('notes')).trim();
      var respCell = g('responded');
      var respDate = parseDate_(respCell);
      // Kasus baris yang bergeser: teks status tertulis di kolom tanggal respons
      if (!respDate && String(respCell).trim()) {
        if (!statusRaw) statusRaw = String(respCell).trim();
        if (!notes) notes = String(respCell).trim();
      }
      var status = normalizeStatus_(statusRaw);
      rows.push({
        id: L.headerRow + 1 + i,
        no: g('no'),
        jenis: String(g('jenis')).trim(),
        appliedDate: toIso_(parseDate_(g('applied'))),
        info: String(g('info')).trim(),
        company: company,
        position: String(g('position')).trim(),
        status: status,
        respDate: toIso_(respDate),
        notes: notes,
        link: String(g('link')).trim(),
        contact: String(g('contact')).trim(),
        salary: String(g('salary')).trim(),
        followup: toIso_(parseDate_(g('followup'))),
        rank: rank_(status, statusRaw + ' ' + notes)
      });
    });
  }
  return { L: L, rows: rows };
}

function normalizeStatus_(raw) {
  var s = String(raw || '').trim().toLowerCase();
  if (!s) return 'Pendaftaran';
  if (/saya (tolak|menolak)|declin/.test(s)) return 'Saya Tolak';
  if (/accept|diterima|hired/.test(s)) return 'Accepted';
  if (/offer/.test(s)) return 'Offering';
  if (/reject|gagal|ditolak|berhenti|tidak lolos/.test(s)) return 'Got Rejected';
  if (/interview|wawancara/.test(s)) return 'Interview';
  if (/psiko|assess|assesmen|\btes\b|\btest\b/.test(s)) return 'Psikotes/Assessment';
  if (/screening|seleksi berkas/.test(s)) return 'Screening';
  if (/tanpa kabar|ghost|no response/.test(s)) return 'Tanpa Kabar';
  return 'Pendaftaran';
}

function normalizeStatusInput_(v) {
  v = String(v || '').trim();
  return APP.STATUSES.indexOf(v) > -1 ? v : normalizeStatus_(v);
}

function isClosed_(st) { return APP.FINAL.indexOf(st) > -1; }

// 0 tanpa respons · 1 dibalas/ditolak · 2 tes/screening · 3 interview · 4 tawaran/diterima
function rank_(status, text) {
  var t = String(text || '').toLowerCase();
  if (status === 'Offering' || status === 'Accepted' || status === 'Saya Tolak') return 4;
  if (status === 'Interview' || /interview|wawancara/.test(t)) return 3;
  if (status === 'Screening' || status === 'Psikotes/Assessment' || /psiko|assesmen|assessment|\btes\b|\btest\b/.test(t)) return 2;
  if (status === 'Got Rejected') return 1;
  return 0;
}

/* ============ TANGGAL ============ */

function tz_() { return getSpreadsheet_().getSpreadsheetTimeZone() || 'Asia/Jakarta'; }
function todayIso_() { return Utilities.formatDate(new Date(), tz_(), 'yyyy-MM-dd'); }

function parseDate_(v) {
  if (v instanceof Date && !isNaN(v.getTime())) return v;
  var s = String(v == null ? '' : v).trim().toLowerCase();
  if (!s) return null;
  var m = s.match(/(\d{1,2})\s*([a-z]+)\.?\s*(\d{4})/);
  if (m && BULAN_MAP[m[2]] !== undefined) return new Date(Number(m[3]), BULAN_MAP[m[2]], Number(m[1]));
  m = s.match(/(\d{4})-(\d{2})-(\d{2})/);
  if (m) return new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  m = s.match(/(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})/);
  if (m) return new Date(Number(m[3]), Number(m[2]) - 1, Number(m[1]));
  return null;
}

function toIso_(d) { return d ? Utilities.formatDate(d, tz_(), 'yyyy-MM-dd') : ''; }

function daysBetween_(a, b) {
  var pa = a.split('-').map(Number), pb = b.split('-').map(Number);
  return Math.round((new Date(pb[0], pb[1] - 1, pb[2]) - new Date(pa[0], pa[1] - 1, pa[2])) / 86400000);
}

function fmtId_(iso) {
  var p = iso.split('-').map(Number);
  var d = new Date(p[0], p[1] - 1, p[2]);
  var dd = ('0' + d.getDate()).slice(-2);
  return HARI[d.getDay()] + ', ' + dd + ' ' + BULAN[d.getMonth()] + ' ' + d.getFullYear();
}

/* ============ TULIS SEL ============ */

function put_(sh, row, col, val) {
  if (!col) return;
  var cell = sh.getRange(row, col);
  if (val === '' || val === null || val === undefined) cell.clearContent();
  else cell.setValue(val);
}

function putDate_(sh, row, col, iso) {
  if (!col) return;
  var cell = sh.getRange(row, col);
  if (!iso) { cell.clearContent(); return; }
  cell.setNumberFormat('@').setValue(fmtId_(iso)); // format sama dengan sheetmu: "Senin, 03 Agustus 2026"
}

function withLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

/* ============ PROPERTI PENGGUNA ============ */

function getSettings_() {
  var raw = PropertiesService.getUserProperties().getProperty('settings');
  var saved = {};
  try { saved = raw ? JSON.parse(raw) : {}; } catch (e) { saved = {}; }
  var out = {};
  Object.keys(DEFAULT_SETTINGS).forEach(function (k) { out[k] = saved[k] !== undefined ? saved[k] : DEFAULT_SETTINGS[k]; });
  return out;
}

function getProgress_() {
  var raw = PropertiesService.getUserProperties().getProperty('progress');
  try { return raw ? JSON.parse(raw) : { done: {}, quiz: {} }; } catch (e) { return { done: {}, quiz: {} }; }
}

function esc_(s) {
  return String(s).replace(/[&<>"']/g, function (c) {
    return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
  });
}
