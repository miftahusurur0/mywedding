/**
 * WEDDING PLANNER BACKEND (Google Apps Script) — versi lengkap
 * Script Properties: AUTH_SECRET dibuat otomatis (tidak perlu diisi).
 * Daftar & login: email + password. Pendaftaran diverifikasi dengan kode OTP ke email.
 */

const SHEETS_SCHEMA = {
  USERS: { name: 'Users', headers: ['UserID', 'Email', 'Nama', 'Provider', 'PasswordHash', 'Salt', 'SpaceID', 'Role', 'CreatedAt'] },
  SPACES: { name: 'Spaces', headers: ['SpaceID', 'NamaPasangan', 'InviteCode', 'PartnerEmail', 'PartnerStatus', 'CreatedAt'] },
  OTP_CODES: { name: 'OTP_Codes', headers: ['Email', 'CodeHash', 'ExpiresAt', 'PendingName', 'PendingProvider', 'Used', 'Attempts', 'CreatedAt', 'PendingData'] },
  PENGATURAN: { name: 'Pengaturan', headers: ['Key', 'Value', 'SpaceID'] },
  TABUNGAN: { name: 'Tabungan', headers: ['ID', 'Tanggal', 'Sumber', 'Nominal', 'Catatan', 'SpaceID'] },
  BUDGET: { name: 'Budget', headers: ['ID', 'Kategori', 'JatahBudget', 'Terpakai', 'Catatan', 'SpaceID'] },
  SESERAHAN: { name: 'Seserahan', headers: ['ID', 'Jenis', 'Kategori', 'NamaItem', 'Selesai', 'Status', 'Toko', 'Link', 'Budget', 'Realisasi', 'SpaceID'] },
  VENDOR: { name: 'Vendor', headers: ['ID', 'Kategori', 'NamaVendor', 'Status', 'Rating', 'PIC', 'WhatsApp', 'NilaiKontrak', 'DPTerbayar', 'Catatan', 'SpaceID'] },
  TAMU: { name: 'Tamu', headers: ['ID', 'NamaTamu', 'Relasi', 'Pax', 'JenisUndangan', 'StatusKirim', 'NoWA', 'SpaceID', 'KodeUndangan', 'StatusRSVP', 'JumlahHadir', 'UcapanRSVP', 'WaktuRSVP'] },
  KUA: { name: 'KUA', headers: ['ID', 'Syarat', 'Pria', 'Wanita', 'Biaya', 'Catatan', 'SpaceID'] }
};

const MONEY_FIELDS = ['Nominal', 'JatahBudget', 'Terpakai', 'Budget', 'Realisasi', 'NilaiKontrak', 'DPTerbayar', 'Biaya'];
const AUTH_ACTIONS = ['registerEmail', 'resendOtp', 'verifyOtp', 'loginEmail', 'invitePartner', 'joinPartnerSpace'];
const OTP_TTL_MS = 5 * 60 * 1000;
const OTP_MAX_ATTEMPTS = 5;
const OTP_COOLDOWN_MS = 60 * 1000;
const SESSION_MS = 7 * 86400e3;
const SLUG_RE = /^[a-z0-9][a-z0-9-]{2,39}$/;
const SLUG_RESERVED = ['api', 'admin', 'undangan', 'app', 'index', 'login'];

// ---------- Utilitas ----------

function sanitizeMoney(v) {
  const n = Number(String(v === undefined || v === null ? 0 : v).replace(/[^\d.-]/g, ''));
  if (!isFinite(n) || n < 0) return 0;
  return Math.round(n);
}

function sha256Hex(text) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text)
    .map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

const SPREADSHEET_ID = 'ISI_ID_SPREADSHEET'; // ID dari URL sheet: docs.google.com/spreadsheets/d/ID/edit

// Dipakai di semua fungsi. Aman untuk script yang terikat sheet maupun yang berdiri sendiri.
function getDb_() {
  // Jika SPREADSHEET_ID diisi, selalu pakai sheet itu (agar tidak tertukar dengan sheet yang terikat ke project)
  if (SPREADSHEET_ID && SPREADSHEET_ID.indexOf('ISI_') !== 0) {
    return SpreadsheetApp.openById(SPREADSHEET_ID);
  }
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  throw new Error('SPREADSHEET_ID belum diisi di Kode.gs');
}

const SCHEMA_V = '6';

function setupDatabase() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('SCHEMA_V') === SCHEMA_V) return; // sudah diperiksa, lewati
  const ss = getDb_();
  Object.values(SHEETS_SCHEMA).forEach(cfg => {
    const sh = ss.getSheetByName(cfg.name) || ss.insertSheet(cfg.name);
    if (sh.getLastRow() === 0) sh.appendRow(cfg.headers);
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    cfg.headers.forEach(h => {
      if (headers.indexOf(h) === -1) {
        sh.getRange(1, headers.length + 1).setValue(h);
        headers.push(h);
      }
    });
    sh.getRange(1, 1, 1, headers.length).setBackground('#7c2235').setFontColor('#ffffff').setFontWeight('bold');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1 && def.getLastRow() === 0) ss.deleteSheet(def);
  props.setProperty('SCHEMA_V', SCHEMA_V);
}

function sheetToObjects(sheetName) {
  const sh = getDb_().getSheetByName(sheetName);
  if (!sh || sh.getLastRow() <= 1) return [];
  const data = sh.getDataRange().getValues();
  const headers = data[0];
  return data.slice(1).map((row, idx) => {
    const obj = { _row: idx + 2 };
    headers.forEach((h, i) => { obj[h] = row[i]; });
    return obj;
  });
}

function fmtVal_(v) {
  if (v instanceof Date) {
    return v.getFullYear() < 1950
      ? Utilities.formatDate(v, 'Asia/Jakarta', 'HH:mm')
      : Utilities.formatDate(v, 'Asia/Jakarta', 'yyyy-MM-dd');
  }
  return String(v);
}

// ---------- Token & keamanan ----------

function hashPassword(password, salt) { return sha256Hex(salt + ':' + password); }

function getAuthSecret() {
  const props = PropertiesService.getScriptProperties();
  let s = props.getProperty('AUTH_SECRET');
  if (!s) {
    s = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('AUTH_SECRET', s);
  }
  return s;
}

function signToken(payloadObj) {
  const body = Utilities.base64EncodeWebSafe(JSON.stringify(payloadObj));
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(body, getAuthSecret()));
  return body + '.' + sig;
}

function verifyToken(token) {
  if (!token || String(token).indexOf('.') === -1) return null;
  const parts = String(token).split('.');
  const expected = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], getAuthSecret()));
  if (expected !== parts[1]) return null;
  const data = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
  if (!data.exp || Date.now() > data.exp) return null;
  return data;
}

function sessionToken_(userId, email, spaceId) {
  return signToken({ userId, email, spaceId, exp: Date.now() + SESSION_MS });
}

// ---------- OTP ----------

function genOtpCode_() {
  const n = Number(Utilities.getUuid().replace(/\D/g, '').slice(0, 12));
  return String(100000 + (n % 900000));
}

function findLatestOtpRow(otpSh, email) {
  const rows = otpSh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).toLowerCase() === email) {
      return {
        row: i + 1,
        hash: String(rows[i][1]),
        exp: Number(rows[i][2]),
        name: String(rows[i][3] || ''),
        provider: String(rows[i][4] || ''),
        used: rows[i][5] === true || String(rows[i][5]).toUpperCase() === 'TRUE',
        attempts: Number(rows[i][6]) || 0,
        createdAt: Number(rows[i][7]) || 0,
        data: String(rows[i][8] || '')
      };
    }
  }
  return null;
}

function issueOtp_(otpSh, email, name, provider, data) {
  const code = genOtpCode_();
  const now = Date.now();
  otpSh.appendRow([email, sha256Hex(email + ':' + code), now + OTP_TTL_MS, name, provider, false, 0, now, data]);
  try {
    MailApp.sendEmail({
      to: email,
      name: 'WeddingPlan',
      subject: 'Kode Verifikasi WeddingPlan',
      body: `Kode verifikasi kamu adalah: ${code}\n\nBerlaku 5 menit. Jangan bagikan kode ini kepada siapa pun.`
    });
  } catch (err) {
    console.error('MailApp error: ' + err);
    otpSh.getRange(otpSh.getLastRow(), 6).setValue(true);
    throw new Error('Gagal mengirim email verifikasi. Coba lagi beberapa menit lagi.');
  }
}

// ---------- Ruang pasangan ----------

function genInviteCode_() {
  return Utilities.getUuid().replace(/-/g, '').slice(0, 10).toUpperCase();
}

function createEmptySpaceForUser(nama) {
  const ss = getDb_();
  const spaceId = 'SP-' + Utilities.getUuid().slice(0, 8).toUpperCase();
  const inviteCode = Utilities.getUuid().replace(/-/g, '').slice(0, 6).toUpperCase();
  ss.getSheetByName('Spaces').appendRow([spaceId, nama ? nama + ' & Pasangan' : 'Ruang Nikah', inviteCode, '', 'none', new Date().toISOString()]);
  const pref = ss.getSheetByName('Pengaturan');
  [['nama_pria', ''], ['nama_wanita', ''], ['venue_utama', ''], ['tanggal_nikah', ''], ['target_dana', 0], ['onboarding_done', 'false']]
    .forEach(([k, v]) => pref.appendRow([k, v, spaceId]));
  return { spaceId, inviteCode };
}

const TEXT_SETTING_KEYS = ['tanggal_nikah', 'waktu_nikah', 'tanggal_akad', 'waktu_akad', 'slug_undangan', 'bank_rekening'];

function upsertSetting(spaceId, key, value) {
  const sh = getDb_().getSheetByName('Pengaturan');
  const rows = sh.getDataRange().getValues();
  let cleanVal = key === 'target_dana' ? sanitizeMoney(value) : value;
  // Simpan sebagai teks agar Sheets tidak mengubah tanggal/jam (dan bergeser zona waktu)
  if (TEXT_SETTING_KEYS.indexOf(key) !== -1 && String(cleanVal) !== '') cleanVal = "'" + String(cleanVal);
  // Perbarui SEMUA baris dengan kunci & ruang yang sama (jika ada duplikat), agar tidak ada nilai lama yang tertinggal
  let found = false;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(key) && String(rows[i][2]) === String(spaceId)) {
      sh.getRange(i + 1, 2).setValue(cleanVal);
      found = true;
    }
  }
  if (!found) sh.appendRow([key, cleanVal, spaceId]);
}

function backfillInviteCodes_(spaceId) {
  const sh = getDb_().getSheetByName('Tamu');
  if (!sh || sh.getLastRow() < 2) return;
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const cCode = headers.indexOf('KodeUndangan');
  const cSpace = headers.indexOf('SpaceID');
  const data = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
  data.forEach((row, i) => {
    if (String(row[cSpace]) === String(spaceId) && !row[cCode]) {
      sh.getRange(i + 2, cCode + 1).setValue(genInviteCode_());
    }
  });
}

function normalizeWA_(v) {
  let d = String(v).replace(/\D/g, '');
  if (d.startsWith('0')) d = '62' + d.slice(1);
  return d;
}

// ---------- Slug undangan ----------

function normalizeSlug_(s) {
  return String(s || '').trim().toLowerCase().replace(/\s+/g, '-');
}

function findSpaceBySlug_(slug) {
  const rows = sheetToObjects('Pengaturan').filter(p => p.Key === 'slug_undangan' && String(p.Value).toLowerCase() === slug);
  const row = rows.length ? rows[rows.length - 1] : null;
  return row ? String(row.SpaceID) : null;
}

function setSlug_(spaceId, rawSlug) {
  const slug = normalizeSlug_(rawSlug);
  if (!slug) { upsertSetting(spaceId, 'slug_undangan', ''); return ''; }
  if (!SLUG_RE.test(slug)) throw new Error('Slug hanya boleh huruf kecil, angka, dan tanda -, panjang 3–40 karakter');
  if (SLUG_RESERVED.indexOf(slug) !== -1) throw new Error('Slug ini tidak boleh dipakai');
  const owner = findSpaceBySlug_(slug);
  if (owner && owner !== String(spaceId)) throw new Error('Slug sudah dipakai, pilih yang lain');
  upsertSetting(spaceId, 'slug_undangan', slug);
  return slug;
}

// ---------- Undangan publik ----------

function resolveInvitation_(code, slug) {
  const c = String(code || '').split('/')[0].trim().replace(/[^A-Za-z0-9]/g, '').toUpperCase();
  const s = normalizeSlug_(slug);
  let spaceId = null;
  let tamu = null;
  if (c) {
    tamu = sheetToObjects('Tamu').find(t => String(t.KodeUndangan).toUpperCase() === c);
    if (!tamu) return null;
    spaceId = String(tamu.SpaceID);
  }
  if (s) {
    const sid = findSpaceBySlug_(s);
    if (!sid || (spaceId && sid !== spaceId)) return null;
    spaceId = sid;
  }
  if (!spaceId) return null;

  const pref = sheetToObjects('Pengaturan').filter(p => String(p.SpaceID) === spaceId);
  const get = k => {
    const matches = pref.filter(x => x.Key === k);
    const p = matches.length ? matches[matches.length - 1] : null;
    return p && p.Value !== '' ? fmtVal_(p.Value) : '';
  };
  return {
    status: 'success',
    ucapanList: ucapanListFor_(spaceId),
    tamu: tamu
      ? { nama: tamu.NamaTamu, pax: Number(tamu.Pax) || 1, kode: String(tamu.KodeUndangan), rsvp: String(tamu.StatusRSVP || ''), jumlah: Number(tamu.JumlahHadir) || 0, ucapan: String(tamu.UcapanRSVP || '') }
      : { nama: '', pax: 1, kode: '', rsvp: '', jumlah: 0, ucapan: '' },
    acara: {
      pria: get('nama_pria'), wanita: get('nama_wanita'), tanggal: get('tanggal_nikah'),
      waktu: get('waktu_nikah'), venue: get('venue_utama'), alamat: get('alamat_venue'),
      tanggalAkad: get('tanggal_akad'), waktuAkad: get('waktu_akad'),
      urutanPria: get('urutan_pria'), ortuPria: get('ortu_pria'),
      urutanWanita: get('urutan_wanita'), ortuWanita: get('ortu_wanita'),
      maps: get('link_maps'), foto: get('foto_cover'), galeri: get('galeri'),
      musik: get('musik_undangan'), kutipan: get('kutipan'), pembuka: get('pesan_pembuka'),
      tema: get('tema_undangan') || 'elegan',
      bgUrl: get('bg_media'), bgTipe: get('bg_tipe') || 'foto',
      bank: get('bank_nama'), rekening: get('bank_rekening'), atasNama: get('bank_atas_nama'), ewallet: get('ewallet_info'),
      bankAktif: get('bank_aktif') !== '0', qrisAktif: get('qris_aktif') === '1', qris: get('qris_url')
    }
  };
}

function getInvitationPublic(code, slug) {
  setupDatabase();
  return resolveInvitation_(code, slug) || { status: 'error', message: 'Undangan tidak ditemukan' };
}

function gasGetInvitation(code, slug) {
  return getInvitationPublic(code, slug) || { status: 'error', message: 'Undangan tidak ditemukan' };
}

// ---------- Autentikasi ----------

function handleAuthAction(payload) {
  const ss = getDb_();
  const usersSh = ss.getSheetByName('Users');
  const spacesSh = ss.getSheetByName('Spaces');
  const otpSh = ss.getSheetByName('OTP_Codes');
  const users = sheetToObjects('Users');
  const action = payload.action;

  // Langkah 1 daftar: simpan data sementara dan kirim OTP
  if (action === 'registerEmail') {
    const email = String(payload.email || '').trim().toLowerCase();
    const password = String(payload.password || '');
    const nama = String(payload.nama || '').trim() || email.split('@')[0];
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Format email tidak valid');
    if (password.length < 6) throw new Error('Password minimal 6 karakter');
    if (users.some(u => String(u.Email).toLowerCase() === email)) throw new Error('Email sudah terdaftar, silakan login');
    const last = findLatestOtpRow(otpSh, email);
    if (last && Date.now() - last.createdAt < OTP_COOLDOWN_MS) throw new Error('Tunggu 1 menit sebelum meminta kode baru');
    const salt = Utilities.getUuid().slice(0, 12);
    const pending = JSON.stringify({ salt: salt, hash: hashPassword(password, salt) });
    issueOtp_(otpSh, email, nama, 'email', pending);
    return { status: 'success', otpSent: true, email: email };
  }

  // Kirim ulang OTP untuk pendaftaran yang belum selesai
  if (action === 'resendOtp') {
    const email = String(payload.email || '').trim().toLowerCase();
    const rec = findLatestOtpRow(otpSh, email);
    if (!rec || rec.provider !== 'email') throw new Error('Tidak ada pendaftaran untuk email ini, silakan daftar ulang');
    if (rec.used && users.some(u => String(u.Email).toLowerCase() === email)) throw new Error('Akun sudah terverifikasi, silakan login');
    if (Date.now() - rec.createdAt < OTP_COOLDOWN_MS) throw new Error('Tunggu 1 menit sebelum meminta kode baru');
    issueOtp_(otpSh, email, rec.name, 'email', rec.data);
    return { status: 'success', otpSent: true, email: email };
  }

  // Langkah 2: verifikasi kode OTP lalu buat akun
  if (action === 'verifyOtp') {
    const email = String(payload.email || '').trim().toLowerCase();
    const otp = String(payload.otp || '').trim();
    const rec = findLatestOtpRow(otpSh, email);
    if (!rec || rec.used || rec.exp < Date.now()) throw new Error('Kode OTP sudah kedaluwarsa atau sudah dipakai. Minta kode baru.');
    if (rec.attempts >= OTP_MAX_ATTEMPTS) throw new Error('Terlalu banyak percobaan salah. Minta kode baru.');
    otpSh.getRange(rec.row, 7).setValue(rec.attempts + 1);
    if (sha256Hex(email + ':' + otp) !== rec.hash) {
      throw new Error('Kode OTP salah. Sisa percobaan: ' + (OTP_MAX_ATTEMPTS - rec.attempts - 1));
    }
    otpSh.getRange(rec.row, 6).setValue(true);

    let user = users.find(u => String(u.Email).toLowerCase() === email);
    let isNew = false;
    if (!user) {
      const p = JSON.parse(rec.data || '{}');
      if (!p.hash || !p.salt) throw new Error('Data pendaftaran tidak lengkap, silakan daftar ulang');
      isNew = true;
      const nama = rec.name || email.split('@')[0];
      const userId = 'USR-' + Utilities.getUuid().slice(0, 8);
      const { spaceId } = createEmptySpaceForUser(nama);
      usersSh.appendRow([userId, email, nama, 'email', p.hash, p.salt, spaceId, 'owner', new Date().toISOString()]);
      user = { UserID: userId, Email: email, Nama: nama, SpaceID: spaceId, Role: 'owner' };
    }
    return {
      status: 'success', isNew,
      token: sessionToken_(user.UserID, user.Email, user.SpaceID),
      user: { email: user.Email, nama: user.Nama, spaceId: user.SpaceID, role: user.Role }
    };
  }

  if (action === 'loginEmail') {
    const email = String(payload.email || '').trim().toLowerCase();
    const password = String(payload.password || '');
    const user = users.find(u => String(u.Email).toLowerCase() === email && u.Provider === 'email');
    if (!user || hashPassword(password, user.Salt) !== user.PasswordHash) throw new Error('Email atau password salah');
    return {
      status: 'success', isNew: false,
      token: sessionToken_(user.UserID, user.Email, user.SpaceID),
      user: { email: user.Email, nama: user.Nama, spaceId: user.SpaceID, role: user.Role }
    };
  }

  const session = verifyToken(payload.token);
  if (!session) throw new Error('Sesi tidak valid, silakan login ulang');

  if (action === 'invitePartner') {
    const partnerEmail = String(payload.partnerEmail || '').trim().toLowerCase();
    const rows = spacesSh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(session.spaceId)) {
        spacesSh.getRange(i + 1, 4).setValue(partnerEmail);
        spacesSh.getRange(i + 1, 5).setValue(partnerEmail ? 'invited' : 'none');
        break;
      }
    }
    return { status: 'success', message: 'Email pasangan tersimpan' };
  }

  if (action === 'joinPartnerSpace') {
    const inviteCode = String(payload.inviteCode || '').trim().toUpperCase();
    const target = sheetToObjects('Spaces').find(s => String(s.InviteCode).toUpperCase() === inviteCode);
    if (!target) throw new Error('Kode undangan pasangan tidak ditemukan');
    const userRows = usersSh.getDataRange().getValues();
    for (let i = 1; i < userRows.length; i++) {
      if (String(userRows[i][0]) === String(session.userId)) {
        usersSh.getRange(i + 1, 7).setValue(target.SpaceID);
        usersSh.getRange(i + 1, 8).setValue('partner');
        break;
      }
    }
    const spaceRows = spacesSh.getDataRange().getValues();
    for (let i = 1; i < spaceRows.length; i++) {
      if (String(spaceRows[i][0]) === String(target.SpaceID)) {
        spacesSh.getRange(i + 1, 4).setValue(session.email);
        spacesSh.getRange(i + 1, 5).setValue('linked');
        break;
      }
    }
    return { status: 'success', token: sessionToken_(session.userId, session.email, target.SpaceID), spaceId: target.SpaceID };
  }

  throw new Error('Aksi autentikasi tidak dikenal');
}

// ---------- Data ruang ----------

function getSpaceDataResponse(token) {
  const session = verifyToken(token);
  if (!session) return { status: 'unauthorized', message: 'Silakan login terlebih dahulu' };
  backfillInviteCodes_(session.spaceId);
  claimOrphanRows_(session.spaceId);

  const bySpace = name => sheetToObjects(name).filter(r => String(r.SpaceID) === String(session.spaceId));
  const space = sheetToObjects('Spaces').find(s => String(s.SpaceID) === String(session.spaceId)) || null;
  const user = sheetToObjects('Users').find(u => String(u.UserID) === String(session.userId));

  return {
    status: 'success',
    user: user ? { email: user.Email, nama: user.Nama, role: user.Role, spaceId: user.SpaceID } : null,
    space: space ? { spaceId: space.SpaceID, inviteCode: space.InviteCode, partnerEmail: space.PartnerEmail, partnerStatus: space.PartnerStatus } : null,
    pengaturan: bySpace('Pengaturan').map(p => Object.assign({}, p, { Value: p.Value === '' ? '' : fmtVal_(p.Value) })),
    tabungan: bySpace('Tabungan'),
    budget: bySpace('Budget'),
    seserahan: bySpace('Seserahan'),
    vendor: bySpace('Vendor'),
    tamu: bySpace('Tamu'),
    kua: bySpace('KUA')
  };
}

// ---------- Route POST ----------

function processPostPayload(payload) {
  setupDatabase();
  const { action, sheet, data, id, token } = payload || {};
  if (!action) throw new Error('Action tidak ditemukan');
  if (action === 'rsvp') return submitRsvp_(payload);
  if (AUTH_ACTIONS.indexOf(action) !== -1) return handleAuthAction(payload);

  const session = verifyToken(token);
  if (!session) throw new Error('Sesi berakhir, silakan login kembali');

  if (action === 'uploadFile') {
    return JSON.parse(uploadFile(JSON.stringify({
      token: token,
      data: payload.data,
      name: payload.name,
      mime: payload.mime
    })));
  }
  if (action === 'regenKode') return regenKode_(session.spaceId, id);
  if (action === 'setSlug') {
    return { status: 'success', slug: setSlug_(session.spaceId, data && data.slug) };
  }
  if (action === 'updateSetting') {
    if (data.Key === 'slug_undangan') throw new Error('Gunakan setSlug untuk mengubah slug');
    upsertSetting(session.spaceId, data.Key, data.Value);
    return { status: 'success' };
  }
  if (action === 'updateSettingsBatch') {
    (data || []).forEach(item => {
      if (item.Key === 'slug_undangan') return;
      upsertSetting(session.spaceId, item.Key, item.Value);
    });
    return { status: 'success' };
  }

  if (!sheet) throw new Error('Sheet tidak ditemukan');
  const targetSheet = getDb_().getSheetByName(sheet);
  if (!targetSheet) throw new Error('Sheet tidak ditemukan: ' + sheet);

  const headers = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn()).getValues()[0];
  const spaceIdx = headers.indexOf('SpaceID');
  const cleanData = Object.assign({}, data || {});
  MONEY_FIELDS.forEach(k => { if (cleanData[k] !== undefined) cleanData[k] = sanitizeMoney(cleanData[k]); });

  if (action === 'add') {
    cleanData.ID = cleanData.ID || (sheet.substring(0, 2).toUpperCase() + '-' + Date.now());
    cleanData.SpaceID = session.spaceId;
    if (sheet === 'Tamu') {
      cleanData.KodeUndangan = genInviteCode_();
      if (cleanData.NoWA) cleanData.NoWA = "'" + normalizeWA_(cleanData.NoWA);
    }
    targetSheet.appendRow(headers.map(h => cleanData[h] !== undefined ? cleanData[h] : ''));
  } else if (action === 'update') {
    const rows = targetSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id) && String(rows[i][spaceIdx]) === String(session.spaceId)) {
        cleanData.SpaceID = session.spaceId;
        if (sheet === 'Tamu' && cleanData.NoWA) cleanData.NoWA = "'" + normalizeWA_(cleanData.NoWA);
        const updated = headers.map((h, idx) => cleanData[h] !== undefined ? cleanData[h] : rows[i][idx]);
        targetSheet.getRange(i + 1, 1, 1, headers.length).setValues([updated]);
        break;
      }
    }
  } else if (action === 'delete') {
    const rows = targetSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === String(id) && String(rows[i][spaceIdx]) === String(session.spaceId)) {
        targetSheet.deleteRow(i + 1);
        break;
      }
    }
  }
  return { status: 'success' };
}

function gasFetchSpaceData(token) {
  let result;
  try {
    setupDatabase();
    result = getSpaceDataResponse(token) || { status: 'error', message: 'Data kosong dari server' };
  } catch (err) {
    result = { status: 'error', message: 'Gagal memuat data: ' + (err.message || String(err)) };
  }
  return JSON.stringify(result);
}

function gasPostPayload(payloadJson) {
  let result;
  try {
    const payload = typeof payloadJson === 'string' ? JSON.parse(payloadJson) : payloadJson;
    result = processPostPayload(payload) || { status: 'error', message: 'Respons kosong dari server' };
  } catch (err) {
    result = { status: 'error', message: err.message || String(err) };
  }
  return JSON.stringify(result);
}

function doGet(e) {
  setupDatabase();
  const p = (e && e.parameter) ? e.parameter : {};
  const execUrl = ScriptApp.getService().getUrl() || '';
  // Ambil kode tamu dari ?t=, ?undangan=, atau ?kode= (aman untuk format lama ?t=KODE/nama maupun format baru ?t=KODE&nama=...)
  const rawCode = String(p.undangan || p.t || p.kode || '').split('/')[0];
  const code = rawCode.replace(/[^A-Za-z0-9]/g, '');
  const slug = normalizeSlug_(String(p.u || '').replace(/[^a-z0-9-]/gi, ''));
  const isInvitation = !!(code || slug);

  // Diagnosa: buka ...exec?diag=1&t=KODE untuk melihat sheet mana yang dipakai deployment ini
  if (p.diag === '1') {
    const info = { codeReceived: code, codeLength: code.length, activeSpreadsheet: null, usedSpreadsheetId: null, usedSpreadsheetName: null, tamuRows: null, codeFound: null, error: null };
    try {
      const active = SpreadsheetApp.getActiveSpreadsheet();
      info.activeSpreadsheet = active ? active.getName() : null;
      const db = getDb_();
      info.usedSpreadsheetId = db.getId();
      info.usedSpreadsheetName = db.getName();
      const rows = sheetToObjects('Tamu');
      info.tamuRows = rows.length;
      info.codeFound = rows.some(t => String(t.KodeUndangan).toUpperCase() === code.toUpperCase());
    } catch (err) {
      info.error = err.message || String(err);
    }
    return json_(info);
  }

  if (p.api === '1' || p.format === 'json') {
    return json_(isInvitation ? getInvitationPublic(code, slug) : getSpaceDataResponse(p.token));
  }

  const out = HtmlService.createHtmlOutputFromFile(isInvitation ? 'undangan' : 'index')
    .setTitle(isInvitation ? 'Undangan Pernikahan' : 'WeddingPlan — Tabungan & Persiapan Nikah')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  out.append(`<script>window.__GAS_EXEC_URL__=${JSON.stringify(execUrl)};window.__UNDANGAN_CODE__=${JSON.stringify(code)};window.__UNDANGAN_SLUG__=${JSON.stringify(slug)};</script>`);
  return out;
}

function doPost(e) {
  try {
    return json_(processPostPayload(JSON.parse(e.postData.contents)));
  } catch (err) {
    return json_({ status: 'error', message: err.message || String(err) });
  }
}

// ---------- Perbaikan data lama ----------
// Jalankan SEKALI dari editor Apps Script (pilih fungsi ini lalu klik Run).
// Mengisi kolom SpaceID yang kosong pada data yang diisi langsung di sheet,
// sehingga data tersebut tampil di akun email yang diisi.
function adoptRowsForEmail() {
  const EMAIL = 'ISI_EMAIL_AKUN@gmail.com'; // <- ganti dengan email akun kamu
  const user = sheetToObjects('Users').find(u => String(u.Email).toLowerCase() === EMAIL.toLowerCase());
  if (!user) throw new Error('Akun dengan email itu tidak ditemukan di sheet Users');
  const spaceId = String(user.SpaceID);
  const ss = getDb_();
  const sheets = ['Pengaturan', 'Tabungan', 'Budget', 'Seserahan', 'Vendor', 'Tamu', 'KUA'];
  let total = 0;
  sheets.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const col = headers.indexOf('SpaceID');
    if (col === -1) return;
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
    data.forEach((row, i) => {
      if (!String(row[col]).trim() && String(row[0]).trim() !== '') {
        sh.getRange(i + 2, col + 1).setValue(spaceId);
        total++;
      }
    });
  });
  Logger.log('Baris diperbaiki: ' + total + ' | SpaceID: ' + spaceId);
}

// Data yang diisi langsung di sheet (tanpa SpaceID) dikaitkan ke ruang akun yang login.
function claimOrphanRows_(spaceId) {
  const ss = getDb_();
  ['Pengaturan', 'Tabungan', 'Budget', 'Seserahan', 'Vendor', 'Tamu', 'KUA'].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return;
    const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const col = headers.indexOf('SpaceID');
    if (col === -1) return;
    const data = sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getValues();
    data.forEach((row, i) => {
      if (!String(row[col]).trim() && String(row[0]).trim() !== '') {
        sh.getRange(i + 2, col + 1).setValue(spaceId);
      }
    });
  });
}

// Jalankan fungsi ini dari editor (pilih testSetup lalu Run) untuk memastikan database siap.
// Hasilnya tercatat di Execution log.
function testSetup() {
  try {
    const props = PropertiesService.getScriptProperties();
    props.deleteProperty('SCHEMA_V');
    setupDatabase();
    Logger.log('OK: database siap di ' + getDb_().getName());
  } catch (err) {
    Logger.log('GAGAL: ' + (err.message || err));
    throw err;
  }
}

// Folder tujuan tetap: File Galery milik pengguna.
const UPLOAD_FOLDER_ID = '1vqxA9EEDSeqYXCtlT5zPpYjNTCe-RbGK';

// Jalankan SEKALI dari editor Apps Script untuk meminta izin akses folder Google Drive.
// Akun yang menjalankan script harus memiliki akses Editor ke folder tujuan.
function authorizeDriveAccess() {
  const folder = DriveApp.getFolderById(UPLOAD_FOLDER_ID);
  Logger.log('Akses Google Drive berhasil. Folder tujuan: ' + folder.getName());
  return 'Otorisasi berhasil. Upload akan disimpan di folder ' + folder.getName();
}

// ---------- Upload file (foto & musik) ke Google Drive ----------
// Hasil berupa JSON teks. Dipanggil dari index.html lewat google.script.run.
function uploadFile(payloadJson) {
  let result;
  try {
    const p = JSON.parse(payloadJson);
    if (!verifyToken(p.token)) throw new Error('Sesi berakhir, silakan login kembali');
    if (!p.data || p.data.length > 12000000) throw new Error('File terlalu besar, maksimal sekitar 8 MB');
    const folder = getUploadFolder_();
    const safeName = String(p.name || 'file').replace(/[^\w.\- ]/g, '_');
    // Browser kadang mengirim tipe kosong untuk audio (mis. .m4a, .flac): tebak dari ekstensi nama file
    const mime = p.mime || guessMime_(safeName);
    const blob = Utilities.newBlob(Utilities.base64Decode(p.data), mime, safeName);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const isAudio = /^(audio|video)\//.test(mime);
    const url = isAudio
      ? 'https://drive.usercontent.google.com/download?id=' + file.getId() + '&export=download&confirm=t'
      : 'https://lh3.googleusercontent.com/d/' + file.getId();
    result = { status: 'success', url: url };
  } catch (err) {
    result = { status: 'error', message: err.message || String(err) };
  }
  return JSON.stringify(result);
}

function guessMime_(name) {
  const ext = String(name || '').split('.').pop().toLowerCase();
  const map = { mp3: 'audio/mpeg', m4a: 'audio/mp4', aac: 'audio/aac', wav: 'audio/wav', ogg: 'audio/ogg', oga: 'audio/ogg', flac: 'audio/flac', mp4: 'video/mp4', webm: 'video/webm', mov: 'video/quicktime', jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', webp: 'image/webp', gif: 'image/gif' };
  return map[ext] || 'application/octet-stream';
}

function getUploadFolder_() {
  // Jangan membuat folder baru: semua upload harus masuk ke File Galery.
  try {
    return DriveApp.getFolderById(UPLOAD_FOLDER_ID);
  } catch (err) {
    throw new Error('Akses Google Drive belum diizinkan untuk deployment ini. Jalankan authorizeDriveAccess dari editor Apps Script, lalu deploy ulang sebagai versi baru (Execute as: Me). Detail: ' + (err.message || err));
  }
}

// ---------- RSVP (konfirmasi kehadiran tamu, tanpa login) ----------
function submitRsvp_(p) {
  const code = String(p.code || '').trim().toUpperCase();
  if (!code) return { status: 'error', message: 'Kode undangan tidak ditemukan' };
  const status = ['Hadir', 'Tidak Hadir', 'Belum Tahu'].indexOf(p.status) !== -1 ? p.status : 'Belum Tahu';
  const sh = getDb_().getSheetByName('Tamu');
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const idx = h => headers.indexOf(h);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][idx('KodeUndangan')]).toUpperCase() === code) {
      const pax = Number(rows[i][idx('Pax')]) || 1;
      const jml = status === 'Hadir' ? Math.min(Math.max(1, Math.round(Number(p.jumlah) || 1)), pax) : 0;
      sh.getRange(i + 1, idx('StatusRSVP') + 1).setValue(status);
      sh.getRange(i + 1, idx('JumlahHadir') + 1).setValue(jml);
      sh.getRange(i + 1, idx('UcapanRSVP') + 1).setValue(String(p.ucapan || '').slice(0, 300));
      sh.getRange(i + 1, idx('WaktuRSVP') + 1).setValue(new Date().toISOString());
      return { status: 'success', rsvp: status, jumlah: jml, message: 'Terima kasih, konfirmasi kehadiran sudah kami terima.' };
    }
  }
  return { status: 'error', message: 'Undangan tidak ditemukan' };
}

// ---------- Admin: ganti link satu tamu (kode lama tidak berlaku lagi) ----------
function regenKode_(spaceId, id) {
  const sh = getDb_().getSheetByName('Tamu');
  const headers = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  const cCode = headers.indexOf('KodeUndangan');
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]) === String(id) && String(rows[i][headers.indexOf('SpaceID')]) === String(spaceId)) {
      const kode = genInviteCode_();
      sh.getRange(i + 1, cCode + 1).setValue(kode);
      return { status: 'success', kode: kode, message: 'Link tamu sudah diganti' };
    }
  }
  return { status: 'error', message: 'Tamu tidak ditemukan' };
}

// Ucapan & doa dari semua tamu di ruang ini (hanya nama, status, dan ucapan; tanpa kode atau nomor)
function ucapanListFor_(spaceId) {
  return sheetToObjects('Tamu')
    .filter(t => String(t.SpaceID) === String(spaceId) && String(t.UcapanRSVP || '').trim() !== '')
    .map(t => {
      const w = t.WaktuRSVP ? new Date(t.WaktuRSVP) : null;
      return {
        nama: String(t.NamaTamu || ''),
        status: String(t.StatusRSVP || ''),
        ucapan: String(t.UcapanRSVP),
        waktu: w && !isNaN(w.getTime()) ? w.getTime() : 0
      };
    })
    .sort((a, b) => b.waktu - a.waktu)
    .slice(0, 60);
}
// ---------- Tes undangan dari editor (tanpa Vercel, tanpa deploy) ----------
// Ganti KODE dengan kode tamu yang ingin dicek, lalu pilih testInvitation → Run.
// Hasil lengkap ada di Execution log.
function testInvitation() {
  const KODE = 'A3728C02E1'; // kode tamu yang ada di spreadsheet Tabungan
  const hasil = getInvitationPublic(KODE, '');
  Logger.log('HASIL: ' + JSON.stringify(hasil));
  Logger.log('Spreadsheet yang dibaca: ' + getDb_().getName() + ' (' + getDb_().getId() + ')');
  const rows = sheetToObjects('Tamu');
  Logger.log('Jumlah baris Tamu: ' + rows.length);
  Logger.log('Kode tamu yang ada: ' + rows.map(t => String(t.KodeUndangan)).join(', '));
  const tgl = sheetToObjects('Pengaturan').filter(p => p.Key === 'tanggal_nikah' || p.Key === 'tanggal_akad');
  Logger.log('Pengaturan tanggal: ' + JSON.stringify(tgl.map(p => ({ key: p.Key, value: String(p.Value), spaceId: String(p.SpaceID) }))));
}