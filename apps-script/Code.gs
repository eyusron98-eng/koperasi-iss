// =============================================
// KOPERASI ISS - SISTEM MANAJEMEN BAHAN DAPUR
// Google Apps Script Backend (Code.gs)
// Pengamanan: hash bergaram, sesi bertoken, batas login, RBAC server
// =============================================

const PW_PREFIX_ = 'h1$';
const PW_ROUNDS_ = 300;
const PW_MIN_ = 6;
const SESI_MAX_HARI_ = 30;
const SESI_CACHE_TTL_ = 600;       // 10 menit
const LOGIN_MAX_GAGAL_ = 5;
const LOGIN_BLOKIR_DETIK_ = 600;   // 10 menit
const SESI_ERR_ = 'Sesi tidak valid atau kedaluwarsa. Silakan masuk ulang.';
const ROLE_VALID_ = ['admin', 'operator', 'staf_beli', 'staf_kirim', 'ceo', 'sekretaris'];
const ROLE_KELOLA_OP_ = ['staf_beli', 'staf_kirim'];

function response(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function getSheet(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }

function ensureSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  if (sheet.getLastRow() === 0 && headers && headers.length) sheet.appendRow(headers);
  return sheet;
}

function fmtDate_(d) {   // JS murni — tanpa panggilan Utilities (jauh lebih cepat)
  const y = d.getFullYear(), m = d.getMonth() + 1, dd = d.getDate();
  return y + '-' + (m < 10 ? '0' : '') + m + '-' + (dd < 10 ? '0' : '') + dd;
}

function sheetToObjects(sheet) {
  if (!sheet || sheet.getLastRow() <= 1) return [];
  const data = sheet.getDataRange().getValues(), headers = data[0], out = [];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    let empty = true;
    for (let c = 0; c < row.length; c++) { const v = row[c]; if (v !== '' && v !== null && v !== undefined) { empty = false; break; } }
    if (empty) continue;
    const obj = {};
    for (let c = 0; c < headers.length; c++) {
      let val = row[c];
      if (val instanceof Date) val = fmtDate_(val);
      obj[headers[c]] = val === '' ? '' : val;
    }
    out.push(obj);
  }
  return out;
}

function findRowIndex(sheet, colName, value) {
  if (!sheet || sheet.getLastRow() <= 1) return -1;
  const data = sheet.getDataRange().getValues(), headers = data[0], ci = headers.indexOf(colName);
  if (ci < 0) return -1;
  for (let i = 1; i < data.length; i++) { if (String(data[i][ci]) === String(value)) return i + 1; }
  return -1;
}

function updateCell(sheet, rowNum, colName, value) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const ci = headers.indexOf(colName) + 1;
  if (ci > 0) sheet.getRange(rowNum, ci).setValue(value);
}

// =============================================
// KATA SANDI — HASH BERGARAM (mengikuti pola mbg-keuangan)
// Format tersimpan: h1$<garam>$<hash-base64-websafe>
// =============================================
function pwDigest_(salt, password) {
  const saltBytes = Utilities.newBlob(String(salt)).getBytes();
  let d = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    saltBytes.concat(Utilities.newBlob(String(password)).getBytes())
  );
  for (let i = 1; i < PW_ROUNDS_; i++) {
    d = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, d.concat(saltBytes));
  }
  return Utilities.base64EncodeWebSafe(d);
}

function pwMake_(password) {
  const salt = Utilities.getUuid().replace(/-/g, '');
  return PW_PREFIX_ + salt + '$' + pwDigest_(salt, password);
}

function pwIsHashed_(stored) {
  return String(stored || '').indexOf(PW_PREFIX_) === 0;
}

function pwEqual_(a, b) {   // perbandingan waktu-konstan
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  const len = Math.max(a.length, b.length);
  for (let i = 0; i < len; i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

function pwCheck_(stored, password) {
  stored = String(stored || '');
  if (!stored) return false;
  if (pwIsHashed_(stored)) {
    const parts = stored.split('$');
    if (parts.length !== 3) return false;
    return pwEqual_(pwDigest_(parts[1], password), parts[2]);
  }
  // Kompatibilitas sementara untuk baris lama sebelum migrasi; otomatis di-hash saat login berhasil
  return pwEqual_(stored, String(password));
}

function pwValid_(password) {
  return String(password || '').length >= PW_MIN_;
}

// =============================================
// INISIALISASI & MIGRASI (hanya dijalankan manual di editor Apps Script)
// =============================================
function inisialisasi() {
  const config = {
    orders:      ['id', 'dapur_id', 'tanggal_order', 'tanggal_kirim', 'status', 'created_at'],
    order_items: ['id', 'order_id', 'nama_bahan', 'qty', 'satuan', 'harga_jual', 'harga_beli'],
    tugas_beli:  ['id', 'tanggal', 'staf_id', 'nama_bahan', 'qty', 'satuan', 'harga_beli', 'status'],
    pengiriman:  ['id', 'order_id', 'dapur_id', 'tanggal', 'status', 'foto_ceklis', 'foto_penerima', 'catatan'],
    kerugian:    ['id', 'tanggal', 'nama_bahan', 'qty', 'satuan', 'biaya', 'keterangan', 'created_at'],
    users:       ['id', 'username', 'password', 'role', 'name'],
    sessions:    ['token', 'user_id', 'created_at'],
  };
  for (const [name, headers] of Object.entries(config)) {
    ensureSheet_(name, headers);
  }
  // Migrasi kolom pengiriman format lama bila masih ada
  const ps = getSheet('pengiriman');
  if (ps && ps.getLastRow() >= 1) {
    const h = ps.getRange(1, 1, 1, ps.getLastColumn()).getValues()[0];
    if (h.indexOf('foto_ceklis') === -1 && h.indexOf('foto_url') >= 0) {
      const fi = h.indexOf('foto_url');
      ps.getRange(1, fi + 1).setValue('foto_ceklis');
      ps.insertColumnAfter(fi + 1);
      ps.getRange(1, fi + 2).setValue('foto_penerima');
    }
  }
  // Tidak membuat akun atau kata sandi bawaan di kode.
  // Jalankan buatAdminAwal(username, password, name) secara manual di editor bila sheet users kosong.
  return 'Inisialisasi struktur sheet berhasil. Buat akun admin awal secara manual lewat buatAdminAwal().';
}

// Jalankan secara manual dari editor Apps Script untuk membuat akun admin pertama pada sheet baru.
function buatAdminAwal(username, password, name) {
  const u = String(username || '').trim().toLowerCase();
  const p = String(password || '');
  const n = String(name || 'Admin Koperasi').trim();
  if (!u || !pwValid_(p)) {
    throw new Error('Username wajib diisi dan kata sandi minimal ' + PW_MIN_ + ' karakter.');
  }
  const sheet = ensureSheet_('users', ['id', 'username', 'password', 'role', 'name']);
  const existing = sheetToObjects(sheet);
  if (existing.find(x => String(x.username).trim().toLowerCase() === u)) {
    throw new Error('Username sudah terdaftar.');
  }
  const id = 'u-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  sheet.appendRow([id, u, pwMake_(p), 'admin', n]);
  clearCache_();
  Logger.log('Akun admin awal dibuat untuk username: ' + u);
  return { success: true, id: id, username: u };
}

// Jalankan SEKALI dari editor Apps Script (setelah menyalin cadangan sheet). Aman diulang.
function migrasiHashPassword() {
  const sheet = getSheet('users');
  if (!sheet || sheet.getLastRow() <= 1) return 'Sheet users kosong atau tidak ditemukan.';
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const iUser = headers.indexOf('username');
  const iPass = headers.indexOf('password');
  if (iUser < 0 || iPass < 0) throw new Error('Kolom username/password tidak ditemukan di sheet users.');
  let diubah = 0, sudah = 0;
  const pendek = [];
  for (let i = 1; i < data.length; i++) {
    const pw = String(data[i][iPass] || '');
    if (!pw) continue;
    if (pwIsHashed_(pw)) { sudah++; continue; }
    if (pw.length < PW_MIN_) pendek.push(String(data[i][iUser] || 'baris-' + (i + 1)));
    sheet.getRange(i + 1, iPass + 1).setValue(pwMake_(pw));
    diubah++;
  }
  clearCache_();
  const msg = 'Migrasi selesai. Di-hash: ' + diubah + ', sudah ter-hash: ' + sudah +
    (pendek.length ? '. Segera ganti sandi pendek untuk akun: ' + pendek.join(', ') : '.');
  Logger.log(msg);
  return msg;
}

function bersihkanBarisKosong() {
  const sheet = getSheet('tugas_beli');
  if (!sheet) return 'Sheet tidak ditemukan';
  const data = sheet.getDataRange().getValues();
  let del = 0;
  for (let i = data.length - 1; i >= 1; i--) {
    if (!data[i][0] && !data[i][1] && !data[i][3]) { sheet.deleteRow(i + 1); del++; }
  }
  return 'Berhasil menghapus ' + del + ' baris kosong';
}

// =============================================
// SESI & OTORISASI SERVER
// =============================================
function sessionsSheet_() {
  return ensureSheet_('sessions', ['token', 'user_id', 'created_at']);
}

function revokeSession_(token) {
  const tok = String(token || '').trim();
  if (!tok) return;
  try {
    const sh = sessionsSheet_();
    const d = sh.getDataRange().getValues();
    for (let i = d.length - 1; i >= 1; i--) {
      if (String(d[i][0]) === tok) sh.deleteRow(i + 1);
    }
    CacheService.getScriptCache().remove('sesi_' + tok);
  } catch (e) {}
}

function revokeUserSessions_(userId, exceptToken) {
  const uid = String(userId || '').trim();
  if (!uid) return;
  try {
    const sh = sessionsSheet_();
    const d = sh.getDataRange().getValues();
    const keys = [];
    for (let i = d.length - 1; i >= 1; i--) {
      if (String(d[i][1]) === uid && String(d[i][0]) !== String(exceptToken || '')) {
        keys.push('sesi_' + d[i][0]);
        sh.deleteRow(i + 1);
      }
    }
    if (keys.length) CacheService.getScriptCache().removeAll(keys);
  } catch (e) {}
}

function authUser_(token) {
  const tok = String(token || '').trim();
  if (!tok) return null;
  const cache = CacheService.getScriptCache();
  try {
    const cached = cache.get('sesi_' + tok);
    if (cached) {
      const parsed = JSON.parse(cached);
      if (parsed && parsed.id && parsed.role) return parsed;
    }
  } catch (e) {}

  let userId = null, createdAt = null;
  const sh = getSheet('sessions');
  if (!sh || sh.getLastRow() <= 1) return null;
  for (let coba = 0; coba < 2 && !userId; coba++) {
    if (coba) Utilities.sleep(500);
    const sesi = sh.getDataRange().getValues();
    for (let i = sesi.length - 1; i >= 1; i--) {
      if (String(sesi[i][0]) === tok) { userId = String(sesi[i][1]); createdAt = sesi[i][2]; break; }
    }
  }
  if (!userId) return null;

  const createdMs = createdAt instanceof Date ? createdAt.getTime() : Date.parse(String(createdAt || ''));
  if (!isNaN(createdMs) && (Date.now() - createdMs) > SESI_MAX_HARI_ * 86400000) {
    revokeSession_(tok);
    return null;
  }

  const users = sheetToObjects(getSheet('users'));
  const found = users.find(u => String(u.id) === userId);
  if (!found) return null;
  if (found.aktif !== undefined && String(found.aktif).toUpperCase() === 'TIDAK') return null;

  const me = {
    id: String(found.id),
    username: String(found.username).trim(),
    name: String(found.name || ''),
    role: String(found.role || '').trim().toLowerCase(),
  };
  try { cache.put('sesi_' + tok, JSON.stringify(me), SESI_CACHE_TTL_); } catch (e) {}
  return me;
}

function requireRole_(me, allowed) {
  if (!me || allowed.indexOf(me.role) < 0) {
    return response({ success: false, forbidden: true, error: 'Anda tidak memiliki izin untuk aksi ini.' });
  }
  return null;
}

function handleLogin_(data) {
  const username = String(data.username || '').trim().toLowerCase();
  const password = String(data.password || '');
  if (!username || !password) {
    return response({ success: false, message: 'Username dan kata sandi wajib diisi.' });
  }

  const cache = CacheService.getScriptCache();
  const gKey = 'gagal_' + username;
  const gagal = parseInt(cache.get(gKey) || '0', 10);
  if (gagal >= LOGIN_MAX_GAGAL_) {
    return response({ success: false, message: 'Terlalu banyak percobaan gagal. Coba lagi dalam 10 menit.' });
  }

  const sheet = getSheet('users');
  if (!sheet || sheet.getLastRow() <= 1) {
    return response({ success: false, message: 'Data pengguna belum tersedia.' });
  }
  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const iId = headers.indexOf('id');
  const iUser = headers.indexOf('username');
  const iPass = headers.indexOf('password');
  const iRole = headers.indexOf('role');
  const iName = headers.indexOf('name');
  const iAktif = headers.indexOf('aktif');

  for (let i = 1; i < rows.length; i++) {
    const row = rows[i];
    const rowUser = String(row[iUser] || '').trim().toLowerCase();
    if (rowUser === username && pwCheck_(row[iPass], password)) {
      if (iAktif >= 0 && String(row[iAktif]).toUpperCase() === 'TIDAK') {
        return response({ success: false, message: 'Akun tidak aktif.' });
      }
      cache.remove(gKey);
      // Upgrade otomatis dari teks biasa ke hash bergaram bila belum di-hash
      if (!pwIsHashed_(row[iPass])) {
        try { sheet.getRange(i + 1, iPass + 1).setValue(pwMake_(password)); } catch (e) {}
      }
      const token = Utilities.getUuid();
      const me = {
        id: String(row[iId]),
        username: String(row[iUser]).trim(),
        name: String(row[iName] || ''),
        role: String(row[iRole] || '').trim().toLowerCase(),
      };
      const shSesi = sessionsSheet_();
      shSesi.appendRow([token, me.id, new Date().toISOString()]);
      SpreadsheetApp.flush();
      try { cache.put('sesi_' + token, JSON.stringify(me), SESI_CACHE_TTL_); } catch (e) {}
      return response({
        success: true,
        token: token,
        user: { id: me.id, u: me.username, username: me.username, name: me.name, role: me.role },
      });
    }
  }

  cache.put(gKey, String(gagal + 1), LOGIN_BLOKIR_DETIK_);
  return response({ success: false, message: 'Username atau kata sandi salah.' });
}

// =============================================
// HELPER BATCH (cepat)
// =============================================
function appendRows_(sheet, rows) {
  if (!rows || !rows.length) return;
  const start = sheet.getLastRow() + 1;
  sheet.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}

function patchItems_(sheet, items) {
  if (!items || !items.length) return;
  const last = sheet.getLastRow(); if (last < 2) return;
  const H = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const iId = H.indexOf('id'), iQty = H.indexOf('qty'), iHj = H.indexOf('harga_jual'), iHb = H.indexOf('harga_beli');
  if (iId < 0) return;
  const c0 = Math.min(iQty, iHj, iHb), c1 = Math.max(iQty, iHj, iHb);
  const ids = sheet.getRange(2, iId + 1, last - 1, 1).getValues();
  const pos = {};
  for (let i = 0; i < ids.length; i++) pos[String(ids[i][0])] = i + 2;
  let minR = Infinity, maxR = -Infinity;
  const want = {};
  items.forEach(it => {
    const r = pos[String(it.id)];
    if (r === undefined) return;
    want[r] = it; if (r < minR) minR = r; if (r > maxR) maxR = r;
  });
  if (maxR < 0) return;
  const rng = sheet.getRange(minR, c0 + 1, maxR - minR + 1, c1 - c0 + 1);
  const blk = rng.getValues();
  let changed = false;
  for (const rs in want) {
    const r = Number(rs), it = want[r], row = blk[r - minR];
    if (it.qty        !== undefined) { row[iQty - c0] = it.qty;        changed = true; }
    if (it.harga_jual !== undefined) { row[iHj - c0] = it.harga_jual;  changed = true; }
    if (it.harga_beli !== undefined) { row[iHb - c0] = it.harga_beli;  changed = true; }
  }
  if (changed) rng.setValues(blk);
}

// =============================================
// CACHE SERVER
// =============================================
const CACHE_TTL_ = 600;
const CHUNK_ = 80000;
const CACHE_MAX_CHUNK_ = 25;

function cacheVer_() {
  try {
    const c = CacheService.getScriptCache();
    let v = c.get('VER');
    if (!v) { v = String(Date.now()); c.put('VER', v, 21600); }
    return v;
  } catch (e) { return '0'; }
}
function cachePut_(name, json) {
  try {
    const n = Math.ceil(json.length / CHUNK_);
    if (n > CACHE_MAX_CHUNK_) return;
    const base = 'C' + cacheVer_() + '_' + name;
    const map = {};
    for (let i = 0; i < n; i++) map[base + '_' + i] = json.substr(i * CHUNK_, CHUNK_);
    map[base + '_N'] = String(n);
    CacheService.getScriptCache().putAll(map, CACHE_TTL_);
  } catch (e) {}
}
function cacheGet_(name) {
  try {
    const c = CacheService.getScriptCache();
    const base = 'C' + cacheVer_() + '_' + name;
    const n = Number(c.get(base + '_N'));
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(base + '_' + i);
    const got = c.getAll(keys);
    let out = '';
    for (let i = 0; i < n; i++) { const p = got[base + '_' + i]; if (p === undefined || p === null) return null; out += p; }
    return out;
  } catch (e) { return null; }
}
function clearCache_() {
  try { CacheService.getScriptCache().put('VER', String(Date.now()), 21600); } catch (e) {}
}

// =============================================
// FILTER TANGGAL & PENYARINGAN DATA PER PERAN
// =============================================
const TGL_RE_ = /^\d{4}-\d{2}-\d{2}$/;
function tgl_(v) { return String(v === null || v === undefined ? '' : v).slice(0, 10); }
function sejak_(v, dari) { const t = tgl_(v); return !TGL_RE_.test(t) || t >= dari; }
function antara_(v, dari, sampai) { const t = tgl_(v); return !TGL_RE_.test(t) || (t >= dari && t <= sampai); }
const STATUS_AKTIF_ = { draft: 1, pending_approval: 1, pending_kirim: 1 };

function filterAll_(p, dari) {
  const orders = p.orders.filter(o => STATUS_AKTIF_[o.status] || sejak_(o.tanggal_kirim, dari));
  const idOrder = {};
  orders.forEach(o => { idOrder[String(o.id)] = 1; });
  return {
    orders: orders,
    tugas: p.tugas.filter(t => sejak_(t.tanggal, dari)),
    pengiriman: p.pengiriman.filter(x => idOrder[String(x.order_id)] || sejak_(x.tanggal, dari)),
    users: p.users,
    kerugian: p.kerugian.filter(k => sejak_(k.tanggal, dari)),
  };
}

function userPublik_(u) { return { id: u.id, username: u.username, role: u.role, name: u.name }; }

function kerugianList_() {
  const ks = getSheet('kerugian');
  return ks ? sheetToObjects(ks).map(k => ({ ...k, qty: parseFloat(k.qty) || 0, biaya: parseFloat(k.biaya) || 0 })) : [];
}

function buildOrders_() {
  const orders = sheetToObjects(getSheet('orders'));
  const items  = sheetToObjects(getSheet('order_items'));
  const byOrder = {};
  items.forEach(it => {
    const k = String(it.order_id);
    (byOrder[k] = byOrder[k] || []).push({
      ...it,
      nama: it.nama_bahan || it.nama || '',
      qty: parseFloat(it.qty) || 0,
      harga_jual: parseFloat(it.harga_jual) || 0,
      harga_beli: parseFloat(it.harga_beli) || 0,
    });
  });
  return orders.map(o => ({ ...o, items: byOrder[String(o.id)] || [] }));
}

// Menyaring field sensitif (mis. harga_beli/margin) sesuai peran di server
function sanitizeOrdersForRole_(orders, role) {
  if (role === 'admin' || role === 'operator') return orders;
  if (role === 'ceo' || role === 'sekretaris') {
    return orders.filter(o => o.status === 'approved');
  }
  if (role === 'staf_kirim') {
    return orders.map(o => ({
      ...o,
      items: (o.items || []).map(it => ({
        id: it.id, order_id: it.order_id, nama: it.nama, nama_bahan: it.nama_bahan, qty: it.qty, satuan: it.satuan,
      })),
    }));
  }
  if (role === 'staf_beli') {
    return orders.map(o => ({
      ...o,
      items: (o.items || []).map(it => ({
        id: it.id, order_id: it.order_id, nama: it.nama, nama_bahan: it.nama_bahan, qty: it.qty, satuan: it.satuan, harga_jual: it.harga_jual,
      })),
    }));
  }
  return [];
}

function buildAllForRole_(me, dari) {
  const role = me.role;
  const ck = 'all_' + role + '_' + (dari || 'semua');
  const cached = cacheGet_(ck);
  if (cached) return cached;

  const orders = sanitizeOrdersForRole_(buildOrders_(), role);
  const tugas = (role === 'admin' || role === 'operator' || role === 'staf_beli')
    ? sheetToObjects(getSheet('tugas_beli')).map(t => ({ ...t, qty: parseFloat(t.qty) || 0, harga_beli: parseFloat(t.harga_beli) || 0 }))
    : [];
  const pengiriman = (role === 'admin' || role === 'operator' || role === 'staf_kirim')
    ? sheetToObjects(getSheet('pengiriman'))
    : [];
  const users = (role === 'admin' || role === 'operator' || role === 'staf_beli')
    ? sheetToObjects(getSheet('users')).map(userPublik_)
    : [];
  const kerugian = (role === 'admin' || role === 'operator' || role === 'ceo' || role === 'sekretaris')
    ? kerugianList_()
    : [];

  let payload = { orders: orders, tugas: tugas, pengiriman: pengiriman, users: users, kerugian: kerugian };
  if (dari) payload = filterAll_(payload, dari);
  const json = JSON.stringify(payload);
  cachePut_(ck, json);
  return json;
}

// =============================================
// PENGHUBUNG FAKTUR KE APPGIZI & REKONSILIASI BULANAN (TAHAP 5b)
// Aturan keras: buku Koperasi tetap terpisah. Payload ke AppGizi HANYA
// mengirim harga_jual dan nomor faktur (harga_beli & margin dilarang keras).
// =============================================
const DAPUR_KODE_MAP_ = {
  mekarsari: 'MKS',
  mks: 'MKS',
  cipaku2: 'CPK2',
  cpk2: 'CPK2',
  cipeujeuh2: 'CPJ2',
  cpj2: 'CPJ2',
  sukamukti: 'WGS',
  wangisagara: 'WGS',
  wgs: 'WGS',
};

function mapDapurKode_(dapurId) {
  const k = String(dapurId || '').trim().toLowerCase();
  return DAPUR_KODE_MAP_[k] || String(dapurId || '').trim().toUpperCase();
}

function formatNoFakturKoperasi_(dapurKode, tglIso, seq) {
  const cleanDate = String(tglIso || '').replace(/[^0-9]/g, '').slice(0, 8) || '00000000';
  const kode = String(dapurKode || 'SPPG').trim().toUpperCase();
  const num = String(Math.max(1, parseInt(seq, 10) || 1)).padStart(3, '0');
  return 'KOP-' + cleanDate + '-' + kode + '-' + num;
}

function ensureColumn_(sheet, colName) {
  const lastCol = Math.max(1, sheet.getLastColumn());
  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let idx = headers.indexOf(colName);
  if (idx === -1) {
    idx = lastCol;
    sheet.getRange(1, idx + 1).setValue(colName);
  }
  return idx;
}

/**
 * Menyusun payload nota draf untuk POST /api/integrasi/koperasi/nota-draf di AppGizi.
 * HANYA memuat hargaJual (tidak pernah menyertakan harga_beli ataupun margin).
 */
function buildAppGiziDraftPayload_(order, periodeKode, noFaktur) {
  const dapurKode = mapDapurKode_(order.dapur_id);
  const tglBelanja = tgl_(order.tanggal_kirim || order.tanggal_order);
  const items = (order.items || [])
    .filter(it => (Number(it.qty) || 0) > 0)
    .map(it => ({
      uraian: String(it.nama || it.nama_bahan || '').trim(),
      bahanKode: it.bahan_kode ? String(it.bahan_kode).trim().toUpperCase() : null,
      posBiayaKode: 'BB',
      qty: Number(it.qty) || 0,
      satuan: String(it.satuan || 'kg').trim(),
      hargaJual: Math.round(Number(it.harga_jual) || 0),
    }));
  return {
    noFaktur: String(noFaktur || '').trim(),
    dapurKode: dapurKode,
    periodeKode: String(periodeKode || '').trim(),
    tglBelanja: tglBelanja,
    pemasokKode: 'SUP-001',
    jenis: 'RUTIN',
    items: items,
  };
}

function getAppGiziBridgeConfig_() {
  const props = PropertiesService.getScriptProperties();
  const baseUrl = String(props.getProperty('APPGIZI_API_URL') || '').trim().replace(/\/+$/, '');
  const bridgeToken = String(props.getProperty('KOPERASI_BRIDGE_TOKEN') || '').trim();
  return { baseUrl: baseUrl, bridgeToken: bridgeToken };
}

function extractBaseNoFaktur_(noNota) {
  return String(noNota || '').trim().replace(/-K\d{2,}$/i, '').replace(/-\d{2}$/, '');
}

/**
 * Membandingkan total faktur Koperasi (harga jual) per dapur terhadap nota dapur dari AppGizi.
 */
function reconcileKoperasiOrdersWithAppGizi_(orders, appGiziNotas, bulan) {
  const map = {};
  (orders || []).forEach(o => {
    const status = String(o.status || '').toLowerCase();
    if (status === 'cancelled' || status === 'rejected' || status === 'draft') return;
    const tgl = tgl_(o.tanggal_kirim || o.tanggal_order);
    if (bulan && tgl.slice(0, 7) !== bulan) return;
    const dapurKode = mapDapurKode_(o.dapur_id);
    const noFaktur = String(o.no_faktur || o.id || '').trim();
    const totalJual = (o.items || []).reduce(
      (s, it) => s + Math.round((Number(it.qty) || 0) * Math.round(Number(it.harga_jual) || 0)),
      0
    );
    const key = dapurKode + '::' + noFaktur.toUpperCase();
    if (!map[key]) {
      map[key] = {
        noFaktur: noFaktur,
        dapurKode: dapurKode,
        totalFakturKoperasi: 0,
        totalNotaDapurFinal: 0,
        totalNotaDapurDraf: 0,
        hasKoperasi: false,
        hasDapur: false,
      };
    }
    map[key].totalFakturKoperasi += totalJual;
    map[key].hasKoperasi = true;
  });

  (appGiziNotas || []).forEach(n => {
    const dapurKode = mapDapurKode_(n.dapurKode || (n.dapur && n.dapur.kode) || '');
    const exactNo = String(n.noNota || '').trim();
    const baseNo = extractBaseNoFaktur_(exactNo);
    const exactKey = dapurKode + '::' + exactNo.toUpperCase();
    const baseKey = dapurKode + '::' + baseNo.toUpperCase();
    const key = map[exactKey] ? exactKey : baseKey;
    const chosenNo = map[exactKey] ? exactNo : baseNo;
    if (!map[key]) {
      map[key] = {
        noFaktur: chosenNo,
        dapurKode: dapurKode,
        totalFakturKoperasi: 0,
        totalNotaDapurFinal: 0,
        totalNotaDapurDraf: 0,
        hasKoperasi: false,
        hasDapur: false,
      };
    }
    if (String(n.status || '').toUpperCase() === 'DRAF') {
      map[key].totalNotaDapurDraf += Math.round(Number(n.total) || 0);
    } else {
      map[key].totalNotaDapurFinal += Math.round(Number(n.total) || 0);
    }
    map[key].hasDapur = true;
  });

  const items = [];
  const perDapurMap = {};
  let totalFakturKoperasi = 0, totalNotaDapurFinal = 0, totalNotaDapurDraf = 0;

  Object.keys(map).sort().forEach(key => {
    const e = map[key];
    const selisih = e.totalFakturKoperasi - e.totalNotaDapurFinal;
    let status = 'COCOK';
    if (e.hasKoperasi && !e.hasDapur) status = 'HANYA_DI_KOPERASI';
    else if (!e.hasKoperasi && e.hasDapur) status = 'HANYA_DI_DAPUR';
    else if (e.totalNotaDapurDraf > 0 && e.totalNotaDapurFinal === 0) status = 'BELUM_KONFIRMASI_DAPUR';
    else if (selisih !== 0 || e.totalNotaDapurDraf > 0) status = 'SELISIH_NOMINAL';

    items.push({
      noFaktur: e.noFaktur,
      dapurKode: e.dapurKode,
      totalFakturKoperasi: e.totalFakturKoperasi,
      totalNotaDapurFinal: e.totalNotaDapurFinal,
      totalNotaDapurDraf: e.totalNotaDapurDraf,
      selisih: selisih,
      status: status,
    });
    totalFakturKoperasi += e.totalFakturKoperasi;
    totalNotaDapurFinal += e.totalNotaDapurFinal;
    totalNotaDapurDraf += e.totalNotaDapurDraf;

    if (!perDapurMap[e.dapurKode]) {
      perDapurMap[e.dapurKode] = {
        dapurKode: e.dapurKode,
        totalFakturKoperasi: 0,
        totalNotaDapurFinal: 0,
        totalNotaDapurDraf: 0,
        selisih: 0,
      };
    }
    perDapurMap[e.dapurKode].totalFakturKoperasi += e.totalFakturKoperasi;
    perDapurMap[e.dapurKode].totalNotaDapurFinal += e.totalNotaDapurFinal;
    perDapurMap[e.dapurKode].totalNotaDapurDraf += e.totalNotaDapurDraf;
    perDapurMap[e.dapurKode].selisih =
      perDapurMap[e.dapurKode].totalFakturKoperasi - perDapurMap[e.dapurKode].totalNotaDapurFinal;
  });

  const daftarSelisih = items.filter(i => i.status !== 'COCOK');
  return {
    bulan: bulan || '',
    totalFakturKoperasi: totalFakturKoperasi,
    totalNotaDapurFinal: totalNotaDapurFinal,
    totalNotaDapurDraf: totalNotaDapurDraf,
    selisihTotal: totalFakturKoperasi - totalNotaDapurFinal,
    jumlahCocok: items.length - daftarSelisih.length,
    jumlahSelisih: daftarSelisih.length,
    perDapur: Object.keys(perDapurMap).sort().map(k => perDapurMap[k]),
    items: items,
    daftarSelisih: daftarSelisih,
  };
}

// =============================================
// GET HANDLER — tidak melayani login maupun data/token lewat URL
// =============================================
function doGet(e) {
  const action = (e && e.parameter && e.parameter.action) || '';
  if (action === 'ping') {
    return response({ success: true, ok: true, message: 'OK' });
  }
  return response({
    success: false,
    unauthorized: true,
    error: 'Akses lewat GET tidak diizinkan. Gunakan POST dengan sesi yang sah.',
  });
}

// =============================================
// POST HANDLER — seluruh aksi baca & tulis lewat body JSON
// =============================================
const READ_ACTIONS_ = {
  getAll: 1, getLaporan: 1, getUsers: 1, getOrders: 1, getTugasBeli: 1, getPengiriman: 1, getKerugian: 1,
};

function doPost(e) {
  let data;
  try {
    data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (parseErr) {
    return response({ success: false, error: 'Format permintaan tidak valid.' });
  }
  const action = String(data.action || '');
  if (!action) return response({ success: false, error: 'Action wajib diisi.' });

  // Login dan aksi baca tidak memerlukan write lock yang sama saat memvalidasi,
  // namun login & semua aksi tulis memakai LockService agar penulisan sheet aman.
  const needsLock = !READ_ACTIONS_[action];
  const lock = needsLock ? LockService.getScriptLock() : null;
  if (lock) {
    try {
      lock.waitLock(25000);
    } catch (lockErr) {
      return response({ success: false, error: 'Sedang ada penyimpanan lain. Coba lagi sebentar.' });
    }
  }

  try {
    if (action === 'login') {
      return handleLogin_(data);
    }

    // Semua aksi selain login WAJIB memiliki token sesi yang sah
    const me = authUser_(data.token);
    if (!me) {
      return response({ success: false, unauthorized: true, error: SESI_ERR_ });
    }

    switch (action) {
      // ---- SESI & AKUN ----
      case 'logout': {
        revokeSession_(data.token);
        return response({ success: true });
      }
      case 'changePassword': {
        const oldPw = String(data.oldPassword || '');
        const newPw = String(data.newPassword || '');
        if (!pwValid_(newPw)) return response({ success: false, error: 'Kata sandi baru minimal ' + PW_MIN_ + ' karakter.' });
        const sheet = getSheet('users');
        const rows = sheet.getDataRange().getValues();
        const headers = rows[0];
        const iId = headers.indexOf('id'), iPass = headers.indexOf('password');
        for (let i = 1; i < rows.length; i++) {
          if (String(rows[i][iId]) === me.id) {
            if (!pwCheck_(rows[i][iPass], oldPw)) return response({ success: false, error: 'Kata sandi lama salah.' });
            sheet.getRange(i + 1, iPass + 1).setValue(pwMake_(newPw));
            revokeUserSessions_(me.id, data.token);
            clearCache_();
            return response({ success: true });
          }
        }
        return response({ success: false, error: 'Akun tidak ditemukan.' });
      }

      // ---- BACA DATA (POST bertoken + saring peran di server) ----
      case 'getAll': {
        const dari = TGL_RE_.test(String(data.dari || '')) ? String(data.dari) : '';
        return ContentService.createTextOutput(buildAllForRole_(me, dari)).setMimeType(ContentService.MimeType.JSON);
      }
      case 'getLaporan': {
        const denied = requireRole_(me, ['admin', 'ceo', 'sekretaris']);
        if (denied) return denied;
        const dari = String(data.dari || ''), sampai = String(data.sampai || '');
        if (!TGL_RE_.test(dari) || !TGL_RE_.test(sampai)) {
          return response({ success: false, error: 'Parameter dari dan sampai harus berformat YYYY-MM-DD' });
        }
        const ck = 'lap_' + dari + '_' + sampai;
        const cached = cacheGet_(ck);
        if (cached) return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);
        const json = JSON.stringify({
          orders: buildOrders_().filter(o => o.status === 'approved' && antara_(o.tanggal_kirim, dari, sampai)),
          kerugian: kerugianList_().filter(k => antara_(k.tanggal, dari, sampai)),
        });
        cachePut_(ck, json);
        return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
      }
      case 'getUsers': {
        const denied = requireRole_(me, ['admin', 'operator', 'staf_beli']);
        if (denied) return denied;
        return response(sheetToObjects(getSheet('users')).map(userPublik_));
      }
      case 'getOrders': {
        return response(sanitizeOrdersForRole_(buildOrders_(), me.role));
      }
      case 'getTugasBeli': {
        const denied = requireRole_(me, ['admin', 'operator', 'staf_beli']);
        if (denied) return denied;
        return response(sheetToObjects(getSheet('tugas_beli')).map(t => ({ ...t, qty: parseFloat(t.qty) || 0, harga_beli: parseFloat(t.harga_beli) || 0 })));
      }
      case 'getPengiriman': {
        const denied = requireRole_(me, ['admin', 'operator', 'staf_kirim']);
        if (denied) return denied;
        return response(sheetToObjects(getSheet('pengiriman')));
      }
      case 'getKerugian': {
        const denied = requireRole_(me, ['admin', 'operator', 'ceo', 'sekretaris']);
        if (denied) return denied;
        return response(kerugianList_());
      }

      // ---- KELOLA PENGGUNA ----
      case 'addUser': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const user = data.user || {};
        const uname = String(user.username || '').trim().toLowerCase();
        const role = String(user.role || '').trim().toLowerCase();
        const name = String(user.name || '').trim();
        const pass = String(user.password || '');
        if (!uname || !name) return response({ success: false, error: 'Nama dan username wajib diisi.' });
        if (!pwValid_(pass)) return response({ success: false, error: 'Kata sandi minimal ' + PW_MIN_ + ' karakter.' });
        if (ROLE_VALID_.indexOf(role) < 0) return response({ success: false, error: 'Peran tidak dikenal.' });
        if (me.role === 'operator' && ROLE_KELOLA_OP_.indexOf(role) < 0) {
          return response({ success: false, forbidden: true, error: 'Operator hanya boleh membuat akun staf beli atau staf kirim.' });
        }
        const sheet = getSheet('users');
        if (sheetToObjects(sheet).find(u => String(u.username).trim().toLowerCase() === uname)) {
          return response({ success: false, error: 'Username sudah dipakai' });
        }
        const newId = String(user.id || ('u-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8)));
        sheet.appendRow([newId, uname, pwMake_(pass), role, name]);
        clearCache_();
        return response({ success: true, user: { id: newId, username: uname, role: role, name: name } });
      }
      case 'deleteUser': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const targetId = String(data.userId || '');
        if (!targetId) return response({ success: false, error: 'ID pengguna wajib diisi.' });
        if (targetId === me.id) return response({ success: false, error: 'Tidak dapat menghapus akun sendiri.' });
        const sheet = getSheet('users');
        const allUsers = sheetToObjects(sheet);
        const target = allUsers.find(u => String(u.id) === targetId);
        if (!target) return response({ success: false, error: 'Pengguna tidak ditemukan.' });
        const targetRole = String(target.role || '').toLowerCase();
        if (me.role === 'operator' && ROLE_KELOLA_OP_.indexOf(targetRole) < 0) {
          return response({ success: false, forbidden: true, error: 'Operator hanya boleh menghapus akun staf beli atau staf kirim.' });
        }
        if (targetRole === 'admin') {
          const adminCount = allUsers.filter(u => String(u.role || '').toLowerCase() === 'admin').length;
          if (adminCount <= 1) return response({ success: false, error: 'Tidak dapat menghapus admin terakhir.' });
        }
        const r = findRowIndex(sheet, 'id', targetId);
        if (r > 0) sheet.deleteRow(r);
        revokeUserSessions_(targetId);
        clearCache_();
        return response({ success: true });
      }

      // ---- ORDER & HARGA ----
      case 'addOrder': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const { order } = data;
        if (!order || !order.id || !Array.isArray(order.items) || !order.items.length) {
          return response({ success: false, error: 'Data order tidak lengkap.' });
        }
        const os = getSheet('orders'), is = getSheet('order_items');
        if (findRowIndex(os, 'id', order.id) > 0) {
          return response({ success: false, error: 'ID order sudah ada (cegah duplikat).' });
        }
        os.appendRow([order.id, order.dapur_id, order.tanggal_order, order.tanggal_kirim, order.status || 'draft', new Date().toISOString()]);
        appendRows_(is, order.items.map((item, idx) =>
          ['item-' + order.id + '-' + idx, order.id, item.nama, Number(item.qty) || 0, item.satuan, Math.round(Number(item.harga_jual) || 0), Math.round(Number(item.harga_beli) || 0)]));
        getSheet('pengiriman').appendRow(['pngrm-' + order.id, order.id, order.dapur_id, order.tanggal_kirim, 'pending', '', '', '']);
        clearCache_();
        return response({ success: true });
      }
      case 'updateOrderStatus': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const allowedStatus = me.role === 'admin'
          ? ['draft', 'pending_approval', 'approved', 'rejected', 'delivered', 'cancelled']
          : ['draft', 'pending_approval', 'cancelled'];
        if (allowedStatus.indexOf(String(data.status || '')) < 0) {
          return response({ success: false, forbidden: true, error: 'Status order tidak diizinkan untuk peran ini.' });
        }
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet, 'id', data.orderId);
        if (r > 0) updateCell(sheet, r, 'status', data.status);
        clearCache_();
        return response({ success: true });
      }
      case 'deleteOrder': {
        const denied = requireRole_(me, ['admin']);
        if (denied) return denied;
        const { orderId } = data;
        const os = getSheet('orders');
        const or2 = findRowIndex(os, 'id', orderId);
        if (or2 > 0) os.deleteRow(or2);
        const is = getSheet('order_items');
        const iData = is.getDataRange().getValues();
        if (iData.length > 1) {
          const oiIdx = iData[0].indexOf('order_id');
          const keepI = iData.filter((row, i) => i === 0 || String(row[oiIdx]) !== String(orderId));
          if (keepI.length !== iData.length) {
            is.getRange(1, 1, iData.length, iData[0].length).clearContent();
            is.getRange(1, 1, keepI.length, keepI[0].length).setValues(keepI);
          }
        }
        const ps = getSheet('pengiriman');
        const pr = findRowIndex(ps, 'id', 'pngrm-' + orderId);
        if (pr > 0) ps.deleteRow(pr);
        clearCache_();
        return response({ success: true });
      }
      case 'updateHargaJual': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const { itemId, hargaJual } = data;
        const sheet = getSheet('order_items');
        const r = findRowIndex(sheet, 'id', itemId);
        if (r > 0) updateCell(sheet, r, 'harga_jual', Math.round(Number(hargaJual) || 0));
        clearCache_();
        return response({ success: true });
      }
      case 'updateOrderItems': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const { items } = data;
        patchItems_(getSheet('order_items'), items);
        clearCache_();
        return response({ success: true });
      }
      case 'submitForApproval': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const { orderId } = data;
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet, 'id', orderId);
        if (r > 0) updateCell(sheet, r, 'status', 'pending_approval');
        clearCache_();
        return response({ success: true });
      }
      case 'approveOrder': {
        const denied = requireRole_(me, ['admin']);
        if (denied) return denied;
        const { orderId, items } = data;
        if (items && items.length > 0) patchItems_(getSheet('order_items'), items);
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet, 'id', orderId);
        if (r > 0) updateCell(sheet, r, 'status', 'approved');
        clearCache_();
        return response({ success: true });
      }
      case 'rejectOrder': {
        const denied = requireRole_(me, ['admin']);
        if (denied) return denied;
        const { orderId } = data;
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet, 'id', orderId);
        if (r > 0) updateCell(sheet, r, 'status', 'rejected');
        clearCache_();
        return response({ success: true });
      }

      // ---- TUGAS BELI ----
      case 'saveTugasBeli': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const { tugas, tanggal } = data;
        const sheet = getSheet('tugas_beli');
        const tgt = String(tanggal).trim().slice(0, 10);
        const all = sheet.getDataRange().getValues();
        if (all.length > 1) {
          const di = all[0].indexOf('tanggal');
          const keep = [all[0]];
          for (let i = 1; i < all.length; i++) {
            const row = all[i];
            if (!row[0] && !row[1] && !row[3]) continue;
            let cd = row[di];
            if (cd instanceof Date) cd = fmtDate_(cd);
            else cd = String(cd).trim().slice(0, 10);
            if (cd === tgt) continue;
            keep.push(row);
          }
          if (keep.length !== all.length) {
            sheet.getRange(1, 1, all.length, all[0].length).clearContent();
            sheet.getRange(1, 1, keep.length, keep[0].length).setValues(keep);
          }
        }
        appendRows_(sheet, tugas.map(t => [t.id, t.tanggal, t.staf_id, t.nama_bahan, t.qty, t.satuan, 0, 'pending']));
        clearCache_();
        return response({ success: true, count: tugas.length });
      }
      case 'updateHargaBeli': {
        const denied = requireRole_(me, ['admin', 'operator', 'staf_beli']);
        if (denied) return denied;
        const { tugasId, hargaBeli } = data;
        const ts = getSheet('tugas_beli');
        const tr = findRowIndex(ts, 'id', tugasId);
        if (tr <= 0) return response({ success: false, error: 'Tugas beli tidak ditemukan.' });
        const td = ts.getDataRange().getValues(), th = td[0];
        if (me.role === 'staf_beli' && String(td[tr - 1][th.indexOf('staf_id')]).trim().toLowerCase() !== me.username.toLowerCase()) {
          return response({ success: false, forbidden: true, error: 'Anda hanya boleh mengisi harga tugas milik sendiri.' });
        }
        const hargaBulat = Math.round(Number(hargaBeli) || 0);
        updateCell(ts, tr, 'harga_beli', hargaBulat);
        updateCell(ts, tr, 'status', 'done');
        const nb = td[tr - 1][th.indexOf('nama_bahan')];
        if (nb) {
          const is = getSheet('order_items');
          const iLast = is.getLastRow();
          if (iLast > 1) {
            const ih = is.getRange(1, 1, 1, is.getLastColumn()).getValues()[0];
            const ni = ih.indexOf('nama_bahan'), hi = ih.indexOf('harga_beli');
            const names = is.getRange(2, ni + 1, iLast - 1, 1).getValues();
            const hbCol = is.getRange(2, hi + 1, iLast - 1, 1);
            const hbVal = hbCol.getValues();
            let hbChanged = false;
            for (let i = 0; i < names.length; i++) {
              if (names[i][0] === nb && (!hbVal[i][0] || hbVal[i][0] === 0)) { hbVal[i][0] = hargaBulat; hbChanged = true; }
            }
            if (hbChanged) hbCol.setValues(hbVal);
          }
        }
        clearCache_();
        return response({ success: true });
      }
      case 'updateTugasStatus': {
        const denied = requireRole_(me, ['admin', 'operator', 'staf_beli']);
        if (denied) return denied;
        const sheet = getSheet('tugas_beli');
        const r = findRowIndex(sheet, 'id', data.tugasId);
        if (r <= 0) return response({ success: false, error: 'Tugas beli tidak ditemukan.' });
        if (me.role === 'staf_beli') {
          const td = sheet.getDataRange().getValues(), th = td[0];
          if (String(td[r - 1][th.indexOf('staf_id')]).trim().toLowerCase() !== me.username.toLowerCase()) {
            return response({ success: false, forbidden: true, error: 'Anda hanya boleh mengubah status tugas milik sendiri.' });
          }
        }
        updateCell(sheet, r, 'status', data.status);
        clearCache_();
        return response({ success: true });
      }

      // ---- PENGIRIMAN ----
      case 'updatePengiriman': {
        const denied = requireRole_(me, ['admin', 'operator', 'staf_kirim']);
        if (denied) return denied;
        const { pengirimanId, status, catatan, foto_ceklis, foto_penerima } = data;
        const sheet = getSheet('pengiriman');
        const r = findRowIndex(sheet, 'id', pengirimanId);
        if (r > 0) {
          updateCell(sheet, r, 'status', status);
          updateCell(sheet, r, 'catatan', catatan || '');
          if (foto_ceklis) updateCell(sheet, r, 'foto_ceklis', foto_ceklis);
          if (foto_penerima) updateCell(sheet, r, 'foto_penerima', foto_penerima);
        }
        if (status === 'delivered' && r > 0) {
          const pd = sheet.getDataRange().getValues(), ph = pd[0];
          const oid = pd[r - 1][ph.indexOf('order_id')];
          if (oid) {
            const os = getSheet('orders'), or2 = findRowIndex(os, 'id', oid);
            if (or2 > 0) updateCell(os, or2, 'status', 'delivered');
          }
        }
        clearCache_();
        return response({ success: true });
      }

      // ---- KERUGIAN / PENGELUARAN ----
      case 'addKerugian': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const { item } = data;
        if (!item || !item.id || !item.nama_bahan) {
          return response({ success: false, error: 'Data pengeluaran tidak lengkap.' });
        }
        const s = ensureSheet_('kerugian', ['id', 'tanggal', 'nama_bahan', 'qty', 'satuan', 'biaya', 'keterangan', 'created_at']);
        if (findRowIndex(s, 'id', item.id) > 0) {
          return response({ success: false, error: 'ID pengeluaran sudah ada (cegah duplikat).' });
        }
        s.appendRow([item.id, item.tanggal, item.nama_bahan, Number(item.qty) || 0, item.satuan || '', Math.round(Number(item.biaya) || 0), item.keterangan || '', new Date().toISOString()]);
        clearCache_();
        return response({ success: true });
      }
      case 'deleteKerugian': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const s = getSheet('kerugian');
        if (s) { const r = findRowIndex(s, 'id', data.kerugianId); if (r > 0) s.deleteRow(r); }
        clearCache_();
        return response({ success: true });
      }

      // ---- PENGHUBUNG FAKTUR -> APPGIZI & REKONSILIASI BULANAN (TAHAP 5b) ----
      case 'kirimFakturKeAppGizi': {
        const denied = requireRole_(me, ['admin', 'operator']);
        if (denied) return denied;
        const orderId = String(data.orderId || '').trim();
        const periodeKode = String(data.periodeKode || '').trim();
        if (!orderId || !periodeKode) {
          return response({ success: false, error: 'orderId dan periodeKode wajib diisi.' });
        }

        const cfg = getAppGiziBridgeConfig_();
        if (!cfg.baseUrl || !cfg.bridgeToken) {
          return response({
            success: false,
            error: 'Script Properties APPGIZI_API_URL dan KOPERASI_BRIDGE_TOKEN belum diatur di Apps Script.',
          });
        }

        const allOrders = buildOrders_();
        const order = allOrders.find(o => String(o.id) === orderId);
        if (!order) return response({ success: false, error: 'Order tidak ditemukan.' });
        if (order.status !== 'approved' && order.status !== 'delivered') {
          return response({
            success: false,
            error: 'Hanya order berstatus approved atau delivered yang dapat diterbitkan sebagai faktur ke dapur.',
          });
        }

        const os = getSheet('orders');
        ensureColumn_(os, 'no_faktur');
        ensureColumn_(os, 'appgizi_synced_at');
        const rowNum = findRowIndex(os, 'id', orderId);
        if (rowNum <= 0) return response({ success: false, error: 'Baris order tidak ditemukan.' });

        const dapurKode = mapDapurKode_(order.dapur_id);
        const tglFaktur = tgl_(order.tanggal_kirim || order.tanggal_order);
        let noFaktur = String(order.no_faktur || '').trim();
        if (!noFaktur) {
          const sameDayCount = allOrders.filter(
            o => mapDapurKode_(o.dapur_id) === dapurKode && tgl_(o.tanggal_kirim || o.tanggal_order) === tglFaktur && o.no_faktur
          ).length;
          noFaktur = formatNoFakturKoperasi_(dapurKode, tglFaktur, sameDayCount + 1);
        }

        // Bangun payload HANYA harga jual (harga_beli & margin tidak pernah ikut)
        const payload = buildAppGiziDraftPayload_(order, periodeKode, noFaktur);
        if (!payload.items.length) {
          return response({ success: false, error: 'Order tidak memiliki barang dengan qty > 0.' });
        }

        const res = UrlFetchApp.fetch(cfg.baseUrl + '/api/integrasi/koperasi/nota-draf', {
          method: 'post',
          contentType: 'application/json',
          headers: { Authorization: 'Bearer ' + cfg.bridgeToken },
          payload: JSON.stringify(payload),
          muteHttpExceptions: true,
        });
        const code = res.getResponseCode();
        let body = {};
        try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) {}
        if (code < 200 || code >= 300) {
          return response({
            success: false,
            error: 'AppGizi menolak faktur (HTTP ' + code + '): ' + (body.error || 'Kesalahan server'),
          });
        }

        const syncedAt = new Date().toISOString();
        updateCell(os, rowNum, 'no_faktur', noFaktur);
        updateCell(os, rowNum, 'appgizi_synced_at', syncedAt);
        clearCache_();
        return response({
          success: true,
          noFaktur: noFaktur,
          syncedAt: syncedAt,
          appGizi: body,
        });
      }

      case 'getRekonsiliasiBulanan': {
        const denied = requireRole_(me, ['admin', 'operator', 'ceo', 'sekretaris']);
        if (denied) return denied;
        const bulan = String(data.bulan || '').trim() || fmtDate_(new Date()).slice(0, 7);
        if (!/^\d{4}-\d{2}$/.test(bulan)) {
          return response({ success: false, error: 'Format bulan harus YYYY-MM.' });
        }
        const cfg = getAppGiziBridgeConfig_();
        if (!cfg.baseUrl || !cfg.bridgeToken) {
          return response({
            success: false,
            error: 'Script Properties APPGIZI_API_URL dan KOPERASI_BRIDGE_TOKEN belum diatur.',
          });
        }

        const res = UrlFetchApp.fetch(
          cfg.baseUrl + '/api/integrasi/koperasi/rekonsiliasi?bulan=' + encodeURIComponent(bulan),
          {
            method: 'get',
            headers: { Authorization: 'Bearer ' + cfg.bridgeToken },
            muteHttpExceptions: true,
          }
        );
        const code = res.getResponseCode();
        let body = {};
        try { body = JSON.parse(res.getContentText() || '{}'); } catch (e) {}
        if (code < 200 || code >= 300) {
          return response({
            success: false,
            error: 'Gagal mengambil data nota dapur dari AppGizi (HTTP ' + code + '): ' + (body.error || ''),
          });
        }

        const orders = buildOrders_();
        const hasil = reconcileKoperasiOrdersWithAppGizi_(orders, body.notaList || [], bulan);
        return response({ success: true, hasil: hasil });
      }
      default:
        return response({ success: false, error: 'Action tidak dikenal: ' + action });
    }
  } catch (err) {
    return response({ success: false, error: err.toString() });
  } finally {
    if (lock) { try { lock.releaseLock(); } catch (e) {} }
  }
}
