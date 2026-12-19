// =============================================
// KOPERASI ISS - SISTEM MANAJEMEN BAHAN DAPUR
// Google Apps Script Backend (Code.gs)
// =============================================

function response(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}
function getSheet(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }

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
  const data = sheet.getDataRange().getValues(), headers = data[0], ci = headers.indexOf(colName);
  for (let i = 1; i < data.length; i++) { if (String(data[i][ci]) === String(value)) return i + 1; }
  return -1;
}

function updateCell(sheet, rowNum, colName, value) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const ci = headers.indexOf(colName) + 1;
  if (ci > 0) sheet.getRange(rowNum, ci).setValue(value);
}

function inisialisasi() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const config = {
    orders:     ['id','dapur_id','tanggal_order','tanggal_kirim','status','created_at'],
    order_items:['id','order_id','nama_bahan','qty','satuan','harga_jual','harga_beli'],
    tugas_beli: ['id','tanggal','staf_id','nama_bahan','qty','satuan','harga_beli','status'],
    pengiriman: ['id','order_id','dapur_id','tanggal','status','foto_ceklis','foto_penerima','catatan'],
    kerugian:   ['id','tanggal','nama_bahan','qty','satuan','biaya','keterangan','created_at'],
    users:      ['id','username','password','role','name'],
  };
  for (const [name, headers] of Object.entries(config)) {
    let sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    if (sheet.getLastRow() === 0) sheet.appendRow(headers);
  }
  // Migrate pengiriman if old format
  const ps = ss.getSheetByName('pengiriman');
  if (ps && ps.getLastRow() >= 1) {
    const h = ps.getRange(1,1,1,ps.getLastColumn()).getValues()[0];
    if (h.indexOf('foto_ceklis') === -1 && h.indexOf('foto_url') >= 0) {
      const fi = h.indexOf('foto_url');
      ps.getRange(1, fi+1).setValue('foto_ceklis');
      ps.insertColumnAfter(fi+1);
      ps.getRange(1, fi+2).setValue('foto_penerima');
    }
  }
  const usersSheet = ss.getSheetByName('users');
  if (usersSheet.getLastRow() <= 1) {
    [['u1','admin','admin123','admin','Admin Koperasi'],
     ['u2','op1','1234','operator','Operator 1'],
     ['u5','kosim','1234','staf_kirim','Kosim'],
     ['u6','ceo','ceo123','ceo','Direktur'],
     ['u7','sek','1234','sekretaris','Sekretaris']
    ].forEach(u => usersSheet.appendRow(u));
  }
  return 'Inisialisasi berhasil!';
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
// GET HANDLER
// =============================================
// ============ HELPER BATCH (cepat) ============
// Tulis banyak baris sekaligus — 1 operasi, bukan 1 per baris
function appendRows_(sheet, rows) {
  if (!rows || !rows.length) return;
  const start = sheet.getLastRow() + 1;
  sheet.getRange(start, 1, rows.length, rows[0].length).setValues(rows);
}
// Update banyak sel sekaligus lewat 1 baca + 1 tulis per kolom blok
function patchItems_(sheet, items) {
  if (!items || !items.length) return;
  const last = sheet.getLastRow(); if (last < 2) return;
  const H = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  const iId = H.indexOf('id'), iQty = H.indexOf('qty'), iHj = H.indexOf('harga_jual'), iHb = H.indexOf('harga_beli');
  if (iId < 0) return;
  // kolom qty..harga_beli bersebelahan -> cukup tulis blok sempit
  const c0 = Math.min(iQty, iHj, iHb), c1 = Math.max(iQty, iHj, iHb);
  const ids = sheet.getRange(2, iId+1, last-1, 1).getValues();
  const pos = {};
  for (let i = 0; i < ids.length; i++) pos[String(ids[i][0])] = i + 2;   // nomor baris asli
  let minR = Infinity, maxR = -Infinity;
  const want = {};
  items.forEach(it => {
    const r = pos[String(it.id)];
    if (r === undefined) return;
    want[r] = it; if (r < minR) minR = r; if (r > maxR) maxR = r;
  });
  if (maxR < 0) return;
  const rng = sheet.getRange(minR, c0+1, maxR-minR+1, c1-c0+1);
  const blk = rng.getValues();
  let changed = false;
  for (const rs in want) {
    const r = Number(rs), it = want[r], row = blk[r-minR];
    if (it.qty        !== undefined) { row[iQty-c0] = it.qty;        changed = true; }
    if (it.harga_jual !== undefined) { row[iHj-c0] = it.harga_jual; changed = true; }
    if (it.harga_beli !== undefined) { row[iHb-c0] = it.harga_beli; changed = true; }
  }
  if (changed) rng.setValues(blk);
}

// Sinkronkan item untuk 1 order: hapus baris yang dibuang di UI dan perbarui qty/harga_jual/harga_beli
function syncOrderItems_(sheet, orderId, items) {
  if (!orderId) { patchItems_(sheet, items); return; }
  const all = sheet.getDataRange().getValues();
  if (all.length <= 1) return;
  const H = all[0];
  const iId = H.indexOf('id'), iOid = H.indexOf('order_id'), iQty = H.indexOf('qty'), iHj = H.indexOf('harga_jual'), iHb = H.indexOf('harga_beli');
  if (iId < 0 || iOid < 0) return;
  const byId = {};
  (items || []).forEach(it => { byId[String(it.id)] = it; });
  const keep = [H];
  let removed = false;
  for (let r = 1; r < all.length; r++) {
    const row = all[r];
    if (String(row[iOid]) === String(orderId)) {
      const it = byId[String(row[iId])];
      if (!it) { removed = true; continue; }
      if (iQty >= 0 && it.qty        !== undefined) row[iQty] = it.qty;
      if (iHj  >= 0 && it.harga_jual !== undefined) row[iHj]  = it.harga_jual;
      if (iHb  >= 0 && it.harga_beli !== undefined) row[iHb]  = it.harga_beli;
    }
    keep.push(row);
  }
  if (removed) {
    sheet.getRange(1, 1, all.length, H.length).clearContent();
    sheet.getRange(1, 1, keep.length, H.length).setValues(keep);
  } else {
    patchItems_(sheet, items);
  }
}

// ============ AUTH & KEAMANAN ============
const SESSION_TTL_ = 21600; // 6 jam (batas maksimal CacheService)
function sha256Hex_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(text), Utilities.Charset.UTF_8);
  return bytes.map(b => ((b < 0 ? b + 256 : b).toString(16)).padStart(2, '0')).join('');
}
function hashPassword_(plain) {
  const salt = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
  return 'sha256:' + salt + ':' + sha256Hex_(salt + ':' + String(plain));
}
function verifyPassword_(input, stored) {
  const s = String(stored === null || stored === undefined ? '' : stored).trim();
  const p = String(input === null || input === undefined ? '' : input).trim();
  if (s.indexOf('sha256:') === 0) {
    const parts = s.split(':');
    if (parts.length !== 3) return false;
    return sha256Hex_(parts[1] + ':' + p) === parts[2];
  }
  return s === p; // kompatibel dengan password lama di sheet
}
function createSession_(user) {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  const info = { u: user.username, name: user.name, role: user.role };
  CacheService.getScriptCache().put('SES_' + token, JSON.stringify(info), SESSION_TTL_);
  return token;
}
function getSession_(token) {
  if (!token) return null;
  try {
    const c = CacheService.getScriptCache();
    const raw = c.get('SES_' + token);
    if (!raw) return null;
    // perpanjang sesi aktif (sliding TTL)
    c.put('SES_' + token, raw, SESSION_TTL_);
    return JSON.parse(raw);
  } catch (e) { return null; }
}
function deleteSession_(token) {
  if (!token) return;
  try { CacheService.getScriptCache().remove('SES_' + token); } catch (e) {}
}
const ACTION_ROLES_ = {
  addUser:           ['admin', 'operator'],
  deleteUser:        ['admin', 'operator'],
  addOrder:          ['admin', 'operator'],
  updateOrder:       ['admin', 'operator'],
  updateOrderStatus: ['admin', 'operator'],
  deleteOrder:       ['admin', 'operator'],
  updateHargaJual:   ['admin', 'operator'],
  updateOrderItems:  ['admin', 'operator'],
  submitForApproval: ['admin', 'operator'],
  approveOrder:      ['admin'],
  rejectOrder:       ['admin'],
  saveTugasBeli:     ['admin', 'operator'],
  updateHargaBeli:   ['admin', 'operator', 'staf_beli'],
  updateTugasStatus: ['admin', 'operator', 'staf_beli'],
  updatePengiriman:  ['admin', 'operator', 'staf_kirim'],
  addKerugian:       ['admin', 'operator'],
  deleteKerugian:    ['admin', 'operator'],
};
function authorize_(action, token) {
  const allowed = ACTION_ROLES_[action];
  if (!allowed) return { ok: true, session: null };
  const session = getSession_(token);
  if (!session) return { ok: false, code: 'UNAUTHORIZED', error: 'Sesi habis atau tidak valid. Silakan login ulang.' };
  if (allowed.indexOf(session.role) < 0) return { ok: false, code: 'FORBIDDEN', error: 'Anda tidak memiliki izin untuk aksi ini.' };
  return { ok: true, session: session };
}

// ============ UPLOAD FOTO KE GOOGLE DRIVE ============
const PHOTO_FOLDER_NAME_ = 'Koperasi ISS - Foto Pengiriman';
function savePhotoToDrive_(dataUrl, fileName) {
  if (!dataUrl || typeof dataUrl !== 'string') return '';
  if (dataUrl.indexOf('https://') === 0 || dataUrl.indexOf('http://') === 0) return dataUrl;
  const m = dataUrl.match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
  if (!m) return '';
  const mime = m[1], b64 = m[2];
  try {
    let folder;
    const it = DriveApp.getFoldersByName(PHOTO_FOLDER_NAME_);
    folder = it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER_NAME_);
    const ext = mime.indexOf('png') >= 0 ? 'png' : 'jpg';
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), mime, fileName + '.' + ext);
    const file = folder.createFile(blob);
    try { file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); } catch (e) {}
    return 'https://drive.google.com/uc?export=view&id=' + file.getId();
  } catch (e) {
    // Fallback jika izin DriveApp belum disetujui: simpan data URL hanya jika muat di sel Sheets (< 45 KB)
    if (dataUrl.length <= 45000) return dataUrl;
    throw new Error('Gagal menyimpan foto ke Google Drive (' + e.message + '). Pastikan izin Google Drive sudah disetujui saat deploy Apps Script.');
  }
}

// ============ CACHE SERVER ============
// Cache dihapus setiap ada penulisan lewat aplikasi (clearCache_), jadi TTL panjang aman.
// Konsekuensi: kalau sheet diedit LANGSUNG di Google Sheets, perubahan baru tampak
// di aplikasi setelah cache habis (maks. CACHE_TTL_ detik).
const CACHE_TTL_ = 600;         // detik
const CHUNK_ = 80000;           // batas aman per entri cache (maks 100 KB)
const CACHE_MAX_CHUNK_ = 25;    // lebih besar dari ini -> lewati cache

// Versi cache: clearCache_ cukup mengganti versi, semua entri lama otomatis tak terpakai
function nextCacheVer_() {
  return Date.now() + '_' + Math.random().toString(36).slice(2, 7);
}
function cacheVer_() {
  try {
    const c = CacheService.getScriptCache();
    let v = c.get('VER');
    if (!v) { v = nextCacheVer_(); c.put('VER', v, 21600); }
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
  try { CacheService.getScriptCache().put('VER', nextCacheVer_(), 21600); } catch (e) {}
}

// ============ FILTER TANGGAL ============
const TGL_RE_ = /^\d{4}-\d{2}-\d{2}$/;
function tgl_(v) { return String(v === null || v === undefined ? '' : v).slice(0, 10); }
// Format tanggal tak dikenal SENGAJA ikut terkirim, supaya tidak ada data hilang diam-diam
function sejak_(v, dari) { const t = tgl_(v); return !TGL_RE_.test(t) || t >= dari; }
function antara_(v, dari, sampai) { const t = tgl_(v); return !TGL_RE_.test(t) || (t >= dari && t <= sampai); }
const STATUS_AKTIF_ = { draft: 1, pending_approval: 1, pending_kirim: 1 };   // belum selesai -> selalu ikut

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
function userPublik_(u) { return { id: u.id, username: u.username, role: u.role, name: u.name }; }   // tanpa password
function kerugianList_() {
  const ks = getSheet('kerugian');
  return ks ? sheetToObjects(ks).map(k=>({...k, qty:parseFloat(k.qty)||0, biaya:parseFloat(k.biaya)||0})) : [];
}

// Bangun daftar order + item dengan index (cepat, O(n))
function buildOrders_() {
  const orders = sheetToObjects(getSheet('orders'));
  const items  = sheetToObjects(getSheet('order_items'));
  const byOrder = {};
  items.forEach(it => {
    const k = String(it.order_id);
    (byOrder[k] = byOrder[k] || []).push({
      ...it, nama: it.nama_bahan||it.nama||'',
      qty: parseFloat(it.qty)||0, harga_jual: parseFloat(it.harga_jual)||0, harga_beli: parseFloat(it.harga_beli)||0,
    });
  });
  return orders.map(o => ({ ...o, items: byOrder[String(o.id)] || [] }));
}

function handleLogin_(username, password) {
  const users = sheetToObjects(getSheet('users'));
  const user = users.find(u => String(u.username).trim() === String(username || '').trim() && verifyPassword_(password, u.password));
  if (user) {
    const token = createSession_(user);
    return response({ success: true, token: token, user: { u: user.username, name: user.name, role: user.role } });
  }
  return response({ success: false, message: 'Username atau password salah' });
}

const APP_VERSION_ = 'v2-bugfix-auth';

function doGet(e) {
  const action = e.parameter.action;
  try {
    if (action === 'ping') return response({ok: true, version: APP_VERSION_});
    if (action === 'init') return response({message: inisialisasi()});
    if (action === 'login') {
      return response({success:false, message:'Gunakan metode POST untuk login.'});
    }
    const token = e.parameter.token || '';
    const session = getSession_(token);
    if (!session) return response({success:false, code:'UNAUTHORIZED', error:'Sesi habis atau tidak valid. Silakan login ulang.'});
    switch (action) {
      case 'getUsers':
        return response(sheetToObjects(getSheet('users')).map(userPublik_));
      case 'getOrders':
        return response(buildOrders_());
      case 'getTugasBeli':
        return response(sheetToObjects(getSheet('tugas_beli')).map(t=>({...t, qty:parseFloat(t.qty)||0, harga_beli:parseFloat(t.harga_beli)||0})));
      case 'getPengiriman':
        return response(sheetToObjects(getSheet('pengiriman')));
      case 'getKerugian':
        return response(kerugianList_());
      // Data harian aplikasi. Parameter opsional: dari=YYYY-MM-DD -> hanya data sejak tanggal itu
      // (plus order yang belum selesai). Tanpa parameter -> semua data (perilaku lama).
      case 'getAll': {
        const dari = TGL_RE_.test(String(e.parameter.dari || '')) ? e.parameter.dari : '';
        const ck = 'all_' + (dari || 'semua');
        const cached = cacheGet_(ck);
        if (cached) return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);
        let payload = {
          orders: buildOrders_(),
          tugas: sheetToObjects(getSheet('tugas_beli')).map(t=>({...t, qty:parseFloat(t.qty)||0, harga_beli:parseFloat(t.harga_beli)||0})),
          pengiriman: sheetToObjects(getSheet('pengiriman')),
          users: sheetToObjects(getSheet('users')).map(userPublik_),
          kerugian: kerugianList_()
        };
        if (dari) payload = filterAll_(payload, dari);
        const json = JSON.stringify(payload);
        cachePut_(ck, json);
        return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
      }
      // Halaman Laporan: order + pengeluaran pada rentang tanggal (dari & sampai wajib, YYYY-MM-DD)
      case 'getLaporan': {
        if (['admin','ceo','sekretaris'].indexOf(session.role) < 0) {
          return response({success:false, code:'FORBIDDEN', error:'Anda tidak memiliki izin mengakses laporan.'});
        }
        const dari = String(e.parameter.dari || ''), sampai = String(e.parameter.sampai || '');
        if (!TGL_RE_.test(dari) || !TGL_RE_.test(sampai)) return response({error:'Parameter dari dan sampai harus berformat YYYY-MM-DD'});
        const ck = 'lap_' + dari + '_' + sampai;
        const cached = cacheGet_(ck);
        if (cached) return ContentService.createTextOutput(cached).setMimeType(ContentService.MimeType.JSON);
        const json = JSON.stringify({
          orders: buildOrders_().filter(o => antara_(o.tanggal_kirim, dari, sampai)),
          kerugian: kerugianList_().filter(k => antara_(k.tanggal, dari, sampai))
        });
        cachePut_(ck, json);
        return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
      }
      default: return response({error:'Action tidak dikenal: '+action});
    }
  } catch(err) { return response({error:err.toString()}); }
}

// =============================================
// POST HANDLER
// =============================================
function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  } catch (parseErr) {
    return response({success:false, error:'Format request tidak valid.'});
  }
  const { action, token } = data;
  // Login & logout tidak menulis ke Sheets sehingga tidak perlu lock
  if (action === 'login') {
    try { return handleLogin_(data.username, data.password); }
    catch (err) { return response({success:false, message:err.toString()}); }
  }
  if (action === 'logout') {
    deleteSession_(token);
    return response({success:true});
  }
  const auth = authorize_(action, token);
  if (!auth.ok) return response({success:false, code:auth.code, error:auth.error});
  const session = auth.session;

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (lockErr) {
    return response({success:false, error:'Sedang ada penyimpanan lain. Coba lagi sebentar.'});
  }
  try {
    switch (action) {
      case 'addUser': {
        const {user} = data;
        const allowedRoles = ['operator', 'staf_beli', 'staf_kirim'];
        if (session.role !== 'admin' && allowedRoles.indexOf(user.role) < 0) {
          return response({success:false, error:'Role tidak diizinkan.'});
        }
        if (session.role === 'admin' && ['admin','operator','staf_beli','staf_kirim','ceo','sekretaris'].indexOf(user.role) < 0) {
          return response({success:false, error:'Role tidak valid.'});
        }
        const sheet = getSheet('users');
        if (sheetToObjects(sheet).find(u=>String(u.username).trim()===String(user.username).trim())) {
          return response({success:false,error:'Username sudah dipakai'});
        }
        sheet.appendRow([user.id, String(user.username).trim(), hashPassword_(user.password), user.role, String(user.name).trim()]);
        clearCache_(); return response({success:true});
      }
      case 'deleteUser': {
        const sheet = getSheet('users');
        const r = findRowIndex(sheet,'id',data.userId);
        if (r>0) {
          const all = sheet.getDataRange().getValues(), H = all[0];
          const targetRole = String(all[r-1][H.indexOf('role')] || '');
          const targetUser = String(all[r-1][H.indexOf('username')] || '');
          if (targetUser === session.u) return response({success:false, error:'Tidak dapat menghapus akun sendiri.'});
          if (session.role !== 'admin' && ['operator','staf_beli','staf_kirim'].indexOf(targetRole) < 0) {
            return response({success:false, error:'Tidak memiliki izin menghapus akun ini.'});
          }
          sheet.deleteRow(r);
        }
        clearCache_(); return response({success:true});
      }
      case 'addOrder': {
        const {order} = data;
        if (!order || !Array.isArray(order.items) || !order.items.length) {
          return response({success:false, error:'Order harus memiliki minimal 1 item.'});
        }
        const os = getSheet('orders'), is = getSheet('order_items');
        const createdAt = new Date().toISOString();
        os.appendRow([order.id, order.dapur_id, order.tanggal_order, order.tanggal_kirim, order.status || 'draft', createdAt]);
        const savedItems = order.items.map((item,idx) => {
          const itemId = 'item-' + order.id + '-' + idx;
          return {
            id: itemId, order_id: order.id, nama_bahan: item.nama, nama: item.nama,
            qty: parseFloat(item.qty)||0, satuan: item.satuan,
            harga_jual: parseFloat(item.harga_jual)||0, harga_beli: parseFloat(item.harga_beli)||0
          };
        });
        appendRows_(is, savedItems.map(it =>
          [it.id, it.order_id, it.nama_bahan, it.qty, it.satuan, it.harga_jual, it.harga_beli]));
        const pngrm = { id: 'pngrm-' + order.id, order_id: order.id, dapur_id: order.dapur_id, tanggal: order.tanggal_kirim, status: 'pending', foto_ceklis: '', foto_penerima: '', catatan: '' };
        getSheet('pengiriman').appendRow([pngrm.id, pngrm.order_id, pngrm.dapur_id, pngrm.tanggal, pngrm.status, '', '', '']);
        clearCache_();
        return response({success:true, order:{...order, status: order.status || 'draft', created_at: createdAt, items: savedItems}, pengiriman: pngrm});
      }
      case 'updateOrder': {
        const {order} = data;
        if (!order || !order.id || !Array.isArray(order.items) || !order.items.length) {
          return response({success:false, error:'Order tidak valid atau belum memiliki item.'});
        }
        const os = getSheet('orders');
        const or2 = findRowIndex(os, 'id', order.id);
        if (or2 <= 0) return response({success:false, error:'Order tidak ditemukan.'});
        const oHeaders = os.getRange(1, 1, 1, os.getLastColumn()).getValues()[0];
        const oRow = os.getRange(or2, 1, 1, os.getLastColumn()).getValues()[0];
        const curStatus = String(oRow[oHeaders.indexOf('status')] || 'draft');
        if (session.role !== 'admin' && curStatus === 'approved') {
          return response({success:false, error:'Order yang sudah approved hanya dapat diedit oleh Admin.'});
        }
        updateCell(os, or2, 'dapur_id', order.dapur_id);
        updateCell(os, or2, 'tanggal_order', order.tanggal_order);
        updateCell(os, or2, 'tanggal_kirim', order.tanggal_kirim);

        // Ganti daftar item untuk order ini dalam 1 operasi tulis (atomik)
        const is = getSheet('order_items');
        const iData = is.getDataRange().getValues();
        const iHeaders = iData[0];
        const oiIdx = iHeaders.indexOf('order_id');
        const keepI = [iHeaders];
        for (let i = 1; i < iData.length; i++) {
          if (String(iData[i][oiIdx]) !== String(order.id)) keepI.push(iData[i]);
        }
        const tsSuffix = Date.now();
        const savedItems = order.items.map((item, idx) => {
          const itemId = item.id || ('item-' + order.id + '-' + idx + '-' + tsSuffix);
          return {
            id: itemId, order_id: order.id, nama_bahan: item.nama, nama: item.nama,
            qty: parseFloat(item.qty)||0, satuan: item.satuan,
            harga_jual: parseFloat(item.harga_jual)||0, harga_beli: parseFloat(item.harga_beli)||0
          };
        });
        savedItems.forEach(it => keepI.push([it.id, it.order_id, it.nama_bahan, it.qty, it.satuan, it.harga_jual, it.harga_beli]));
        if (iData.length > 1) is.getRange(1, 1, iData.length, iHeaders.length).clearContent();
        is.getRange(1, 1, keepI.length, iHeaders.length).setValues(keepI);

        // Perbarui jadwal pengiriman tanpa menghapus status/foto/catatan pengiriman yang sudah ada
        const ps = getSheet('pengiriman');
        let pr = findRowIndex(ps, 'order_id', order.id);
        if (pr <= 0) pr = findRowIndex(ps, 'id', 'pngrm-' + order.id);
        if (pr > 0) {
          updateCell(ps, pr, 'dapur_id', order.dapur_id);
          updateCell(ps, pr, 'tanggal', order.tanggal_kirim);
        } else {
          ps.appendRow(['pngrm-' + order.id, order.id, order.dapur_id, order.tanggal_kirim, 'pending', '', '', '']);
        }
        clearCache_();
        return response({success:true, order:{...order, status: curStatus, items: savedItems}});
      }
      case 'updateOrderStatus': {
        if (session.role !== 'admin' && ['approved','rejected'].indexOf(data.status) >= 0) {
          return response({success:false, error:'Hanya Admin yang dapat mengubah status approval.'});
        }
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet,'id',data.orderId);
        if (r>0) {
          const H = sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
          const curStatus = String(sheet.getRange(r, H.indexOf('status')+1).getValue() || '');
          if (session.role !== 'admin' && curStatus === 'approved') {
            return response({success:false, error:'Order yang sudah approved hanya dapat diubah oleh Admin.'});
          }
          updateCell(sheet,r,'status',data.status);
        }
        clearCache_(); return response({success:true});
      }

      // ---- DELETE ORDER (removes order, items, pengiriman) ----
      case 'deleteOrder': {
        const {orderId} = data;
        const os = getSheet('orders');
        const or2 = findRowIndex(os,'id',orderId);
        if (or2>0) {
          const oH = os.getRange(1,1,1,os.getLastColumn()).getValues()[0];
          const curStatus = String(os.getRange(or2, oH.indexOf('status')+1).getValue() || '');
          if (session.role !== 'admin' && curStatus === 'approved') {
            return response({success:false, error:'Order yang sudah approved hanya dapat dihapus oleh Admin.'});
          }
          os.deleteRow(or2);
        }
        // Delete order items
        const is = getSheet('order_items');
        const iData = is.getDataRange().getValues();
        if (iData.length > 1) {
          const oiIdx = iData[0].indexOf('order_id');
          const keepI = iData.filter((row,i) => i===0 || String(row[oiIdx])!==String(orderId));
          if (keepI.length !== iData.length) {
            is.getRange(1,1,iData.length,iData[0].length).clearContent();
            is.getRange(1,1,keepI.length,keepI[0].length).setValues(keepI);
          }
        }
        // Delete pengiriman (cocokkan berdasarkan order_id terlebih dulu, lalu fallback id)
        const ps = getSheet('pengiriman');
        let pr = findRowIndex(ps,'order_id',orderId);
        if (pr <= 0) pr = findRowIndex(ps,'id','pngrm-'+orderId);
        if (pr>0) ps.deleteRow(pr);
        clearCache_(); return response({success:true});
      }

      // ---- UPDATE HARGA JUAL per item (admin/operator) ----
      case 'updateHargaJual': {
        const {itemId, hargaJual} = data;
        const sheet = getSheet('order_items');
        const r = findRowIndex(sheet,'id',itemId);
        if (r>0) updateCell(sheet,r,'harga_jual',hargaJual);
        clearCache_(); return response({success:true});
      }

      // ---- BATCH UPDATE order items (termasuk sinkronisasi item yang dihapus) ----
      case 'updateOrderItems': {
        const {orderId, items} = data;
        if (!Array.isArray(items) || !items.length) {
          return response({success:false, error:'Order harus memiliki minimal 1 item.'});
        }
        if (orderId && session.role !== 'admin') {
          const os = getSheet('orders');
          const or2 = findRowIndex(os, 'id', orderId);
          if (or2 > 0) {
            const oH = os.getRange(1,1,1,os.getLastColumn()).getValues()[0];
            const curStatus = String(os.getRange(or2, oH.indexOf('status')+1).getValue() || '');
            if (curStatus === 'approved') {
              return response({success:false, error:'Order yang sudah approved hanya dapat diedit oleh Admin.'});
            }
          }
        }
        const sheet = getSheet('order_items');
        syncOrderItems_(sheet, orderId, items);
        clearCache_();
        return response({success:true});
      }

      // ---- SUBMIT FOR APPROVAL (operator → admin) ----
      case 'submitForApproval': {
        const {orderId} = data;
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet,'id',orderId);
        if (r>0) updateCell(sheet,r,'status','pending_approval');
        clearCache_(); return response({success:true});
      }

      // ---- APPROVE ORDER (admin) ----
      case 'approveOrder': {
        const {orderId, items} = data;
        // Sinkronkan item (termasuk edit & penghapusan) jika dikirim
        if (Array.isArray(items)) {
          if (!items.length) return response({success:false, error:'Order harus memiliki minimal 1 item.'});
          syncOrderItems_(getSheet('order_items'), orderId, items);
        }
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet,'id',orderId);
        if (r>0) updateCell(sheet,r,'status','approved');
        clearCache_();
        return response({success:true});
      }

      // ---- REJECT ORDER (admin) ----
      case 'rejectOrder': {
        const {orderId} = data;
        const sheet = getSheet('orders');
        const r = findRowIndex(sheet,'id',orderId);
        if (r>0) updateCell(sheet,r,'status','rejected');
        clearCache_(); return response({success:true});
      }

      case 'saveTugasBeli': {
        const {tugas, tanggal} = data;
        const sheet = getSheet('tugas_beli');
        const tgt = String(tanggal).trim().slice(0,10);
        const all = sheet.getDataRange().getValues();
        const existingById = {};
        if (all.length > 1) {
          const H = all[0];
          const iId = H.indexOf('id'), di = H.indexOf('tanggal'), iStaf = H.indexOf('staf_id'),
                iHb = H.indexOf('harga_beli'), iSt = H.indexOf('status');
          // satu kali tulis ulang: buang baris tanggal ini + baris kosong, sambil simpan progress lama
          const keep = [H];
          for (let i = 1; i < all.length; i++) {
            const row = all[i];
            if (!row[0] && !row[1] && !row[3]) continue;        // baris kosong
            let cd = row[di];
            if (cd instanceof Date) cd = fmtDate_(cd);
            else cd = String(cd).trim().slice(0,10);
            if (cd === tgt) {
              existingById[String(row[iId])] = {
                staf_id: String(row[iStaf] || ''),
                harga_beli: parseFloat(row[iHb]) || 0,
                status: String(row[iSt] || 'pending')
              };
              continue;                                         // tanggal yang ditimpa
            }
            keep.push(row);
          }
          if (keep.length !== all.length) {
            sheet.getRange(1,1,all.length,all[0].length).clearContent();
            sheet.getRange(1,1,keep.length,keep[0].length).setValues(keep);
          }
        }
        // Pertahankan status & harga_beli untuk tugas yang sama (id & staf_id tidak berubah)
        const savedTugas = (tugas || []).map(t => {
          const prev = existingById[String(t.id)];
          const sameStaf = prev && prev.staf_id === String(t.staf_id);
          return {
            id: t.id,
            tanggal: t.tanggal,
            staf_id: t.staf_id,
            nama_bahan: t.nama_bahan,
            qty: parseFloat(t.qty) || 0,
            satuan: t.satuan,
            harga_beli: sameStaf ? prev.harga_beli : 0,
            status: sameStaf ? prev.status : 'pending',
          };
        });
        appendRows_(sheet, savedTugas.map(t => [t.id, t.tanggal, t.staf_id, t.nama_bahan, t.qty, t.satuan, t.harga_beli, t.status]));
        clearCache_();
        return response({success:true, count:savedTugas.length, tugas:savedTugas});
      }
      case 'updateHargaBeli': {
        const {tugasId, hargaBeli} = data;
        const hbNum = parseFloat(hargaBeli) || 0;
        const ts = getSheet('tugas_beli');
        const tr = findRowIndex(ts,'id',tugasId);
        if (tr <= 0) return response({success:false, error:'Tugas beli tidak ditemukan.'});
        updateCell(ts,tr,'harga_beli',hbNum);
        updateCell(ts,tr,'status','done');

        const td = ts.getDataRange().getValues(), th = td[0];
        const iTgl = th.indexOf('tanggal'), iNb = th.indexOf('nama_bahan'), iSat = th.indexOf('satuan'),
              iQty = th.indexOf('qty'), iHb = th.indexOf('harga_beli'), iSt = th.indexOf('status');
        const rowT = td[tr-1];
        const nb = rowT[iNb];
        const sat = iSat >= 0 ? String(rowT[iSat] || '') : '';
        let tglTugas = rowT[iTgl];
        tglTugas = tglTugas instanceof Date ? fmtDate_(tglTugas) : tgl_(tglTugas);

        // Hitung rata-rata tertimbang harga_beli untuk (tglTugas, nb, satuan) yang berstatus done
        let sumCost = 0, sumQty = 0;
        for (let i = 1; i < td.length; i++) {
          let rTgl = td[i][iTgl];
          rTgl = rTgl instanceof Date ? fmtDate_(rTgl) : tgl_(rTgl);
          const sameSat = iSat < 0 || !sat || String(td[i][iSat] || '') === sat;
          if (rTgl === tglTugas && td[i][iNb] === nb && sameSat && td[i][iSt] === 'done') {
            const q = parseFloat(td[i][iQty]) || 0;
            const p = parseFloat(td[i][iHb]) || 0;
            if (p > 0) { sumCost += (q > 0 ? q : 1) * p; sumQty += (q > 0 ? q : 1); }
          }
        }
        const syncedHarga = sumQty > 0 ? Math.round(sumCost / sumQty) : hbNum;

        // Sinkronkan hanya ke order_items pada tanggal kirim yang sama & belum approved/cancelled
        if (nb && tglTugas) {
          const os = getSheet('orders');
          const eligibleOrders = {};
          if (os && os.getLastRow() > 1) {
            const od = os.getDataRange().getValues(), oh = od[0];
            const oIdI = oh.indexOf('id'), oTkI = oh.indexOf('tanggal_kirim'), oStI = oh.indexOf('status');
            for (let i = 1; i < od.length; i++) {
              let tk = od[i][oTkI];
              tk = tk instanceof Date ? fmtDate_(tk) : tgl_(tk);
              const st = String(od[i][oStI] || '');
              if (tk === tglTugas && st !== 'approved' && st !== 'cancelled') {
                eligibleOrders[String(od[i][oIdI])] = 1;
              }
            }
          }
          const is = getSheet('order_items');
          const iLast = is ? is.getLastRow() : 0;
          if (iLast > 1 && Object.keys(eligibleOrders).length > 0) {
            const ih = is.getRange(1,1,1,is.getLastColumn()).getValues()[0];
            const oi = ih.indexOf('order_id'), ni = ih.indexOf('nama_bahan'), si = ih.indexOf('satuan'), hi = ih.indexOf('harga_beli');
            const oids = is.getRange(2, oi+1, iLast-1, 1).getValues();
            const names = is.getRange(2, ni+1, iLast-1, 1).getValues();
            const sats = si >= 0 ? is.getRange(2, si+1, iLast-1, 1).getValues() : null;
            const hbCol = is.getRange(2, hi+1, iLast-1, 1);
            const hbVal = hbCol.getValues();
            let hbChanged = false;
            for (let i = 0; i < names.length; i++) {
              const sameSat = !sats || !sat || String(sats[i][0] || '') === sat;
              if (eligibleOrders[String(oids[i][0])] && names[i][0] === nb && sameSat && Number(hbVal[i][0]) !== syncedHarga) {
                hbVal[i][0] = syncedHarga;
                hbChanged = true;
              }
            }
            if (hbChanged) hbCol.setValues(hbVal);   // 1 kolom saja
          }
        }
        clearCache_(); return response({success:true, syncedHargaBeli: syncedHarga});
      }
      case 'updateTugasStatus': {
        const sheet = getSheet('tugas_beli');
        const r = findRowIndex(sheet,'id',data.tugasId);
        if (r>0) updateCell(sheet,r,'status',data.status);
        clearCache_(); return response({success:true});
      }
      case 'updatePengiriman': {
        const {pengirimanId, status, catatan, foto_ceklis, foto_penerima} = data;
        const sheet = getSheet('pengiriman');
        const r = findRowIndex(sheet,'id',pengirimanId);
        if (r <= 0) return response({success:false, error:'Data pengiriman tidak ditemukan.'});
        const ts = Date.now();
        const savedCeklis = foto_ceklis ? savePhotoToDrive_(foto_ceklis, 'ceklis-' + pengirimanId + '-' + ts) : '';
        const savedPenerima = foto_penerima ? savePhotoToDrive_(foto_penerima, 'penerima-' + pengirimanId + '-' + ts) : '';
        updateCell(sheet,r,'status',status);
        updateCell(sheet,r,'catatan',catatan||'');
        if (savedCeklis) updateCell(sheet,r,'foto_ceklis',savedCeklis);
        if (savedPenerima) updateCell(sheet,r,'foto_penerima',savedPenerima);

        let orderStatusUpdated = false;
        if (status==='delivered') {
          const pd=sheet.getDataRange().getValues(), ph=pd[0];
          const oid = pd[r-1][ph.indexOf('order_id')];
          if (oid) {
            const os=getSheet('orders'), or2=findRowIndex(os,'id',oid);
            if (or2>0) {
              const oH = os.getRange(1,1,1,os.getLastColumn()).getValues()[0];
              const curStatus = String(os.getRange(or2, oH.indexOf('status')+1).getValue() || '');
              // Jangan timpa status jika sudah pending_approval, approved, atau cancelled
              if (curStatus === 'draft' || curStatus === 'pending_kirim' || curStatus === '') {
                updateCell(os,or2,'status','delivered');
                orderStatusUpdated = true;
              }
            }
          }
        }
        clearCache_();
        return response({success:true, foto_ceklis: savedCeklis, foto_penerima: savedPenerima, orderStatusUpdated: orderStatusUpdated});
      }
      case 'addKerugian': {
        const {item} = data;
        let s = getSheet('kerugian');
        if (!s) { s = SpreadsheetApp.getActiveSpreadsheet().insertSheet('kerugian'); s.appendRow(['id','tanggal','nama_bahan','qty','satuan','biaya','keterangan','created_at']); }
        s.appendRow([item.id, item.tanggal, item.nama_bahan, item.qty, item.satuan, item.biaya, item.keterangan, new Date().toISOString()]);
        clearCache_(); return response({success:true});
      }
      case 'deleteKerugian': {
        const s = getSheet('kerugian');
        if (s) { const r=findRowIndex(s,'id',data.kerugianId); if(r>0) s.deleteRow(r); }
        clearCache_(); return response({success:true});
      }
      default: return response({error:'Action tidak dikenal: '+action});
    }
  } catch(err) {
    return response({success:false, error:err.toString()});
  } finally {
    try { lock.releaseLock(); } catch(e) {}
  }
}
