// Uji otomatis keamanan & aturan data backend apps-script/Code.gs dan frontend index.html
// Jalankan: node tests/auth.test.js (hanya memakai modul bawaan Node.js, tanpa data asli)

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');
const assert = require('assert');

const ROOT = path.join(__dirname, '..');
const CODE_PATH = path.join(ROOT, 'apps-script', 'Code.gs');
const HTML_PATH = path.join(ROOT, 'index.html');
const CONFIG_EXAMPLE_PATH = path.join(ROOT, 'config.example.js');
const README_PATH = path.join(ROOT, 'README.md');

function makeEnv() {
  const book = {};
  const cacheStore = {};

  function makeSheet(name) {
    return {
      getDataRange: () => ({
        getValues: () => (book[name] || []).map(r => r.slice()),
      }),
      getLastRow: () => (book[name] || []).length,
      getLastColumn: () => ((book[name] && book[name][0]) ? book[name][0].length : 0),
      getRange: (r, c, nr = 1, nc = 1) => ({
        getValues: () => {
          const out = [];
          for (let i = 0; i < nr; i++) {
            const row = book[name][r - 1 + i] || [];
            const sliced = [];
            for (let j = 0; j < nc; j++) sliced.push(row[c - 1 + j] === undefined ? '' : row[c - 1 + j]);
            out.push(sliced);
          }
          return out;
        },
        setValue: (v) => {
          while (book[name].length < r) book[name].push([]);
          book[name][r - 1][c - 1] = v;
        },
        setValues: (vals) => {
          vals.forEach((row, i) => {
            while (book[name].length < r + i) book[name].push([]);
            row.forEach((v, j) => { book[name][r - 1 + i][c - 1 + j] = v; });
          });
        },
        clearContent: () => {
          for (let i = 0; i < nr; i++) {
            if (book[name][r - 1 + i]) {
              for (let j = 0; j < nc; j++) book[name][r - 1 + i][c - 1 + j] = '';
            }
          }
          while (book[name].length > 0 && book[name][book[name].length - 1].every(v => v === '')) {
            book[name].pop();
          }
        },
      }),
      appendRow: (row) => { book[name].push(row.slice()); },
      deleteRow: (rowNum) => { book[name].splice(rowNum - 1, 1); },
      insertColumnAfter: (col) => {
        (book[name] || []).forEach(row => row.splice(col, 0, ''));
      },
    };
  }

  const ss = {
    getSheetByName: (n) => (book[n] ? makeSheet(n) : null),
    insertSheet: (n) => { book[n] = []; return makeSheet(n); },
  };

  const sandbox = {
    console,
    Date,
    Math,
    JSON,
    Number,
    String,
    Array,
    Object,
    RegExp,
    Error,
    parseInt,
    parseFloat,
    isNaN,
    Infinity,
    Logger: { log: () => {} },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      flush: () => {},
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => (Object.prototype.hasOwnProperty.call(cacheStore, k) ? cacheStore[k] : null),
        getAll: (ks) => {
          const out = {};
          (ks || []).forEach(k => { if (Object.prototype.hasOwnProperty.call(cacheStore, k)) out[k] = cacheStore[k]; });
          return out;
        },
        put: (k, v) => { cacheStore[k] = String(v); },
        putAll: (map) => { Object.keys(map || {}).forEach(k => { cacheStore[k] = String(map[k]); }); },
        remove: (k) => { delete cacheStore[k]; },
        removeAll: (ks) => { (ks || []).forEach(k => { delete cacheStore[k]; }); },
      }),
    },
    LockService: {
      getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }),
    },
    ContentService: {
      createTextOutput: (s) => ({
        _text: s,
        setMimeType() { return this; },
      }),
      MimeType: { JSON: 'application/json' },
    },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' },
      computeDigest: (_alg, bytes) => {
        const buf = Buffer.from(bytes.map(b => b & 255));
        return Array.from(crypto.createHash('sha256').update(buf).digest()).map(b => (b > 127 ? b - 256 : b));
      },
      newBlob: (s) => ({
        getBytes: () => Array.from(Buffer.from(String(s), 'utf8')).map(b => (b > 127 ? b - 256 : b)),
      }),
      base64EncodeWebSafe: (bytes) =>
        Buffer.from(bytes.map(b => b & 255)).toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      getUuid: () => crypto.randomUUID(),
      sleep: () => {},
    },
  };

  vm.createContext(sandbox);
  vm.runInContext(fs.readFileSync(CODE_PATH, 'utf8'), sandbox, { filename: 'Code.gs' });

  const callGet = (params) => JSON.parse(sandbox.doGet({ parameter: params || {} })._text);
  const callPost = (body) => JSON.parse(sandbox.doPost({ postData: { contents: JSON.stringify(body) } })._text);

  return { sandbox, book, cacheStore, callGet, callPost };
}

let passed = 0;
function test(name, fn) {
  try {
    fn();
    passed++;
    console.log('✓', name);
  } catch (err) {
    console.error('✗', name);
    console.error('  ', err.message || err);
    process.exitCode = 1;
  }
}

// 1. Inisialisasi tanpa akun bawaan + buatAdminAwal + hash bergaram
test('inisialisasi() membuat struktur sheet tanpa akun atau sandi bawaan', () => {
  const { sandbox, book } = makeEnv();
  sandbox.inisialisasi();
  assert.ok(book.sessions && book.sessions[0][0] === 'token', 'sheet sessions harus terbentuk');
  assert.strictEqual(book.users.length, 1, 'users hanya boleh berisi header tanpa akun bawaan');
});

test('buatAdminAwal() menolak sandi pendek dan menyimpan hash bergaram (bukan teks biasa)', () => {
  const { sandbox, book } = makeEnv();
  sandbox.inisialisasi();
  assert.throws(() => sandbox.buatAdminAwal('adm_uji', '123', 'Admin Uji'));
  sandbox.buatAdminAwal('adm_uji', 'SandiUji#01', 'Admin Uji');
  const stored = book.users[1][2];
  assert.ok(stored.startsWith('h1$'), 'sandi harus berformat hash h1$');
  assert.notStrictEqual(stored, 'SandiUji#01', 'sandi tidak boleh teks biasa');
  // Hash untuk sandi sama harus menghasilkan garam berbeda
  sandbox.buatAdminAwal('adm_uji2', 'SandiUji#01', 'Admin Uji 2');
  assert.notStrictEqual(book.users[1][2], book.users[2][2], 'garam hash harus unik per akun');
});

// 2. doGet ditolak untuk login dan semua aksi data
test('doGet menolak login, init, dan seluruh aksi data (token/sandi tidak lewat URL)', () => {
  const { sandbox, callGet } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm_uji', 'SandiUji#01', 'Admin Uji');

  const ping = callGet({ action: 'ping' });
  assert.strictEqual(ping.ok, true);

  const blocked = ['login', 'getAll', 'getLaporan', 'getUsers', 'getOrders', 'getTugasBeli', 'getPengiriman', 'getKerugian', 'init'];
  for (const act of blocked) {
    const res = callGet({ action: act, username: 'adm_uji', password: 'SandiUji#01' });
    assert.strictEqual(res.success, false, `doGet ${act} wajib ditolak`);
    assert.strictEqual(res.unauthorized, true, `doGet ${act} wajib unauthorized`);
  }
});

// 3. Semua aksi doPost tanpa token atau token palsu ditolak
test('Seluruh aksi doPost selain login ditolak tanpa sesi atau dengan token palsu', () => {
  const { sandbox, callPost } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm_uji', 'SandiUji#01', 'Admin Uji');

  const protectedActions = [
    { action: 'logout' },
    { action: 'changePassword', oldPassword: 'a', newPassword: 'bbbbbb' },
    { action: 'getAll' },
    { action: 'getLaporan', dari: '2026-12-01', sampai: '2026-12-19' },
    { action: 'getUsers' },
    { action: 'getOrders' },
    { action: 'getTugasBeli' },
    { action: 'getPengiriman' },
    { action: 'getKerugian' },
    { action: 'addUser', user: { username: 'x', password: 'PasswordX', role: 'staf_beli', name: 'X' } },
    { action: 'deleteUser', userId: 'u1' },
    { action: 'addOrder', order: { id: 'ord-1', dapur_id: 'cipaku2', tanggal_order: '2026-12-18', tanggal_kirim: '2026-12-19', status: 'draft', items: [{ nama: 'Wortel', qty: 10, satuan: 'kg', harga_jual: 12000 }] } },
    { action: 'updateOrderStatus', orderId: 'ord-1', status: 'approved' },
    { action: 'deleteOrder', orderId: 'ord-1' },
    { action: 'updateHargaJual', itemId: 'item-1', hargaJual: 10000 },
    { action: 'updateOrderItems', items: [] },
    { action: 'submitForApproval', orderId: 'ord-1' },
    { action: 'approveOrder', orderId: 'ord-1' },
    { action: 'rejectOrder', orderId: 'ord-1' },
    { action: 'saveTugasBeli', tanggal: '2026-12-19', tugas: [] },
    { action: 'updateHargaBeli', tugasId: 't-1', hargaBeli: 9000 },
    { action: 'updateTugasStatus', tugasId: 't-1', status: 'bought' },
    { action: 'updatePengiriman', pengirimanId: 'p-1', status: 'delivered' },
    { action: 'addKerugian', item: { id: 'k-1', tanggal: '2026-12-19', nama_bahan: 'Bensin', biaya: 50000 } },
    { action: 'deleteKerugian', kerugianId: 'k-1' },
  ];

  for (const payload of protectedActions) {
    const rNoToken = callPost(payload);
    assert.strictEqual(rNoToken.success, false, `POST tanpa token ${payload.action} harus ditolak`);
    assert.strictEqual(rNoToken.unauthorized, true, `POST tanpa token ${payload.action} harus unauthorized`);

    const rBadToken = callPost({ ...payload, token: 'token-palsu-000' });
    assert.strictEqual(rBadToken.success, false, `POST token palsu ${payload.action} harus ditolak`);
    assert.strictEqual(rBadToken.unauthorized, true, `POST token palsu ${payload.action} harus unauthorized`);
  }
});

// 4. Batas percobaan login gagal (rate limiting)
test('Batas percobaan login gagal menahan akun setelah 5 kali salah sandi', () => {
  const { sandbox, callPost } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm_limit', 'SandiBenar#99', 'Admin Limit');

  for (let i = 0; i < 5; i++) {
    const r = callPost({ action: 'login', username: 'adm_limit', password: 'salah-' + i });
    assert.strictEqual(r.success, false);
  }
  // Percobaan ke-6 harus ditolak meski sandi benar
  const locked = callPost({ action: 'login', username: 'adm_limit', password: 'SandiBenar#99' });
  assert.strictEqual(locked.success, false);
  assert.ok(/terlalu banyak/i.test(locked.message), 'harus mengembalikan pesan blokir sementara');
});

// 5. Pencabutan sesi: logout, hapus user, dan sesi kedaluwarsa > 30 hari
test('Sesi dicabut seketika saat logout, user dihapus, atau kedaluwarsa > 30 hari', () => {
  const { sandbox, book, cacheStore, callPost } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm_sesi', 'SandiAdmin#1', 'Admin Sesi');

  const log1 = callPost({ action: 'login', username: 'adm_sesi', password: 'SandiAdmin#1' });
  assert.strictEqual(log1.success, true);
  assert.ok(log1.token);

  // Logout mencabut sesi
  const out = callPost({ action: 'logout', token: log1.token });
  assert.strictEqual(out.success, true);
  const afterOut = callPost({ action: 'getAll', token: log1.token });
  assert.strictEqual(afterOut.unauthorized, true, 'token setelah logout wajib ditolak');

  // Login baru, lalu paksa tanggal sesi jadi 31 hari lalu dan bersihkan cache
  const log2 = callPost({ action: 'login', username: 'adm_sesi', password: 'SandiAdmin#1' });
  book.sessions[book.sessions.length - 1][2] = new Date(Date.now() - 31 * 86400000).toISOString();
  delete cacheStore['sesi_' + log2.token];
  const afterExp = callPost({ action: 'getAll', token: log2.token });
  assert.strictEqual(afterExp.unauthorized, true, 'sesi > 30 hari wajib ditolak');
});

// 6. Migrasi hash sandi lama & upgrade otomatis saat login
test('migrasiHashPassword() dan auto-upgrade login mengubah sandi teks biasa ke hash', () => {
  const { sandbox, book, callPost } = makeEnv();
  sandbox.inisialisasi();
  book.users.push(['u-legacy1', 'lama1', 'sandilama1', 'operator', 'User Lama 1']);
  book.users.push(['u-legacy2', 'lama2', 'sandilama2', 'staf_kirim', 'User Lama 2']);

  // Login langsung auto-upgrade lama1
  const l1 = callPost({ action: 'login', username: 'lama1', password: 'sandilama1' });
  assert.strictEqual(l1.success, true);
  assert.ok(book.users[1][2].startsWith('h1$'), 'login harus otomatis meng-hash sandi lama');

  // Migrasi massal meng-hash lama2 tanpa merusak lama1
  const h1Before = book.users[1][2];
  sandbox.migrasiHashPassword();
  assert.strictEqual(book.users[1][2], h1Before, 'hash lama tidak boleh ditimpa ulang');
  assert.ok(book.users[2][2].startsWith('h1$'), 'migrasiHashPassword harus meng-hash baris teks biasa');
  const l2 = callPost({ action: 'login', username: 'lama2', password: 'sandilama2' });
  assert.strictEqual(l2.success, true, 'akun hasil migrasi tetap bisa login');
});

// 7. Penegakan RBAC, penyaringan data per peran, dan isolasi cache
test('RBAC server dan isolasi cache melindungi aksi admin, harga beli, dan kepemilikan tugas', () => {
  const { sandbox, callPost } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm', 'SandiAdm#1', 'Admin');
  const admTok = callPost({ action: 'login', username: 'adm', password: 'SandiAdm#1' }).token;

  // Buat akun tiap peran dengan contoh buatan
  assert.strictEqual(callPost({ action: 'addUser', token: admTok, user: { id: 'u-op', username: 'op_uji', password: 'SandiOp#1', role: 'operator', name: 'Op Uji' } }).success, true);
  assert.strictEqual(callPost({ action: 'addUser', token: admTok, user: { id: 'u-sb1', username: 'beli1', password: 'SandiSb#1', role: 'staf_beli', name: 'Beli 1' } }).success, true);
  assert.strictEqual(callPost({ action: 'addUser', token: admTok, user: { id: 'u-sb2', username: 'beli2', password: 'SandiSb#2', role: 'staf_beli', name: 'Beli 2' } }).success, true);
  assert.strictEqual(callPost({ action: 'addUser', token: admTok, user: { id: 'u-sk', username: 'kirim1', password: 'SandiSk#1', role: 'staf_kirim', name: 'Kirim 1' } }).success, true);
  assert.strictEqual(callPost({ action: 'addUser', token: admTok, user: { id: 'u-ceo', username: 'ceo_uji', password: 'SandiCeo#1', role: 'ceo', name: 'CEO Uji' } }).success, true);

  const opTok = callPost({ action: 'login', username: 'op_uji', password: 'SandiOp#1' }).token;
  const sb1Tok = callPost({ action: 'login', username: 'beli1', password: 'SandiSb#1' }).token;
  const sb2Tok = callPost({ action: 'login', username: 'beli2', password: 'SandiSb#2' }).token;
  const skTok = callPost({ action: 'login', username: 'kirim1', password: 'SandiSk#1' }).token;
  const ceoTok = callPost({ action: 'login', username: 'ceo_uji', password: 'SandiCeo#1' }).token;

  // Operator buat 2 order (1 draft, 1 nanti di-approve)
  assert.strictEqual(callPost({
    action: 'addOrder', token: opTok,
    order: { id: 'ord-draft', dapur_id: 'cipaku2', tanggal_order: '2026-12-18', tanggal_kirim: '2026-12-19', status: 'draft', items: [{ nama: 'Wortel', qty: 10, satuan: 'kg', harga_jual: 15000, harga_beli: 11000 }] },
  }).success, true);
  assert.strictEqual(callPost({
    action: 'addOrder', token: opTok,
    order: { id: 'ord-ok', dapur_id: 'mekarsari', tanggal_order: '2026-12-18', tanggal_kirim: '2026-12-19', status: 'draft', items: [{ nama: 'Kentang', qty: 20, satuan: 'kg', harga_jual: 18000, harga_beli: 14000 }] },
  }).success, true);

  // Operator tidak boleh approve order atau hapus admin atau buat admin
  assert.strictEqual(callPost({ action: 'approveOrder', token: opTok, orderId: 'ord-ok' }).forbidden, true);
  assert.strictEqual(callPost({ action: 'deleteOrder', token: opTok, orderId: 'ord-ok' }).forbidden, true);
  assert.strictEqual(callPost({ action: 'addUser', token: opTok, user: { username: 'adm2', password: 'SandiAdm#2', role: 'admin', name: 'Admin Palsu' } }).forbidden, true);
  assert.strictEqual(callPost({ action: 'deleteUser', token: opTok, userId: 'u-ceo' }).forbidden, true);

  // Admin approve ord-ok
  assert.strictEqual(callPost({ action: 'approveOrder', token: admTok, orderId: 'ord-ok' }).success, true);

  // Admin memanggil getAll (mengisi cache admin)
  const admAll = callPost({ action: 'getAll', token: admTok });
  assert.strictEqual(admAll.orders.length, 2);
  assert.strictEqual(admAll.orders[0].items[0].harga_beli, 11000);

  // Staf kirim memanggil getAll — cache admin TIDAK boleh bocor, harga_beli & harga_jual wajib disembunyikan
  const skAll = callPost({ action: 'getAll', token: skTok });
  assert.strictEqual(skAll.orders[0].items[0].harga_beli, undefined, 'staf_kirim tidak boleh melihat harga_beli');
  assert.strictEqual(skAll.orders[0].items[0].harga_jual, undefined, 'staf_kirim tidak boleh melihat harga_jual');
  assert.strictEqual(skAll.kerugian.length, 0);

  // CEO hanya melihat order approved (bukan draft) dan tidak boleh menulis data
  const ceoAll = callPost({ action: 'getAll', token: ceoTok });
  assert.strictEqual(ceoAll.orders.length, 1);
  assert.strictEqual(ceoAll.orders[0].id, 'ord-ok');
  assert.strictEqual(callPost({ action: 'addKerugian', token: ceoTok, item: { id: 'k-ceo', tanggal: '2026-12-19', nama_bahan: 'Tes', biaya: 1000 } }).forbidden, true);

  // Staf beli hanya boleh mengubah tugas miliknya sendiri
  assert.strictEqual(callPost({
    action: 'saveTugasBeli', token: opTok, tanggal: '2026-12-19',
    tugas: [{ id: 'tgs-1', tanggal: '2026-12-19', staf_id: 'beli1', nama_bahan: 'Wortel', qty: 10, satuan: 'kg' }],
  }).success, true);
  assert.strictEqual(callPost({ action: 'updateHargaBeli', token: sb2Tok, tugasId: 'tgs-1', hargaBeli: 9500 }).forbidden, true);
  assert.strictEqual(callPost({ action: 'updateHargaBeli', token: sb1Tok, tugasId: 'tgs-1', hargaBeli: 9500 }).success, true);

  // Hapus user mencabut sesinya seketika
  assert.strictEqual(callPost({ action: 'deleteUser', token: opTok, userId: 'u-sb2' }).success, true);
  assert.strictEqual(callPost({ action: 'getAll', token: sb2Tok }).unauthorized, true);
});

// 8. Aturan uang & anti-duplikat (AGENTS.md)
test('Aturan uang: cegah duplikat ID order/pengeluaran, pembulatan rupiah, dan parse ribuan RAB', () => {
  const { sandbox, book, callPost } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm_uang', 'SandiUang#1', 'Admin Uang');
  const tok = callPost({ action: 'login', username: 'adm_uang', password: 'SandiUang#1' }).token;

  const ord = {
    id: 'ord-unik-1', dapur_id: 'cipaku2', tanggal_order: '2026-12-18', tanggal_kirim: '2026-12-19', status: 'draft',
    items: [{ nama: 'Beras', qty: 2.5, satuan: 'kg', harga_jual: 14500.6, harga_beli: 12999.4 }],
  };
  assert.strictEqual(callPost({ action: 'addOrder', token: tok, order: ord }).success, true);
  // Posting ulang ID sama ditolak (tidak ada posting ganda)
  const dup = callPost({ action: 'addOrder', token: tok, order: ord });
  assert.strictEqual(dup.success, false, 'ID order ganda wajib ditolak');
  // Pembulatan rupiah tersimpan bersih
  assert.strictEqual(book.order_items[1][5], 14501);
  assert.strictEqual(book.order_items[1][6], 12999);

  // Pengeluaran duplikat ditolak & dibulatkan
  const k = { id: 'krgn-unik-1', tanggal: '2026-12-19', nama_bahan: 'BBM', qty: 0, satuan: '', biaya: 50000.7, keterangan: '' };
  assert.strictEqual(callPost({ action: 'addKerugian', token: tok, item: k }).success, true);
  assert.strictEqual(callPost({ action: 'addKerugian', token: tok, item: k }).success, false, 'ID pengeluaran ganda wajib ditolak');
  assert.strictEqual(book.kerugian[1][5], 50001);

  // Uji fungsi parseRAB di index.html untuk angka ribuan titik & koma desimal
  const html = fs.readFileSync(HTML_PATH, 'utf8');
  const m = html.match(/function parseRAB\(t\)\{[^\n]+\}/);
  assert.ok(m, 'fungsi parseRAB harus ditemukan di index.html');
  const parseRAB = vm.runInNewContext(`(${m[0]})`);
  const parsed = parseRAB('Beras\t2,5\tkg\tRp 15.000\nWortel\t10\tkg\t12.500\n');
  assert.strictEqual(parsed.length, 2);
  assert.strictEqual(parsed[0].qty, 2.5);
  assert.strictEqual(parsed[0].harga_jual, 15000);
  assert.strictEqual(parsed[1].qty * parsed[1].harga_jual, 125000);
});

// 9. Pemindaian statis: tidak ada endpoint, akun bawaan, token URL, atau data pribadi di repo publik
test('Pemindaian statis: tidak ada URL endpoint, sandi bawaan, panggilan api.get, atau nomor HP pribadi', () => {
  const files = [CODE_PATH, HTML_PATH, CONFIG_EXAMPLE_PATH, README_PATH];
  for (const f of files) {
    const txt = fs.readFileSync(f, 'utf8');
    assert.ok(!/script\.google\.com\/macros/i.test(txt), `URL Apps Script tidak boleh tertulis di ${path.basename(f)}`);
    assert.ok(!/08\d{8,}/.test(txt), `Nomor HP pribadi tidak boleh tertulis di ${path.basename(f)}`);
  }
  const code = fs.readFileSync(CODE_PATH, 'utf8');
  assert.ok(!/usersSheet\.appendRow/i.test(code), 'inisialisasi() tidak boleh mengisi akun bawaan');
  const html = fs.readFileSync(HTML_PATH, 'utf8');
  assert.ok(!/api\.get\s*\(/.test(html), 'index.html tidak boleh lagi memakai api.get()');
});

// 10. Tahap 5b: Penghubung faktur Koperasi -> Nota Draf AppGizi (tanpa harga_beli/margin) & Rekonsiliasi Bulanan
test('Tahap 5b: kirimFakturKeAppGizi hanya kirim hargaJual (nol harga_beli/margin), cek RBAC, & rekonsiliasi selisih', () => {
  const { sandbox, callPost } = makeEnv();
  sandbox.inisialisasi();
  sandbox.buatAdminAwal('adm_bridge', 'SandiBridge#1', 'Admin Bridge');
  const admTok = callPost({ action: 'login', username: 'adm_bridge', password: 'SandiBridge#1' }).token;

  // Buat akun staf_beli untuk uji penolakan RBAC bridge
  callPost({ action: 'addUser', token: admTok, user: { id: 'u-sb-b', username: 'beli_b', password: 'SandiBeli#1', role: 'staf_beli', name: 'Staf Beli' } });
  const sbTok = callPost({ action: 'login', username: 'beli_b', password: 'SandiBeli#1' }).token;

  // Pasang mock PropertiesService & UrlFetchApp
  const sentCalls = [];
  sandbox.PropertiesService = {
    getScriptProperties: () => ({
      getProperty: (k) => (k === 'APPGIZI_API_URL' ? 'https://appgizi.contoh.local' : k === 'KOPERASI_BRIDGE_TOKEN' ? 'token-uji-bridge-minimal-24-karakter' : ''),
    }),
  };
  sandbox.UrlFetchApp = {
    fetch: (url, opts) => {
      sentCalls.push({ url, opts });
      if (url.includes('/nota-draf')) {
        return {
          getResponseCode: () => 201,
          getContentText: () => JSON.stringify({ ok: true, status: 'DRAF' }),
        };
      }
      return {
        getResponseCode: () => 200,
        getContentText: () =>
          JSON.stringify({
            notaList: [
              { noNota: 'KOP-20261216-CPK2-001', dapur: { kode: 'CPK2' }, total: 650000, status: 'FINAL' },
            ],
          }),
      };
    },
  };

  // Buat order dengan harga_beli & harga_jual, lalu approve
  const ord = {
    id: 'ord-bridge-1',
    dapur_id: 'cipaku2',
    tanggal_order: '2026-12-15',
    tanggal_kirim: '2026-12-16',
    status: 'draft',
    items: [{ nama: 'Beras Premium', qty: 50, satuan: 'kg', harga_jual: 14500, harga_beli: 12000 }],
  };
  assert.strictEqual(callPost({ action: 'addOrder', token: admTok, order: ord }).success, true);
  assert.strictEqual(callPost({ action: 'approveOrder', token: admTok, orderId: 'ord-bridge-1' }).success, true);

  // Staf beli ditolak mengirim faktur ke AppGizi
  assert.strictEqual(
    callPost({ action: 'kirimFakturKeAppGizi', token: sbTok, orderId: 'ord-bridge-1', periodeKode: '2026-31' }).forbidden,
    true
  );

  // Admin kirim faktur -> sukses & payload 100% bebas harga_beli / margin
  const sentRes = callPost({
    action: 'kirimFakturKeAppGizi',
    token: admTok,
    orderId: 'ord-bridge-1',
    periodeKode: '2026-31',
  });
  assert.strictEqual(sentRes.success, true);
  assert.strictEqual(sentRes.noFaktur, 'KOP-20261216-CPK2-001');
  assert.strictEqual(sentCalls.length, 1);
  const rawPayload = sentCalls[0].opts.payload;
  assert.ok(!/harga_beli|hargaBeli|margin/i.test(rawPayload), 'Payload keluar ke AppGizi dilarang mengandung harga_beli/margin');
  const parsedOut = JSON.parse(rawPayload);
  assert.strictEqual(parsedOut.dapurKode, 'CPK2');
  assert.strictEqual(parsedOut.items[0].hargaJual, 14500);
  assert.strictEqual(sentCalls[0].opts.headers.Authorization, 'Bearer token-uji-bridge-minimal-24-karakter');

  // Uji rekonsiliasi bulanan: faktur KOP = 50 * 14.500 = 725.000 vs nota dapur = 650.000 -> selisih 75.000
  const rekonRes = callPost({ action: 'getRekonsiliasiBulanan', token: admTok, bulan: '2026-12' });
  assert.strictEqual(rekonRes.success, true);
  assert.strictEqual(rekonRes.hasil.totalFakturKoperasi, 725000);
  assert.strictEqual(rekonRes.hasil.totalNotaDapurFinal, 650000);
  assert.strictEqual(rekonRes.hasil.selisihTotal, 75000);
  assert.strictEqual(rekonRes.hasil.daftarSelisih.length, 1);
  assert.strictEqual(rekonRes.hasil.daftarSelisih[0].status, 'SELISIH_NOMINAL');
});

if (!process.exitCode) {
  console.log(`\nSemua ${passed} pengujian keamanan & aturan data LULUS.`);
}
