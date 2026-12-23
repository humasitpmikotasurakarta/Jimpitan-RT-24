// Tes logika Code.gs dengan mock Google Apps Script.
// Jalankan: node tests/code-gs.test.js
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const crypto = require('crypto');

class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet; this.row = row; this.col = col;
    this.numRows = numRows || 1; this.numCols = numCols || 1;
  }
  getValue() { return (this.sheet.rows[this.row - 1] || [])[this.col - 1]; }
  setValue(v) {
    while (this.sheet.rows.length < this.row) this.sheet.rows.push([]);
    this.sheet.rows[this.row - 1][this.col - 1] = v;
  }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const row = [];
      for (let c = 0; c < this.numCols; c++) {
        row.push((this.sheet.rows[this.row - 1 + r] || [])[this.col - 1 + c]);
      }
      out.push(row);
    }
    return out;
  }
  setValues(values) {
    values.forEach((row, r) => row.forEach((v, c) => {
      const rr = this.row + r;
      while (this.sheet.rows.length < rr) this.sheet.rows.push([]);
      this.sheet.rows[rr - 1][this.col - 1 + c] = v;
    }));
  }
  setNumberFormat() {}
}

class FakeSheet {
  constructor(rows) { this.rows = rows || []; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return this.rows.reduce((m, r) => Math.max(m, r.length), 0); }
  getDataRange() { return new FakeRange(this, 1, 1, this.rows.length, this.getLastColumn()); }
  getRange(row, col, numRows, numCols) { return new FakeRange(this, row, col, numRows, numCols); }
  appendRow(row) { this.rows.push(row.slice()); }
  deleteRow(row) { this.rows.splice(row - 1, 1); }
  deleteRows(row, count) { this.rows.splice(row - 1, count); }
}

class FakeSpreadsheet {
  constructor(sheets) { this.sheets = sheets; }
  getSheetByName(name) { return this.sheets[name] || null; }
  insertSheet(name) { this.sheets[name] = new FakeSheet([]); return this.sheets[name]; }
}

let uuidCounter = 0;
const scriptProps = {};
const scriptCache = {};
const context = {
  console,
  SpreadsheetApp: { getActiveSpreadsheet: () => context.__ss },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  PropertiesService: { getScriptProperties: () => ({
    getProperty: (k) => scriptProps[k] || null,
    setProperty: (k, v) => { scriptProps[k] = v; }
  }) },
  CacheService: { getScriptCache: () => ({
    get: (k) => scriptCache[k] || null,
    put: (k, v) => { scriptCache[k] = v; },
    remove: (k) => { delete scriptCache[k]; }
  }) },
  Utilities: {
    DigestAlgorithm: { SHA_256: 'SHA_256' },
    Charset: { UTF_8: 'UTF_8' },
    computeDigest: (algo, text) => Array.from(crypto.createHash('sha256').update(text).digest()).map(b => b > 127 ? b - 256 : b),
    computeHmacSha256Signature: (value, key) => Array.from(crypto.createHmac('sha256', key).update(value).digest()).map(b => b > 127 ? b - 256 : b),
    base64EncodeWebSafe: (input) => Buffer.from(Array.isArray(input) ? input.map(b => b & 0xff) : input).toString('base64url'),
    base64DecodeWebSafe: (input) => Array.from(Buffer.from(input, 'base64url')),
    newBlob: (bytes) => ({ getDataAsString: () => Buffer.from(bytes).toString('utf8') }),
    getUuid: () => 'uuid-' + (++uuidCounter),
    formatDate(date, tz, format) {
      const jakarta = new Date(date.getTime() + 7 * 60 * 60 * 1000);
      const pad = (n) => String(n).padStart(2, '0');
      return format
        .replace('HH', pad(jakarta.getUTCHours()))
        .replace('mm', pad(jakarta.getUTCMinutes()))
        .replace('dd', pad(jakarta.getUTCDate()))
        .replace('MM', pad(jakarta.getUTCMonth() + 1))
        .replace('yyyy', String(jakarta.getUTCFullYear()));
    }
  }
};
vm.createContext(context);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'Code.gs'), 'utf8'), context);

function makeSpreadsheet() {
  return new FakeSpreadsheet({
    Pengaturan: new FakeSheet([
      ['Key', 'Value'],
      ['PIN_ADMIN', 'rahasia-admin'],
      ['PETUGAS_LIST', JSON.stringify([
        { nama: 'Petugas NO', pin: 'pin-no', jadwalHari: 'Minggu', blokTugas: 'N, O' }
      ])],
      // Sheets mengubah "21:00" menjadi Date 1899-12-30 21:00 WIB (= 14:00 UTC)
      ['JAM_BATAS', new Date(Date.UTC(1899, 11, 30, 14, 0))]
    ]),
    Transaksi: new FakeSheet([
      ['Timestamp', 'Petugas', 'Blok', 'NoRumah', 'Tanggal', 'Nominal', 'Tipe', 'Status', 'Catatan', 'JenisIuran'],
      [new Date('2026-12-23T12:00:00Z'), 'Petugas NO', 'N', '1', '2026-12-23', 500, 'Harian', 'Bayar', '', 'Jimpitan'],
      [new Date('2026-12-23T12:00:00Z'), 'Admin', 'Operasional', 'Bensin', '2026-12-23', 20000, 'Pengeluaran', 'Keluar']
    ]),
    Tagihan: new FakeSheet([
      ['Blok', 'NoRumah', 'Bulan', 'Nominal', 'Status'],
      ['N', '2', '2026-12', 500, 'Unpaid']
    ]),
    BulananLunas: new FakeSheet([['Bulan', 'Blok', 'NoRumah']])
  });
}

function loginAdmin() {
  const res = context.verifyLogin({ role: 'admin', pin: 'rahasia-admin', remember: true });
  assert.strictEqual(res.status, 'success');
  assert.ok(res.authToken);
  return res.authToken;
}
function loginPetugas() {
  const res = context.verifyLogin({ role: 'petugas', pin: 'pin-no', remember: true });
  assert.strictEqual(res.status, 'success');
  return res.authToken;
}
function resetRateLimit() { Object.keys(scriptCache).forEach(k => delete scriptCache[k]); }

let passed = 0;
function check(name, fn) { fn(); passed++; console.log('ok -', name); }

check('jam batas dari Date 1899 dinormalisasi menjadi 21:00', () => {
  context.__ss = makeSpreadsheet();
  const settings = context.getPengaturanData(context.__ss);
  assert.strictEqual(settings.jamBatasInput, '21:00');
  assert.strictEqual(context.normalizeJamBatas('Sat Dec 30 1899 21:00:00 GMT+0707'), '21:00');
  assert.strictEqual(context.normalizeJamBatas(''), '21:00');
  assert.strictEqual('qrisConfig' in settings, false);
});

check('getAdminSettings wajib token Admin dan tidak mengirim PIN', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  assert.strictEqual(context.getAdminSettings({}).status, 'error');
  assert.strictEqual(context.getAdminSettings({ authToken: loginPetugas() }).code, 'AUTH_FORBIDDEN');
  const ok = context.getAdminSettings({ authToken: loginAdmin() });
  assert.strictEqual(ok.status, 'success');
  assert.strictEqual(ok.settings.adminPin, '');
  assert.strictEqual(ok.settings.petugasList[0].pin, '');
});

check('saveAdminSettings: PIN kosong mempertahankan PIN petugas lama (ter-hash)', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const token = loginAdmin();
  assert.strictEqual(context.saveAdminSettings({}).status, 'error');
  const ok = context.saveAdminSettings({
    authToken: token,
    adminPin: '',
    petugasList: [{ nama: 'Petugas NO', pin: '', jadwalHari: 'Senin', blokTugas: 'N' }],
    jamBatasInput: '20:30'
  });
  assert.strictEqual(ok.status, 'success');
  const settings = context.getPengaturanData(context.__ss);
  assert.ok(context.isPinHashed(settings.petugasList[0].pin));
  assert.ok(context.verifyPin(settings.petugasList[0].pin, 'pin-no'));
  assert.ok(context.isPinHashed(settings.adminPin));
  assert.ok(context.verifyPin(settings.adminPin, 'rahasia-admin'));
  assert.strictEqual(settings.jamBatasInput, '20:30');
  const baru = context.saveAdminSettings({
    authToken: token,
    petugasList: [{ nama: 'Petugas Baru', pin: '', jadwalHari: '', blokTugas: '' }]
  });
  assert.strictEqual(baru.status, 'error');
});

check('reset wajib token Admin + ketik RESET, lalu dapat dipulihkan', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const token = loginAdmin();
  assert.strictEqual(context.resetSemuaData({ authToken: token }).status, 'error');
  assert.strictEqual(context.resetSemuaData({ confirmText: 'RESET' }).status, 'error');
  assert.strictEqual(context.resetSemuaData({ authToken: loginPetugas(), confirmText: 'RESET' }).code, 'AUTH_FORBIDDEN');
  const reset = context.resetSemuaData({ authToken: token, confirmText: 'RESET' });
  assert.strictEqual(reset.status, 'success');
  assert.strictEqual(reset.archivedRows, 3);
  assert.strictEqual(context.__ss.sheets.Transaksi.rows.length, 1);
  assert.strictEqual(context.__ss.sheets.Tagihan.rows.length, 1);
  const restore = context.pulihkanResetData({ authToken: token });
  assert.strictEqual(restore.status, 'success');
  assert.strictEqual(restore.restoredRows, 3);
  assert.strictEqual(context.__ss.sheets.Transaksi.rows.length, 3);
  assert.strictEqual(Object.prototype.toString.call(context.__ss.sheets.Transaksi.rows[1][0]), '[object Date]');
  assert.strictEqual(context.pulihkanResetData({ authToken: token }).status, 'error');
});

check('arsip lewat 90 hari tidak dapat dipulihkan dan dibersihkan', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const token = loginAdmin();
  context.resetSemuaData({ authToken: token, confirmText: 'RESET' });
  const arsip = context.__ss.sheets.ArsipHapus;
  arsip.rows.forEach((r, i) => { if (i > 0) r[2] = new Date(Date.now() - 1000); });
  const restore = context.pulihkanResetData({ authToken: token });
  assert.strictEqual(restore.status, 'error');
  assert.strictEqual(arsip.rows.length, 1);
});

check('hapus pengeluaran wajib token Admin dan terarsip', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  assert.strictEqual(context.hapusPengeluaran({ rowIndex: 3 }).status, 'error');
  assert.strictEqual(context.hapusPengeluaran({ rowIndex: 3, authToken: loginPetugas() }).code, 'AUTH_FORBIDDEN');
  const ok = context.hapusPengeluaran({ rowIndex: 3, authToken: loginAdmin() });
  assert.strictEqual(ok.status, 'success');
  assert.strictEqual(context.__ss.sheets.Transaksi.rows.length, 2);
  assert.strictEqual(context.__ss.sheets.ArsipHapus.rows.length, 2);
});

check('endpoint data wajib token; petugas tidak bisa endpoint Admin', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  assert.strictEqual(context.getDashboardData('').code, 'AUTH_REQUIRED');
  assert.strictEqual(context.getLaporanData('token-palsu').code, 'AUTH_REQUIRED');
  const petugasToken = loginPetugas();
  assert.strictEqual(typeof context.getDashboardData('Petugas NO', petugasToken).totalSaldo, 'number');
  assert.strictEqual(context.lunasiTagihan({ authToken: petugasToken, blok: 'N', noRumah: '2', jumlahBayar: 500 }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.simpanPengeluaran({ authToken: petugasToken, tanggal: '2026-12-23', keterangan: 'X', nominal: 1000 }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.updateTransaksi({ authToken: petugasToken, rowIndex: 2, status: 'Kosong', nominal: 0 }).code, 'AUTH_FORBIDDEN');
});

check('simpan petugas tercatat atas nama sendiri; Admin boleh atas nama petugas', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const petugasToken = loginPetugas();
  const batch = [{ tipe: 'Harian', petugas: 'Petugas Lain', blok: 'N', noRumah: '3', tanggal: '2026-12-23', nominal: 500, status: 'Bayar', jenisIuran: 'Jimpitan' }];
  batch.authToken = petugasToken;
  assert.strictEqual(context.simpanJimpitan(batch).status, 'success');
  const rows = context.__ss.sheets.Transaksi.rows;
  assert.strictEqual(rows[rows.length - 1][1], 'Petugas NO');
  const bulananPetugas = [{ tipe: 'Bulanan', petugas: 'Petugas NO', blok: 'N', noRumah: '3', tanggal: '2026-12', nominal: 15000, status: 'Bayar', jenisIuran: 'Jimpitan' }];
  bulananPetugas.authToken = petugasToken;
  assert.strictEqual(context.simpanJimpitan(bulananPetugas).code, 'AUTH_FORBIDDEN');
  const adminToken = loginAdmin();
  const atasNama = [{ tipe: 'Harian', petugas: 'Petugas NO', blok: 'O', noRumah: '1', tanggal: '2026-12-23', nominal: 500, status: 'Bayar', jenisIuran: 'Jimpitan' }];
  atasNama.authToken = adminToken;
  assert.strictEqual(context.simpanJimpitan(atasNama).status, 'success');
  assert.strictEqual(rows[rows.length - 1][1], 'Petugas NO');
});

check('login gagal berulang dikunci sementara', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  for (let i = 0; i < 8; i++) context.verifyLogin({ role: 'admin', pin: 'salah' });
  const locked = context.verifyLogin({ role: 'admin', pin: 'rahasia-admin' });
  assert.strictEqual(locked.code, 'LOGIN_LOCKED');
  resetRateLimit();
  assert.strictEqual(context.verifyLogin({ role: 'admin', pin: 'rahasia-admin' }).status, 'success');
});

check('PIN plaintext termigrasi ke hash dan audit log tercatat tanpa PIN', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  loginAdmin();
  const settings = context.getPengaturanData(context.__ss);
  assert.ok(context.isPinHashed(settings.adminPin));
  assert.ok(context.isPinHashed(settings.petugasList[0].pin));
  const audit = context.__ss.sheets.AuditLog;
  assert.ok(audit && audit.rows.length >= 2);
  assert.ok(!JSON.stringify(audit.rows).includes('rahasia-admin'));
  assert.ok(!JSON.stringify(audit.rows).includes('pin-no'));
});

check('token gugur setelah PIN Admin diganti', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const token = loginAdmin();
  assert.strictEqual(context.saveAdminSettings({ authToken: token, adminPin: 'pin-admin-baru' }).status, 'success');
  assert.strictEqual(context.getAdminSettings({ authToken: token }).code, 'AUTH_REQUIRED');
  assert.strictEqual(context.verifyLogin({ role: 'admin', pin: 'pin-admin-baru' }).status, 'success');
});

check('pengumuman: CRUD Admin, petugas hanya lihat aktif', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.simpanPengumuman({ authToken: petugasToken, tanggal: '2026-12-24', judul: 'X', isi: 'Y' }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.simpanPengumuman({ authToken: adminToken, tanggal: '2026-12-24', judul: 'Kerja Bakti', isi: 'Minggu pagi' }).status, 'success');
  assert.strictEqual(context.simpanPengumuman({ authToken: adminToken, tanggal: '2026-12-24', judul: 'x'.repeat(121), isi: 'Y' }).status, 'error');
  let list = context.getPengumumanList({ authToken: petugasToken, includeArchived: true });
  assert.strictEqual(list.rows.length, 1);
  const rowIndex = list.rows[0].rowIndex;
  assert.strictEqual(context.ubahStatusPengumuman({ authToken: petugasToken, rowIndex, status: 'Arsip' }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.ubahStatusPengumuman({ authToken: adminToken, rowIndex, status: 'Arsip' }).status, 'success');
  assert.strictEqual(context.getPengumumanList({ authToken: petugasToken, includeArchived: true }).rows.length, 0);
  assert.strictEqual(context.getPengumumanList({ authToken: adminToken, includeArchived: true }).rows.length, 1);
  assert.strictEqual(context.hapusPengumuman({ authToken: adminToken, rowIndex }).status, 'success');
  assert.strictEqual(context.getPengumumanList({ authToken: adminToken, includeArchived: true }).rows.length, 0);
});

check('setoran: identitas petugas dipaksa, list petugas hanya miliknya, konfirmasi idempotent', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  const foto = 'data:image/jpeg;base64,' + Buffer.from('foto').toString('base64');
  assert.strictEqual(context.simpanSetoran({ authToken: petugasToken, tanggal: '2026-12-23', petugas: 'Petugas Lain', nominal: 25000, catatan: 'tunai', fotoData: foto }).status, 'success');
  assert.strictEqual(context.__ss.sheets.Setoran.rows[1][2], 'Petugas NO');
  assert.strictEqual(context.simpanSetoran({ authToken: adminToken, tanggal: '2026-12-23', petugas: 'Petugas NO', nominal: 10000 }).status, 'success');
  assert.strictEqual(context.simpanSetoran({ authToken: adminToken, tanggal: '2026-12-23', petugas: 'Tidak Ada', nominal: 10000 }).status, 'error');
  const mine = context.getSetoranList({ authToken: petugasToken, petugas: 'Petugas Lain' });
  assert.strictEqual(mine.rows.length, 2);
  assert.ok(mine.rows.every(r => r.petugas === 'Petugas NO'));
  const rowIndex = mine.rows[0].rowIndex;
  assert.strictEqual(context.konfirmasiSetoran({ authToken: petugasToken, rowIndex }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.konfirmasiSetoran({ authToken: adminToken, rowIndex }).status, 'success');
  const again = context.konfirmasiSetoran({ authToken: adminToken, rowIndex });
  assert.strictEqual(again.status, 'success');
  assert.strictEqual(again.alreadyConfirmed, true);
  const auditJson = JSON.stringify(context.__ss.sheets.AuditLog.rows);
  assert.ok(!auditJson.includes('data:image'));
});

check('setoran: foto invalid dan terlalu besar ditolak', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.simpanSetoran({ authToken: petugasToken, tanggal: '2026-12-23', nominal: 5000, fotoData: 'data:text/html;base64,PHNjcmlwdD4=' }).status, 'error');
  const big = 'data:image/jpeg;base64,' + 'A'.repeat(46000);
  assert.strictEqual(context.simpanSetoran({ authToken: petugasToken, tanggal: '2026-12-23', nominal: 5000, fotoData: big }).status, 'error');
});

check('getAuditLog Admin saja dan filter pelaku/tanggal bekerja', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.getAuditLog({ authToken: petugasToken }).code, 'AUTH_FORBIDDEN');
  const all = context.getAuditLog({ authToken: adminToken });
  assert.strictEqual(all.status, 'success');
  assert.ok(all.rows.length >= 2);
  assert.ok(all.rows[0].aksi && all.rows[0].pelaku !== undefined && all.rows[0].waktu);
  const onlyAdmin = context.getAuditLog({ authToken: adminToken, pelaku: 'Admin' });
  assert.ok(onlyAdmin.rows.every(r => r.pelaku === 'Admin'));
  const none = context.getAuditLog({ authToken: adminToken, tanggal: '2000-01-01' });
  assert.strictEqual(none.rows.length, 0);
});

check('reset mengarsipkan setoran dan pulihkan mengembalikannya; pengumuman/audit tidak direset', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  context.simpanSetoran({ authToken: adminToken, tanggal: '2026-12-23', petugas: 'Petugas NO', nominal: 15000 });
  context.simpanPengumuman({ authToken: adminToken, tanggal: '2026-12-24', judul: 'Info', isi: 'Tetap ada' });
  const auditBefore = context.__ss.sheets.AuditLog.rows.length;
  const reset = context.resetSemuaData({ authToken: adminToken, confirmText: 'RESET' });
  assert.strictEqual(reset.status, 'success');
  assert.strictEqual(context.__ss.sheets.Setoran.rows.length, 1);
  assert.strictEqual(context.__ss.sheets.Pengumuman.rows.length, 2);
  assert.ok(context.__ss.sheets.AuditLog.rows.length > auditBefore);
  const restore = context.pulihkanResetData({ authToken: adminToken });
  assert.strictEqual(restore.status, 'success');
  assert.strictEqual(context.__ss.sheets.Setoran.rows.length, 2);
  assert.strictEqual(context.__ss.sheets.Setoran.rows[1][2], 'Petugas NO');
});


console.log('\n' + passed + ' tes lulus');
