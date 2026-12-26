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
  assert.strictEqual(context.updateTransaksi({ authToken: petugasToken, rowIndex: 3, status: 'Keluar', nominal: 20000 }).code, 'AUTH_FORBIDDEN');
});

check('edit riwayat: petugas hanya baris Harian miliknya, Admin tetap bisa semua', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const petugasToken = loginPetugas();
  const adminToken = loginAdmin();
  const rows = context.__ss.sheets.Transaksi.rows;
  rows.push(
    [new Date('2026-12-23T12:00:00Z'), 'Petugas LM', 'L', '1', '2026-12-23', 500, 'Harian', 'Bayar', 'milik LM', 'Jimpitan'],
    [new Date('2026-12-23T12:00:00Z'), 'Admin', 'N', '2', '2026-12-23', 500, 'Pelunasan', 'Lunas', '', 'Jimpitan'],
    [new Date('2026-12-23T12:00:00Z'), 'Petugas NO', 'N', '3', '2026-12-23', 15000, 'Bulanan', 'Bayar', '', 'Jimpitan']
  );

  const kosong = context.updateTransaksi({
    authToken: petugasToken, rowIndex: 2, status: 'Kosong', nominal: 999, catatan: '  rumah kosong  '
  });
  assert.strictEqual(kosong.status, 'success');
  assert.strictEqual(rows[1][5], 0);
  assert.strictEqual(rows[1][7], 'Kosong');
  assert.strictEqual(rows[1][8], 'rumah kosong');
  let tagihanN1 = context.__ss.sheets.Tagihan.rows.filter(r => r[0] === 'N' && String(r[1]) === '1');
  assert.strictEqual(tagihanN1.length, 1);
  assert.strictEqual(tagihanN1[0][4], 'Unpaid');

  const bayarLagi = context.updateTransaksi({
    authToken: petugasToken, rowIndex: 2, status: 'Bayar', nominal: 500, catatan: 'sudah bayar'
  });
  assert.strictEqual(bayarLagi.status, 'success');
  assert.strictEqual(rows[1][5], 500);
  assert.strictEqual(rows[1][7], 'Bayar');
  assert.strictEqual(rows[1][8], 'sudah bayar');
  tagihanN1 = context.__ss.sheets.Tagihan.rows.filter(r => r[0] === 'N' && String(r[1]) === '1');
  assert.strictEqual(tagihanN1[0][4], 'Paid');

  const sebelumDitolak = JSON.stringify(rows);
  [3, 4, 5, 6].forEach(rowIndex => {
    const ditolak = context.updateTransaksi({
      authToken: petugasToken, rowIndex, status: 'Kosong', nominal: 0, catatan: 'coba ubah'
    });
    assert.strictEqual(ditolak.code, 'AUTH_FORBIDDEN');
    assert.ok(ditolak.message.includes('atas namanya sendiri'));
  });
  assert.strictEqual(JSON.stringify(rows), sebelumDitolak);

  assert.strictEqual(context.updateTransaksi({
    authToken: petugasToken, rowIndex: 2, status: 'Lunas', nominal: 500
  }).status, 'error');
  assert.strictEqual(context.updateTransaksi({
    authToken: petugasToken, rowIndex: 2, status: 'Bayar', nominal: -1
  }).status, 'error');
  assert.strictEqual(JSON.stringify(rows), sebelumDitolak);

  assert.strictEqual(context.updateTransaksi({
    authToken: adminToken, rowIndex: 4, status: 'Kosong', nominal: 999, catatan: 'koreksi Admin'
  }).status, 'success');
  assert.strictEqual(rows[3][5], 0);
  assert.strictEqual(rows[3][7], 'Kosong');
  assert.strictEqual(context.updateTransaksi({
    authToken: adminToken, rowIndex: 5, status: 'Lunas', nominal: 500
  }).status, 'success');
  assert.strictEqual(rows[4][7], 'Lunas');

  const auditEditPetugas = context.__ss.sheets.AuditLog.rows.find(r =>
    r[1] === 'petugas' && r[2] === 'Petugas NO' && r[3] === 'update_transaksi' &&
    r[4].includes('"pemilikBaris":"Petugas NO"'));
  assert.ok(auditEditPetugas);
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


check('anggaran: simpan, realisasi, over-budget, petugas ditolak', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.getAnggaran({}).code, 'AUTH_REQUIRED');
  assert.strictEqual(context.getAnggaran({ authToken: petugasToken, bulan: '2026-12' }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.simpanAnggaran({ authToken: petugasToken, bulan: '2026-12', items: [{ kategori: 'Operasional', nominal: 15000 }] }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.simpanAnggaran({ authToken: adminToken, bulan: '2026-12', items: [{ kategori: 'TidakAda', nominal: 1 }] }).status, 'error');
  const ok = context.simpanAnggaran({ authToken: adminToken, bulan: '2026-12', items: [
    { kategori: 'Operasional', nominal: 15000 }, { kategori: 'Ronda', nominal: 50000 }
  ] });
  assert.strictEqual(ok.status, 'success');
  const got = context.getAnggaran({ authToken: adminToken, bulan: '2026-12' });
  const op = got.rows.find(r => r.kategori === 'Operasional');
  assert.strictEqual(op.anggaran, 15000);
  assert.strictEqual(op.realisasi, 20000);
  assert.strictEqual(op.sisa, -5000);
  assert.strictEqual(op.over, true);
  assert.strictEqual(got.totalAnggaran, 65000);
  // upsert tidak mendobel baris
  context.simpanAnggaran({ authToken: adminToken, bulan: '2026-12', items: [{ kategori: 'Operasional', nominal: 25000 }] });
  assert.strictEqual(context.getAnggaran({ authToken: adminToken, bulan: '2026-12' }).rows.find(r => r.kategori === 'Operasional').over, false);
});

check('aset: CRUD, pinjam stok, kembali idempotent, nonaktif soft-delete', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.getAsetList({}).code, 'AUTH_REQUIRED');
  assert.strictEqual(context.simpanAset({ authToken: petugasToken, nama: 'Tenda', jumlah: 2 }).code, 'AUTH_FORBIDDEN');
  const tambah = context.simpanAset({ authToken: adminToken, nama: 'Tenda', kategori: 'Acara', jumlah: 2, kondisi: 'Baik', lokasi: 'Balai RT', catatan: '' });
  assert.strictEqual(tambah.status, 'success');
  let list = context.getAsetList({ authToken: petugasToken });
  assert.strictEqual(list.rows.length, 1);
  assert.strictEqual(list.rows[0].tersedia, 2);
  const aset = list.rows[0];
  assert.strictEqual(context.simpanPeminjaman({ authToken: petugasToken, asetId: aset.id, peminjam: 'Budi', jumlah: 1, tanggalPinjam: '2026-12-23' }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.simpanPeminjaman({ authToken: adminToken, asetId: aset.id, peminjam: 'Budi', jumlah: 3, tanggalPinjam: '2026-12-23' }).status, 'error');
  assert.strictEqual(context.simpanPeminjaman({ authToken: adminToken, asetId: aset.id, peminjam: 'Budi', jumlah: 2, tanggalPinjam: '2026-12-23', tanggalKembaliRencana: '2026-12-25' }).status, 'success');
  list = context.getAsetList({ authToken: adminToken });
  assert.strictEqual(list.rows[0].tersedia, 0);
  assert.strictEqual(list.rows[0].dipinjam, 2);
  assert.strictEqual(context.nonaktifkanAset({ authToken: adminToken, rowIndex: aset.rowIndex }).status, 'error');
  const pinjamRow = list.pinjaman[0].rowIndex;
  assert.strictEqual(context.kembalikanPeminjaman({ authToken: adminToken, rowIndex: pinjamRow, tanggalKembali: '2026-12-24' }).status, 'success');
  const again = context.kembalikanPeminjaman({ authToken: adminToken, rowIndex: pinjamRow, tanggalKembali: '2026-12-24' });
  assert.strictEqual(again.alreadyReturned, true);
  assert.strictEqual(context.getAsetList({ authToken: adminToken }).rows[0].tersedia, 2);
  assert.strictEqual(context.nonaktifkanAset({ authToken: adminToken, rowIndex: aset.rowIndex }).status, 'success');
  list = context.getAsetList({ authToken: petugasToken });
  assert.strictEqual(list.rows[0].status, 'Nonaktif');
  assert.strictEqual(list.pinjaman.length, 1);
});

check('tutup buku: mutasi periode terkunci ditolak server, buka kembali bisa', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.tutupPeriode({ authToken: petugasToken, periode: '2026-12', confirmText: 'TUTUP' }).code, 'AUTH_FORBIDDEN');
  assert.strictEqual(context.tutupPeriode({ authToken: adminToken, periode: '2026-12', confirmText: 'salah' }).status, 'error');
  assert.strictEqual(context.tutupPeriode({ authToken: adminToken, periode: '2026-12', confirmText: 'TUTUP' }).status, 'success');
  const daftar = context.getPeriodeTutup({ authToken: petugasToken });
  assert.strictEqual(daftar.rows[0].locked, true);
  assert.strictEqual(context.simpanPengeluaran({ authToken: adminToken, tanggal: '2026-12-20', kategori: 'Ronda', keterangan: 'X', nominal: 1000 }).code, 'PERIODE_TERKUNCI');
  const batch = [{ tipe: 'Harian', petugas: 'Petugas NO', blok: 'N', noRumah: '3', tanggal: '2026-12-20', nominal: 500, status: 'Bayar', jenisIuran: 'Jimpitan' }];
  batch.authToken = adminToken;
  assert.strictEqual(context.simpanJimpitan(batch).code, 'PERIODE_TERKUNCI');
  assert.strictEqual(context.simpanSetoran({ authToken: adminToken, tanggal: '2026-12-20', petugas: 'Petugas NO', nominal: 5000 }).code, 'PERIODE_TERKUNCI');
  assert.strictEqual(context.updateTransaksi({ authToken: adminToken, rowIndex: 2, status: 'Kosong', nominal: 0 }).code, 'PERIODE_TERKUNCI');
  assert.strictEqual(context.updateTransaksi({ authToken: petugasToken, rowIndex: 2, status: 'Kosong', nominal: 0 }).code, 'PERIODE_TERKUNCI');
  assert.strictEqual(context.hapusPengeluaran({ authToken: adminToken, rowIndex: 3 }).code, 'PERIODE_TERKUNCI');
  // periode lain tetap bisa
  assert.strictEqual(context.simpanPengeluaran({ authToken: adminToken, tanggal: '2027-01-05', kategori: 'Ronda', keterangan: 'Y', nominal: 1000 }).status, 'success');
  assert.strictEqual(context.bukaPeriode({ authToken: adminToken, periode: '2026-12', confirmText: 'BUKA' }).status, 'success');
  assert.strictEqual(context.simpanPengeluaran({ authToken: adminToken, tanggal: '2026-12-20', kategori: 'Ronda', keterangan: 'X', nominal: 1000 }).status, 'success');
});

check('analitik: bucket umur, kepatuhan gang, prediksi, petugas tanpa daftar rumah', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  const fmt = (d) => d.toISOString().substring(0, 10);
  const now = new Date();
  const rows = context.__ss.sheets.Transaksi.rows;
  // kosong 40 hari lalu (bucket 31-90) untuk N9 (gang NO), bayar bulan ini N10
  const old = new Date(now.getTime() - 40 * 86400000);
  rows.push([old, 'Petugas NO', 'N', '9', fmt(old), 0, 'Harian', 'Kosong', '', 'Jimpitan']);
  rows.push([now, 'Petugas NO', 'N', '10', fmt(now), 500, 'Harian', 'Bayar', '', 'Jimpitan']);
  rows.push([now, 'Petugas NO', 'N', '12', fmt(now), 0, 'Harian', 'Kosong', '', 'Jimpitan']);
  const a = context.getAnalitik({ authToken: adminToken });
  assert.strictEqual(a.status, 'success');
  assert.strictEqual(a.umurBucket.length, 4);
  assert.ok(a.umurBucket.find(b => b.label === '31-90 hari').jumlahRumah >= 1);
  const gangNO = a.kepatuhanGang.find(g => g.gang === 'NO');
  assert.ok(gangNO.bayar >= 1 && gangNO.kosong >= 1 && gangNO.persen !== null);
  assert.strictEqual(typeof a.prediksi.prediksiAkhirBulan, 'number');
  assert.ok(a.prediksi.metode.includes('Rata-rata'));
  assert.ok(a.rumahSeringKosong.length >= 1);
  const p = context.getAnalitik({ authToken: petugasToken });
  assert.strictEqual(p.rumahSeringKosong.length, 0);
  assert.strictEqual(context.getAnalitik({}).code, 'AUTH_REQUIRED');
});

check('pusat perhatian: admin dan petugas, tanpa token ditolak', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.getPusatPerhatian({}).code, 'AUTH_REQUIRED');
  const admin = context.getPusatPerhatian({ authToken: adminToken });
  assert.strictEqual(admin.status, 'success');
  assert.ok(Array.isArray(admin.items));
  const petugas = context.getPusatPerhatian({ authToken: petugasToken });
  assert.strictEqual(petugas.status, 'success');
  assert.ok(Array.isArray(petugas.items));
});



check('saldo setoran: nominal otomatis dari diambil dikurangi terkonfirmasi dan pending', () => {
  context.__ss = makeSpreadsheet(); resetRateLimit();
  // Tambah petugas kedua agar terbukti saldo tidak tercampur antarpetugas.
  context.__ss.sheets.Pengaturan.rows[2][1] = JSON.stringify([
    { nama: 'Petugas NO', pin: 'pin-no', jadwalHari: 'Minggu', blokTugas: 'N, O' },
    { nama: 'Petugas JK', pin: 'pin-jk', jadwalHari: 'Senin, Kamis', blokTugas: 'J, K' }
  ]);
  const trx = context.__ss.sheets.Transaksi.rows;
  const ts = new Date('2026-12-23T12:00:00Z');
  trx.push([ts, 'Petugas NO', 'N', '3', '2026-12-22', 500, 'Harian', 'Bayar', '', 'Jimpitan']);
  trx.push([ts, 'Petugas NO', 'N', '4', '2026-12-22', 0, 'Harian', 'Kosong', '', 'Jimpitan']);
  trx.push([ts, 'Petugas NO', 'N', '5', '2026-12', 15000, 'Bulanan', 'Bayar', '', 'Jimpitan']);
  trx.push([ts, 'Petugas NO', 'N', '6', '2026-12-20', 10000, 'IuranLain', 'Bayar', '', 'Sumbangan']);
  trx.push([ts, 'Petugas NO', 'N', '7', '2026-12-20', 2000, 'Pelunasan', 'Lunas', '', 'Jimpitan']);
  trx.push([ts, 'Admin', 'O', '1', '2026-12-23', 500, 'Harian', 'Bayar', '', 'Jimpitan']);
  trx.push([ts, 'Petugas JK', 'J', '1', '2026-12-23', 500, 'Harian', 'Bayar', '', 'Jimpitan']);
  // Duplikat harian rumah/tanggal yang sama tidak boleh menghitung dua kali.
  trx.push([ts, 'Petugas NO', 'N', '1', '2026-12-23', 500, 'Harian', 'Bayar', '', 'Jimpitan']);

  const adminToken = loginAdmin();
  const petugasToken = loginPetugas();
  assert.strictEqual(context.getSaldoSetoran({}).code, 'AUTH_REQUIRED');
  assert.strictEqual(context.getSaldoSetoran({ authToken: adminToken, petugas: 'Tidak Ada' }).status, 'error');

  // Setoran terkonfirmasi 10.000 dan pending 6.000 untuk Petugas NO.
  assert.strictEqual(context.simpanSetoran({ authToken: adminToken, tanggal: '2026-12-23', petugas: 'Petugas NO', nominal: 10000 }).status, 'success');
  const rowKonfirmasi = context.__ss.sheets.Setoran.rows.length;
  assert.strictEqual(context.konfirmasiSetoran({ authToken: adminToken, rowIndex: rowKonfirmasi }).status, 'success');
  assert.strictEqual(context.simpanSetoran({ authToken: adminToken, tanggal: '2026-12-23', petugas: 'Petugas NO', nominal: 6000 }).status, 'success');

  // Total diambil NO: 500 (N1) + 500 (N3) + 15.000 bulanan + 10.000 iuran lain.
  // Kosong, Pelunasan, dan transaksi Admin/Petugas JK tidak dihitung.
  const saldo = context.getSaldoSetoran({ authToken: adminToken, petugas: 'Petugas NO' });
  assert.strictEqual(saldo.status, 'success');
  assert.strictEqual(saldo.saldo.totalDiambil, 26000);
  assert.strictEqual(saldo.saldo.rincian.harian.nominal, 1000);
  assert.strictEqual(saldo.saldo.rincian.bulanan.nominal, 15000);
  assert.strictEqual(saldo.saldo.rincian.iuranLain.nominal, 10000);
  assert.strictEqual(saldo.saldo.sudahDisetorTerkonfirmasi, 10000);
  assert.strictEqual(saldo.saldo.setoranPending, 6000);
  assert.strictEqual(saldo.saldo.sisaWajibSetor, 10000);
  assert.strictEqual(saldo.saldo.kelebihanSetor, 0);
  assert.strictEqual(saldo.saldo.tanggalSetoranTerakhir, '2026-12-23');

  // Petugas meminta saldo petugas lain tetap dipaksa ke saldonya sendiri.
  const saldoPetugas = context.getSaldoSetoran({ authToken: petugasToken, petugas: 'Petugas JK' });
  assert.strictEqual(saldoPetugas.saldo.petugas, 'Petugas NO');
  assert.strictEqual(saldoPetugas.saldo.sisaWajibSetor, 10000);
  // Admin boleh melihat petugas lain, saldonya terpisah.
  const saldoJK = context.getSaldoSetoran({ authToken: adminToken, petugas: 'Petugas JK' });
  assert.strictEqual(saldoJK.saldo.totalDiambil, 500);
  assert.strictEqual(saldoJK.saldo.sisaWajibSetor, 500);

  // Setor lebih dari sisa tetap sah; sisa jadi 0 dan kelebihan tampil terpisah.
  const lebih = context.simpanSetoran({ authToken: petugasToken, tanggal: '2026-12-23', nominal: 15000 });
  assert.strictEqual(lebih.status, 'success');
  assert.strictEqual(lebih.saldo.sisaWajibSetor, 0);
  assert.strictEqual(lebih.saldo.kelebihanSetor, 5000);
  const auditJson = JSON.stringify(context.__ss.sheets.AuditLog.rows);
  assert.ok(auditJson.includes('sisaWajibSetorSebelum'));
});

console.log('\n' + passed + ' tes lulus');
