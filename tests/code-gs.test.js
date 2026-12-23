// Tes logika Code.gs dengan mock Google Apps Script.
// Jalankan: node tests/code-gs.test.js
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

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
const context = {
  console,
  SpreadsheetApp: { getActiveSpreadsheet: () => context.__ss },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  Utilities: {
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

check('getAdminSettings wajib PIN benar dan tidak mengirim PIN', () => {
  context.__ss = makeSpreadsheet();
  assert.strictEqual(context.getAdminSettings({}).status, 'error');
  assert.strictEqual(context.getAdminSettings({ adminPin: 'salah' }).status, 'error');
  const ok = context.getAdminSettings({ adminPin: 'rahasia-admin' });
  assert.strictEqual(ok.status, 'success');
  assert.strictEqual(ok.settings.adminPin, '');
  assert.strictEqual(ok.settings.petugasList[0].pin, '');
});

check('saveAdminSettings: PIN kosong mempertahankan PIN petugas lama', () => {
  context.__ss = makeSpreadsheet();
  assert.strictEqual(context.saveAdminSettings({ currentAdminPin: 'salah' }).status, 'error');
  const ok = context.saveAdminSettings({
    currentAdminPin: 'rahasia-admin',
    adminPin: '',
    petugasList: [{ nama: 'Petugas NO', pin: '', jadwalHari: 'Senin', blokTugas: 'N' }],
    jamBatasInput: '20:30'
  });
  assert.strictEqual(ok.status, 'success');
  const settings = context.getPengaturanData(context.__ss);
  assert.strictEqual(settings.petugasList[0].pin, 'pin-no');
  assert.strictEqual(settings.adminPin, 'rahasia-admin');
  assert.strictEqual(settings.jamBatasInput, '20:30');
  const baru = context.saveAdminSettings({
    currentAdminPin: 'rahasia-admin',
    petugasList: [{ nama: 'Petugas Baru', pin: '', jadwalHari: '', blokTugas: '' }]
  });
  assert.strictEqual(baru.status, 'error');
});

check('reset wajib Admin + ketik RESET, lalu dapat dipulihkan', () => {
  context.__ss = makeSpreadsheet();
  assert.strictEqual(context.resetSemuaData({ adminPin: 'rahasia-admin' }).status, 'error');
  assert.strictEqual(context.resetSemuaData({ confirmText: 'RESET' }).status, 'error');
  const reset = context.resetSemuaData({ adminPin: 'rahasia-admin', confirmText: 'RESET' });
  assert.strictEqual(reset.status, 'success');
  assert.strictEqual(reset.archivedRows, 3);
  assert.strictEqual(context.__ss.sheets.Transaksi.rows.length, 1);
  assert.strictEqual(context.__ss.sheets.Tagihan.rows.length, 1);
  const restore = context.pulihkanResetData({ adminPin: 'rahasia-admin' });
  assert.strictEqual(restore.status, 'success');
  assert.strictEqual(restore.restoredRows, 3);
  assert.strictEqual(context.__ss.sheets.Transaksi.rows.length, 3);
  assert.strictEqual(Object.prototype.toString.call(context.__ss.sheets.Transaksi.rows[1][0]), '[object Date]');
  assert.strictEqual(context.pulihkanResetData({ adminPin: 'rahasia-admin' }).status, 'error');
});

check('arsip lewat 90 hari tidak dapat dipulihkan dan dibersihkan', () => {
  context.__ss = makeSpreadsheet();
  context.resetSemuaData({ adminPin: 'rahasia-admin', confirmText: 'RESET' });
  const arsip = context.__ss.sheets.ArsipHapus;
  arsip.rows.forEach((r, i) => { if (i > 0) r[2] = new Date(Date.now() - 1000); });
  const restore = context.pulihkanResetData({ adminPin: 'rahasia-admin' });
  assert.strictEqual(restore.status, 'error');
  assert.strictEqual(arsip.rows.length, 1);
});

check('hapus pengeluaran wajib Admin dan terarsip', () => {
  context.__ss = makeSpreadsheet();
  assert.strictEqual(context.hapusPengeluaran({ rowIndex: 3 }).status, 'error');
  const ok = context.hapusPengeluaran({ rowIndex: 3, adminPin: 'rahasia-admin' });
  assert.strictEqual(ok.status, 'success');
  assert.strictEqual(context.__ss.sheets.Transaksi.rows.length, 2);
  assert.strictEqual(context.__ss.sheets.ArsipHapus.rows.length, 2);
});

console.log('\n' + passed + ' tes lulus');
