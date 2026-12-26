function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    const action = e.parameter.action;
    let result = { status: "error", message: "Action tidak dikenal" };
    if (action === "getDashboardData") {
      result = getDashboardData(e.parameter.petugas || "", e.parameter.authToken || "");
    } else if (action === "getLaporanData") {
      result = getLaporanData(e.parameter.authToken || "");
    } else if (action === "getRiwayatPetugas") {
      result = getRiwayatPetugas(
        e.parameter.petugas || "",
        e.parameter.tanggal || "",
        e.parameter.limit,
        e.parameter.offset,
        e.parameter.paginated === "1",
        e.parameter.authToken || ""
      );
    } else if (action === "getCekWargaData") {
      result = getCekWargaData(e.parameter.blok || "", e.parameter.noRumah || "", e.parameter.authToken || "");
    } else if (action === "getTransparansiKas") {
      result = getTransparansiKas();
    }
    return ContentService.createTextOutput(JSON.stringify(result))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Jimpitan RT 24 App')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function doPost(e) {
  let result = { status: "error", message: "Request tidak valid" };
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.authToken && body.data && typeof body.data === "object") body.data.authToken = body.authToken;
    if (body.action === "verifyLogin") {
      result = verifyLogin(body.data);
    } else if (body.action === "simpanJimpitan") {
      result = simpanJimpitan(body.data);
    } else if (body.action === "batalkanSimpanTerakhir") {
      result = batalkanSimpanTerakhir(body.data);
    } else if (body.action === "lunasiTagihan") {
      result = lunasiTagihan(body.data);
    } else if (body.action === "simpanPengeluaran") {
      result = simpanPengeluaran(body.data);
    } else if (body.action === "hapusPengeluaran") {
      result = hapusPengeluaran(body.data);
    } else if (body.action === "getAdminSettings") {
      result = getAdminSettings(body.data);
    } else if (body.action === "saveAdminSettings") {
      result = saveAdminSettings(body.data);
    } else if (body.action === "resetSemuaData") {
      result = resetSemuaData(body.data);
    } else if (body.action === "pulihkanResetData") {
      result = pulihkanResetData(body.data);
    } else if (body.action === "updateTransaksi") {
      result = updateTransaksi(body.data);
    } else if (body.action === "getPengumumanList") {
      result = getPengumumanList(body.data);
    } else if (body.action === "simpanPengumuman") {
      result = simpanPengumuman(body.data);
    } else if (body.action === "ubahStatusPengumuman") {
      result = ubahStatusPengumuman(body.data);
    } else if (body.action === "hapusPengumuman") {
      result = hapusPengumuman(body.data);
    } else if (body.action === "simpanSetoran") {
      result = simpanSetoran(body.data);
    } else if (body.action === "getSetoranList") {
      result = getSetoranList(body.data);
    } else if (body.action === "getSaldoSetoran") {
      result = getSaldoSetoran(body.data);
    } else if (body.action === "konfirmasiSetoran") {
      result = konfirmasiSetoran(body.data);
    } else if (body.action === "getAuditLog") {
      result = getAuditLog(body.data);
    } else if (body.action === "getAnggaran") {
      result = getAnggaran(body.data);
    } else if (body.action === "simpanAnggaran") {
      result = simpanAnggaran(body.data);
    } else if (body.action === "getAnalitik") {
      result = getAnalitik(body.data);
    } else if (body.action === "getAsetList") {
      result = getAsetList(body.data);
    } else if (body.action === "simpanAset") {
      result = simpanAset(body.data);
    } else if (body.action === "nonaktifkanAset") {
      result = nonaktifkanAset(body.data);
    } else if (body.action === "simpanPeminjaman") {
      result = simpanPeminjaman(body.data);
    } else if (body.action === "kembalikanPeminjaman") {
      result = kembalikanPeminjaman(body.data);
    } else if (body.action === "getPeriodeTutup") {
      result = getPeriodeTutup(body.data);
    } else if (body.action === "tutupPeriode") {
      result = tutupPeriode(body.data);
    } else if (body.action === "bukaPeriode") {
      result = bukaPeriode(body.data);
    } else if (body.action === "getPusatPerhatian") {
      result = getPusatPerhatian(body.data);
    }
  } catch (err) {
    result = { status: "error", message: err.toString() };
  }
  return ContentService.createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheetSafe(ss, sheetName) {
  let sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (sheetName === "Transaksi") {
      sheet.appendRow(["Timestamp", "Petugas", "Blok", "NoRumah", "Tanggal", "Nominal", "Tipe", "Status", "Catatan", "JenisIuran"]);
    } else if (sheetName === "Tagihan") {
      sheet.appendRow(["Blok", "NoRumah", "Bulan", "Nominal", "Status"]);
    } else if (sheetName === "BulananLunas") {
      sheet.appendRow(["Bulan", "Blok", "NoRumah"]);
    } else if (sheetName === "Pengaturan") {
      sheet.appendRow(["Key", "Value"]);
    } else if (sheetName === "Pengumuman") {
      sheet.appendRow(["Timestamp", "Tanggal", "Judul", "Isi", "Status", "Penulis"]);
    } else if (sheetName === "Setoran") {
      sheet.appendRow(["Timestamp", "Tanggal", "Petugas", "Nominal", "Catatan", "FotoData", "Status", "DikonfirmasiOleh", "DikonfirmasiPada"]);
    } else if (sheetName === "Anggaran") {
      sheet.appendRow(["Bulan", "Kategori", "Nominal", "UpdatedAt", "UpdatedBy"]);
    } else if (sheetName === "Aset") {
      sheet.appendRow(["Id", "Timestamp", "Nama", "Kategori", "Jumlah", "Kondisi", "Lokasi", "Catatan", "Status"]);
    } else if (sheetName === "PeminjamanAset") {
      sheet.appendRow(["Id", "Timestamp", "AsetId", "NamaAset", "Peminjam", "Jumlah", "TanggalPinjam", "TanggalKembaliRencana", "TanggalKembali", "Status", "Catatan"]);
    } else if (sheetName === "PeriodeTutup") {
      sheet.appendRow(["Periode", "Status", "DitutupOleh", "DitutupPada", "DibukaOleh", "DibukaPada"]);
    }
  }
  return sheet;
}

const DEFAULT_ADMIN_PIN = "admin24";
const DEFAULT_PETUGAS_LIST = [
  { nama: "Petugas JK", pin: "jk24", jadwalHari: "Senin, Kamis", blokTugas: "J, K" },
  { nama: "Petugas LM", pin: "lm24", jadwalHari: "Selasa, Jumat", blokTugas: "L, M" },
  { nama: "Petugas MN", pin: "mn24", jadwalHari: "Rabu, Sabtu", blokTugas: "M, N" },
  { nama: "Petugas NO", pin: "no24", jadwalHari: "Minggu", blokTugas: "N, O" }
];
const DEFAULT_HOUSE_CONFIG = {
  J: { max: 14, kosong: [1, 9, 14], gabung: [] },
  K: { max: 8, kosong: [4], gabung: [{ label: "5-6", ids: [5, 6] }] },
  L: { max: 16, kosong: [1, 2, 4, 15], gabung: [{ label: "5-6", ids: [5, 6] }] },
  M: { max: 23, kosong: [5, 7, 12, 16, 17], gabung: [{ label: "14-15", ids: [14, 15] }] },
  N: { max: 15, kosong: [8, 11], gabung: [] },
  O: { max: 13, kosong: [], gabung: [{ label: "5-6", ids: [5, 6] }, { label: "11-12", ids: [11, 12] }] }
};
const DEFAULT_TARGET_KAS = { judul: "Target Kas RT 24", nominal: 2000000 };
const DEFAULT_JAM_BATAS = "21:00";
const ARSIP_HAPUS_SHEET = "ArsipHapus";
const ARSIP_RETENSI_HARI = 90;

function normalizeJamBatas(value) {
  if (value instanceof Date || Object.prototype.toString.call(value) === "[object Date]") {
    if (!isNaN(value.getTime())) return Utilities.formatDate(value, "Asia/Jakarta", "HH:mm");
    return DEFAULT_JAM_BATAS;
  }
  const str = (value === null || value === undefined) ? "" : value.toString().trim();
  const m = str.match(/(?:^|\s)([01]?\d|2[0-3]):([0-5]\d)(?::[0-5]\d)?(?:\s|$)/);
  if (!m) return DEFAULT_JAM_BATAS;
  return ("0" + m[1]).slice(-2) + ":" + m[2];
}


const SESSION_MAX_MS = 7 * 24 * 60 * 60 * 1000;
const SESSION_SHORT_MS = 12 * 60 * 60 * 1000;
const LOGIN_MAX_GAGAL = 8;
const LOGIN_LOCK_MS = 15 * 60 * 1000;
const AUDIT_LOG_SHEET = "AuditLog";

function bytesToHex(bytes) {
  return (bytes || []).map(function(b) { return ("0" + (b & 0xff).toString(16)).slice(-2); }).join("");
}
function sha256Hex(text) {
  return bytesToHex(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}
function isPinHashed(stored) { return /^sha256\$[^$]+\$[0-9a-f]{64}$/.test((stored || "").toString().trim()); }
function hashPin(pin) {
  const salt = Utilities.getUuid().replace(/-/g, "").substring(0, 16);
  const clean = (pin || "").toString().trim().toLowerCase();
  return "sha256$" + salt + "$" + sha256Hex(salt + ":" + clean);
}
function verifyPin(stored, given) {
  const clean = (given === null || given === undefined) ? "" : given.toString().trim().toLowerCase();
  if (!clean || !stored) return false;
  const s = stored.toString().trim();
  if (isPinHashed(s)) {
    const parts = s.split("$");
    return sha256Hex(parts[1] + ":" + clean) === parts[2];
  }
  return clean === s.toLowerCase();
}
function pinVersion(stored) { return sha256Hex((stored || "").toString()).substring(0, 16); }

function getSessionSecret() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty("SESSION_SECRET");
  if (!secret) {
    secret = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty("SESSION_SECRET", secret);
  }
  return secret;
}
function issueSessionToken(role, petugasName, storedPin, remember) {
  const now = Date.now();
  const expiresAt = now + (remember ? SESSION_MAX_MS : SESSION_SHORT_MS);
  const payload = { role: role, petugas: petugasName || "", iat: now, exp: expiresAt, pv: pinVersion(storedPin) };
  const payloadB64 = Utilities.base64EncodeWebSafe(JSON.stringify(payload));
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payloadB64, getSessionSecret()));
  return { authToken: payloadB64 + "." + sig, expiresAt: expiresAt };
}
function parseSessionToken(token) {
  const parts = (token || "").toString().split(".");
  if (parts.length !== 2) return null;
  const expected = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], getSessionSecret()));
  if (expected !== parts[1]) return null;
  try {
    const payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString());
    if (!payload || !payload.exp || Date.now() > payload.exp) return null;
    return payload;
  } catch (e) { return null; }
}
function authError(message, code) { return { status: "error", code: code || "AUTH_REQUIRED", message: message }; }
function requireAuth(data, allowedRoles) {
  const token = data && data.authToken ? data.authToken : "";
  const payload = parseSessionToken(token);
  if (!payload) return { error: authError("Sesi berakhir atau tidak valid. Silakan login ulang.") };
  if (allowedRoles && allowedRoles.indexOf(payload.role) === -1) {
    return { error: authError("Akses ditolak untuk role Anda.", "AUTH_FORBIDDEN") };
  }
  // Token gugur bila PIN diganti atau petugas dihapus dari pengaturan.
  const settings = getPengaturanData(SpreadsheetApp.getActiveSpreadsheet());
  if (payload.role === "admin") {
    if (payload.pv !== pinVersion(settings.adminPin)) return { error: authError("PIN Admin telah diganti. Silakan login ulang.") };
  } else if (payload.role === "petugas") {
    const found = (settings.petugasList || []).find(function(p) { return p.nama === payload.petugas; });
    if (!found || payload.pv !== pinVersion(found.pin)) return { error: authError("PIN petugas telah diganti. Silakan login ulang.") };
  } else {
    return { error: authError("Sesi tidak valid. Silakan login ulang.") };
  }
  return { auth: payload };
}

function loginRateKey(role) { return "login_gagal_" + role; }
function getLoginRate(role) {
  try {
    const raw = CacheService.getScriptCache().get(loginRateKey(role));
    return raw ? JSON.parse(raw) : { count: 0, lockUntil: 0 };
  } catch (e) { return { count: 0, lockUntil: 0 }; }
}
function recordLoginFailure(role) {
  const rate = getLoginRate(role);
  rate.count = (rate.count || 0) + 1;
  if (rate.count >= LOGIN_MAX_GAGAL) rate.lockUntil = Date.now() + LOGIN_LOCK_MS;
  try { CacheService.getScriptCache().put(loginRateKey(role), JSON.stringify(rate), 900); } catch (e) {}
  return rate;
}
function clearLoginFailure(role) {
  try { CacheService.getScriptCache().remove(loginRateKey(role)); } catch (e) {}
}

function sanitizeAuditDetail(detail) {
  const out = {};
  Object.keys(detail || {}).forEach(function(k) {
    if (/pin|token|password/i.test(k)) return;
    const v = detail[k];
    out[k] = (v && typeof v === "object") ? JSON.stringify(v).substring(0, 500) : v;
  });
  return out;
}
function writeAuditLog(auth, action, detail) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(AUDIT_LOG_SHEET);
    if (!sheet) {
      sheet = ss.insertSheet(AUDIT_LOG_SHEET);
      sheet.appendRow(["Timestamp", "Role", "Aktor", "Aksi", "Detail"]);
    }
    sheet.appendRow([
      new Date(),
      auth && auth.role ? auth.role : "-",
      auth ? (auth.petugas || (auth.role === "admin" ? "Admin" : "-")) : "-",
      action,
      JSON.stringify(sanitizeAuditDetail(detail || {}))
    ]);
  } catch (e) {}
}

function migratePlaintextPins(ss, settings) {
  try {
    const sheet = getSheetSafe(ss, "Pengaturan");
    if (!isPinHashed(settings.adminPin)) upsertPengaturanKey(sheet, "PIN_ADMIN", hashPin(settings.adminPin));
    const list = settings.petugasList || [];
    if (list.some(function(p) { return !isPinHashed(p.pin); })) {
      const hashed = list.map(function(p) {
        return { nama: p.nama, pin: isPinHashed(p.pin) ? p.pin : hashPin(p.pin), jadwalHari: p.jadwalHari || "", blokTugas: p.blokTugas || "" };
      });
      upsertPengaturanKey(sheet, "PETUGAS_LIST", JSON.stringify(hashed));
    }
  } catch (e) {}
}

function parseJsonSafe(raw, fallback) {
  if (!raw) return fallback;
  try {
    const parsed = JSON.parse(raw);
    return (parsed !== null && parsed !== undefined) ? parsed : fallback;
  } catch (e) {
    return fallback;
  }
}

function getPengaturanData(ss) {
  const sheet = getSheetSafe(ss, "Pengaturan");
  const rows = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    const k = (rows[i][0] || "").toString().trim();
    if (k) map[k] = rows[i][1];
  }

  if (!map.PIN_ADMIN) {
    map.PIN_ADMIN = hashPin(DEFAULT_ADMIN_PIN);
    sheet.appendRow(["PIN_ADMIN", map.PIN_ADMIN]);
  }
  if (!map.PETUGAS_LIST) {
    map.PETUGAS_LIST = JSON.stringify(DEFAULT_PETUGAS_LIST.map(function(p) { return { nama: p.nama, pin: hashPin(p.pin), jadwalHari: p.jadwalHari, blokTugas: p.blokTugas }; }));
    sheet.appendRow(["PETUGAS_LIST", map.PETUGAS_LIST]);
  }
  if (!map.HOUSE_CONFIG) {
    map.HOUSE_CONFIG = JSON.stringify(DEFAULT_HOUSE_CONFIG);
    sheet.appendRow(["HOUSE_CONFIG", map.HOUSE_CONFIG]);
  }

  const parsedPetugas = parseJsonSafe(map.PETUGAS_LIST, DEFAULT_PETUGAS_LIST);
  const parsedHouse = parseJsonSafe(map.HOUSE_CONFIG, DEFAULT_HOUSE_CONFIG);
  const parsedMeta = parseJsonSafe(map.HOUSE_META, {});
  const parsedTarget = parseJsonSafe(map.TARGET_KAS, DEFAULT_TARGET_KAS);

  return {
    adminPin: (map.PIN_ADMIN || DEFAULT_ADMIN_PIN).toString().trim(),
    petugasList: (Array.isArray(parsedPetugas) && parsedPetugas.length > 0) ? parsedPetugas : DEFAULT_PETUGAS_LIST,
    houseConfig: (parsedHouse && typeof parsedHouse === "object" && Object.keys(parsedHouse).length > 0) ? parsedHouse : DEFAULT_HOUSE_CONFIG,
    houseMeta: (parsedMeta && typeof parsedMeta === "object") ? parsedMeta : {},
    targetKas: (parsedTarget && typeof parsedTarget === "object") ? parsedTarget : DEFAULT_TARGET_KAS,
    jamBatasInput: normalizeJamBatas(map.JAM_BATAS)
  };
}

function getPublicConfig(settings) {
  return {
    houseConfig: settings.houseConfig,
    houseMeta: settings.houseMeta || {},
    targetKas: settings.targetKas || DEFAULT_TARGET_KAS,
    jamBatasInput: normalizeJamBatas(settings.jamBatasInput),
    petugasList: (settings.petugasList || []).map(function(p) {
      return {
        nama: p.nama,
        jadwalHari: p.jadwalHari || "-",
        blokTugas: p.blokTugas || "-"
      };
    })
  };
}

function verifyLogin(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  const role = (data && data.role) ? data.role.toString().trim() : "petugas";
  const pin = (data && data.pin) ? data.pin.toString().trim().toLowerCase() : "";
  const remember = !!(data && data.remember);

  const rate = getLoginRate(role);
  if (rate.lockUntil && Date.now() < rate.lockUntil) {
    const menit = Math.max(1, Math.ceil((rate.lockUntil - Date.now()) / 60000));
    return { status: "error", code: "LOGIN_LOCKED", message: "Terlalu banyak PIN salah. Coba lagi dalam " + menit + " menit." };
  }

  if (role === "admin") {
    if (!verifyPin(settings.adminPin, pin)) {
      recordLoginFailure(role);
      writeAuditLog({ role: "admin", petugas: "" }, "login_gagal", {});
      return { status: "error", message: "PIN salah untuk Admin!" };
    }
    clearLoginFailure(role);
    migratePlaintextPins(ss, settings);
    const fresh = getPengaturanData(ss);
    const session = issueSessionToken("admin", "", fresh.adminPin, remember);
    writeAuditLog({ role: "admin", petugas: "" }, "login", { remember: remember });
    return {
      status: "success", role: "admin", petugasName: "",
      authToken: session.authToken, expiresAt: session.expiresAt,
      appConfig: getPublicConfig(fresh)
    };
  }

  const matched = (settings.petugasList || []).find(function(p) { return verifyPin(p.pin, pin); });
  if (!matched) {
    recordLoginFailure(role);
    writeAuditLog({ role: "petugas", petugas: "" }, "login_gagal", {});
    return { status: "error", message: "PIN Petugas tidak valid!" };
  }
  clearLoginFailure(role);
  migratePlaintextPins(ss, settings);
  const fresh = getPengaturanData(ss);
  const freshMatched = (fresh.petugasList || []).find(function(p) { return p.nama === matched.nama; }) || matched;
  const session = issueSessionToken("petugas", matched.nama, freshMatched.pin, remember);
  writeAuditLog({ role: "petugas", petugas: matched.nama }, "login", { remember: remember });
  return {
    status: "success", role: "petugas", petugasName: matched.nama,
    authToken: session.authToken, expiresAt: session.expiresAt,
    appConfig: getPublicConfig(fresh)
  };
}

function syncTagihanForHarianChange(sheetTagihan, blok, noRumah, tglStr, oldStatus, newStatus, houseConfig) {
  const cleanBlok = (blok || "").toString().trim().toUpperCase();
  const cleanNo = normalizeNoRumah(noRumah, cleanBlok, houseConfig);
  const targetBulan = (tglStr || "").toString().substring(0, 7);
  if (!cleanBlok || !cleanNo || !targetBulan || oldStatus === newStatus) return;

  if (oldStatus === "Kosong" && newStatus === "Bayar") {
    const dataTagihan = sheetTagihan.getDataRange().getValues();
    for (let i = dataTagihan.length - 1; i >= 1; i--) {
      const tBlok = (dataTagihan[i][0] || "").toString().trim().toUpperCase();
      const tNo = normalizeNoRumah(dataTagihan[i][1], tBlok, houseConfig);
      const tStatus = (dataTagihan[i][4] || "").toString().trim();
      const tBulan = normalizeTanggalStr(dataTagihan[i][2], null).substring(0, 7);
      if (tBlok === cleanBlok && tNo === cleanNo && tBulan === targetBulan && tStatus === "Unpaid") {
        sheetTagihan.getRange(i + 1, 5).setValue("Paid");
        break;
      }
    }
  } else if (oldStatus === "Bayar" && newStatus === "Kosong") {
    sheetTagihan.appendRow([cleanBlok, formatNoRumahForSheet(cleanNo), "'" + targetBulan, 500, "Unpaid"]);
  }
}

function simpanJimpitan(data) {
  const authData = Array.isArray(data) ? { authToken: data.authToken || (data[0] && data[0].authToken) } : data;
  const authCheck = requireAuth(authData, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;
  const timestamp = new Date();
  const batchToken = "B" + timestamp.getTime();

  try {
    const itemsToCheck = Array.isArray(data) ? data : [data];
    const hasAdminOnlyItem = itemsToCheck.some(function(item) {
      if (!item) return false;
      const t = (item.tipe || "").toString().trim();
      const ji = (item.jenisIuran || "Jimpitan").toString().trim();
      return (t === "Bulanan" || t === "IuranLain" || ji !== "Jimpitan");
    });
    if (hasAdminOnlyItem && auth.role !== "admin") {
      return { status: "error", code: "AUTH_FORBIDDEN", message: "Akses ditolak: Jimpitan Bulanan dan Iuran Lain hanya dapat diisi oleh Admin." };
    }
    // Identitas penginput ditentukan token sesi, bukan kiriman frontend.
    // Petugas selalu tercatat atas namanya sendiri; Admin boleh atas nama petugas.
    const namaPetugasValid = (settings.petugasList || []).map(function(p) { return p.nama; });
    for (let i = 0; i < itemsToCheck.length; i++) {
      const item = itemsToCheck[i];
      if (!item) continue;
      if (auth.role === "petugas") {
        item.petugas = auth.petugas;
      } else if (!item.petugas || (item.petugas !== "Admin" && namaPetugasValid.indexOf(item.petugas) === -1)) {
        return { status: "error", message: "Pilih petugas yang valid terlebih dahulu." };
      }
      delete item.adminPin;
      delete item.authToken;
    }

    for (let li = 0; li < itemsToCheck.length; li++) {
      if (!itemsToCheck[li]) continue;
      const lockedErr = tolakMutasiPeriodeTerkunci(ss, itemsToCheck[li].tanggal);
      if (lockedErr) return lockedErr;
    }

    if (Array.isArray(data)) {
      const existingData = sheetTrx.getDataRange().getValues();
      const existingHarianMap = {};
      for (let i = 1; i < existingData.length; i++) {
        const tipeRow = (existingData[i][6] || "").toString().trim();
        if (tipeRow !== "Harian") continue;
        const rTgl = normalizeTanggalStr(existingData[i][4], existingData[i][0]).substring(0, 10);
        const rBlok = (existingData[i][2] || "").toString().trim().toUpperCase();
        const rNo = normalizeNoRumah(existingData[i][3], rBlok, houseConfig);
        existingHarianMap[rTgl + "_" + rBlok + "_" + rNo] = {
          rowIndex: i + 1,
          status: (existingData[i][7] || "").toString().trim(),
          oldRow: [
            existingData[i][0],
            existingData[i][1],
            existingData[i][2],
            existingData[i][3],
            existingData[i][4],
            existingData[i][5],
            existingData[i][6],
            existingData[i][7],
            existingData[i][8] || "",
            existingData[i][9] || "Jimpitan"
          ]
        };
      }

      let insertedCount = 0;
      let updatedCount = 0;
      const insertedRows = [];
      const updatedRows = [];

      data.forEach(function(item) {
        const cleanBlok = (item.blok || "").toString().trim().toUpperCase();
        const cleanNo = normalizeNoRumah(item.noRumah, cleanBlok, houseConfig);
        const sheetNo = formatNoRumahForSheet(cleanNo);
        const cleanTgl = (item.tanggal || "").toString().substring(0, 10);
        const catatan = (item.catatan || "").toString().trim();
        const jenisIuran = (item.jenisIuran || "Jimpitan").toString().trim();
        const key = cleanTgl + "_" + cleanBlok + "_" + cleanNo;
        const existing = (item.tipe === "Harian" && jenisIuran === "Jimpitan") ? existingHarianMap[key] : null;

        if (existing) {
          sheetTrx.getRange(existing.rowIndex, 1, 1, 10).setValues([[
            timestamp,
            item.petugas,
            cleanBlok,
            sheetNo,
            cleanTgl,
            parseInt(item.nominal, 10) || 0,
            item.tipe,
            item.status,
            catatan,
            jenisIuran
          ]]);
          syncTagihanForHarianChange(sheetTagihan, cleanBlok, cleanNo, cleanTgl, existing.status, item.status, houseConfig);
          updatedRows.push({
            rowIndex: existing.rowIndex,
            oldRow: existing.oldRow,
            newStatus: item.status
          });
          existing.status = item.status;
          updatedCount++;
        } else {
          sheetTrx.appendRow([timestamp, item.petugas, cleanBlok, sheetNo, cleanTgl, parseInt(item.nominal, 10) || 0, item.tipe, item.status, catatan, jenisIuran]);
          const newRowIdx = sheetTrx.getLastRow();
          insertedRows.push({
            rowIndex: newRowIdx,
            blok: cleanBlok,
            noRumah: cleanNo,
            tanggal: cleanTgl,
            status: item.status
          });
          if (item.tipe === "Harian" && item.status === "Kosong" && jenisIuran === "Jimpitan") {
            const bulanTagihan = "'" + cleanTgl.substring(0, 7);
            sheetTagihan.appendRow([cleanBlok, sheetNo, bulanTagihan, 500, "Unpaid"]);
          } else if (item.tipe === "Bulanan" && jenisIuran === "Jimpitan") {
            sheetLunas.appendRow(["'" + cleanTgl.substring(0, 7), cleanBlok, sheetNo]);
            const dataTagihan = sheetTagihan.getDataRange().getValues();
            for (let t = dataTagihan.length - 1; t >= 1; t--) {
              const tBlok = (dataTagihan[t][0] || "").toString().trim().toUpperCase();
              const tNo = normalizeNoRumah(dataTagihan[t][1], tBlok, houseConfig);
              const tStatus = (dataTagihan[t][4] || "").toString().trim();
              const tBulan = normalizeTanggalStr(dataTagihan[t][2], null).substring(0, 7);
              if (tBlok === cleanBlok && tNo === cleanNo && tBulan === cleanTgl.substring(0, 7) && tStatus === "Unpaid") {
                sheetTagihan.getRange(t + 1, 5).setValue("Paid");
              }
            }
          }
          insertedCount++;
        }
      });

      writeAuditLog(auth, "simpan_jimpitan", {
        jumlah: data.length, baru: insertedCount, diperbarui: updatedCount,
        atasNama: itemsToCheck[0] ? itemsToCheck[0].petugas : "",
        tanggal: itemsToCheck[0] ? itemsToCheck[0].tanggal : ""
      });
      return {
        status: "success",
        message: updatedCount > 0
          ? ("Data tersimpan (" + insertedCount + " baru, " + updatedCount + " diperbarui)!")
          : "Data berhasil disimpan!",
        insertedCount: insertedCount,
        updatedCount: updatedCount,
        undoPayload: {
          batchToken: batchToken,
          insertedRows: insertedRows,
          updatedRows: updatedRows
        }
      };
    } else {
      const cleanBlok = (data.blok || "").toString().trim().toUpperCase();
      const cleanNo = normalizeNoRumah(data.noRumah, cleanBlok, houseConfig);
      const sheetNo = formatNoRumahForSheet(cleanNo);
      const catatan = (data.catatan || "").toString().trim();
      const jenisIuran = (data.jenisIuran || "Jimpitan").toString().trim();

      sheetTrx.appendRow([timestamp, data.petugas, cleanBlok, sheetNo, data.tanggal, parseInt(data.nominal, 10) || 0, data.tipe, data.status, catatan, jenisIuran]);
      if (jenisIuran === "Jimpitan" && data.tipe === "Bulanan") {
        sheetLunas.appendRow(["'" + data.tanggal, cleanBlok, sheetNo]);

        const dataTagihan = sheetTagihan.getDataRange().getValues();
        for (let i = dataTagihan.length - 1; i >= 1; i--) {
          let tBlok = (dataTagihan[i][0] || "").toString().trim().toUpperCase();
          let tNo = normalizeNoRumah(dataTagihan[i][1], tBlok, houseConfig);
          let tStatus = (dataTagihan[i][4] || "").toString().trim();
          let tBulan = normalizeTanggalStr(dataTagihan[i][2], null).substring(0, 7);

          if (tBlok === cleanBlok && tNo === cleanNo && tBulan === data.tanggal && tStatus === "Unpaid") {
            sheetTagihan.getRange(i + 1, 5).setValue("Paid");
          }
        }
      }
      writeAuditLog(auth, "simpan_jimpitan", { jumlah: 1, atasNama: data.petugas, tipe: data.tipe, blok: cleanBlok, noRumah: cleanNo });
      return { status: "success", message: "Data berhasil disimpan!" };
    }
  } catch (error) {
    return { status: "error", message: error.toString() };
  }
}

function batalkanSimpanTerakhir(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;

  const insertedRows = (data && Array.isArray(data.insertedRows)) ? data.insertedRows.slice() : [];
  const updatedRows = (data && Array.isArray(data.updatedRows)) ? data.updatedRows.slice() : [];

  if (insertedRows.length === 0 && updatedRows.length === 0) {
    return { status: "error", message: "Tidak ada data simpan terakhir untuk dibatalkan." };
  }

  for (let bi = 0; bi < updatedRows.length; bi++) {
    const oldRowCheck = updatedRows[bi] && updatedRows[bi].oldRow;
    const lockedErrU = tolakMutasiPeriodeTerkunci(ss, oldRowCheck ? oldRowCheck[4] : "");
    if (lockedErrU) return lockedErrU;
  }
  for (let bj = 0; bj < insertedRows.length; bj++) {
    const lockedErrI = tolakMutasiPeriodeTerkunci(ss, insertedRows[bj] ? insertedRows[bj].tanggal : "");
    if (lockedErrI) return lockedErrI;
  }

  let revertedCount = 0;

  // 1. Restore updated rows
  updatedRows.forEach(function(u) {
    const rIdx = Number(u.rowIndex);
    if (!rIdx || rIdx < 2 || rIdx > sheetTrx.getLastRow() || !Array.isArray(u.oldRow)) return;
    const currentVals = sheetTrx.getRange(rIdx, 1, 1, 10).getValues()[0];
    if (auth.role === "petugas" && (currentVals[1] || "").toString().trim() !== auth.petugas) return;
    const oldVals = u.oldRow.slice(0, 10);
    while (oldVals.length < 10) oldVals.push("");
    sheetTrx.getRange(rIdx, 1, 1, 10).setValues([oldVals]);
    const oldStatus = (oldVals[7] || "").toString().trim();
    const blok = (oldVals[2] || "").toString().trim().toUpperCase();
    const noRumah = normalizeNoRumah(oldVals[3], blok, houseConfig);
    const tglStr = normalizeTanggalStr(oldVals[4], oldVals[0]);
    if (u.newStatus && u.newStatus !== oldStatus) {
      syncTagihanForHarianChange(sheetTagihan, blok, noRumah, tglStr, u.newStatus, oldStatus, houseConfig);
    }
    revertedCount++;
  });

  // 2. Delete inserted rows in descending rowIndex order after verifying blok/noRumah match
  insertedRows.sort(function(a, b) { return Number(b.rowIndex) - Number(a.rowIndex); });
  insertedRows.forEach(function(ins) {
    const rIdx = Number(ins.rowIndex);
    if (!rIdx || rIdx < 2 || rIdx > sheetTrx.getLastRow()) return;
    const rowVals = sheetTrx.getRange(rIdx, 1, 1, 8).getValues()[0];
    if (auth.role === "petugas" && (rowVals[1] || "").toString().trim() !== auth.petugas) return;
    const rBlok = (rowVals[2] || "").toString().trim().toUpperCase();
    const rNo = normalizeNoRumah(rowVals[3], rBlok, houseConfig);
    if (rBlok === (ins.blok || "").toUpperCase() && rNo === (ins.noRumah || "")) {
      if ((rowVals[7] || "").toString().trim() === "Kosong") {
        syncTagihanForHarianChange(sheetTagihan, rBlok, rNo, ins.tanggal, "Kosong", "Bayar", houseConfig);
      }
      sheetTrx.deleteRow(rIdx);
      revertedCount++;
    }
  });

  writeAuditLog(auth, "batalkan_simpan", { jumlah: revertedCount });
  return {
    status: "success",
    message: "Berhasil membatalkan " + revertedCount + " entri dari penyimpanan terakhir."
  };
}

function lunasiTagihan(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;


  const blok = (data && data.blok ? data.blok : "").toString().trim().toUpperCase();
  const noRumah = normalizeNoRumah(data && data.noRumah !== undefined ? data.noRumah : "", blok, houseConfig);
  const jumlahBayar = parseInt(data && data.jumlahBayar, 10) || 0;
  const petugas = "Admin";

  if (!blok || !noRumah || jumlahBayar < 500) {
    return { status: "error", message: "Nominal pelunasan minimal Rp 500." };
  }
  const lockedErrLunasi = tolakMutasiPeriodeTerkunci(ss, Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd"));
  if (lockedErrLunasi) return lockedErrLunasi;

  const rows = sheetTagihan.getDataRange().getValues();
  let remainingToPay = jumlahBayar;
  let paidNominal = 0;

  for (let i = 1; i < rows.length; i++) {
    const rBlok = (rows[i][0] || "").toString().trim().toUpperCase();
    const rNo = normalizeNoRumah(rows[i][1], rBlok, houseConfig);
    const rNom = Number(rows[i][3] || 500);
    const rStatus = (rows[i][4] || "").toString().trim();

    if (rBlok === blok && rNo === noRumah && rStatus === "Unpaid" && remainingToPay >= rNom) {
      sheetTagihan.getRange(i + 1, 5).setValue("Paid");
      remainingToPay -= rNom;
      paidNominal += rNom;
    }
  }

  // Fallback jika Tagihan belum sinkron tetapi transaksi Kosong ada
  if (paidNominal === 0) {
    paidNominal = Math.floor(jumlahBayar / 500) * 500;
  }

  const now = new Date();
  const todayStr = Utilities.formatDate(now, "GMT+7", "yyyy-MM-dd");
  sheetTrx.appendRow([now, petugas, blok, formatNoRumahForSheet(noRumah), todayStr, paidNominal, "Pelunasan", "Lunas"]);
  writeAuditLog(auth, "lunasi_tagihan", { blok: blok, noRumah: noRumah, nominal: paidNominal });

  return {
    status: "success",
    message: "Pelunasan Blok " + blok + " No. " + noRumah + " sebesar Rp " + paidNominal.toLocaleString("id-ID") + " berhasil dicatat.",
    paidNominal: paidNominal
  };
}

function simpanPengeluaran(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const tanggal = (data && data.tanggal ? data.tanggal : "").toString().trim();
  const kategori = (data && data.kategori ? data.kategori : "Operasional").toString().trim();
  const keterangan = (data && data.keterangan ? data.keterangan : "-").toString().trim();
  const nominal = parseInt(data && data.nominal, 10) || 0;
  const petugas = "Admin";

  if (!tanggal || nominal <= 0 || !keterangan) {
    return { status: "error", message: "Lengkapi tanggal, keterangan, dan nominal pengeluaran." };
  }
  const lockedErrKeluar = tolakMutasiPeriodeTerkunci(ss, tanggal);
  if (lockedErrKeluar) return lockedErrKeluar;

  sheetTrx.appendRow([new Date(), petugas, kategori, keterangan, tanggal, nominal, "Pengeluaran", "Keluar"]);
  writeAuditLog(auth, "simpan_pengeluaran", { tanggal: tanggal, kategori: kategori, keterangan: keterangan, nominal: nominal });
  return { status: "success", message: "Pengeluaran kas berhasil dicatat." };
}

function getArsipHapusSheet(ss) {
  let sheet = ss.getSheetByName(ARSIP_HAPUS_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ARSIP_HAPUS_SHEET);
    sheet.appendRow(["ResetId", "DeletedAt", "ExpiresAt", "SheetName", "RowJson", "RestoredAt", "Jenis"]);
  }
  return sheet;
}

function serializeArsipRow(row) {
  return JSON.stringify((row || []).map(function(cell) {
    if (cell instanceof Date || Object.prototype.toString.call(cell) === "[object Date]") {
      return { __date: cell.toISOString() };
    }
    return cell;
  }));
}

function deserializeArsipRow(json) {
  const parsed = parseJsonSafe(json, []);
  return (Array.isArray(parsed) ? parsed : []).map(function(cell) {
    if (cell && typeof cell === "object" && cell.__date) return new Date(cell.__date);
    return cell;
  });
}

function bersihkanArsipKedaluwarsa(ss) {
  const sheet = getArsipHapusSheet(ss);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return 0;
  const rows = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
  const now = Date.now();
  let removed = 0;
  for (let i = rows.length - 1; i >= 0; i--) {
    const expiresAt = rows[i][2] instanceof Date ? rows[i][2].getTime() : new Date(rows[i][2]).getTime();
    if (!isNaN(expiresAt) && expiresAt < now) {
      sheet.deleteRow(i + 2);
      removed++;
    }
  }
  return removed;
}

function arsipkanBaris(ss, jenis, entries) {
  // entries: [{ sheetName: "Transaksi", rows: [[...], ...] }, ...]
  const sheet = getArsipHapusSheet(ss);
  const resetId = Utilities.getUuid();
  const now = new Date();
  const expiresAt = new Date(now.getTime() + ARSIP_RETENSI_HARI * 24 * 60 * 60 * 1000);
  const archiveRows = [];
  (entries || []).forEach(function(entry) {
    (entry.rows || []).forEach(function(row) {
      archiveRows.push([resetId, now, expiresAt, entry.sheetName, serializeArsipRow(row), "", jenis]);
    });
  });
  if (archiveRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, archiveRows.length, 7).setValues(archiveRows);
  }
  return { resetId: resetId, count: archiveRows.length, expiresAt: expiresAt };
}

function hapusPengeluaran(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const rowIndex = Number(data && data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheetTrx.getLastRow()) {
    return { status: "error", message: "Baris pengeluaran tidak ditemukan." };
  }
  const numCols = Math.max(8, sheetTrx.getLastColumn() || 8);
  const row = sheetTrx.getRange(rowIndex, 1, 1, numCols).getValues()[0];
  if ((row[6] || "").toString().trim() !== "Pengeluaran") {
    return { status: "error", message: "Baris yang dipilih bukan data pengeluaran." };
  }
  const lockedErrHapus = tolakMutasiPeriodeTerkunci(ss, row[4]);
  if (lockedErrHapus) return lockedErrHapus;
  bersihkanArsipKedaluwarsa(ss);
  arsipkanBaris(ss, "hapusPengeluaran", [{ sheetName: "Transaksi", rows: [row] }]);
  sheetTrx.deleteRow(rowIndex);
  writeAuditLog(auth, "hapus_pengeluaran", { rowIndex: rowIndex, keterangan: row[3], nominal: row[5] });
  return { status: "success", message: "Pengeluaran dihapus dan diarsipkan selama 90 hari." };
}

function getAdminSettings(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  const safeSettings = {
    adminPin: "",
    petugasList: (settings.petugasList || []).map(function(p) {
      return { nama: p.nama || "", pin: "", jadwalHari: p.jadwalHari || "", blokTugas: p.blokTugas || "" };
    }),
    houseConfig: settings.houseConfig,
    houseMeta: settings.houseMeta || {},
    targetKas: settings.targetKas || DEFAULT_TARGET_KAS,
    jamBatasInput: normalizeJamBatas(settings.jamBatasInput)
  };
  return { status: "success", settings: safeSettings };
}

function upsertPengaturanKey(sheet, key, value) {
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if ((rows[i][0] || "").toString().trim() === key) {
      const cell = sheet.getRange(i + 1, 2);
      cell.setNumberFormat("@");
      cell.setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function saveAdminSettings(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Pengaturan");
  const current = getPengaturanData(ss);
  const changedKeys = [];

  if (data.adminPin && data.adminPin.toString().trim().length >= 3) {
    upsertPengaturanKey(sheet, "PIN_ADMIN", hashPin(data.adminPin));
    changedKeys.push("PIN_ADMIN");
  }
  if (Array.isArray(data.petugasList) && data.petugasList.length > 0) {
    const existingByNama = {};
    (current.petugasList || []).forEach(function(p) {
      existingByNama[(p.nama || "").toString().trim().toLowerCase()] = p;
    });
    const mergedPetugas = [];
    for (let i = 0; i < data.petugasList.length; i++) {
      const p = data.petugasList[i] || {};
      const nama = (p.nama || "").toString().trim();
      if (!nama) continue;
      let pin = (p.pin || "").toString().trim();
      if (!pin) {
        const existing = existingByNama[nama.toLowerCase()];
        pin = existing ? (existing.pin || "").toString().trim() : "";
      }
      if (!pin) {
        return { status: "error", message: "PIN wajib diisi untuk petugas baru: " + nama };
      }
      const duplikat = mergedPetugas.some(function(m) { return verifyPin(m.pin, pin) || m.pin === pin; });
      if (duplikat) {
        return { status: "error", message: "PIN petugas tidak boleh sama antarpetugas." };
      }
      mergedPetugas.push({
        nama: nama,
        pin: isPinHashed(pin) ? pin : hashPin(pin),
        jadwalHari: (p.jadwalHari || "").toString().trim(),
        blokTugas: (p.blokTugas || "").toString().trim()
      });
    }
    if (mergedPetugas.length === 0) {
      return { status: "error", message: "Minimal harus ada 1 petugas." };
    }
    upsertPengaturanKey(sheet, "PETUGAS_LIST", JSON.stringify(mergedPetugas));
    changedKeys.push("PETUGAS_LIST");
  }
  if (data.houseConfig && typeof data.houseConfig === "object") {
    upsertPengaturanKey(sheet, "HOUSE_CONFIG", JSON.stringify(data.houseConfig));
    changedKeys.push("HOUSE_CONFIG");
  }
  if (data.houseMeta && typeof data.houseMeta === "object") {
    upsertPengaturanKey(sheet, "HOUSE_META", JSON.stringify(data.houseMeta));
    changedKeys.push("HOUSE_META");
  }
  if (data.targetKas && typeof data.targetKas === "object") {
    upsertPengaturanKey(sheet, "TARGET_KAS", JSON.stringify(data.targetKas));
    changedKeys.push("TARGET_KAS");
  }
  if (data.jamBatasInput) {
    upsertPengaturanKey(sheet, "JAM_BATAS", normalizeJamBatas(data.jamBatasInput));
    changedKeys.push("JAM_BATAS");
  }

  const updated = getPengaturanData(ss);
  writeAuditLog(auth, "simpan_pengaturan", { diubah: changedKeys });
  return {
    status: "success",
    message: "Pengaturan berhasil disimpan.",
    appConfig: getPublicConfig(updated)
  };
}

/**
 * Normalizes a house number cell, recovering combined house labels (e.g., "5-6", "11-12")
 * that Google Sheets may have auto-converted into Date objects or Date strings.
 */
function normalizeNoRumah(valNo, blok, houseConfig) {
  if (valNo === null || valNo === undefined || valNo === "") return "";

  const cfgMap = houseConfig || DEFAULT_HOUSE_CONFIG;
  const cleanBlok = (blok || "").toString().trim().toUpperCase();
  let dateObj = null;

  if (valNo instanceof Date || Object.prototype.toString.call(valNo) === "[object Date]") {
    dateObj = valNo;
  } else if (typeof valNo === "number") {
    return Math.round(valNo).toString();
  } else {
    const str = valNo.toString().replace(/^'/, "").trim();
    if (!str) return "";
    // Detect stringified JS Date (e.g., "Fri Jun 05 2026 07:00:00 GMT+0700 (Indochina Time)")
    if (/^(Mon|Tue|Wed|Thu|Fri|Sat|Sun)\s+[A-Za-z]{3}\s+\d{1,2}\s+\d{4}/i.test(str) || /^\d{4}-\d{2}-\d{2}T/.test(str)) {
      const parsed = new Date(str);
      if (!isNaN(parsed.getTime())) dateObj = parsed;
    } else {
      return str;
    }
  }

  if (dateObj && !isNaN(dateObj.getTime())) {
    const m = parseInt(Utilities.formatDate(dateObj, "GMT+7", "M"), 10);
    const d = parseInt(Utilities.formatDate(dateObj, "GMT+7", "d"), 10);
    const blokCfg = cfgMap[cleanBlok];
    if (blokCfg && Array.isArray(blokCfg.gabung)) {
      const matchGabung = blokCfg.gabung.find(function(g) {
        return Array.isArray(g.ids) && ((g.ids[0] === m && g.ids[1] === d) || (g.ids[0] === d && g.ids[1] === m));
      });
      if (matchGabung) return matchGabung.label;
    }
    const low = Math.min(m, d);
    const high = Math.max(m, d);
    return (high - low === 1) ? (low + "-" + high) : (d + "-" + m);
  }

  return valNo.toString().replace(/^'/, "").trim();
}

function formatNoRumahForSheet(noRumah) {
  const s = (noRumah || "").toString().replace(/^'/, "").trim();
  return s.indexOf("-") !== -1 ? ("'" + s) : s;
}

function isHouseKosongPermanen(blok, noRumah, houseConfig) {
  const cfgMap = houseConfig || DEFAULT_HOUSE_CONFIG;
  const cleanBlok = (blok || "").toString().trim().toUpperCase();
  const blokCfg = cfgMap[cleanBlok];
  if (!blokCfg || !Array.isArray(blokCfg.kosong)) return false;
  const num = parseInt(noRumah, 10);
  if (isNaN(num) || noRumah.indexOf("-") !== -1) return false;
  return blokCfg.kosong.includes(num);
}

/**
 * Reconciles unpaid daily arrears directly from Transaksi (deduplicated per date/house),
 * excluding Kosong Permanen and Lunas Bulanan, and subtracting Pelunasan payments.
 */
function computeTagihanSummary(dataTrx, dataLunas, houseConfig, houseMeta) {
  const lunasSet = {};
  const daftarLunas = [];
  const metaMap = houseMeta || {};

  if (dataLunas && dataLunas.length > 1) {
    for (let i = 1; i < dataLunas.length; i++) {
      const bStr = normalizeTanggalStr(dataLunas[i][0], null).substring(0, 7);
      const bBlok = (dataLunas[i][1] || "").toString().trim().toUpperCase();
      const bNo = normalizeNoRumah(dataLunas[i][2], bBlok, houseConfig);
      if (bStr && bBlok && bNo) {
        const key = bStr + "_" + bBlok + "_" + bNo;
        lunasSet[key] = true;
        daftarLunas.push(key);
      }
    }
  }

  const latestHarianByDayHouse = {};
  const pelunasanByHouse = {};

  if (dataTrx && dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      const row = dataTrx[i];
      const tipe = (row[6] || "Harian").toString().trim();
      const jenisIuran = (row[9] || "Jimpitan").toString().trim();
      if (jenisIuran !== "Jimpitan") continue;

      const blok = (row[2] || "").toString().trim().toUpperCase();
      const noRumah = normalizeNoRumah(row[3], blok, houseConfig);
      const tglStr = normalizeTanggalStr(row[4], row[0]);
      const nominal = Number(row[5] || 0);
      const status = (row[7] || (nominal > 0 ? "Bayar" : "Kosong")).toString().trim();

      if (tipe === "Bulanan" && blok && noRumah && tglStr) {
        const blnKey = tglStr.substring(0, 7) + "_" + blok + "_" + noRumah;
        lunasSet[blnKey] = true;
        if (daftarLunas.indexOf(blnKey) === -1) daftarLunas.push(blnKey);
      } else if (tipe === "Harian" && blok && noRumah && tglStr.length >= 10) {
        const dayKey = tglStr.substring(0, 10) + "_" + blok + "_" + noRumah;
        latestHarianByDayHouse[dayKey] = {
          tanggal: tglStr.substring(0, 10),
          bulan: tglStr.substring(0, 7),
          blok: blok,
          noRumah: noRumah,
          status: status
        };
      } else if (tipe === "Pelunasan" && blok && noRumah) {
        const hKey = blok + "_" + noRumah;
        pelunasanByHouse[hKey] = (pelunasanByHouse[hKey] || 0) + nominal;
      }
    }
  }

  const allRoundsByHouse = {};
  const kosongByHouse = {};
  Object.keys(latestHarianByDayHouse).forEach(function(dayKey) {
    const entry = latestHarianByDayHouse[dayKey];
    if (isHouseKosongPermanen(entry.blok, entry.noRumah, houseConfig)) return;
    if (lunasSet[entry.bulan + "_" + entry.blok + "_" + entry.noRumah]) return;

    const hKey = entry.blok + "_" + entry.noRumah;
    if (!allRoundsByHouse[hKey]) allRoundsByHouse[hKey] = [];
    allRoundsByHouse[hKey].push(entry);

    if (entry.status !== "Kosong") return;
    if (!kosongByHouse[hKey]) {
      kosongByHouse[hKey] = { blok: entry.blok, noRumah: entry.noRumah, nominal: 0, count: 0, dates: [] };
    }
    kosongByHouse[hKey].nominal += 500;
    kosongByHouse[hKey].count++;
    kosongByHouse[hKey].dates.push(entry.tanggal);
  });

  let totalPiutang = 0;
  const tagihanPerRumah = {};
  const tagihanDetailPerRumah = {};
  const tunggakanList = [];

  Object.keys(kosongByHouse).forEach(function(hKey) {
    const item = kosongByHouse[hKey];
    const paid = pelunasanByHouse[hKey] || 0;
    const sisa = Math.max(0, item.nominal - paid);
    if (sisa > 0) {
      totalPiutang += sisa;
      const sisaCount = Math.round(sisa / 500);
      const rounds = (allRoundsByHouse[hKey] || []).slice().sort(function(a, b) {
        return b.tanggal.localeCompare(a.tanggal);
      });
      let consecutive = 0;
      for (let k = 0; k < rounds.length; k++) {
        if (rounds[k].status === "Kosong") consecutive++;
        else break;
      }
      consecutive = Math.min(consecutive, sisaCount);

      const meta = metaMap[hKey] || {};
      const label = "Blok " + item.blok + " No. " + item.noRumah;
      tagihanPerRumah[label] = sisa;
      tagihanDetailPerRumah[label] = {
        blok: item.blok,
        noRumah: item.noRumah,
        total: sisa,
        count: sisaCount,
        consecutiveDays: consecutive,
        nama: meta.nama || "",
        noWa: meta.noWa || ""
      };
      tunggakanList.push({
        blok: item.blok,
        noRumah: item.noRumah,
        label: label,
        nama: meta.nama || "",
        noWa: meta.noWa || "",
        total: sisa,
        count: sisaCount,
        consecutiveDays: consecutive,
        lastDate: rounds.length > 0 ? rounds[0].tanggal : ""
      });
    }
  });

  tunggakanList.sort(function(a, b) {
    if (b.consecutiveDays !== a.consecutiveDays) return b.consecutiveDays - a.consecutiveDays;
    if (b.total !== a.total) return b.total - a.total;
    return a.label.localeCompare(b.label);
  });

  return {
    totalPiutang: totalPiutang,
    tagihanPerRumah: tagihanPerRumah,
    tagihanDetailPerRumah: tagihanDetailPerRumah,
    tunggakanList: tunggakanList,
    daftarLunas: daftarLunas,
    lunasSet: lunasSet
  };
}

/**
 * Normalizes a spreadsheet cell date/string to "yyyy-MM-dd" (or "yyyy-MM") in GMT+7.
 */
function normalizeTanggalStr(valTanggal, fallbackTs) {
  if (valTanggal instanceof Date || Object.prototype.toString.call(valTanggal) === '[object Date]') {
    return Utilities.formatDate(valTanggal, "GMT+7", "yyyy-MM-dd");
  }
  const str = (valTanggal || "").toString().replace(/'/g, "").trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(str)) return str.substring(0, 10);
  if (/^\d{4}-\d{2}$/.test(str)) return str;
  if (str) {
    const parsed = new Date(str);
    if (!isNaN(parsed.getTime())) {
      return Utilities.formatDate(parsed, "GMT+7", "yyyy-MM-dd");
    }
  }
  if (fallbackTs instanceof Date || Object.prototype.toString.call(fallbackTs) === '[object Date]') {
    return Utilities.formatDate(fallbackTs, "GMT+7", "yyyy-MM-dd");
  }
  return "";
}

/**
 * Computes dashboard summary for Admin and, when namaPetugas is set, per-petugas metrics.
 */
function buildPetugasStats(dataTrx, namaPetugas, houseConfig) {
  const now = new Date();
  const todayStr = Utilities.formatDate(now, "GMT+7", "yyyy-MM-dd");
  const currentMonthStr = todayStr.substring(0, 7);

  const stats = {
    petugas: namaPetugas,
    todayStr: todayStr,
    currentMonth: currentMonthStr,
    totalNominalAll: 0,
    totalTrxAll: 0,
    hariIniNominal: 0,
    hariIniTotalRumah: 0,
    hariIniBayar: 0,
    hariIniKosong: 0,
    hariIniListKosong: [],
    bulanIniNominal: 0,
    bulanIniBayar: 0,
    bulanIniKosong: 0,
    bulanIniBulanan: 0,
    bulanIniHariAktif: 0,
    terakhirTanggal: "",
    terakhirNominal: 0,
    terakhirBayar: 0,
    terakhirKosong: 0,
    terakhirListKosong: [],
    perBlok: {},
    history: []
  };

  const hariAktifSet = {};
  const harianByDate = {};

  for (let i = 1; i < dataTrx.length; i++) {
    const row = dataTrx[i];
    const rowPetugas = (row[1] || "").toString().trim();
    if (rowPetugas !== namaPetugas) continue;

    const ts = row[0];
    const blok = (row[2] || "").toString().trim().toUpperCase();
    const noRumah = normalizeNoRumah(row[3], blok, houseConfig);
    const tglStr = normalizeTanggalStr(row[4], ts);
    const nominal = Number(row[5] || 0);
    const tipe = (row[6] || "Harian").toString().trim();
    const status = (row[7] || (nominal > 0 ? "Bayar" : "Kosong")).toString().trim();
    const jenisIuran = (row[9] || "Jimpitan").toString().trim();
    if (tipe === "Pengeluaran" || jenisIuran !== "Jimpitan") continue;

    stats.totalNominalAll += nominal;
    stats.totalTrxAll++;

    if (tipe === "Harian" && tglStr.length >= 10) {
      const dateKey = tglStr.substring(0, 10);
      if (!harianByDate[dateKey]) {
        harianByDate[dateKey] = { nominal: 0, bayar: 0, kosong: 0, listKosong: [] };
      }
      harianByDate[dateKey].nominal += nominal;
      if (status === "Bayar") harianByDate[dateKey].bayar++;
      else if (status === "Kosong") {
        harianByDate[dateKey].kosong++;
        harianByDate[dateKey].listKosong.push(blok + "-" + noRumah);
      }
    }

    if (tglStr === todayStr) {
      stats.hariIniNominal += nominal;
      if (tipe === "Harian") {
        stats.hariIniTotalRumah++;
        if (status === "Bayar") {
          stats.hariIniBayar++;
        } else if (status === "Kosong") {
          stats.hariIniKosong++;
          stats.hariIniListKosong.push(blok + "-" + noRumah);
        }
      }
    }

    if (tglStr.substring(0, 7) === currentMonthStr) {
      stats.bulanIniNominal += nominal;
      if (tipe === "Harian") {
        if (tglStr.length >= 10) hariAktifSet[tglStr.substring(0, 10)] = true;
        if (status === "Bayar") stats.bulanIniBayar++;
        else if (status === "Kosong") stats.bulanIniKosong++;
      } else if (tipe === "Bulanan") {
        stats.bulanIniBulanan++;
      }

      if (blok) {
        if (!stats.perBlok[blok]) {
          stats.perBlok[blok] = { nominal: 0, bayar: 0, kosong: 0, total: 0 };
        }
        stats.perBlok[blok].nominal += nominal;
        stats.perBlok[blok].total++;
        if (tipe === "Harian") {
          if (status === "Bayar") stats.perBlok[blok].bayar++;
          else if (status === "Kosong") stats.perBlok[blok].kosong++;
        } else if (tipe === "Bulanan") {
          stats.perBlok[blok].bayar++;
        }
      }
    }
  }

  stats.bulanIniHariAktif = Object.keys(hariAktifSet).length;

  const dateKeys = Object.keys(harianByDate).sort().reverse();
  if (dateKeys.length > 0) {
    const latestKey = dateKeys[0];
    stats.terakhirTanggal = latestKey;
    stats.terakhirNominal = harianByDate[latestKey].nominal;
    stats.terakhirBayar = harianByDate[latestKey].bayar;
    stats.terakhirKosong = harianByDate[latestKey].kosong;
    stats.terakhirListKosong = harianByDate[latestKey].listKosong;
  }

  for (let i = dataTrx.length - 1; i >= 1 && stats.history.length < 10; i--) {
    const row = dataTrx[i];
    const rowPetugas = (row[1] || "").toString().trim();
    if (rowPetugas !== namaPetugas) continue;

    const blok = (row[2] || "").toString().trim().toUpperCase();
    const tanggalMentah = row[0];
    let tanggalFormated = "-";
    if (tanggalMentah instanceof Date || Object.prototype.toString.call(tanggalMentah) === '[object Date]') {
      tanggalFormated = Utilities.formatDate(tanggalMentah, "GMT+7", "dd/MM/yyyy HH:mm");
    } else if (tanggalMentah) {
      tanggalFormated = tanggalMentah.toString();
    }
    stats.history.push({
      petugas: rowPetugas,
      blok: blok,
      no: normalizeNoRumah(row[3], blok, houseConfig),
      nominal: row[5],
      tipe: row[6],
      status: row[7],
      catatan: (row[8] || "").toString().trim(),
      jenisIuran: (row[9] || "Jimpitan").toString().trim(),
      tanggal: tanggalFormated
    });
  }

  return stats;
}

function buildMonthlyTrendAndBreakdown(dataTrx) {
  const trendMap = {};
  const iuranBreakdown = {};

  if (dataTrx && dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      const row = dataTrx[i];
      const nom = Number(row[5] || 0);
      const tipe = (row[6] || "Harian").toString().trim();
      const jenisIuran = (row[9] || "Jimpitan").toString().trim();
      const tglStr = normalizeTanggalStr(row[4], row[0]);
      const bln = tglStr.substring(0, 7);

      if (bln && /^\d{4}-\d{2}$/.test(bln)) {
        if (!trendMap[bln]) trendMap[bln] = { bulan: bln, masuk: 0, keluar: 0 };
        if (tipe === "Pengeluaran") trendMap[bln].keluar += nom;
        else trendMap[bln].masuk += nom;
      }

      if (tipe !== "Pengeluaran") {
        iuranBreakdown[jenisIuran] = (iuranBreakdown[jenisIuran] || 0) + nom;
      }
    }
  }

  const monthlyTrend = Object.keys(trendMap).sort().slice(-6).map(function(k) {
    return trendMap[k];
  });

  return { monthlyTrend: monthlyTrend, iuranBreakdown: iuranBreakdown };
}

function getDashboardData(namaPetugas, authToken) {
  const authCheck = requireAuth({ authToken: authToken }, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;
  const houseMeta = settings.houseMeta || {};

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();

  let totalPemasukan = 0;
  let totalPengeluaran = 0;
  let sudahInputHarian = {};
  const lastRoundMap = {};
  const petugasInputToday = {};
  const todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - 45);
  const cutoffStr = Utilities.formatDate(cutoffDate, "GMT+7", "yyyy-MM-dd");

  if (dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      const nom = Number(dataTrx[i][5] || 0);
      const tipeRow = (dataTrx[i][6] || "Harian").toString().trim();
      const jenisIuran = (dataTrx[i][9] || "Jimpitan").toString().trim();
      const rowPetugas = (dataTrx[i][1] || "").toString().trim();

      if (tipeRow === "Pengeluaran") {
        totalPengeluaran += nom;
      } else {
        totalPemasukan += nom;
      }

      if (tipeRow === "Harian" && jenisIuran === "Jimpitan") {
        const tglStr = normalizeTanggalStr(dataTrx[i][4], dataTrx[i][0]).substring(0, 10);
        const rBlok = (dataTrx[i][2] || "").toString().trim().toUpperCase();
        const rNo = normalizeNoRumah(dataTrx[i][3], rBlok, houseConfig);
        const rStatus = (dataTrx[i][7] || (nom > 0 ? "Bayar" : "Kosong")).toString().trim();

        if (tglStr === todayStr && rowPetugas) {
          petugasInputToday[rowPetugas] = true;
        }
        if (tglStr >= cutoffStr) {
          if (!sudahInputHarian[tglStr]) sudahInputHarian[tglStr] = {};
          sudahInputHarian[tglStr][rBlok + "_" + rNo] = rStatus;
        }
        if (rBlok && rNo && tglStr.length >= 10) {
          if (!lastRoundMap[rBlok] || tglStr > lastRoundMap[rBlok].tanggal) {
            lastRoundMap[rBlok] = { tanggal: tglStr, statuses: {} };
          }
          if (tglStr === lastRoundMap[rBlok].tanggal) {
            lastRoundMap[rBlok].statuses[rNo] = (rStatus === "Bayar") ? "bayar" : "kosong";
          }
        }
      }
    }
  }

  const totalSaldo = totalPemasukan - totalPengeluaran;
  const tagihanSummary = computeTagihanSummary(dataTrx, dataLunas, houseConfig, houseMeta);
  const analytics = buildMonthlyTrendAndBreakdown(dataTrx);

  const hariNames = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  const hariIniNama = hariNames[new Date().getDay()];
  const petugasBertugas = (settings.petugasList || []).filter(function(p) {
    return (p.jadwalHari || "").toLowerCase().indexOf(hariIniNama.toLowerCase()) !== -1;
  }).map(function(p) { return p.nama; });
  const belumInputMalamIni = petugasBertugas.filter(function(nama) { return !petugasInputToday[nama]; });

  let history = [];
  if (dataTrx.length > 1) {
    let start = Math.max(1, dataTrx.length - 10);
    for (let i = dataTrx.length - 1; i >= start; i--) {
      const rBlok = (dataTrx[i][2] || "").toString().trim().toUpperCase();
      let tanggalMentah = dataTrx[i][0];
      let tanggalFormated = "-";
      if (tanggalMentah instanceof Date || Object.prototype.toString.call(tanggalMentah) === '[object Date]') {
        tanggalFormated = Utilities.formatDate(tanggalMentah, "GMT+7", "dd/MM/yyyy HH:mm");
      } else if (tanggalMentah) {
        tanggalFormated = tanggalMentah.toString();
      }
      history.push({
        petugas: dataTrx[i][1],
        blok: rBlok,
        no: normalizeNoRumah(dataTrx[i][3], rBlok, houseConfig),
        nominal: dataTrx[i][5],
        tipe: dataTrx[i][6],
        status: dataTrx[i][7],
        catatan: (dataTrx[i][8] || "").toString().trim(),
        jenisIuran: (dataTrx[i][9] || "Jimpitan").toString().trim(),
        tanggal: tanggalFormated
      });
    }
  }

  const petugasClean = (namaPetugas || "").toString().trim();
  const petugasStats = petugasClean ? buildPetugasStats(dataTrx, petugasClean, houseConfig) : null;

  return {
    totalSaldo: totalSaldo,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    totalPiutang: tagihanSummary.totalPiutang,
    tunggakanList: tagihanSummary.tunggakanList,
    history: history,
    daftarLunas: tagihanSummary.daftarLunas,
    sudahInputHarian: sudahInputHarian,
    lastRoundPerBlok: lastRoundMap,
    monthlyTrend: analytics.monthlyTrend,
    iuranBreakdown: analytics.iuranBreakdown,
    tonightDuty: {
      hariIni: hariIniNama,
      petugasBertugas: petugasBertugas,
      belumInput: belumInputMalamIni
    },
    petugasStats: petugasStats,
    pendingSetoranList: authCheck.auth.role === "admin" ? listSetoranRows(ss, "", "Menunggu") : [],
    pengumumanAktif: listPengumumanRows(ss, false),
    appConfig: getPublicConfig(settings)
  };
}

function getTransparansiKas() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();

  let totalPemasukan = 0;
  let totalPengeluaran = 0;
  for (let i = 1; i < dataTrx.length; i++) {
    const nom = Number(dataTrx[i][5] || 0);
    const tipe = (dataTrx[i][6] || "Harian").toString().trim();
    if (tipe === "Pengeluaran") totalPengeluaran += nom;
    else totalPemasukan += nom;
  }

  const tagihanSummary = computeTagihanSummary(dataTrx, dataLunas, houseConfig, {});
  const analytics = buildMonthlyTrendAndBreakdown(dataTrx);

  return {
    status: "success",
    totalSaldo: totalPemasukan - totalPengeluaran,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    totalPiutangRT: tagihanSummary.totalPiutang,
    targetKas: settings.targetKas || DEFAULT_TARGET_KAS,
    monthlyTrend: analytics.monthlyTrend,
    iuranBreakdown: analytics.iuranBreakdown,
    pengumumanAktif: listPengumumanRows(ss, false)
  };
}

function getLaporanData(authToken) {
  const authCheck = requireAuth({ authToken: authToken }, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;
  const houseMeta = settings.houseMeta || {};

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();
  const tagihanSummary = computeTagihanSummary(dataTrx, dataLunas, houseConfig, houseMeta);
  const analytics = buildMonthlyTrendAndBreakdown(dataTrx);

  let rekapHarian = {};
  let rekapBulanan = {};
  let pengeluaranList = [];
  let totalPemasukan = 0;
  let totalPengeluaran = 0;

  if (dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      let row = dataTrx[i];
      let ts = row[0];
      let petugas = row[1] || "-";
      let blok = row[2] ? row[2].toString().trim().toUpperCase() : "-";
      let noRumah = normalizeNoRumah(row[3], blok, houseConfig) || "-";
      let valTanggal = row[4];
      let nominal = Number(row[5] || 0);
      let tipe = row[6] ? row[6].toString().trim() : "Harian";
      let status = row[7] ? row[7].toString().trim() : "";
      let catatan = (row[8] || "").toString().trim();
      let jenisIuran = (row[9] || "Jimpitan").toString().trim();

      let normalizedDate = normalizeTanggalStr(valTanggal, ts);
      let tglLaporanStr = normalizedDate.length >= 10
        ? normalizedDate.substring(0, 10)
        : (ts instanceof Date || Object.prototype.toString.call(ts) === '[object Date]' ? Utilities.formatDate(ts, "GMT+7", "yyyy-MM-dd") : ts.toString().substring(0, 10));

      let targetBln = normalizedDate.substring(0, 7);
      if (!targetBln) targetBln = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM");

      if (!rekapBulanan[targetBln]) {
        rekapBulanan[targetBln] = { harian: 0, bulanan: 0, pelunasan: 0, pengeluaran: 0, total: 0, perIuran: {}, rincianRumah: {}, matrix: {} };
      }

      if (tipe === "Pengeluaran") {
        totalPengeluaran += nominal;
        rekapBulanan[targetBln].pengeluaran += nominal;
        pengeluaranList.push({
          rowIndex: i + 1,
          tanggal: normalizedDate,
          kategori: row[2] ? row[2].toString().trim() : "Operasional",
          keterangan: row[3] ? row[3].toString().trim() : "-",
          nominal: nominal,
          petugas: petugas
        });
        continue;
      }

      totalPemasukan += nominal;
      rekapBulanan[targetBln].perIuran[jenisIuran] = (rekapBulanan[targetBln].perIuran[jenisIuran] || 0) + nominal;

      if (jenisIuran !== "Jimpitan") {
        rekapBulanan[targetBln].total += nominal;
        continue;
      }

      let dNum = 1;
      if (/^\d{4}-\d{2}-\d{2}/.test(normalizedDate)) {
        dNum = parseInt(normalizedDate.substring(8, 10), 10) || 1;
      }

      let rKey = "Blok " + blok + " No. " + noRumah;

      if (!rekapBulanan[targetBln].matrix[blok]) rekapBulanan[targetBln].matrix[blok] = {};
      if (!rekapBulanan[targetBln].matrix[blok][noRumah]) rekapBulanan[targetBln].matrix[blok][noRumah] = {};
      if (!rekapBulanan[targetBln].rincianRumah[rKey]) {
        rekapBulanan[targetBln].rincianRumah[rKey] = { harian: 0, bulanan: 0, total: 0 };
      }

      if (tipe === "Harian") {
        rekapBulanan[targetBln].matrix[blok][noRumah][dNum] = nominal;

        if (!rekapHarian[tglLaporanStr]) rekapHarian[tglLaporanStr] = { terisi: 0, kosong: 0, total: 0, rincian: [] };

        rekapHarian[tglLaporanStr].rincian.push({
          rumah: rKey,
          status: status,
          nominal: nominal,
          catatan: catatan
        });

        if (status === "Bayar") {
          rekapHarian[tglLaporanStr].terisi++;
          rekapHarian[tglLaporanStr].total += nominal;

          rekapBulanan[targetBln].harian += nominal;
          rekapBulanan[targetBln].total += nominal;
          rekapBulanan[targetBln].rincianRumah[rKey].harian += nominal;
          rekapBulanan[targetBln].rincianRumah[rKey].total += nominal;
        } else if (status === "Kosong") {
          rekapHarian[tglLaporanStr].kosong++;
        }
      } else if (tipe === "Bulanan") {
        rekapBulanan[targetBln].matrix[blok][noRumah].isLunas = true;

        rekapBulanan[targetBln].bulanan += nominal;
        rekapBulanan[targetBln].total += nominal;
        rekapBulanan[targetBln].rincianRumah[rKey].bulanan += nominal;
        rekapBulanan[targetBln].rincianRumah[rKey].total += nominal;
      } else if (tipe === "Pelunasan") {
        rekapBulanan[targetBln].pelunasan += nominal;
        rekapBulanan[targetBln].total += nominal;
        rekapBulanan[targetBln].rincianRumah[rKey].total += nominal;
      }
    }
  }

  pengeluaranList.reverse();

  const rekapPetugasData = buildRekapPetugas(ss, settings);
  return {
    totalKosongNominal: tagihanSummary.totalPiutang,
    tagihanPerRumah: tagihanSummary.tagihanPerRumah,
    tagihanDetailPerRumah: tagihanSummary.tagihanDetailPerRumah,
    tunggakanList: tagihanSummary.tunggakanList,
    pengeluaranList: pengeluaranList,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    totalSaldo: totalPemasukan - totalPengeluaran,
    monthlyTrend: analytics.monthlyTrend,
    iuranBreakdown: analytics.iuranBreakdown,
    rekapHarian: rekapHarian,
    rekapBulanan: rekapBulanan,
    rekapPetugas: rekapPetugasData.rows,
    rekapPetugasBulan: rekapPetugasData.bulan
  };
}

function getCekWargaData(blokInput, noInput, authToken) {
  const authCheck = requireAuth({ authToken: authToken }, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;

  const blok = (blokInput || "").toString().trim().toUpperCase();
  const noRumah = normalizeNoRumah(noInput || "", blok, houseConfig);

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();

  let totalPemasukan = 0;
  let totalPengeluaran = 0;
  const riwayatRumah = [];

  for (let i = 1; i < dataTrx.length; i++) {
    const nom = Number(dataTrx[i][5] || 0);
    const tipe = (dataTrx[i][6] || "Harian").toString().trim();
    if (tipe === "Pengeluaran") totalPengeluaran += nom;
    else totalPemasukan += nom;
  }

  if (blok && noRumah) {
    for (let i = dataTrx.length - 1; i >= 1 && riwayatRumah.length < 12; i--) {
      const rBlok = (dataTrx[i][2] || "").toString().trim().toUpperCase();
      const rNo = normalizeNoRumah(dataTrx[i][3], rBlok, houseConfig);
      const rTipe = (dataTrx[i][6] || "Harian").toString().trim();
      if (rTipe === "Pengeluaran") continue;
      if (rBlok === blok && rNo === noRumah) {
        riwayatRumah.push({
          tanggal: normalizeTanggalStr(dataTrx[i][4], dataTrx[i][0]),
          nominal: Number(dataTrx[i][5] || 0),
          tipe: rTipe,
          status: (dataTrx[i][7] || "").toString().trim()
        });
      }
    }
  }

  const tagihanSummary = computeTagihanSummary(dataTrx, dataLunas, houseConfig);
  const rumahLabel = "Blok " + blok + " No. " + noRumah;
  const rumahDetail = (blok && noRumah && tagihanSummary.tagihanDetailPerRumah[rumahLabel])
    ? tagihanSummary.tagihanDetailPerRumah[rumahLabel]
    : { total: 0, count: 0 };

  const bulanLunasList = [];
  if (blok && noRumah) {
    for (let i = 1; i < dataLunas.length; i++) {
      const lBlok = (dataLunas[i][1] || "").toString().trim().toUpperCase();
      const lNo = normalizeNoRumah(dataLunas[i][2], lBlok, houseConfig);
      if (lBlok === blok && lNo === noRumah) {
        bulanLunasList.push(normalizeTanggalStr(dataLunas[i][0], null).substring(0, 7));
      }
    }
  }

  return {
    status: "success",
    totalSaldo: totalPemasukan - totalPengeluaran,
    totalPiutangRT: tagihanSummary.totalPiutang,
    blok: blok,
    noRumah: noRumah,
    tunggakanNominal: rumahDetail.total || 0,
    tunggakanCount: rumahDetail.count || 0,
    bulanLunasList: bulanLunasList.sort().reverse(),
    riwayatRumah: riwayatRumah
  };
}

function resetSemuaData(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!data || data.confirmText !== "RESET") {
    return { status: "error", message: "Konfirmasi reset tidak valid. Ketik RESET untuk melanjutkan." };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    bersihkanArsipKedaluwarsa(ss);
    const sheetNames = ["Transaksi", "Tagihan", "BulananLunas", "Setoran"];
    const entries = [];
    sheetNames.forEach(function(name) {
      const sheet = ss.getSheetByName(name);
      if (sheet && sheet.getLastRow() > 1) {
        const numCols = Math.max(1, sheet.getLastColumn() || 1);
        entries.push({
          sheetName: name,
          rows: sheet.getRange(2, 1, sheet.getLastRow() - 1, numCols).getValues()
        });
      }
    });
    const archived = arsipkanBaris(ss, "reset", entries);
    sheetNames.forEach(function(name) {
      const sheet = ss.getSheetByName(name);
      if (sheet && sheet.getLastRow() > 1) {
        sheet.deleteRows(2, sheet.getLastRow() - 1);
      }
    });
    writeAuditLog(auth, "reset_data", { resetId: archived.resetId, barisDiarsipkan: archived.count });
    const batas = Utilities.formatDate(archived.expiresAt, "Asia/Jakarta", "dd-MM-yyyy");
    return {
      status: "success",
      message: "Semua data berhasil direset. " + archived.count + " baris diarsipkan dan dapat dipulihkan Admin sebelum " + batas + " (90 hari).",
      resetId: archived.resetId,
      archivedRows: archived.count
    };
  } finally {
    lock.releaseLock();
  }
}

function pulihkanResetData(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    bersihkanArsipKedaluwarsa(ss);
    const sheet = getArsipHapusSheet(ss);
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return { status: "error", message: "Tidak ada arsip reset yang dapat dipulihkan." };
    }
    const rows = sheet.getRange(2, 1, lastRow - 1, 7).getValues();
    let targetResetId = "";
    let targetDeletedAt = 0;
    rows.forEach(function(r) {
      const jenis = (r[6] || "").toString().trim();
      const restoredAt = (r[5] || "").toString().trim();
      const deletedAt = r[1] instanceof Date ? r[1].getTime() : new Date(r[1]).getTime();
      if (jenis === "reset" && !restoredAt && !isNaN(deletedAt) && deletedAt >= targetDeletedAt) {
        targetDeletedAt = deletedAt;
        targetResetId = (r[0] || "").toString();
      }
    });
    if (!targetResetId) {
      return { status: "error", message: "Tidak ada arsip reset yang belum dipulihkan dan masih dalam masa 90 hari." };
    }
    let restored = 0;
    const now = new Date();
    rows.forEach(function(r, idx) {
      if ((r[0] || "").toString() !== targetResetId) return;
      const targetSheet = getSheetSafe(ss, (r[3] || "").toString());
      targetSheet.appendRow(deserializeArsipRow(r[4]));
      sheet.getRange(idx + 2, 6).setValue(now);
      restored++;
    });
    writeAuditLog(auth, "pulihkan_reset", { resetId: targetResetId, barisDipulihkan: restored });
    return {
      status: "success",
      message: restored + " baris data berhasil dipulihkan dari arsip reset terakhir.",
      resetId: targetResetId,
      restoredRows: restored
    };
  } finally {
    lock.releaseLock();
  }
}

function getRiwayatPetugas(namaPetugas, filterTanggal, limitParam, offsetParam, paginated, authToken) {
  const authCheck = requireAuth({ authToken: authToken }, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Transaksi");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) {
    return paginated ? { rows: [], total: 0, hasMore: false } : [];
  }

  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;
  const numCols = Math.max(8, Math.min(10, sheet.getLastColumn() || 8));
  const rows = sheet.getRange(2, 1, lastRow - 1, numCols).getValues();
  const cleanFilterTgl = (filterTanggal || "").toString().trim().substring(0, 10);
  const offset = Math.max(0, parseInt(offsetParam, 10) || 0);
  // If filtering by a specific date, return ALL entries for that date (no 50-row cutoff!)
  const defaultLimit = cleanFilterTgl ? 0 : 100;
  const limit = (limitParam !== undefined && limitParam !== null && limitParam !== "")
    ? Math.max(0, parseInt(limitParam, 10) || 0)
    : defaultLimit;

  const matched = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const petugasRow = (r[1] || "").toString().trim();
    const tipeRow = (r[6] || "").toString().trim();
    if (tipeRow === "Pengeluaran") continue;
    if (namaPetugas && petugasRow !== namaPetugas) continue;

    const tglStr = normalizeTanggalStr(r[4], r[0]);
    if (cleanFilterTgl && tglStr.substring(0, 10) !== cleanFilterTgl) continue;

    const blok = (r[2] || "").toString().trim().toUpperCase();
    matched.push({
      rowIndex: i + 2,
      petugas: petugasRow,
      blok: blok,
      noRumah: normalizeNoRumah(r[3], blok, houseConfig),
      tanggal: tglStr,
      nominal: Number(r[5]) || 0,
      tipe: tipeRow,
      status: (r[7] || "").toString().trim(),
      catatan: (r[8] || "").toString().trim(),
      jenisIuran: (r[9] || "Jimpitan").toString().trim()
    });
  }

  const total = matched.length;
  const sliced = limit > 0 ? matched.slice(offset, offset + limit) : matched.slice(offset);
  if (paginated) {
    return {
      rows: sliced,
      total: total,
      hasMore: limit > 0 && (offset + sliced.length < total)
    };
  }
  return sliced;
}

// EDIT_RIWAYAT_PETUGAS_V1: petugas boleh mengoreksi riwayat Harian miliknya sendiri.
function updateTransaksi(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const settings = getPengaturanData(ss);
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;
  const rowIndex = Number(data && data.rowIndex);
  if (!Number.isInteger(rowIndex) || rowIndex < 2) {
    return { status: "error", message: "Baris data tidak ditemukan." };
  }

  // Kunci selama baca-cek-tulis agar kepemilikan baris tidak berubah di tengah proses.
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (rowIndex > sheet.getLastRow()) {
      return { status: "error", message: "Baris data tidak ditemukan." };
    }
    const existingRow = sheet.getRange(rowIndex, 1, 1, 9).getValues()[0];
    const pemilikBaris = (existingRow[1] || "").toString().trim();
    const tipeRow = (existingRow[6] || "").toString().trim();
    const oldStatus = (existingRow[7] || "").toString().trim();
    const blok = (existingRow[2] || "").toString().trim().toUpperCase();
    const rNo = normalizeNoRumah(existingRow[3], blok, houseConfig);

    if (auth.role === "petugas" && (tipeRow !== "Harian" || pemilikBaris !== auth.petugas)) {
      return {
        status: "error",
        code: "AUTH_FORBIDDEN",
        message: "Akses ditolak: petugas hanya dapat mengedit riwayat Harian atas namanya sendiri."
      };
    }

    const lockedErrUpdate = tolakMutasiPeriodeTerkunci(ss, existingRow[4]);
    if (lockedErrUpdate) return lockedErrUpdate;

    const newStatus = (data.status === undefined || data.status === null || data.status === "")
      ? oldStatus
      : data.status.toString().trim();
    const statusDiizinkan = auth.role === "petugas"
      ? ["Bayar", "Kosong"]
      : ["Bayar", "Kosong", "Lunas", "Keluar"];
    if (statusDiizinkan.indexOf(newStatus) === -1) {
      return { status: "error", message: "Status transaksi tidak valid." };
    }

    const nominalMentah = (data.nominal === undefined || data.nominal === null || data.nominal === "")
      ? existingRow[5]
      : data.nominal;
    let nominalBaru = Number(nominalMentah);
    if (!Number.isFinite(nominalBaru) || nominalBaru < 0) {
      return { status: "error", message: "Nominal transaksi harus berupa angka 0 atau lebih." };
    }
    if (newStatus === "Kosong") nominalBaru = 0;

    // Also repair NoRumah cell format if it had been corrupted to a Date
    if (existingRow[3] instanceof Date || Object.prototype.toString.call(existingRow[3]) === "[object Date]") {
      sheet.getRange(rowIndex, 4).setValue(formatNoRumahForSheet(rNo));
    }
    sheet.getRange(rowIndex, 6).setValue(nominalBaru);
    sheet.getRange(rowIndex, 8).setValue(newStatus);
    if (data.catatan !== undefined) {
      sheet.getRange(rowIndex, 9).setValue((data.catatan || "").toString().trim());
    }

    if (tipeRow === "Harian") {
      const tglStr = normalizeTanggalStr(existingRow[4], existingRow[0]);
      syncTagihanForHarianChange(sheetTagihan, blok, rNo, tglStr, oldStatus, newStatus, houseConfig);
    }
    writeAuditLog(auth, "update_transaksi", {
      rowIndex: rowIndex, blok: blok, noRumah: rNo, tipe: tipeRow,
      aktorRole: auth.role,
      aktorNama: auth.petugas || (auth.role === "admin" ? "Admin" : "-"),
      pemilikBaris: pemilikBaris,
      statusLama: oldStatus, statusBaru: newStatus,
      nominalLama: existingRow[5], nominalBaru: nominalBaru
    });
    return { status: "success", message: "Data berhasil diperbarui." };
  } finally {
    lock.releaseLock();
  }
}

// ===== PENGUMUMAN, SETORAN, AUDIT LOG (integrasi fitur) =====
const FOTO_SETORAN_MAX_CHARS = 45000;

function listPengumumanRows(ss, includeArchived) {
  const sheet = getSheetSafe(ss, "Pengumuman");
  if (sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
  const out = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const status = (rows[i][4] || "Aktif").toString().trim() || "Aktif";
    if (!includeArchived && status !== "Aktif") continue;
    out.push({
      rowIndex: i + 2,
      tanggal: normalizeTanggalStr(rows[i][1], rows[i][0]).substring(0, 10),
      judul: (rows[i][2] || "").toString(),
      isi: (rows[i][3] || "").toString(),
      status: status,
      penulis: (rows[i][5] || "").toString()
    });
  }
  return out;
}

function getPengumumanList(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const includeArchived = !!(data && data.includeArchived) && authCheck.auth.role === "admin";
  return { status: "success", rows: listPengumumanRows(SpreadsheetApp.getActiveSpreadsheet(), includeArchived) };
}

function simpanPengumuman(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const tanggal = (data && data.tanggal ? data.tanggal : "").toString().trim().substring(0, 10);
  const judul = (data && data.judul ? data.judul : "").toString().trim();
  const isi = (data && data.isi ? data.isi : "").toString().trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) return { status: "error", message: "Tanggal pengumuman tidak valid." };
  if (!judul || judul.length > 120) return { status: "error", message: "Judul pengumuman wajib diisi, maksimal 120 karakter." };
  if (!isi || isi.length > 1000) return { status: "error", message: "Isi pengumuman wajib diisi, maksimal 1000 karakter." };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  getSheetSafe(ss, "Pengumuman").appendRow([new Date(), tanggal, judul, isi, "Aktif", "Admin"]);
  writeAuditLog(authCheck.auth, "simpan_pengumuman", { tanggal: tanggal, judul: judul });
  return { status: "success", message: "Pengumuman berhasil diterbitkan." };
}

function ubahStatusPengumuman(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const status = (data && data.status ? data.status : "").toString().trim();
  if (status !== "Aktif" && status !== "Arsip") return { status: "error", message: "Status pengumuman tidak valid." };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Pengumuman");
  const rowIndex = Number(data && data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) return { status: "error", message: "Pengumuman tidak ditemukan." };
  const judul = (sheet.getRange(rowIndex, 3).getValue() || "").toString();
  sheet.getRange(rowIndex, 5).setValue(status);
  writeAuditLog(authCheck.auth, "ubah_status_pengumuman", { rowIndex: rowIndex, judul: judul, status: status });
  return { status: "success", message: "Status pengumuman diperbarui menjadi " + status + "." };
}

function hapusPengumuman(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Pengumuman");
  const rowIndex = Number(data && data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) return { status: "error", message: "Pengumuman tidak ditemukan." };
  const judul = (sheet.getRange(rowIndex, 3).getValue() || "").toString();
  sheet.deleteRow(rowIndex);
  writeAuditLog(authCheck.auth, "hapus_pengumuman", { rowIndex: rowIndex, judul: judul });
  return { status: "success", message: "Pengumuman berhasil dihapus." };
}

function listSetoranRows(ss, petugasFilter, statusFilter) {
  const sheet = getSheetSafe(ss, "Setoran");
  if (sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getValues();
  const out = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const petugas = (rows[i][2] || "").toString().trim();
    const status = (rows[i][6] || "Menunggu").toString().trim() || "Menunggu";
    if (petugasFilter && petugas !== petugasFilter) continue;
    if (statusFilter && status !== statusFilter) continue;
    out.push({
      rowIndex: i + 2,
      tanggal: normalizeTanggalStr(rows[i][1], rows[i][0]).substring(0, 10),
      petugas: petugas,
      nominal: Number(rows[i][3] || 0),
      catatan: (rows[i][4] || "").toString(),
      fotoData: (rows[i][5] || "").toString(),
      status: status,
      dikonfirmasiOleh: (rows[i][7] || "").toString(),
      dikonfirmasiPada: rows[i][8] ? normalizeTanggalStr(rows[i][8], null) : ""
    });
  }
  return out;
}

// Saldo setoran petugas: uang yang sudah diambil/dicatat atas nama petugas
// dikurangi setoran yang sudah tercatat (terkonfirmasi + menunggu).
// Yang dihitung sebagai "diambil": transaksi berstatus Bayar atas nama petugas
// bertipe Harian, Bulanan, dan IuranLain (Bulanan/IuranLain diinput Admin atas
// nama petugas, uangnya dipegang petugas tersebut). Pelunasan tidak dihitung
// karena selalu dicatat atas nama Admin, Pengeluaran dan Kosong juga tidak.
// Harian didedupe per tanggal+rumah dan Bulanan per bulan+rumah (baris terakhir
// menang) agar koreksi/duplikat lama tidak menghitung uang yang sama dua kali.
function hitungSaldoSetoran(ss, petugas) {
  const rincian = {
    harian: { nominal: 0, jumlah: 0 },
    bulanan: { nominal: 0, jumlah: 0 },
    iuranLain: { nominal: 0, jumlah: 0 }
  };
  let totalDiambil = 0;
  let jumlahTransaksi = 0;
  const rumahSet = {};
  let tanggalTerakhirDiambil = "";

  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const dataTrx = sheetTrx.getDataRange().getValues();
  const harianTerakhir = {};
  const bulananTerakhir = {};
  const iuranLainRows = [];
  for (let i = 1; i < dataTrx.length; i++) {
    const row = dataTrx[i];
    const tipe = (row[6] || "Harian").toString().trim() || "Harian";
    if (tipe !== "Harian" && tipe !== "Bulanan" && tipe !== "IuranLain") continue;
    const nominal = Number(row[5] || 0);
    const entry = {
      petugas: (row[1] || "").toString().trim(),
      blok: (row[2] || "").toString().trim().toUpperCase(),
      noRumah: (row[3] || "").toString().trim(),
      tanggal: normalizeTanggalStr(row[4], row[0]).substring(0, 10),
      nominal: isNaN(nominal) ? 0 : nominal,
      tipe: tipe,
      status: (row[7] || (nominal > 0 ? "Bayar" : "Kosong")).toString().trim(),
      jenisIuran: (row[9] || "Jimpitan").toString().trim()
    };
    if (tipe === "Harian") {
      harianTerakhir[entry.tanggal + "_" + entry.blok + "_" + entry.noRumah] = entry;
    } else if (tipe === "Bulanan") {
      bulananTerakhir[entry.tanggal.substring(0, 7) + "_" + entry.blok + "_" + entry.noRumah + "_" + entry.jenisIuran] = entry;
    } else {
      iuranLainRows.push(entry);
    }
  }
  const entries = Object.keys(harianTerakhir).map(function(k) { return harianTerakhir[k]; })
    .concat(Object.keys(bulananTerakhir).map(function(k) { return bulananTerakhir[k]; }))
    .concat(iuranLainRows);
  entries.forEach(function(entry) {
    if (entry.petugas !== petugas) return;
    if (entry.status !== "Bayar" || entry.nominal <= 0) return;
    totalDiambil += entry.nominal;
    jumlahTransaksi++;
    rumahSet[entry.blok + "_" + entry.noRumah] = true;
    if (entry.tanggal > tanggalTerakhirDiambil) tanggalTerakhirDiambil = entry.tanggal;
    const bucket = entry.tipe === "Harian" ? rincian.harian
      : (entry.tipe === "Bulanan" ? rincian.bulanan : rincian.iuranLain);
    bucket.nominal += entry.nominal;
    bucket.jumlah++;
  });

  let sudahDisetorTerkonfirmasi = 0;
  let setoranPending = 0;
  let tanggalSetoranTerakhir = "";
  let tanggalSetoranTerkonfirmasiTerakhir = "";
  const sheetSetoran = getSheetSafe(ss, "Setoran");
  const dataSetoran = sheetSetoran.getDataRange().getValues();
  for (let j = 1; j < dataSetoran.length; j++) {
    if ((dataSetoran[j][2] || "").toString().trim() !== petugas) continue;
    const nominalSetor = Number(dataSetoran[j][3] || 0);
    if (isNaN(nominalSetor) || nominalSetor <= 0) continue;
    const statusSetor = (dataSetoran[j][6] || "Menunggu").toString().trim() || "Menunggu";
    const tglSetor = normalizeTanggalStr(dataSetoran[j][1], dataSetoran[j][0]).substring(0, 10);
    if (tglSetor > tanggalSetoranTerakhir) tanggalSetoranTerakhir = tglSetor;
    if (statusSetor === "Dikonfirmasi" || statusSetor === "Sudah Diterima") {
      sudahDisetorTerkonfirmasi += nominalSetor;
      if (tglSetor > tanggalSetoranTerkonfirmasiTerakhir) tanggalSetoranTerkonfirmasiTerakhir = tglSetor;
    } else {
      setoranPending += nominalSetor;
    }
  }

  const selisih = totalDiambil - sudahDisetorTerkonfirmasi - setoranPending;
  return {
    petugas: petugas,
    totalDiambil: totalDiambil,
    rincian: rincian,
    jumlahTransaksi: jumlahTransaksi,
    jumlahRumah: Object.keys(rumahSet).length,
    tanggalTerakhirDiambil: tanggalTerakhirDiambil,
    sudahDisetorTerkonfirmasi: sudahDisetorTerkonfirmasi,
    setoranPending: setoranPending,
    sisaWajibSetor: Math.max(selisih, 0),
    kelebihanSetor: Math.max(-selisih, 0),
    tanggalSetoranTerakhir: tanggalSetoranTerakhir,
    tanggalSetoranTerkonfirmasiTerakhir: tanggalSetoranTerkonfirmasiTerakhir
  };
}

function getSaldoSetoran(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let petugas = (data && data.petugas ? data.petugas : "").toString().trim();
  if (auth.role === "petugas") {
    // Petugas hanya boleh melihat saldonya sendiri, apa pun yang diminta frontend.
    petugas = auth.petugas;
  } else {
    const settings = getPengaturanData(ss);
    if ((settings.petugasList || []).map(function(p) { return p.nama; }).indexOf(petugas) === -1) {
      return { status: "error", message: "Pilih petugas yang valid terlebih dahulu." };
    }
  }
  return { status: "success", saldo: hitungSaldoSetoran(ss, petugas) };
}

function simpanSetoran(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  let petugas = (data && data.petugas ? data.petugas : "").toString().trim();
  if (auth.role === "petugas") {
    petugas = auth.petugas;
  } else if ((settings.petugasList || []).map(function(p) { return p.nama; }).indexOf(petugas) === -1) {
    return { status: "error", message: "Pilih petugas yang valid terlebih dahulu." };
  }
  const tanggal = (data && data.tanggal ? data.tanggal : "").toString().trim().substring(0, 10);
  const nominal = parseInt(data && data.nominal, 10) || 0;
  const catatan = (data && data.catatan ? data.catatan : "").toString().trim().substring(0, 300);
  const fotoData = (data && data.fotoData ? data.fotoData : "").toString().trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggal)) return { status: "error", message: "Tanggal setoran tidak valid." };
  if (nominal <= 0) return { status: "error", message: "Nominal setoran harus lebih dari 0." };
  if (fotoData) {
    if (!/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+/=]+$/.test(fotoData)) {
      return { status: "error", message: "Foto bukti harus berupa gambar JPG, PNG, atau WebP." };
    }
    if (fotoData.length > FOTO_SETORAN_MAX_CHARS) {
      return { status: "error", message: "Foto bukti terlalu besar. Gunakan foto yang lebih kecil/terkompres." };
    }
  }
  const lockedErrSetoran = tolakMutasiPeriodeTerkunci(ss, tanggal);
  if (lockedErrSetoran) return lockedErrSetoran;
  // Nominal berbeda dari sisa tetap sah (setoran parsial/kelebihan); server hanya
  // mencatat sisa menurut hitungan server ke audit, tidak menolak kiriman.
  const lockSetoran = LockService.getScriptLock();
  lockSetoran.waitLock(10000);
  try {
    const saldoSebelum = hitungSaldoSetoran(ss, petugas);
    getSheetSafe(ss, "Setoran").appendRow([new Date(), tanggal, petugas, nominal, catatan, fotoData, "Menunggu", "", ""]);
    writeAuditLog(auth, "simpan_setoran", {
      tanggal: tanggal, atasNama: petugas, nominal: nominal, adaFoto: !!fotoData,
      sisaWajibSetorSebelum: saldoSebelum.sisaWajibSetor,
      selisihDariSisa: nominal - saldoSebelum.sisaWajibSetor
    });
    return {
      status: "success",
      message: "Bukti setoran berhasil dikirim, menunggu konfirmasi Admin.",
      saldo: hitungSaldoSetoran(ss, petugas)
    };
  } finally {
    lockSetoran.releaseLock();
  }
}

function getSetoranList(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const auth = authCheck.auth;
  const petugasFilter = auth.role === "petugas"
    ? auth.petugas
    : ((data && data.petugas ? data.petugas : "").toString().trim());
  return { status: "success", rows: listSetoranRows(SpreadsheetApp.getActiveSpreadsheet(), petugasFilter, "") };
}

function konfirmasiSetoran(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Setoran");
  const rowIndex = Number(data && data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) return { status: "error", message: "Data setoran tidak ditemukan." };
  const row = sheet.getRange(rowIndex, 1, 1, 9).getValues()[0];
  const status = (row[6] || "Menunggu").toString().trim() || "Menunggu";
  if (status === "Dikonfirmasi") {
    return { status: "success", message: "Setoran ini sudah dikonfirmasi sebelumnya.", alreadyConfirmed: true };
  }
  const lockedErrKonfirmasi = tolakMutasiPeriodeTerkunci(ss, row[1]);
  if (lockedErrKonfirmasi) return lockedErrKonfirmasi;
  sheet.getRange(rowIndex, 7).setValue("Dikonfirmasi");
  sheet.getRange(rowIndex, 8).setValue("Admin");
  sheet.getRange(rowIndex, 9).setValue(new Date());
  writeAuditLog(authCheck.auth, "konfirmasi_setoran", {
    rowIndex: rowIndex, petugas: (row[2] || "").toString(), nominal: Number(row[3] || 0)
  });
  return { status: "success", message: "Setoran berhasil dikonfirmasi diterima." };
}

function getAuditLog(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const tanggal = (data && data.tanggal ? data.tanggal : "").toString().trim().substring(0, 10);
  const pelaku = (data && data.pelaku ? data.pelaku : "").toString().trim();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(AUDIT_LOG_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return { status: "success", rows: [] };
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
  const out = [];
  for (let i = rows.length - 1; i >= 0 && out.length < 200; i--) {
    const waktu = rows[i][0];
    const tglStr = normalizeTanggalStr(waktu, null).substring(0, 10);
    const aktor = (rows[i][2] || "").toString().trim();
    if (tanggal && tglStr !== tanggal) continue;
    if (pelaku && aktor !== pelaku) continue;
    out.push({
      timestamp: waktu instanceof Date ? waktu.toISOString() : (waktu || "").toString(),
      waktu: tglStr,
      role: (rows[i][1] || "").toString(),
      pelaku: aktor,
      aktor: aktor,
      aksi: (rows[i][3] || "").toString(),
      detail: (rows[i][4] || "").toString(),
      detailLama: "",
      detailBaru: (rows[i][4] || "").toString()
    });
  }
  return { status: "success", rows: out };
}


// ===== ANGGARAN, ANALITIK, ASET, TUTUP BUKU, PUSAT PERHATIAN =====
const KATEGORI_PENGELUARAN = ["Operasional", "Ronda", "Sosial", "Kebersihan", "Lainnya"];
const KONDISI_ASET = ["Baik", "Rusak Ringan", "Rusak Berat"];
const GANG_RANGES_BACKEND = {
  JK: [{ blok: "J", from: 1, to: 13 }, { blok: "K", from: 1, to: 8 }],
  LM: [{ blok: "L", from: 1, to: 16 }, { blok: "M", from: 1, to: 12 }],
  MN: [{ blok: "M", from: 13, to: 23 }, { blok: "N", from: 1, to: 8 }],
  NO: [{ blok: "N", from: 9, to: 15 }, { blok: "O", from: 1, to: 13 }]
};

function validPeriodeStr(v) {
  const s = (v || "").toString().trim().substring(0, 7);
  if (!/^\d{4}-(0[1-9]|1[0-2])$/.test(s)) return "";
  return s;
}
function periodeDariTanggal(v) {
  return validPeriodeStr(normalizeTanggalStr(v, null).substring(0, 7) || (v || "").toString().substring(0, 7));
}
function listPeriodeTutupRows(ss) {
  const sheet = getSheetSafe(ss, "PeriodeTutup");
  if (sheet.getLastRow() < 2) return [];
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues();
  return rows.map(function(r) {
    const status = (r[1] || "").toString().trim();
    return {
      periode: validPeriodeStr(r[0]),
      status: status,
      locked: status === "Terkunci",
      ditutupOleh: (r[2] || "").toString(),
      ditutupPada: r[3] ? normalizeTanggalStr(r[3], null) : "",
      dibukaOleh: (r[4] || "").toString(),
      dibukaPada: r[5] ? normalizeTanggalStr(r[5], null) : ""
    };
  }).filter(function(r) { return !!r.periode; })
    .sort(function(a, b) { return b.periode.localeCompare(a.periode); });
}
function periodeTerkunci(ss, periode) {
  const p = validPeriodeStr(periode);
  if (!p) return false;
  return listPeriodeTutupRows(ss).some(function(r) { return r.periode === p && r.locked; });
}
function tolakMutasiPeriodeTerkunci(ss, tanggal) {
  const periode = periodeDariTanggal(tanggal);
  if (periode && periodeTerkunci(ss, periode)) {
    return {
      status: "error",
      code: "PERIODE_TERKUNCI",
      message: "Periode " + periode + " sudah ditutup (tutup buku). Data pada periode ini tidak dapat ditambah, diubah, atau dihapus. Buka kembali periode tersebut bila memang perlu koreksi."
    };
  }
  return null;
}
function getPeriodeTutup(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  return { status: "success", rows: listPeriodeTutupRows(SpreadsheetApp.getActiveSpreadsheet()) };
}
function ubahStatusPeriode(data, tutup) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const periode = validPeriodeStr(data && data.periode);
  const confirmText = (data && data.confirmText ? data.confirmText : "").toString().trim();
  if (!periode) return { status: "error", message: "Periode tidak valid. Gunakan format YYYY-MM." };
  if (tutup && confirmText !== "TUTUP") return { status: "error", message: "Ketik TUTUP untuk menutup periode." };
  if (!tutup && confirmText !== "BUKA") return { status: "error", message: "Ketik BUKA untuk membuka kembali periode." };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheetSafe(ss, "PeriodeTutup");
    const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 6).getValues() : [];
    let rowIndex = -1;
    for (let i = 0; i < rows.length; i++) {
      if (validPeriodeStr(rows[i][0]) === periode) { rowIndex = i + 2; break; }
    }
    const now = new Date();
    if (tutup) {
      if (rowIndex > 0 && (rows[rowIndex - 2][1] || "").toString().trim() === "Terkunci") {
        return { status: "success", message: "Periode " + periode + " sudah terkunci.", alreadyLocked: true };
      }
      if (rowIndex > 0) {
        sheet.getRange(rowIndex, 1, 1, 6).setValues([[periode, "Terkunci", "Admin", now, "", ""]]);
      } else {
        sheet.appendRow([periode, "Terkunci", "Admin", now, "", ""]);
      }
      writeAuditLog(authCheck.auth, "tutup_periode", { periode: periode });
      return { status: "success", message: "Periode " + periode + " berhasil ditutup dan terkunci." };
    }
    if (rowIndex < 0 || (rows[rowIndex - 2][1] || "").toString().trim() !== "Terkunci") {
      return { status: "error", message: "Periode " + periode + " tidak dalam keadaan terkunci." };
    }
    sheet.getRange(rowIndex, 2).setValue("Terbuka");
    sheet.getRange(rowIndex, 5).setValue("Admin");
    sheet.getRange(rowIndex, 6).setValue(now);
    writeAuditLog(authCheck.auth, "buka_periode", { periode: periode });
    return { status: "success", message: "Periode " + periode + " berhasil dibuka kembali." };
  } finally {
    lock.releaseLock();
  }
}
function tutupPeriode(data) { return ubahStatusPeriode(data, true); }
function bukaPeriode(data) { return ubahStatusPeriode(data, false); }

function buildAnggaran(ss, bulan) {
  const sheet = getSheetSafe(ss, "Anggaran");
  const anggaranMap = {};
  if (sheet.getLastRow() > 1) {
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
    rows.forEach(function(r) {
      if (validPeriodeStr(r[0]) === bulan) anggaranMap[(r[1] || "").toString().trim()] = Number(r[2] || 0);
    });
  }
  const realisasiMap = {};
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const dataTrx = sheetTrx.getDataRange().getValues();
  for (let i = 1; i < dataTrx.length; i++) {
    if ((dataTrx[i][6] || "").toString().trim() !== "Pengeluaran") continue;
    if (periodeDariTanggal(dataTrx[i][4]) !== bulan) continue;
    const kategori = (dataTrx[i][2] || "Operasional").toString().trim() || "Operasional";
    realisasiMap[kategori] = (realisasiMap[kategori] || 0) + Number(dataTrx[i][5] || 0);
  }
  const kategoris = KATEGORI_PENGELUARAN.slice();
  Object.keys(realisasiMap).forEach(function(k) { if (kategoris.indexOf(k) === -1) kategoris.push(k); });
  let totalAnggaran = 0;
  let totalRealisasi = 0;
  const rows = kategoris.map(function(kategori) {
    const anggaran = Number(anggaranMap[kategori] || 0);
    const realisasi = Number(realisasiMap[kategori] || 0);
    totalAnggaran += anggaran;
    totalRealisasi += realisasi;
    return {
      kategori: kategori,
      anggaran: anggaran,
      realisasi: realisasi,
      sisa: anggaran - realisasi,
      persen: anggaran > 0 ? Math.round((realisasi / anggaran) * 1000) / 10 : (realisasi > 0 ? 100 : 0),
      over: realisasi > anggaran
    };
  });
  return { bulan: bulan, rows: rows, totalAnggaran: totalAnggaran, totalRealisasi: totalRealisasi };
}
function getAnggaran(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const bulan = validPeriodeStr(data && data.bulan) || Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM");
  const built = buildAnggaran(SpreadsheetApp.getActiveSpreadsheet(), bulan);
  return { status: "success", bulan: built.bulan, rows: built.rows, totalAnggaran: built.totalAnggaran, totalRealisasi: built.totalRealisasi };
}
function simpanAnggaran(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const bulan = validPeriodeStr(data && data.bulan);
  if (!bulan) return { status: "error", message: "Bulan anggaran tidak valid. Gunakan format YYYY-MM." };
  const items = (data && Array.isArray(data.items)) ? data.items : [];
  if (items.length === 0 || items.length > KATEGORI_PENGELUARAN.length) {
    return { status: "error", message: "Isi anggaran per kategori terlebih dahulu." };
  }
  for (let i = 0; i < items.length; i++) {
    const kategori = (items[i] && items[i].kategori ? items[i].kategori : "").toString().trim();
    const nominal = Number(items[i] && items[i].nominal);
    if (KATEGORI_PENGELUARAN.indexOf(kategori) === -1) {
      return { status: "error", message: "Kategori anggaran tidak dikenal: " + kategori };
    }
    if (!isFinite(nominal) || nominal < 0 || nominal > 1000000000 || Math.floor(nominal) !== nominal) {
      return { status: "error", message: "Nominal anggaran " + kategori + " harus bilangan bulat 0 sampai 1.000.000.000." };
    }
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheetSafe(ss, "Anggaran");
    const rows = sheet.getLastRow() > 1 ? sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues() : [];
    const now = new Date();
    items.forEach(function(item) {
      const kategori = item.kategori.toString().trim();
      const nominal = Number(item.nominal);
      let rowIndex = -1;
      for (let i = 0; i < rows.length; i++) {
        if (validPeriodeStr(rows[i][0]) === bulan && (rows[i][1] || "").toString().trim() === kategori) { rowIndex = i + 2; break; }
      }
      if (rowIndex > 0) {
        sheet.getRange(rowIndex, 1, 1, 5).setValues([[bulan, kategori, nominal, now, "Admin"]]);
        rows[rowIndex - 2] = [bulan, kategori, nominal, now, "Admin"];
      } else {
        sheet.appendRow([bulan, kategori, nominal, now, "Admin"]);
        rows.push([bulan, kategori, nominal, now, "Admin"]);
      }
    });
    writeAuditLog(authCheck.auth, "simpan_anggaran", {
      bulan: bulan,
      items: items.map(function(it) { return it.kategori + "=" + Number(it.nominal); }).join(", ")
    });
    const built = buildAnggaran(ss, bulan);
    return { status: "success", message: "Anggaran bulan " + bulan + " berhasil disimpan.", bulan: bulan, rows: built.rows, totalAnggaran: built.totalAnggaran, totalRealisasi: built.totalRealisasi };
  } finally {
    lock.releaseLock();
  }
}

function gangDariRumah(blok, noRumah) {
  const no = parseInt(noRumah, 10);
  const codes = Object.keys(GANG_RANGES_BACKEND);
  for (let i = 0; i < codes.length; i++) {
    const ranges = GANG_RANGES_BACKEND[codes[i]];
    for (let j = 0; j < ranges.length; j++) {
      if (ranges[j].blok === blok && no >= ranges[j].from && no <= ranges[j].to) return codes[i];
    }
  }
  return "";
}
function buildAnalitik(ss, settings, role) {
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const houseConfig = settings.houseConfig || DEFAULT_HOUSE_CONFIG;
  const houseMeta = settings.houseMeta || {};
  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();
  const tagihanSummary = computeTagihanSummary(dataTrx, dataLunas, houseConfig, houseMeta);
  const now = new Date();
  const todayStr = Utilities.formatDate(now, "GMT+7", "yyyy-MM-dd");
  const bulanIni = todayStr.substring(0, 7);
  const tanggalHariIni = parseInt(todayStr.substring(8, 10), 10) || 1;
  const hariDalamBulan = new Date(parseInt(bulanIni.substring(0, 4), 10), parseInt(bulanIni.substring(5, 7), 10), 0).getDate();
  const sisaHari = Math.max(0, hariDalamBulan - tanggalHariIni);

  const lunasSet = tagihanSummary.lunasSet || {};
  const latestByDayHouse = {};
  const pelunasanByHouse = {};
  let saldo = 0;
  let pemasukanBulanIni = 0;
  for (let i = 1; i < dataTrx.length; i++) {
    const row = dataTrx[i];
    const tipe = (row[6] || "Harian").toString().trim();
    const jenisIuran = (row[9] || "Jimpitan").toString().trim();
    const nominal = Number(row[5] || 0);
    const tgl = normalizeTanggalStr(row[4], row[0]).substring(0, 10);
    if (tipe === "Pengeluaran") {
      saldo -= nominal;
      continue;
    }
    saldo += nominal;
    if (tgl.substring(0, 7) === bulanIni) pemasukanBulanIni += nominal;
    if (jenisIuran !== "Jimpitan") continue;
    const blok = (row[2] || "").toString().trim().toUpperCase();
    const noRumah = normalizeNoRumah(row[3], blok, houseConfig);
    if (!blok || !noRumah) continue;
    if (tipe === "Harian" && tgl.length >= 10) {
      latestByDayHouse[tgl + "_" + blok + "_" + noRumah] = {
        tanggal: tgl, bulan: tgl.substring(0, 7), blok: blok, noRumah: noRumah,
        status: (row[7] || (nominal > 0 ? "Bayar" : "Kosong")).toString().trim()
      };
    } else if (tipe === "Pelunasan") {
      const hKey = blok + "_" + noRumah;
      pelunasanByHouse[hKey] = (pelunasanByHouse[hKey] || 0) + nominal;
    }
  }

  // Umur tunggakan: tanggal Kosong per rumah, pelunasan dianggap melunasi
  // tunggakan tertua dulu (FIFO), sisa tertua menentukan bucket umur.
  const kosongDatesByHouse = {};
  const kepatuhanBlokMap = {};
  const kepatuhanGangMap = {};
  Object.keys(GANG_RANGES_BACKEND).forEach(function(g) { kepatuhanGangMap[g] = { gang: g, bayar: 0, kosong: 0 }; });
  Object.keys(latestByDayHouse).forEach(function(key) {
    const e = latestByDayHouse[key];
    if (isHouseKosongPermanen(e.blok, e.noRumah, houseConfig)) return;
    if (e.bulan === bulanIni) {
      if (!kepatuhanBlokMap[e.blok]) kepatuhanBlokMap[e.blok] = { blok: e.blok, bayar: 0, kosong: 0 };
      const gang = gangDariRumah(e.blok, e.noRumah);
      if (e.status === "Bayar") {
        kepatuhanBlokMap[e.blok].bayar++;
        if (gang) kepatuhanGangMap[gang].bayar++;
      } else if (e.status === "Kosong") {
        kepatuhanBlokMap[e.blok].kosong++;
        if (gang) kepatuhanGangMap[gang].kosong++;
      }
    }
    if (e.status !== "Kosong") return;
    if (lunasSet[e.bulan + "_" + e.blok + "_" + e.noRumah]) return;
    const hKey = e.blok + "_" + e.noRumah;
    if (!kosongDatesByHouse[hKey]) kosongDatesByHouse[hKey] = { blok: e.blok, noRumah: e.noRumah, dates: [] };
    kosongDatesByHouse[hKey].dates.push(e.tanggal);
  });

  const bucketDefs = [
    { label: "0-7 hari", min: 0, max: 7 },
    { label: "8-30 hari", min: 8, max: 30 },
    { label: "31-90 hari", min: 31, max: 90 },
    { label: ">90 hari", min: 91, max: Infinity }
  ];
  const umurBucket = bucketDefs.map(function(b) { return { label: b.label, jumlahRumah: 0, nominal: 0 }; });
  const rumahSeringKosong = [];
  const todayMs = new Date(todayStr + "T00:00:00Z").getTime();
  Object.keys(kosongDatesByHouse).forEach(function(hKey) {
    const item = kosongDatesByHouse[hKey];
    const dates = item.dates.slice().sort();
    const paidCount = Math.floor((pelunasanByHouse[hKey] || 0) / 500);
    const sisaDates = dates.slice(Math.min(paidCount, dates.length));
    if (sisaDates.length === 0) return;
    const nominalSisa = Math.max(0, dates.length * 500 - (pelunasanByHouse[hKey] || 0));
    const umurHari = Math.max(0, Math.floor((todayMs - new Date(sisaDates[0] + "T00:00:00Z").getTime()) / 86400000));
    for (let i = 0; i < bucketDefs.length; i++) {
      if (umurHari >= bucketDefs[i].min && umurHari <= bucketDefs[i].max) {
        umurBucket[i].jumlahRumah++;
        umurBucket[i].nominal += nominalSisa;
        break;
      }
    }
    const meta = houseMeta[hKey] || {};
    rumahSeringKosong.push({
      blok: item.blok,
      noRumah: item.noRumah,
      label: item.blok + item.noRumah,
      nama: meta.nama || "",
      kosongCount: sisaDates.length,
      nominal: nominalSisa,
      terakhirKosong: sisaDates[sisaDates.length - 1],
      umurHari: umurHari
    });
  });
  rumahSeringKosong.sort(function(a, b) {
    if (b.kosongCount !== a.kosongCount) return b.kosongCount - a.kosongCount;
    return b.nominal - a.nominal;
  });

  function withPersen(list) {
    return list.map(function(r) {
      const total = r.bayar + r.kosong;
      r.persen = total > 0 ? Math.round((r.bayar / total) * 1000) / 10 : null;
      return r;
    });
  }
  const adaData = pemasukanBulanIni > 0;
  const rataHarian = adaData ? Math.round(pemasukanBulanIni / tanggalHariIni) : 0;
  return {
    bulan: bulanIni,
    umurBucket: umurBucket,
    rumahSeringKosong: role === "admin" ? rumahSeringKosong.slice(0, 20) : [],
    kepatuhanBlok: withPersen(Object.keys(kepatuhanBlokMap).sort().map(function(k) { return kepatuhanBlokMap[k]; })),
    kepatuhanGang: withPersen(Object.keys(GANG_RANGES_BACKEND).map(function(g) { return kepatuhanGangMap[g]; })),
    prediksi: {
      saldo: saldo,
      rataHarian: rataHarian,
      sisaHari: sisaHari,
      prediksiAkhirBulan: adaData ? saldo + rataHarian * sisaHari : saldo,
      metode: "Rata-rata pemasukan harian bulan berjalan (total pemasukan bulan ini dibagi tanggal hari ini) dikali sisa hari, ditambah saldo saat ini.",
      adaData: adaData
    },
    totalPiutang: tagihanSummary.totalPiutang
  };
}
function getAnalitik(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  const built = buildAnalitik(ss, settings, authCheck.auth.role);
  built.status = "success";
  return built;
}

function listAsetRows(ss) {
  const sheetAset = getSheetSafe(ss, "Aset");
  const sheetPinjam = getSheetSafe(ss, "PeminjamanAset");
  const pinjaman = [];
  const dipinjamByAset = {};
  if (sheetPinjam.getLastRow() > 1) {
    const rows = sheetPinjam.getRange(2, 1, sheetPinjam.getLastRow() - 1, 11).getValues();
    for (let i = rows.length - 1; i >= 0; i--) {
      const status = (rows[i][9] || "Dipinjam").toString().trim() || "Dipinjam";
      const asetId = (rows[i][2] || "").toString();
      const jumlah = Number(rows[i][5] || 0);
      if (status === "Dipinjam") dipinjamByAset[asetId] = (dipinjamByAset[asetId] || 0) + jumlah;
      pinjaman.push({
        rowIndex: i + 2,
        id: (rows[i][0] || "").toString(),
        asetId: asetId,
        namaAset: (rows[i][3] || "").toString(),
        peminjam: (rows[i][4] || "").toString(),
        jumlah: jumlah,
        tanggalPinjam: normalizeTanggalStr(rows[i][6], rows[i][1]).substring(0, 10),
        tanggalKembaliRencana: normalizeTanggalStr(rows[i][7], null).substring(0, 10),
        tanggalKembali: rows[i][8] ? normalizeTanggalStr(rows[i][8], null).substring(0, 10) : "",
        status: status,
        catatan: (rows[i][10] || "").toString()
      });
    }
  }
  const aset = [];
  if (sheetAset.getLastRow() > 1) {
    const rows = sheetAset.getRange(2, 1, sheetAset.getLastRow() - 1, 9).getValues();
    for (let i = 0; i < rows.length; i++) {
      const id = (rows[i][0] || "").toString();
      const jumlah = Number(rows[i][4] || 0);
      const dipinjam = Number(dipinjamByAset[id] || 0);
      aset.push({
        rowIndex: i + 2,
        id: id,
        nama: (rows[i][2] || "").toString(),
        kategori: (rows[i][3] || "").toString(),
        jumlah: jumlah,
        kondisi: (rows[i][5] || "Baik").toString(),
        lokasi: (rows[i][6] || "").toString(),
        catatan: (rows[i][7] || "").toString(),
        status: (rows[i][8] || "Aktif").toString().trim() || "Aktif",
        dipinjam: dipinjam,
        tersedia: Math.max(0, jumlah - dipinjam)
      });
    }
  }
  return { rows: aset, pinjaman: pinjaman };
}
function getAsetList(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const built = listAsetRows(SpreadsheetApp.getActiveSpreadsheet());
  return { status: "success", rows: built.rows, pinjaman: built.pinjaman };
}
function simpanAset(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const nama = (data && data.nama ? data.nama : "").toString().trim();
  const kategori = (data && data.kategori ? data.kategori : "").toString().trim().substring(0, 60);
  const jumlah = Number(data && data.jumlah);
  const kondisi = (data && data.kondisi ? data.kondisi : "Baik").toString().trim();
  const lokasi = (data && data.lokasi ? data.lokasi : "").toString().trim().substring(0, 100);
  const catatan = (data && data.catatan ? data.catatan : "").toString().trim().substring(0, 300);
  if (!nama || nama.length > 100) return { status: "error", message: "Nama aset wajib diisi, maksimal 100 karakter." };
  if (!isFinite(jumlah) || Math.floor(jumlah) !== jumlah || jumlah < 1 || jumlah > 10000) {
    return { status: "error", message: "Jumlah aset harus bilangan bulat 1 sampai 10.000." };
  }
  if (KONDISI_ASET.indexOf(kondisi) === -1) return { status: "error", message: "Kondisi aset tidak valid." };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheetSafe(ss, "Aset");
    const rowIndex = Number(data && data.rowIndex);
    if (rowIndex) {
      if (rowIndex < 2 || rowIndex > sheet.getLastRow()) return { status: "error", message: "Aset tidak ditemukan." };
      const existing = sheet.getRange(rowIndex, 1, 1, 9).getValues()[0];
      if ((existing[8] || "Aktif").toString().trim() !== "Aktif") {
        return { status: "error", message: "Aset nonaktif tidak dapat diubah." };
      }
      const built = listAsetRows(ss);
      const current = built.rows.filter(function(r) { return r.rowIndex === rowIndex; })[0];
      if (current && jumlah < current.dipinjam) {
        return { status: "error", message: "Jumlah aset tidak boleh kurang dari yang sedang dipinjam (" + current.dipinjam + ")." };
      }
      sheet.getRange(rowIndex, 1, 1, 9).setValues([[existing[0], existing[1], nama, kategori, jumlah, kondisi, lokasi, catatan, "Aktif"]]);
      writeAuditLog(authCheck.auth, "ubah_aset", { rowIndex: rowIndex, nama: nama, jumlah: jumlah, kondisi: kondisi });
      return { status: "success", message: "Aset berhasil diperbarui." };
    }
    const id = "AST-" + Utilities.getUuid().substring(0, 8);
    sheet.appendRow([id, new Date(), nama, kategori, jumlah, kondisi, lokasi, catatan, "Aktif"]);
    writeAuditLog(authCheck.auth, "tambah_aset", { id: id, nama: nama, jumlah: jumlah, kondisi: kondisi });
    return { status: "success", message: "Aset berhasil ditambahkan.", id: id };
  } finally {
    lock.releaseLock();
  }
}
function nonaktifkanAset(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheetSafe(ss, "Aset");
    const rowIndex = Number(data && data.rowIndex);
    if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) return { status: "error", message: "Aset tidak ditemukan." };
    const built = listAsetRows(ss);
    const current = built.rows.filter(function(r) { return r.rowIndex === rowIndex; })[0];
    if (!current) return { status: "error", message: "Aset tidak ditemukan." };
    if (current.status !== "Aktif") return { status: "success", message: "Aset sudah nonaktif.", alreadyInactive: true };
    if (current.dipinjam > 0) {
      return { status: "error", message: "Aset masih dipinjam (" + current.dipinjam + " unit). Kembalikan dulu sebelum dinonaktifkan." };
    }
    sheet.getRange(rowIndex, 9).setValue("Nonaktif");
    writeAuditLog(authCheck.auth, "nonaktifkan_aset", { rowIndex: rowIndex, nama: current.nama });
    return { status: "success", message: "Aset dinonaktifkan. Riwayat peminjaman tetap tersimpan." };
  } finally {
    lock.releaseLock();
  }
}
function simpanPeminjaman(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const asetId = (data && data.asetId ? data.asetId : "").toString().trim();
  const peminjam = (data && data.peminjam ? data.peminjam : "").toString().trim();
  const jumlah = Number(data && data.jumlah);
  const tanggalPinjam = (data && data.tanggalPinjam ? data.tanggalPinjam : "").toString().trim().substring(0, 10);
  const tanggalKembaliRencana = (data && data.tanggalKembaliRencana ? data.tanggalKembaliRencana : "").toString().trim().substring(0, 10);
  const catatan = (data && data.catatan ? data.catatan : "").toString().trim().substring(0, 300);
  if (!asetId) return { status: "error", message: "Pilih aset yang dipinjam." };
  if (!peminjam || peminjam.length > 100) return { status: "error", message: "Nama peminjam wajib diisi, maksimal 100 karakter." };
  if (!isFinite(jumlah) || Math.floor(jumlah) !== jumlah || jumlah < 1) {
    return { status: "error", message: "Jumlah pinjam harus bilangan bulat minimal 1." };
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggalPinjam)) return { status: "error", message: "Tanggal pinjam tidak valid." };
  if (tanggalKembaliRencana && !/^\d{4}-\d{2}-\d{2}$/.test(tanggalKembaliRencana)) {
    return { status: "error", message: "Tanggal rencana kembali tidak valid." };
  }
  if (tanggalKembaliRencana && tanggalKembaliRencana < tanggalPinjam) {
    return { status: "error", message: "Tanggal rencana kembali tidak boleh sebelum tanggal pinjam." };
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const built = listAsetRows(ss);
    const aset = built.rows.filter(function(r) { return r.id === asetId; })[0];
    if (!aset) return { status: "error", message: "Aset tidak ditemukan." };
    if (aset.status !== "Aktif") return { status: "error", message: "Aset nonaktif tidak dapat dipinjam." };
    if (jumlah > aset.tersedia) {
      return { status: "error", message: "Stok tersedia hanya " + aset.tersedia + " unit." };
    }
    const id = "PNJ-" + Utilities.getUuid().substring(0, 8);
    getSheetSafe(ss, "PeminjamanAset").appendRow([
      id, new Date(), asetId, aset.nama, peminjam, jumlah,
      tanggalPinjam, tanggalKembaliRencana, "", "Dipinjam", catatan
    ]);
    writeAuditLog(authCheck.auth, "pinjam_aset", { id: id, aset: aset.nama, peminjam: peminjam, jumlah: jumlah, tanggalPinjam: tanggalPinjam });
    return { status: "success", message: "Peminjaman aset berhasil dicatat.", id: id };
  } finally {
    lock.releaseLock();
  }
}
function kembalikanPeminjaman(data) {
  const authCheck = requireAuth(data, ["admin"]);
  if (authCheck.error) return authCheck.error;
  const tanggalKembali = (data && data.tanggalKembali ? data.tanggalKembali : Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd")).toString().trim().substring(0, 10);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(tanggalKembali)) return { status: "error", message: "Tanggal kembali tidak valid." };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sheet = getSheetSafe(ss, "PeminjamanAset");
    const rowIndex = Number(data && data.rowIndex);
    if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) return { status: "error", message: "Data peminjaman tidak ditemukan." };
    const row = sheet.getRange(rowIndex, 1, 1, 11).getValues()[0];
    if ((row[9] || "").toString().trim() === "Kembali") {
      return { status: "success", message: "Peminjaman ini sudah dikembalikan sebelumnya.", alreadyReturned: true };
    }
    sheet.getRange(rowIndex, 9).setValue(tanggalKembali);
    sheet.getRange(rowIndex, 10).setValue("Kembali");
    writeAuditLog(authCheck.auth, "kembalikan_aset", {
      rowIndex: rowIndex, aset: (row[3] || "").toString(),
      peminjam: (row[4] || "").toString(), tanggalKembali: tanggalKembali
    });
    return { status: "success", message: "Aset berhasil dicatat kembali." };
  } finally {
    lock.releaseLock();
  }
}

function buildPusatPerhatian(ss, settings, auth) {
  const items = [];
  const now = new Date();
  const todayStr = Utilities.formatDate(now, "GMT+7", "yyyy-MM-dd");
  const jamSekarang = Utilities.formatDate(now, "GMT+7", "HH:mm");
  const hariNames = ["Minggu", "Senin", "Selasa", "Rabu", "Kamis", "Jumat", "Sabtu"];
  const hariIni = hariNames[now.getDay()];
  const petugasHariIni = (settings.petugasList || []).filter(function(p) {
    return (p.jadwalHari || "").toLowerCase().indexOf(hariIni.toLowerCase()) !== -1;
  });
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const dataTrx = sheetTrx.getDataRange().getValues();
  const inputToday = {};
  for (let i = 1; i < dataTrx.length; i++) {
    if ((dataTrx[i][6] || "").toString().trim() !== "Harian") continue;
    if (normalizeTanggalStr(dataTrx[i][4], dataTrx[i][0]).substring(0, 10) === todayStr) {
      inputToday[(dataTrx[i][1] || "").toString().trim()] = true;
    }
  }
  const setoranPending = listSetoranRows(ss, "", "Menunggu");
  if (auth.role === "admin") {
    if (jamSekarang >= normalizeJamBatas(settings.jamBatasInput)) {
      petugasHariIni.forEach(function(p) {
        if (!inputToday[p.nama]) {
          items.push({
            level: "danger",
            judul: p.nama + " belum input hari ini",
            detail: "Jadwal " + hariIni + " (" + (p.blokTugas || "-") + ") sudah melewati jam batas " + normalizeJamBatas(settings.jamBatasInput) + " WIB.",
            aksi: "input"
          });
        }
      });
    }
    const setoranLama = setoranPending.filter(function(s) {
      const ts = s.tanggal ? new Date(s.tanggal + "T00:00:00Z").getTime() : 0;
      return ts && (Date.now() - ts) > 24 * 60 * 60 * 1000;
    });
    if (setoranLama.length > 0) {
      items.push({
        level: "warn",
        judul: setoranLama.length + " setoran belum dikonfirmasi lebih dari 1 hari",
        detail: "Total Rp " + setoranLama.reduce(function(a, s) { return a + s.nominal; }, 0).toLocaleString("id-ID") + " menunggu konfirmasi Admin.",
        aksi: "setoran"
      });
    }
    const analitik = buildAnalitik(ss, settings, "admin");
    const tunggakanBesar = analitik.rumahSeringKosong.filter(function(r) { return r.nominal >= 10000; });
    if (tunggakanBesar.length > 0) {
      items.push({
        level: "warn",
        judul: tunggakanBesar.length + " rumah tunggakan di atas Rp 10.000",
        detail: "Total tunggakan rumah tersebut Rp " + tunggakanBesar.reduce(function(a, r) { return a + r.nominal; }, 0).toLocaleString("id-ID") + ".",
        aksi: "laporan"
      });
    }
    const anggaran = buildAnggaran(ss, todayStr.substring(0, 7));
    anggaran.rows.forEach(function(r) {
      if (r.over) {
        items.push({
          level: "danger",
          judul: "Anggaran " + r.kategori + " over-budget",
          detail: "Realisasi Rp " + r.realisasi.toLocaleString("id-ID") + " dari anggaran Rp " + r.anggaran.toLocaleString("id-ID") + " bulan ini.",
          aksi: "anggaran"
        });
      }
    });
  } else {
    const saya = petugasHariIni.filter(function(p) { return p.nama === auth.petugas; })[0];
    if (saya) {
      items.push({
        level: inputToday[auth.petugas] ? "info" : "warn",
        judul: inputToday[auth.petugas] ? "Input hari ini sudah tercatat" : "Hari ini jadwal keliling Anda",
        detail: "Gang/blok tugas: " + (saya.blokTugas || "-") + ". Jam batas input " + normalizeJamBatas(settings.jamBatasInput) + " WIB.",
        aksi: "input"
      });
    }
    const pendingSaya = setoranPending.filter(function(s) { return s.petugas === auth.petugas; });
    if (pendingSaya.length > 0) {
      items.push({
        level: "info",
        judul: pendingSaya.length + " setoran Anda menunggu konfirmasi",
        detail: "Total Rp " + pendingSaya.reduce(function(a, s) { return a + s.nominal; }, 0).toLocaleString("id-ID") + " belum dikonfirmasi Admin.",
        aksi: "setoran"
      });
    }
  }
  return items;
}
function getPusatPerhatian(data) {
  const authCheck = requireAuth(data, ["admin", "petugas"]);
  if (authCheck.error) return authCheck.error;
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  return { status: "success", items: buildPusatPerhatian(ss, settings, authCheck.auth) };
}

/**
 * Trigger pengingat harian OPSIONAL, default TIDAK aktif.
 * Cara mengaktifkan (Admin, manual, sekali saja dari editor Apps Script):
 *   1. Buka editor Apps Script proyek ini, pilih fungsi
 *      setupTriggerPengingatHarian, lalu klik Run dan setujui izin.
 *   2. Fungsi itu membuat trigger harian sekitar pukul 21.00 yang hanya
 *      mencatat ringkasan pusat perhatian ke AuditLog dan Logger.
 *      TIDAK mengirim WhatsApp/email otomatis.
 * Cara menonaktifkan: menu Triggers (ikon jam) di editor Apps Script,
 * hapus trigger pengingatHarianOtomatis.
 */
function setupTriggerPengingatHarian() {
  if (typeof ScriptApp === "undefined") throw new Error("ScriptApp tidak tersedia di lingkungan ini.");
  const existing = ScriptApp.getProjectTriggers().filter(function(t) {
    return t.getHandlerFunction() === "pengingatHarianOtomatis";
  });
  if (existing.length > 0) return "Trigger pengingat harian sudah aktif.";
  ScriptApp.newTrigger("pengingatHarianOtomatis").timeBased().everyDays(1).atHour(21).create();
  return "Trigger pengingat harian dibuat (sekitar pukul 21.00).";
}
function pengingatHarianOtomatis() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  const items = buildPusatPerhatian(ss, settings, { role: "admin", petugas: "" });
  const ringkasan = items.map(function(it) { return it.judul; }).join("; ") || "Tidak ada perhatian khusus.";
  if (typeof Logger !== "undefined") Logger.log("Pengingat harian Jimpitan RT 24: " + ringkasan);
  writeAuditLog({ role: "admin", petugas: "" }, "pengingat_harian_otomatis", { jumlah: items.length, ringkasan: ringkasan.substring(0, 500) });
  return ringkasan;
}

function buildRekapPetugas(ss, settings) {
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const dataTrx = sheetTrx.getDataRange().getValues();
  const bulanIni = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM");
  const map = {};
  (settings.petugasList || []).forEach(function(p) {
    map[p.nama] = {
      nama: p.nama, blokTugas: p.blokTugas || "-",
      hariAktifBulanIni: 0, totalRumahBulanIni: 0, totalSetoranBulanIni: 0,
      kelilingTerakhir: "-", _hari: {}
    };
  });
  for (let i = 1; i < dataTrx.length; i++) {
    const petugas = (dataTrx[i][1] || "").toString().trim();
    if (!map[petugas]) continue;
    if ((dataTrx[i][6] || "").toString().trim() !== "Harian") continue;
    const tgl = normalizeTanggalStr(dataTrx[i][4], dataTrx[i][0]).substring(0, 10);
    if (!tgl) continue;
    if (map[petugas].kelilingTerakhir === "-" || tgl > map[petugas].kelilingTerakhir) {
      map[petugas].kelilingTerakhir = tgl;
    }
    if (tgl.substring(0, 7) === bulanIni) {
      map[petugas]._hari[tgl] = true;
      map[petugas].totalRumahBulanIni++;
      if ((dataTrx[i][7] || "").toString().trim() === "Bayar") {
        map[petugas].totalSetoranBulanIni += Number(dataTrx[i][5] || 0);
      }
    }
  }
  return {
    bulan: bulanIni,
    rows: Object.keys(map).map(function(k) {
      const r = map[k];
      r.hariAktifBulanIni = Object.keys(r._hari).length;
      delete r._hari;
      return r;
    })
  };
}
