function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    const action = e.parameter.action;
    let result = { status: "error", message: "Action tidak dikenal" };
    if (action === "getDashboardData") {
      result = getDashboardData(e.parameter.petugas || "");
    } else if (action === "getLaporanData") {
      result = getLaporanData();
    } else if (action === "getRiwayatPetugas") {
      result = getRiwayatPetugas(e.parameter.petugas || "");
    } else if (action === "getCekWargaData") {
      result = getCekWargaData(e.parameter.blok || "", e.parameter.noRumah || "");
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
    if (body.action === "verifyLogin") {
      result = verifyLogin(body.data);
    } else if (body.action === "simpanJimpitan") {
      result = simpanJimpitan(body.data);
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
      result = resetSemuaData();
    } else if (body.action === "updateTransaksi") {
      result = updateTransaksi(body.data);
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
      sheet.appendRow(["Timestamp", "Petugas", "Blok", "NoRumah", "Tanggal", "Nominal", "Tipe", "Status"]);
    } else if (sheetName === "Tagihan") {
      sheet.appendRow(["Blok", "NoRumah", "Bulan", "Nominal", "Status"]);
    } else if (sheetName === "BulananLunas") {
      sheet.appendRow(["Bulan", "Blok", "NoRumah"]);
    } else if (sheetName === "Pengaturan") {
      sheet.appendRow(["Key", "Value"]);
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

function getPengaturanData(ss) {
  const sheet = getSheetSafe(ss, "Pengaturan");
  const rows = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < rows.length; i++) {
    const k = (rows[i][0] || "").toString().trim();
    if (k) map[k] = rows[i][1];
  }

  let dirty = false;
  if (!map.PIN_ADMIN) {
    map.PIN_ADMIN = DEFAULT_ADMIN_PIN;
    sheet.appendRow(["PIN_ADMIN", DEFAULT_ADMIN_PIN]);
    dirty = true;
  }
  if (!map.PETUGAS_LIST) {
    map.PETUGAS_LIST = JSON.stringify(DEFAULT_PETUGAS_LIST);
    sheet.appendRow(["PETUGAS_LIST", map.PETUGAS_LIST]);
    dirty = true;
  }
  if (!map.HOUSE_CONFIG) {
    map.HOUSE_CONFIG = JSON.stringify(DEFAULT_HOUSE_CONFIG);
    sheet.appendRow(["HOUSE_CONFIG", map.HOUSE_CONFIG]);
    dirty = true;
  }

  let petugasList = DEFAULT_PETUGAS_LIST;
  try {
    const parsed = JSON.parse(map.PETUGAS_LIST);
    if (Array.isArray(parsed) && parsed.length > 0) petugasList = parsed;
  } catch (e) {}

  let houseConfig = DEFAULT_HOUSE_CONFIG;
  try {
    const parsedCfg = JSON.parse(map.HOUSE_CONFIG);
    if (parsedCfg && typeof parsedCfg === "object" && Object.keys(parsedCfg).length > 0) {
      houseConfig = parsedCfg;
    }
  } catch (e) {}

  return {
    adminPin: (map.PIN_ADMIN || DEFAULT_ADMIN_PIN).toString().trim(),
    petugasList: petugasList,
    houseConfig: houseConfig
  };
}

function getPublicConfig(settings) {
  return {
    houseConfig: settings.houseConfig,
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

  if (role === "admin") {
    if (pin !== settings.adminPin.toLowerCase()) {
      return { status: "error", message: "PIN salah untuk Admin!" };
    }
    return {
      status: "success",
      role: "admin",
      petugasName: "",
      appConfig: getPublicConfig(settings)
    };
  }

  const matched = (settings.petugasList || []).find(function(p) {
    return (p.pin || "").toString().trim().toLowerCase() === pin;
  });
  if (!matched) {
    return { status: "error", message: "PIN Petugas tidak valid!" };
  }
  return {
    status: "success",
    role: "petugas",
    petugasName: matched.nama,
    appConfig: getPublicConfig(settings)
  };
}

function syncTagihanForHarianChange(sheetTagihan, blok, noRumah, tglStr, oldStatus, newStatus) {
  const cleanBlok = (blok || "").toString().trim().toUpperCase();
  const cleanNo = (noRumah || "").toString().trim();
  const targetBulan = (tglStr || "").toString().substring(0, 7);
  if (!cleanBlok || !cleanNo || !targetBulan || oldStatus === newStatus) return;

  if (oldStatus === "Kosong" && newStatus === "Bayar") {
    const dataTagihan = sheetTagihan.getDataRange().getValues();
    for (let i = dataTagihan.length - 1; i >= 1; i--) {
      const tBlok = (dataTagihan[i][0] || "").toString().trim().toUpperCase();
      const tNoMentah = dataTagihan[i][1];
      const tNo = (typeof tNoMentah === "number") ? Math.round(tNoMentah).toString() : (tNoMentah || "").toString().trim();
      const tStatus = (dataTagihan[i][4] || "").toString().trim();
      const tBulan = normalizeTanggalStr(dataTagihan[i][2], null).substring(0, 7);
      if (tBlok === cleanBlok && tNo === cleanNo && tBulan === targetBulan && tStatus === "Unpaid") {
        sheetTagihan.getRange(i + 1, 5).setValue("Paid");
        break;
      }
    }
  } else if (oldStatus === "Bayar" && newStatus === "Kosong") {
    sheetTagihan.appendRow([cleanBlok, cleanNo, "'" + targetBulan, 500, "Unpaid"]);
  }
}

function simpanJimpitan(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const timestamp = new Date();

  try {
    if (Array.isArray(data)) {
      const existingData = sheetTrx.getDataRange().getValues();
      const existingHarianMap = {};
      for (let i = 1; i < existingData.length; i++) {
        const tipeRow = (existingData[i][6] || "").toString().trim();
        if (tipeRow !== "Harian") continue;
        const rTgl = normalizeTanggalStr(existingData[i][4], existingData[i][0]).substring(0, 10);
        const rBlok = (existingData[i][2] || "").toString().trim().toUpperCase();
        const rNoMentah = existingData[i][3];
        const rNo = (typeof rNoMentah === "number") ? Math.round(rNoMentah).toString() : (rNoMentah || "").toString().trim();
        existingHarianMap[rTgl + "_" + rBlok + "_" + rNo] = {
          rowIndex: i + 1,
          status: (existingData[i][7] || "").toString().trim()
        };
      }

      let insertedCount = 0;
      let updatedCount = 0;

      data.forEach(function(item) {
        const cleanBlok = (item.blok || "").toString().trim().toUpperCase();
        const cleanNo = (item.noRumah || "").toString().trim();
        const cleanTgl = (item.tanggal || "").toString().substring(0, 10);
        const key = cleanTgl + "_" + cleanBlok + "_" + cleanNo;
        const existing = existingHarianMap[key];

        if (existing) {
          sheetTrx.getRange(existing.rowIndex, 1, 1, 8).setValues([[
            timestamp,
            item.petugas,
            cleanBlok,
            cleanNo,
            cleanTgl,
            parseInt(item.nominal, 10) || 0,
            item.tipe,
            item.status
          ]]);
          syncTagihanForHarianChange(sheetTagihan, cleanBlok, cleanNo, cleanTgl, existing.status, item.status);
          existing.status = item.status;
          updatedCount++;
        } else {
          sheetTrx.appendRow([timestamp, item.petugas, cleanBlok, cleanNo, cleanTgl, parseInt(item.nominal, 10) || 0, item.tipe, item.status]);
          if (item.status === "Kosong") {
            const bulanTagihan = "'" + cleanTgl.substring(0, 7);
            sheetTagihan.appendRow([cleanBlok, cleanNo, bulanTagihan, 500, "Unpaid"]);
          }
          insertedCount++;
        }
      });

      return {
        status: "success",
        message: updatedCount > 0
          ? ("Data tersimpan (" + insertedCount + " baru, " + updatedCount + " diperbarui)!")
          : "Data berhasil disimpan!",
        insertedCount: insertedCount,
        updatedCount: updatedCount
      };
    } else {
      sheetTrx.appendRow([timestamp, data.petugas, data.blok, data.noRumah, data.tanggal, parseInt(data.nominal, 10), data.tipe, data.status]);
      sheetLunas.appendRow(["'" + data.tanggal, data.blok, data.noRumah]);

      const dataTagihan = sheetTagihan.getDataRange().getValues();
      for (let i = dataTagihan.length - 1; i >= 1; i--) {
        let tBlok = dataTagihan[i][0].toString().trim().toUpperCase();
        let tNoMentah = dataTagihan[i][1];
        let tNo = (typeof tNoMentah === "number") ? Math.round(tNoMentah).toString() : tNoMentah.toString().trim();
        let tStatus = dataTagihan[i][4].toString().trim();

        let tBulanMentah = dataTagihan[i][2];
        let tBulan = "";
        if (tBulanMentah instanceof Date) {
          let yy = tBulanMentah.getFullYear();
          let mm = ("0" + (tBulanMentah.getMonth() + 1)).slice(-2);
          tBulan = yy + "-" + mm;
        } else {
          tBulan = tBulanMentah.toString().replace(/'/g, "").trim().substring(0, 7);
        }

        if (tBlok === data.blok.toString().toUpperCase() && tNo === data.noRumah.toString().trim() && tBulan === data.tanggal && tStatus === "Unpaid") {
          sheetTagihan.getRange(i + 1, 5).setValue("Paid");
        }
      }
      return { status: "success", message: "Data berhasil disimpan!" };
    }
  } catch (error) {
    return { status: "error", message: error.toString() };
  }
}

function lunasiTagihan(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetTrx = getSheetSafe(ss, "Transaksi");

  const blok = (data && data.blok ? data.blok : "").toString().trim().toUpperCase();
  const noRumah = (data && data.noRumah !== undefined ? data.noRumah : "").toString().trim();
  const jumlahBayar = parseInt(data && data.jumlahBayar, 10) || 0;
  const petugas = (data && data.petugas ? data.petugas : "Admin").toString().trim();

  if (!blok || !noRumah || jumlahBayar < 500) {
    return { status: "error", message: "Nominal pelunasan minimal Rp 500." };
  }

  const rows = sheetTagihan.getDataRange().getValues();
  let remainingToPay = jumlahBayar;
  let paidNominal = 0;
  let remainingUnpaid = 0;

  for (let i = 1; i < rows.length; i++) {
    const rBlok = (rows[i][0] || "").toString().trim().toUpperCase();
    const rNoMentah = rows[i][1];
    const rNo = (typeof rNoMentah === "number") ? Math.round(rNoMentah).toString() : (rNoMentah || "").toString().trim();
    const rNom = Number(rows[i][3] || 500);
    const rStatus = (rows[i][4] || "").toString().trim();

    if (rBlok === blok && rNo === noRumah && rStatus === "Unpaid") {
      if (remainingToPay >= rNom) {
        sheetTagihan.getRange(i + 1, 5).setValue("Paid");
        remainingToPay -= rNom;
        paidNominal += rNom;
      } else {
        remainingUnpaid += rNom;
      }
    }
  }

  if (paidNominal === 0) {
    return { status: "error", message: "Tidak ada tagihan tertunggak yang cocok untuk dilunasi." };
  }

  const now = new Date();
  const todayStr = Utilities.formatDate(now, "GMT+7", "yyyy-MM-dd");
  sheetTrx.appendRow([now, petugas, blok, noRumah, todayStr, paidNominal, "Pelunasan", "Lunas"]);

  return {
    status: "success",
    message: "Pelunasan Blok " + blok + " No. " + noRumah + " sebesar Rp " + paidNominal.toLocaleString("id-ID") + " berhasil dicatat.",
    paidNominal: paidNominal,
    remainingUnpaid: remainingUnpaid
  };
}

function simpanPengeluaran(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const tanggal = (data && data.tanggal ? data.tanggal : "").toString().trim();
  const kategori = (data && data.kategori ? data.kategori : "Operasional").toString().trim();
  const keterangan = (data && data.keterangan ? data.keterangan : "-").toString().trim();
  const nominal = parseInt(data && data.nominal, 10) || 0;
  const petugas = (data && data.petugas ? data.petugas : "Admin").toString().trim();

  if (!tanggal || nominal <= 0 || !keterangan) {
    return { status: "error", message: "Lengkapi tanggal, keterangan, dan nominal pengeluaran." };
  }

  sheetTrx.appendRow([new Date(), petugas, kategori, keterangan, tanggal, nominal, "Pengeluaran", "Keluar"]);
  return { status: "success", message: "Pengeluaran kas berhasil dicatat." };
}

function hapusPengeluaran(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const rowIndex = Number(data && data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheetTrx.getLastRow()) {
    return { status: "error", message: "Baris pengeluaran tidak ditemukan." };
  }
  const tipeRow = (sheetTrx.getRange(rowIndex, 7).getValue() || "").toString().trim();
  if (tipeRow !== "Pengeluaran") {
    return { status: "error", message: "Baris yang dipilih bukan data pengeluaran." };
  }
  sheetTrx.deleteRow(rowIndex);
  return { status: "success", message: "Pengeluaran berhasil dihapus." };
}

function getAdminSettings(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settings = getPengaturanData(ss);
  const reqPin = (data && data.adminPin ? data.adminPin : "").toString().trim().toLowerCase();
  if (reqPin && reqPin !== settings.adminPin.toLowerCase()) {
    return { status: "error", message: "PIN Admin tidak valid." };
  }
  return { status: "success", settings: settings };
}

function upsertPengaturanKey(sheet, key, value) {
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if ((rows[i][0] || "").toString().trim() === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

function saveAdminSettings(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Pengaturan");
  const current = getPengaturanData(ss);

  const authPin = (data && data.currentAdminPin ? data.currentAdminPin : "").toString().trim().toLowerCase();
  if (authPin && authPin !== current.adminPin.toLowerCase()) {
    return { status: "error", message: "Otorisasi PIN Admin gagal." };
  }

  if (data.adminPin && data.adminPin.toString().trim().length >= 3) {
    upsertPengaturanKey(sheet, "PIN_ADMIN", data.adminPin.toString().trim());
  }
  if (Array.isArray(data.petugasList) && data.petugasList.length > 0) {
    upsertPengaturanKey(sheet, "PETUGAS_LIST", JSON.stringify(data.petugasList));
  }
  if (data.houseConfig && typeof data.houseConfig === "object") {
    upsertPengaturanKey(sheet, "HOUSE_CONFIG", JSON.stringify(data.houseConfig));
  }

  const updated = getPengaturanData(ss);
  return {
    status: "success",
    message: "Pengaturan berhasil disimpan.",
    appConfig: getPublicConfig(updated)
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
  if (fallbackTs instanceof Date) {
    return Utilities.formatDate(fallbackTs, "GMT+7", "yyyy-MM-dd");
  }
  return "";
}

/**
 * Computes dashboard summary for Admin and, when namaPetugas is set, per-petugas metrics.
 */
function buildPetugasStats(dataTrx, namaPetugas) {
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
    const noRumah = (typeof row[3] === "number") ? Math.round(row[3]).toString() : (row[3] || "").toString().trim();
    const tglStr = normalizeTanggalStr(row[4], ts);
    const nominal = Number(row[5] || 0);
    const tipe = (row[6] || "Harian").toString().trim();
    const status = (row[7] || (nominal > 0 ? "Bayar" : "Kosong")).toString().trim();
    if (tipe === "Pengeluaran") continue;

    stats.totalNominalAll += nominal;
    stats.totalTrxAll++;

    if (tipe === "Harian" && tglStr.length >= 10) {
      if (!harianByDate[tglStr]) {
        harianByDate[tglStr] = { nominal: 0, bayar: 0, kosong: 0 };
      }
      harianByDate[tglStr].nominal += nominal;
      if (status === "Bayar") harianByDate[tglStr].bayar++;
      else if (status === "Kosong") harianByDate[tglStr].kosong++;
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
        if (tglStr.length >= 10) hariAktifSet[tglStr] = true;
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
  }

  for (let i = dataTrx.length - 1; i >= 1 && stats.history.length < 10; i--) {
    const row = dataTrx[i];
    const rowPetugas = (row[1] || "").toString().trim();
    if (rowPetugas !== namaPetugas) continue;

    const tanggalMentah = row[0];
    let tanggalFormated = "-";
    if (tanggalMentah instanceof Date || Object.prototype.toString.call(tanggalMentah) === '[object Date]') {
      tanggalFormated = Utilities.formatDate(tanggalMentah, "GMT+7", "dd/MM/yyyy HH:mm");
    } else if (tanggalMentah) {
      tanggalFormated = tanggalMentah.toString();
    }
    stats.history.push({
      petugas: rowPetugas,
      blok: row[2],
      no: row[3],
      nominal: row[5],
      tipe: row[6],
      status: row[7],
      tanggal: tanggalFormated
    });
  }

  return stats;
}

function getDashboardData(namaPetugas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const settings = getPengaturanData(ss);

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataTagihan = sheetTagihan.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();

  let totalPemasukan = 0;
  let totalPengeluaran = 0;
  let totalPiutang = 0;
  let daftarLunas = [];
  let sudahInputHarian = {};

  const cutoffDate = new Date();
  cutoffDate.setDate(cutoffDate.getDate() - 45);
  const cutoffStr = Utilities.formatDate(cutoffDate, "GMT+7", "yyyy-MM-dd");

  if (dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      const nom = Number(dataTrx[i][5] || 0);
      const tipeRow = (dataTrx[i][6] || "Harian").toString().trim();
      if (tipeRow === "Pengeluaran") {
        totalPengeluaran += nom;
      } else {
        totalPemasukan += nom;
      }

      if (tipeRow === "Harian") {
        const tglStr = normalizeTanggalStr(dataTrx[i][4], dataTrx[i][0]).substring(0, 10);
        if (tglStr >= cutoffStr) {
          const rBlok = (dataTrx[i][2] || "").toString().trim().toUpperCase();
          const rNoMentah = dataTrx[i][3];
          const rNo = (typeof rNoMentah === "number") ? Math.round(rNoMentah).toString() : (rNoMentah || "").toString().trim();
          const rStatus = (dataTrx[i][7] || (nom > 0 ? "Bayar" : "Kosong")).toString().trim();
          if (!sudahInputHarian[tglStr]) sudahInputHarian[tglStr] = {};
          sudahInputHarian[tglStr][rBlok + "_" + rNo] = rStatus;
        }
      }
    }
  }

  const totalSaldo = totalPemasukan - totalPengeluaran;

  if (dataTagihan.length > 1) {
    for (let i = 1; i < dataTagihan.length; i++) {
      if (dataTagihan[i][4] === "Unpaid") totalPiutang += Number(dataTagihan[i][3] || 500);
    }
  }

  if (dataLunas.length > 1) {
    for (let i = 1; i < dataLunas.length; i++) {
      let bMentah = dataLunas[i][0];
      let bStr = "";
      if (bMentah instanceof Date || Object.prototype.toString.call(bMentah) === '[object Date]') {
        let yy = bMentah.getFullYear();
        let mm = ("0" + (bMentah.getMonth() + 1)).slice(-2);
        bStr = yy + "-" + mm;
      } else {
        bStr = bMentah.toString().replace(/'/g, "").trim().substring(0, 7);
      }
      let bBlok = dataLunas[i][1].toString().trim().toUpperCase();
      let bNoMentah = dataLunas[i][2];
      let bNo = (typeof bNoMentah === "number") ? Math.round(bNoMentah).toString() : bNoMentah.toString().trim();
      daftarLunas.push(bStr + "_" + bBlok + "_" + bNo);
    }
  }

  let history = [];
  if (dataTrx.length > 1) {
    let start = Math.max(1, dataTrx.length - 10);
    for (let i = dataTrx.length - 1; i >= start; i--) {
      let tanggalMentah = dataTrx[i][0];
      let tanggalFormated = "-";
      if (tanggalMentah instanceof Date || Object.prototype.toString.call(tanggalMentah) === '[object Date]') {
        tanggalFormated = Utilities.formatDate(tanggalMentah, "GMT+7", "dd/MM/yyyy HH:mm");
      } else if (tanggalMentah) {
        tanggalFormated = tanggalMentah.toString();
      }
      history.push({
        petugas: dataTrx[i][1], blok: dataTrx[i][2], no: dataTrx[i][3],
        nominal: dataTrx[i][5], tipe: dataTrx[i][6], status: dataTrx[i][7], tanggal: tanggalFormated
      });
    }
  }

  const petugasClean = (namaPetugas || "").toString().trim();
  const petugasStats = petugasClean ? buildPetugasStats(dataTrx, petugasClean) : null;

  return {
    totalSaldo: totalSaldo,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    totalPiutang: totalPiutang,
    history: history,
    daftarLunas: daftarLunas,
    sudahInputHarian: sudahInputHarian,
    petugasStats: petugasStats,
    appConfig: getPublicConfig(settings)
  };
}

function getLaporanData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataTagihan = sheetTagihan.getDataRange().getValues();

  let totalKosongNominal = 0;
  let tagihanPerRumah = {};
  let tagihanDetailPerRumah = {};

  if (dataTagihan.length > 1) {
    for (let i = 1; i < dataTagihan.length; i++) {
      let blok = dataTagihan[i][0].toString().trim().toUpperCase();
      let noMentah = dataTagihan[i][1];
      let no = (typeof noMentah === "number") ? Math.round(noMentah).toString() : noMentah.toString().trim();
      let nominal = Number(dataTagihan[i][3] || 0);
      let status = dataTagihan[i][4].toString().trim();

      if (status === "Unpaid") {
        totalKosongNominal += nominal;
        let key = "Blok " + blok + " No. " + no;
        if (!tagihanPerRumah[key]) tagihanPerRumah[key] = 0;
        tagihanPerRumah[key] += nominal;

        if (!tagihanDetailPerRumah[key]) {
          tagihanDetailPerRumah[key] = { blok: blok, noRumah: no, total: 0, count: 0 };
        }
        tagihanDetailPerRumah[key].total += nominal;
        tagihanDetailPerRumah[key].count++;
      }
    }
  }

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
      let noRumah = (typeof row[3] === "number") ? Math.round(row[3]).toString() : (row[3] ? row[3].toString().trim() : "-");
      let valTanggal = row[4];
      let nominal = Number(row[5] || 0);
      let tipe = row[6] ? row[6].toString().trim() : "Harian";
      let status = row[7] ? row[7].toString().trim() : "";

      let tglEntriStr = "";
      if (ts instanceof Date || Object.prototype.toString.call(ts) === '[object Date]') {
        tglEntriStr = Utilities.formatDate(ts, "GMT+7", "dd/MM/yyyy");
      } else {
        tglEntriStr = ts.toString().substring(0, 10);
      }

      let targetBln = normalizeTanggalStr(valTanggal, ts).substring(0, 7);
      if (!targetBln) targetBln = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM");

      if (!rekapBulanan[targetBln]) {
        rekapBulanan[targetBln] = { harian: 0, bulanan: 0, pelunasan: 0, pengeluaran: 0, total: 0, rincianRumah: {}, matrix: {} };
      }

      if (tipe === "Pengeluaran") {
        totalPengeluaran += nominal;
        rekapBulanan[targetBln].pengeluaran += nominal;
        pengeluaranList.push({
          rowIndex: i + 1,
          tanggal: normalizeTanggalStr(valTanggal, ts),
          kategori: row[2] ? row[2].toString().trim() : "Operasional",
          keterangan: row[3] ? row[3].toString().trim() : "-",
          nominal: nominal,
          petugas: petugas
        });
        continue;
      }

      totalPemasukan += nominal;

      let dNum = 1;
      const normalizedDate = normalizeTanggalStr(valTanggal, ts);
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

        if (!rekapHarian[tglEntriStr]) rekapHarian[tglEntriStr] = { terisi: 0, kosong: 0, total: 0, rincian: [] };

        rekapHarian[tglEntriStr].rincian.push({
          rumah: rKey,
          status: status,
          nominal: nominal
        });

        if (status === "Bayar") {
          rekapHarian[tglEntriStr].terisi++;
          rekapHarian[tglEntriStr].total += nominal;

          rekapBulanan[targetBln].harian += nominal;
          rekapBulanan[targetBln].total += nominal;
          rekapBulanan[targetBln].rincianRumah[rKey].harian += nominal;
          rekapBulanan[targetBln].rincianRumah[rKey].total += nominal;
        } else if (status === "Kosong") {
          rekapHarian[tglEntriStr].kosong++;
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

  return {
    totalKosongNominal: totalKosongNominal,
    tagihanPerRumah: tagihanPerRumah,
    tagihanDetailPerRumah: tagihanDetailPerRumah,
    pengeluaranList: pengeluaranList,
    totalPemasukan: totalPemasukan,
    totalPengeluaran: totalPengeluaran,
    totalSaldo: totalPemasukan - totalPengeluaran,
    rekapHarian: rekapHarian,
    rekapBulanan: rekapBulanan
  };
}

function getCekWargaData(blokInput, noInput) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");

  const blok = (blokInput || "").toString().trim().toUpperCase();
  const noRumah = (noInput || "").toString().trim();

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataTagihan = sheetTagihan.getDataRange().getValues();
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
      const rNoMentah = dataTrx[i][3];
      const rNo = (typeof rNoMentah === "number") ? Math.round(rNoMentah).toString() : (rNoMentah || "").toString().trim();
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

  let totalPiutangRT = 0;
  let tunggakanNominal = 0;
  let tunggakanCount = 0;
  const tunggakanBulan = {};

  for (let i = 1; i < dataTagihan.length; i++) {
    const rStatus = (dataTagihan[i][4] || "").toString().trim();
    const rNom = Number(dataTagihan[i][3] || 500);
    if (rStatus !== "Unpaid") continue;
    totalPiutangRT += rNom;

    const rBlok = (dataTagihan[i][0] || "").toString().trim().toUpperCase();
    const rNoMentah = dataTagihan[i][1];
    const rNo = (typeof rNoMentah === "number") ? Math.round(rNoMentah).toString() : (rNoMentah || "").toString().trim();
    if (blok && noRumah && rBlok === blok && rNo === noRumah) {
      tunggakanNominal += rNom;
      tunggakanCount++;
      const bln = normalizeTanggalStr(dataTagihan[i][2], null).substring(0, 7) || "-";
      tunggakanBulan[bln] = (tunggakanBulan[bln] || 0) + rNom;
    }
  }

  const bulanLunasList = [];
  if (blok && noRumah) {
    for (let i = 1; i < dataLunas.length; i++) {
      const lBlok = (dataLunas[i][1] || "").toString().trim().toUpperCase();
      const lNoMentah = dataLunas[i][2];
      const lNo = (typeof lNoMentah === "number") ? Math.round(lNoMentah).toString() : (lNoMentah || "").toString().trim();
      if (lBlok === blok && lNo === noRumah) {
        bulanLunasList.push(normalizeTanggalStr(dataLunas[i][0], null).substring(0, 7));
      }
    }
  }

  return {
    status: "success",
    totalSaldo: totalPemasukan - totalPengeluaran,
    totalPiutangRT: totalPiutangRT,
    blok: blok,
    noRumah: noRumah,
    tunggakanNominal: tunggakanNominal,
    tunggakanCount: tunggakanCount,
    tunggakanBulan: tunggakanBulan,
    bulanLunasList: bulanLunasList.sort().reverse(),
    riwayatRumah: riwayatRumah
  };
}

function resetSemuaData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetNames = ["Transaksi", "Tagihan", "BulananLunas"];
  sheetNames.forEach(function(name) {
    const sheet = ss.getSheetByName(name);
    if (sheet && sheet.getLastRow() > 1) {
      sheet.deleteRows(2, sheet.getLastRow() - 1);
    }
  });
  return { status: "success", message: "Semua data berhasil direset." };
}

function getRiwayatPetugas(namaPetugas) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Transaksi");
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];

  const rows = sheet.getRange(2, 1, lastRow - 1, 8).getValues();
  const hasil = [];
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    const petugasRow = (r[1] || "").toString().trim();
    if (!namaPetugas || petugasRow === namaPetugas) {
      hasil.push({
        rowIndex: i + 2,
        petugas: petugasRow,
        blok: (r[2] || "").toString(),
        noRumah: (r[3] || "").toString(),
        tanggal: r[4] instanceof Date ? Utilities.formatDate(r[4], Session.getScriptTimeZone(), "yyyy-MM-dd") : (r[4] || "").toString(),
        nominal: Number(r[5]) || 0,
        tipe: (r[6] || "").toString(),
        status: (r[7] || "").toString()
      });
      if (hasil.length >= 50) break;
    }
  }
  return hasil;
}

function updateTransaksi(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const rowIndex = Number(data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) {
    return { status: "error", message: "Baris data tidak ditemukan." };
  }
  const existingRow = sheet.getRange(rowIndex, 1, 1, 8).getValues()[0];
  const oldStatus = (existingRow[7] || "").toString().trim();
  const newStatus = data.status || "Bayar";
  const tipeRow = (existingRow[6] || "").toString().trim();

  sheet.getRange(rowIndex, 6).setValue(Number(data.nominal) || 0);
  sheet.getRange(rowIndex, 8).setValue(newStatus);

  if (tipeRow === "Harian") {
    const tglStr = normalizeTanggalStr(existingRow[4], existingRow[0]);
    const rNo = (typeof existingRow[3] === "number") ? Math.round(existingRow[3]).toString() : (existingRow[3] || "").toString().trim();
    syncTagihanForHarianChange(sheetTagihan, existingRow[2], rNo, tglStr, oldStatus, newStatus);
  }
  return { status: "success", message: "Data berhasil diperbarui." };
}
