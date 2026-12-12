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
    if (body.action === "simpanJimpitan") {
      result = simpanJimpitan(body.data);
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
    }
  }
  return sheet;
}

function simpanJimpitan(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");
  const sheetLunas = getSheetSafe(ss, "BulananLunas");
  const timestamp = new Date();

  try {
    if (Array.isArray(data)) {
      data.forEach(item => {
        sheetTrx.appendRow([timestamp, item.petugas, item.blok, item.noRumah, item.tanggal, parseInt(item.nominal), item.tipe, item.status]);
        if (item.status === 'Kosong') {
          let bulanTagihan = "'" + item.tanggal.substring(0, 7); 
          sheetTagihan.appendRow([item.blok, item.noRumah, bulanTagihan, 500, "Unpaid"]);
        }
      });
    } else {
      sheetTrx.appendRow([timestamp, data.petugas, data.blok, data.noRumah, data.tanggal, parseInt(data.nominal), data.tipe, data.status]);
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
    }
    return { status: 'success', message: 'Data berhasil disimpan!' };
  } catch (error) {
    return { status: 'error', message: error.toString() };
  }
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
    if (tanggalMentah instanceof Date) {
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
  
  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataTagihan = sheetTagihan.getDataRange().getValues();
  const dataLunas = sheetLunas.getDataRange().getValues();
  
  let totalSaldo = 0;
  let totalPiutang = 0;
  let daftarLunas = [];
  
  if (dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      totalSaldo += Number(dataTrx[i][5] || 0);
    }
  }
  
  if (dataTagihan.length > 1) {
    for (let i = 1; i < dataTagihan.length; i++) {
      if (dataTagihan[i][4] === "Unpaid") totalPiutang += 500;
    }
  }

  if (dataLunas.length > 1) {
    for (let i = 1; i < dataLunas.length; i++) {
      let bMentah = dataLunas[i][0];
      let bStr = "";
      if (bMentah instanceof Date) {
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
      if (tanggalMentah instanceof Date) {
        tanggalFormated = Utilities.formatDate(tanggalMentah, "GMT+7", "dd/MM/yyyy HH:mm");
      } else if (tanggalMentah) {
        tanggalFormated = tanggalMentah.toString();
      }
      history.push({
        petugas: dataTrx[i][1], blok: dataTrx[i][2], no: dataTrx[i][3],
        nominal: dataTrx[i][5], tipe: dataTrx[i][6], tanggal: tanggalFormated
      });
    }
  }

  const petugasClean = (namaPetugas || "").toString().trim();
  const petugasStats = petugasClean ? buildPetugasStats(dataTrx, petugasClean) : null;

  return { totalSaldo, totalPiutang, history, daftarLunas, petugasStats };
}

function getLaporanData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetTrx = getSheetSafe(ss, "Transaksi");
  const sheetTagihan = getSheetSafe(ss, "Tagihan");

  const dataTrx = sheetTrx.getDataRange().getValues();
  const dataTagihan = sheetTagihan.getDataRange().getValues();

  let totalKosongNominal = 0;
  let tagihanPerRumah = {};

  if (dataTagihan.length > 1) {
    for (let i = 1; i < dataTagihan.length; i++) {
      let blok = dataTagihan[i][0].toString().trim().toUpperCase();
      let no = dataTagihan[i][1].toString().trim();
      let nominal = Number(dataTagihan[i][3] || 0);
      let status = dataTagihan[i][4].toString().trim();

      if (status === "Unpaid") {
        totalKosongNominal += nominal;
        let key = "Blok " + blok + " No. " + no;
        if (!tagihanPerRumah[key]) tagihanPerRumah[key] = 0;
        tagihanPerRumah[key] += nominal;
      }
    }
  }

  let rekapHarian = {};
  let rekapBulanan = {}; 

  if (dataTrx.length > 1) {
    for (let i = 1; i < dataTrx.length; i++) {
      let row = dataTrx[i];
      let ts = row[0]; 
      let petugas = row[1] || "-";
      let blok = row[2] ? row[2].toString().trim().toUpperCase() : "-";
      let noRumah = row[3] ? row[3].toString().trim() : "-";
      let valTanggal = row[4]; 
      let nominal = Number(row[5] || 0);
      let tipe = row[6] ? row[6].toString().trim() : "Harian";
      let status = row[7] ? row[7].toString().trim() : "";

      let tglEntriStr = "";
      if (ts instanceof Date) {
        tglEntriStr = Utilities.formatDate(ts, "GMT+7", "dd/MM/yyyy");
      } else {
        tglEntriStr = ts.toString().substring(0, 10);
      }
      
      let targetBln = "";
      if (valTanggal instanceof Date || Object.prototype.toString.call(valTanggal) === '[object Date]') {
        targetBln = Utilities.formatDate(valTanggal, "GMT+7", "yyyy-MM");
      } else {
        let str = valTanggal.toString().trim();
        if (/^\d{4}-\d{2}/.test(str)) {
          targetBln = str.substring(0, 7);
        } else {
          let dTest = new Date(str);
          if (!isNaN(dTest.getTime())) {
            targetBln = Utilities.formatDate(dTest, "GMT+7", "yyyy-MM");
          } else {
            if (ts instanceof Date) targetBln = Utilities.formatDate(ts, "GMT+7", "yyyy-MM");
            else targetBln = ts.toString().substring(0, 7);
          }
        }
      }

      let dNum = 1;
      if (valTanggal instanceof Date || Object.prototype.toString.call(valTanggal) === '[object Date]') {
        dNum = valTanggal.getDate();
      } else {
        let str = valTanggal.toString().trim();
        if (/^\d{4}-\d{2}-\d{2}/.test(str)) {
          dNum = parseInt(str.substring(8, 10)) || 1;
        } else {
          let dTest = new Date(str);
          if (!isNaN(dTest.getTime())) dNum = dTest.getTime() ? dTest.getDate() : 1;
        }
      }
      
      let rKey = "Blok " + blok + " No. " + noRumah;

      if (!rekapBulanan[targetBln]) {
        rekapBulanan[targetBln] = { harian: 0, bulanan: 0, total: 0, rincianRumah: {}, matrix: {} };
      }
      if (!rekapBulanan[targetBln].matrix[blok]) rekapBulanan[targetBln].matrix[blok] = {};
      if (!rekapBulanan[targetBln].matrix[blok][noRumah]) rekapBulanan[targetBln].matrix[blok][noRumah] = {};
      if (!rekapBulanan[targetBln].rincianRumah[rKey]) {
        rekapBulanan[targetBln].rincianRumah[rKey] = { harian: 0, bulanan: 0, total: 0 };
      }

      if (tipe === "Harian") {
        rekapBulanan[targetBln].matrix[blok][noRumah][dNum] = nominal;

        // Inisialisasi daftar rincian rumah keliling untuk popup detail harian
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
        if (!rekapBulanan[targetBln].rincianRumah[rKey]) rekapBulanan[targetBln].rincianRumah[rKey] = { harian: 0, bulanan: 0, total: 0 };
        rekapBulanan[targetBln].rincianRumah[rKey].bulanan += nominal;
        rekapBulanan[targetBln].rincianRumah[rKey].total += nominal;
      }
    }
  }

  return {
    totalKosongNominal: totalKosongNominal,
    tagihanPerRumah: tagihanPerRumah,
    rekapHarian: rekapHarian,
    rekapBulanan: rekapBulanan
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
  const rowIndex = Number(data.rowIndex);
  if (!rowIndex || rowIndex < 2 || rowIndex > sheet.getLastRow()) {
    return { status: "error", message: "Baris data tidak ditemukan." };
  }
  sheet.getRange(rowIndex, 6).setValue(Number(data.nominal) || 0);
  sheet.getRange(rowIndex, 8).setValue(data.status || "Bayar");
  return { status: "success", message: "Data berhasil diperbarui." };
}
