const SHEET_ID = "1eHHunL4HRWLiqX_dJX71YQGZkVDsRJpA3yPn0KVegJI";
const SHEET_PRODUK = "Produk";
const SHEET_NAME = "LogStok";
const SHEET_LOG = "LogStok";
const SHEET_OPNAME = "OpnameLog";
const OWNER_PIN = "123456";

const VALID_SATUAN = ["kg", "gram", "liter", "pcs"];
const VALID_SECTION = ["Bar", "Kitchen", "Server", "Kantor"];
const VALID_KARYAWAN = [
  "Arief", "Huda", "Diah", "Suci", "David", "Adelia Cantika",
  "Yanuar", "Abe", "Winda", "Adel Apriliana", "Idul", "Admin", "Owner"
];

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({ ok: true, service: "stock-opname-api" }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheet_() {
  return SHEET_ID
    ? SpreadsheetApp.openById(SHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
}

function cekOwnerPin(pin) {
  return String(pin || "").trim() === OWNER_PIN;
}

function getProdukSheet_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(SHEET_PRODUK);
  if (!sh) sh = ss.insertSheet(SHEET_PRODUK);
  if (sh.getLastRow() === 0) {
    sh.appendRow([
      "noQr", "nama", "satuan", "sectionDefault",
      "qtyAwal", "totalKeluar", "qtySisa", "updatedAt", "karyawan"
    ]);
    sh.getRange(1, 1, 1, 9).setFontWeight("bold").setBackground("#e5e7eb");
    sh.setFrozenRows(1);
  } else if (sh.getLastColumn() < 9) {
    sh.getRange(1, 9).setValue("karyawan").setFontWeight("bold").setBackground("#e5e7eb");
  }
  return sh;
}

function getLogSheet_() {
  const ss = getSpreadsheet_();
  const sheetName = SHEET_LOG || SHEET_NAME || "LogStok";
  let sh = ss.getSheetByName(sheetName);
  if (!sh) sh = ss.insertSheet(sheetName);
  if (sh.getLastRow() === 0) {
    sh.appendRow([
      "no", "tanggal", "karyawan", "tipe", "section",
      "noQr", "nama", "satuan", "qtyAwal", "pengambilan", "qtySisa",
      "keterangan", "waktu"
    ]);
    sh.getRange(1, 1, 1, 13).setFontWeight("bold").setBackground("#e5e7eb");
    sh.setFrozenRows(1);
  }
  return sh;
}

function getOpnameSheet_() {
  const ss = getSpreadsheet_();
  let sh = ss.getSheetByName(SHEET_OPNAME);
  if (!sh) sh = ss.insertSheet(SHEET_OPNAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow([
      "id", "tanggal", "waktu", "karyawan", "section",
      "noQr", "nama", "satuan", "qtySistem", "qtyFisik", "selisih", "keterangan"
    ]);
    sh.getRange(1, 1, 1, 12).setFontWeight("bold").setBackground("#e5e7eb");
    sh.setFrozenRows(1);
  }
  return sh;
}

function normalizeNoQr_(val) {
  return String(val || "").replace(/\D/g, "").trim();
}

function generateQrCode_(existingSet) {
  for (let i = 0; i < 50; i++) {
    const code = String(Math.floor(100000 + Math.random() * 900000));
    if (!existingSet || !existingSet.has(code)) return code;
  }
  return String(Date.now()).slice(-8);
}

function ambilDataInventori() {
  const pSh = getProdukSheet_();
  const lSh = getLogSheet_();
  const oSh = getOpnameSheet_();
  const tz = Session.getScriptTimeZone() || "Asia/Jakarta";

  const pLast = pSh.getLastRow();
  const pCols = Math.max(8, pSh.getLastColumn());
  const produk = [];
  if (pLast > 1) {
    const vals = pSh.getRange(2, 1, pLast - 1, pCols).getValues();
    vals.forEach(r => {
      if (!r[0] && !r[1]) return;
      produk.push({
        noQr: String(r[0] || ""),
        nama: String(r[1] || ""),
        satuan: String(r[2] || "pcs"),
        sectionDefault: String(r[3] || "Kantor"),
        qtyAwal: Number(r[4] || 0),
        totalKeluar: Number(r[5] || 0),
        qtySisa: Number(r[6] || 0),
        updatedAt: r[7] instanceof Date
          ? Utilities.formatDate(r[7], tz, "yyyy-MM-dd HH:mm")
          : String(r[7] || ""),
        karyawan: String(r[8] || "")
      });
    });
  }

  const lLast = lSh.getLastRow();
  const logs = [];
  if (lLast > 1) {
    const vals = lSh.getRange(2, 1, lLast - 1, 13).getValues();
    vals.reverse().forEach((r, idx) => {
      if (!r[1] && !r[5] && !r[6]) return;
      const tgl = r[1] instanceof Date
        ? Utilities.formatDate(r[1], tz, "yyyy-MM-dd")
        : String(r[1] || "").slice(0, 10);
      logs.push({
        no: idx + 1,
        id: String(r[0] || ""),
        tanggal: tgl,
        karyawan: String(r[2] || "-"),
        tipe: String(r[3] || ""),
        section: String(r[4] || ""),
        noQr: String(r[5] || ""),
        nama: String(r[6] || ""),
        satuan: String(r[7] || "pcs"),
        qtyAwal: Number(r[8] || 0),
        pengambilan: Number(r[9] || 0),
        qtySisa: Number(r[10] || 0),
        keterangan: String(r[11] || "-"),
        waktu: String(r[12] || "")
      });
    });
  }

  const oLast = oSh.getLastRow();
  const opnameLogs = [];
  if (oLast > 1) {
    const vals = oSh.getRange(2, 1, oLast - 1, 12).getValues();
    vals.reverse().forEach(r => {
      if (!r[0]) return;
      const tgl = r[1] instanceof Date
        ? Utilities.formatDate(r[1], tz, "yyyy-MM-dd")
        : String(r[1] || "").slice(0, 10);
      opnameLogs.push({
        id: String(r[0] || ""),
        tanggal: tgl,
        waktu: String(r[2] || ""),
        karyawan: String(r[3] || "-"),
        section: String(r[4] || ""),
        noQr: String(r[5] || ""),
        nama: String(r[6] || ""),
        satuan: String(r[7] || "pcs"),
        qtySistem: Number(r[8] || 0),
        qtyFisik: Number(r[9] || 0),
        selisih: Number(r[10] || 0),
        keterangan: String(r[11] || "-")
      });
    });
  }

  return { produk, logs, opnameLogs };
}

function simpanProdukBaru(payload) {
  const nama = String(payload.nama || "").trim();
  const satuan = VALID_SATUAN.includes(payload.satuan) ? payload.satuan : "pcs";
  const section = VALID_SECTION.includes(payload.section) ? payload.section : "Kantor";
  const karyawan = VALID_KARYAWAN.includes(payload.karyawan) ? payload.karyawan : "Arief";
  const qtyAwal = Number(payload.qtyAwal || 0);
  const keterangan = String(payload.keterangan || "Input produk baru").trim() || "Input produk baru";

  if (!nama) throw new Error("Nama bahan baku wajib diisi.");
  if (isNaN(qtyAwal) || qtyAwal < 0) throw new Error("Quantity awal tidak valid.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const pSh = getProdukSheet_();
    const lSh = getLogSheet_();
    const data = pSh.getDataRange().getValues();
    const existing = new Set();

    for (let i = 1; i < data.length; i++) {
      const code = normalizeNoQr_(data[i][0]);
      if (code) existing.add(code);
    }

    let noQr = normalizeNoQr_(payload.noQr || payload.barcode || "");
    if (!noQr) noQr = generateQrCode_(existing);
    if (existing.has(noQr)) throw new Error("No QR sudah terdaftar: " + noQr);

    const tz = Session.getScriptTimeZone() || "Asia/Jakarta";
    const now = new Date();
    const tgl = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    const waktu = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
    const noUrut = Math.max(1, lSh.getLastRow());

    pSh.appendRow([noQr, nama, satuan, section, qtyAwal, 0, qtyAwal, waktu, karyawan]);
    lSh.appendRow([
      noUrut, tgl, karyawan, "MASUK_KANTOR", section,
      noQr, nama, satuan, qtyAwal, 0, qtyAwal,
      keterangan, waktu
    ]);

    return { ok: true, noQr, nama, karyawan, section, qtyAwal };
  } finally {
    lock.releaseLock();
  }
}

function prosesTransaksiStok(payload) {
  const tipe = payload.tipe === "KELUAR_KANTOR" ? "KELUAR_KANTOR" : "MASUK_KANTOR";
  const section = VALID_SECTION.includes(payload.section)
    ? payload.section
    : (tipe === "MASUK_KANTOR" ? "Kantor" : "Bar");
  const karyawan = VALID_KARYAWAN.includes(payload.karyawan) ? payload.karyawan : "Arief";
  const noQr = normalizeNoQr_(payload.noQr || payload.barcode || "");
  const qty = Number(payload.qty || 0);
  const tz = Session.getScriptTimeZone() || "Asia/Jakarta";
  const tanggal = String(payload.tanggal || "").slice(0, 10) ||
    Utilities.formatDate(new Date(), tz, "yyyy-MM-dd");
  const keterangan = String(payload.keterangan || payload.catatan || "-").trim() || "-";

  if (!noQr) throw new Error("No QR (angka) wajib diisi atau di-scan.");
  if (isNaN(qty) || qty <= 0) throw new Error("Quantity harus lebih dari 0.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const pSh = getProdukSheet_();
    const lSh = getLogSheet_();
    const data = pSh.getDataRange().getValues();

    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (normalizeNoQr_(data[i][0]) === noQr) {
        rowIdx = i + 1;
        break;
      }
    }
    if (rowIdx === -1) throw new Error("Produk dengan No QR " + noQr + " tidak ditemukan.");

    const nama = String(data[rowIdx - 1][1]);
    const satuan = String(data[rowIdx - 1][2]);
    let qtyAwal = Number(data[rowIdx - 1][4] || 0);
    let totalKeluar = Number(data[rowIdx - 1][5] || 0);
    let qtySisa = Number(data[rowIdx - 1][6] || 0);

    let pengambilan = 0;
    if (tipe === "MASUK_KANTOR") {
      qtyAwal += qty;
      qtySisa += qty;
    } else {
      if (qty > qtySisa) throw new Error("Quantity sisa (" + qtySisa + " " + satuan + ") tidak cukup.");
      pengambilan = qty;
      totalKeluar += qty;
      qtySisa -= qty;
    }

    const now = new Date();
    const waktu = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
    const noUrut = Math.max(1, lSh.getLastRow());

    pSh.getRange(rowIdx, 4, 1, 5).setValues([[section, qtyAwal, totalKeluar, qtySisa, waktu]]);
    lSh.appendRow([
      noUrut, tanggal, karyawan, tipe, section,
      noQr, nama, satuan, qtyAwal, pengambilan, qtySisa,
      keterangan, waktu
    ]);

    return { ok: true, noQr, nama, satuan, karyawan, section, tipe, qtyAwal, pengambilan, qtySisa };
  } finally {
    lock.releaseLock();
  }
}

function simpanStockOpname(payload) {
  const noQr = normalizeNoQr_(payload.noQr || payload.barcode || "");
  const qtyFisik = Number(payload.qtyFisik);
  const karyawan = VALID_KARYAWAN.includes(payload.karyawan) ? payload.karyawan : "Arief";
  const section = VALID_SECTION.includes(payload.section) ? payload.section : "Kantor";
  const keterangan = String(payload.keterangan || payload.catatan || "-").trim() || "-";
  const mode = payload.mode === "TAMBAH" || payload.mode === "KURANG" ? payload.mode : "SET_FISIK";

  if (!noQr) throw new Error("No QR (angka) wajib diisi atau di-scan.");
  if (isNaN(qtyFisik) || qtyFisik < 0) throw new Error("Quantity tidak valid.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const pSh = getProdukSheet_();
    const oSh = getOpnameSheet_();
    const lSh = getLogSheet_();
    const data = pSh.getDataRange().getValues();

    let rowIdx = -1;
    for (let i = 1; i < data.length; i++) {
      if (normalizeNoQr_(data[i][0]) === noQr) {
        rowIdx = i + 1;
        break;
      }
    }
    if (rowIdx === -1) throw new Error("Produk dengan No QR " + noQr + " tidak ditemukan.");

    const nama = String(data[rowIdx - 1][1]);
    const satuan = String(data[rowIdx - 1][2]);
    let qtyAwal = Number(data[rowIdx - 1][4] || 0);
    let totalKeluar = Number(data[rowIdx - 1][5] || 0);
    const qtySistem = Number(data[rowIdx - 1][6] || 0);

    let qtyAkhir = qtySistem;
    let pengambilanLog = 0;
    let tipeLog = "OPNAME_SET";

    if (mode === "TAMBAH") {
      qtyAkhir = qtySistem + qtyFisik;
      qtyAwal += qtyFisik;
      tipeLog = "OPNAME_TAMBAH";
    } else if (mode === "KURANG") {
      if (qtyFisik > qtySistem) throw new Error("Quantity sisa (" + qtySistem + " " + satuan + ") tidak cukup.");
      qtyAkhir = qtySistem - qtyFisik;
      totalKeluar += qtyFisik;
      pengambilanLog = qtyFisik;
      tipeLog = "OPNAME_KURANG";
    } else {
      qtyAkhir = qtyFisik;
      if (qtyAkhir < qtySistem) {
        pengambilanLog = qtySistem - qtyAkhir;
        totalKeluar += pengambilanLog;
      } else if (qtyAkhir > qtySistem) {
        qtyAwal += (qtyAkhir - qtySistem);
      }
    }

    const selisih = qtyAkhir - qtySistem;
    const tz = Session.getScriptTimeZone() || "Asia/Jakarta";
    const now = new Date();
    const tanggal = Utilities.formatDate(now, tz, "yyyy-MM-dd");
    const jam = Utilities.formatDate(now, tz, "HH:mm:ss");
    const waktuFull = tanggal + " " + jam;
    const noUrut = Math.max(1, lSh.getLastRow());

    pSh.getRange(rowIdx, 4, 1, 5).setValues([[section, qtyAwal, totalKeluar, qtyAkhir, waktuFull]]);
    oSh.appendRow([
      "OPN-" + now.getTime(), tanggal, jam, karyawan, section,
      noQr, nama, satuan, qtySistem, qtyAkhir, selisih, keterangan
    ]);
    lSh.appendRow([
      noUrut, tanggal, karyawan, tipeLog, section,
      noQr, nama, satuan, qtyAwal, pengambilanLog, qtyAkhir,
      "Opname (" + mode + "): " + keterangan, waktuFull
    ]);

    return { ok: true, noQr, nama, satuan, qtySistem, qtyFisik: qtyAkhir, selisih };
  } finally {
    lock.releaseLock();
  }
}

function ubahOwner(payload) {
  if (!cekOwnerPin(payload.pin)) throw new Error("PIN Owner salah.");

  const code = normalizeNoQr_(payload.noQr);
  if (!code) throw new Error("No QR tidak valid.");

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const pSh = getProdukSheet_();
    const lSh = getLogSheet_();
    const data = pSh.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (normalizeNoQr_(data[i][0]) === code) {
        const rowIdx = i + 1;
        const namaLama = String(data[i][1] || "");
        const satuan = String(data[i][2] || "pcs");
        const section = String(data[i][3] || "Kantor");
        const awalLama = Number(data[i][4] || 0);
        const totalKeluar = Number(data[i][5] || 0);
        const sisaLama = Number(data[i][6] || 0);

        const rawNama = payload.nama !== undefined ? payload.nama : payload.newNama;
        const namaBaru = rawNama !== undefined && String(rawNama).trim() !== ""
          ? String(rawNama).trim()
          : namaLama;

        const rawKar = payload.karyawan !== undefined ? payload.karyawan : payload.newKaryawan;
        const karyawanBaru = rawKar !== undefined && String(rawKar).trim() !== ""
          ? String(rawKar).trim()
          : String(data[i][8] || "Owner");

        const rawAwal = payload.newQtyAwal !== undefined ? payload.newQtyAwal : payload.qtyAwal;
        const rawSisa = payload.newQtySisa !== undefined ? payload.newQtySisa : payload.qtySisa;

        const awalBaru = (rawAwal === undefined || rawAwal === null || rawAwal === "")
          ? awalLama
          : Number(rawAwal);
        const sisaBaru = (rawSisa === undefined || rawSisa === null || rawSisa === "")
          ? sisaLama
          : Number(rawSisa);

        if (!Number.isFinite(awalBaru) || awalBaru < 0 || !Number.isFinite(sisaBaru) || sisaBaru < 0) {
          throw new Error("Quantity tidak valid.");
        }

        const tz = Session.getScriptTimeZone() || "Asia/Jakarta";
        const now = new Date();
        const tgl = Utilities.formatDate(now, tz, "yyyy-MM-dd");
        const waktu = Utilities.formatDate(now, tz, "yyyy-MM-dd HH:mm:ss");
        const noUrut = Math.max(1, lSh.getLastRow());

        pSh.getRange(rowIdx, 2).setValue(namaBaru);
        pSh.getRange(rowIdx, 5, 1, 4).setValues([[awalBaru, totalKeluar, sisaBaru, waktu]]);
        pSh.getRange(rowIdx, 9).setValue(karyawanBaru);

        // Update nama produk pada log transaksi sebelumnya jika nama berubah
        if (namaBaru !== namaLama) {
          const lLast = lSh.getLastRow();
          if (lLast > 1) {
            const logVals = lSh.getRange(2, 1, lLast - 1, 13).getValues();
            for (let r = 0; r < logVals.length; r++) {
              if (normalizeNoQr_(logVals[r][5]) === code) {
                lSh.getRange(r + 2, 7).setValue(namaBaru);
              }
            }
          }
        }

        lSh.appendRow([
          noUrut, tgl, karyawanBaru || "Owner", "KOREKSI_OWNER", section,
          code, namaBaru, satuan, awalBaru, 0, sisaBaru,
          String(payload.keterangan || "Koreksi oleh Owner"), waktu
        ]);

        return {
          ok: true,
          noQr: code,
          nama: namaBaru,
          karyawan: karyawanBaru,
          qtyAwal: awalBaru,
          qtySisa: sisaBaru
        };
      }
    }
    throw new Error("Produk tidak ditemukan.");
  } finally {
    lock.releaseLock();
  }
}

function hapusProdukOwner(noQr, pin) {
  if (!cekOwnerPin(pin)) throw new Error("PIN Owner salah.");

  const code = normalizeNoQr_(noQr);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const pSh = getProdukSheet_();
    const data = pSh.getDataRange().getValues();
    for (let i = data.length - 1; i >= 1; i--) {
      if (normalizeNoQr_(data[i][0]) === code) {
        pSh.deleteRow(i + 1);
        return { ok: true };
      }
    }
    throw new Error("Produk tidak ditemukan.");
  } finally {
    lock.releaseLock();
  }
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const body = JSON.parse(raw);
    const action = String(body.action || "");
    const payload = body.payload || {};

    let data;
    if (action === "ambilData") {
      data = ambilDataInventori();
    } else if (action === "simpanProduk") {
      data = simpanProdukBaru(payload);
    } else if (action === "transaksi") {
      data = prosesTransaksiStok(payload);
    } else if (action === "opname") {
      data = simpanStockOpname(payload);
    } else if (action === "ubahOwner") {
      data = ubahQuantityOwner(
    payload.noQr,
    payload.qtySisa,   // <-- undefined (karena HTML mengirim newQtySisa)
    payload.qtyAwal,   // <-- undefined (karena HTML mengirim newQtyAwal)
    payload.pin,
    payload.keterangan
    } else if (action === "hapusOwner") {
      data = hapusProdukOwner(payload.noQr, payload.pin);
    } else {
      throw new Error("Action tidak dikenali: " + action);
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, data }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: err.message || String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
