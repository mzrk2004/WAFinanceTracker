// === KONFIGURASI ===
const GEMINI_API_KEY = PropertiesService.getScriptProperties().getProperty("GEMINI_API_KEY");
const GEMINI_MODELS  = [
  "gemini-2.5-flash",
  "gemini-2.5-flash-lite",
  "gemini-3.8-flash"
];

const SHEET_LOG         = "Log_WA";
// Kosongkan ("") agar otomatis memakai tab bulan paling kiri (tab bulan terbaru)
const SHEET_BULAN_AKTIF = "";
const TIMEZONE          = "Asia/Jakarta";
const MAX_LIST_ITEMS    = 60;

const NAMA_BULAN_LIST = [
  "JANUARI", "FEBRUARI", "MARET", "APRIL", "MEI", "JUNI",
  "JULI", "AGUSTUS", "SEPTEMBER", "OKTOBER", "NOVEMBER", "DESEMBER"
];

const BULAN_MAP = {
  "januari": 1, "jan": 1, "january": 1,
  "februari": 2, "feb": 2, "february": 2,
  "maret": 3, "mar": 3, "march": 3,
  "april": 4, "apr": 4,
  "mei": 5, "may": 5,
  "juni": 6, "jun": 6, "june": 6,
  "juli": 7, "jul": 7, "july": 7,
  "agustus": 8, "agu": 8, "agt": 8, "aug": 8, "august": 8,
  "september": 9, "sep": 9, "sept": 9,
  "oktober": 10, "okt": 10, "oct": 10, "october": 10,
  "november": 11, "nov": 11,
  "desember": 12, "des": 12, "dec": 12, "december": 12
};

// === ENDPOINT WEBHOOK AUTORESPONDER WA ===
function doPost(e) {
  try {
    const payload = parsePayload_(e);
    const pesan = (payload.message || "").trim();

    if (!pesan) {
      return buatRespon_("Pesan kosong.");
    }

    const balasan = prosesPesanMasuk_(pesan);
    return buatRespon_(balasan);
  } catch (err) {
    return buatRespon_("⚠️ Terjadi error: " + err.message);
  }
}

// === FUNGSI BANTU MANUAL ===
function rapikanBarisSekarang() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetLog   = ss.getSheetByName(SHEET_LOG);
  const sheetBulan = getSheetBulanAktif_(ss);

  if (sheetLog.getLastRow() > 2) {
    sheetLog.getRange(2, 1, sheetLog.getLastRow() - 1, 6).sort({ column: 1, ascending: true });
  }
  rapikanSemuaBaris_(sheetBulan, sheetLog);
  SpreadsheetApp.flush();
  Logger.log(formatRingkasanSaldo_(sheetBulan));
}

// === LOGIKA UTAMA ===
function prosesPesanMasuk_(pesan) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Pintasan cepat tanpa panggil AI untuk cek saldo bulan aktif
  if (/^(cek|saldo|sisa|rekap)$/i.test(pesan)) {
    return formatRingkasanSaldo_(getSheetBulanAktif_(ss));
  }

  const hasilAI = panggilGemini_(pesan);
  const intent  = String(hasilAI.intent || "").toLowerCase();

  // 1. INTENT KOREKSI SALDO ASLI (Otomatis hitung selisih ke Pengeluaran Luput)
  if (intent === "koreksi_saldo") {
    return prosesKoreksiSaldo_(ss, hasilAI.saldo_asli, pesan);
  }

  // 2. INTENT TAMPILKAN RINCIAN PENGELUARAN / PEMASUKAN
  if (intent === "tampilkan") {
    return formatDaftarTransaksi_(ss, hasilAI.filter || {});
  }

  // 3. INTENT RINGKASAN SALDO BULAN TERTENTU
  if (intent === "ringkasan") {
    const f = hasilAI.filter || {};
    let sheetTarget = getSheetBulanAktif_(ss);
    if (f.bulan) {
      const thn = Number(f.tahun) || new Date().getFullYear();
      const tglCari = `${thn}-${String(f.bulan).padStart(2, "0")}-01`;
      const ketemu = cariSheetSesuaiTanggal_(ss, tglCari);
      if (!ketemu) {
        const namaPeriode = `${NAMA_BULAN_LIST[Number(f.bulan) - 1] || f.bulan} ${thn}`;
        return `📭 Tab untuk periode *${namaPeriode}* belum ada.`;
      }
      sheetTarget = ketemu;
    }
    return formatRingkasanSaldo_(sheetTarget);
  }

  // 4. INTENT CATAT TRANSAKSI BARU
  const daftar = Array.isArray(hasilAI.transaksi) ? hasilAI.transaksi : [];
  if (daftar.length === 0) {
    return hasilAI.balasan || "Tidak ada transaksi yang terdeteksi. Ketik misal: 'makan bakso 15rb', 'lupa catat 20rb', 'saldo asli tinggal 250rb', atau 'saldo'.";
  }

  const barisBaru = [];
  daftar.forEach(trx => {
    const nominal = Number(trx.nominal);
    if (!isNaN(nominal) && nominal > 0) {
      barisBaru.push([
        trx.tanggal || Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd"),
        trx.kelompok,
        trx.kategori,
        trx.item,
        nominal,
        pesan
      ]);
    }
  });

  if (barisBaru.length === 0) {
    return "Transaksi terdeteksi, tetapi nominalnya tidak valid.";
  }

  const tabBaruDibuat = [];
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const sheetLog = ss.getSheetByName(SHEET_LOG);
    const startRow = sheetLog.getLastRow() + 1;
    sheetLog.getRange(startRow, 1, barisBaru.length, 6).setValues(barisBaru);

    if (sheetLog.getLastRow() > 2) {
      sheetLog.getRange(2, 1, sheetLog.getLastRow() - 1, 6).sort({ column: 1, ascending: true });
    }

    const sheetTargetMap = {};
    barisBaru.forEach(row => {
      const hasilSheet = pastikanSheetBulanAda_(ss, row[0]);
      if (hasilSheet && hasilSheet.sheet) {
        const nama = hasilSheet.sheet.getName();
        sheetTargetMap[nama] = hasilSheet.sheet;
        if (hasilSheet.baruDibuat && tabBaruDibuat.indexOf(nama) === -1) {
          tabBaruDibuat.push(nama);
        }
      }
    });

    const sheetAktif = getSheetBulanAktif_(ss);
    sheetTargetMap[sheetAktif.getName()] = sheetAktif;

    Object.keys(sheetTargetMap).forEach(nama => {
      rapikanSemuaBaris_(sheetTargetMap[nama], sheetLog);
    });

    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }

  const sheetRingkasan = getSheetBulanAktif_(ss);
  const rincian = barisBaru
    .map(r => `• [${r[2]}] ${r[3]}: Rp${r[4].toLocaleString("id-ID")}`)
    .join("\n");

  const infoTabBaru = tabBaruDibuat.length > 0
    ? `🆕 Tab baru dibuat: *${tabBaruDibuat.join(", ")}*\n\n`
    : "";

  return `${infoTabBaru}✅ Tercatat (${barisBaru.length} item):\n${rincian}\n\n${formatRingkasanSaldo_(sheetRingkasan)}`;
}

// === KOREKSI SALDO ASLI -> OTOMATIS CATAT SELISIH KE PENGELUARAN LUPUT ===
function prosesKoreksiSaldo_(ss, saldoAsliRaw, pesan) {
  const saldoAsli = Number(saldoAsliRaw);
  if (isNaN(saldoAsli) || saldoAsli < 0) {
    return "Nominal saldo asli tidak valid. Contoh: 'saldo asli tinggal 250rb'.";
  }

  const hariIni = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const hasilSheet = pastikanSheetBulanAda_(ss, hariIni);
    const sheetAktif = (hasilSheet && hasilSheet.sheet) ? hasilSheet.sheet : getSheetBulanAktif_(ss);
    const angka      = ambilRingkasanAngka_(sheetAktif);
    const selisih    = angka.sisaSaldo - saldoAsli;

    if (selisih === 0) {
      return `✅ Saldo di *${sheetAktif.getName()}* sudah pas dengan saldo aslimu (Rp${saldoAsli.toLocaleString("id-ID")}). Tidak ada pengeluaran luput.`;
    }

    if (selisih < 0) {
      const lebih = Math.abs(selisih);
      return [
        `ℹ️ Saldo aslimu (Rp${saldoAsli.toLocaleString("id-ID")}) *lebih besar Rp${lebih.toLocaleString("id-ID")}* dari catatan di ${sheetAktif.getName()} (Rp${angka.sisaSaldo.toLocaleString("id-ID")}).`,
        "Tidak dimasukkan ke Pengeluaran Luput karena kemungkinan ada pemasukan yang belum dicatat atau pengeluaran yang tercatat ganda."
      ].join("\n\n");
    }

    const sheetLog = ss.getSheetByName(SHEET_LOG);
    const startRow = sheetLog.getLastRow() + 1;
    sheetLog.getRange(startRow, 1, 1, 6).setValues([[
      hariIni,
      "Pengeluaran Luput",
      "Pengeluaran Luput",
      "Penyesuaian saldo (luput catat)",
      selisih,
      pesan
    ]]);

    if (sheetLog.getLastRow() > 2) {
      sheetLog.getRange(2, 1, sheetLog.getLastRow() - 1, 6).sort({ column: 1, ascending: true });
    }

    SpreadsheetApp.flush();

    return [
      "🔧 *Saldo Disesuaikan!*",
      `• Sisa tercatat sebelumnya: Rp${angka.sisaSaldo.toLocaleString("id-ID")}`,
      `• Saldo asli kamu: Rp${saldoAsli.toLocaleString("id-ID")}`,
      `• Dicatat ke *Pengeluaran Luput*: Rp${selisih.toLocaleString("id-ID")}`,
      "",
      formatRingkasanSaldo_(sheetAktif)
    ].join("\n");
  } finally {
    lock.releaseLock();
  }
}

// === TAMPILKAN LIST PENGELUARAN / PEMASUKAN DARI LOG_WA ===
function formatDaftarTransaksi_(ss, filter) {
  const sheetLog   = ss.getSheetByName(SHEET_LOG);
  const lastLogRow = sheetLog.getLastRow();

  const kelompokFilter = String(filter.kelompok || "").trim();
  const kategoriFilter = String(filter.kategori || "").trim();
  const tglMulai       = filter.tanggal_mulai ? String(filter.tanggal_mulai).trim() : "";
  const tglSelesai     = filter.tanggal_selesai ? String(filter.tanggal_selesai).trim() : "";

  let pakaiRentangTanggal = Boolean(tglMulai || tglSelesai);
  let targetYear  = null;
  let targetMonth = null;
  let labelPeriode = "";

  if (pakaiRentangTanggal) {
    const mulai   = tglMulai || tglSelesai;
    const selesai = tglSelesai || tglMulai;
    labelPeriode  = mulai === selesai
      ? formatTanggalPendek_(mulai)
      : `${formatTanggalPendek_(mulai)} – ${formatTanggalPendek_(selesai)}`;
  } else {
    const periodeAktif = parsePeriodeSheet_(getSheetBulanAktif_(ss).getName());
    const nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM").split("-");
    targetMonth  = Number(filter.bulan) || (periodeAktif ? periodeAktif.month : Number(nowStr[1]));
    targetYear   = Number(filter.tahun) || (periodeAktif ? periodeAktif.year : Number(nowStr[0]));
    labelPeriode = `${NAMA_BULAN_LIST[targetMonth - 1]} ${targetYear}`;
  }

  let judul = "Transaksi";
  if (kategoriFilter.toLowerCase() === "pengeluaran luput" || kelompokFilter.toLowerCase() === "pengeluaran luput") {
    judul = "Pengeluaran Luput / Tidak Tergolong";
  } else if (kategoriFilter) {
    judul = kategoriFilter === "Rincian Masuk" ? "Pemasukan" : `Pengeluaran: ${kategoriFilter}`;
  } else if (kelompokFilter.toLowerCase() === "pemasukan") {
    judul = "Pemasukan";
  } else if (kelompokFilter.toLowerCase() === "semuapengeluaran") {
    judul = "Semua Pengeluaran";
  } else if (kelompokFilter.toLowerCase() === "semua" || !kelompokFilter) {
    judul = "Semua Pemasukan & Pengeluaran";
  } else {
    judul = `Pengeluaran: ${kelompokFilter}`;
  }

  if (lastLogRow < 2) {
    return `📭 Belum ada data untuk *${judul}* (${labelPeriode}).`;
  }

  const logData = sheetLog.getRange(2, 1, lastLogRow - 1, 5).getValues();
  const hasil   = [];

  const mulaiFilter   = tglMulai || tglSelesai;
  const selesaiFilter = tglSelesai || tglMulai;

  logData.forEach(row => {
    const tgl = parseTanggalLog_(row[0]);
    if (!tgl) return;

    if (pakaiRentangTanggal) {
      if (tgl.iso < mulaiFilter || tgl.iso > selesaiFilter) return;
    } else {
      if (tgl.year !== targetYear || tgl.month !== targetMonth) return;
    }

    const rowKelompok = String(row[1] || "").trim();
    const rowKategori = String(row[2] || "").trim();
    const rowItem     = String(row[3] || "").trim();
    const rowNominal  = Number(row[4]) || 0;

    let cocok = false;
    if (kategoriFilter) {
      cocok = rowKategori.toLowerCase() === kategoriFilter.toLowerCase();
    } else if (!kelompokFilter || kelompokFilter.toLowerCase() === "semua") {
      cocok = true;
    } else if (kelompokFilter.toLowerCase() === "semuapengeluaran") {
      cocok = rowKelompok.toLowerCase() !== "pemasukan";
    } else {
      cocok = rowKelompok.toLowerCase() === kelompokFilter.toLowerCase();
    }

    if (cocok) {
      hasil.push({
        tgl: tgl,
        kelompok: rowKelompok,
        kategori: rowKategori,
        item: rowItem,
        nominal: rowNominal
      });
    }
  });

  if (hasil.length === 0) {
    return `📭 Tidak ada data *${judul}* pada periode *${labelPeriode}*.`;
  }

  hasil.sort((a, b) => a.tgl.iso.localeCompare(b.tgl.iso));

  const tampilkanSemuaTipe = !kategoriFilter && (!kelompokFilter || kelompokFilter.toLowerCase() === "semua");
  const tampilkanTagKat    = !kategoriFilter &&
                             kelompokFilter.toLowerCase() !== "pemasukan" &&
                             kelompokFilter.toLowerCase() !== "pengeluaran luput";

  let totalSemua  = 0;
  let totalMasuk  = 0;
  let totalKeluar = 0;

  hasil.forEach(h => {
    totalSemua += h.nominal;
    if (h.kelompok.toLowerCase() === "pemasukan") {
      totalMasuk += h.nominal;
    } else {
      totalKeluar += h.nominal;
    }
  });

  const itemTampil = hasil.slice(0, MAX_LIST_ITEMS);
  const barisTeks = itemTampil.map(h => {
    const tglLabel = `${h.tgl.day}/${h.tgl.month}`;
    const nomLabel = `Rp${h.nominal.toLocaleString("id-ID")}`;

    if (tampilkanSemuaTipe) {
      const tanda = h.kelompok.toLowerCase() === "pemasukan" ? "[+]" : "[-]";
      return `• ${tanda} ${tglLabel} - ${h.item}: ${nomLabel} _(${h.kategori})_`;
    }
    if (tampilkanTagKat) {
      return `• ${tglLabel} - ${h.item}: ${nomLabel} _(${h.kategori})_`;
    }
    return `• ${tglLabel} - ${h.item}: ${nomLabel}`;
  });

  if (hasil.length > MAX_LIST_ITEMS) {
    barisTeks.push(`... _dan ${hasil.length - MAX_LIST_ITEMS} item lainnya (lihat tab Log_WA)._`);
  }

  let ringkasanBawah = `💰 *Total (${hasil.length} item): Rp${totalSemua.toLocaleString("id-ID")}*`;
  if (tampilkanSemuaTipe) {
    const selisih = totalMasuk - totalKeluar;
    ringkasanBawah = [
      `📥 Total Pemasukan: Rp${totalMasuk.toLocaleString("id-ID")}`,
      `📤 Total Pengeluaran: Rp${totalKeluar.toLocaleString("id-ID")}`,
      `💰 *Selisih (${hasil.length} item): Rp${selisih.toLocaleString("id-ID")}*`
    ].join("\n");
  }

  return [
    `📋 *Rincian ${judul}*`,
    `📅 Periode: ${labelPeriode}`,
    "",
    barisTeks.join("\n"),
    "",
    ringkasanBawah
  ].join("\n");
}

function formatTanggalPendek_(isoStr) {
  const t = parseTanggalLog_(isoStr);
  if (!t) return isoStr;
  return `${t.day}/${t.month}/${t.year}`;
}

// === AUTO-BUAT TAB BULAN & TAHUN BARU ===
function pastikanSheetBulanAda_(ss, tanggalVal) {
  const tgl = parseTanggalLog_(tanggalVal);
  if (!tgl) return null;

  const existing = cariSheetSesuaiTanggal_(ss, tanggalVal);
  if (existing) {
    return { sheet: existing, baruDibuat: false };
  }

  const template  = getSheetBulanTerbaru_(ss);
  const namaBaru  = `${NAMA_BULAN_LIST[tgl.month - 1]} ${tgl.year}`;
  const sheetBaru = template.copyTo(ss);
  sheetBaru.setName(namaBaru);

  const posisi = hitungPosisiTabBulan_(ss, sheetBaru, tgl.year, tgl.month);
  ss.setActiveSheet(sheetBaru);
  ss.moveActiveSheet(posisi);

  perbaruiRumusTanggalSheet_(sheetBaru, tgl.year, tgl.month);
  SpreadsheetApp.flush();

  return { sheet: sheetBaru, baruDibuat: true };
}

function perbaruiRumusTanggalSheet_(sheet, year, month) {
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow === 0 || lastCol === 0) return;

  const hariTerakhir = new Date(year, month, 0).getDate();
  const mm           = String(month).padStart(2, "0");
  const ddAkhir      = String(hariTerakhir).padStart(2, "0");

  const range    = sheet.getRange(1, 1, lastRow, lastCol);
  const formulas = range.getFormulas();

  const regexDate = /DATE\s*\(\s*\d{4}\s*([,;])\s*\d{1,2}\s*([,;])\s*(\d{1,2})\s*\)/gi;
  const regexIso  = /([<>]=?)\d{4}-\d{2}-(\d{2})/g;

  for (let r = 0; r < formulas.length; r++) {
    for (let c = 0; c < formulas[r].length; c++) {
      const f = formulas[r][c];
      if (!f) continue;

      let fBaru = f;
      if (/DATE\s*\(/i.test(fBaru)) {
        fBaru = fBaru.replace(regexDate, function(_, sep1, sep2, dayStr) {
          const hari = Number(dayStr) === 1 ? 1 : hariTerakhir;
          return `DATE(${year}${sep1}${month}${sep2}${hari})`;
        });
      }
      if (regexIso.test(fBaru)) {
        fBaru = fBaru.replace(regexIso, function(_, op, dayStr) {
          const dd = Number(dayStr) === 1 ? "01" : ddAkhir;
          return `${op}${year}-${mm}-${dd}`;
        });
      }

      if (fBaru !== f) {
        sheet.getRange(r + 1, c + 1).setFormula(fBaru);
      }
    }
  }
}

function getSheetBulanTerbaru_(ss) {
  const semuaSheet = ss.getSheets();
  let terbaik = null;
  let skorTerbaik = -1;

  for (let i = 0; i < semuaSheet.length; i++) {
    const s = semuaSheet[i];
    if (s.getName() === SHEET_LOG) continue;
    const p = parsePeriodeSheet_(s.getName());
    if (p) {
      const skor = p.year * 100 + p.month;
      if (skor > skorTerbaik) {
        skorTerbaik = skor;
        terbaik = s;
      }
    }
  }

  return terbaik || getSheetBulanAktif_(ss);
}

function hitungPosisiTabBulan_(ss, sheetBaru, year, month) {
  const semuaSheet = ss.getSheets();
  const skorBaru   = year * 100 + month;
  let jumlahLebihBaru = 0;

  for (let i = 0; i < semuaSheet.length; i++) {
    const s = semuaSheet[i];
    if (s.getName() === SHEET_LOG || s.getSheetId() === sheetBaru.getSheetId()) continue;
    const p = parsePeriodeSheet_(s.getName());
    if (p && (p.year * 100 + p.month) > skorBaru) {
      jumlahLebihBaru++;
    }
  }

  return jumlahLebihBaru + 1;
}

// === AUTO-EXPAND BARIS TERFILTER PER BULAN ===
function rapikanSemuaBaris_(sheetBulan, sheetLog) {
  const lastLogRow = sheetLog.getLastRow();
  const periode    = parsePeriodeSheet_(sheetBulan.getName());
  const hitungKategori = {};
  let jumlahPemasukan  = 0;

  if (lastLogRow >= 2) {
    const logData = sheetLog.getRange(2, 1, lastLogRow - 1, 5).getValues();
    logData.forEach(row => {
      if (periode) {
        const tgl = parseTanggalLog_(row[0]);
        if (!tgl || tgl.year !== periode.year || tgl.month !== periode.month) {
          return;
        }
      }

      const kelompok = String(row[1] || "").trim();
      const kategori = String(row[2] || "").trim();
      if (kelompok === "Pemasukan") {
        jumlahPemasukan++;
      } else if (kelompok === "Pengeluaran Luput") {
        hitungKategori["Pengeluaran Luput"] = (hitungKategori["Pengeluaran Luput"] || 0) + 1;
      } else if (kategori) {
        hitungKategori[kategori] = (hitungKategori[kategori] || 0) + 1;
      }
    });
  }

  ["Pengeluaran Luput", "Lainnya", "Belanja dan Njajan", "Makan (+Minum)", "Kebutuhan Mendadak", "Kebutuhan Rutin"]
    .forEach(namaKat => {
      const jumlah = hitungKategori[namaKat] || 0;
      if (jumlah > 0) {
        pastikanSlotKategoriKiri_(sheetBulan, namaKat, jumlah);
      }
    });

  if (jumlahPemasukan > 0) {
    pastikanSlotPemasukan_(sheetBulan, jumlahPemasukan);
  }
}

function pastikanSlotKategoriKiri_(sheet, namaKategori, jumlahData) {
  const lastRow   = sheet.getLastRow();
  const colA      = sheet.getRange(1, 1, lastRow, 1).getDisplayValues().map(r => r[0].trim());
  const formulasB = sheet.getRange(1, 2, lastRow, 1).getFormulas().map(r => r[0]);

  const target = namaKategori.toLowerCase();
  const startIdx = colA.findIndex(v => {
    const lv = v.toLowerCase();
    return lv === target || (target === "pengeluaran luput" && lv.indexOf("pengeluaran luput") !== -1);
  });
  if (startIdx === -1) return;

  let endIdx = startIdx;
  for (let i = startIdx + 1; i < colA.length; i++) {
    if (colA[i] !== "") break;
    endIdx = i;
  }

  let filterIdx = -1;
  for (let i = startIdx; i <= endIdx; i++) {
    if (/FILTER\s*\(/i.test(formulasB[i])) {
      filterIdx = i;
      break;
    }
  }
  if (filterIdx === -1) return;

  const filterRow      = filterIdx + 1;
  const endRow         = endIdx + 1;
  const slotTersedia   = endRow - filterRow + 1;
  const slotDibutuhkan = jumlahData + 1;

  if (slotTersedia >= slotDibutuhkan) return;

  const tambah    = slotDibutuhkan - slotTersedia;
  const rumusAsli = sheet.getRange(filterRow, 2).getFormula();

  sheet.getRange(filterRow, 2).clearContent();
  SpreadsheetApp.flush();

  if (endRow > filterRow) {
    sheet.insertRowsBefore(endRow, tambah);
    sheet.getRange(filterRow, 2, 1, 3).copyTo(
      sheet.getRange(endRow, 2, tambah, 3),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );
  } else {
    sheet.insertRowsAfter(endRow, tambah);
    sheet.getRange(filterRow, 2, 1, 3).copyTo(
      sheet.getRange(endRow + 1, 2, tambah, 3),
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );
  }

  sheet.getRange(filterRow, 2).setFormula(rumusAsli);
}

function pastikanSlotPemasukan_(sheet, jumlahPemasukan) {
  const lastRow  = sheet.getLastRow();
  const colLabel = cariKolomRincianMasuk_(sheet);
  const lebar    = cariLebarRincianMasuk_(sheet, colLabel); // 3 untuk G:I, 2 untuk J:K
  const colNilai = colLabel + lebar - 1;

  const labelVals = sheet.getRange(1, colLabel, lastRow, 1).getDisplayValues().map(r => r[0].trim());
  const formulas  = sheet.getRange(1, colLabel, lastRow, 1).getFormulas().map(r => r[0]);

  const filterIdx = formulas.findIndex(f => /FILTER\s*\(/i.test(f));
  if (filterIdx === -1) return;

  let totalIdx = -1;
  for (let i = filterIdx + 1; i < labelVals.length; i++) {
    if (labelVals[i].toLowerCase() === "total") {
      totalIdx = i;
      break;
    }
  }
  if (totalIdx === -1) return;

  const filterRow      = filterIdx + 1;
  const totalRow       = totalIdx + 1;
  const slotTersedia   = totalRow - filterRow;
  const slotDibutuhkan = jumlahPemasukan + 1;

  if (slotTersedia >= slotDibutuhkan) return;

  const tambah         = slotDibutuhkan - slotTersedia;
  const barisSisip     = totalRow - 1;
  const rumusAsli      = sheet.getRange(filterRow, colLabel).getFormula();
  const rumusTotalAsli = sheet.getRange(totalRow, colNilai).getFormula();

  sheet.getRange(filterRow, colLabel).clearContent();
  SpreadsheetApp.flush();

  for (let i = 0; i < tambah; i++) {
    sheet.getRange(barisSisip, colLabel, 1, lebar).insertCells(SpreadsheetApp.Dimension.ROWS);
  }

  const hurufKolomNilai = nomorKeHurufKolom_(colNilai);
  if (/^=SUM\(/i.test(rumusTotalAsli)) {
    const regexAkhir = new RegExp(hurufKolomNilai + "\\d+\\)", "i");
    sheet.getRange(totalRow + tambah, colNilai).setFormula(
      rumusTotalAsli.replace(regexAkhir, `${hurufKolomNilai}${totalRow + tambah - 1})`)
    );
  }

  sheet.getRange(filterRow, colLabel, 1, lebar).copyTo(
    sheet.getRange(barisSisip, colLabel, tambah, lebar),
    SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
    false
  );
  sheet.getRange(filterRow, colLabel).setFormula(rumusAsli);
}

function ambilRingkasanAngka_(sheetBulan) {
  const lastRow  = sheetBulan.getLastRow();
  const colPeng  = cariKolomPengeluaran_(sheetBulan);
  const colLabel = cariKolomRincianMasuk_(sheetBulan);
  const lebar    = cariLebarRincianMasuk_(sheetBulan, colLabel);
  const colNilai = colLabel + lebar - 1;

  const maxCol = Math.max(colPeng, colNilai);
  const data   = sheetBulan.getRange(1, 1, lastRow, maxCol).getValues();

  const hasil = {
    pengKebutuhan: 0,
    pengKeinginan: 0,
    pengLuput: 0,
    pengSimpanan: 0,
    totalMasuk: 0,
    totalKeluar: 0,
    sisaSaldo: 0
  };

  for (let i = 0; i < data.length; i++) {
    const colA = String(data[i][0] || "").trim().toLowerCase();
    const lbl  = String(data[i][colLabel - 1] || "").trim().toLowerCase();

    if (colA === "kebutuhan rutin") {
      hasil.pengKebutuhan = Number(data[i][colPeng - 1]) || 0;
    } else if (colA === "keinginan") {
      hasil.pengKeinginan = Number(data[i][colPeng - 1]) || 0;
    } else if (colA === "makan (+minum)" && hasil.pengKeinginan === 0) {
      hasil.pengKeinginan = Number(data[i][colPeng - 1]) || 0;
    } else if (colA.indexOf("pengeluaran luput") !== -1 || colA.indexOf("tidak tergolong") !== -1) {
      hasil.pengLuput = Number(data[i][colPeng - 1]) || 0;
    } else if (colA === "simpanan") {
      hasil.pengSimpanan = Number(data[i][colPeng - 1]) || 0;
    }

    if (lbl === "pemasukan bulan ini") {
      hasil.totalMasuk = Number(data[i][colNilai - 1]) || 0;
    } else if (lbl === "pengeluaran bulan ini") {
      hasil.totalKeluar = Number(data[i][colNilai - 1]) || 0;
    } else if (lbl === "sisa") {
      hasil.sisaSaldo = Number(data[i][colNilai - 1]) || 0;
    }
  }

  return hasil;
}

function cariLebarRincianMasuk_(sheet, colLabel) {
  const merged = sheet.getRange(1, colLabel).getMergedRanges();
  if (merged.length > 0) {
    return merged[0].getNumColumns();
  }
  return 2;
}

function formatRingkasanSaldo_(sheetBulan) {
  const a = ambilRingkasanAngka_(sheetBulan);

  return [
    `📊 *Ringkasan ${sheetBulan.getName()}:*`,
    `• Pemasukan: Rp${a.totalMasuk.toLocaleString("id-ID")}`,
    `• Pengeluaran: Rp${a.totalKeluar.toLocaleString("id-ID")}`,
    `  - Kebutuhan: Rp${a.pengKebutuhan.toLocaleString("id-ID")}`,
    `  - Keinginan: Rp${a.pengKeinginan.toLocaleString("id-ID")}`,
    `  - Luput / Tidak Tergolong: Rp${a.pengLuput.toLocaleString("id-ID")}`,
    `  - Simpanan: Rp${a.pengSimpanan.toLocaleString("id-ID")}`,
    `• *Sisa Saldo:* Rp${a.sisaSaldo.toLocaleString("id-ID")}`
  ].join("\n");
}

// === HELPER DETEKSI TAB, KOLOM, DAN PERIODE BULAN ===
function getSheetBulanAktif_(ss) {
  if (SHEET_BULAN_AKTIF) {
    const exact = ss.getSheetByName(SHEET_BULAN_AKTIF);
    if (exact) return exact;
  }
  const semuaSheet = ss.getSheets();
  for (let i = 0; i < semuaSheet.length; i++) {
    if (semuaSheet[i].getName() !== SHEET_LOG) {
      return semuaSheet[i];
    }
  }
  throw new Error("Tab rekap bulanan tidak ditemukan.");
}

function cariKolomPengeluaran_(sheet) {
  const maxCol = Math.min(sheet.getLastColumn(), 12);
  const row2   = sheet.getRange(2, 1, 1, maxCol).getDisplayValues()[0];
  for (let c = 0; c < row2.length; c++) {
    if (row2[c].trim().toLowerCase() === "pengeluaran") {
      return c + 1;
    }
  }
  return 5;
}

function cariKolomRincianMasuk_(sheet) {
  const maxCol = Math.min(sheet.getLastColumn(), 15);
  const row1   = sheet.getRange(1, 1, 1, maxCol).getDisplayValues()[0];
  for (let c = 0; c < row1.length; c++) {
    if (row1[c].trim().toLowerCase() === "rincian masuk") {
      return c + 1;
    }
  }
  return 7;
}

function parsePeriodeSheet_(namaSheet) {
  const tokens = String(namaSheet || "").toLowerCase().trim().split(/[\s\-_]+/);
  let month = null;
  let year  = null;

  tokens.forEach(tok => {
    if (BULAN_MAP[tok]) month = BULAN_MAP[tok];
    if (/^20\d{2}$/.test(tok)) year = Number(tok);
  });

  if (month && year) {
    return { year: year, month: month };
  }
  return null;
}

function parseTanggalLog_(val) {
  if (val instanceof Date && !isNaN(val.getTime())) {
    const iso = Utilities.formatDate(val, TIMEZONE, "yyyy-MM-dd");
    const p = iso.split("-");
    return { year: Number(p[0]), month: Number(p[1]), day: Number(p[2]), iso: iso };
  }
  const match = String(val || "").trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (match) {
    const y = Number(match[1]);
    const m = Number(match[2]);
    const d = Number(match[3]);
    const iso = `${y}-${String(m).padStart(2, "0")}-${String(d).padStart(2, "0")}`;
    return { year: y, month: m, day: d, iso: iso };
  }
  return null;
}

function cariSheetSesuaiTanggal_(ss, tanggalVal) {
  const tgl = parseTanggalLog_(tanggalVal);
  if (!tgl) return null;

  const semuaSheet = ss.getSheets();
  for (let i = 0; i < semuaSheet.length; i++) {
    if (semuaSheet[i].getName() === SHEET_LOG) continue;
    const periode = parsePeriodeSheet_(semuaSheet[i].getName());
    if (periode && periode.year === tgl.year && periode.month === tgl.month) {
      return semuaSheet[i];
    }
  }
  return null;
}

function nomorKeHurufKolom_(col) {
  let huruf = "";
  let n = col;
  while (n > 0) {
    const sisa = (n - 1) % 26;
    huruf = String.fromCharCode(65 + sisa) + huruf;
    n = Math.floor((n - 1) / 26);
  }
  return huruf;
}

// === PANGGIL GEMINI API ===
function panggilGemini_(pesan) {
  const hariIni = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");

  const systemPrompt = `Kamu adalah asisten keuangan pribadi di WhatsApp. Tentukan maksud (intent) pesan pengguna dan keluarkan HANYA JSON valid.
Tanggal hari ini: ${hariIni}.

Daftar kombinasi Kelompok & Kategori yang VALID:
1. kelompok: "Kebutuhan"
   - kategori: "Kebutuhan Rutin" (bensin, sabun mandi, detergen, pewangi, tagihan pokok)
   - kategori: "Kebutuhan Mendadak" (obat, kesehatan, tambal ban, servis darurat)
2. kelompok: "Keinginan"
   - kategori: "Makan (+Minum)" (makan di luar, warung, mie, sate, nasi goreng, jus, es teh, kopi, warkop, minuman)
   - kategori: "Belanja dan Njajan" (Superindo, Indomaret, Alfamidi, belanja online/Shopee, camilan/barang)
   - kategori: "Lainnya" (parkir, tip, biaya admin, token/jasa kecil yang jelas rinciannya)
3. kelompok: "Pengeluaran Luput"
   - kategori: "Pengeluaran Luput" (pengeluaran yang lupa dicatat/lupa list, pengeluaran luput, tidak tergolong, uang selisih/hilang, pengeluaran lain yang tidak ingat untuk apa)
4. kelompok: "Simpanan"
   - kategori: "Simpanan" (menabung, transfer tabungan, investasi)
5. kelompok: "Pemasukan"
   - kategori: "Rincian Masuk" (beasiswa, kiriman keluarga, pembayaran teman, honor/gaji)

Pilih SATU nilai "intent":
A. "catat": Jika pengguna melaporkan transaksi baru (misal "makan gacoan 38rb", "lupa catat 25rb", "pengeluaran luput 40k", "pemasukan 200k dari mama").
   - Pecah semua transaksi ke array "transaksi".
   - Konversi angka santai ke integer murni ("38rb"/"38k" -> 38000, "1,5jt" -> 1500000).
   - Jika disebut "kemarin", kurangi 1 hari dari ${hariIni}. Jika tidak disebut tanggal, pakai ${hariIni}.
B. "koreksi_saldo": HANYA jika pengguna menyebutkan sisa total uang/saldo ASLI di dompet/rekening saat ini untuk dicocokkan dengan catatan (misal "saldo asli tinggal 250rb", "uangku sekarang cuma 180k", "koreksi saldo jadi 300rb").
   - Isi "saldo_asli" dengan angka integer murni (misal 250000).
C. "tampilkan": Jika pengguna meminta melihat/menampilkan/melist rincian pengeluaran atau pemasukan (misal "pengeluaran kebutuhan", "pengeluaran luput", "list pemasukan", "pengeluaran makan bulan november", "semua pengeluaran hari ini").
   - Isi objek "filter":
     * "kelompok": salah satu dari "Kebutuhan", "Keinginan", "Pengeluaran Luput", "Simpanan", "Pemasukan", "SemuaPengeluaran", "Semua", atau null jika sudah spesifik di "kategori".
     * "kategori": salah satu kategori valid di atas jika pengguna meminta sub-kategori tertentu, atau null jika meminta satu kelompok penuh.
     * "bulan": angka 1-12 jika menyebut bulan tertentu (misal "november" -> 11, "bulan lalu" -> bulan sebelum ${hariIni}), atau null jika bulan berjalan.
     * "tahun": angka 4 digit jika disebut (atau tahun yang sesuai untuk "bulan lalu"), atau null.
     * "tanggal_mulai" & "tanggal_selesai": format "YYYY-MM-DD" HANYA jika pengguna meminta rentang hari spesifik (misal "hari ini", "kemarin", "minggu ini"); selain itu isi null.
D. "ringkasan": Jika pengguna hanya meminta total/rekap/saldo untuk bulan tertentu (misal "rekap november", "saldo bulan lalu"). Isi "bulan" dan "tahun" di "filter".
E. "lainnya": Jika pesan bukan keempatnya (misal sapaan "halo"). Isi "balasan" singkat.

WAJIB keluarkan HANYA JSON valid dengan struktur:
{
  "intent": "catat",
  "transaksi": [
    {
      "tanggal": "YYYY-MM-DD",
      "kelompok": "Pengeluaran Luput",
      "kategori": "Pengeluaran Luput",
      "item": "Pengeluaran lupa catat",
      "nominal": 25000
    }
  ],
  "saldo_asli": null,
  "filter": {
    "kelompok": null,
    "kategori": null,
    "bulan": null,
    "tahun": null,
    "tanggal_mulai": null,
    "tanggal_selesai": null
  },
  "balasan": ""
}`;

  const payload = JSON.stringify({
    system_instruction: { parts: [{ text: systemPrompt }] },
    contents: [{ role: "user", parts: [{ text: pesan }] }],
    generationConfig: {
      responseMimeType: "application/json",
      temperature: 0.1
    }
  });

  let lastError = "Tidak ada respons dari Gemini.";

  for (let m = 0; m < GEMINI_MODELS.length; m++) {
    const model = GEMINI_MODELS[m];
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent?key=${GEMINI_API_KEY}`;

    for (let attempt = 1; attempt <= 2; attempt++) {
      const response = UrlFetchApp.fetch(url, {
        method: "post",
        contentType: "application/json",
        muteHttpExceptions: true,
        payload: payload
      });

      const statusCode = response.getResponseCode();
      const body = JSON.parse(response.getContentText());

      if (statusCode === 200) {
        return JSON.parse(body.candidates[0].content.parts[0].text);
      }

      lastError = `Model ${model} (${statusCode}): ` + (body.error ? body.error.message : response.getContentText());
      if (statusCode === 503 || statusCode === 429) {
        Utilities.sleep(2000);
        continue;
      }
      if (statusCode === 404) break;
      throw new Error(lastError);
    }
  }

  throw new Error("Semua model sedang sibuk. " + lastError);
}

// === HELPER PARSING & RESPON AUTORESPONDER ===
function parsePayload_(e) {
  if (e && e.postData && e.postData.contents) {
    try {
      const json = JSON.parse(e.postData.contents);
      if (json.query && json.query.message) {
        return { message: json.query.message };
      }
      if (json.message) {
        return { message: json.message };
      }
    } catch (_) {}
  }
  return {
    message: (e && e.parameter && e.parameter.message) ? e.parameter.message : ""
  };
}

function buatRespon_(teks) {
  return ContentService
    .createTextOutput(JSON.stringify({ replies: [{ message: teks }] }))
    .setMimeType(ContentService.MimeType.JSON);
}