/**
 * =============================================================
 *  LESEHAN ASRI - ADMIN INTERNAL WEB APP
 *  Backend (Code.gs)
 * =============================================================
 *  Fungsi utama:
 *   - doGet()               -> render Index.html
 *   - getSheet_()           -> ambil/siapkan sheet "Data"
 *   - getNextOrderNumber()  -> generate nomor pesanan otomatis
 *   - saveOrder()           -> simpan pesanan ke Spreadsheet
 *   - getDashboardData()    -> hitung cash, bon, omzet, transaksi per tanggal
 *   - getServerTodayDate()  -> tanggal hari ini (timezone Asia/Jakarta)
 *   - getBonCustomers()     -> daftar customer bon + jumlah transaksi
 *   - getBonHistory()       -> riwayat transaksi bon per customer
 *   - getBonReportData()    -> data laporan piutang customer (seluruh transaksi)
 * =============================================================
 */

// SPREADSHEET_ID, ADMIN_USERNAME, dan ADMIN_PASSWORD TIDAK disimpan di kode ini
// (supaya kredensial tidak ikut ter-commit ke repository). Nilainya diambil dari
// Script Properties. Cara set: buka Apps Script editor -> ikon gerigi
// "Project Settings" -> bagian "Script Properties" -> tambahkan key berikut:
//   SPREADSHEET_ID    -> ID Spreadsheet database
//   ADMIN_USERNAME    -> username login admin
//   ADMIN_PASSWORD    -> password login admin
function getScriptProperty_(key) {
  const value = PropertiesService.getScriptProperties().getProperty(key);
  if (!value) {
    throw new Error(
      'Script Property "' + key + '" belum di-set. Buka Project Settings > ' +
      'Script Properties di Apps Script editor dan tambahkan key ini.'
    );
  }
  return value;
}

const SPREADSHEET_ID = getScriptProperty_('SPREADSHEET_ID');

// Nama sheet database (jangan diubah, sesuai konfigurasi awal)
const SHEET_NAME = "Data";

// Timezone acuan untuk semua perhitungan tanggal/dashboard
const TIMEZONE = "Asia/Jakarta";

// Header kolom sheet "Data" (urutan ini WAJIB sama dengan objek COL di bawah)
// "Keterangan" ditambahkan di PALING KANAN (append) -> kolom lama tidak bergeser.
const HEADERS = [
  "Timestamp",
  "No Pesanan",
  "Nama Menu",
  "Qty",
  "Harga",
  "Subtotal",
  "Pembayaran",
  "Nama Bon",
  "Pesanan Lainnya",
  "Total",
  "Status Bon",
  "Keterangan"
];

// Index kolom (0-based) supaya kode lebih mudah dibaca & tidak salah posisi
const COL = {
  TIMESTAMP: 0,
  NO_PESANAN: 1,
  NAMA_MENU: 2,
  QTY: 3,
  HARGA: 4,
  SUBTOTAL: 5,
  PEMBAYARAN: 6,
  NAMA_BON: 7,
  PESANAN_LAINNYA: 8,
  TOTAL: 9,
  STATUS_BON: 10,
  KETERANGAN: 11
};

// Panjang digit nomor urut pesanan (LSA-000001 => 6 digit)
const ORDER_NUMBER_DIGIT_LENGTH = 6;
const ORDER_PREFIX = "LSA-";

// Kredensial login admin internal (lihat Script Properties, catatan di atas)
const ADMIN_USERNAME = getScriptProperty_('ADMIN_USERNAME');
const ADMIN_PASSWORD = getScriptProperty_('ADMIN_PASSWORD');


/**
 * Memeriksa username & password yang dikirim dari halaman login.
 * @param {string} username
 * @param {string} password
 * @return {boolean} true jika kredensial cocok
 */
function checkLogin(username, password) {
  return username === ADMIN_USERNAME && password === ADMIN_PASSWORD;
}


/**
 * Entry point Web App. Merender Index.html ke browser.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Admin Internal - Lesehan Asri')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}


/**
 * Mengambil sheet "Data". Jika sheet belum ada, sheet akan dibuat.
 *
 * Penanganan header mengikuti 3 kondisi:
 *  1. Sheet benar-benar kosong -> tulis semua header dari HEADERS.
 *  2. Sheet baru punya header (belum ada baris data transaksi) -> aman
 *     untuk menyinkronkan ulang header jika HEADERS berubah/bertambah.
 *  3. Sheet SUDAH punya data transaksi -> header/kolom LAMA tidak pernah
 *     disentuh. Jika ada kolom baru di HEADERS yang di-append di kanan
 *     (misalnya "Keterangan") dan belum ada di sheet, HANYA header kolom
 *     baru itu yang ditambahkan di paling kanan. Baris data lama otomatis
 *     kosong di kolom baru ini (aman, tidak menimpa data apapun).
 *
 * @return {Sheet} sheet Data yang siap dipakai
 */
function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = ss.getSheetByName(SHEET_NAME);

  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  if (sheet.getLastRow() === 0) {
    // Sheet benar-benar kosong -> tulis semua header dari awal
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
  } else if (sheet.getLastRow() === 1) {
    // Sheet baru punya header (belum ada data transaksi) -> aman untuk
    // menyinkronkan ulang header jika ada kolom baru yang ditambahkan.
    const currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const headerMatches = currentHeader.length === HEADERS.length &&
      HEADERS.every(function (h, i) { return currentHeader[i] === h; });
    if (!headerMatches) {
      sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
      sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight("bold");
    }
  } else {
    // SUDAH ADA data transaksi -> JANGAN sentuh header/kolom lama sama sekali.
    // Kalau ada kolom baru di HEADERS (di-append di kanan, misal "Keterangan")
    // yang belum ada di sheet, tambahkan HANYA header kolom barunya saja
    // di kolom paling kanan. Baris data lama otomatis kosong di kolom baru
    // ini (aman, tidak menimpa apapun).
    const currentLastCol = sheet.getLastColumn();
    if (currentLastCol < HEADERS.length) {
      const missingHeaders = HEADERS.slice(currentLastCol);
      sheet.getRange(1, currentLastCol + 1, 1, missingHeaders.length).setValues([missingHeaders]);
      sheet.getRange(1, currentLastCol + 1, 1, missingHeaders.length).setFontWeight("bold");
    }
  }

  return sheet;
}


/**
 * Menghasilkan nomor pesanan berikutnya berdasarkan nomor terakhir
 * yang tercatat di kolom "No Pesanan" pada sheet Data.
 * Format: LSA-000001, LSA-000002, dst.
 * @return {string} nomor pesanan baru
 */
function getNextOrderNumber() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  // Jika belum ada data (hanya header), mulai dari nomor 1
  if (lastRow < 2) {
    return ORDER_PREFIX + "1".padStart(ORDER_NUMBER_DIGIT_LENGTH, "0");
  }

  // Ambil seluruh kolom "No Pesanan"
  const noPesananValues = sheet.getRange(2, COL.NO_PESANAN + 1, lastRow - 1, 1).getValues();

  let maxNumber = 0;
  noPesananValues.forEach(function (row) {
    const value = row[0];
    if (value) {
      const match = String(value).match(/(\d+)$/);
      if (match) {
        const num = parseInt(match[1], 10);
        if (num > maxNumber) {
          maxNumber = num;
        }
      }
    }
  });

  const nextNumber = maxNumber + 1;
  return ORDER_PREFIX + String(nextNumber).padStart(ORDER_NUMBER_DIGIT_LENGTH, "0");
}


/**
 * Menggabungkan tanggal pesanan (dipilih admin di form) dengan JAM SAAT INI
 * (Asia/Jakarta) untuk dijadikan Timestamp transaksi.
 *
 * Contoh: Tanggal Pesanan = 02/07/2026, jam sekarang = 19:35:10
 *         -> Timestamp tersimpan = 02/07/2026 19:35:10
 *
 * Jika tanggalPesananStr kosong/tidak dikirim, kembalikan waktu sekarang
 * apa adanya (perilaku lama, tetap dipertahankan sebagai fallback aman).
 *
 * @param {string} tanggalPesananStr tanggal format "yyyy-MM-dd"
 * @return {Date} objek Date gabungan tanggal pesanan + jam sekarang
 */
function buildOrderTimestamp_(tanggalPesananStr) {
  const now = new Date();

  if (!tanggalPesananStr) {
    return now;
  }

  const jamSekarang = Utilities.formatDate(now, TIMEZONE, "HH:mm:ss");
  const combinedStr = tanggalPesananStr + " " + jamSekarang;

  return Utilities.parseDate(combinedStr, TIMEZONE, "yyyy-MM-dd HH:mm:ss");
}


/**
 * Menyimpan pesanan baru ke sheet Data.
 * Satu pesanan bisa terdiri dari beberapa baris (satu baris per menu).
 * Jika hanya mengisi "Pesanan Lainnya" tanpa memilih menu, tetap disimpan
 * sebagai satu baris dengan Nama Menu = "-".
 *
 * Kolom "Keterangan" (Keterangan/Keperluan) hanya berlaku untuk pembayaran
 * Bon. Untuk Cash, kolom ini SELALU dikosongkan di server -- meskipun
 * frontend secara normal tidak mengirim nilai untuk Cash, validasi ini
 * dijaga dua kali di sini sebagai proteksi.
 *
 * @param {Object} payload {
 *   items: [{ nama: string, harga: number, qty: number }, ...],
 *   payment: "Cash" | "Bon",
 *   namaBon: string,          // Nama Customer. Wajib jika Bon, opsional jika Cash
 *                             // (kosong -> otomatis diisi "Customer")
 *   otherOrder: string,
 *   tanggalPesanan: string,   // format "yyyy-MM-dd", dari Date Picker "Tanggal Pesanan"
 *   keterangan: string        // Keterangan/Keperluan, HANYA disimpan jika payment === "Bon"
 * }
 * @return {Object} { success: boolean, orderNumber?: string, message?: string }
 */
function saveOrder(payload) {
  try {
    if (!payload || !payload.payment) {
      throw new Error("Data pesanan tidak lengkap.");
    }

    const items = Array.isArray(payload.items) ? payload.items : [];
    const payment = payload.payment;
    const otherOrder = (payload.otherOrder || "").toString().trim();
    let namaCustomer = (payload.namaBon || "").toString().trim();
    const keteranganRaw = (payload.keterangan || "").toString().trim();

    // Validasi minimal di server (selain validasi di sisi client)
    if (items.length === 0 && !otherOrder) {
      throw new Error("Tidak ada menu dipilih dan Pesanan Lainnya kosong.");
    }

    if (payment === "Bon") {
      // Bon -> Nama Customer WAJIB diisi
      if (!namaCustomer) {
        throw new Error("Nama Customer wajib diisi untuk pembayaran Bon.");
      }
    } else {
      // Cash -> Nama Customer OPSIONAL, kosong -> default "Customer"
      if (!namaCustomer) {
        namaCustomer = "Customer";
      }
    }

    const sheet = getSheet_();
    const orderNumber = getNextOrderNumber();
    const timestamp = buildOrderTimestamp_(payload.tanggalPesanan);
    const statusBon = payment === "Bon" ? "Belum Lunas" : "-";
    // Keterangan/Keperluan hanya berlaku untuk Bon; Cash selalu dikosongkan
    // walaupun frontend mengirim nilai (proteksi ganda di server).
    const keterangan = payment === "Bon" ? keteranganRaw : "";

    // Hitung total keseluruhan pesanan (grand total)
    let grandTotal = 0;
    items.forEach(function (item) {
      const qty = Number(item.qty) || 0;
      const harga = Number(item.harga) || 0;
      grandTotal += qty * harga;
    });

    const rowsToInsert = [];

    if (items.length > 0) {
      items.forEach(function (item) {
        const qty = Number(item.qty) || 0;
        const harga = Number(item.harga) || 0;
        const subtotal = qty * harga;

        const row = [];
        row[COL.TIMESTAMP] = timestamp;
        row[COL.NO_PESANAN] = orderNumber;
        row[COL.NAMA_MENU] = item.nama;
        row[COL.QTY] = qty;
        row[COL.HARGA] = harga;
        row[COL.SUBTOTAL] = subtotal;
        row[COL.PEMBAYARAN] = payment;
        row[COL.NAMA_BON] = namaCustomer; // "Customer" default jika Cash & kosong
        row[COL.PESANAN_LAINNYA] = ""; // diisi belakangan di baris terakhir jika ada
        row[COL.TOTAL] = grandTotal;
        row[COL.STATUS_BON] = statusBon;
        row[COL.KETERANGAN] = keterangan;
        rowsToInsert.push(row);
      });

      // Jika ada catatan "Pesanan Lainnya", taruh di baris terakhir supaya
      // tidak membuat baris menu ekstra yang tidak perlu
      if (otherOrder) {
        rowsToInsert[rowsToInsert.length - 1][COL.PESANAN_LAINNYA] = otherOrder;
      }
    } else {
      // Hanya "Pesanan Lainnya" tanpa menu apapun
      const row = [];
      row[COL.TIMESTAMP] = timestamp;
      row[COL.NO_PESANAN] = orderNumber;
      row[COL.NAMA_MENU] = "-";
      row[COL.QTY] = 0;
      row[COL.HARGA] = 0;
      row[COL.SUBTOTAL] = 0;
      row[COL.PEMBAYARAN] = payment;
      row[COL.NAMA_BON] = namaCustomer;
      row[COL.PESANAN_LAINNYA] = otherOrder;
      row[COL.TOTAL] = 0;
      row[COL.STATUS_BON] = statusBon;
      row[COL.KETERANGAN] = keterangan;
      rowsToInsert.push(row);
    }

    // Tulis semua baris sekaligus (lebih efisien daripada appendRow berulang)
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, rowsToInsert.length, HEADERS.length).setValues(rowsToInsert);

    return { success: true, orderNumber: orderNumber };

  } catch (err) {
    return { success: false, message: err.message };
  }
}


/**
 * Mengembalikan tanggal hari ini menurut timezone Asia/Jakarta.
 * Dipakai frontend untuk mengisi nilai default date picker dashboard
 * supaya konsisten dengan perhitungan di server (bukan timezone browser).
 * @return {string} tanggal format "yyyy-MM-dd"
 */
function getServerTodayDate() {
  return Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
}


/**
 * Menghitung data dashboard (Cash, Bon, Omzet, Jumlah Transaksi) untuk
 * SATU TANGGAL tertentu. Perhitungan berbasis "No Pesanan" (bukan per
 * baris) agar tidak terjadi double counting pada pesanan dengan banyak
 * item menu. Timezone acuan: Asia/Jakarta.
 *
 * @param {string} [dateStr] tanggal format "yyyy-MM-dd". Jika kosong,
 *   otomatis memakai tanggal hari ini.
 * @return {Object} { cash: number, bon: number, omzet: number, transaksi: number }
 */
function getDashboardData(dateStr) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  const result = { cash: 0, bon: 0, omzet: 0, transaksi: 0 };

  if (lastRow < 2) {
    return result;
  }

  const targetDateStr = dateStr || Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
  const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  // Kumpulkan pesanan unik (berdasarkan No Pesanan) pada tanggal target
  const uniqueOrders = {}; // { noPesanan: { payment, total } }

  data.forEach(function (row) {
    const timestamp = row[COL.TIMESTAMP];
    const noPesanan = row[COL.NO_PESANAN];
    const payment = row[COL.PEMBAYARAN];
    const total = Number(row[COL.TOTAL]) || 0;

    if (!timestamp || !noPesanan) return;

    const rowDateStr = Utilities.formatDate(new Date(timestamp), TIMEZONE, "yyyy-MM-dd");
    if (rowDateStr !== targetDateStr) return;

    // Ambil data dari baris pertama tiap No Pesanan saja (total sudah sama di semua baris)
    if (!uniqueOrders[noPesanan]) {
      uniqueOrders[noPesanan] = { payment: payment, total: total };
    }
  });

  Object.keys(uniqueOrders).forEach(function (key) {
    const order = uniqueOrders[key];
    result.transaksi += 1;
    result.omzet += order.total;

    if (order.payment === "Cash") {
      result.cash += order.total;
    } else if (order.payment === "Bon") {
      result.bon += order.total;
    }
  });

  return result;
}


/**
 * Mengambil daftar customer yang MASIH memiliki transaksi Bon Belum Lunas,
 * beserta jumlah transaksi belum lunas tersebut (dihitung per No Pesanan
 * unik, bukan per baris menu). Diurutkan dari jumlah terbanyak.
 *
 * Customer yang seluruh transaksinya sudah Lunas otomatis tidak muncul.
 * Juga dipakai sebagai sumber data autocomplete "Nama Customer Bon".
 *
 * @return {Array<Object>} [{ nama: string, jumlah: number }, ...]
 */
function getBonCustomers() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  // { namaBon: { noPesanan1: statusBon, noPesanan2: statusBon, ... } }
  const ordersByName = {};

  data.forEach(function (row) {
    const payment = row[COL.PEMBAYARAN];
    const namaBon = (row[COL.NAMA_BON] || "").toString().trim();
    const noPesanan = row[COL.NO_PESANAN];
    const statusBon = row[COL.STATUS_BON];

    if (payment !== "Bon" || !namaBon || !noPesanan) return;

    if (!ordersByName[namaBon]) {
      ordersByName[namaBon] = {};
    }
    // Semua baris dalam satu No Pesanan punya status yang sama,
    // jadi cukup simpan status dari baris pertama yang ditemukan.
    if (!(noPesanan in ordersByName[namaBon])) {
      ordersByName[namaBon][noPesanan] = statusBon;
    }
  });

  const result = [];
  Object.keys(ordersByName).forEach(function (nama) {
    const orders = ordersByName[nama];
    const belumLunasCount = Object.keys(orders).filter(function (noPesanan) {
      return orders[noPesanan] === "Belum Lunas";
    }).length;

    // Hanya tampilkan customer yang masih punya transaksi Belum Lunas
    if (belumLunasCount > 0) {
      result.push({ nama: nama, jumlah: belumLunasCount });
    }
  });

  // Urutkan dari jumlah transaksi terbanyak
  result.sort(function (a, b) { return b.jumlah - a.jumlah; });

  return result;
}


/**
 * Mengambil riwayat transaksi Bon milik satu customer tertentu.
 * Satu baris hasil = satu pesanan (No Pesanan unik), bukan per item menu.
 * Dipakai untuk modal Riwayat Bon (dengan tombol Lunasi).
 *
 * @param {string} namaBon nama customer bon yang dicari
 * @return {Array<Object>} [{ tanggal, noPesanan, total, status }, ...]
 *   diurutkan dari transaksi terbaru ke terlama.
 */
function getBonHistory(namaBon) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2 || !namaBon) {
    return [];
  }

  const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  const targetName = namaBon.toString().trim();

  // { noPesanan: { tanggal, noPesanan, total, status, timestamp } }
  const uniqueOrders = {};

  data.forEach(function (row) {
    const payment = row[COL.PEMBAYARAN];
    const rowNamaBon = (row[COL.NAMA_BON] || "").toString().trim();
    const noPesanan = row[COL.NO_PESANAN];
    const timestamp = row[COL.TIMESTAMP];

    if (payment !== "Bon" || rowNamaBon !== targetName || !noPesanan) return;

    if (!uniqueOrders[noPesanan]) {
      uniqueOrders[noPesanan] = {
        tanggal: Utilities.formatDate(new Date(timestamp), TIMEZONE, "dd/MM/yyyy HH:mm"),
        noPesanan: noPesanan,
        total: Number(row[COL.TOTAL]) || 0,
        status: row[COL.STATUS_BON] || "Belum Lunas",
        _timestamp: new Date(timestamp).getTime()
      };
    }
  });

  const result = Object.keys(uniqueOrders).map(function (key) { return uniqueOrders[key]; });

  // Urutkan dari transaksi terbaru ke terlama
  result.sort(function (a, b) { return b._timestamp - a._timestamp; });

  // Buang field internal _timestamp sebelum dikirim ke frontend
  result.forEach(function (item) { delete item._timestamp; });

  return result;
}


/**
 * Mengambil data LAPORAN PIUTANG untuk satu customer bon.
 * Berisi SELURUH transaksi bon customer sejak awal penginputan
 * (TIDAK mengikuti filter tanggal Dashboard), diurutkan dari
 * transaksi PALING LAMA ke paling baru (sesuai kebutuhan laporan).
 * Menyertakan Keterangan/Keperluan tiap transaksi.
 *
 * Berbeda dengan getBonHistory() yang urut terbaru->terlama dan
 * dipakai untuk modal riwayat. Fungsi ini khusus untuk cetak laporan
 * dan sekaligus menghitung ringkasan (jumlah transaksi, total piutang,
 * status keseluruhan).
 *
 * @param {string} namaBon nama customer bon yang dicari
 * @return {Object} {
 *   nama: string,
 *   transaksi: [{ tanggal, noPesanan, keterangan, total, status }, ...], // urut terlama->terbaru
 *   jumlahTransaksi: number,
 *   totalPiutang: number,
 *   statusKeseluruhan: "Lunas" | "Belum Lunas"
 * }
 */
function getBonReportData(namaBon) {
  const result = {
    nama: (namaBon || "").toString().trim(),
    transaksi: [],
    jumlahTransaksi: 0,
    totalPiutang: 0,
    statusKeseluruhan: "Lunas"
  };

  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2 || !result.nama) {
    return result;
  }

  const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  // { noPesanan: { tanggal, noPesanan, keterangan, total, status, _timestamp } }
  const uniqueOrders = {};

  data.forEach(function (row) {
    const payment = row[COL.PEMBAYARAN];
    const rowNamaBon = (row[COL.NAMA_BON] || "").toString().trim();
    const noPesanan = row[COL.NO_PESANAN];
    const timestamp = row[COL.TIMESTAMP];

    if (payment !== "Bon" || rowNamaBon !== result.nama || !noPesanan) return;

    if (!uniqueOrders[noPesanan]) {
      uniqueOrders[noPesanan] = {
        tanggal: Utilities.formatDate(new Date(timestamp), TIMEZONE, "dd/MM/yyyy HH:mm"),
        noPesanan: noPesanan,
        keterangan: (row[COL.KETERANGAN] || "").toString(),
        total: Number(row[COL.TOTAL]) || 0,
        status: row[COL.STATUS_BON] || "Belum Lunas",
        _timestamp: new Date(timestamp).getTime()
      };
    }
  });

  const list = Object.keys(uniqueOrders).map(function (key) { return uniqueOrders[key]; });

  // Urutkan dari transaksi PALING LAMA ke paling baru
  list.sort(function (a, b) { return a._timestamp - b._timestamp; });

  let adaBelumLunas = false;

  list.forEach(function (item) {
    result.totalPiutang += item.total;
    if (item.status !== "Lunas") {
      adaBelumLunas = true;
    }
    delete item._timestamp; // buang field internal sebelum dikirim ke frontend
  });

  result.transaksi = list;
  result.jumlahTransaksi = list.length;
  result.statusKeseluruhan = adaBelumLunas ? "Belum Lunas" : "Lunas";

  return result;
}


/**
 * Mengambil daftar transaksi (per No Pesanan unik) untuk SATU metode
 * pembayaran ("Cash" atau "Bon") pada SATU tanggal tertentu.
 * Dipakai untuk modal "Daftar Transaksi Cash" / "Daftar Transaksi Bon"
 * saat card dashboard yang bersangkutan diklik. Untuk mode "Bon",
 * Keterangan/Keperluan ikut disertakan.
 *
 * @param {string} payment "Cash" atau "Bon"
 * @param {string} [dateStr] tanggal format "yyyy-MM-dd", default hari ini
 * @return {Array<Object>} [{ noPesanan, namaCustomer, keterangan, total, status }, ...]
 *   diurutkan dari transaksi terbaru ke terlama.
 */
function getTransactionsByPaymentAndDate(payment, dateStr) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const targetDateStr = dateStr || Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd");
  const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();

  // { noPesanan: { noPesanan, namaCustomer, keterangan, total, status, _timestamp } }
  const uniqueOrders = {};

  data.forEach(function (row) {
    const timestamp = row[COL.TIMESTAMP];
    const noPesanan = row[COL.NO_PESANAN];
    const rowPayment = row[COL.PEMBAYARAN];

    if (!timestamp || !noPesanan || rowPayment !== payment) return;

    const rowDateStr = Utilities.formatDate(new Date(timestamp), TIMEZONE, "yyyy-MM-dd");
    if (rowDateStr !== targetDateStr) return;

    if (!uniqueOrders[noPesanan]) {
      uniqueOrders[noPesanan] = {
        noPesanan: noPesanan,
        namaCustomer: (row[COL.NAMA_BON] || "Customer").toString(),
        keterangan: (row[COL.KETERANGAN] || "").toString(),
        total: Number(row[COL.TOTAL]) || 0,
        status: row[COL.STATUS_BON] || "-",
        _timestamp: new Date(timestamp).getTime()
      };
    }
  });

  const result = Object.keys(uniqueOrders).map(function (key) { return uniqueOrders[key]; });

  // Urutkan dari transaksi terbaru ke terlama
  result.sort(function (a, b) { return b._timestamp - a._timestamp; });
  result.forEach(function (item) { delete item._timestamp; });

  return result;
}


/**
 * Mengambil daftar nama customer unik yang pernah tercatat (Cash maupun
 * Bon) untuk sumber autocomplete field "Nama Customer" di form pesanan.
 * Nilai default "Customer" (placeholder Cash kosong) sengaja tidak
 * disertakan karena bukan nama yang benar-benar spesifik.
 *
 * @return {Array<string>} daftar nama, urut abjad
 */
function getCustomerNameSuggestions() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();

  if (lastRow < 2) {
    return [];
  }

  const data = sheet.getRange(2, COL.NAMA_BON + 1, lastRow - 1, 1).getValues();
  const uniqueNames = {};

  data.forEach(function (row) {
    const nama = (row[0] || "").toString().trim();
    if (nama && nama !== "Customer") {
      uniqueNames[nama] = true;
    }
  });

  return Object.keys(uniqueNames).sort();
}


/**
 * Menandai SEMUA baris milik satu No Pesanan sebagai "Lunas".
 * Mengedit baris yang sudah ada di sheet Data, TIDAK membuat baris baru.
 *
 * @param {string} noPesanan nomor pesanan yang ingin dilunasi (misal "LSA-000021")
 * @return {Object} { success: boolean, message?: string }
 */
function markBonAsLunas(noPesanan) {
  try {
    if (!noPesanan) {
      throw new Error("Nomor pesanan tidak valid.");
    }

    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();

    if (lastRow < 2) {
      throw new Error("Data pesanan tidak ditemukan.");
    }

    const data = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
    let updatedCount = 0;

    for (let i = 0; i < data.length; i++) {
      if (data[i][COL.NO_PESANAN] === noPesanan) {
        const sheetRowIndex = i + 2; // +2 = offset baris header (1) + index array 0-based
        sheet.getRange(sheetRowIndex, COL.STATUS_BON + 1).setValue("Lunas");
        updatedCount++;
      }
    }

    if (updatedCount === 0) {
      throw new Error("Nomor pesanan " + noPesanan + " tidak ditemukan.");
    }

    return { success: true };

  } catch (err) {
    return { success: false, message: err.message };
  }
}
