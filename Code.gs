/**
 * =========================================================================
 * LISTRIK KITA - POS BACKEND V2 (Google Apps Script)
 * =========================================================================
 * Fitur Tambahan:
 * 1. Manajemen Produk (Tambah, Edit, Hapus)
 * 2. Ambil Riwayat Transaksi & Ringkasan Omzet
 * 3. Dukungan Multi Metode Pembayaran, Diskon, dan Nama Pelanggan
 * 4. Proteksi Keamanan Token / PIN Toko
 * =========================================================================
 */

// =========================================================================
// KEAMANAN TOKO: Token / PIN Rahasia
// Ubah PIN ini sesuka Anda. Hanya aplikasi kasir yang memiliki PIN ini
// yang dapat melihat data produk, omzet, dan melakukan transaksi.
// =========================================================================
const SECURITY_TOKEN = "LK-LISTRIK-KITA-2026";

function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Setup Sheet Produk
  let sheetProduk = ss.getSheetByName("Produk");
  if (!sheetProduk) {
    sheetProduk = ss.insertSheet("Produk");
    sheetProduk.appendRow(["ID", "Nama", "Kategori", "Harga", "Stok", "Satuan", "HargaModal", "Foto"]);
    sheetProduk.appendRow(["P001", "Lampu LED Philips 10W Putih", "Lampu", 35000, 50, "pcs", 27000, ""]);
    sheetProduk.appendRow(["P002", "Stop Kontak Broco 4L + Kabel 3M", "Kabel & Stopkontak", 65000, 20, "pcs", 50000, ""]);
    sheetProduk.appendRow(["P003", "Kabel NYM Eterna 2x1.5mm (Meter)", "Kabel & Stopkontak", 12000, 100, "meter", 9500, ""]);
    sheetProduk.appendRow(["P004", "MCB Schneider 10A 1 Phase", "MCB & Box", 55000, 15, "pcs", 42000, ""]);
    sheetProduk.appendRow(["P005", "Saklar Ganda Panasonic Seri WESJ", "Saklar", 38000, 30, "pcs", 29000, ""]);
    sheetProduk.appendRow(["P006", "Isolasi Listrik Unibell Hitam", "Aksesoris", 7000, 80, "roll", 4500, ""]);
    sheetProduk.appendRow(["P007", "Fitting Lampu Plafon Broco Standard", "Lampu", 15000, 45, "pcs", 10000, ""]);
    sheetProduk.appendRow(["P008", "Tespen Listrik Obeng Bolak Balik", "Alat & Tool", 18000, 25, "pcs", 12000, ""]);
  } else {
    // Tambah header Foto otomatis jika belum ada di kolom 8
    const lastCol = sheetProduk.getLastColumn();
    if (lastCol < 8) {
      sheetProduk.getRange(1, 8).setValue("Foto");
    }
  }

  // 2. Setup Sheet Transaksi
  let sheetTransaksi = ss.getSheetByName("Transaksi");
  if (!sheetTransaksi) {
    sheetTransaksi = ss.insertSheet("Transaksi");
    sheetTransaksi.appendRow([
      "ID Transaksi", 
      "Waktu", 
      "Pelanggan", 
      "Detail Item", 
      "Subtotal",
      "Diskon",
      "Total Akhir", 
      "Bayar", 
      "Kembalian", 
      "Metode Pembayaran",
      "RawItemsJSON"
    ]);
  }

  // 3. Setup Sheet Retur & Garansi
  let sheetRetur = ss.getSheetByName("Retur");
  if (!sheetRetur) {
    sheetRetur = ss.insertSheet("Retur");
    sheetRetur.appendRow([
      "ID Retur", 
      "Waktu", 
      "No Invoice", 
      "Pelanggan", 
      "Kode Produk", 
      "Nama Produk", 
      "Qty", 
      "Tipe Retur", 
      "Alasan / Kerusakan", 
      "Nominal Refund", 
      "Status"
    ]);
  }

  // 4. Setup Sheet RAB (Rencana Anggaran Biaya)
  let sheetRab = ss.getSheetByName("RAB");
  if (!sheetRab) {
    sheetRab = ss.insertSheet("RAB");
    sheetRab.appendRow([
      "ID RAB", 
      "Tanggal", 
      "Pelanggan", 
      "Kontak", 
      "Proyek", 
      "Masa Berlaku (Hari)", 
      "Catatan", 
      "Total", 
      "Status", 
      "Revisi", 
      "RawItemsJSON",
      "UpdatedAt"
    ]);
  }

  // 5. Setup Sheet Pembelian (Faktur Pembelian & Buku Hutang Supplier)
  let sheetPembelian = ss.getSheetByName("Pembelian");
  if (!sheetPembelian) {
    sheetPembelian = ss.insertSheet("Pembelian");
    sheetPembelian.appendRow([
      "No Pembelian", 
      "Tanggal", 
      "No Faktur Supplier", 
      "Nama Supplier", 
      "Kontak Sales", 
      "Total Tagihan", 
      "Status Bayar", 
      "Jatuh Tempo", 
      "Sudah Dibayar", 
      "Sisa Hutang", 
      "Items JSON", 
      "Catatan", 
      "UpdatedAt"
    ]);
    sheetPembelian.getRange(1, 1, 1, 13).setFontWeight("bold").setBackground("#dcfce7");
  }
}

/**
 * doGet() - Menangani:
 * - ?action=products (default: daftar produk & stok)
 * - ?action=transactions (daftar riwayat transaksi)
 * - ?action=returns (daftar riwayat retur & klaim garansi)
 * - ?action=rabs (daftar riwayat penawaran RAB)
 * - ?action=purchases (daftar faktur pembelian & hutang supplier)
 */
function doGet(e) {
  try {
    const token = (e && e.parameter && e.parameter.token) || "";
    if (SECURITY_TOKEN && token !== SECURITY_TOKEN) {
      return createJsonResponse({
        status: "error",
        message: "Akses ditolak: PIN / Token keamanan toko tidak valid."
      });
    }

    const action = (e && e.parameter && e.parameter.action) || "products";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "transactions") {
      return getTransactionsData(ss);
    } else if (action === "returns") {
      return getReturnsData(ss);
    } else if (action === "rabs") {
      return getRabsData(ss);
    } else if (action === "purchases") {
      return getPurchasesData(ss);
    }

    // Default: Ambil data produk
    const sheetProduk = ss.getSheetByName("Produk");
    if (!sheetProduk) {
      return createJsonResponse({
        status: "error",
        message: "Sheet 'Produk' tidak ditemukan. Jalankan setupDatabase() terlebih dahulu."
      });
    }

    const data = sheetProduk.getDataRange().getValues();
    const products = [];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row[0]) continue;
      products.push({
        id: String(row[0]).trim(),
        nama: String(row[1] || "").trim(),
        kategori: String(row[2] || "Lainnya").trim(),
        harga: Number(row[3]) || 0,
        stok: Number(row[4]) || 0,
        satuan: String(row[5] || "pcs").trim(),
        hargaModal: Number(row[6]) || 0,
        foto: String(row[7] || "").trim()
      });
    }

    return createJsonResponse({
      status: "success",
      count: products.length,
      data: products
    });
  } catch (err) {
    return createJsonResponse({ status: "error", message: err.toString() });
  }
}

/**
 * Mengambil maksimal 100 transaksi terakhir & ringkasan omzet (Optimized O(1) Read)
 */
function getTransactionsData(ss) {
  const sheetTransaksi = ss.getSheetByName("Transaksi");
  if (!sheetTransaksi) {
    return createJsonResponse({ status: "success", data: [], summary: { totalOmzet: 0, count: 0 } });
  }

  const lastRow = sheetTransaksi.getLastRow();
  if (lastRow <= 1) {
    return createJsonResponse({ status: "success", data: [], summary: { totalOmzet: 0, count: 0 } });
  }

  // Cukup ambil maksimal 100 baris terakhir, tidak membaca seluruh sheet
  const numRows = Math.min(lastRow - 1, 100);
  const startRow = lastRow - numRows + 1;
  const values = sheetTransaksi.getRange(startRow, 1, numRows, 11).getValues();

  const transactions = [];
  let totalOmzet = 0;

  // Baca dari baris paling baru ke baris lama
  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    if (!row[0]) continue;

    const totalAkhir = Number(row[6]) || 0;
    const metode = String(row[9] || "Tunai");
    const isVoid = metode.indexOf("[DIBATALKAN]") !== -1 || metode.indexOf("[VOID]") !== -1;
    if (!isVoid) {
      totalOmzet += totalAkhir;
    }

    let itemsParsed = [];
    if (row[10]) {
      try {
        itemsParsed = JSON.parse(row[10]);
      } catch (e) {}
    }

    transactions.push({
      transactionId: String(row[0]),
      waktu: String(row[1]),
      pelanggan: String(row[2] || "Umum"),
      detailItem: String(row[3]),
      subtotal: Number(row[4]) || 0,
      diskon: Number(row[5]) || 0,
      total: totalAkhir,
      bayar: Number(row[7]) || 0,
      kembalian: Number(row[8]) || 0,
      metode: metode,
      items: itemsParsed,
      isVoid: isVoid,
      status: isVoid ? "DIBATALKAN" : "SELESAI"
    });
  }

  return createJsonResponse({
    status: "success",
    count: transactions.length,
    data: transactions,
    summary: {
      totalOmzet: totalOmzet,
      count: transactions.length
    }
  });
}

/**
 * getReturnsData() - Mengambil riwayat retur & klaim garansi
 */
function getReturnsData(ss) {
  const sheetRetur = ss.getSheetByName("Retur");
  if (!sheetRetur) {
    return createJsonResponse({ status: "success", data: [] });
  }

  const lastRow = sheetRetur.getLastRow();
  if (lastRow <= 1) {
    return createJsonResponse({ status: "success", data: [] });
  }

  const numRows = Math.min(lastRow - 1, 100);
  const startRow = lastRow - numRows + 1;
  const values = sheetRetur.getRange(startRow, 1, numRows, 11).getValues();

  const returns = [];
  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    if (!row[0]) continue;
    returns.push({
      id: String(row[0]),
      waktu: String(row[1]),
      transactionId: String(row[2]),
      customer: String(row[3] || "Umum"),
      productId: String(row[4] || ""),
      productName: String(row[5] || ""),
      qty: Number(row[6]) || 1,
      type: String(row[7] || "").includes("Garansi") ? "garansi" : "refund",
      reason: String(row[8] || "-"),
      refundAmount: Number(row[9]) || 0,
      status: String(row[10] || "Selesai")
    });
  }

  return createJsonResponse({ status: "success", data: returns });
}

/**
 * doPost() - Menangani:
 * - action: 'checkout' (default) -> Catat transaksi & potong stok
 * - action: 'save_product' -> Tambah / Update produk
 * - action: 'delete_product' -> Hapus produk
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  const hasLock = lock.tryLock(15000);
  if (!hasLock) {
    return createJsonResponse({ status: "error", message: "Server sedang sibuk, ulangi dalam beberapa detik." });
  }

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return createJsonResponse({ status: "error", message: "Payload request kosong." });
    }

    const postData = JSON.parse(e.postData.contents);
    const token = (postData && postData.token) || (e.parameter && e.parameter.token) || "";
    if (SECURITY_TOKEN && token !== SECURITY_TOKEN) {
      return createJsonResponse({
        status: "error",
        message: "Akses ditolak: PIN / Token keamanan toko tidak valid."
      });
    }

    const action = postData.action || "checkout";
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    if (action === "save_product") {
      return handleSaveProduct(ss, postData);
    } else if (action === "restock_product") {
      return handleRestockProduct(ss, postData);
    } else if (action === "delete_product") {
      return handleDeleteProduct(ss, postData);
    } else if (action === "restore_product") {
      return handleRestoreProduct(ss, postData);
    } else if (action === "pay_debt") {
      return handlePayDebt(ss, postData);
    } else if (action === "return_product") {
      return handleReturnProduct(ss, postData);
    } else if (action === "resolve_claim") {
      return handleResolveClaim(ss, postData);
    } else if (action === "save_rab") {
      return handleSaveRab(ss, postData);
    } else if (action === "delete_rab") {
      return handleDeleteRab(ss, postData);
    } else if (action === "void_transaction") {
      return handleVoidTransaction(ss, postData);
    } else if (action === "save_purchase") {
      return handleSavePurchase(ss, postData);
    } else if (action === "pay_supplier_debt") {
      return handlePaySupplierDebt(ss, postData);
    } else if (action === "delete_purchase") {
      return handleDeletePurchase(ss, postData);
    } else {
      return handleCheckout(ss, postData);
    }
  } catch (err) {
    return createJsonResponse({ status: "error", message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Handle Checkout Transaksi (Optimized Batch Update)
 */
function handleCheckout(ss, data) {
  const {
    transactionId,
    items,
    subtotal,
    diskon,
    total,
    bayar,
    kembalian,
    metodePembayaran,
    namaPelanggan
  } = data;

  if (!items || !items.length) {
    return createJsonResponse({ status: "error", message: "Keranjang belanja kosong." });
  }

  const sheetTransaksi = ss.getSheetByName("Transaksi");
  const sheetProduk = ss.getSheetByName("Produk");
  if (!sheetTransaksi || !sheetProduk) {
    throw new Error("Sheet Transaksi atau Produk belum disiapkan.");
  }

  const now = new Date();
  const timestampStr = Utilities.formatDate(now, Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
  const invoiceId = transactionId || ("TRX-" + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMdd-HHmmss"));
  const summaryItems = items.map(it => `${it.nama} (${it.qty}x @${it.harga}) = Rp${it.qty * it.harga}`).join("\n");

  // 1. Simpan ke sheet Transaksi
  sheetTransaksi.appendRow([
    invoiceId,
    timestampStr,
    namaPelanggan || "Umum",
    summaryItems,
    Number(subtotal) || Number(total) || 0,
    Number(diskon) || 0,
    Number(total) || 0,
    Number(bayar) || 0,
    Number(kembalian) || 0,
    metodePembayaran || "Tunai",
    JSON.stringify(items)
  ]);

  // 2. Potong stok otomatis di sheet Produk dengan 1 kali Batch Write (sangat cepat)
  const lastProdRow = sheetProduk.getLastRow();
  if (lastProdRow > 1) {
    const numProdRows = lastProdRow - 1;
    // Ambil kolom ID (kolom 1) dan Stok (kolom 5)
    const idList = sheetProduk.getRange(2, 1, numProdRows, 1).getValues();
    const stockRange = sheetProduk.getRange(2, 5, numProdRows, 1);
    const stockValues = stockRange.getValues();

    const idMap = {};
    for (let r = 0; r < idList.length; r++) {
      const pid = String(idList[r][0]).trim();
      if (pid) idMap[pid] = r;
    }

    let hasStockChange = false;
    for (const item of items) {
      const rowIdx = idMap[String(item.id).trim()];
      if (rowIdx !== undefined) {
        const curStok = Number(stockValues[rowIdx][0]) || 0;
        stockValues[rowIdx][0] = Math.max(0, curStok - (Number(item.qty) || 0));
        hasStockChange = true;
      }
    }

    // Tulis kembali seluruh stok sekaligus hanya dengan 1 panggilan API
    if (hasStockChange) {
      stockRange.setValues(stockValues);
    }
  }

  return createJsonResponse({
    status: "success",
    message: "Transaksi berhasil dicatat dan stok dipotong.",
    transactionId: invoiceId
  });
}

/**
 * Simpan base64 foto ke folder Google Drive toko dan kembalikan URL langsungnya
 */
function saveImageToDrive(base64Data, filename) {
  try {
    const folderName = "FOTO_PRODUK_LISTRIK_KITA";
    let folders = DriveApp.getFoldersByName(folderName);
    let folder;
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(folderName);
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }

    let contentType = "image/webp";
    let stripped = base64Data;
    if (base64Data.indexOf(",") > -1) {
      const parts = base64Data.split(",");
      const match = parts[0].match(/:(.*?);/);
      if (match) contentType = match[1];
      stripped = parts[1];
    }
    const decoded = Utilities.base64Decode(stripped);
    const blob = Utilities.newBlob(decoded, contentType, filename);
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Gunakan URL Google User Content yang sangat cepat dimuat
    return "https://lh3.googleusercontent.com/d/" + file.getId();
  } catch (err) {
    Logger.log("Gagal simpan ke Drive: " + err.toString());
    return "";
  }
}

/**
 * Handle Tambah / Update Produk (Optimized Batch Update & Logging)
 */
function handleSaveProduct(ss, payload) {
  const { id, nama, kategori, harga, stok, satuan, hargaModal, foto, fotoBase64, isEdit } = payload;
  const sheetProduk = ss.getSheetByName("Produk");
  if (!sheetProduk) throw new Error("Sheet Produk tidak ditemukan.");

  // Proses upload foto ke Drive jika ada payload fotoBase64 baru
  let finalFotoUrl = foto || "";
  if (fotoBase64 && String(fotoBase64).startsWith("data:image")) {
    const targetFilename = `PROD_${(id || "NEW").replace(/[^a-zA-Z0-9]/g, "_")}_${Date.now()}.webp`;
    const uploadedUrl = saveImageToDrive(fotoBase64, targetFilename);
    if (uploadedUrl) {
      finalFotoUrl = uploadedUrl;
    }
  }

  const values = sheetProduk.getDataRange().getValues();
  let targetRow = -1;
  let maxPidNum = 0;
  let oldStock = 0;

  for (let r = 1; r < values.length; r++) {
    const existingId = String(values[r][0]).trim();
    if (existingId === String(id).trim()) {
      targetRow = r + 1;
      oldStock = Number(values[r][4]) || 0;
      break;
    }
    const match = existingId.match(/^P(\d+)$/i);
    if (match) {
      const n = parseInt(match[1], 10);
      if (n > maxPidNum) maxPidNum = n;
    }
  }

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");

  if (targetRow > 0) {
    // Update data produk sekaligus dalam 1 batch call (kolom 2 s/d 8)
    sheetProduk.getRange(targetRow, 2, 1, 7).setValues([[
      nama,
      kategori || "Lainnya",
      Number(harga) || 0,
      Number(stok) || 0,
      satuan || "pcs",
      Number(hargaModal) || 0,
      finalFotoUrl
    ]]);

    // Log jika ada perubahan stok saat edit
    if (oldStock !== Number(stok)) {
      logStockChange(ss, {
        waktu: nowStr,
        id: id,
        nama: nama,
        stokLama: oldStock,
        perubahan: Number(stok) - oldStock,
        stokBaru: Number(stok),
        keterangan: "Edit info produk"
      });
    }

    return createJsonResponse({ 
      status: "success", 
      message: `Produk ${id} berhasil diperbarui.`,
      fotoUrl: finalFotoUrl
    });
  } else {
    // Tambah baris baru dengan ID anti-bentrok
    const newId = id || ("P" + String(maxPidNum + 1).padStart(3, "0"));
    sheetProduk.appendRow([
      newId,
      nama,
      kategori || "Lainnya",
      Number(harga) || 0,
      Number(stok) || 0,
      satuan || "pcs",
      Number(hargaModal) || 0,
      finalFotoUrl
    ]);

    logStockChange(ss, {
      waktu: nowStr,
      id: newId,
      nama: nama,
      stokLama: 0,
      perubahan: Number(stok) || 0,
      stokBaru: Number(stok) || 0,
      keterangan: "Produk Baru Ditambahkan"
    });

    return createJsonResponse({ 
      status: "success", 
      message: `Produk ${newId} berhasil ditambahkan.`,
      fotoUrl: finalFotoUrl
    });
  }
}

/**
 * Handle Restock / Tambah Stok Cepat (Kulakan)
 */
function handleRestockProduct(ss, payload) {
  const { id, addQty, newHargaModal, keterangan } = payload;
  const sheetProduk = ss.getSheetByName("Produk");
  if (!sheetProduk) throw new Error("Sheet Produk tidak ditemukan.");

  const values = sheetProduk.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(id).trim()) {
      const oldStock = Number(values[r][4]) || 0;
      const addition = Number(addQty) || 0;
      const newStock = Math.max(0, oldStock + addition);
      const nama = String(values[r][1]);

      sheetProduk.getRange(r + 1, 5).setValue(newStock);

      if (Number(newHargaModal) > 0) {
        sheetProduk.getRange(r + 1, 7).setValue(Number(newHargaModal));
      }

      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      logStockChange(ss, {
        waktu: nowStr,
        id: id,
        nama: nama,
        stokLama: oldStock,
        perubahan: addition,
        stokBaru: newStock,
        keterangan: keterangan || "Restock / Kulakan"
      });

      return createJsonResponse({ 
        status: "success", 
        message: `Stok ${nama} bertambah +${addition} (Total: ${newStock}).`,
        newStock: newStock
      });
    }
  }

  return createJsonResponse({ status: "error", message: `Produk ${id} tidak ditemukan.` });
}

/**
 * Handle Hapus Produk dengan Soft Delete (Pindah ke Sheet 'Produk_Sampah')
 */
function handleDeleteProduct(ss, payload) {
  const { id, reason } = payload;
  const sheetProduk = ss.getSheetByName("Produk");
  if (!sheetProduk) throw new Error("Sheet Produk tidak ditemukan.");

  let sheetSampah = ss.getSheetByName("Produk_Sampah");
  if (!sheetSampah) {
    sheetSampah = ss.insertSheet("Produk_Sampah");
    sheetSampah.appendRow(["ID", "Nama Produk", "Kategori", "Harga Jual", "Stok Terakhir", "Satuan", "Harga Modal", "Foto", "Waktu Dihapus", "Alasan"]);
    sheetSampah.getRange(1, 1, 1, 10).setFontWeight("bold").setBackground("#fee2e2");
  }

  const values = sheetProduk.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(id).trim()) {
      const rowData = values[r];
      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");

      // Simpan cadangan ke Produk_Sampah sebelum dihapus dari katalog utama
      sheetSampah.appendRow([
        rowData[0], // ID
        rowData[1], // Nama
        rowData[2], // Kategori
        rowData[3], // Harga
        rowData[4], // Stok
        rowData[5], // Satuan
        rowData[6] || 0, // Modal
        rowData[7] || "", // Foto
        nowStr,
        reason || "Dihapus oleh pengguna"
      ]);

      // Catat log
      logStockChange(ss, {
        waktu: nowStr,
        id: id,
        nama: String(rowData[1]),
        stokLama: Number(rowData[4]) || 0,
        perubahan: -(Number(rowData[4]) || 0),
        stokBaru: 0,
        keterangan: "Dihapus ke Tong Sampah"
      });

      // Hapus dari sheet Produk utama
      sheetProduk.deleteRow(r + 1);
      return createJsonResponse({ 
        status: "success", 
        message: `Produk ${id} berhasil dipindahkan ke Tong Sampah (Aman & dapat dipulihkan).` 
      });
    }
  }

  return createJsonResponse({ status: "error", message: `Produk dengan ID ${id} tidak ditemukan.` });
}

/**
 * Handle Pulihkan Produk dari Tong Sampah (Restore)
 */
function handleRestoreProduct(ss, payload) {
  const { id } = payload;
  const sheetSampah = ss.getSheetByName("Produk_Sampah");
  const sheetProduk = ss.getSheetByName("Produk");
  if (!sheetSampah || !sheetProduk) throw new Error("Sheet Produk atau Produk_Sampah tidak ditemukan.");

  const values = sheetSampah.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(id).trim()) {
      const row = values[r];
      // Kembalikan ke sheet Produk utama (termasuk kolom foto di index 7)
      sheetProduk.appendRow([row[0], row[1], row[2], row[3], row[4], row[5], row[6] || 0, row[7] || ""]);
      sheetSampah.deleteRow(r + 1);

      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
      logStockChange(ss, {
        waktu: nowStr,
        id: id,
        nama: String(row[1]),
        stokLama: 0,
        perubahan: Number(row[4]) || 0,
        stokBaru: Number(row[4]) || 0,
        keterangan: "Dipulihkan dari Tong Sampah"
      });

      return createJsonResponse({ status: "success", message: `Produk ${id} (${row[1]}) berhasil dipulihkan.` });
    }
  }

  return createJsonResponse({ status: "error", message: `Produk ${id} tidak ada di Tong Sampah.` });
}

/**
 * Mencatat perubahan stok ke sheet 'Log_Stok' untuk pelacakan audit
 */
function logStockChange(ss, entry) {
  try {
    let sheetLog = ss.getSheetByName("Log_Stok");
    if (!sheetLog) {
      sheetLog = ss.insertSheet("Log_Stok");
      sheetLog.appendRow(["Waktu", "ID Produk", "Nama Produk", "Stok Lama", "Perubahan", "Stok Baru", "Keterangan"]);
      sheetLog.getRange(1, 1, 1, 7).setFontWeight("bold").setBackground("#e2e8f0");
    }
    sheetLog.appendRow([
      entry.waktu,
      entry.id,
      entry.nama,
      entry.stokLama,
      entry.perubahan >= 0 ? `+${entry.perubahan}` : entry.perubahan,
      entry.stokBaru,
      entry.keterangan
    ]);
  } catch (e) {
    console.warn("Gagal menulis Log_Stok:", e);
  }
}

/**
 * Handle Pelunasan Kasbon / Hutang
 */
function handlePayDebt(ss, payload) {
  const { transactionId, bayarNominal, metodePelunasan } = payload;
  const sheetTransaksi = ss.getSheetByName("Transaksi");
  if (!sheetTransaksi) throw new Error("Sheet Transaksi tidak ditemukan.");

  const values = sheetTransaksi.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(transactionId).trim()) {
      const totalTagihan = Number(values[r][6]) || 0;
      const bayarLama = Number(values[r][7]) || 0;
      const bayarBaru = bayarNominal ? (bayarLama + Number(bayarNominal)) : totalTagihan;
      const kembalian = Math.max(0, bayarBaru - totalTagihan);

      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm");
      let metodeStr = "";
      if (bayarBaru >= totalTagihan) {
        if (bayarLama > 0 && bayarLama < totalTagihan) {
          metodeStr = `Lunas (DP Rp ${bayarLama.toLocaleString('id-ID')} + Pelunasan ${metodePelunasan || "Tunai"} Rp ${Number(bayarNominal).toLocaleString('id-ID')} - ${nowStr})`;
        } else {
          metodeStr = `Lunas (${metodePelunasan || "Tunai"} - ${nowStr})`;
        }
      } else {
        metodeStr = `Cicil (${bayarBaru}/${totalTagihan} - ${nowStr})`;
      }

      // Update kolom Bayar (8), Kembalian (9), Metode (10)
      sheetTransaksi.getRange(r + 1, 8).setValue(bayarBaru);
      sheetTransaksi.getRange(r + 1, 9).setValue(kembalian);
      sheetTransaksi.getRange(r + 1, 10).setValue(metodeStr);

      return createJsonResponse({ 
        status: "success", 
        message: `Kasbon invoice ${transactionId} berhasil diperbarui (Status: ${metodeStr}).`,
        total: totalTagihan,
        bayar: bayarBaru,
        metode: metodeStr
      });
    }
  }

  return createJsonResponse({ status: "error", message: `Transaksi ${transactionId} tidak ditemukan.` });
}

/**
 * Handle Batalkan / Void Transaksi (Kasir Keliru / Uji Coba)
 * - Menandai transaksi di sheet 'Transaksi' menjadi [DIBATALKAN]
 * - Mengembalikan stok barang yang terjual ke sheet 'Produk'
 * - Mencatat ke 'Log_Stok'
 */
function handleVoidTransaction(ss, payload) {
  const { transactionId, reason, items } = payload;
  const sheetTransaksi = ss.getSheetByName("Transaksi");
  const sheetProduk = ss.getSheetByName("Produk");
  if (!sheetTransaksi) throw new Error("Sheet Transaksi tidak ditemukan.");

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
  const values = sheetTransaksi.getDataRange().getValues();
  let found = false;
  let trxItems = items || [];

  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(transactionId).trim()) {
      found = true;
      const oldMetode = String(values[r][9] || "");
      if (oldMetode.indexOf("[DIBATALKAN]") !== -1 || oldMetode.indexOf("[VOID]") !== -1) {
        return createJsonResponse({ status: "error", message: `Transaksi ${transactionId} sudah dibatalkan sebelumnya.` });
      }

      // Tandai metode pembayaran menjadi [DIBATALKAN]
      const newMetode = `[DIBATALKAN] ${oldMetode} (Alasan: ${reason || "Keliru/Coba-coba"} - ${nowStr})`;
      sheetTransaksi.getRange(r + 1, 10).setValue(newMetode);

      // Ambil items dari row jika payload tidak menyertakan
      if ((!trxItems || !trxItems.length) && values[r][10]) {
        try {
          trxItems = JSON.parse(values[r][10]);
        } catch (e) {}
      }
      break;
    }
  }

  if (!found) {
    return createJsonResponse({ status: "error", message: `Transaksi ${transactionId} tidak ditemukan.` });
  }

  // Kembalikan stok produk jika sheetProduk ada dan ada item fisik
  if (sheetProduk && trxItems && trxItems.length) {
    const prodValues = sheetProduk.getDataRange().getValues();
    const idToRow = {};
    for (let p = 1; p < prodValues.length; p++) {
      idToRow[String(prodValues[p][0]).trim()] = {
        row: p + 1,
        nama: String(prodValues[p][1]),
        currentStock: Number(prodValues[p][4]) || 0
      };
    }

    trxItems.forEach(it => {
      if (it.isJasa || (it.id && String(it.id).startsWith("jasa_"))) return;
      const prodInfo = idToRow[String(it.id).trim()];
      if (prodInfo) {
        const qtyRestore = Number(it.qty) || 0;
        if (qtyRestore > 0) {
          const oldStock = prodInfo.currentStock;
          const newStock = oldStock + qtyRestore;
          sheetProduk.getRange(prodInfo.row, 5).setValue(newStock);
          prodInfo.currentStock = newStock; // update in memory

          logStockChange(ss, {
            waktu: nowStr,
            id: it.id,
            nama: it.nama || prodInfo.nama,
            stokLama: oldStock,
            perubahan: qtyRestore,
            stokBaru: newStock,
            keterangan: `Void Trx ${transactionId}: ${reason || "Pembatalan Transaksi"}`
          });
        }
      }
    });
  }

  return createJsonResponse({
    status: "success",
    message: `Transaksi ${transactionId} berhasil dibatalkan dan stok dikembalikan.`,
    transactionId: transactionId
  });
}

/**
 * Handle Retur & Klaim Garansi Barang Listrik
 */
function handleReturnProduct(ss, data) {
  const {
    id,
    transactionId,
    productId,
    productName,
    qty,
    type,
    reason,
    customer,
    refundAmount
  } = data;

  let sheetRetur = ss.getSheetByName("Retur");
  if (!sheetRetur) {
    sheetRetur = ss.insertSheet("Retur");
    sheetRetur.appendRow([
      "ID Retur", 
      "Waktu", 
      "No Invoice", 
      "Pelanggan", 
      "Kode Produk", 
      "Nama Produk", 
      "Qty", 
      "Tipe Retur", 
      "Alasan / Kerusakan", 
      "Nominal Refund", 
      "Status"
    ]);
  }

  const now = new Date();
  const timeStr = Utilities.formatDate(now, Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
  const retId = id || ("RET-" + Utilities.formatDate(now, "Asia/Jakarta", "yyyyMMdd-HHmmss"));

  // Efek Stok ke Sheet Produk jika ada productId atau productName
  const sheetProduk = ss.getSheetByName("Produk");
  if (sheetProduk && (productId || productName)) {
    const pData = sheetProduk.getDataRange().getValues();
    for (let r = 1; r < pData.length; r++) {
      const rowPid = String(pData[r][0] || "").trim().toLowerCase();
      const rowName = String(pData[r][1] || "").trim().toLowerCase();
      if ((productId && rowPid === String(productId).trim().toLowerCase()) || 
          (productName && rowName === String(productName).trim().toLowerCase())) {
        const curStock = Number(pData[r][4]) || 0;
        let newStock = curStock;
        if (type === "refund") {
          // Barang bagus kembali ke rak -> stok bertambah
          newStock = curStock + (Number(qty) || 1);
        } else if (type === "garansi") {
          // Tukar unit baru ke pelanggan -> stok rak berkurang
          newStock = Math.max(0, curStock - (Number(qty) || 1));
        }
        sheetProduk.getRange(r + 1, 5).setValue(newStock);
        break;
      }
    }
  }

  const statusRetur = type === "garansi" ? "Menunggu Klaim Supplier" : "Selesai (Refund)";
  sheetRetur.appendRow([
    retId,
    timeStr,
    transactionId || "-",
    customer || "Umum",
    productId || "-",
    productName || "-",
    Number(qty) || 1,
    type === "garansi" ? "Garansi Rusak (Tukar Baru)" : "Retur Barang Bagus",
    reason || "-",
    Number(refundAmount) || 0,
    statusRetur
  ]);

  return createJsonResponse({
    status: "success",
    message: `Retur ${retId} berhasil dicatat di sistem & Google Sheets.`,
    returnId: retId
  });
}

/**
 * Handle Penyelesaian Klaim Garansi oleh Supplier (Barang pengganti masuk stok)
 */
function handleResolveClaim(ss, data) {
  const { id } = data;
  if (!id) return createJsonResponse({ status: "error", message: "ID Retur tidak boleh kosong" });

  const sheetRetur = ss.getSheetByName("Retur");
  if (!sheetRetur) return createJsonResponse({ status: "error", message: "Sheet Retur tidak ditemukan" });

  const lastRow = sheetRetur.getLastRow();
  if (lastRow <= 1) return createJsonResponse({ status: "error", message: "Data Retur kosong" });

  const dataRetur = sheetRetur.getRange(2, 1, lastRow - 1, 11).getValues();
  for (let i = 0; i < dataRetur.length; i++) {
    if (String(dataRetur[i][0]).trim().toUpperCase() === String(id).trim().toUpperCase()) {
      sheetRetur.getRange(i + 2, 11).setValue("Selesai (Diganti Supplier)");
      
      // Tambah stok pengganti ke sheet Produk
      const productId = String(dataRetur[i][4] || "").trim();
      const productName = String(dataRetur[i][5] || "").trim();
      const qty = Number(dataRetur[i][6]) || 1;
      
      const sheetProduk = ss.getSheetByName("Produk");
      if (sheetProduk && (productId || productName)) {
        const pData = sheetProduk.getDataRange().getValues();
        for (let r = 1; r < pData.length; r++) {
          const rowPid = String(pData[r][0] || "").trim().toLowerCase();
          const rowName = String(pData[r][1] || "").trim().toLowerCase();
          if ((productId && rowPid === productId.toLowerCase()) || (productName && rowName === productName.toLowerCase())) {
            const curStock = Number(pData[r][4]) || 0;
            sheetProduk.getRange(r + 1, 5).setValue(curStock + qty);
            break;
          }
        }
      }
      return createJsonResponse({ status: "success", message: `Klaim ${id} berhasil diselesaikan di Google Sheets.` });
    }
  }
  return createJsonResponse({ status: "error", message: `Retur ${id} tidak ditemukan.` });
}

/**
 * getRabsData() - Mengambil daftar berkas penawaran RAB dari sheet RAB (Anti-Duplikasi & Cloud-First)
 */
function getRabsData(ss) {
  let sheetRab = ss.getSheetByName("RAB");
  if (!sheetRab) {
    sheetRab = ss.insertSheet("RAB");
    sheetRab.appendRow([
      "ID RAB", "Tanggal", "Pelanggan", "Kontak", "Proyek", 
      "Masa Berlaku (Hari)", "Catatan", "Total", "Status", "Revisi", "RawItemsJSON", "UpdatedAt"
    ]);
    return createJsonResponse({ status: "success", count: 0, data: [] });
  }

  const lastRow = sheetRab.getLastRow();
  if (lastRow <= 1) {
    return createJsonResponse({ status: "success", count: 0, data: [] });
  }

  const numRows = Math.min(lastRow - 1, 200);
  const startRow = lastRow - numRows + 1;
  const values = sheetRab.getRange(startRow, 1, numRows, 12).getValues();

  const rabs = [];
  const seenIds = new Set();

  // Baca dari baris paling baru ke baris lama
  for (let i = values.length - 1; i >= 0; i--) {
    const row = values[i];
    const rabId = String(row[0] || "").trim();
    if (!rabId) continue;

    const rabKey = rabId.toUpperCase();
    if (seenIds.has(rabKey)) continue; // Cegah duplikasi, ambil baris paling baru saja
    seenIds.add(rabKey);

    const status = String(row[8] || "Menunggu Deal").trim();
    if (status.toLowerCase() === "dihapus") continue; // Abaikan data yang sudah dihapus

    let itemsParsed = [];
    if (row[10]) {
      try {
        itemsParsed = JSON.parse(row[10]);
      } catch (e) {}
    }

    rabs.push({
      id: rabId,
      tanggal: String(row[1] || ""),
      customer: String(row[2] || "Umum").trim(),
      contact: String(row[3] || "").trim(),
      project: String(row[4] || "").trim(),
      validDays: Number(row[5]) || 14,
      notes: String(row[6] || ""),
      total: Number(row[7]) || 0,
      status: status,
      revisionCount: Number(row[9]) || 0,
      items: itemsParsed,
      updatedAt: String(row[11] || "")
    });
  }

  return createJsonResponse({ status: "success", count: rabs.length, data: rabs });
}

/**
 * handleSaveRab() - Menyimpan atau memperbarui dokumen RAB di cloud Google Sheets (Auto Deduplicate)
 */
function handleSaveRab(ss, data) {
  let sheetRab = ss.getSheetByName("RAB");
  if (!sheetRab) {
    sheetRab = ss.insertSheet("RAB");
    sheetRab.appendRow([
      "ID RAB", "Tanggal", "Pelanggan", "Kontak", "Proyek", 
      "Masa Berlaku (Hari)", "Catatan", "Total", "Status", "Revisi", "RawItemsJSON", "UpdatedAt"
    ]);
  }

  const {
    id,
    tanggal,
    customer,
    contact,
    project,
    validDays,
    notes,
    total,
    status,
    revisionCount,
    items,
    updatedAt
  } = data;

  if (!id) {
    return createJsonResponse({ status: "error", message: "ID RAB tidak boleh kosong" });
  }

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
  const itemsJson = JSON.stringify(items || []);

  const lastRow = sheetRab.getLastRow();
  const matchingRows = [];
  if (lastRow > 1) {
    const ids = sheetRab.getRange(2, 1, lastRow - 1, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]).trim().toUpperCase() === String(id).trim().toUpperCase()) {
        matchingRows.push(i + 2);
      }
    }
  }

  const rowData = [
    String(id).trim(),
    tanggal || nowStr,
    customer || "Umum",
    contact || "",
    project || "",
    Number(validDays) || 14,
    notes || "",
    Number(total) || 0,
    status || "Menunggu Deal",
    Number(revisionCount) || 0,
    itemsJson,
    updatedAt || nowStr
  ];

  if (matchingRows.length > 0) {
    // Perbarui baris pertama yang cocok
    sheetRab.getRange(matchingRows[0], 1, 1, 12).setValues([rowData]);
    // Jika ada baris duplikat lama untuk ID yang sama, bersihkan dari bawah ke atas
    for (let k = matchingRows.length - 1; k >= 1; k--) {
      sheetRab.deleteRow(matchingRows[k]);
    }
  } else {
    sheetRab.appendRow(rowData);
  }

  return createJsonResponse({ status: "success", message: `RAB ${id} berhasil disimpan di Google Sheets`, id: id });
}

/**
 * handleDeleteRab() - Menghapus dokumen RAB dari sheet Google Sheets (Membersihkan semua baris ID terkait)
 */
function handleDeleteRab(ss, data) {
  const sheetRab = ss.getSheetByName("RAB");
  if (!sheetRab) return createJsonResponse({ status: "error", message: "Sheet RAB tidak ditemukan" });

  const { id } = data;
  if (!id) return createJsonResponse({ status: "error", message: "ID RAB tidak boleh kosong" });

  const lastRow = sheetRab.getLastRow();
  let deletedCount = 0;
  if (lastRow > 1) {
    const ids = sheetRab.getRange(2, 1, lastRow - 1, 1).getValues();
    // Hapus dari baris terbawah ke atas agar index baris tidak bergeser
    for (let i = ids.length - 1; i >= 0; i--) {
      if (String(ids[i][0]).trim().toUpperCase() === String(id).trim().toUpperCase()) {
        sheetRab.deleteRow(i + 2);
        deletedCount++;
      }
    }
  }

  if (deletedCount > 0) {
    return createJsonResponse({ status: "success", message: `RAB ${id} (${deletedCount} baris) berhasil dihapus dari Google Sheets.` });
  }

  return createJsonResponse({ status: "error", message: `RAB ${id} tidak ditemukan di Google Sheets.` });
}

/**
 * getPurchasesData() - Mengambil riwayat faktur pembelian & rekap hutang supplier
 */
function getPurchasesData(ss) {
  let sheetPembelian = ss.getSheetByName("Pembelian");
  if (!sheetPembelian) {
    return createJsonResponse({ 
      status: "success", 
      data: [], 
      summary: { totalHutang: 0, countHutang: 0, dueThisWeek: 0, count: 0 } 
    });
  }

  const lastRow = sheetPembelian.getLastRow();
  if (lastRow <= 1) {
    return createJsonResponse({ 
      status: "success", 
      data: [], 
      summary: { totalHutang: 0, countHutang: 0, dueThisWeek: 0, count: 0 } 
    });
  }

  const values = sheetPembelian.getDataRange().getValues();
  const purchases = [];
  let totalHutang = 0;
  let countHutang = 0;
  let dueThisWeek = 0;
  const now = new Date();
  const sevenDaysAhead = new Date(now.getTime() + (7 * 24 * 60 * 60 * 1000));

  for (let r = values.length - 1; r >= 1; r--) {
    const row = values[r];
    if (!row[0]) continue;

    const totalTagihan = Number(row[5]) || 0;
    const sudahDibayar = Number(row[8]) || 0;
    const sisaHutang = (row[9] !== undefined && row[9] !== "") ? Number(row[9]) : Math.max(0, totalTagihan - sudahDibayar);
    const statusBayar = String(row[6] || (sisaHutang <= 0 ? "Lunas" : "Tempo"));

    if (sisaHutang > 0) {
      totalHutang += sisaHutang;
      countHutang++;

      if (row[7] && row[7] !== "-") {
        const dJatuh = new Date(row[7]);
        if (!isNaN(dJatuh.getTime()) && dJatuh <= sevenDaysAhead) {
          dueThisWeek++;
        }
      }
    }

    let itemsParsed = [];
    if (row[10]) {
      try {
        itemsParsed = JSON.parse(row[10]);
      } catch (e) {}
    }

    purchases.push({
      purchaseId: String(row[0]),
      tanggal: String(row[1]),
      noFakturSupplier: String(row[2] || "-"),
      namaSupplier: String(row[3] || "Supplier Umum"),
      kontakSales: String(row[4] || "-"),
      totalTagihan: totalTagihan,
      statusBayar: statusBayar,
      jatuhTempo: String(row[7] || "-"),
      sudahDibayar: sudahDibayar,
      sisaHutang: sisaHutang,
      items: itemsParsed,
      catatan: String(row[11] || ""),
      updatedAt: String(row[12] || "")
    });
  }

  return createJsonResponse({
    status: "success",
    count: purchases.length,
    data: purchases,
    summary: {
      totalHutang: totalHutang,
      countHutang: countHutang,
      dueThisWeek: dueThisWeek,
      count: purchases.length
    }
  });
}

/**
 * handleSavePurchase() - Simpan faktur pembelian, tambah stok otomatis, update harga modal
 */
function handleSavePurchase(ss, payload) {
  const {
    purchaseId,
    tanggal,
    noFakturSupplier,
    namaSupplier,
    kontakSales,
    totalTagihan,
    statusBayar,
    jatuhTempo,
    sudahDibayar,
    sisaHutang,
    items,
    catatan
  } = payload;

  let sheetPembelian = ss.getSheetByName("Pembelian");
  if (!sheetPembelian) {
    sheetPembelian = ss.insertSheet("Pembelian");
    sheetPembelian.appendRow([
      "No Pembelian", "Tanggal", "No Faktur Supplier", "Nama Supplier", "Kontak Sales",
      "Total Tagihan", "Status Bayar", "Jatuh Tempo", "Sudah Dibayar", "Sisa Hutang",
      "Items JSON", "Catatan", "UpdatedAt"
    ]);
    sheetPembelian.getRange(1, 1, 1, 13).setFontWeight("bold").setBackground("#dcfce7");
  }

  const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm:ss");
  const finalId = purchaseId || ("PB-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyyMMdd-HHmmss"));
  const cleanItems = Array.isArray(items) ? items : [];

  // Append data faktur pembelian
  sheetPembelian.appendRow([
    finalId,
    tanggal || nowStr.split(" ")[0],
    noFakturSupplier || "-",
    namaSupplier || "Supplier Umum",
    kontakSales || "-",
    Number(totalTagihan) || 0,
    statusBayar || "Tempo",
    jatuhTempo || "-",
    Number(sudahDibayar) || 0,
    Number(sisaHutang) || 0,
    JSON.stringify(cleanItems),
    catatan || "",
    nowStr
  ]);

  // Tambahkan stok produk ke sheet 'Produk'
  const sheetProduk = ss.getSheetByName("Produk");
  if (sheetProduk && cleanItems.length > 0) {
    const prodValues = sheetProduk.getDataRange().getValues();
    const idToRow = {};
    for (let r = 1; r < prodValues.length; r++) {
      idToRow[String(prodValues[r][0]).trim()] = {
        row: r + 1,
        nama: String(prodValues[r][1]),
        currentStock: Number(prodValues[r][4]) || 0,
        currentModal: Number(prodValues[r][6]) || 0
      };
    }

    cleanItems.forEach(it => {
      if (it.isJasa || (it.id && String(it.id).startsWith("jasa_"))) return;
      const prodInfo = idToRow[String(it.id).trim()];
      const qtyAdd = Number(it.qty) || 0;
      const hargaBeli = Number(it.hargaBeli) || Number(it.hargaModal) || 0;

      if (prodInfo) {
        if (qtyAdd > 0) {
          const oldStock = prodInfo.currentStock;
          const newStock = oldStock + qtyAdd;
          sheetProduk.getRange(prodInfo.row, 5).setValue(newStock);
          prodInfo.currentStock = newStock;

          // Update harga modal jika ada harga beli baru yang valid
          if (hargaBeli > 0) {
            sheetProduk.getRange(prodInfo.row, 7).setValue(hargaBeli);
          }

          logStockChange(ss, {
            waktu: nowStr,
            id: it.id,
            nama: it.nama || prodInfo.nama,
            stokLama: oldStock,
            perubahan: qtyAdd,
            stokBaru: newStock,
            keterangan: `Kulakan ${finalId} (${namaSupplier || 'Supplier'}) - Nota: ${noFakturSupplier || '-'}`
          });
        }
      }
    });
  }

  return createJsonResponse({
    status: "success",
    message: `Faktur pembelian ${finalId} berhasil dicatat dan stok barang telah bertambah.`,
    purchaseId: finalId
  });
}

/**
 * handlePaySupplierDebt() - Catat pelunasan / cicilan hutang ke supplier
 */
function handlePaySupplierDebt(ss, payload) {
  const { purchaseId, bayarNominal, metodePembayaran, catatan } = payload;
  const sheetPembelian = ss.getSheetByName("Pembelian");
  if (!sheetPembelian) throw new Error("Sheet Pembelian tidak ditemukan.");

  const values = sheetPembelian.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(purchaseId).trim()) {
      const totalTagihan = Number(values[r][5]) || 0;
      const oldSudah = Number(values[r][8]) || 0;
      const nominal = Number(bayarNominal) || 0;
      const newSudah = Math.min(totalTagihan, oldSudah + nominal);
      const newSisa = Math.max(0, totalTagihan - newSudah);
      const newStatus = (newSisa === 0) ? "Lunas" : "Cicil";

      const nowStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Asia/Jakarta", "yyyy-MM-dd HH:mm");
      let noteStr = String(values[r][11] || "");
      const payRecord = `[Bayar ${newStatus}: Rp${nominal.toLocaleString('id-ID')} via ${metodePembayaran || 'Kas'} - ${nowStr}]`;
      noteStr = noteStr ? `${noteStr}\n${payRecord}` : payRecord;

      // Update kolom Status Bayar (7), Sudah Dibayar (9), Sisa Hutang (10), Catatan (12), UpdatedAt (13)
      sheetPembelian.getRange(r + 1, 7).setValue(newStatus);
      sheetPembelian.getRange(r + 1, 9).setValue(newSudah);
      sheetPembelian.getRange(r + 1, 10).setValue(newSisa);
      sheetPembelian.getRange(r + 1, 12).setValue(noteStr);
      sheetPembelian.getRange(r + 1, 13).setValue(nowStr);

      return createJsonResponse({
        status: "success",
        message: `Pembayaran hutang supplier untuk faktur ${purchaseId} sebesar Rp${nominal.toLocaleString('id-ID')} berhasil dicatat. Status: ${newStatus}.`,
        purchaseId: purchaseId,
        sudahDibayar: newSudah,
        sisaHutang: newSisa,
        statusBayar: newStatus
      });
    }
  }

  return createJsonResponse({ status: "error", message: `Faktur pembelian ${purchaseId} tidak ditemukan.` });
}

/**
 * handleDeletePurchase() - Hapus faktur pembelian
 */
function handleDeletePurchase(ss, payload) {
  const { purchaseId } = payload;
  const sheetPembelian = ss.getSheetByName("Pembelian");
  if (!sheetPembelian) throw new Error("Sheet Pembelian tidak ditemukan.");

  const values = sheetPembelian.getDataRange().getValues();
  for (let r = 1; r < values.length; r++) {
    if (String(values[r][0]).trim() === String(purchaseId).trim()) {
      sheetPembelian.deleteRow(r + 1);
      return createJsonResponse({
        status: "success",
        message: `Faktur pembelian ${purchaseId} berhasil dihapus.`
      });
    }
  }

  return createJsonResponse({ status: "error", message: `Faktur pembelian ${purchaseId} tidak ditemukan.` });
}

function createJsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
