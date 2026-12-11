/**
 * PALACE WARKOP - POS SYSTEM (Google Apps Script Backend)
 * Full Features: Live Order, Menu Management, Sales Reports, Image Upload to Drive
 */

const SHEETS = {
  MENU: 'Menu',
  ORDERS: 'Orders',
  ORDER_ITEMS: 'Order_Items',
  USERS: 'Users'
};

function doGet(e) {
  const page = e && e.parameter && e.parameter.page ? e.parameter.page.toLowerCase() : 'customer';
  
  if (page === 'staff') {
    return HtmlService.createTemplateFromFile('StaffView')
      .evaluate()
      .setTitle('Staff Portal - Palace Warkop')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
  
  return HtmlService.createTemplateFromFile('CustomerView')
    .evaluate()
    .setTitle('Palace Warkop - Order Online')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Inisialisasi Database Otomatis
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  
  // 1. Menu
  let sheetMenu = ss.getSheetByName(SHEETS.MENU);
  if (!sheetMenu) {
    sheetMenu = ss.insertSheet(SHEETS.MENU);
    sheetMenu.appendRow(['id_menu', 'nama_produk', 'kategori', 'harga', 'foto_url', 'is_available']);
    sheetMenu.appendRow(['MN01', 'Kopi Susu Palace', 'Kopi', 15000, 'https://images.unsplash.com/photo-1517256064527-09c73fc73e38?w=500', true]);
    sheetMenu.appendRow(['MN02', 'Kopi Tubruk Robusta', 'Kopi', 8000, 'https://images.unsplash.com/photo-1514432324607-a09d9b4aefdd?w=500', true]);
    sheetMenu.appendRow(['MN03', 'Matcha Latte Ice', 'Non-Kopi', 18000, 'https://images.unsplash.com/photo-1536256263959-770b48d82b0a?w=500', true]);
    sheetMenu.appendRow(['MN04', 'Indomie Dokdok', 'Makanan', 14000, 'https://images.unsplash.com/photo-1612927601601-6638404737ce?w=500', true]);
  }

  // 2. Orders (dengan bukti_bayar_url di Kolom K)
  let sheetOrders = ss.getSheetByName(SHEETS.ORDERS);
  if (!sheetOrders) {
    sheetOrders = ss.insertSheet(SHEETS.ORDERS);
    sheetOrders.appendRow(['order_id', 'timestamp', 'nama_customer', 'no_hp', 'no_meja', 'total_bayar', 'metode_bayar', 'status_pembayaran', 'status_pesanan', 'note', 'bukti_bayar_url']);
  } else {
    // Pastikan header kolom K ada
    const headers = sheetOrders.getRange(1, 1, 1, 11).getValues()[0];
    if (!headers[10]) {
      sheetOrders.getRange(1, 11).setValue('bukti_bayar_url');
    }
  }

  // 3. Order_Items
  let sheetItems = ss.getSheetByName(SHEETS.ORDER_ITEMS);
  if (!sheetItems) {
    sheetItems = ss.insertSheet(SHEETS.ORDER_ITEMS);
    sheetItems.appendRow(['order_id', 'id_menu', 'nama_produk', 'jumlah', 'harga_satuan', 'subtotal']);
  }

  // 4. Users
  let sheetUsers = ss.getSheetByName(SHEETS.USERS);
  if (!sheetUsers) {
    buatUlangAkunStaff();
  }

  return "Database Setup Selesai!";
}

function hashPassword(str) {
  if (!str) return '';
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(str), Utilities.Charset.UTF_8);
  let hash = '';
  for (let i = 0; i < digest.length; i++) {
    let byteVal = digest[i];
    if (byteVal < 0) byteVal += 256;
    let byteHex = byteVal.toString(16);
    if (byteHex.length === 1) byteHex = '0' + byteHex;
    hash += byteHex;
  }
  return hash;
}

function buatUlangAkunStaff() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEETS.USERS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEETS.USERS);
  } else {
    sheet.clear();
  }
  sheet.appendRow(['username', 'password_hash', 'nama_staff', 'role']);
  sheet.appendRow(['admin', hashPassword('admin123'), 'Administrator Toko', 'admin']);
  sheet.appendRow(['kasir', hashPassword('kasir123'), 'Kasir Shift', 'kasir']);
}

// Helper Simpan Foto Bukti Bayar ke Google Drive
function saveImageToDrive(base64Data, filename) {
  try {
    const folderName = "Palace_Warkop_Bukti_Bayar";
    let folder;
    const folders = DriveApp.getFoldersByName(folderName);
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(folderName);
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }

    const splitData = base64Data.split(',');
    const contentType = splitData[0].match(/:(.*?);/)[1];
    const byteCharacters = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(byteCharacters, contentType, filename);
    
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return file.getUrl();
  } catch (e) {
    Logger.log("Error saveImageToDrive: " + e.message);
    return "";
  }
}

/**
 * ================= CUSTOMER APIS =================
 */
function getAvailableMenu() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MENU);
    if (!sheet) return { success: true, data: [] };
    
    const rows = sheet.getDataRange().getValues();
    const data = [];
    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      const isAvailable = String(row[5]).toUpperCase() === 'TRUE' || row[5] === true;
      if (isAvailable) {
        data.push({
          id_menu: row[0],
          nama_produk: row[1],
          kategori: row[2],
          harga: Number(row[3]) || 0,
          foto_url: row[4] || 'https://via.placeholder.com/150?text=Menu',
          is_available: isAvailable
        });
      }
    }
    return { success: true, data: data };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function submitOrder(payload) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEETS.ORDERS);
    const itemSheet = ss.getSheetByName(SHEETS.ORDER_ITEMS);

    const now = new Date();
    const dateStr = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyyMMdd");
    const timeFormatted = Utilities.formatDate(now, Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm:ss");
    
    const lastRow = orderSheet.getLastRow();
    const orderIndex = String(lastRow).padStart(4, '0');
    const orderId = 'PWK-' + dateStr + '-' + orderIndex;

    // Simpan foto bukti bayar jika ada (Base64)
    let buktiBayarUrl = '-';
    if (payload.bukti_bayar_base64) {
      buktiBayarUrl = saveImageToDrive(payload.bukti_bayar_base64, orderId + "_bukti.jpg");
    }

    const statusBayar = payload.metode_bayar === 'QRIS' ? 'Menunggu Verifikasi' : 'Belum Bayar';
    const statusPesanan = 'Baru';

    orderSheet.appendRow([
      orderId,
      timeFormatted,
      payload.nama_customer,
      payload.no_hp || '-',
      payload.no_meja,
      payload.total_bayar,
      payload.metode_bayar,
      statusBayar,
      statusPesanan,
      payload.note || '-',
      buktiBayarUrl
    ]);

    payload.items.forEach(function(item) {
      itemSheet.appendRow([
        orderId,
        item.id_menu,
        item.nama_produk,
        item.jumlah,
        item.harga_satuan,
        item.subtotal
      ]);
    });

    return {
      success: true,
      order_id: orderId,
      total_bayar: payload.total_bayar,
      message: 'Pesanan berhasil dibuat!'
    };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ================= STAFF APIS =================
 */
function staffLogin(username, password) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEETS.USERS);
    if (!sheet) {
      buatUlangAkunStaff();
      sheet = ss.getSheetByName(SHEETS.USERS);
    }

    const rows = sheet.getDataRange().getValues();
    const inputUser = String(username).trim().toLowerCase();
    const inputPass = String(password).trim();
    const inputHash = hashPassword(inputPass);

    for (let i = 1; i < rows.length; i++) {
      const u = String(rows[i][0]).trim().toLowerCase();
      const p = String(rows[i][1]).trim();
      const nama = rows[i][2];
      const role = rows[i][3];

      if (u === inputUser && (p === inputHash || p === inputPass)) {
        return { success: true, user: { username: rows[i][0], nama_staff: nama, role: role } };
      }
    }
    return { success: false, message: 'Username atau Password salah!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function getStaffDashboardData() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEETS.ORDERS);
    const itemSheet = ss.getSheetByName(SHEETS.ORDER_ITEMS);

    const ordersData = orderSheet.getDataRange().getValues();
    const itemsData = itemSheet.getDataRange().getValues();

    if (ordersData.length <= 1) {
      return { success: true, orders: [], summary: { totalToday: 0, countToday: 0, pendingQRIS: 0 } };
    }

    const itemMap = {};
    for (let j = 1; j < itemsData.length; j++) {
      const oId = String(itemsData[j][0]).trim();
      if (!itemMap[oId]) itemMap[oId] = [];
      itemMap[oId].push({
        nama_produk: String(itemsData[j][2]),
        jumlah: Number(itemsData[j][3]) || 1,
        harga_satuan: Number(itemsData[j][4]) || 0,
        subtotal: Number(itemsData[j][5]) || 0
      });
    }

    const todayStr = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyy-MM-dd");
    let totalToday = 0;
    let countToday = 0;
    let pendingQRIS = 0;
    const ordersList = [];

    for (let i = ordersData.length - 1; i >= 1; i--) {
      const row = ordersData[i];
      if (!row[0]) continue;

      let timeStr = row[1] instanceof Date ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm") : String(row[1]);
      const orderId = String(row[0]).trim();
      const totalBayar = Number(row[5]) || 0;
      const metodeBayar = String(row[6]).trim();
      const statusBayar = String(row[7]).trim();
      const statusPesanan = String(row[8]).trim();
      const buktiBayar = String(row[10] || '-');

      const orderObj = {
        order_id: orderId,
        timestamp: timeStr,
        nama_customer: String(row[2]),
        no_hp: String(row[3]),
        no_meja: String(row[4]),
        total_bayar: totalBayar,
        metode_bayar: metodeBayar,
        status_pembayaran: statusBayar,
        status_pesanan: statusPesanan,
        note: String(row[9] || '-'),
        bukti_bayar_url: buktiBayar,
        items: itemMap[orderId] || []
      };

      if (timeStr.includes(todayStr)) {
        countToday++;
        if (statusBayar === 'Lunas') {
          totalToday += totalBayar;
        }
      }

      if (metodeBayar === 'QRIS' && statusBayar !== 'Lunas') {
        pendingQRIS++;
      }

      ordersList.push(orderObj);
    }

    return {
      success: true,
      orders: ordersList,
      summary: { totalToday: totalToday, countToday: countToday, pendingQRIS: pendingQRIS }
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function updateOrderStatus(orderId, newStatusPesanan, newStatusBayar) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.ORDERS);
    const rows = sheet.getDataRange().getValues();

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(orderId).trim()) {
        const rowIdx = i + 1;
        if (newStatusBayar) sheet.getRange(rowIdx, 8).setValue(newStatusBayar);
        if (newStatusPesanan) sheet.getRange(rowIdx, 9).setValue(newStatusPesanan);
        return { success: true, message: 'Status berhasil diperbarui!' };
      }
    }
    return { success: false, message: 'Order ID tidak ditemukan!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * ================= FITUR KELOLA MENU =================
 */
function getAllMenusStaff() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MENU);
    if (!sheet) return { success: true, data: [] };

    const rows = sheet.getDataRange().getValues();
    const list = [];
    for (let i = 1; i < rows.length; i++) {
      const isAvailable = String(rows[i][5]).toUpperCase() === 'TRUE' || rows[i][5] === true;
      list.push({
        id_menu: rows[i][0],
        nama_produk: rows[i][1],
        kategori: rows[i][2],
        harga: Number(rows[i][3]) || 0,
        foto_url: rows[i][4] || '',
        is_available: isAvailable
      });
    }
    return { success: true, data: list };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// Toggle ketersediaan menu (Habis / Tersedia)
function toggleMenuStatus(id_menu, newStatus) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MENU);
    const rows = sheet.getDataRange().getValues();

    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === String(id_menu).trim()) {
        sheet.getRange(i + 1, 6).setValue(Boolean(newStatus));
        return { success: true, message: 'Status menu berhasil diubah!' };
      }
    }
    return { success: false, message: 'Menu tidak ditemukan!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

// Tambah Menu Baru
function addNewMenu(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MENU);
    const rows = sheet.getDataRange().getValues();

    const count = rows.length;
    const newId = 'MN' + String(count).padStart(2, '0');
    const foto = payload.foto_url.trim() || 'https://images.unsplash.com/photo-1517256064527-09c73fc73e38?w=500';

    sheet.appendRow([
      newId,
      payload.nama_produk,
      payload.kategori,
      Number(payload.harga) || 0,
      foto,
      true
    ]);

    return { success: true, message: 'Menu baru berhasil ditambahkan!' };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

/**
 * ================= FITUR REKAPAN PENJUALAN =================
 */
function getSalesReport(filterType, filterValue) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const orderSheet = ss.getSheetByName(SHEETS.ORDERS);
    const itemSheet = ss.getSheetByName(SHEETS.ORDER_ITEMS);

    const orders = orderSheet.getDataRange().getValues();
    const items = itemSheet.getDataRange().getValues();

    let totalOmzet = 0;
    let totalTransaksi = 0;
    let totalCash = 0;
    let totalQRIS = 0;
    const matchedOrderIds = new Set();
    const filteredOrders = [];

    // Filter Order
    for (let i = 1; i < orders.length; i++) {
      const row = orders[i];
      let timeStr = row[1] instanceof Date ? Utilities.formatDate(row[1], Session.getScriptTimeZone(), "yyyy-MM-dd") : String(row[1]).substring(0, 10);
      
      let isMatch = false;
      if (filterType === 'daily') {
        // filterValue format: YYYY-MM-DD
        isMatch = timeStr === filterValue;
      } else if (filterType === 'monthly') {
        // filterValue format: YYYY-MM
        isMatch = timeStr.startsWith(filterValue);
      }

      if (isMatch) {
        const orderId = String(row[0]).trim();
        const total = Number(row[5]) || 0;
        const metode = String(row[6]).trim();
        const statusBayar = String(row[7]).trim();

        matchedOrderIds.add(orderId);
        totalTransaksi++;

        if (statusBayar === 'Lunas') {
          totalOmzet += total;
          if (metode === 'Cash') totalCash += total;
          if (metode === 'QRIS') totalQRIS += total;
        }

        filteredOrders.push({
          order_id: orderId,
          timestamp: timeStr,
          nama_customer: row[2],
          no_meja: row[4],
          total_bayar: total,
          metode_bayar: metode,
          status_pembayaran: statusBayar
        });
      }
    }

    // Hitung Produk Terlaris
    const productStats = {};
    for (let j = 1; j < items.length; j++) {
      const oId = String(items[j][0]).trim();
      if (matchedOrderIds.has(oId)) {
        const nama = items[j][2];
        const qty = Number(items[j][3]) || 0;
        const sub = Number(items[j][5]) || 0;

        if (!productStats[nama]) {
          productStats[nama] = { nama: nama, qty: 0, omzet: 0 };
        }
        productStats[nama].qty += qty;
        productStats[nama].omzet += sub;
      }
    }

    const topProducts = Object.values(productStats).sort((a, b) => b.qty - a.qty);

    return {
      success: true,
      data: {
        filterType: filterType,
        filterValue: filterValue,
        totalOmzet: totalOmzet,
        totalTransaksi: totalTransaksi,
        totalCash: totalCash,
        totalQRIS: totalQRIS,
        topProducts: topProducts.slice(0, 10),
        orders: filteredOrders
      }
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}
/**
 * Helper Simpan File/Foto ke Google Drive dengan Link Direct View
 */
function saveImageToDrive(base64Data, filename, folderName) {
  try {
    const fName = folderName || "Palace_Warkop_Uploads";
    let folder;
    const folders = DriveApp.getFoldersByName(fName);
    if (folders.hasNext()) {
      folder = folders.next();
    } else {
      folder = DriveApp.createFolder(fName);
      folder.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    }

    const splitData = base64Data.split(',');
    const contentType = splitData[0].match(/:(.*?);/)[1];
    const byteCharacters = Utilities.base64Decode(splitData[1]);
    const blob = Utilities.newBlob(byteCharacters, contentType, filename);
    
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // Direct embed link agar bisa langsung tampil di tag <img>
    return "https://lh3.googleusercontent.com/d/" + file.getId();
  } catch (e) {
    Logger.log("Error upload file: " + e.message);
    return "";
  }
}

/**
 * REVISI: Tambah Menu Baru dengan Upload Foto Langsung (Bukan URL)
 */
function addNewMenu(payload) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEETS.MENU);
    const rows = sheet.getDataRange().getValues();

    const count = rows.length;
    const newId = 'MN' + String(count).padStart(2, '0');

    // Simpan foto menu ke Google Drive jika ada file Base64
    let fotoUrl = 'https://images.unsplash.com/photo-1517256064527-09c73fc73e38?w=500';
    if (payload.foto_base64) {
      const driveUrl = saveImageToDrive(payload.foto_base64, newId + "_" + payload.nama_produk + ".jpg", "Palace_Warkop_Menu_Photos");
      if (driveUrl) fotoUrl = driveUrl;
    }

    sheet.appendRow([
      newId,
      payload.nama_produk,
      payload.kategori,
      Number(payload.harga) || 0,
      fotoUrl,
      true
    ]);

    return { success: true, message: 'Menu baru dan fotonya berhasil ditambahkan!' };
  } catch (err) {
    return { success: false, message: 'Gagal menambah menu: ' + err.message };
  }
}
