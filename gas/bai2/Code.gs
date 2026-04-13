// ============================================================
// BÀI 2: Hệ thống Quản lý Kho — Google Apps Script Backend
// Hướng dẫn deploy:
//   1. Mở script.google.com → New project
//   2. Tạo 4 file: Code.gs, Index.html, CSS.html, JavaScript.html
//   3. Paste nội dung tương ứng vào từng file
//   4. Thay SPREADSHEET_ID bên dưới bằng ID Google Sheets của bạn
//   5. Deploy → New deployment → Web App
//      Execute as: Me | Who has access: Anyone
// ============================================================

var SPREADSHEET_ID = 'YOUR_SPREADSHEET_ID'; // ← THAY ID GOOGLE SHEETS CỦA BẠN

function getSpreadsheet() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

// ─── Entry points ────────────────────────────────────────────

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Hệ thống Quản lý Kho')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ─── Authentication ──────────────────────────────────────────

function checkLogin(email, password) {
  var sheet = getSpreadsheet().getSheetByName('Users');
  var data  = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    var rowEmail    = data[i][1].toString().toLowerCase().trim();
    var rowPassword = data[i][5].toString().trim();
    var rowActive   = data[i][4];
    var isActive    = (rowActive === true || rowActive === 'TRUE' || rowActive === 'true');

    if (rowEmail === email.toLowerCase().trim() && rowPassword === password) {
      if (!isActive) {
        return { success: false, message: 'Tài khoản đã bị vô hiệu hóa. Liên hệ Admin.' };
      }
      return {
        success:  true,
        userId:   data[i][0].toString(),
        email:    data[i][1].toString(),
        fullName: data[i][2].toString(),
        role:     data[i][3].toString()
      };
    }
  }
  return { success: false, message: 'Email hoặc mật khẩu không đúng.' };
}

// ─── Permission helper ───────────────────────────────────────

function checkPermission(userEmail, requiredRoles) {
  var sheet = getSpreadsheet().getSheetByName('Users');
  var data  = sheet.getDataRange().getValues();

  for (var i = 1; i < data.length; i++) {
    if (data[i][1].toString().toLowerCase().trim() === userEmail.toLowerCase().trim()) {
      var isActive = (data[i][4] === true || data[i][4] === 'TRUE' || data[i][4] === 'true');
      if (!isActive) throw new Error('Tài khoản không còn hoạt động.');
      var role = data[i][3].toString();
      if (requiredRoles.indexOf(role) === -1) {
        throw new Error('Bạn không có quyền thực hiện thao tác này.');
      }
      return { email: data[i][1].toString(), role: role, fullName: data[i][2].toString() };
    }
  }
  throw new Error('Tài khoản không hợp lệ.');
}

// ─── Stock calculation (realtime from Transactions) ──────────

function calculateStock(productId) {
  var sheet = getSpreadsheet().getSheetByName('Transactions');
  var data  = sheet.getDataRange().getValues();
  var stock = 0;

  for (var i = 1; i < data.length; i++) {
    if (data[i][1].toString().trim() === productId.toString().trim()) {
      var qty  = parseInt(data[i][3]) || 0;
      var type = data[i][2].toString();
      if (type === 'Nhập') stock += qty;
      else if (type === 'Xuất') stock -= qty;
    }
  }
  return stock;
}

// ─── Lookup maps ─────────────────────────────────────────────

function getCategoryMap() {
  var data   = getSpreadsheet().getSheetByName('Categories').getDataRange().getValues();
  var catMap = {};
  for (var i = 1; i < data.length; i++) catMap[data[i][0].toString()] = data[i][1].toString();
  return catMap;
}

function getSupplierMap() {
  var data   = getSpreadsheet().getSheetByName('Suppliers').getDataRange().getValues();
  var supMap = {};
  for (var i = 1; i < data.length; i++) {
    supMap[data[i][0].toString()] = {
      name:  data[i][1].toString(),
      phone: data[i][3].toString(),
      email: data[i][4].toString()
    };
  }
  return supMap;
}

// ─── Products ────────────────────────────────────────────────

function getProducts() {
  var ss     = getSpreadsheet();
  var pRows  = ss.getSheetByName('Products').getDataRange().getValues();
  var catMap = getCategoryMap();
  var supMap = getSupplierMap();
  var result = [];

  for (var i = 1; i < pRows.length; i++) {
    var p          = pRows[i];
    var productId  = p[0].toString();
    var minStock   = parseInt(p[6]) || 0;
    var unitPrice  = parseFloat(p[5]) || 0;
    var curStock   = calculateStock(productId);
    var sup        = supMap[p[3]] || { name: p[3], phone: '', email: '' };

    var status = 'ok';
    if (curStock <= minStock)          status = 'critical';
    else if (curStock <= minStock * 1.5) status = 'warning';

    result.push({
      productId:    productId,
      productName:  p[1].toString(),
      catId:        p[2].toString(),
      catName:      catMap[p[2]] || p[2].toString(),
      supplierId:   p[3].toString(),
      supplierName: sup.name,
      supplierPhone:sup.phone,
      unit:         p[4].toString(),
      unitPrice:    unitPrice,
      minStock:     minStock,
      currentStock: curStock,
      status:       status
    });
  }
  return result;
}

function addProduct(data, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet   = getSpreadsheet().getSheetByName('Products');
  var lastRow = sheet.getLastRow();
  var newId   = 'SP' + String(lastRow).padStart(3, '0');
  sheet.appendRow([newId, data.productName, data.catId, data.supplierId,
                   data.unit, parseFloat(data.unitPrice), parseInt(data.minStock)]);
  return { success: true, productId: newId };
}

function updateProduct(data, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet = getSpreadsheet().getSheetByName('Products');
  var rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].toString() === data.productId.toString()) {
      sheet.getRange(i + 1, 2, 1, 6).setValues([[
        data.productName, data.catId, data.supplierId,
        data.unit, parseFloat(data.unitPrice), parseInt(data.minStock)
      ]]);
      return { success: true };
    }
  }
  throw new Error('Không tìm thấy sản phẩm.');
}

function deleteProduct(productId, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet = getSpreadsheet().getSheetByName('Products');
  var rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].toString() === productId.toString()) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Không tìm thấy sản phẩm.');
}

// ─── Categories ──────────────────────────────────────────────

function getCategories() {
  var data   = getSpreadsheet().getSheetByName('Categories').getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    result.push({ catId: data[i][0].toString(), catName: data[i][1].toString() });
  }
  return result;
}

// ─── Suppliers ───────────────────────────────────────────────

function getSuppliers() {
  var data   = getSpreadsheet().getSheetByName('Suppliers').getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    result.push({
      supplierId:    data[i][0].toString(),
      supplierName:  data[i][1].toString(),
      contactPerson: data[i][2].toString(),
      phone:         data[i][3].toString(),
      email:         data[i][4].toString(),
      address:       data[i][5].toString()
    });
  }
  return result;
}

function addSupplier(data, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet   = getSpreadsheet().getSheetByName('Suppliers');
  var lastRow = sheet.getLastRow();
  var newId   = 'SUP' + String(lastRow).padStart(3, '0');
  sheet.appendRow([newId, data.supplierName, data.contactPerson,
                   data.phone, data.email, data.address]);
  return { success: true, supplierId: newId };
}

function updateSupplier(data, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet = getSpreadsheet().getSheetByName('Suppliers');
  var rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].toString() === data.supplierId.toString()) {
      sheet.getRange(i + 1, 2, 1, 5).setValues([[
        data.supplierName, data.contactPerson, data.phone, data.email, data.address
      ]]);
      return { success: true };
    }
  }
  throw new Error('Không tìm thấy nhà cung cấp.');
}

function deleteSupplier(supplierId, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet = getSpreadsheet().getSheetByName('Suppliers');
  var rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].toString() === supplierId.toString()) {
      sheet.deleteRow(i + 1);
      return { success: true };
    }
  }
  throw new Error('Không tìm thấy nhà cung cấp.');
}

// ─── Transactions ────────────────────────────────────────────

function generateTransId() {
  var ss      = getSpreadsheet();
  var now     = new Date();
  var dateStr = Utilities.formatDate(now, 'Asia/Ho_Chi_Minh', 'yyyyMMdd');
  var data    = ss.getSheetByName('Transactions').getDataRange().getValues();
  var count   = 1;
  for (var i = 1; i < data.length; i++) {
    if (data[i][0].toString().startsWith('TXN' + dateStr)) count++;
  }
  return 'TXN' + dateStr + String(count).padStart(3, '0');
}

function createTransaction(data, userEmail) {
  checkPermission(userEmail, ['admin', 'warehouse_staff']);

  var productId = data.productId.toString();
  var quantity  = parseInt(data.quantity);
  var type      = data.type;

  if (isNaN(quantity) || quantity <= 0) {
    return { success: false, message: 'Số lượng phải lớn hơn 0.' };
  }

  // Validate tồn kho khi xuất
  if (type === 'Xuất') {
    var curStock = calculateStock(productId);
    if (curStock < quantity) {
      return { success: false, message: 'Tồn kho chỉ còn ' + curStock + ', không thể xuất ' + quantity + '.' };
    }
  }

  var sheet   = getSpreadsheet().getSheetByName('Transactions');
  var transId = generateTransId();
  var now     = Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'yyyy-MM-dd HH:mm:ss');

  sheet.appendRow([
    transId, productId, type, quantity,
    data.supplierId || '', data.note || '', userEmail, now
  ]);

  // Tự động gửi cảnh báo nếu tồn kho rơi xuống ≤ Min_Stock sau khi xuất
  if (type === 'Xuất') {
    var newStock  = calculateStock(productId);
    var prodRows  = getSpreadsheet().getSheetByName('Products').getDataRange().getValues();
    for (var i = 1; i < prodRows.length; i++) {
      if (prodRows[i][0].toString() === productId) {
        var minStock = parseInt(prodRows[i][6]) || 0;
        if (newStock <= minStock) {
          _sendAutoAlert(productId, prodRows[i][1].toString(), prodRows[i][4].toString(), newStock, minStock);
        }
        break;
      }
    }
  }

  return { success: true, transId: transId };
}

function getRecentTransactions(limit) {
  var ss      = getSpreadsheet();
  var data    = ss.getSheetByName('Transactions').getDataRange().getValues();
  var prodMap = {};
  var prodRows = ss.getSheetByName('Products').getDataRange().getValues();
  for (var i = 1; i < prodRows.length; i++) prodMap[prodRows[i][0].toString()] = prodRows[i][1].toString();

  var rows   = data.slice(1).reverse().slice(0, limit || 20);
  return rows.map(function(r) {
    return {
      transId:     r[0].toString(),
      productId:   r[1].toString(),
      productName: prodMap[r[1]] || r[1].toString(),
      type:        r[2].toString(),
      quantity:    r[3],
      supplierId:  r[4].toString(),
      note:        r[5].toString(),
      createdBy:   r[6].toString(),
      createdAt:   r[7].toString()
    };
  });
}

// ─── Alerts ──────────────────────────────────────────────────

function getLowStockProducts() {
  return getProducts().filter(function(p) { return p.currentStock <= p.minStock; });
}

function sendAlertEmails(userEmail) {
  checkPermission(userEmail, ['admin', 'warehouse_staff']);

  var lowProducts = getLowStockProducts();
  if (lowProducts.length === 0) {
    return { success: true, message: 'Không có sản phẩm nào cần cảnh báo.' };
  }

  var recipients = _getAlertRecipients();
  if (recipients.length === 0) {
    return { success: false, message: 'Không có người nhận cảnh báo đang hoạt động.' };
  }

  var productList = lowProducts.map(function(p) {
    return '• ' + p.productName + ' [' + p.productId + ']: Còn ' +
           p.currentStock + '/' + p.minStock + ' ' + p.unit +
           ' | NCC: ' + p.supplierName + ' - ' + p.supplierPhone;
  }).join('\n');

  var subject = '⚠️ CẢNH BÁO TỒN KHO — ' + lowProducts.length + ' sản phẩm sắp hết';
  var body    = '⚠️ TỔNG HỢP CẢNH BÁO TỒN KHO\n\n' +
    'Các sản phẩm có tồn kho ≤ mức tối thiểu:\n\n' + productList +
    '\n\nVui lòng kiểm tra và đặt hàng bổ sung!\n\n' +
    '---\nHệ thống Quản lý Kho — Thông báo tự động';

  recipients.forEach(function(email) {
    try { MailApp.sendEmail(email, subject, body); } catch (e) { Logger.log(e); }
  });
  return { success: true, message: 'Đã gửi cảnh báo đến ' + recipients.length + ' người.' };
}

function _getAlertRecipients() {
  var data  = getSpreadsheet().getSheetByName('AlertRecipients').getDataRange().getValues();
  var list  = [];
  for (var i = 1; i < data.length; i++) {
    var active = data[i][2];
    if (active === true || active === 'TRUE' || active === 'true') {
      list.push(data[i][0].toString());
    }
  }
  return list;
}

function _sendAutoAlert(productId, productName, unit, currentStock, minStock) {
  var ss       = getSpreadsheet();
  var catMap   = getCategoryMap();
  var supMap   = getSupplierMap();
  var prodRows = ss.getSheetByName('Products').getDataRange().getValues();
  var catId    = '';
  var supId    = '';

  for (var i = 1; i < prodRows.length; i++) {
    if (prodRows[i][0].toString() === productId) {
      catId = prodRows[i][2].toString();
      supId = prodRows[i][3].toString();
      break;
    }
  }

  var catName = catMap[catId] || catId;
  var sup     = supMap[supId] || { name: supId, phone: 'N/A' };

  var subject = '⚠️ CẢNH BÁO TỒN KHO THẤP: ' + productName;
  var body    =
    '⚠️ CẢNH BÁO TỒN KHO THẤP\n\n' +
    'Sản phẩm: '         + productName    + ' (Mã: ' + productId + ')\n' +
    'Danh mục: '         + catName        + '\n' +
    'Tồn kho hiện tại: ' + currentStock   + ' ' + unit + '\n' +
    'Mức tối thiểu: '    + minStock       + ' ' + unit + '\n' +
    'Nhà cung cấp: '     + sup.name       + ' - SĐT: ' + sup.phone + '\n\n' +
    'Vui lòng liên hệ nhà cung cấp để đặt hàng bổ sung!\n\n' +
    '---\nHệ thống Quản lý Kho — Thông báo tự động';

  _getAlertRecipients().forEach(function(email) {
    try { MailApp.sendEmail(email, subject, body); } catch (e) { Logger.log(e); }
  });
}

// ─── Dashboard ───────────────────────────────────────────────

function getDashboardData() {
  var products = getProducts();
  var ss       = getSpreadsheet();
  var txData   = ss.getSheetByName('Transactions').getDataRange().getValues();
  var catMap   = getCategoryMap();

  // Giao dịch tháng này
  var now        = new Date();
  var monthlyTx  = 0;
  for (var i = 1; i < txData.length; i++) {
    var d = new Date(txData[i][7]);
    if (!isNaN(d) && d.getMonth() === now.getMonth() && d.getFullYear() === now.getFullYear()) {
      monthlyTx++;
    }
  }

  // Tồn kho thấp & tổng giá trị
  var lowCount   = 0;
  var totalValue = 0;
  var catStock   = {};

  products.forEach(function(p) {
    if (p.currentStock <= p.minStock) lowCount++;
    totalValue += p.currentStock * p.unitPrice;

    var cat = p.catName || 'Khác';
    catStock[cat] = (catStock[cat] || 0) + p.currentStock;
  });

  // Top 5 tồn kho nhiều nhất
  var top5 = products.slice()
    .sort(function(a, b) { return b.currentStock - a.currentStock; })
    .slice(0, 5)
    .map(function(p) { return { name: p.productName, stock: p.currentStock }; });

  return {
    totalProducts:       products.length,
    monthlyTransactions: monthlyTx,
    lowStockCount:       lowCount,
    totalValue:          totalValue,
    categoryStock:       catStock,
    top5Products:        top5
  };
}

// ─── Users ───────────────────────────────────────────────────

function getUsers(userEmail) {
  checkPermission(userEmail, ['admin']);
  var data   = getSpreadsheet().getSheetByName('Users').getDataRange().getValues();
  var result = [];
  for (var i = 1; i < data.length; i++) {
    result.push({
      userId:   data[i][0].toString(),
      email:    data[i][1].toString(),
      fullName: data[i][2].toString(),
      role:     data[i][3].toString(),
      active:   (data[i][4] === true || data[i][4] === 'TRUE' || data[i][4] === 'true')
    });
  }
  return result;
}

function addUser(data, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet = getSpreadsheet().getSheetByName('Users');
  var rows  = sheet.getDataRange().getValues();

  for (var i = 1; i < rows.length; i++) {
    if (rows[i][1].toString().toLowerCase() === data.email.toLowerCase()) {
      return { success: false, message: 'Email này đã tồn tại trong hệ thống.' };
    }
  }

  var newId = 'U' + String(rows.length).padStart(3, '0');
  sheet.appendRow([newId, data.email, data.fullName, data.role, true, data.password || '123456']);
  return { success: true, userId: newId };
}

function updateUser(data, userEmail) {
  checkPermission(userEmail, ['admin']);
  var sheet = getSpreadsheet().getSheetByName('Users');
  var rows  = sheet.getDataRange().getValues();
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0].toString() === data.userId.toString()) {
      sheet.getRange(i + 1, 3, 1, 3).setValues([[data.fullName, data.role, data.active]]);
      return { success: true };
    }
  }
  throw new Error('Không tìm thấy người dùng.');
}
