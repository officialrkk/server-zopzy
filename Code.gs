/**
 * Zopzy Distributor & Admin Portal - Google Apps Script Backend (Code.gs)
 * 
 * Paste this script in: Extensions > Apps Script in your Google Spreadsheet.
 * Then click "Deploy" > "Manage Deployments" > Edit > New Version > Deploy.
 * Set access to: "Anyone" (Anonymous).
 *
 * Catalog Sheet Headers (13 Columns):
 * A: id
 * B: sellerId
 * C: sku
 * D: name
 * E: category
 * F: type
 * G: unit
 * H: mrp
 * I: price
 * J: stock
 * K: lowStockThreshold
 * L: available
 * M: img_url
 */

var CATALOG_HEADERS = [
  'id',
  'sellerId',
  'sku',
  'name',
  'category',
  'type',
  'unit',
  'mrp',
  'price',
  'stock',
  'lowStockThreshold',
  'available',
  'img_url'
];

var ORDERS_HEADERS = [
  'id',
  'invoiceNo',
  'sellerId',
  'customerName',
  'paymentMode',
  'itemTotal',
  'deliveryFee',
  'handlingFee',
  'discount',
  'grandTotal',
  'itemsJson',
  'status',
  'customerPhone',
  'houseNo',
  'landmark',
  'address1',
  'address2',
  'city',
  'state',
  'pinCode',
  'locationType',
  'deliveryAddress',
  'latitude',
  'longitude',
  'couponCode',
  'createdAt',
  'deliveryPartner',
  'deliveryPartnerPhone',
  'complaint'
];

function getOrCreateSheet(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
  }
  if (sheet.getLastRow() === 0 && headers && headers.length > 0) {
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function getCatalogSheet(ss) {
  var s = ss.getSheetByName('catalog') || ss.getSheetByName('Catalog');
  if (!s) {
    s = getOrCreateSheet(ss, 'catalog', CATALOG_HEADERS);
  } else if (s.getLastRow() === 0) {
    s.appendRow(CATALOG_HEADERS);
    s.getRange(1, 1, 1, CATALOG_HEADERS.length).setFontWeight('bold');
  }
  return s;
}

function getOrdersSheet(ss) {
  var s = ss.getSheetByName('OrderstoDB') || 
          ss.getSheetByName('orderstodb') || 
          ss.getSheetByName('Orders') || 
          ss.getSheetByName('orders');
  if (!s) {
    s = getOrCreateSheet(ss, 'OrderstoDB', ORDERS_HEADERS);
  } else if (s.getLastRow() === 0) {
    s.appendRow(ORDERS_HEADERS);
    s.getRange(1, 1, 1, ORDERS_HEADERS.length).setFontWeight('bold');
  }
  return s;
}

function getUsersSheet(ss) {
  var s = ss.getSheetByName('users') || ss.getSheetByName('Users');
  if (!s) {
    s = getOrCreateSheet(ss, 'users', ['id', 'role', 'name', 'phone', 'email', 'password', 'createdAt']);
  }
  return s;
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var action = (e && e.parameter && e.parameter.action) ? String(e.parameter.action).trim() : '';

  if (!action) {
    return jsonResponse({
      ok: true,
      message: "Zopzy Apps Script Connected",
      usersSheetExists: Boolean(ss.getSheetByName('users') || ss.getSheetByName('Users')),
      ordersSheetExists: Boolean(ss.getSheetByName('OrderstoDB') || ss.getSheetByName('orderstodb') || ss.getSheetByName('Orders') || ss.getSheetByName('orders')),
      catalogSheetExists: Boolean(ss.getSheetByName('catalog') || ss.getSheetByName('Catalog'))
    });
  }

  if (action === 'getCatalog') {
    return jsonResponse({
      ok: true,
      catalog: fetchCatalog(ss)
    });
  }

  if (action === 'getOrders') {
    return jsonResponse({
      ok: true,
      orders: fetchOrders(ss)
    });
  }

  if (action === 'getAll') {
    return jsonResponse({
      ok: true,
      data: {
        catalog: fetchCatalog(ss),
        orders: fetchOrders(ss)
      }
    });
  }

  return jsonResponse({ ok: false, error: "Unknown GET action: " + action });
}

function doPost(e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var data = {};
  try {
    data = JSON.parse(e.postData.contents || '{}');
  } catch (err) {
    return jsonResponse({ ok: false, error: "Invalid JSON body: " + err.message });
  }

  var action = data.action || (e && e.parameter && e.parameter.action) || '';
  var payload = data.payload || data.item || data;

  switch (action) {
    case 'addCatalogItem':
    case 'addItem':
    case 'addCatalog':
      return jsonResponse(handleAddCatalogItem(ss, payload));

    case 'updateCatalogItem':
    case 'updateItem':
      return jsonResponse(handleUpdateCatalogItem(ss, payload));

    case 'deleteCatalogItem':
    case 'deleteItem':
      return jsonResponse(handleDeleteCatalogItem(ss, payload));

    case 'updateOrderStatus':
      return jsonResponse(handleUpdateOrderStatus(ss, payload));

    case 'createOrder':
      return jsonResponse(handleCreateOrder(ss, payload));

    case 'login':
      return jsonResponse(handleLogin(ss, payload));

    case 'register':
      return jsonResponse(handleRegister(ss, payload));

    default:
      return jsonResponse({ ok: false, error: "Unknown POST action: " + action });
  }
}

/**
 * Adds an item to the Catalog sheet with all 13 columns in order:
 * id, sellerId, sku, name, category, type, unit, mrp, price, stock, lowStockThreshold, available, img_url
 */
function handleAddCatalogItem(ss, item) {
  if (!item || (!item.name && !item.sku)) {
    return { ok: false, error: "Item name or SKU is required." };
  }
  var sheet = getCatalogSheet(ss);

  // If sheet is empty, write header row first
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(CATALOG_HEADERS);
    sheet.getRange(1, 1, 1, CATALOG_HEADERS.length).setFontWeight('bold');
  }

  var id = String(item.id || ('ITM-' + Math.floor(1000 + Math.random() * 9000)));
  var sellerId = String(item.sellerId || '');
  var sku = String(item.sku || ('ZOP-' + Math.floor(1000 + Math.random() * 9000)));
  var name = String(item.name || '');
  var category = String(item.category || 'Grocery');
  var type = String(item.type || 'Grocery');
  var unit = String(item.unit || '');
  var mrp = Number(item.mrp) || 0;
  var price = Number(item.price) || mrp;
  var stock = (item.stock !== undefined && item.stock !== null && item.stock !== '') ? Number(item.stock) : 0;
  var lowStockThreshold = (item.lowStockThreshold !== undefined && item.lowStockThreshold !== null) ? Number(item.lowStockThreshold) : 8;
  var available = Boolean(item.available === true || item.available === 'true' || item.available === 1);
  var img_url = String(item.img_url || '');

  // Exact 13 columns matching the header row
  var row = [
    id,
    sellerId,
    sku,
    name,
    category,
    type,
    unit,
    mrp,
    price,
    stock,
    lowStockThreshold,
    available,
    img_url
  ];

  sheet.appendRow(row);
  return { ok: true, message: "Item added to catalog successfully", id: id, sku: sku };
}

/**
 * Updates an existing catalog item in the Catalog sheet by id or sku.
 */
function handleUpdateCatalogItem(ss, item) {
  if (!item || (!item.id && !item.sku)) {
    return { ok: false, error: "Item ID or SKU is required for update." };
  }
  var sheet = getCatalogSheet(ss);
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) {
    return handleAddCatalogItem(ss, item);
  }

  var data = sheet.getDataRange().getValues();
  var idCol = 0;   // Col A: id
  var skuCol = 2;  // Col C: sku
  var targetRowIdx = -1;

  for (var i = 1; i < data.length; i++) {
    var rowId = String(data[i][idCol] || '').trim();
    var rowSku = String(data[i][skuCol] || '').trim();
    if ((item.id && rowId === String(item.id).trim()) || (item.sku && rowSku === String(item.sku).trim())) {
      targetRowIdx = i + 1; // 1-indexed in Google Sheets
      break;
    }
  }

  if (targetRowIdx === -1) {
    return handleAddCatalogItem(ss, item);
  }

  var oldRow = data[targetRowIdx - 1];
  var updatedRow = [
    item.id || oldRow[0],
    item.sellerId !== undefined ? item.sellerId : oldRow[1],
    item.sku || oldRow[2],
    item.name !== undefined ? item.name : oldRow[3],
    item.category !== undefined ? item.category : oldRow[4],
    item.type !== undefined ? item.type : oldRow[5],
    item.unit !== undefined ? item.unit : oldRow[6],
    item.mrp !== undefined ? Number(item.mrp) : oldRow[7],
    item.price !== undefined ? Number(item.price) : oldRow[8],
    item.stock !== undefined ? Number(item.stock) : oldRow[9],
    item.lowStockThreshold !== undefined ? Number(item.lowStockThreshold) : oldRow[10],
    item.available !== undefined ? Boolean(item.available === true || item.available === 'true') : oldRow[11],
    item.img_url !== undefined ? item.img_url : oldRow[12]
  ];

  sheet.getRange(targetRowIdx, 1, 1, 13).setValues([updatedRow]);
  return { ok: true, message: "Item updated successfully", id: item.id || oldRow[0] };
}

/**
 * Deletes or marks an item as deleted from the Catalog sheet.
 */
function handleDeleteCatalogItem(ss, item) {
  if (!item || (!item.id && !item.sku)) {
    return { ok: false, error: "Item ID or SKU required." };
  }
  var sheet = getCatalogSheet(ss);
  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var rowId = String(data[i][0] || '').trim();
    var rowSku = String(data[i][2] || '').trim();
    if ((item.id && rowId === String(item.id).trim()) || (item.sku && rowSku === String(item.sku).trim())) {
      sheet.deleteRow(i + 1);
      return { ok: true, message: "Item removed from catalog." };
    }
  }
  return { ok: true, message: "Item not found in catalog or already removed." };
}

/**
 * Fetches all items from the Catalog sheet mapped to 13 properties.
 */
function fetchCatalog(ss) {
  var sheet = getCatalogSheet(ss);
  if (sheet.getLastRow() <= 1) return [];

  var rows = sheet.getDataRange().getValues();
  var headers = rows[0].map(function(h) { return String(h || '').trim(); });
  var result = [];

  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      if (headers[j]) obj[headers[j]] = row[j];
    }

    var id = String(row[0] || obj.id || ('ITM-' + i)).trim();
    var sku = String(row[2] || obj.sku || id).trim();
    var name = String(row[3] || obj.name || '').trim();
    if (!id && !sku && !name) continue;

    result.push({
      id: id,
      sellerId: String(row[1] || obj.sellerId || '').trim(),
      sku: sku,
      name: name || sku,
      category: String(row[4] || obj.category || 'Grocery').trim(),
      type: String(row[5] || obj.type || 'Grocery').trim(),
      unit: String(row[6] || obj.unit || '').trim(),
      mrp: Number(row[7] !== undefined ? row[7] : obj.mrp) || 0,
      price: Number(row[8] !== undefined ? row[8] : obj.price) || 0,
      stock: Number(row[9] !== undefined && row[9] !== '' ? row[9] : (obj.stock || 0)),
      lowStockThreshold: Number(row[10] || obj.lowStockThreshold || 8),
      available: row[11] === true || String(row[11]).toLowerCase() === 'true' || obj.available === true,
      img_url: String(row[12] || obj.img_url || '').trim()
    });
  }

  return result;
}

/**
 * Updates order status and optionally delivery partner in orders sheet.
 */
function handleUpdateOrderStatus(ss, payload) {
  var orderId = payload.orderId || payload.id;
  var status = payload.status;
  if (!orderId) return { ok: false, error: "Missing orderId." };

  var sheet = getOrdersSheet(ss);
  if (sheet.getLastRow() <= 1) {
    return { ok: true, orderId: orderId, note: "Orders sheet empty" };
  }

  var data = sheet.getDataRange().getValues();
  var headers = data[0].map(function(h) { return String(h || '').trim().toLowerCase(); });
  var idIdx = headers.indexOf('id');
  if (idIdx === -1) idIdx = 0;
  var statusIdx = headers.indexOf('status');
  if (statusIdx === -1) statusIdx = 11; // Column L (12th column)

  var dpIdx = headers.indexOf('deliverypartner');
  if (dpIdx === -1) dpIdx = 27; // Column AB (28th column)

  var dppIdx = headers.indexOf('deliverypartnerphone');
  if (dppIdx === -1) dppIdx = 28; // Column AC (29th column)

  for (var i = 1; i < data.length; i++) {
    if (String(data[i][idIdx]).trim() === String(orderId).trim()) {
      sheet.getRange(i + 1, statusIdx + 1).setValue(status);
      if (payload.deliveryPartner !== undefined) {
        sheet.getRange(i + 1, dpIdx + 1).setValue(payload.deliveryPartner);
      }
      if (payload.deliveryPartnerPhone !== undefined) {
        sheet.getRange(i + 1, dppIdx + 1).setValue(payload.deliveryPartnerPhone);
      }
      return {
        ok: true,
        orderId: orderId,
        status: status,
        deliveryPartner: payload.deliveryPartner,
        deliveryPartnerPhone: payload.deliveryPartnerPhone
      };
    }
  }

  return { ok: true, orderId: orderId, status: status };
}

/**
 * Fetches all orders from orders sheet.
 */
function fetchOrders(ss) {
  var sheet = getOrdersSheet(ss);
  if (sheet.getLastRow() <= 1) return [];

  var rows = sheet.getDataRange().getValues();
  var headers = rows[0].map(function(h) { return String(h || '').trim(); });
  var result = [];

  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    var obj = {};
    for (var j = 0; j < headers.length; j++) {
      if (headers[j]) obj[headers[j]] = row[j];
    }
    if (obj.id || row[0]) {
      result.push(obj);
    }
  }

  return result;
}

function handleCreateOrder(ss, payload) {
  var sheet = getOrdersSheet(ss);
  var orderId = payload.id || ('ZOP-' + Math.floor(10000 + Math.random() * 90000));
  var itemsJson = typeof payload.itemsJson === 'string' ? payload.itemsJson : JSON.stringify(payload.items || []);
  var itemsArr = Array.isArray(payload.items) ? payload.items : [];
  var computedTotal = itemsArr.reduce(function(sum, it) { return sum + (Number(it.price || 0) * Number(it.qty || 1)); }, 0);
  var grandTotal = Number(payload.grandTotal) || computedTotal;

  var rowMap = {
    id: orderId,
    invoiceNo: payload.invoiceNo || ('INV-' + orderId),
    sellerId: payload.sellerId || '',
    customerName: payload.customerName || '',
    paymentMode: payload.paymentMode || 'COD',
    itemTotal: Number(payload.itemTotal) || computedTotal,
    deliveryFee: Number(payload.deliveryFee) || 0,
    handlingFee: Number(payload.handlingFee) || 0,
    discount: Number(payload.discount) || 0,
    grandTotal: grandTotal,
    itemsJson: itemsJson,
    status: payload.status || 'CONFIRMED',
    customerPhone: payload.customerPhone || '',
    houseNo: payload.houseNo || '',
    landmark: payload.landmark || '',
    address1: payload.address1 || '',
    address2: payload.address2 || '',
    city: payload.city || '',
    state: payload.state || '',
    pinCode: payload.pinCode || '',
    locationType: payload.locationType || 'Home',
    deliveryAddress: payload.deliveryAddress || payload.area || '',
    latitude: payload.latitude || '',
    longitude: payload.longitude || '',
    couponCode: payload.couponCode || '',
    createdAt: payload.createdAt || new Date().toISOString(),
    deliveryPartner: payload.deliveryPartner || '',
    deliveryPartnerPhone: payload.deliveryPartnerPhone || '',
    complaint: payload.complaint || ''
  };

  var lastRow = sheet.getLastRow();
  var headers = lastRow > 0 ? sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function(h) { return String(h || '').trim(); }) : ORDERS_HEADERS;

  var row = headers.map(function(header) {
    return rowMap[header] !== undefined ? rowMap[header] : (payload[header] !== undefined ? payload[header] : '');
  });

  sheet.appendRow(row);
  return { ok: true, orderId: orderId };
}

function handleLogin(ss, payload) {
  var sheet = getUsersSheet(ss);
  var rows = sheet.getDataRange().getValues();
  var identity = String(payload.identity || payload.email || payload.phone || '').trim().toLowerCase();
  var password = String(payload.password || '').trim();

  for (var i = 1; i < rows.length; i++) {
    var email = String(rows[i][4] || '').trim().toLowerCase();
    var phone = String(rows[i][3] || '').trim();
    var pass = String(rows[i][5] || '').trim();
    if ((email === identity || phone === identity) && pass === password) {
      return {
        ok: true,
        user: {
          id: rows[i][0],
          role: rows[i][1],
          name: rows[i][2],
          phone: rows[i][3],
          email: rows[i][4]
        }
      };
    }
  }
  return { ok: false, error: "Invalid phone/email or password." };
}

function handleRegister(ss, payload) {
  var sheet = getUsersSheet(ss);
  var id = payload.id || ('SEL-' + Math.floor(1000 + Math.random() * 9000));
  var row = [
    id,
    payload.role || 'seller',
    payload.ownerName || payload.name || '',
    payload.phone || '',
    payload.email || '',
    payload.password || '',
    new Date().toISOString()
  ];
  sheet.appendRow(row);
  return { ok: true, id: id };
}
