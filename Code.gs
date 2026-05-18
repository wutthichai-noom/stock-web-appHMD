const APP_CONFIG = {
  ADMIN_ID: 'admin',
  ADMIN_PASSWORD: 'admin123',
  SHEETS: {
    PRODUCTS: 'Products',
    CATEGORIES: 'Categories',
    TRANSACTIONS: 'Transactions',
    APPROVALS: 'Approvals',
    SETTINGS: 'Settings',
    APPROVAL_EMAILS: 'ApprovalEmails'
  },
  SESSION_MINUTES: 240
};

function doGet(e) {
  e = e || {};
  const approvalId = e.parameter && e.parameter.approvalId ? String(e.parameter.approvalId).trim() : '';

  if (approvalId) {
    return HtmlService.createHtmlOutput(buildApprovalStandaloneHtml_(approvalId))
      .setTitle('อนุมัติคำขอเบิกสินค้า')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  }

  const template = HtmlService.createTemplateFromFile('Index');
  template.approvalId = '';
  template.approvalMode = '';
  return template.evaluate()
    .setTitle('ระบบสต็อกเบิกเข้า-ออก')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}



function backupSystem() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const timestamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyyMMdd-HHmmss');
    const copy = DriveApp.getFileById(ss.getId()).makeCopy('Backup ระบบสต็อก ' + timestamp);
    return success_({ name: copy.getName(), url: copy.getUrl(), createdAt: now_() });
  } catch (error) {
    return fail_(error);
  }
}

function setupDailyBackupTrigger() {
  try {
    const triggers = ScriptApp.getProjectTriggers();
    const exists = triggers.some(trigger => trigger.getHandlerFunction && trigger.getHandlerFunction() === 'backupSystem');
    if (!exists) ScriptApp.newTrigger('backupSystem').timeBased().everyDays(1).atHour(2).create();
    return success_({ enabled: true });
  } catch (error) {
    return fail_(error);
  }
}


function getSpreadsheetUrl() {
  try {
    return success_({ url: SpreadsheetApp.getActiveSpreadsheet().getUrl() });
  } catch (error) {
    return fail_(error);
  }
}

function setupSystem() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const products = getOrCreateSheet_(ss, APP_CONFIG.SHEETS.PRODUCTS, [
    'id', 'code', 'name', 'categoryId', 'unit', 'stock', 'minStock', 'storageLocation', 'imageUrl', 'note', 'createdAt', 'updatedAt', 'active'
  ]);

  const categories = getOrCreateSheet_(ss, APP_CONFIG.SHEETS.CATEGORIES, [
    'id', 'name', 'description', 'createdAt', 'updatedAt', 'active'
  ]);

  getOrCreateSheet_(ss, APP_CONFIG.SHEETS.TRANSACTIONS, [
    'id', 'documentNo', 'productId', 'type', 'quantity', 'beforeStock', 'afterStock', 'person', 'note', 'createdAt', 'createdBy', 'groupId', 'groupSize'
  ]);

  const settings = getOrCreateSheet_(ss, APP_CONFIG.SHEETS.SETTINGS, [
    'key', 'value'
  ]);

  if (categories.getLastRow() === 1) {
    categories.appendRow([makeId_('CAT'), 'วัสดุสำนักงาน', 'อุปกรณ์สำนักงานทั่วไป', now_(), now_(), true]);
    categories.appendRow([makeId_('CAT'), 'เวชภัณฑ์', 'อุปกรณ์และวัสดุทางการแพทย์', now_(), now_(), true]);
    categories.appendRow([makeId_('CAT'), 'อุปกรณ์ทำความสะอาด', 'วัสดุทำความสะอาดและสุขอนามัย', now_(), now_(), true]);
  }

  if (products.getLastRow() === 1) {
    const catMap = getCategoryMap_();
    products.appendRow([makeId_('PRD'), 'MASK-001', 'หน้ากากอนามัย', findCategoryIdByName_(catMap, 'เวชภัณฑ์'), 'กล่อง', 25, 5, 'คลังหลัก', 'ตัวอย่างสินค้า', now_(), now_(), true]);
    products.appendRow([makeId_('PRD'), 'ALC-001', 'แอลกอฮอล์เจล', findCategoryIdByName_(catMap, 'เวชภัณฑ์'), 'ขวด', 40, 10, 'คลังหลัก', 'ตัวอย่างสินค้า', now_(), now_(), true]);
    products.appendRow([makeId_('PRD'), 'A4-001', 'กระดาษ A4', findCategoryIdByName_(catMap, 'วัสดุสำนักงาน'), 'รีม', 15, 3, 'ชั้นเอกสาร', 'ตัวอย่างสินค้า', now_(), now_(), true]);
  }

  const currentSettings = objectFromRows_(settings.getDataRange().getValues());
  if (!currentSettings.adminUsername) settings.appendRow(['adminUsername', 'admin']);
  if (!currentSettings.adminPasswordHash) settings.appendRow(['ADMIN_PASSWORD', hash_('admin123')]);
  if (!currentSettings.appName) settings.appendRow(['appName', 'ระบบสต็อกเบิกเข้า-ออก']);

  try { setupDailyBackupTrigger(); } catch (e) {}
  getOrCreateSheet_(ss, APP_CONFIG.SHEETS.APPROVALS, [
    'approvalId', 'documentNo', 'status', 'requesterEmail', 'approverEmail', 'witnessEmail', 'requesterName', 'approverName', 'itemsJson', 'requestNote', 'approvalNote', 'createdAt', 'decidedAt', 'groupId'
  ]);

  migrateAdminPasswordSetting_();
  getOrCreateSheet_(ss, APP_CONFIG.SHEETS.APPROVAL_EMAILS, [
    'role', 'name', 'email', 'active', 'note'
  ]);

  SpreadsheetApp.flush();
  return { ok: true, message: 'System setup completed.' };
}

function testSystem() {
  setupSystem();

  const dashboard = getDashboardData();
  if (!dashboard.ok) throw new Error('Dashboard failed');

  const categories = getCategories();
  if (!categories.ok || categories.data.length === 0) throw new Error('Categories failed');

  const products = getProducts({});
  if (!products.ok || products.data.length === 0) throw new Error('Products failed');

  const login = adminLogin('admin', 'admin123');
  if (!login.ok || !login.data || !login.data.token) throw new Error('Admin login failed');

  const productToTest = products.data[0];

  const txIn = createTransaction({
    productId: productToTest.id,
    type: 'IN',
    quantity: 1,
    person: 'System Test',
    note: 'ทดสอบรับเข้า'
  }, login.data.token);
  if (!txIn.ok) throw new Error('Transaction IN failed: ' + txIn.message);

  const txOut = createTransaction({
    productId: productToTest.id,
    type: 'OUT',
    quantity: 1,
    person: 'System Test',
    note: 'ทดสอบเบิกออก'
  }, login.data.token);
  if (!txOut.ok) throw new Error('Transaction OUT failed: ' + txOut.message);

  const history = getTransactions({ limit: 10 });
  if (!history.ok || history.data.length === 0) throw new Error('History failed');

  const logout = adminLogout(login.data.token);
  if (!logout.ok) throw new Error('Logout failed');

  return {
    ok: true,
    message: 'All tests passed.',
    checks: {
      dashboard: true,
      categories: categories.data.length,
      products: products.data.length,
      adminLogin: true,
      receiveTransaction: true,
      issueTransaction: true,
      history: history.data.length,
      logout: true
    }
  };
}


function getInitialData() {
  try {
    const categories = getCategories();
    if (!categories.ok) throw new Error(categories.message);

    const products = getProducts({ limit: 1000 });
    if (!products.ok) throw new Error(products.message);

    const transactions = getTransactions({ limit: 200 });
    if (!transactions.ok) throw new Error(transactions.message);

    const dashboard = getDashboardDataFast_(products.data, categories.data, transactions.data);
    return success_({
      categories: categories.data || [],
      products: products.data || [],
      transactions: transactions.data || [],
      productTotal: products.total || (products.data || []).length,
      dashboard: dashboard
    });
  } catch (error) {
    return fail_(error);
  }
}

function getDashboardDataFast_(products, categories, transactions) {
  const totalStock = products.reduce((sum, item) => sum + Number(item.stock || 0), 0);
  const lowStock = products.filter(item => Number(item.stock || 0) <= Number(item.minStock || 0));
  const recentTransactions = transactions.slice(0, 8);
  const txInCount = recentTransactions.filter(item => item.type === 'IN').length;
  const txOutCount = recentTransactions.filter(item => item.type === 'OUT').length;
  const usageMap = {};

  transactions.filter(item => item.type === 'OUT').forEach(item => {
    if (!usageMap[item.productId]) {
      usageMap[item.productId] = {
        productId: item.productId,
        productName: item.productName,
        categoryName: item.categoryName,
        count: 0,
        totalQuantity: 0
      };
    }
    usageMap[item.productId].count += 1;
    usageMap[item.productId].totalQuantity += Number(item.quantity || 0);
  });

  const frequentUsed = Object.keys(usageMap)
    .map(key => usageMap[key])
    .sort((a, b) => b.count - a.count || b.totalQuantity - a.totalQuantity)
    .slice(0, 5);

  const latest = recentTransactions.length ? recentTransactions[0] : null;

  return {
    summary: {
      productCount: products.length,
      categoryCount: categories.length,
      totalStock: totalStock,
      lowStockCount: lowStock.length,
      recentInCount: txInCount,
      recentOutCount: txOutCount,
      latestTransaction: latest ? {
        productName: latest.productName,
        type: latest.type,
        person: latest.person || latest.createdBy || '-',
        createdAt: latest.createdAt
      } : null
    },
    lowStock: lowStock,
    recentTransactions: recentTransactions,
    frequentUsed: frequentUsed,
    products: products
  };
}


function getDashboardData() {
  try {
    const products = getProducts({}).data;
    const recentTransactions = getTransactions({ limit: 8 }).data;
    const allTransactions = getTransactions({ limit: 1000 }).data;
    const categories = getCategories().data;
    const totalStock = products.reduce((sum, item) => sum + Number(item.stock || 0), 0);
    const lowStock = products.filter(item => Number(item.stock || 0) <= Number(item.minStock || 0));
    const txInCount = recentTransactions.filter(item => item.type === 'IN').length;
    const txOutCount = recentTransactions.filter(item => item.type === 'OUT').length;
    const usageMap = {};

    allTransactions.filter(item => item.type === 'OUT').forEach(item => {
      if (!usageMap[item.productId]) {
        usageMap[item.productId] = {
          productId: item.productId,
          productName: item.productName,
          categoryName: item.categoryName,
          count: 0,
          totalQuantity: 0
        };
      }
      usageMap[item.productId].count += 1;
      usageMap[item.productId].totalQuantity += Number(item.quantity || 0);
    });

    const frequentUsed = Object.keys(usageMap)
      .map(key => usageMap[key])
      .sort((a, b) => b.count - a.count || b.totalQuantity - a.totalQuantity)
      .slice(0, 5);

    const latest = recentTransactions.length ? recentTransactions[0] : null;

    return success_({
      summary: {
        productCount: products.length,
        categoryCount: categories.length,
        totalStock: totalStock,
        lowStockCount: lowStock.length,
        recentInCount: txInCount,
        recentOutCount: txOutCount,
        latestTransaction: latest ? {
          productName: latest.productName,
          type: latest.type,
          person: latest.person || latest.createdBy || '-',
          createdAt: latest.createdAt
        } : null
      },
      lowStock: lowStock,
      recentTransactions: recentTransactions,
      frequentUsed: frequentUsed,
      products: products
    });
  } catch (error) {
    return fail_(error);
  }
}

function getProducts(filters) {
  try {
    filters = filters || {};
    const keyword = String(filters.keyword || '').toLowerCase().trim();
    const categoryId = String(filters.categoryId || '').trim();
    const status = String(filters.status || '').trim();
    const limit = Math.max(0, Number(filters.limit || 0));
    const offset = Math.max(0, Number(filters.offset || 0));

    let allData = cacheGetJson_('products_all_v1');

    if (!allData) {
      const categoryRows = getRows_(APP_CONFIG.SHEETS.CATEGORIES)
        .filter(item => isActiveRow_(item.active));
      const categoryMap = {};
      categoryRows.forEach(item => {
        const id = String(pick_(item, ['id', 'ID', 'รหัสหมวดหมู่'], '')).trim();
        const name = String(pick_(item, ['name', 'categoryName', 'หมวดหมู่', 'ชื่อหมวดหมู่'], id)).trim();
        if (id) categoryMap[id] = name || id;
        if (name) categoryMap[name] = name;
      });

      allData = getRows_(APP_CONFIG.SHEETS.PRODUCTS)
        .filter(item => isActiveRow_(pick_(item, ['active', 'Active', 'ใช้งาน'], '')))
        .map(item => {
          const rawId = String(pick_(item, ['id', 'ID'], '')).trim();
          const code = String(pick_(item, ['code', 'Code', 'รหัสสินค้า', 'รหัส'], '')).trim();
          const name = String(pick_(item, ['name', 'Name', 'productName', 'สินค้า', 'ชื่อสินค้า'], '')).trim();
          const rowNumber = Number(item.__rowNumber || 0);
          const id = rawId || ('ROW-' + rowNumber);
          const category = String(pick_(item, ['categoryId', 'category', 'categoryName', 'หมวดหมู่', 'ประเภท'], '')).trim();
          const categoryName = categoryMap[category] || String(pick_(item, ['categoryName', 'หมวดหมู่', 'ประเภท'], category || '-')).trim();

          return {
            id: id,
            rawId: rawId,
            rowNumber: rowNumber,
            code: code,
            name: name,
            categoryId: category,
            categoryName: categoryName || '-',
            unit: String(pick_(item, ['unit', 'หน่วย'], 'ชิ้น')).trim(),
            stock: safeNumber_(pick_(item, ['stock', 'คงเหลือ', 'จำนวนคงเหลือ', 'จำนวน'], 0), 0),
            minStock: safeNumber_(pick_(item, ['minStock', 'ขั้นต่ำ', 'จุดสั่งซื้อ', 'จำนวนขั้นต่ำ'], 0), 0),
            storageLocation: String(pick_(item, ['storageLocation', 'ตำแหน่งจัดเก็บ', 'ที่จัดเก็บ', 'ที่เก็บ'], '')).trim(),
            imageUrl: String(pick_(item, ['imageUrl', 'รูปสินค้า', 'รูป', 'image'], '')).trim(),
            note: String(pick_(item, ['note', 'หมายเหตุ'], '')).trim(),
            createdAt: safeDateValue_(pick_(item, ['createdAt', 'วันที่สร้าง'], '')),
            updatedAt: safeDateValue_(pick_(item, ['updatedAt', 'วันที่แก้ไข'], '')),
            active: isActiveRow_(pick_(item, ['active', 'Active', 'ใช้งาน'], ''))
          };
        })
        .filter(item => item.name || item.rawId || item.code)
        .sort((a, b) => String(a.code || a.name || '').localeCompare(String(b.code || b.name || ''), 'th', { numeric: true }));

      cachePutJson_('products_all_v1', allData, 45);
    }

    let data = allData.slice();

    if (keyword) {
      data = data.filter(item => {
        const haystack = [
          item.code,
          item.rawId,
          item.id,
          item.name,
          item.categoryId,
          item.categoryName,
          item.unit,
          item.storageLocation,
          item.note
        ].join(' ').toLowerCase();
        return haystack.indexOf(keyword) >= 0;
      });
    }

    if (categoryId) {
      data = data.filter(item => String(item.categoryId || '') === categoryId || String(item.categoryName || '') === categoryId);
    }

    if (status) {
      data = data.filter(item => {
        const stock = safeNumber_(item.stock, 0);
        const minStock = safeNumber_(item.minStock, 0);
        if (status === 'out') return stock <= 0;
        if (status === 'low') return stock > 0 && stock <= minStock;
        if (status === 'normal') return stock > minStock;
        return true;
      });
    }

    const total = data.length;
    const sliced = limit > 0 ? data.slice(offset, offset + limit) : data;

    return success_(sliced, { total: total, offset: offset, limit: limit });
  } catch (error) {
    return fail_(error);
  }
}

function addProduct(payload, token) {
  try {
    requireAdmin_(token);
    validateRequired_(payload.name, 'ชื่อสินค้า');
    validateRequired_(payload.categoryId, 'หมวดหมู่');

    const sheet = getSheet_(APP_CONFIG.SHEETS.PRODUCTS);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const id = makeId_('PRD');
    const item = {
      id: id,
      code: clean_(payload.code || ''),
      name: clean_(payload.name),
      categoryId: clean_(payload.categoryId),
      unit: clean_(payload.unit || 'ชิ้น'),
      stock: Number(payload.stock || 0),
      minStock: Number(payload.minStock || 0),
      storageLocation: clean_(payload.storageLocation || ''),
      imageUrl: clean_(payload.imageUrl || ''),
      note: clean_(payload.note || ''),
      createdAt: now_(),
      updatedAt: now_(),
      active: true
    };

    sheet.appendRow(headers.map(h => item[h] !== undefined ? item[h] : ''));
    clearStockCache_();
    return success_({ id: id });
  } catch (error) {
    return fail_(error);
  }
}

function updateProduct(payload, token) {
  try {
    requireAdmin_(token);
    validateRequired_(payload.id, 'รหัสสินค้า');
    validateRequired_(payload.name, 'ชื่อสินค้า');
    validateRequired_(payload.categoryId, 'หมวดหมู่');

    const sheet = getSheet_(APP_CONFIG.SHEETS.PRODUCTS);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const index = findRowIndexById_(data, payload.id);
    if (index < 0) throw new Error('ไม่พบสินค้า');

    const current = rowToObject_(headers, data[index]);
    current.code = clean_(payload.code || '');
    current.name = clean_(payload.name);
    current.categoryId = clean_(payload.categoryId);
    current.unit = clean_(payload.unit || 'ชิ้น');
    current.stock = Number(payload.stock || 0);
    current.minStock = Number(payload.minStock || 0);
    current.storageLocation = clean_(payload.storageLocation || '');
    current.imageUrl = clean_(payload.imageUrl || '');
    current.note = clean_(payload.note || '');
    current.updatedAt = now_();
    current.active = true;

    sheet.getRange(index + 1, 1, 1, headers.length).setValues([headers.map(h => current[h])]);
    return success_({ id: payload.id });
  } catch (error) {
    return fail_(error);
  }
}

function deleteProduct(id, token) {
  try {
    requireAdmin_(token);
    validateRequired_(id, 'รหัสสินค้า');
    softDeleteById_(APP_CONFIG.SHEETS.PRODUCTS, id);
    clearStockCache_();
    return success_({ id: id });
  } catch (error) {
    return fail_(error);
  }
}

function getCategories() {
  try {
    const cached = cacheGetJson_('categories_v1');
    if (cached) return success_(cached);

    const data = getRows_(APP_CONFIG.SHEETS.CATEGORIES)
      .filter(item => isActiveRow_(item.active))
      .filter(item => String(item.id || '').trim() || String(item.name || '').trim())
      .map(item => {
        item.id = String(item.id || '').trim();
        item.name = String(item.name || '').trim();
        item.note = String(item.note || '').trim();
        return item;
      })
      .sort((a, b) => String(a.name || '').localeCompare(String(b.name || ''), 'th'));

    cachePutJson_('categories_v1', data, 60);
    return success_(data);
  } catch (error) {
    return fail_(error);
  }
}

function addCategory(payload, token) {
  try {
    requireAdmin_(token);
    validateRequired_(payload.name, 'ชื่อหมวดหมู่');
    const sheet = getSheet_(APP_CONFIG.SHEETS.CATEGORIES);
    const id = makeId_('CAT');
    sheet.appendRow([id, clean_(payload.name), clean_(payload.description || ''), now_(), now_(), true]);
    clearStockCache_();
    return success_({ id: id });
  } catch (error) {
    return fail_(error);
  }
}

function updateCategory(payload, token) {
  try {
    requireAdmin_(token);
    validateRequired_(payload.id, 'รหัสหมวดหมู่');
    validateRequired_(payload.name, 'ชื่อหมวดหมู่');

    const sheet = getSheet_(APP_CONFIG.SHEETS.CATEGORIES);
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const index = findRowIndexById_(data, payload.id);
    if (index < 0) throw new Error('ไม่พบหมวดหมู่');

    const current = rowToObject_(headers, data[index]);
    current.name = clean_(payload.name);
    current.description = clean_(payload.description || '');
    current.updatedAt = now_();
    current.active = true;

    sheet.getRange(index + 1, 1, 1, headers.length).setValues([headers.map(h => current[h])]);
    return success_({ id: payload.id });
  } catch (error) {
    return fail_(error);
  }
}

function deleteCategory(id, token) {
  try {
    requireAdmin_(token);
    validateRequired_(id, 'รหัสหมวดหมู่');
    const products = getRows_(APP_CONFIG.SHEETS.PRODUCTS)
      .filter(row => String(row.active) !== 'false' && row.categoryId === id);
    if (products.length > 0) throw new Error('ไม่สามารถลบหมวดหมู่นี้ได้ เพราะยังมีสินค้าอยู่ในหมวดหมู่');
    softDeleteById_(APP_CONFIG.SHEETS.CATEGORIES, id);
    clearStockCache_();
    return success_({ id: id });
  } catch (error) {
    return fail_(error);
  }
}

function createTransaction(payload, token) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    ensureTransactionColumns_();
    return createTransactionInternal_(payload, token, '', 1);
  } catch (error) {
    return fail_(error);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}

function createTransactionBatch(items, token) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    ensureTransactionColumns_();

    if (!Array.isArray(items) || items.length === 0) {
      throw new Error('ยังไม่มีรายการในตะกร้า');
    }

    const groupId = items.length > 1 ? makeId_('GRP') : '';
    const groupSize = items.length > 1 ? items.length : 1;
    const results = [];
    const sameType = items.every(item => item.type === items[0].type);
    const batchDocumentNo = sameType ? makeDocumentNo_(items[0].type) : '';

    items.forEach(item => {
      if (batchDocumentNo) item.documentNo = batchDocumentNo;
      const result = createTransactionInternal_(item, token, groupId, groupSize);
      if (!result.ok) throw new Error(result.message);
      results.push(result.data);
    });

    return success_({
      groupId: groupId,
      groupSize: groupSize,
      items: results
    });
  } catch (error) {
    return fail_(error);
  } finally {
    try { lock.releaseLock(); } catch (e) {}
  }
}


function makeDocumentNo_(type) {
  const prefix = type === 'IN' ? 'IN' : 'OUT';
  const tz = Session.getScriptTimeZone();
  const ym = Utilities.formatDate(new Date(), tz, 'yyyyMM');
  const props = PropertiesService.getScriptProperties();
  const key = 'DOC_' + prefix + '_' + ym;
  const next = Number(props.getProperty(key) || 0) + 1;
  props.setProperty(key, String(next));
  return prefix + '-' + ym + '-' + String(next).padStart(4, '0');
}


function findProductTarget_(productId) {
  const productSheet = getSheet_(APP_CONFIG.SHEETS.PRODUCTS);
  const headers = productSheet.getRange(1, 1, 1, productSheet.getLastColumn()).getValues()[0];
  const idIndex = headers.indexOf('id');
  const stockIndex = headers.indexOf('stock');
  const nameIndex = headers.indexOf('name');

  if (stockIndex < 0) throw new Error('ไม่พบคอลัมน์ stock ในชีต Products');

  const lastRow = productSheet.getLastRow();
  if (lastRow < 2) throw new Error('ไม่พบข้อมูลสินค้า');

  if (String(productId || '').indexOf('ROW-') === 0) {
    const rowNumber = Number(String(productId).replace('ROW-', ''));
    if (!rowNumber || rowNumber < 2 || rowNumber > lastRow) throw new Error('ไม่พบแถวสินค้าที่เลือก');
    return {
      sheet: productSheet,
      headers: headers,
      rowNumber: rowNumber,
      stockIndex: stockIndex,
      name: nameIndex >= 0 ? productSheet.getRange(rowNumber, nameIndex + 1).getValue() : productId
    };
  }

  if (idIndex < 0) throw new Error('ไม่พบคอลัมน์ id ในชีต Products');

  const ids = productSheet.getRange(2, idIndex + 1, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(productId)) {
      const rowNumber = i + 2;
      return {
        sheet: productSheet,
        headers: headers,
        rowNumber: rowNumber,
        stockIndex: stockIndex,
        name: nameIndex >= 0 ? productSheet.getRange(rowNumber, nameIndex + 1).getValue() : productId
      };
    }
  }

  throw new Error('ไม่พบสินค้า');
}


function createTransactionInternal_(payload, createdBy, groupId, groupSize) {
  validateRequired_(payload.productId, 'สินค้า');
  validateRequired_(payload.type, 'ประเภท');
  const quantity = Number(payload.quantity || 0);
  if (!quantity || quantity <= 0) throw new Error('จำนวนต้องมากกว่า 0');

  const target = findProductTarget_(payload.productId);
  const beforeStock = safeNumber_(target.sheet.getRange(target.rowNumber, target.stockIndex + 1).getValue(), 0);
  let afterStock = beforeStock;

  if (payload.type === 'IN') {
    afterStock = beforeStock + quantity;
  } else if (payload.type === 'OUT') {
    if (beforeStock < quantity) throw new Error('สินค้าไม่พอสำหรับเบิกออก: ' + target.name);
    afterStock = beforeStock - quantity;
  } else {
    throw new Error('ประเภทไม่ถูกต้อง');
  }

  target.sheet.getRange(target.rowNumber, target.stockIndex + 1).setValue(afterStock);
  clearStockCache_();

  const txSheet = getSheet_(APP_CONFIG.SHEETS.TRANSACTIONS);
  const headers = txSheet.getRange(1, 1, 1, txSheet.getLastColumn()).getValues()[0];
  const txId = makeId_('TX');
  const documentNo = groupId ? (payload.documentNo || makeDocumentNo_(payload.type)) : makeDocumentNo_(payload.type);
  const item = {
    id: txId,
    documentNo: documentNo,
    productId: payload.productId,
    type: payload.type,
    quantity: quantity,
    beforeStock: beforeStock,
    afterStock: afterStock,
    person: clean_(payload.person || ''),
    note: clean_(payload.note || ''),
    createdAt: now_(),
    createdBy: createdBy,
    groupId: groupId || '',
    groupSize: groupSize || 1
  };

  txSheet.appendRow(headers.map(h => item[h] !== undefined ? item[h] : ''));

  return success_({ id: txId, documentNo: documentNo, beforeStock: beforeStock, afterStock: afterStock, groupId: groupId || '', groupSize: groupSize || 1 });
}

function getTransactions(filters) {
  try {
    ensureTransactionColumns_();
    filters = filters || {};
    const products = getProductMap_();
    const type = String(filters.type || '').trim();
    const productId = String(filters.productId || '').trim();
    const limit = Number(filters.limit || 100);
    const startDate = String(filters.startDate || '').trim();
    const endDate = String(filters.endDate || '').trim();

    let data = getRows_(APP_CONFIG.SHEETS.TRANSACTIONS).map(row => {
      row.productName = products[row.productId] ? products[row.productId].name : 'สินค้าไม่พบ';
      row.categoryName = products[row.productId] ? products[row.productId].categoryName : '-';
      row.quantity = Number(row.quantity || 0);
      row.beforeStock = Number(row.beforeStock || 0);
      row.afterStock = Number(row.afterStock || 0);
      row.groupId = row.groupId || '';
      row.groupSize = Number(row.groupSize || 1);
      return row;
    });

    if (type) data = data.filter(row => row.type === type);
    if (productId) data = data.filter(row => row.productId === productId);

    if (startDate) {
      const start = new Date(startDate + 'T00:00:00');
      data = data.filter(row => new Date(row.createdAt) >= start);
    }

    if (endDate) {
      const end = new Date(endDate + 'T23:59:59');
      data = data.filter(row => new Date(row.createdAt) <= end);
    }

    data.sort((a, b) => new Date(b.createdAt) - new Date(a.createdAt));
    return success_(data.slice(0, limit));
  } catch (error) {
    return fail_(error);
  }
}


function importProducts(items, token) {
  try {
    requireAdmin_(token);
    if (!Array.isArray(items) || !items.length) throw new Error('ไม่พบข้อมูลสำหรับ Import');

    const categoryRows = getRows_(APP_CONFIG.SHEETS.CATEGORIES);
    const categories = {};
    categoryRows.forEach(c => {
      categories[String(c.id || '').trim()] = c.id;
      categories[String(c.name || '').trim().toLowerCase()] = c.id;
    });

    const sheet = getSheet_(APP_CONFIG.SHEETS.PRODUCTS);
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const imported = [];
    const skipped = [];

    items.forEach((raw, index) => {
      const name = clean_(raw.name || raw['สินค้า'] || raw.productName || '');
      if (!name) {
        skipped.push({ row: index + 1, reason: 'ไม่มีชื่อสินค้า' });
        return;
      }

      const categoryInput = clean_(raw.categoryId || raw.category || raw['หมวดหมู่'] || '');
      const categoryId = categories[categoryInput] || categories[categoryInput.toLowerCase()] || categoryInput;
      if (!categoryId) {
        skipped.push({ row: index + 1, reason: 'ไม่พบหมวดหมู่' });
        return;
      }

      const id = makeId_('PRD');
      const item = {
        id: id,
        code: clean_(raw.code || raw['รหัสสินค้า'] || ''),
        name: name,
        categoryId: categoryId,
        unit: clean_(raw.unit || raw['หน่วย'] || 'ชิ้น'),
        stock: Number(raw.stock || raw['คงเหลือ'] || 0),
        minStock: Number(raw.minStock || raw['ขั้นต่ำ'] || 0),
        storageLocation: clean_(raw.storageLocation || raw['ตำแหน่งจัดเก็บ'] || ''),
        imageUrl: clean_(raw.imageUrl || raw['รูปสินค้า'] || ''),
        note: clean_(raw.note || raw['หมายเหตุ'] || ''),
        createdAt: now_(),
        updatedAt: now_(),
        active: true
      };

      sheet.appendRow(headers.map(h => item[h] !== undefined ? item[h] : ''));
      imported.push(item);
    });

    clearStockCache_();
    return success_({ imported: imported.length, skipped: skipped });
  } catch (error) {
    return fail_(error);
  }
}





function forceSetSetting_(sheet, key, value, note) {
  const values = sheet.getDataRange().getValues();
  const headers = values[0] || ['key', 'value', 'note', 'updatedAt'];
  const keyIndex = headers.indexOf('key');
  const valueIndex = headers.indexOf('value');
  const noteIndex = headers.indexOf('note');
  const updatedAtIndex = headers.indexOf('updatedAt');
  if (keyIndex < 0 || valueIndex < 0) return;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][keyIndex]).trim() === String(key)) {
      const row = i + 1;
      sheet.getRange(row, valueIndex + 1).setValue(value);
      if (noteIndex >= 0) sheet.getRange(row, noteIndex + 1).setValue(note || '');
      if (updatedAtIndex >= 0) sheet.getRange(row, updatedAtIndex + 1).setValue(now_());
      return;
    }
  }

  sheet.appendRow([key, value, note || '', now_()]);
}


function ensureSetting_(sheet, key, value, note) {
  const values = sheet.getDataRange().getValues();
  const headers = values[0] || ['key', 'value', 'note', 'updatedAt'];
  const keyIndex = headers.indexOf('key');
  const valueIndex = headers.indexOf('value');
  if (keyIndex < 0 || valueIndex < 0) return;

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][keyIndex]) === String(key)) return;
  }

  sheet.appendRow([key, value, note || '', now_()]);
}

function getSetting_(key, fallback) {
  try {
    const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), APP_CONFIG.SHEETS.SETTINGS, [
      'key', 'value', 'note', 'updatedAt'
    ]);
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) return fallback;
    const headers = values[0];
    const keyIndex = headers.indexOf('key');
    const valueIndex = headers.indexOf('value');
    if (keyIndex < 0 || valueIndex < 0) return fallback;

    for (let i = 1; i < values.length; i++) {
      if (String(values[i][keyIndex]).trim() === String(key)) {
        const value = values[i][valueIndex];
        return value === undefined || value === null || String(value) === '' ? fallback : String(value);
      }
    }
    return fallback;
  } catch (e) {
    return fallback;
  }
}

function setSetting_(key, value, note) {
  const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), APP_CONFIG.SHEETS.SETTINGS, [
    'key', 'value', 'note', 'updatedAt'
  ]);
  const values = sheet.getDataRange().getValues();
  const headers = values[0];
  const keyIndex = headers.indexOf('key');
  const valueIndex = headers.indexOf('value');
  const noteIndex = headers.indexOf('note');
  const updatedAtIndex = headers.indexOf('updatedAt');

  for (let i = 1; i < values.length; i++) {
    if (String(values[i][keyIndex]).trim() === String(key)) {
      const row = i + 1;
      sheet.getRange(row, valueIndex + 1).setValue(value);
      if (noteIndex >= 0) sheet.getRange(row, noteIndex + 1).setValue(note || '');
      if (updatedAtIndex >= 0) sheet.getRange(row, updatedAtIndex + 1).setValue(now_());
      return;
    }
  }

  sheet.appendRow([key, value, note || '', now_()]);
}



function migrateAdminPasswordSetting_() {
  try {
    const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), APP_CONFIG.SHEETS.SETTINGS, [
      'key', 'value', 'note', 'updatedAt'
    ]);
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      forceSetSetting_(sheet, 'ADMIN_ID', 'admin', 'Admin login ID');
      forceSetSetting_(sheet, 'ADMIN_PASSWORD', 'admin123', 'Admin login password plain text');
      return;
    }

    const headers = values[0];
    const keyIndex = headers.indexOf('key');
    const valueIndex = headers.indexOf('value');
    const noteIndex = headers.indexOf('note');
    const updatedAtIndex = headers.indexOf('updatedAt');
    if (keyIndex < 0 || valueIndex < 0) return;

    let hasPlain = false;
    for (let i = 1; i < values.length; i++) {
      const key = String(values[i][keyIndex]).trim();
      if (key === 'ADMIN_PASSWORD') hasPlain = true;
      if (key === 'ADMIN_PASSWORD' || key === 'ADMIN_PASSWORD' || key === 'ADMIN_PASSWORD') {
        const row = i + 1;
        sheet.getRange(row, keyIndex + 1).setValue('ADMIN_PASSWORD');
        if (!String(values[i][valueIndex] || '').trim()) sheet.getRange(row, valueIndex + 1).setValue('admin123');
        if (noteIndex >= 0) sheet.getRange(row, noteIndex + 1).setValue('Admin login password plain text');
        if (updatedAtIndex >= 0) sheet.getRange(row, updatedAtIndex + 1).setValue(now_());
        hasPlain = true;
      }
    }
    if (!hasPlain) forceSetSetting_(sheet, 'ADMIN_PASSWORD', 'admin123', 'Admin login password plain text');
  } catch (e) {}
}


function getAdminId_() {
  return String(getSetting_('ADMIN_ID', 'admin')).trim();
}

function getAdminPassword_() {
  migrateAdminPasswordSetting_();
  return String(getSetting_('ADMIN_PASSWORD', 'admin123')).trim();
}

function adminLogin(payload, legacyPassword) {
  try {
    let id = 'admin';
    let password = '';

    if (typeof payload === 'string') {
      id = String(payload || 'admin').trim();
      password = String(legacyPassword || '').trim();
    } else {
      payload = payload || {};
      id = String(payload.id || payload.username || payload.user || 'admin').trim();
      password = String(payload.password || payload.pass || payload.code || '').trim();
    }

    if (id !== getAdminId_() || password !== getAdminPassword_()) {
      throw new Error('ID หรือรหัสผ่านไม่ถูกต้อง');
    }

    return success_({
      token: makeId_('ADM'),
      role: 'admin',
      name: 'Admin'
    });
  } catch (error) {
    return fail_(error);
  }
}

function adminLogout(token) {
  try {
    if (token) CacheService.getScriptCache().remove('session_' + token);
    return success_({ loggedOut: true });
  } catch (error) {
    return fail_(error);
  }
}

function changeAdminPassword(payload, token) {
  try {
    requireAdmin_(token);
    validateRequired_(payload.newPassword, 'รหัสผ่านใหม่');
    if (String(payload.newPassword).length < 6) throw new Error('รหัสผ่านใหม่ควรมีอย่างน้อย 6 ตัวอักษร');

    const sheet = getSheet_(APP_CONFIG.SHEETS.SETTINGS);
    const data = sheet.getDataRange().getValues();
    const keyIndex = data.findIndex(row => row[0] === 'ADMIN_PASSWORD');

    if (keyIndex < 0) sheet.appendRow(['ADMIN_PASSWORD', hash_(payload.newPassword)]);
    else sheet.getRange(keyIndex + 1, 2).setValue(hash_(payload.newPassword));

    return success_({ changed: true });
  } catch (error) {
    return fail_(error);
  }
}

function getOrCreateSheet_(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  } else {
    const lastColumn = Math.max(sheet.getLastColumn(), headers.length);
    const existingHeaders = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
    const missing = headers.filter(h => existingHeaders.indexOf(h) < 0);
    if (missing.length) {
      const startCol = existingHeaders.filter(Boolean).length + 1;
      sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
    }
  }

  sheet.autoResizeColumns(1, headers.length);
  return sheet;
}

function ensureTransactionColumns_() {
  const sheet = getSheet_(APP_CONFIG.SHEETS.TRANSACTIONS);
  const required = ['id', 'documentNo', 'productId', 'type', 'quantity', 'beforeStock', 'afterStock', 'person', 'note', 'createdAt', 'createdBy', 'groupId', 'groupSize'];
  const lastColumn = Math.max(sheet.getLastColumn(), required.length);
  const existing = sheet.getRange(1, 1, 1, lastColumn).getValues()[0];
  const missing = required.filter(h => existing.indexOf(h) < 0);
  if (missing.length) {
    const startCol = existing.filter(Boolean).length + 1;
    sheet.getRange(1, startCol, 1, missing.length).setValues([missing]);
  }
}

function getSheet_(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) throw new Error('ไม่พบชีต ' + name + ' กรุณารัน setupSystem() ก่อน');
  return sheet;
}




function cacheGetJson_(key) {
  try {
    const text = CacheService.getScriptCache().get(key);
    return text ? JSON.parse(text) : null;
  } catch (e) {
    return null;
  }
}

function cachePutJson_(key, value, seconds) {
  try {
    CacheService.getScriptCache().put(key, JSON.stringify(value), seconds || 60);
  } catch (e) {}
}

function clearStockCache_() {
  try {
    CacheService.getScriptCache().removeAll(['categories_v1', 'products_all_v1']);
  } catch (e) {}
}


function pick_(obj, keys, fallback) {
  for (let i = 0; i < keys.length; i++) {
    const key = keys[i];
    if (obj[key] !== undefined && obj[key] !== null && String(obj[key]).trim() !== '') return obj[key];
  }
  return fallback === undefined ? '' : fallback;
}

function isActiveRow_(value) {
  const v = String(value === undefined || value === null ? '' : value).trim().toLowerCase();
  return !(v === 'false' || v === '0' || v === 'no' || v === 'inactive' || v === 'ลบ');
}

function safeNumber_(value, fallback) {
  const n = Number(String(value === undefined || value === null ? '' : value).replace(/,/g, '').trim());
  return isNaN(n) ? (fallback || 0) : n;
}

function safeDateValue_(value) {
  if (value instanceof Date) return value;
  if (!value) return '';
  return value;
}


function getRows_(sheetName) {
  const sheet = getSheet_(sheetName);
  const range = sheet.getDataRange();
  const values = range.getValues();
  if (!values || values.length <= 1) return [];

  const rawHeaders = values[0] || [];
  const headers = rawHeaders.map((h, index) => {
    const name = String(h || '').trim();
    return name || ('__blank_' + index);
  });

  return values.slice(1)
    .filter(row => row.some(cell => String(cell === undefined || cell === null ? '' : cell).trim() !== ''))
    .map((row, rowIndex) => {
      const obj = { __rowNumber: rowIndex + 2 };
      headers.forEach((header, index) => {
        if (header.indexOf('__blank_') === 0) return;
        obj[header] = row[index];
      });
      return obj;
    });
}

function rowToObject_(headers, row) {
  const obj = {};
  headers.forEach((h, i) => obj[h] = row[i]);
  return obj;
}

function objectFromRows_(rows) {
  const obj = {};
  rows.slice(1).forEach(row => {
    if (row[0]) obj[row[0]] = row[1];
  });
  return obj;
}

function getSettings_() {
  return objectFromRows_(getSheet_(APP_CONFIG.SHEETS.SETTINGS).getDataRange().getValues());
}

function getCategoryMap_() {
  const map = {};
  getRows_(APP_CONFIG.SHEETS.CATEGORIES).forEach(row => {
    if (String(row.active) !== 'false') map[row.id] = row;
  });
  return map;
}

function getProductMap_() {
  const categories = getCategoryMap_();
  const map = {};
  getRows_(APP_CONFIG.SHEETS.PRODUCTS).forEach(row => {
    if (String(row.active) !== 'false') {
      row.categoryName = categories[row.categoryId] ? categories[row.categoryId].name : 'ไม่ระบุ';
      map[row.id] = row;
    }
  });
  return map;
}

function findCategoryIdByName_(catMap, name) {
  const ids = Object.keys(catMap);
  const found = ids.find(id => catMap[id].name === name);
  return found || ids[0] || '';
}

function findRowIndexById_(data, id) {
  const headers = data[0];
  const idCol = headers.indexOf('id');
  return data.findIndex((row, index) => index > 0 && String(row[idCol]) === String(id));
}

function softDeleteById_(sheetName, id) {
  const sheet = getSheet_(sheetName);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const index = findRowIndexById_(data, id);
  if (index < 0) throw new Error('ไม่พบข้อมูลที่ต้องการลบ');

  const activeCol = headers.indexOf('active') + 1;
  const updatedCol = headers.indexOf('updatedAt') + 1;
  sheet.getRange(index + 1, activeCol).setValue(false);
  if (updatedCol > 0) sheet.getRange(index + 1, updatedCol).setValue(now_());
}

function isValidSession_(token) {
  if (!token) return false;
  const raw = CacheService.getScriptCache().get('session_' + token);
  if (!raw) return false;
  const session = JSON.parse(raw);
  return Number(session.expiresAt) > Date.now();
}

function requireAdmin_(token) {
  if (!isValidSession_(token)) throw new Error('กรุณาเข้าสู่ระบบแอดมินก่อนดำเนินการ');
}

function validateRequired_(value, label) {
  if (value === undefined || value === null || String(value).trim() === '') {
    throw new Error('กรุณาระบุ' + label);
  }
}

function clean_(value) {
  return String(value || '').trim();
}

function now_() {
  return new Date().toISOString();
}

function makeId_(prefix) {
  return prefix + '-' + Utilities.getUuid().slice(0, 8).toUpperCase();
}

function hash_(text) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
}

function success_(data, meta) {
  const res = { ok: true, data: data };
  if (meta) Object.keys(meta).forEach(key => res[key] = meta[key]);
  return res;
}

function fail_(error) {
  return { ok: false, message: error && error.message ? error.message : String(error) };
}


function createTransactionsBatch(items, token) {
  return createTransactionBatch(items, token);
}


function getWebAppUrl_() {
  try { return ScriptApp.getService().getUrl(); } catch (e) { return ''; }
}

function escapeHtmlEmail_(value) {
  return String(value === undefined || value === null ? '' : value)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function getApprovalSheet_() {
  return getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), APP_CONFIG.SHEETS.APPROVALS, [
    'approvalId', 'documentNo', 'status', 'requesterEmail', 'approverEmail', 'witnessEmail', 'requesterName', 'approverName', 'itemsJson', 'requestNote', 'approvalNote', 'createdAt', 'decidedAt', 'groupId'
  ]);
}

function findApprovalRow_(approvalId) {
  approvalId = String(approvalId || '').trim();
  if (!approvalId) throw new Error('ไม่พบ approvalId');

  const sheet = getApprovalSheet_();
  const lastRow = sheet.getLastRow();
  const lastCol = sheet.getLastColumn();
  if (lastRow < 2) throw new Error('ไม่พบคำขออนุมัติ');

  const headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0].map(h => String(h || '').trim());
  const idIndex = headers.indexOf('approvalId');
  if (idIndex < 0) throw new Error('ไม่พบคอลัมน์ approvalId');

  const finder = sheet.getRange(2, idIndex + 1, lastRow - 1, 1)
    .createTextFinder(approvalId)
    .matchEntireCell(true)
    .findNext();

  if (!finder) throw new Error('ไม่พบคำขออนุมัติ: ' + approvalId);

  const rowNumber = finder.getRow();
  const rowValues = sheet.getRange(rowNumber, 1, 1, lastCol).getValues()[0];
  const data = {};
  headers.forEach((h, idx) => data[h] = rowValues[idx]);
  return { sheet: sheet, headers: headers, rowNumber: rowNumber, data: data };
}

function approvalItemsHtml_(items) {
  return '<table border="1" cellpadding="8" cellspacing="0" style="border-collapse:collapse;width:100%;font-family:Arial,sans-serif;font-size:13px">' +
    '<thead><tr style="background:#f1f5f9"><th align="left">สินค้า</th><th align="left">ประเภท</th><th align="center">จำนวน</th><th align="left">หมายเหตุ</th></tr></thead><tbody>' +
    items.map(item => '<tr><td>' + escapeHtmlEmail_(item.productName || item.name || item.productId || '') + '</td><td>' + (item.type === 'IN' ? 'รับเข้า' : 'เบิกออก') + '</td><td align="center">' + escapeHtmlEmail_(item.quantity || '') + '</td><td>' + escapeHtmlEmail_(item.note || '') + '</td></tr>').join('') +
    '</tbody></table>';
}


function normalizeEmailList_(value) {
  return String(value || '')
    .split(/[,\n;]/)
    .map(v => clean_(v))
    .filter(Boolean)
    .filter((v, idx, arr) => arr.indexOf(v) === idx)
    .join(',');
}

function getApprovalEmailOptions() {
  try {
    const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), APP_CONFIG.SHEETS.APPROVAL_EMAILS, [
      'role', 'name', 'email', 'active', 'note'
    ]);

    const values = sheet.getDataRange().getValues();
    const out = {
      requester: [],
      approver: [],
      witness: []
    };

    if (values.length <= 1) return success_(out);

    const headers = values[0].map(h => String(h || '').trim());
    const roleIndex = headers.indexOf('role');
    const nameIndex = headers.indexOf('name');
    const emailIndex = headers.indexOf('email');
    const activeIndex = headers.indexOf('active');

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const role = String(row[roleIndex] || '').trim().toLowerCase();
      const email = String(row[emailIndex] || '').trim();
      const name = String(row[nameIndex] || '').trim();
      const activeRaw = activeIndex >= 0 ? row[activeIndex] : true;
      const active = activeRaw === true || String(activeRaw).toLowerCase() === 'true' || String(activeRaw) === '1' || String(activeRaw).trim() === '';

      if (!email || !active) continue;

      const item = {
        name: name || email,
        email: email,
        label: (name ? name + ' · ' : '') + email
      };

      if (role === 'requester' || role === 'ผู้ขอเบิก') out.requester.push(item);
      if (role === 'approver' || role === 'ผู้อนุมัติ') out.approver.push(item);
      if (role === 'witness' || role === 'พยาน') out.witness.push(item);
      if (role === 'all' || role === 'ทั้งหมด') {
        out.requester.push(item);
        out.approver.push(item);
        out.witness.push(item);
      }
    }

    return success_(out);
  } catch (error) {
    return fail_(error);
  }
}


function sendWithdrawalApprovalRequest(payload, token) {
  try {
    payload = payload || {};
    const items = Array.isArray(payload.items) ? payload.items : [];
    if (!items.length) throw new Error('ไม่พบรายการในตะกร้า');

    const requesterEmail = normalizeEmailList_(payload.requesterEmail);
    const approverEmail = normalizeEmailList_(payload.approverEmail);
    const witnessEmail = normalizeEmailList_(payload.witnessEmail);

    if (!requesterEmail) throw new Error('กรุณาเลือกเมลผู้ขอเบิก');
    if (!approverEmail) throw new Error('กรุณาเลือกเมลผู้มีอำนาจอนุมัติ');
    if (!witnessEmail) throw new Error('กรุณาเลือกเมลพยาน');

    const outItems = items.filter(item => item.type === 'OUT');
    if (!outItems.length) throw new Error('ส่งอนุมัติได้เฉพาะรายการเบิกออก');

    const approvalId = makeId_('APR');
    const documentNo = makeDocumentNo_('OUT');
    const requesterName = clean_(payload.requesterName || payload.person || '');
    const requestNote = clean_(payload.requestNote || '');

    const sheet = getApprovalSheet_();
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const row = {
      approvalId: approvalId,
      documentNo: documentNo,
      status: 'PENDING',
      requesterEmail: requesterEmail,
      approverEmail: approverEmail,
      witnessEmail: witnessEmail,
      requesterName: requesterName,
      approverName: '',
      itemsJson: JSON.stringify(outItems),
      requestNote: requestNote,
      approvalNote: '',
      createdAt: now_(),
      decidedAt: '',
      groupId: ''
    };
    sheet.appendRow(headers.map(h => row[h] !== undefined ? row[h] : ''));

    const approvalUrl = getWebAppUrl_() + '?approvalId=' + encodeURIComponent(approvalId);
    MailApp.sendEmail({
      to: approverEmail,
      subject: 'คำขออนุมัติเบิกสินค้า ' + documentNo,
      htmlBody: '<div style="font-family:Arial,sans-serif;color:#111827"><h2>คำขออนุมัติเบิกสินค้า</h2>' +
        '<p><b>เลขที่เอกสาร:</b> ' + escapeHtmlEmail_(documentNo) + '</p>' +
        '<p><b>ผู้ขอเบิก:</b> ' + escapeHtmlEmail_(requesterName || requesterEmail) + '</p>' +
        '<p><b>อีเมลผู้ขอเบิก:</b> ' + escapeHtmlEmail_(requesterEmail) + '</p>' +
        '<p><b>ส่งถึงผู้อนุมัติ:</b> ' + escapeHtmlEmail_(approverEmail) + '</p>' +
        '<p><b>หมายเหตุ:</b> ' + escapeHtmlEmail_(requestNote || '-') + '</p>' +
        approvalItemsHtml_(outItems) +
        '<p style="margin-top:18px"><a href="' + approvalUrl + '" style="display:inline-block;background:#477570;color:#fff;padding:12px 18px;border-radius:12px;text-decoration:none;font-weight:bold">เปิดหน้าอนุมัติ</a></p>' +
        '<p style="color:#64748b;font-size:12px">' + approvalUrl + '</p></div>'
    });

    SpreadsheetApp.flush();
    return success_({ approvalId: approvalId, documentNo: documentNo, sentTo: approverEmail });
  } catch (error) {
    return fail_(error);
  }
}

function getApprovalRequest(approvalId) {
  try {
    approvalId = String(approvalId || '').trim();
    if (!approvalId) throw new Error('ไม่พบ approvalId ในลิงก์');

    const found = findApprovalRow_(approvalId);
    const d = found.data || {};
    let items = [];
    try {
      items = JSON.parse(d.itemsJson || '[]');
    } catch (e) {
      items = [];
    }

    return success_({
      approvalId: d.approvalId || approvalId,
      documentNo: d.documentNo || '',
      status: String(d.status || 'PENDING').trim(),
      requesterEmail: d.requesterEmail || '',
      approverEmail: d.approverEmail || '',
      witnessEmail: d.witnessEmail || '',
      requesterName: d.requesterName || '',
      approverName: d.approverName || '',
      requestNote: d.requestNote || '',
      approvalNote: d.approvalNote || '',
      createdAt: safeDateValue_(d.createdAt || ''),
      decidedAt: safeDateValue_(d.decidedAt || ''),
      items: items
    });
  } catch (error) {
    return fail_(error);
  }
}


function buildApprovalPdfHtml_(data, items, decisionText, approverName, approvalNote) {
  const rows = items.map(item => {
    return '<tr>' +
      '<td>' + escapeHtmlEmail_(item.productName || item.name || item.productId || '') + '</td>' +
      '<td>' + (item.type === 'IN' ? 'รับเข้า' : 'เบิกออก') + '</td>' +
      '<td style="text-align:center">' + escapeHtmlEmail_(item.quantity || '') + '</td>' +
      '<td>' + escapeHtmlEmail_(item.note || '') + '</td>' +
    '</tr>';
  }).join('');

  return '<!doctype html><html><head><meta charset="UTF-8">' +
    '<style>@page{size:A4;margin:14mm}*{box-sizing:border-box}body{font-family:Arial,sans-serif;color:#111827;margin:0;background:#fff}.sheet{min-height:269mm;display:flex;flex-direction:column}h1{font-size:22px;margin:0 0 8px}.meta{font-size:13px;color:#475569;margin:4px 0}table{width:100%;border-collapse:collapse;margin-top:18px;font-size:12px}th,td{border:1px solid #cbd5e1;padding:9px;text-align:left;vertical-align:top}th{background:#f1f5f9}.status{display:inline-block;padding:6px 10px;border-radius:999px;background:#dcfce7;color:#15803d;font-weight:700}.sign{display:grid;grid-template-columns:1fr 1fr;gap:40px;margin-top:auto;padding-top:44px}.line{border-top:1px solid #111827;padding-top:8px;text-align:center;min-height:40px}.person-name{font-weight:700;font-size:14px;margin-bottom:28px;text-align:center}</style>' +
    '</head><body><div class="sheet"><div>' +
    '<h1>ใบเบิกออก</h1>' +
    '<div class="meta">เลขที่เอกสาร: ' + escapeHtmlEmail_(data.documentNo || '-') + '</div>' +
    '<div class="meta">สถานะ: <span class="status">' + escapeHtmlEmail_(decisionText || '-') + '</span></div>' +
    '<div class="meta">ผู้ทำรายการ: ' + escapeHtmlEmail_(data.requesterName || data.requesterEmail || '-') + '</div>' +
    '<div class="meta">ผู้อนุมัติ: ' + escapeHtmlEmail_(approverName || data.approverEmail || '-') + '</div>' +
    '<div class="meta">หมายเหตุผู้อนุมัติ: ' + escapeHtmlEmail_(approvalNote || '-') + '</div>' +
    '<table><thead><tr><th>สินค้า</th><th>ประเภท</th><th>จำนวน</th><th>หมายเหตุ</th></tr></thead><tbody>' + rows + '</tbody></table>' +
    '</div><div class="sign">' +
    '<div><div class="person-name">' + escapeHtmlEmail_(data.requesterName || data.requesterEmail || '-') + '</div><div class="line">ผู้ทำรายการ</div></div>' +
    '<div><div class="person-name">' + escapeHtmlEmail_(approverName || data.approverEmail || '-') + '</div><div class="line">ผู้ตรวจสอบ/ผู้รับรอง</div></div>' +
    '</div></div></body></html>';
}

function makeApprovalPdfBlob_(data, items, decisionText, approverName, approvalNote) {
  const html = buildApprovalPdfHtml_(data, items, decisionText, approverName, approvalNote);
  return Utilities.newBlob(html, 'text/html', 'approval.html')
    .getAs(MimeType.PDF)
    .setName('ใบเบิกออก_' + String(data.documentNo || 'document') + '.pdf');
}


function decideApproval(payload) {
  try {
    payload = payload || {};
    const found = findApprovalRow_(payload.approvalId);
    const d = found.data;
    if (String(d.status) !== 'PENDING') throw new Error('คำขอนี้ถูกดำเนินการแล้ว');

    const decision = String(payload.decision) === 'APPROVED' ? 'APPROVED' : 'REJECTED';
    const note = clean_(payload.note || '');
    const approverName = clean_(payload.approverName || payload.approver || d.approverName || d.approverEmail || 'ผู้อนุมัติ');
    const items = JSON.parse(d.itemsJson || '[]');
    let groupId = '';

    if (decision === 'APPROVED') {
      const batch = createTransactionsBatch(items.map(item => {
        item.documentNo = d.documentNo;
        item.person = d.requesterName || d.requesterEmail || item.person || '';
        item.note = item.note || d.requestNote || '';
        item.approverName = approverName;
        return item;
      }), '');
      if (!batch.ok) throw new Error(batch.message);
      groupId = batch.data && batch.data.groupId ? batch.data.groupId : '';
    }

    const setCol = (name, value) => {
      const idx = found.headers.indexOf(name);
      if (idx >= 0) found.sheet.getRange(found.rowNumber, idx + 1).setValue(value);
    };
    setCol('status', decision);
    setCol('approverName', approverName);
    setCol('approvalNote', note);
    setCol('decidedAt', now_());
    setCol('groupId', groupId);

    const decisionText = decision === 'APPROVED' ? 'อนุมัติ' : 'ไม่อนุมัติ';
    const recipients = [d.requesterEmail, d.witnessEmail].filter(Boolean).join(',');
    if (recipients) {
      const mailOptions = {
        to: recipients,
        subject: 'ผลคำขอเบิกสินค้า ' + d.documentNo + ': ' + decisionText,
        htmlBody: '<div style="font-family:Arial,sans-serif;color:#111827"><h2>ผลคำขอเบิกสินค้า: ' + decisionText + '</h2>' +
          '<p><b>เลขที่เอกสาร:</b> ' + escapeHtmlEmail_(d.documentNo) + '</p>' +
          '<p><b>ผู้ขอเบิก:</b> ' + escapeHtmlEmail_(d.requesterName || d.requesterEmail) + '</p>' +
          '<p><b>ผู้อนุมัติ:</b> ' + escapeHtmlEmail_(approverName) + '</p>' +
          '<p><b>หมายเหตุผู้อนุมัติ:</b> ' + escapeHtmlEmail_(note || '-') + '</p>' +
          approvalItemsHtml_(items) + '</div>'
      };

      if (decision === 'APPROVED') {
        mailOptions.attachments = [makeApprovalPdfBlob_(d, items, decisionText, approverName, note)];
      }

      MailApp.sendEmail(mailOptions);
    }

    SpreadsheetApp.flush();
    return success_({ status: decision, documentNo: d.documentNo, approverName: approverName });
  } catch (error) {
    return fail_(error);
  }
}



function updateAdminCredentials(payload, token) {
  try {
    requireAdmin_(token);
    payload = payload || {};
    const adminId = clean_(payload.adminId || payload.id || 'admin');
    const adminPassword = clean_(payload.adminPassword || payload.password || '');

    if (!adminId) throw new Error('กรุณากรอก ID');
    if (!adminPassword) throw new Error('กรุณากรอกรหัสผ่านใหม่');

    setSetting_('ADMIN_ID', adminId, 'Admin login ID');
    setSetting_('ADMIN_PASSWORD', adminPassword, 'Admin login password plain text');
    migrateAdminPasswordSetting_();

    return success_({ updated: true });
  } catch (error) {
    return fail_(error);
  }
}



function resetAdminCredentials() {
  try {
    const sheet = getOrCreateSheet_(SpreadsheetApp.getActiveSpreadsheet(), APP_CONFIG.SHEETS.SETTINGS, [
      'key', 'value', 'note', 'updatedAt'
    ]);
    forceSetSetting_(sheet, 'ADMIN_ID', 'admin', 'Admin login ID');
    forceSetSetting_(sheet, 'ADMIN_PASSWORD', 'admin123', 'Admin login password plain text');
    migrateAdminPasswordSetting_();
    SpreadsheetApp.flush();
    return success_({ adminId: 'admin', reset: true });
  } catch (error) {
    return fail_(error);
  }
}




function buildApprovalStandaloneHtml_(approvalId) {
  approvalId = String(approvalId || '').trim();
  const safeApprovalId = escapeHtmlEmail_(approvalId);

  return `<!doctype html>
<html>
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>อนุมัติคำขอเบิกสินค้า</title>
  <style>
    * { box-sizing: border-box; }
    body {
      margin: 0;
      min-height: 100vh;
      font-family: Arial, sans-serif;
      color: #0f172a;
      background: linear-gradient(135deg, #f8fafc, #eef5f3);
      display: grid;
      place-items: center;
      padding: 24px;
    }
    .card {
      width: min(860px, 100%);
      background: rgba(255,255,255,.86);
      border: 1px solid rgba(226,232,240,.8);
      border-radius: 30px;
      padding: 28px;
      box-shadow: 0 24px 70px rgba(15,23,42,.12);
    }
    h1 { margin: 0 0 22px; font-size: 32px; }
    .meta { margin: 12px 0; font-size: 17px; color: #334155; }
    .items { display: grid; gap: 10px; margin: 26px 0; }
    .item {
      display: flex;
      justify-content: space-between;
      gap: 14px;
      border: 1px solid #e2e8f0;
      border-radius: 18px;
      padding: 14px 16px;
      background: #fff;
      font-weight: 800;
    }
    .item span { color: #64748b; }
    label { display: block; margin: 16px 0 8px; font-weight: 900; }
    input, textarea {
      width: 100%;
      border: 1px solid #e2e8f0;
      border-radius: 18px;
      padding: 16px;
      font-size: 16px;
      background: #fff;
    }
    textarea { min-height: 110px; resize: vertical; }
    .actions { display: flex; gap: 12px; flex-wrap: wrap; margin-top: 22px; }
    button {
      border: 0;
      border-radius: 999px;
      padding: 14px 22px;
      font-size: 16px;
      font-weight: 900;
      cursor: pointer;
    }
    .approve { background: #dcfce7; color: #15803d; border: 1px solid #86efac; }
    .reject { background: #fee2e2; color: #b91c1c; border: 1px solid #fca5a5; }
    .done {
      margin-top: 28px;
      padding: 26px;
      border-radius: 24px;
      background: #dcfce7;
      color: #166534;
      font-size: 30px;
      font-weight: 900;
      text-align: center;
      border: 1px solid #86efac;
    }
    .loading, .error {
      padding: 24px;
      border-radius: 24px;
      background: #f8fafc;
      color: #334155;
      font-size: 18px;
      font-weight: 800;
      text-align: center;
      line-height: 1.7;
    }
    .error { background: #fef2f2; color: #991b1b; border: 1px solid #fca5a5; }
  </style>
</head>
<body>
  <div class="card">
    <h1>อนุมัติคำขอเบิกสินค้า</h1>
    <div id="content" class="loading">กำลังโหลดคำขอ...</div>
  </div>

<script>
  const APPROVAL_ID = '${safeApprovalId}';

  function esc(v) {
    return String(v == null ? '' : v).replace(/[&<>"']/g, function(c) {
      return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];
    });
  }

  function runServer(fn, payload) {
    return new Promise(function(resolve, reject) {
      google.script.run
        .withSuccessHandler(resolve)
        .withFailureHandler(function(err) {
          reject(new Error(err && err.message ? err.message : err));
        })[fn](payload);
    });
  }

  function render(data) {
    const content = document.getElementById('content');
    const status = String(data.status || '').trim().toUpperCase();
    const done = status && status !== 'PENDING';
    const items = data.items || [];

    const itemsHtml = items.map(function(item) {
      return '<div class="item"><strong>' + esc(item.productName || item.name || item.productId || '') + '</strong><span>จำนวน ' + esc(item.quantity || '') + ' · เบิกออก</span></div>';
    }).join('') || '<div class="loading">ไม่พบรายการสินค้าในคำขอนี้</div>';

    const actionHtml = done
      ? '<div class="done">คำขอนี้ถูกดำเนินการแล้ว</div>'
      : '<label>ชื่อผู้อนุมัติ</label><input id="approverName" placeholder="ระบุชื่อผู้อนุมัติ">' +
        '<label>หมายเหตุผู้อนุมัติ</label><textarea id="approvalNote" placeholder="ระบุหมายเหตุ"></textarea>' +
        '<div class="actions"><button class="approve" onclick="submitDecision(\\'APPROVED\\')">อนุมัติ</button><button class="reject" onclick="submitDecision(\\'REJECTED\\')">ไม่อนุมัติ</button></div>';

    content.className = '';
    content.innerHTML =
      '<div class="meta"><b>เลขที่เอกสาร:</b> ' + esc(data.documentNo || '-') + '</div>' +
      '<div class="meta"><b>สถานะ:</b> ' + esc(status || '-') + '</div>' +
      '<div class="meta"><b>ผู้ขอเบิก:</b> ' + esc(data.requesterName || data.requesterEmail || '-') + '</div>' +
      '<div class="items">' + itemsHtml + '</div>' +
      actionHtml;
  }

  async function loadApproval() {
    const content = document.getElementById('content');
    try {
      if (!APPROVAL_ID) throw new Error('ไม่พบ approvalId ในลิงก์');
      const res = await runServer('getApprovalRequest', APPROVAL_ID);
      if (!res || !res.ok) throw new Error((res && res.message) || 'โหลดคำขอไม่สำเร็จ');
      render(res.data || {});
    } catch (error) {
      content.className = 'error';
      content.innerHTML = '<b>โหลดคำขอไม่สำเร็จ</b><br>' + esc(error.message || error) + '<br><br>approvalId: ' + esc(APPROVAL_ID);
    }
  }

  async function submitDecision(decision) {
    const content = document.getElementById('content');
    const note = document.getElementById('approvalNote') ? document.getElementById('approvalNote').value : '';
    const approverName = document.getElementById('approverName') ? document.getElementById('approverName').value.trim() : '';

    content.className = 'loading';
    content.innerHTML = 'กำลังบันทึกผลอนุมัติ...';

    try {
      const res = await runServer('decideApproval', {
        approvalId: APPROVAL_ID,
        decision: decision,
        note: note,
        approverName: approverName
      });
      if (!res || !res.ok) throw new Error((res && res.message) || 'บันทึกผลไม่สำเร็จ');
      await loadApproval();
    } catch (error) {
      content.className = 'error';
      content.innerHTML = '<b>บันทึกผลไม่สำเร็จ</b><br>' + esc(error.message || error);
    }
  }

  loadApproval();
</script>
</body>
</html>`;
}

