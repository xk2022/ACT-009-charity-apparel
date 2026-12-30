/**
 * ACT-009｜3501 × 3502 十週年公益服裝義賣
 * 請建立專用的 Apps Script 專案（獨立式或綁定本試算表），貼上全部內容。
 * 請勿覆蓋原 ACT-009 活動報名專案。
 * 扣除製作成本後餘款全數捐贈桃園市推廣動物保護協會。
 * 先執行 setupSheet() 完成授權與初始化，再部署為網頁應用程式。
 */
const DEFAULT_SPREADSHEET_ID = '1ygaHj7AEzHMg0Hcz6HAdhSQjuwcH97dpai3V8_P_LBs';
const SHEET_NAME = '公益服裝認購紀錄';
const SUMMARY_SHEET_NAME = '即時統計總覽';
const DETAIL_SHEET_NAME = '尺寸明細統計';
const DETAIL_HEADERS = ['訂單編號', '提交時間(台北)', '認購類型', '款式', '尺寸', '件數'];
const SET_TYPE = '整套';
const SINGLE_TYPE = '單件隨機';
const RANDOM_DESIGN = '單件隨機款式';
const HEADERS = [
  '訂單編號', '提交時間(台北)', '姓名', '所屬社/單位', '身分', '手機', 'Email',
  '整套組數(5件$3000)', '整套尺寸明細', '單件隨機數量($600)', '單件尺寸明細',
  '總件數', '總金額(NT$)', '取貨方式', '收件地址', '匯款後五碼', '備註', '對帳狀態'
];
const SIZES = ['S', 'M', 'L', 'XL', '2XL', '3XL', '4XL'];
// 保留舊訂單的 XS，僅供既有紀錄統計與重試。
const LEGACY_SIZES = ['XS', 'S', 'M', 'L', 'XL', '2XL', '3XL'];
const STORED_SIZES = ['XS'].concat(SIZES);
const LEGACY_SUMMARY_HEADER = 'XS（舊訂單）';
const DESIGNS = [
  ['club', '社務服務'],
  ['vocational', '職業服務'],
  ['community', '社區服務'],
  ['international', '國際服務'],
  ['mystery', '十週年隱藏款']
];
const SET_PRICE = 3000;
const SINGLE_PRICE = 600;
const PICKUP = 'ACT-009 新春聯誼晚宴現場領取';
const SHIP = '郵寄配送';
const TIME_ZONE = 'Asia/Taipei';

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function fail_(message) {
  const error = new Error(message);
  error.userFacing = true;
  throw error;
}

function spreadsheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const active = SpreadsheetApp.getActiveSpreadsheet();
  if (active) return active;
  return SpreadsheetApp.openById(DEFAULT_SPREADSHEET_ID);
}

function checkHeaders_(sheet) {
  if (sheet.getLastColumn() < HEADERS.length) throw new Error('認購工作表欄位不完整。');
  const actual = sheet.getRange(1, 1, 1, HEADERS.length).getDisplayValues()[0];
  if (HEADERS.some((h, i) => actual[i] !== h)) {
    throw new Error('「' + SHEET_NAME + '」欄位與預期不符，已停止寫入以避免覆蓋資料。');
  }
}

function ensureSheet_(book) {
  let sheet = book.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0 && sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    sheet.getRange(1, 1, 1, HEADERS.length)
      .setBackground('#0a1330').setFontColor('#f3dca4')
      .setFontWeight('bold').setWrap(true);
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, HEADERS.length, 140);
    sheet.setColumnWidth(1, 260);
    sheet.setColumnWidth(9, 360);
    sheet.setColumnWidth(15, 280);
  }
  checkHeaders_(sheet);
  return sheet;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) fail_('目前認購人數較多，請稍後重試。');
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

/** 在 Apps Script 編輯器中手動執行一次；重複執行不會清除既有訂單。 */
function setupSheet() {
  return withLock_(() => {
    const book = spreadsheet_();
    const sheet = ensureSheet_(book);
    const details = ensureDetailSheet_(book);
    rebuildDetails_(sheet, details);
    ensureSummarySheet_(book);
    PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', book.getId());
    SpreadsheetApp.flush();
    console.log('已完成初始化：' + sheet.getName());
    return sheet.getName();
  });
}

/** 健康檢查，不回傳任何訂單或個人資料。 */
function doGet(e) {
  try {
    const book = spreadsheet_();
    const sheet = book.getSheetByName(SHEET_NAME);
    if (!sheet) return json_({ok:false, service:'ACT-009 charity apparel', error:'工作表尚未初始化'});
    checkHeaders_(sheet);
    return json_({ok:true, service:'ACT-009 charity apparel', sheet:SHEET_NAME, timeZone:TIME_ZONE, sizes:SIZES});
  } catch (err) {
    console.error(err);
    return json_({ok:false, service:'ACT-009 charity apparel', error:'服務尚未完成設定'});
  }
}

function text_(value, label, max, required, multiline) {
  if (value !== undefined && value !== null && typeof value !== 'string') {
    fail_(label + '格式不正確。');
  }
  const text = String(value == null ? '' : value).trim();
  if (required && !text) fail_('請填寫' + label + '。');
  if (text.length > max) fail_(label + '字數過長。');
  const controls = multiline ? /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/ : /[\u0000-\u001f\u007f]/;
  if (controls.test(text)) fail_(label + '包含不允許的字元。');
  return text;
}

function object_(value, label) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) fail_(label + '格式不正確。');
  return value;
}

function phone_(value) {
  let phone = text_(value, '手機', 20, true).replace(/[\s()-]/g, '');
  if (/^\+8869\d{8}$/.test(phone)) phone = '0' + phone.slice(4);
  if (!/^09\d{8}$/.test(phone)) fail_('手機號碼格式不正確。');
  return phone;
}

function orderId_(value) {
  const id = text_(value, '訂單編號', 40, true);
  if (!/^ACT009-\d{8}-[A-F0-9]{16}$/.test(id)) fail_('訂單編號格式不正確。');
  return id;
}

function remittance_(value, required) {
  const digits = text_(value, '匯款後五碼', 5, required);
  if (digits && !/^\d{5}$/.test(digits)) fail_('匯款後五碼須為五位數字。');
  return digits;
}

function validate_(data, allowedSizes) {
  const acceptedSizes = allowedSizes || SIZES;
  object_(data, '訂單資料');
  if (data.website) fail_('無法送出此表單。');
  if (data.consent !== true) fail_('請同意個人資料使用說明。');

  const customer = object_(data.customer, '訂購人資料');
  const name = text_(customer.name, '姓名', 50, true);
  const organization = text_(customer.organization, '所屬社/單位', 80, true);
  const identity = text_(customer.identity, '身分', 50, true);
  const phone = phone_(customer.phone);
  const email = text_(customer.email, 'Email', 120, true);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) fail_('Email 格式不正確。');

  if (!Array.isArray(data.sets) || data.sets.length > 10) fail_('整套組數須為 0 至 10 組。');
  const setDetails = data.sets.map((set, i) => {
    object_(set, '整套尺寸');
    return '第' + (i + 1) + '組：' + DESIGNS.map(d => {
      if (acceptedSizes.indexOf(set[d[0]]) === -1) fail_('整套尺寸不正確。');
      return d[1] + '=' + set[d[0]];
    }).join('、');
  }).join('；');

  const singles = object_(data.singles, '單件尺寸');
  Object.keys(singles).forEach(size => {
    if (acceptedSizes.indexOf(size) === -1) fail_('單件尺寸不正確。');
  });
  let singleCount = 0;
  const singleDetails = [];
  acceptedSizes.forEach(size => {
    const qty = singles[size] === undefined ? 0 : singles[size];
    if (!Number.isInteger(qty) || qty < 0 || qty > 50) fail_('單件數量不正確。');
    singleCount += qty;
    if (qty > 0) singleDetails.push(size + ' × ' + qty);
  });

  const setCount = data.sets.length;
  const totalItems = setCount * 5 + singleCount;
  const totalAmount = setCount * SET_PRICE + singleCount * SINGLE_PRICE;
  if (totalItems === 0) fail_('請至少選擇一項服飾。');

  // 金額一律由後端重新計算；前端金額不一致時拒絕寫入。
  if ((data.totalAmount !== undefined && data.totalAmount !== totalAmount) ||
      (data.totalItems !== undefined && data.totalItems !== totalItems) ||
      (data.setCount !== undefined && data.setCount !== setCount) ||
      (data.singleCount !== undefined && data.singleCount !== singleCount)) {
    fail_('訂單數量或金額不一致，請重新整理後再試。');
  }

  // 新版使用 pickupMethod／shippingAddress；保留舊版頁面的 delivery 相容性。
  let pickupMethod, shippingAddress;
  if (data.pickupMethod !== undefined) {
    pickupMethod = text_(data.pickupMethod, '取貨方式', 100, true);
    shippingAddress = data.shippingAddress;
  } else {
    const legacy = object_(data.delivery, '取貨方式');
    pickupMethod = legacy.method;
    shippingAddress = legacy.address;
    if (pickupMethod === 'ACT-009 晚宴現場領取') pickupMethod = PICKUP;
    if (pickupMethod === '寄送地址') pickupMethod = SHIP;
  }
  if ([PICKUP, SHIP].indexOf(pickupMethod) === -1) fail_('取貨方式不正確。');
  const address = pickupMethod === SHIP ? text_(shippingAddress, '收件地址', 200, true) : '';
  const remittance = remittance_(data.remittance, false);
  const notes = text_(data.notes, '備註', 500, false, true);

  let id;
  if (data.orderId) id = orderId_(data.orderId);
  else {
    id = 'ACT009-' + Utilities.formatDate(new Date(), TIME_ZONE, 'yyyyMMdd') + '-' +
      Utilities.getUuid().replace(/-/g, '').slice(0, 16).toUpperCase();
  }

  return [
    id,
    Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd HH:mm:ss'),
    name, organization, identity, phone, email,
    setCount, setDetails, singleCount, singleDetails.join('、'),
    totalItems, totalAmount, pickupMethod, address, remittance, notes,
    remittance ? '待核款' : '待匯款'
  ];
}

// 防止試算表公式注入；數字欄位保留為數值，方便加總。
function safe_(value) {
  if (typeof value !== 'string') return value;
  return /^[\s]*[=+\-@＝＋－＠]/.test(value) || value.charAt(0) === "'" ? "'" + value : value;
}

function unsafelyDisplay_(value) {
  return String(value == null ? '' : value);
}

function findRow_(sheet, id) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const ids = sheet.getRange(2, 1, last - 1, 1).getDisplayValues();
  for (let i = 0; i < ids.length; i++) {
    if (ids[i][0] === id) return i + 2;
  }
  return 0;
}

function normalizeStored_(value) {
  const s = unsafelyDisplay_(value);
  // 若試算表保留了防公式用的單引號，比對時移除。
  return /^'(?:[\s]*[=+\-@＝＋－＠]|')/.test(s) ? s.slice(1) : s;
}

function createOrder_(sheet, data) {
  let legacyRetry = false;
  if (data && !Array.isArray(data) && typeof data === 'object' && data.orderId) {
    legacyRetry = findRow_(sheet, orderId_(data.orderId)) !== 0;
  }
  const row = validate_(data, legacyRetry ? LEGACY_SIZES.concat(['4XL']) : SIZES);
  const existing = findRow_(sheet, row[0]);
  if (existing) {
    const old = sheet.getRange(existing, 1, 1, HEADERS.length).getDisplayValues()[0];
    // 時間、後五碼及對帳狀態可能在重試前已更新，其餘內容須一致。
    const same = row.every((v, i) => {
      if (i === 1 || i === 15 || i === 17) return true;
      return normalizeStored_(old[i]) === String(v);
    });
    if (!same) fail_('此訂單編號已存在，但內容不同，請聯絡主辦單位。');
    // 若前次主紀錄已寫入但尺寸明細未完成，重試時補齊，不重複新增。
    syncOrderDetails_(sheet.getParent(), old);
    return {ok:true, orderId:row[0], duplicate:true};
  }

  const details = ensureDetailSheet_(sheet.getParent());
  const detailRows = sizeDetails_(row);
  const next = sheet.getLastRow() + 1;
  if (next > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), Math.max(100, next - sheet.getMaxRows()));
  const range = sheet.getRange(next, 1, 1, HEADERS.length);
  const numeric = [7, 9, 11, 12];
  range.setNumberFormats([HEADERS.map((h, i) => numeric.indexOf(i) >= 0 ? '0' : '@')]);
  range.setValues([row.map(safe_)]);
  appendDetails_(details, detailRows);
  SpreadsheetApp.flush();
  return {ok:true, orderId:row[0]};
}

function updateRemittance_(sheet, data) {
  const id = orderId_(data.orderId);
  const phone = phone_(data.phone);
  const digits = remittance_(data.remittance, true);
  const row = findRow_(sheet, id);
  if (!row) fail_('找不到相符的訂單，請聯絡主辦單位。');
  const values = sheet.getRange(row, 1, 1, HEADERS.length).getDisplayValues()[0];
  if (values[5] !== phone) fail_('找不到相符的訂單，請聯絡主辦單位。');
  if (values[15] === digits) return {ok:true, orderId:id};
  if (values[17] !== '待匯款' || values[15]) {
    fail_('此訂單已登記匯款資料或已進入對帳，如需修改請聯絡主辦單位。');
  }
  sheet.getRange(row, 16).setNumberFormat('@').setValue(digits);
  sheet.getRange(row, 18).setValue('待核款');
  SpreadsheetApp.flush();
  return {ok:true, orderId:id};
}

function doPost(e) {
  try {
    if (!e || !e.postData || typeof e.postData.contents !== 'string') fail_('缺少訂單資料。');
    if (e.postData.contents.length > 30000) fail_('訂單資料過大。');
    let data;
    try {
      data = JSON.parse(e.postData.contents);
    } catch (err) {
      fail_('訂單資料不是有效的 JSON。');
    }
    object_(data, '訂單資料');
    const action = data.action || 'createOrder';
    if (action !== 'createOrder' && action !== 'updateRemittance') fail_('不支援的操作。');

    return withLock_(() => {
      const book = spreadsheet_();
      const sheet = ensureSheet_(book);
      ensureDetailSheet_(book);
      ensureSummarySheet_(book);
      const result = action === 'createOrder' ? createOrder_(sheet, data) : updateRemittance_(sheet, data);
      return json_(result);
    });
  } catch (err) {
    if (!err.userFacing) console.error(err);
    return json_({ok:false, error:err.userFacing ? err.message : '系統暫時無法處理，請稍後重試或聯絡主辦單位。'});
  }
}

// ---------- 尺寸明細統計 ----------

function ensureDetailSheet_(book) {
  let sheet = book.getSheetByName(DETAIL_SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(DETAIL_SHEET_NAME);
  if (sheet.getLastRow() === 0 && sheet.getLastColumn() === 0) {
    const header = sheet.getRange(1, 1, 1, DETAIL_HEADERS.length);
    header.setValues([DETAIL_HEADERS])
      .setBackground('#0a1330').setFontColor('#f3dca4')
      .setFontWeight('bold').setWrap(true);
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, DETAIL_HEADERS.length, 140);
    sheet.setColumnWidth(1, 260);
    sheet.setColumnWidth(2, 180);
  }
  const actual = sheet.getLastColumn() >= DETAIL_HEADERS.length
    ? sheet.getRange(1, 1, 1, DETAIL_HEADERS.length).getDisplayValues()[0] : [];
  if (DETAIL_HEADERS.some((h, i) => actual[i] !== h)) {
    throw new Error('「' + DETAIL_SHEET_NAME + '」欄位與預期不符，已停止寫入以避免覆蓋資料。');
  }
  return sheet;
}

// 由主紀錄的尺寸欄位展開；同一訂單、同款式、同尺寸合併為一列。
function sizeDetails_(row) {
  const counts = {};
  const result = [];
  function add(type, design, size, qty) {
    if (STORED_SIZES.indexOf(size) === -1 || !Number.isInteger(qty) || qty <= 0) {
      throw new Error('訂單 ' + row[0] + ' 的尺寸明細格式不正確。');
    }
    const key = type + '|' + design + '|' + size;
    if (counts[key] === undefined) {
      counts[key] = result.length;
      result.push([String(row[0]), String(row[1]), type, design, size, qty]);
    } else {
      result[counts[key]][5] += qty;
    }
  }

  const setText = String(row[8] || '');
  if (setText) {
    setText.split('；').forEach(group => {
      const match = /^第\d+組：(.+)$/.exec(group);
      if (!match) throw new Error('訂單 ' + row[0] + ' 的整套尺寸明細格式不正確。');
      const parts = match[1].split('、');
      if (parts.length !== DESIGNS.length) throw new Error('訂單 ' + row[0] + ' 的整套款式不完整。');
      parts.forEach((part, i) => {
        const prefix = DESIGNS[i][1] + '=';
        if (part.indexOf(prefix) !== 0) throw new Error('訂單 ' + row[0] + ' 的整套款式不正確。');
        add(SET_TYPE, DESIGNS[i][1], part.slice(prefix.length), 1);
      });
    });
  }

  const singleText = String(row[10] || '');
  if (singleText) {
    singleText.split('、').forEach(part => {
      const match = /^(XS|S|M|L|XL|2XL|3XL|4XL) × (\d+)$/.exec(part);
      if (!match) throw new Error('訂單 ' + row[0] + ' 的單件尺寸明細格式不正確。');
      add(SINGLE_TYPE, RANDOM_DESIGN, match[1], Number(match[2]));
    });
  }

  const total = result.reduce((sum, item) => sum + item[5], 0);
  if (total !== Number(row[11])) throw new Error('訂單 ' + row[0] + ' 的尺寸明細件數與總件數不符。');
  return result;
}

function writeDetails_(sheet, start, rows) {
  if (!rows.length) return;
  const end = start + rows.length - 1;
  if (end > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), Math.max(100, end - sheet.getMaxRows()));
  const range = sheet.getRange(start, 1, rows.length, DETAIL_HEADERS.length);
  range.setNumberFormats(rows.map(() => ['@', '@', '@', '@', '@', '0']));
  range.setValues(rows);
}

function appendDetails_(sheet, rows) {
  writeDetails_(sheet, Math.max(1, sheet.getLastRow()) + 1, rows);
}

function mainOrders_(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, HEADERS.length).getDisplayValues()
    .filter(row => String(row[0]).trim() !== '');
}

function syncOrderDetails_(book, order) {
  const details = ensureDetailSheet_(book);
  const expected = sizeDetails_(order);
  const last = details.getLastRow();
  const existing = last < 2 ? [] : details.getRange(2, 1, last - 1, DETAIL_HEADERS.length)
    .getDisplayValues().filter(row => row[0] === String(order[0]));
  const normalize = rows => JSON.stringify(rows.map(row => row.map(String)));
  if (normalize(existing) === normalize(expected)) return;
  rebuildDetails_(book.getSheetByName(SHEET_NAME), details);
}

function rebuildDetails_(sheet, details) {
  const rows = [];
  mainOrders_(sheet).forEach(order => {
    sizeDetails_(order).forEach(item => rows.push(item));
  });
  // 先完成所有解析，再覆寫明細；主紀錄不受影響。
  const last = details.getLastRow();
  writeDetails_(details, 2, rows);
  if (last > rows.length + 1) {
    details.getRange(rows.length + 2, 1, last - rows.length - 1, DETAIL_HEADERS.length).clearContent();
  }
}

/** 手動刪除或修正主紀錄後，可在編輯器執行此函式重建尺寸明細。 */
function rebuildSizeDetails() {
  return withLock_(() => {
    const book = spreadsheet_();
    const sheet = ensureSheet_(book);
    rebuildDetails_(sheet, ensureDetailSheet_(book));
    SpreadsheetApp.flush();
  });
}

// ---------- 即時統計總覽 ----------

function summaryLayout_() {
  const O = "'" + SHEET_NAME + "'!";
  const D = "'" + DETAIL_SHEET_NAME + "'!";
  const o = col => O + '$' + col + '$2:$' + col;
  const d = col => D + '$' + col + '$2:$' + col;
  const rows = [];
  const put = (n, values) => {
    while (rows.length < n) rows.push([]);
    rows[n - 1] = values;
  };

  put(1, ['ACT-009｜3501 × 3502 十週年公益服裝認購統計']);
  put(2, ['本頁以公式自動統計；請勿覆寫公式。']);
  put(4, ['總覽指標', '數值']);
  put(5, ['總訂單數', '=COUNTA(' + o('A') + ')']);
  put(6, ['整套組數（5件$3,000）', '=SUM(' + o('H') + ')']);
  put(7, ['單件隨機數量（$600）', '=SUM(' + o('J') + ')']);
  put(8, ['總認購件數', '=SUM(' + o('L') + ')']);
  put(9, ['總應收金額（NT$）', '=SUM(' + o('M') + ')']);

  put(11, ['對帳狀態', '筆數', '金額（NT$）']);
  ['待匯款', '待核款', '已對帳'].forEach((status, i) => {
    const n = 12 + i;
    let count = '=COUNTIF(' + o('R') + ',A' + n + ')';
    let amount = '=SUMIF(' + o('R') + ',A' + n + ',' + o('M') + ')';
    if (status === '已對帳') {
      // 相容舊說明使用的「已核款」。
      count += '+COUNTIF(' + o('R') + ',"已核款")';
      amount += '+SUMIF(' + o('R') + ',"已核款",' + o('M') + ')';
    }
    put(n, [status, count, amount]);
  });
  put(15, ['其他／未填', '=B5-SUM(B12:B14)', '=B9-SUM(C12:C14)']);
  put(16, ['合計', '=SUM(B12:B15)', '=SUM(C12:C15)']);

  put(18, ['取貨方式', '筆數', '件數']);
  [PICKUP, SHIP].forEach((method, i) => {
    const n = 19 + i;
    put(n, [method, '=COUNTIF(' + o('N') + ',A' + n + ')', '=SUMIF(' + o('N') + ',A' + n + ',' + o('L') + ')']);
  });
  put(21, ['合計', '=SUM(B19:B20)', '=SUM(C19:C20)']);

  put(23, ['尺寸需求統計（件）']);
  put(24, ['款式'].concat(SIZES, ['合計', LEGACY_SUMMARY_HEADER]));
  const columns = ['B', 'C', 'D', 'E', 'F', 'G', 'H'];
  DESIGNS.map(x => x[1]).concat([RANDOM_DESIGN]).forEach((design, i) => {
    const n = 25 + i;
    put(n, [design].concat(columns.map(col =>
      '=SUMIFS(' + d('F') + ',' + d('D') + ',$A' + n + ',' + d('E') + ',' + col + '$24)'
    ), ['=SUM(B' + n + ':H' + n + ',J' + n + ')',
      '=SUMIFS(' + d('F') + ',' + d('D') + ',$A' + n + ',' + d('E') + ',"XS")']));
  });
  put(31, ['各尺寸總件數'].concat(SIZES.map((size, i) =>
    '=SUMIF(' + d('E') + ',' + columns[i] + '$24,' + d('F') + ')'
  ), ['=SUM(B31:H31,J31)', '=SUMIF(' + d('E') + ',"XS",' + d('F') + ')']));

  put(33, ['資料檢查', '數值']);
  put(34, ['尺寸明細總件數', '=SUM(' + d('F') + ')']);
  put(35, ['尺寸明細與訂單件數差異', '=B34-B8']);
  put(36, ['檢查結果', '=IF(AND(B35=0,B34=I31),"一致","不一致：請執行 rebuildSizeDetails 重建尺寸明細")']);
  put(38, ['說明：單件認購為隨機款式，獨立列為「單件隨機款式」，仍計入各尺寸總件數。']);
  put(39, ['說明：「已對帳」同時計入舊稱「已核款」。手動刪除訂單時，請同步刪除「尺寸明細統計」中相同訂單編號的資料。']);

  return rows.map(row => {
    const copy = row.slice();
    while (copy.length < 10) copy.push('');
    return copy;
  });
}

// 既有統計頁只在初始化時建立，因此需將舊版統計欄位遷移一次。
// 只更新統計公式，不變更主訂單與尺寸明細。
function migrateSummarySheet_(sheet) {
  const width = Math.min(sheet.getMaxColumns(), 10);
  const current = sheet.getRange(24, 1, 1, width).getDisplayValues()[0];
  while (current.length < 10) current.push('');
  const rows = summaryLayout_();
  const expected = rows[23];
  if (expected.every((v, i) => current[i] === v)) {
    return;
  }
  const legacy = ['款式'].concat(LEGACY_SIZES, ['合計', '']);
  if (!legacy.every((v, i) => current[i] === v)) {
    throw new Error('「' + SUMMARY_SHEET_NAME + '」尺寸統計欄位與預期不符，已停止寫入以避免遺漏或覆蓋資料。');
  }
  if (sheet.getMaxColumns() < 10) sheet.insertColumnsAfter(sheet.getMaxColumns(), 10 - sheet.getMaxColumns());
  const extraRange = sheet.getRange(1, 10, 39, 1);
  const extra = extraRange.getFormulas().some(r => r[0] !== '') ||
    extraRange.getDisplayValues().some(r => r[0] !== '');
  if (extra) {
    throw new Error('「' + SUMMARY_SHEET_NAME + '」第 J 欄已有資料，已停止遷移以避免覆蓋。');
  }
  sheet.getRange(24, 1, 8, 10).setValues(rows.slice(23, 31));
  sheet.getRange(24, 1, 1, 10).setBackground('#0a1330').setFontColor('#f3dca4').setFontWeight('bold');
  sheet.getRange('B25:J31').setNumberFormat('#,##0');
  sheet.setColumnWidth(10, 110);
  SpreadsheetApp.flush();
}

/** 發布新版網頁前手動執行，將既有尺寸統計更新為 S 至 4XL。 */
function migrateSizeSummary() {
  return withLock_(() => {
    const book = spreadsheet_();
    ensureSheet_(book);
    ensureSummarySheet_(book);
    SpreadsheetApp.flush();
  });
}

function ensureSummarySheet_(book) {
  let sheet = book.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sheet) sheet = book.insertSheet(SUMMARY_SHEET_NAME);
  if (sheet.getLastRow() !== 0 || sheet.getLastColumn() !== 0) {
    migrateSummarySheet_(sheet);
    return sheet;
  }
  const rows = summaryLayout_();
  sheet.getRange(1, 1, rows.length, 10).setValues(rows);
  sheet.getRange(1, 1, 1, 9).setBackground('#0a1330').setFontColor('#f3dca4')
    .setFontWeight('bold').setFontSize(14);
  [4, 11, 18, 24, 33].forEach(n => {
    sheet.getRange(n, 1, 1, n === 24 ? 10 : (n === 4 || n === 33 ? 2 : 3))
      .setBackground('#0a1330').setFontColor('#f3dca4').setFontWeight('bold');
  });
  sheet.getRange(23, 1).setFontWeight('bold');
  sheet.setFrozenRows(1);
  sheet.setColumnWidth(1, 300);
  sheet.setColumnWidths(2, 9, 110);
  sheet.getRange('B5:B8').setNumberFormat('#,##0');
  sheet.getRange('B9').setNumberFormat('"NT$"#,##0');
  sheet.getRange('B12:B16').setNumberFormat('#,##0');
  sheet.getRange('C12:C16').setNumberFormat('"NT$"#,##0');
  sheet.getRange('B19:C21').setNumberFormat('#,##0');
  sheet.getRange('B25:J31').setNumberFormat('#,##0');
  return sheet;
}
