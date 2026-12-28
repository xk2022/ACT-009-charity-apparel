/**
 * ACT-009｜3501 × 3502 十週年公益服裝義賣
 * 請從 Google Sheets「擴充功能 → Apps Script」建立，貼上全部內容。
 * 扣除製作成本後餘款全數捐贈桃園市推廣動物保護協會。
 * 先執行 setupSheet() 完成授權與初始化，再部署為網頁應用程式。
 */
const SHEET_NAME = '公益服裝認購紀錄';
const HEADERS = [
  '訂單編號', '提交時間(台北)', '姓名', '所屬社/單位', '身分', '手機', 'Email',
  '整套組數(5件$3000)', '整套尺寸明細', '單件隨機數量($600)', '單件尺寸明細',
  '總件數', '總金額(NT$)', '取貨方式', '收件地址', '匯款後五碼', '備註', '對帳狀態'
];
const SIZES = ['XS', 'S', 'M', 'L', 'XL', '2XL', '3XL'];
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
  if (!active) throw new Error('找不到試算表，請先執行 setupSheet。');
  return active;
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
    return json_({ok:true, service:'ACT-009 charity apparel', sheet:SHEET_NAME, timeZone:TIME_ZONE});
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

function validate_(data) {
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
      if (SIZES.indexOf(set[d[0]]) === -1) fail_('整套尺寸不正確。');
      return d[1] + '=' + set[d[0]];
    }).join('、');
  }).join('；');

  const singles = object_(data.singles, '單件尺寸');
  Object.keys(singles).forEach(size => {
    if (SIZES.indexOf(size) === -1) fail_('單件尺寸不正確。');
  });
  let singleCount = 0;
  const singleDetails = [];
  SIZES.forEach(size => {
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
  const row = validate_(data);
  const existing = findRow_(sheet, row[0]);
  if (existing) {
    const old = sheet.getRange(existing, 1, 1, HEADERS.length).getDisplayValues()[0];
    // 時間、後五碼及對帳狀態可能在重試前已更新，其餘內容須一致。
    const same = row.every((v, i) => {
      if (i === 1 || i === 15 || i === 17) return true;
      return normalizeStored_(old[i]) === String(v);
    });
    if (!same) fail_('此訂單編號已存在，但內容不同，請聯絡主辦單位。');
    return {ok:true, orderId:row[0], duplicate:true};
  }

  const next = sheet.getLastRow() + 1;
  if (next > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), Math.max(100, next - sheet.getMaxRows()));
  const range = sheet.getRange(next, 1, 1, HEADERS.length);
  const numeric = [7, 9, 11, 12];
  range.setNumberFormats([HEADERS.map((h, i) => numeric.indexOf(i) >= 0 ? '0' : '@')]);
  range.setValues([row.map(safe_)]);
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
      const sheet = ensureSheet_(spreadsheet_());
      const result = action === 'createOrder' ? createOrder_(sheet, data) : updateRemittance_(sheet, data);
      return json_(result);
    });
  } catch (err) {
    if (!err.userFacing) console.error(err);
    return json_({ok:false, error:err.userFacing ? err.message : '系統暫時無法處理，請稍後重試或聯絡主辦單位。'});
  }
}
