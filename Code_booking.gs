/**
 * 《超限戰》台南訂票系統 - Google Apps Script
 *
 * 使用方式：
 * 1. 使用現有 Google Sheet（保留歷史資料），建立 1212訂票資料 分頁
 * 2. 擴充功能 → Apps Script
 * 3. 貼上本檔內容
 * 4. 修改 CONFIG.spreadsheetId 為您的 Google Sheet ID
 * 5. 執行 setup()（不清除既有資料）
 * 6. 部署 → 管理部署作業 → 編輯原部署 → 新版本（保留原網址）
 *    - 執行身分：我
 *    - 存取權：任何人
 * 7. 工作人員人工發送簡訊／電話確認，並於1212訂票資料更新確認狀態。
 */

const CONFIG = {
  spreadsheetId: '1z56kMfN3Lw_abEltXbvPJ8vCwhRWJLrCgtMsZ7i5StU',
  sheetName: '1212訂票資料',
  unitPrice: 0,
  maxTicketsPerOrder: 2,
  eventName: '《超限戰》2027/01/10台南公益放映及座談',
  venue: '遠奏曲',
  address: '臺南市安平區國平南路98號',
  contactPerson: '陳小姐',
  contactPhone: '0930-885-835',
  confirmationDeadline: '2027-01-09 20:00（台灣時間）'
};

const HEADERS = [
  '建立時間',
  '訂票編號',
  '訂票人姓名',
  '聯絡電話',
  '票數',
  '單價',
  '總金額',
  'LINE 或 Email',
  '訊息來源',
  '備註',
  '確認狀態',
  '付款狀態',
  '活動名稱',
  '場地',
  '地址',
  '頁面網址',
  'User Agent',
  '處理備註',
  '第1位職業',
  '第2位姓名',
  '第2位聯絡電話',
  '第2位職業'
];

/**
 * 更新程式後請執行 setup()，保留所有既有資料及原狀態。
 * 會自動建立訂票資料分頁與欄位。
 */
function setup() {
  const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
  let sheet = ss.getSheetByName(CONFIG.sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.sheetName);
  }

  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  } else {
    // 舊表 A:R 保持原位，只補上 S:V 的參加者欄位。
    const addedHeaders = sheet.getRange(1, 19, 1, 4);
    if (addedHeaders.isBlank()) addedHeaders.setValues([HEADERS.slice(18)]);
  }

  const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
  headerRange
    .setFontWeight('bold')
    .setBackground('#111827')
    .setFontColor('#ffffff')
    .setHorizontalAlignment('center');

  sheet.setFrozenRows(1);
  sheet.autoResizeColumns(1, HEADERS.length);

  // 常用欄寬
  sheet.setColumnWidth(1, 160); // 建立時間
  sheet.setColumnWidth(2, 150); // 訂票編號
  sheet.setColumnWidth(3, 140); // 姓名
  sheet.setColumnWidth(4, 140); // 電話
  sheet.setColumnWidth(8, 180); // LINE 或 Email
  sheet.setColumnWidth(10, 240); // 備註
  sheet.setColumnWidth(18, 240); // 處理備註
  sheet.setColumnWidths(19, 4, 150); // 第1位職業及第2位資料

  // 狀態欄預設格式
  const statusRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['待確認', '已發簡訊', '已確認出席', '未回覆取消', '主動取消', '新訂票', '已確認', '取消', '未聯絡上'], true)
    .setAllowInvalid(false)
    .build();

  const paymentRule = SpreadsheetApp.newDataValidation()
    .requireValueInList(['未付款', '已付款', '現場付款', '不需付款'], true)
    .setAllowInvalid(false)
    .build();

  sheet.getRange(2, 11, 500, 1).setDataValidation(statusRule);
  sheet.getRange(2, 12, 500, 1).setDataValidation(paymentRule);

  return 'setup完成：已建立「' + CONFIG.sheetName + '」欄位。';
}

/**
 * 測試 Web App 是否正常。
 */
// 與官網共用 registration.json。更新後須在原部署發布新版本。
function registrationOpen_() {
  const url = 'https://socialimpactlab0.github.io/unrestricted-war-tainan/registration.json?t=' + Date.now();
  const response = UrlFetchApp.fetch(url, {muteHttpExceptions: true});
  if (response.getResponseCode() !== 200) throw new Error('暫時無法確認報名狀態，請稍後再試。');
  return JSON.parse(response.getContentText()).REGISTRATION_OPEN === true;
}

function doGet(e) {
  let open = false;
  try { open = registrationOpen_(); } catch (err) { return jsonOutput({ok:false, registrationOpen:false}); }
  return jsonOutput({
    registrationOpen: open,
    ok: true,
    message: '《超限戰》兩階段報名 API 正常運作',
    registrationMode: 'pending_confirmation',
    participantDetails: true,
    confirmationDeadline: CONFIG.confirmationDeadline,
    eventName: CONFIG.eventName,
    venue: CONFIG.venue,
    unitPrice: CONFIG.unitPrice
  });
}

/**
 * 接收 GitHub Pages 網頁送出的訂票資料。
 */
function doPost(e) {
  try {
    if (!registrationOpen_()) return jsonOutput({ok:false, message:'本場報名已截止，恕不再接受新報名。'});
    const data = parseRequestBody(e);
    const cleaned = validateAndNormalize(data);
    const bookingId = createBookingId();

    const ss = SpreadsheetApp.openById(CONFIG.spreadsheetId);
    let sheet = ss.getSheetByName(CONFIG.sheetName);
    if (!sheet) {
      setup();
      sheet = ss.getSheetByName(CONFIG.sheetName);
    }

    const now = new Date();

    const row = [
      now,
      bookingId,
      cleaned.name,
      "'" + cleaned.phone,
      cleaned.ticketQty,
      CONFIG.unitPrice,
      cleaned.totalAmount,
      cleaned.contact,
      cleaned.source,
      cleaned.note,
      '待確認',
      '不需付款',
      CONFIG.eventName,
      CONFIG.venue,
      CONFIG.address,
      cleaned.pageUrl,
      cleaned.userAgent,
      '已勾選兩階段報名確認須知；待主辦單位確認出席',
      cleaned.occupation,
      cleaned.name2,
      cleaned.phone2 ? "'" + cleaned.phone2 : '',
      cleaned.occupation2
    ];

    // 電話以文字保存開頭的 0，其他欄位也避免把輸入內容當成公式。
    sheet.appendRow(row.map(value =>
      typeof value === 'string' && value.startsWith('=') ? "'" + value : value
    ));

    return jsonOutput({
      ok: true,
      message: '預約登記已完成，待確認出席',
      registrationStatus: '待確認',
      confirmationDeadline: CONFIG.confirmationDeadline,
      bookingId: bookingId,
      ticketQty: cleaned.ticketQty,
      totalAmount: cleaned.totalAmount
    });
  } catch (err) {
    return jsonOutput({
      ok: false,
      message: err.message || '系統錯誤'
    });
  }
}

/**
 * 解析前端送來的 JSON。
 * 前端用 text/plain 送出，是為了降低 CORS 預檢問題。
 */
function parseRequestBody(e) {
  if (!e || !e.postData || !e.postData.contents) {
    throw new Error('沒有收到資料');
  }

  try {
    return JSON.parse(e.postData.contents);
  } catch (err) {
    throw new Error('資料格式錯誤');
  }
}

/**
 * 檢查與整理資料。
 */
function validateAndNormalize(data) {
  const contact = String(data.contact || '').trim();
  const source = String(data.source || '').trim();
  const note = String(data.note || '').trim();
  const pageUrl = String(data.pageUrl || '').trim();
  const userAgent = String(data.userAgent || '').trim();

  const ticketQty = Number(data.ticketQty);
  const unitPrice = CONFIG.unitPrice;
  const totalAmount = ticketQty * unitPrice;

  if (data.confirmPolicy !== true) throw new Error('請先閱讀並勾選報名確認須知');
  if (!source) throw new Error('請選擇訊息來源');

  if (!Number.isInteger(ticketQty) || ticketQty < 1 || ticketQty > CONFIG.maxTicketsPerOrder) {
    throw new Error('參加人數需為 1 到 ' + CONFIG.maxTicketsPerOrder + ' 位');
  }

  function participant(number) {
    const suffix = number === 1 ? '' : String(number);
    const name = String(data['name' + suffix] || '').trim();
    const phone = String(data['phone' + suffix] || '').trim();
    const occupation = String(data['occupation' + suffix] || '').trim();
    if (!name) throw new Error('請填寫第' + number + '位參加者的姓名');
    if (phone.replace(/\D/g, '').length < 8) {
      throw new Error('請確認第' + number + '位參加者的聯絡電話');
    }
    return { name, phone, occupation };
  }

  const first = participant(1);
  const second = ticketQty === 2 ? participant(2) : null;
  return {
    name: first.name,
    phone: first.phone,
    occupation: first.occupation,
    name2: second ? second.name : '',
    phone2: second ? second.phone : '',
    occupation2: second ? second.occupation : '',
    ticketQty,
    totalAmount,
    contact,
    source,
    note,
    pageUrl,
    userAgent
  };
}

/**
 * 建立訂票編號。
 * 格式：TUW-年月日-時分秒-亂數
 */
function createBookingId() {
  const now = new Date();
  const tz = Session.getScriptTimeZone() || 'Asia/Taipei';
  const stamp = Utilities.formatDate(now, tz, 'yyyyMMdd-HHmmss');
  const random = Math.floor(Math.random() * 900 + 100);
  return 'TUW-' + stamp + '-' + random;
}

/**
 * JSON 回傳。
 */
function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
