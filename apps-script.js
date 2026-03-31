/**
 * Google Apps Script — TW_EVENT_2025_DETAIL 寫入
 *
 * 使用方式：
 * 1. 開啟目標 Google Sheet → 擴充功能 → Apps Script
 * 2. 貼上這段程式碼
 * 3. 部署 → 新增部署 → 類型選「網頁應用程式」
 *    - 執行身分：我
 *    - 存取權：任何人
 * 4. 複製部署後的 URL，貼到前端的 Webhook 設定欄位
 *
 * 欄位對應（前端 → Sheet 欄位）：
 *   event      → Event
 *   country    → Country
 *   venue      → Venue
 *   start_date → Start Date
 *   end_date   → End Date（同 start_date 時留空）
 *   url        → URL
 *   (自動)     → City（由 Venue 判斷）
 */

// 場館關鍵字 → 城市 對照表
var VENUE_CITY_MAP = [
  // 台北市
  { keywords: ['南港展覽', '松山文創', '花博', '爭艷館', '台北國際會議', '信義區', '台北市', '台北小巨蛋', '台大', '台灣大學', '華山', '西門', '中山堂', 'Live house D', '台北流行音樂', '北流', '國立台北', '台北教育大學'], city: '台北市' },
  // 新北市
  { keywords: ['新莊', '板橋', '三重', '新北市', '中和', '永和', '新店', '淡水', '蘆洲', '三重綜合體育館'], city: '新北市' },
  // 台中市
  { keywords: ['台中', '逢甲', '臺中', '豐二三晨露露', '文化資產園區'], city: '台中市' },
  // 高雄市
  { keywords: ['高雄', '新光三越高雄', '高雄展覽', '夢時代', 'R23'], city: '高雄市' },
  // 台南市
  { keywords: ['台南', '臺南', '成功大學', '成大', '吳園藝文', '南紡'], city: '台南市' },
  // 桃園市
  { keywords: ['桃園', '中壢', '巨蛋桃園'], city: '桃園市' },
  // 新竹
  { keywords: ['新竹', '竹北'], city: '新竹市' },
  // 嘉義
  { keywords: ['嘉義'], city: '嘉義市' },
  // 龍山（基隆 or 其他，根據場館判斷）
  { keywords: ['基隆'], city: '基隆市' },
];

function detectCity(venue) {
  if (!venue) return '';
  for (var i = 0; i < VENUE_CITY_MAP.length; i++) {
    var entry = VENUE_CITY_MAP[i];
    for (var j = 0; j < entry.keywords.length; j++) {
      if (venue.indexOf(entry.keywords[j]) !== -1) {
        return entry.city;
      }
    }
  }
  return '';
}

// 將日期字串標準化為 YYYY/MM/DD，寫入後再格式化為日期
function parseDate(str) {
  var parts = str.split('/');
  if (parts.length === 3) {
    var y = parts[0];
    var m = ('0' + parseInt(parts[1])).slice(-2);
    var d = ('0' + parseInt(parts[2])).slice(-2);
    return y + '/' + m + '/' + d;
  }
  return str;
}

function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = getSheetByGid(ss, 485628937) || ss.getSheetByName('TW_EVENT_2025_DETAIL');

    if (!sheet) {
      return ContentService
        .createTextOutput(JSON.stringify({ error: 'Sheet not found' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    var colIndex = {};
    headers.forEach(function(h, i) { colIndex[h.toString().trim()] = i; });

    // 只有一天的活動，End Date 留空
    var startDate = (data.start_date || '').trim();
    var endDate = (data.end_date || '').trim();
    if (endDate === startDate) {
      endDate = '';
    }

    // 由 Venue 自動判斷 City
    var venue = (data.venue || '').trim();
    var city = detectCity(venue);

    var newRow = new Array(headers.length).fill('');

    // 手動寫入各欄位
    if (colIndex['Event'] !== undefined) newRow[colIndex['Event']] = data.event || '';
    if (colIndex['Country'] !== undefined) newRow[colIndex['Country']] = data.country || '';
    if (colIndex['Venue'] !== undefined) newRow[colIndex['Venue']] = venue;
    if (colIndex['Start Date'] !== undefined && startDate) newRow[colIndex['Start Date']] = parseDate(startDate);
    if (colIndex['End Date'] !== undefined && endDate) newRow[colIndex['End Date']] = parseDate(endDate);
    if (colIndex['URL'] !== undefined) newRow[colIndex['URL']] = data.url || '';
    if (colIndex['City'] !== undefined) newRow[colIndex['City']] = city;

    sheet.appendRow(newRow);

    // 將日期欄格式設為純日期（不含時間）
    var lastRow = sheet.getLastRow();
    if (colIndex['Start Date'] !== undefined) {
      sheet.getRange(lastRow, colIndex['Start Date'] + 1).setNumberFormat('yyyy/mm/dd');
    }
    if (colIndex['End Date'] !== undefined) {
      sheet.getRange(lastRow, colIndex['End Date'] + 1).setNumberFormat('yyyy/mm/dd');
    }

    // 依 Start Date 排序（最近的日期在上方）
    var startDateCol = colIndex['Start Date'];
    if (startDateCol !== undefined && sheet.getLastRow() > 1) {
      var dataRange = sheet.getRange(2, 1, sheet.getLastRow() - 1, sheet.getLastColumn());
      dataRange.sort({ column: startDateCol + 1, ascending: true });
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok', event: data.event, city: city }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ error: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'TW Event Webhook is running' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheetByGid(ss, gid) {
  var sheets = ss.getSheets();
  for (var i = 0; i < sheets.length; i++) {
    if (sheets[i].getSheetId() === gid) return sheets[i];
  }
  return null;
}
