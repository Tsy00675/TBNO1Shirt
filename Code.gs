/**
 * ระบบสั่งจองเสื้อ TO BE NUMBER ONE ปี 2027
 * Google Apps Script Backend (Code.gs)
 * เชื่อมต่อ Google Sheet และ Google Drive สำหรับเก็บสลิปการโอนเงิน
 */

const SPREADSHEET_ID = '1j4Hx_AbAfDna1yEhAI_fTJyKjbmVzJ4B65WmG9RIEwo';
const SLIP_FOLDER_ID = '1cEFDSwwR2AgZh8cy0snIk5pN23vQM3EV';
const DEFAULT_ADMIN_PASSCODE = '2027';

const SHEET_ORDERS = 'Orders';
const SHEET_PRODUCTS = 'Products';
const SHEET_SETTINGS = 'Settings';
const SHEET_TRASH = 'Trash';

function doGet(e) {
  const ss = getSpreadsheet_();
  if (!ss.getSheetByName(SHEET_ORDERS) || !ss.getSheetByName(SHEET_PRODUCTS) || !ss.getSheetByName(SHEET_SETTINGS)) {
    ensureSheetsExist_();
  }
  const initParams = (e && e.parameter) ? e.parameter : {};
  const rawHtml = HtmlService.createHtmlOutputFromFile('Index').getContent();
  const injectedHtml = rawHtml.replace(
    '</head>',
    '<script>window.__GAS_INIT_PARAMS__ = ' + JSON.stringify(initParams) + ';<\/script></head>'
  );
  return HtmlService.createHtmlOutput(injectedHtml)
    .setTitle('ระบบสั่งจองเสื้อ TO BE NUMBER ONE ปี 2027')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * สร้างแท็บและหัวตารางอัตโนมัติ (สามารถกด Run ครั้งแรกใน Apps Script หรือให้ระบบสร้างให้อัตโนมัติ)
 */
function setupSheets() {
  ensureSheetsExist_();
  return 'ตั้งค่า Google Sheets เรียบร้อยแล้ว';
}


/**
 * แปลงวันที่/เวลาเป็นรูปแบบไทย: 17/12/2569 เวลา 09:00 น.
 */
function formatThaiDateTime_(val) {
  if (!val) return '';
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    const dStr = Utilities.formatDate(val, 'Asia/Bangkok', 'dd/MM');
    const yBE = Number(Utilities.formatDate(val, 'Asia/Bangkok', 'yyyy')) + 543;
    const tStr = Utilities.formatDate(val, 'Asia/Bangkok', 'HH:mm');
    return `${dStr}/${yBE} เวลา ${tStr} น.`;
  }
  const raw = String(val).trim();
  if (!raw) return '';
  if (/^\d{2}\/\d{2}\/\d{4}\s+เวลา\s+\d{2}:\d{2}\s+น\.$/.test(raw)) return raw;
  let d = new Date(raw);
  if (isNaN(d.getTime())) {
    const m = raw.match(/^(\d{4})-(\d{2})-(\d{2})[\sT](\d{2}):(\d{2})/);
    if (m) {
      return `${m[3]}/${m[2]}/${Number(m[1]) + 543} เวลา ${m[4]}:${m[5]} น.`;
    }
    return raw;
  }
  const dStr = Utilities.formatDate(d, 'Asia/Bangkok', 'dd/MM');
  const yBE = Number(Utilities.formatDate(d, 'Asia/Bangkok', 'yyyy')) + 543;
  const tStr = Utilities.formatDate(d, 'Asia/Bangkok', 'HH:mm');
  return `${dStr}/${yBE} เวลา ${tStr} น.`;
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function ensureSheetsExist_() {
  const ss = getSpreadsheet_();

  // 1. Orders Sheet
  let ordersSheet = ss.getSheetByName(SHEET_ORDERS);
  if (!ordersSheet) {
    ordersSheet = ss.insertSheet(SHEET_ORDERS);
    const headers = [
      'OrderID', 'Timestamp', 'FullName', 'Phone', 'Organization',
      'ReceiveMethod', 'Address', 'ItemsJSON', 'ItemsSummary', 'TotalQty',
      'TotalAmount', 'PaymentStatus', 'SlipFileId', 'SlipUrl',
      'TransferDateTime', 'TransferAmount', 'VerifiedBy', 'VerifiedAt',
      'AdminNote', 'FulfillmentStatus', 'TrackingNumber', 'Email', 'LineUserId',
      'SlipRefNo', 'RecipientName', 'OrderRound', 'SizeChangeRequest', 'ClaimInfo', 'PaidHistory', 'TrackingLog'
    ];
    ordersSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    try { ordersSheet.getRange('D:D').setNumberFormat('@'); } catch (e) {}
    ordersSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#dc2626')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    ordersSheet.setFrozenRows(1);
  } else {
    if (ordersSheet.getLastColumn() < 21) {
      ordersSheet.getRange(1, 21).setValue('TrackingNumber').setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold');
    }
    if (ordersSheet.getLastColumn() < 23) {
      ordersSheet.getRange(1, 22, 1, 2).setValues([['Email', 'LineUserId']]).setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold');
    }
    if (ordersSheet.getLastColumn() < 25) {
      ordersSheet.getRange(1, 24, 1, 2).setValues([['SlipRefNo', 'RecipientName']]).setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold');
    }
    if (ordersSheet.getLastColumn() < 27) {
      ordersSheet.getRange(1, 26, 1, 2).setValues([['OrderRound', 'SizeChangeRequest']]).setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold');
    }
    if (ordersSheet.getLastColumn() < 29) {
      ordersSheet.getRange(1, 28, 1, 2).setValues([['ClaimInfo', 'PaidHistory']]).setBackground('#dc2626').setFontColor('#ffffff').setFontWeight('bold');
    }
  }

  // 1.5 Trash Sheet (ถังขยะกู้คืนรายการ)
  let trashSheet = ss.getSheetByName(SHEET_TRASH);
  if (!trashSheet) {
    trashSheet = ss.insertSheet(SHEET_TRASH);
    const trashHeaders = [
      'OrderID', 'Timestamp', 'FullName', 'Phone', 'Organization',
      'ReceiveMethod', 'Address', 'ItemsJSON', 'ItemsSummary', 'TotalQty',
      'TotalAmount', 'PaymentStatus', 'SlipFileId', 'SlipUrl', 'TransferDateTime',
      'TransferAmount', 'VerifiedBy', 'VerifiedAt', 'AdminNote', 'FulfillmentStatus',
      'TrackingNumber', 'Email', 'LineUserId', 'SlipRefNo', 'RecipientName',
      'OrderRound', 'SizeChangeRequest', 'ClaimInfo', 'PaidHistory', 'TrackingLog',
      'DeletedAt', 'DeletedBy'
    ];
    trashSheet.getRange(1, 1, 1, trashHeaders.length).setValues([trashHeaders]);
    trashSheet.getRange(1, 1, 1, trashHeaders.length).setFontWeight('bold').setBackground('#475569').setFontColor('#ffffff');
    trashSheet.setFrozenRows(1);
  }

  // 2. Products Sheet
  const defaultSizeChart = 'SS: อก 34" ยาว 25" | S: อก 36" ยาว 26" | M: อก 38" ยาว 27" | L: อก 40" ยาว 28" | XL: อก 42" ยาว 29" | 2XL: อก 44" ยาว 30" | 3XL: อก 46" ยาว 31" | 4XL: อก 48" ยาว 32"';
  let productsSheet = ss.getSheetByName(SHEET_PRODUCTS);
  if (!productsSheet) {
    productsSheet = ss.insertSheet(SHEET_PRODUCTS);
    const headers = ['ProductID', 'ProductName', 'Category', 'Price', 'Sizes', 'Colors', 'Active', 'ImageUrl', 'SizeChart', 'CostPrice'];
    productsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    productsSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#dc2626')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    productsSheet.setFrozenRows(1);

    const sampleProducts = [
      ['P001', 'เสื้อโปโล TO BE NUMBER ONE 2027', 'เสื้อโปโล', 350, 'SS,S,M,L,XL,2XL,3XL,4XL', 'ขาว,เขียว,ดำ', 'TRUE', '', defaultSizeChart, 220],
      ['P002', 'เสื้อยืดคอกลม TO BE NUMBER ONE 2027', 'เสื้อยืด', 250, 'SS,S,M,L,XL,2XL,3XL,4XL', 'ขาว,เขียว', 'TRUE', '', defaultSizeChart, 150],
      ['P003', 'เสื้อแจ็คเก็ต TO BE NUMBER ONE 2027', 'แจ็คเก็ต', 590, 'S,M,L,XL,2XL,3XL', 'เขียว-ขาว,ดำ-ขาว', 'TRUE', '', 'S: อก 40" ยาว 26" | M: อก 42" ยาว 27" | L: อก 44" ยาว 28" | XL: อก 46" ยาว 29" | 2XL: อก 48" ยาว 30" | 3XL: อก 50" ยาว 31"', 380]
    ];
    productsSheet.getRange(2, 1, sampleProducts.length, headers.length).setValues(sampleProducts);
  } else {
    if (productsSheet.getLastColumn() < 9) {
    // อัปเกรดตารางเดิมให้มีคอลัมน์ ImageUrl และ SizeChart อัตโนมัติ
    productsSheet.getRange(1, 8, 1, 2).setValues([['ImageUrl', 'SizeChart']])
      .setBackground('#dc2626')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    const lastRow = productsSheet.getLastRow();
    if (lastRow > 1) {
      const existingCharts = productsSheet.getRange(2, 9, lastRow - 1, 1).getValues();
      for (let r = 0; r < existingCharts.length; r++) {
        if (!existingCharts[r][0]) {
          productsSheet.getRange(r + 2, 9).setValue(defaultSizeChart);
        }
      }
    }
    }
    if (productsSheet.getLastColumn() < 10) {
      productsSheet.getRange(1, 10).setValue('CostPrice')
        .setBackground('#dc2626')
        .setFontColor('#ffffff')
        .setFontWeight('bold');
    }
  }

  // 3. Settings Sheet
  let settingsSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!settingsSheet) {
    settingsSheet = ss.insertSheet(SHEET_SETTINGS);
    const headers = ['Key', 'Value', 'Description'];
    settingsSheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    settingsSheet.getRange(1, 1, 1, headers.length)
      .setBackground('#dc2626')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    settingsSheet.setFrozenRows(1);

    const defaultSettings = [
      ['org_name', 'TO BE NUMBER ONE ปี 2027', 'ชื่อโครงการ/หน่วยงาน'],
      ['current_round', 'รอบที่ 1', 'ชื่อรอบสั่งจองปัจจุบัน (เช่น รอบที่ 1, รอบที่ 2)'],
      ['theme_color', 'pastel_orange', 'ธีมสีระบบ (pastel_orange, pastel_blue, pastel_green, pastel_pink, red, green, blue)'],
      ['logo_url', '', 'ลิงก์รูปโลโก้โครงการ/หน่วยงาน'],
      ['a5_bg_url', '', 'ลิงก์ภาพพื้นหลังใบยืนยันการชำระเงิน (A5)'],
      ['org_list', 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รพ.สต.บ้านหนองบัว,รพ.สต.บ้านปวงคำ,รพ.สต.บ้านแม่เหวย,รพ.สต.บ้านแม่อุสุ,รพ.สต.บ้านแม่หละ,รพ.สต.บ้านแม่สอง,รพ.สต.บ้านแม่วะหลวง,สถานศึกษา/โรงเรียน,อบต./เทศบาล,ประชาชนทั่วไป', 'รายชื่อหน่วยงานมาตรฐาน (คั่นด้วยจุลภาค)'],
      ['promptpay_id', '', 'เบอร์พร้อมเพย์ (10 หลัก) หรือเลขประจำตัวผู้เสียภาษี/บัตรประชาชน (13 หลัก) สำหรับสร้าง QR อัตโนมัติ'],
      ['bank_name', 'ธนาคารกรุงไทย', 'ชื่อธนาคาร'],
      ['bank_account', '', 'เลขที่บัญชีธนาคาร'],
      ['bank_account_name', '', 'ชื่อบัญชีรับโอน'],
      ['shipping_fee', '50', 'ค่าจัดส่งพัสดุ (บาท) กรณีเลือกจัดส่ง'],
      ['payment_mode', 'BOTH', 'รูปแบบการชำระเงิน (BOTH/PAY_NOW_ONLY/PAY_LATER_ONLY)'],
      ['order_open', 'TRUE', 'เปิดรับสั่งจอง (TRUE/FALSE)'],
      ['order_deadline', '', 'วัน-เวลาปิดรับจองอัตโนมัติ (เช่น 2026-11-30T16:30)'],
      ['contact_info', 'ติดต่อสอบถามเพิ่มเติม: งานส่งเสริมสุขภาพ / ผู้ประสานงานโครงการ TO BE NUMBER ONE', 'ข้อมูลติดต่อท้ายหน้าเว็บ'],
      ['pickup_note', '***กรุณานำใบยืนยันนี้ (หรือ QR Code) มาแสดงต่อเจ้าหน้าที่เพื่อรับเสื้อ', 'ข้อความกำหนดรับเสื้อบนใบยืนยันการชำระเงิน (A5)'],
      ['pickup_points', 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รับผ่านตัวแทน รพ.สต.', 'จุดรับเสื้อกรณีรับด้วยตนเอง (คั่นด้วยจุลภาค)'],
      ['line_channel_token', '', 'LINE Messaging API Channel Access Token'],
      ['line_target_id', '', 'LINE User ID หรือ Group ID สำหรับรับแจ้งเตือน'],
      ['gemini_api_key', '', 'Gemini API Key สำหรับช่วยอ่านสลิปอัตโนมัติ'],
      ['ai_knowledge_base', '', 'คลังความรู้ให้ AI ตอบลูกค้า (เนื้อผ้า, เรื่องทูบี, เงื่อนไขเพิ่มเติม)'],
      ['liff_id', '', 'LINE LIFF ID (ถ้าต้องการดึง LINE User ID อัตโนมัติเพื่อแจ้งเตือนผู้จอง)'],
      ['staff_pins', '', 'รหัส PIN แยกตามชื่อเจ้าหน้าที่ (รูปแบบ: 1111:พี่เอ,2222:น้องบี)'],
      ['admin_passcode', DEFAULT_ADMIN_PASSCODE, 'รหัสผ่านหลักเข้าหน้าผู้ดูแลระบบ']
    ];
    settingsSheet.getRange(2, 1, defaultSettings.length, 3).setValues(defaultSettings);
  }
}

function getSettingsMap_() {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  const map = {};
  for (let i = 1; i < data.length; i++) {
    const key = String(data[i][0] || '').trim();
    if (key) {
      map[key] = String(data[i][1] !== undefined && data[i][1] !== null ? data[i][1] : '').trim();
    }
  }
  if (map.promptpay_id && /^[689]\d{8}$/.test(map.promptpay_id)) {
    map.promptpay_id = '0' + map.promptpay_id;
  }
  return map;
}

function normalizeDriveImageUrl_(url) {
  const u = String(url || '').trim();
  if (!u) return '';
  const matchFile = u.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
  if (matchFile && matchFile[1]) {
    return 'https://drive.google.com/thumbnail?id=' + matchFile[1] + '&sz=w1000';
  }
  const matchOpen = u.match(/[?&]id=([a-zA-Z0-9_-]+)/);
  if (u.indexOf('drive.google.com') > -1 && matchOpen && matchOpen[1]) {
    return 'https://drive.google.com/thumbnail?id=' + matchOpen[1] + '&sz=w1000';
  }
  return u;
}

function getProductsList_(onlyActive) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_PRODUCTS);
  const data = sheet.getDataRange().getValues();
  const products = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    const isActive = String(row[6]).toUpperCase() === 'TRUE';
    if (onlyActive && !isActive) continue;
    products.push({
      id: String(row[0]),
      name: String(row[1]),
      category: String(row[2] || ''),
      price: Number(row[3]) || 0,
      sizes: String(row[4] || 'S,M,L,XL').split(',').map(s => s.trim()).filter(Boolean),
      colors: String(row[5] || 'มาตรฐาน').split(',').map(s => s.trim()).filter(Boolean),
      active: isActive,
      imageUrl: (function() {
        const arr = String(row[7] || '').split(/[,\n]+/).map(s => normalizeDriveImageUrl_(s.trim())).filter(Boolean);
        return arr[0] || '';
      })(),
      imageUrls: String(row[7] || '').split(/[,\n]+/).map(s => normalizeDriveImageUrl_(s.trim())).filter(Boolean),
      rawImageUrl: String(row[7] || '').trim(),
      sizeChart: String(row[8] || '').trim(),
      costPrice: Number(row[9]) || 0
    });
  }
  return products;
}

/**
 * โหลดข้อมูลเริ่มต้นสำหรับหน้าสั่งจอง
 */
/**
 * แปลงค่า round_accounts (รูปแบบต่อบรรทัด: ชื่อรอบหรือ KIOSK | PromptPay | ธนาคาร | เลขบัญชี | ชื่อบัญชี)
 */
function parseRoundAccounts_(raw) {
  const map = {};
  const lines = String(raw || '').split(/\r?\n|;/).map(s => s.trim()).filter(Boolean);
  lines.forEach(line => {
    const parts = line.split('|').map(s => s.trim());
    if (!parts[0]) return;
    const key = parts[0].toUpperCase();
    map[key] = {
      promptpay_id: parts[1] || '',
      bank_name: parts[2] || '',
      bank_account: parts[3] || '',
      bank_account_name: parts[4] || ''
    };
  });
  return map;
}

/**
 * แปลงค่า pickup_points (รองรับทั้งคั่นด้วย , หรือบรรทัดละ 1 จุด: ชื่อจุดรับ | เวลาทำการ | ลิงก์ Maps)
 */
function parsePickupPoints_(raw) {
  const txt = String(raw || 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รับผ่านตัวแทน รพ.สต.');
  const rawLines = txt.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const out = [];
  rawLines.forEach(line => {
    if (line.indexOf('|') > -1) {
      const parts = line.split('|').map(s => s.trim());
      if (parts[0]) {
        out.push({
          name: parts[0],
          hours: parts[1] || '',
          mapUrl: parts[2] || ''
        });
      }
    } else {
      line.split(',').map(s => s.trim()).filter(Boolean).forEach(nm => {
        out.push({ name: nm, hours: '', mapUrl: '' });
      });
    }
  });
  return out;
}

function normalizeThaiPhone_(raw) {
  let d = String(raw || '').replace(/[^0-9]/g, '');
  if (!d) return '';
  if (d.length === 11 && d.indexOf('66') === 0) d = '0' + d.slice(2);
  if (d.length === 9 && /^[689]/.test(d)) d = '0' + d;
  return d;
}

function getInitialData() {
  const ss = getSpreadsheet_();
  if (!ss.getSheetByName(SHEET_ORDERS) || !ss.getSheetByName(SHEET_PRODUCTS) || !ss.getSheetByName(SHEET_SETTINGS)) {
    ensureSheetsExist_();
  }
  const settings = getSettingsMap_();
  // ไม่ส่ง admin_passcode ออกไปหน้าบ้าน
  const publicSettings = {
    org_name: settings.org_name || 'TO BE NUMBER ONE ปี 2027',
    theme_color: settings.theme_color || 'red',
    logo_url: normalizeDriveImageUrl_(settings.logo_url || ''),
    a5_bg_url: normalizeDriveImageUrl_(settings.a5_bg_url || ''),
    org_list: settings.org_list || 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รพ.สต.บ้านหนองบัว,รพ.สต.บ้านปวงคำ,รพ.สต.บ้านแม่เหวย,รพ.สต.บ้านแม่อุสุ,รพ.สต.บ้านแม่หละ,รพ.สต.บ้านแม่สอง,รพ.สต.บ้านแม่วะหลวง,สถานศึกษา/โรงเรียน,อบต./เทศบาล,ประชาชนทั่วไป',
    promptpay_id: (function() {
      const m = parseRoundAccounts_(settings.round_accounts);
      const rk = String(settings.current_round || 'รอบที่ 1').trim().toUpperCase();
      return (m[rk] && m[rk].promptpay_id) || settings.promptpay_id || '';
    })(),
    bank_name: (function() {
      const m = parseRoundAccounts_(settings.round_accounts);
      const rk = String(settings.current_round || 'รอบที่ 1').trim().toUpperCase();
      return (m[rk] && m[rk].bank_name) || settings.bank_name || '';
    })(),
    bank_account: (function() {
      const m = parseRoundAccounts_(settings.round_accounts);
      const rk = String(settings.current_round || 'รอบที่ 1').trim().toUpperCase();
      return (m[rk] && m[rk].bank_account) || settings.bank_account || '';
    })(),
    bank_account_name: (function() {
      const m = parseRoundAccounts_(settings.round_accounts);
      const rk = String(settings.current_round || 'รอบที่ 1').trim().toUpperCase();
      return (m[rk] && m[rk].bank_account_name) || settings.bank_account_name || '';
    })(),
    kiosk_account: (function() {
      const m = parseRoundAccounts_(settings.round_accounts);
      return m['KIOSK'] || null;
    })(),
    shipping_fee: Number(settings.shipping_fee) || 0,
    payment_mode: settings.payment_mode || 'BOTH',
    liff_id: settings.liff_id || '',
    line_oa_id: settings.line_oa_id || '@759iuyzn',
    order_deadline: settings.order_deadline || '',
    contact_info: settings.contact_info || '',
    app_url: (function() { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } })(),
    pickup_note: settings.pickup_note || '***กรุณานำใบยืนยันนี้ (หรือ QR Code) มาแสดงต่อเจ้าหน้าที่เพื่อรับเสื้อ',
    pickup_points: settings.pickup_points || 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รับผ่านตัวแทน รพ.สต.',
    pickup_slots: settings.pickup_slots || '',
    bank_qr_url: normalizeDriveImageUrl_(settings.bank_qr_url || ''),
    current_round: settings.current_round || 'รอบที่ 1',
    order_open: isOrderCurrentlyOpen_(settings)
  };
  return {
    products: getProductsList_(true),
    settings: publicSettings
  };
}

/**
 * บันทึกสลิปลง Google Drive Folder ที่กำหนด
 */
function saveSlipToDrive_(base64Data, mimeType, orderId, customerName) {
  if (!base64Data) return null;
  const folder = DriveApp.getFolderById(SLIP_FOLDER_ID);
  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const decoded = Utilities.base64Decode(cleanBase64);
  const ext = (mimeType && mimeType.indexOf('png') > -1) ? 'png' : 'jpg';
  const fileName = `SLIP_${orderId}_${customerName.replace(/\s+/g, '_')}_${Date.now()}.${ext}`;
  const blob = Utilities.newBlob(decoded, mimeType || 'image/jpeg', fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  const fileId = file.getId();
  return {
    fileId: fileId,
    viewUrl: `https://drive.google.com/thumbnail?id=${fileId}&sz=w1000`,
    driveUrl: file.getUrl()
  };
}

/**
 * สร้างคำสั่งจองเสื้อใหม่
 */
function createOrder(payload) {
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const settings = getSettingsMap_();
    const isKioskStaff = Boolean(payload.kioskAdminPasscode && verifyAdminPasscode_(payload.kioskAdminPasscode));
    if (!isKioskStaff && !isOrderCurrentlyOpen_(settings)) {
      return { success: false, message: 'ขออภัย ขณะนี้ปิดรับการสั่งจองแล้ว' };
    }
    if (!isKioskStaff && (settings.payment_mode || 'BOTH') === 'PAY_NOW_ONLY' && !payload.slipBase64) {
      return { success: false, message: 'ระบบกำหนดให้ต้องโอนเงินและแนบสลิปทันที กรุณาแนบรูปสลิปการโอนเงิน' };
    }

    const fullName = String(payload.fullName || '').trim();
    const phone = String(payload.phone || '').trim();
    const organization = String(payload.organization || '').trim();
    const receiveMethod = String(payload.receiveMethod || 'รับด้วยตนเอง').trim();
    const address = String(payload.address || '').trim();
    const items = payload.items || [];

    if (!fullName || !phone || items.length === 0) {
      return { success: false, message: 'กรุณากรอกชื่อ เบอร์โทรศัพท์ และเลือกเสื้ออย่างน้อย 1 รายการ' };
    }

    // คำนวณราคาฝั่ง Server เพื่อความถูกต้อง
    const products = getProductsList_(false);
    const productMap = {};
    products.forEach(p => { productMap[p.id] = p; });

    let totalQty = 0;
    let itemsSubtotal = 0;
    const verifiedItems = [];
    const summaryParts = [];

    for (let i = 0; i < items.length; i++) {
      const item = items[i];
      const prod = productMap[item.productId];
      const qty = Math.max(1, parseInt(item.qty, 10) || 1);
      if (!prod) continue;
      const lineTotal = prod.price * qty;
      totalQty += qty;
      itemsSubtotal += lineTotal;
      const itemNote = String(item.note || '').trim();
      verifiedItems.push({
        productId: prod.id,
        productName: prod.name,
        color: String(item.color || ''),
        size: String(item.size || ''),
        qty: qty,
        unitPrice: prod.price,
        lineTotal: lineTotal,
        note: itemNote
      });
      summaryParts.push(`${prod.name} (${item.color}/${item.size}) x${qty}` + (itemNote ? ` [${itemNote}]` : ''));
    }

    if (verifiedItems.length === 0) {
      return { success: false, message: 'ไม่พบรายการสินค้าที่ถูกต้อง' };
    }

    const shippingFee = receiveMethod === 'จัดส่งพัสดุ' ? (Number(settings.shipping_fee) || 0) : 0;
    const totalAmount = itemsSubtotal + shippingFee;

    const ss = getSpreadsheet_();
    const ordersSheet = ss.getSheetByName(SHEET_ORDERS);
    const lastRow = ordersSheet.getLastRow();
    const nextNum = lastRow; // row 1 คือ header ดังนั้น row 2 จะได้ 1
    const orderId = 'TBN27-' + String(nextNum).padStart(4, '0');

    let paymentStatus = 'รอชำระเงิน';
    let savedSlip = null;
    let slipFileId = '';
    let slipUrl = '';
    let transferDateTime = '';
    let transferAmount = '';
    let verifiedBy = '';
    let verifiedAt = '';
    let adminNote = '';
    const paidHistory = [];
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    if (payload.kioskAdminPasscode && verifyAdminPasscode_(payload.kioskAdminPasscode) && payload.kioskPaidMethod) {
      const idInfo = resolveAdminIdentity_(payload.kioskAdminPasscode);
      paymentStatus = 'ยืนยันการชำระเงินแล้ว';
      transferDateTime = nowStr;
      transferAmount = totalAmount;
      verifiedBy = idInfo.name || 'เจ้าหน้าที่หน้างาน';
      verifiedAt = nowStr;
      adminNote = 'Walk-in Kiosk: ' + String(payload.kioskPaidMethod);
      paidHistory.push({
        amount: totalAmount,
        dateTime: nowStr,
        slipUrl: '',
        status: 'ยืนยันแล้ว (' + String(payload.kioskPaidMethod) + ')',
        verifiedBy: verifiedBy
      });
    } else if (payload.slipBase64) {
      savedSlip = saveSlipToDrive_(payload.slipBase64, payload.slipMimeType, orderId, fullName);
      if (savedSlip) {
        slipFileId = savedSlip.fileId;
        slipUrl = savedSlip.viewUrl;
        paymentStatus = 'รอตรวจสอบสลิป';
        transferDateTime = String(payload.transferDateTime || '').trim();
        transferAmount = payload.transferAmount ? Number(payload.transferAmount) : totalAmount;
        paidHistory.push({
          amount: transferAmount,
          dateTime: transferDateTime || nowStr,
          slipUrl: slipUrl,
          status: 'รอตรวจสอบสลิป',
          verifiedBy: ''
        });
      }
    }

    const normPhone = normalizeThaiPhone_(phone) || phone;
    const rowData = [
      orderId,
      nowStr,
      fullName,
      normPhone ? ("'" + normPhone) : '', 
      organization,
      receiveMethod,
      address,
      JSON.stringify(verifiedItems),
      summaryParts.join(', '),
      totalQty,
      totalAmount,
      paymentStatus,
      slipFileId,
      slipUrl,
      transferDateTime,
      transferAmount,
      verifiedBy,
      verifiedAt,
      adminNote,
      'รอดำเนินการ',
      '',
      String(payload.email || '').trim(),
      String(payload.lineUserId || '').trim(),
      '',
      '',
      settings.current_round || 'รอบที่ 1',
      '',
      '',
      paidHistory.length ? JSON.stringify(paidHistory) : '',
      '[]'
    ];

    ordersSheet.appendRow(rowData);
    const createdRowNum = ordersSheet.getLastRow();
    try { lock.releaseLock(); lockReleased = true; } catch (e) {}

    // แจ้งเตือน LINE และให้ AI ช่วยอ่านสลิป + ตรวจสลิปซ้ำ (ถ้าตั้งค่าไว้)
    let duplicateWarning = '';
    try {
      let aiSummary = '';
      if (payload.slipBase64 && settings.gemini_api_key) {
        const aiRes = analyzeSlipWithGemini_(payload.slipBase64, payload.slipMimeType, settings.gemini_api_key);
        if (aiRes && aiRes.success) {
          aiSummary = `\n🤖 AI อ่านสลิป: ${aiRes.amount ? aiRes.amount + ' บ.' : '-'} (${aiRes.dateTime || '-'})`;
          if (aiRes.refNo) {
            ordersSheet.getRange(createdRowNum, 24).setValue(aiRes.refNo);
            const dup = findDuplicateSlipRef_(aiRes.refNo, orderId);
            if (dup && dup.isDuplicate) {
              duplicateWarning = `พบเลขอ้างอิงสลิป (${aiRes.refNo}) ซ้ำกับใบจอง ${dup.duplicateOrderId} (${dup.duplicateName})`;
              ordersSheet.getRange(createdRowNum, 19).setValue('⚠️ ' + duplicateWarning);
              aiSummary += `\n🚨 ${duplicateWarning}`;
            }
          }
        }
      }
      if (settings.line_channel_token && settings.line_target_id) {
        let appUrl = '';
        try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
        const flex = buildOrderFlexCard_({
          title: '📦 คำสั่งจองเสื้อใหม่',
          headerColor: '#dc2626',
          orderId, fullName, phone, organization,
          itemsSummary: summaryParts.join(', '),
          totalAmount,
          statusText: paymentStatus,
          aiSummary: aiSummary.replace(/^\n/, ''),
          buttonLabel: 'เปิดหน้าเจ้าหน้าที่ / ตรวจสลิป',
          buttonUrl: appUrl ? appUrl + '?tab=admin' : '',
          postbackData: paymentStatus === 'รอตรวจสอบสลิป' ? ('action=approve_slip&orderId=' + orderId) : '',
          slipUrl: savedSlip ? savedSlip.viewUrl : ''
        });
        sendLineFlex_(settings.line_channel_token, settings.line_target_id, `คำสั่งจองใหม่ ${orderId}`, flex);
        if (duplicateWarning || (typeof aiRes !== 'undefined' && aiRes && aiRes.amount && Number(aiRes.amount) < totalAmount)) {
          sendSlipAnomalyAlert_(settings, appUrl, {
            orderId, fullName, phone: normPhone, organization,
            itemsSummary: summaryParts.join(', '), totalAmount,
            reason: duplicateWarning || ('ยอดโอนในสลิป (' + aiRes.amount + ' บ.) น้อยกว่ายอดจอง (' + totalAmount + ' บ.)'),
            aiSummary: aiSummary.replace(/^\n/, ''),
            slipUrl: savedSlip ? savedSlip.viewUrl : ''
          });
        }
      }
    } catch (notifyErr) {}

    return {
      success: true,
      orderId: orderId,
      totalAmount: totalAmount,
      shippingFee: shippingFee,
      paymentStatus: paymentStatus,
      itemsSummary: summaryParts.join(', '),
      duplicateWarning: duplicateWarning
    };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    if (!lockReleased) {
      try { lock.releaseLock(); } catch (e) {}
    }
  }
}

/**
 * ค้นหาคำสั่งซื้อสำหรับผู้จอง (ค้นหาด้วย OrderID หรือ เบอร์โทรศัพท์)
 */
function trackOrders(keyword) {
  ensureSheetsExist_();
  const q = String(keyword || '').trim().toLowerCase();
  if (!q) return [];

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const results = [];

  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    const orderId = String(r[0] || '').toLowerCase();
    const fullName = String(r[2] || '').toLowerCase();
    const phone = normalizeThaiPhone_(r[3]);
    const qDigits = q.replace(/[^0-9]/g, '');

    const matchId = orderId === q || orderId.indexOf(q) > -1;
    const matchName = q.length >= 2 && fullName.indexOf(q) > -1;
    const matchPhone = qDigits.length >= 4 && phone.indexOf(qDigits) > -1;

    if (matchId || matchName || matchPhone) {
      results.push({
        orderId: String(r[0]),
        timestamp: formatThaiDateTime_(r[1]),
        fullName: String(r[2]),
        phone: normalizeThaiPhone_(r[3]) || String(r[3]),
        organization: String(r[4]),
        receiveMethod: String(r[5]),
        address: String(r[6]),
        items: (function() { try { return JSON.parse(r[7] || '[]'); } catch (e) { return []; } })(),
        itemsSummary: String(r[8]),
        totalQty: Number(r[9]) || 0,
        totalAmount: Number(r[10]) || 0,
        paymentStatus: String(r[11]),
        slipUrl: String(r[13] || ''),
        transferDateTime: formatThaiDateTime_(r[14]),
        transferAmount: r[15] ? Number(r[15]) : '',
        verifiedBy: String(r[16] || ''),
        verifiedAt: formatThaiDateTime_(r[17]),
        adminNote: String(r[18] || ''),
        fulfillmentStatus: String(r[19] || 'รอดำเนินการ'),
        trackingNumber: String(r[20] || ''),
        orderRound: String(r[25] || 'รอบที่ 1'),
        sizeChangeRequest: (function() { try { return r[26] ? JSON.parse(r[26]) : null; } catch (e) { return null; } })(),
        claimInfo: (function() { try { return r[27] ? JSON.parse(r[27]) : null; } catch (e) { return null; } })(),
        paidHistory: (function() { try { return r[28] ? JSON.parse(r[28]) : []; } catch (e) { return []; } })(),
        trackingLog: (function() { try { return r[29] ? JSON.parse(r[29]) : []; } catch (e) { return []; } })()
      });
    }
  }
  return results;
}

/**
 * แนบสลิปเพิ่มเติมสำหรับคำสั่งซื้อที่จองไว้แล้ว
 */
function uploadSlipForOrder(payload) {
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    const orderId = String(payload.orderId || '').trim();
    if (!orderId || !payload.slipBase64) {
      return { success: false, message: 'ข้อมูลไม่ครบถ้วน กรุณาแนบไฟล์สลิป' };
    }

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const rowNum = i + 1;
        const fullName = String(data[i][2]);
        const savedSlip = saveSlipToDrive_(payload.slipBase64, payload.slipMimeType, orderId, fullName);
        if (!savedSlip) {
          return { success: false, message: 'ไม่สามารถบันทึกไฟล์สลิปได้' };
        }
        const thisAmt = Number(payload.transferAmount) || Number(data[i][10]);
        const thisDt = String(payload.transferDateTime || '').trim() || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
        let hist = [];
        try { hist = JSON.parse(data[i][28] || '[]'); } catch (e) {}
        hist.push({ amount: thisAmt, dateTime: thisDt, slipUrl: savedSlip.viewUrl, status: 'รอตรวจสอบสลิป', verifiedBy: '' });
        sheet.getRange(rowNum, 12).setValue('รอตรวจสอบสลิป'); // PaymentStatus
        sheet.getRange(rowNum, 13).setValue(savedSlip.fileId);
        sheet.getRange(rowNum, 14).setValue(savedSlip.viewUrl);
        sheet.getRange(rowNum, 15).setValue(thisDt);
        sheet.getRange(rowNum, 16).setValue(thisAmt);
        sheet.getRange(rowNum, 19).setValue(''); // Clear AdminNote
        sheet.getRange(rowNum, 29).setValue(JSON.stringify(hist));

        try {
          const settings = getSettingsMap_();
          let aiSummary = '';
          var uploadDupWarning = '';
          if (settings.gemini_api_key) {
            const aiRes = analyzeSlipWithGemini_(payload.slipBase64, payload.slipMimeType, settings.gemini_api_key);
            if (aiRes && aiRes.success) {
              aiSummary = `\n🤖 AI อ่านสลิป: ${aiRes.amount ? aiRes.amount + ' บ.' : '-'} (${aiRes.dateTime || '-'})`;
              if (aiRes.refNo) {
                sheet.getRange(rowNum, 24).setValue(aiRes.refNo);
                const dup = findDuplicateSlipRef_(aiRes.refNo, orderId);
                if (dup && dup.isDuplicate) {
                  uploadDupWarning = `พบเลขอ้างอิงสลิป (${aiRes.refNo}) ซ้ำกับใบจอง ${dup.duplicateOrderId} (${dup.duplicateName})`;
                  sheet.getRange(rowNum, 19).setValue('⚠️ ' + uploadDupWarning);
                  aiSummary += `\n🚨 ${uploadDupWarning}`;
                }
              }
            }
          }
          if (settings.line_channel_token && settings.line_target_id) {
            let appUrl = '';
            try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
            const flex = buildOrderFlexCard_({
              title: '🧾 แนบสลิปเพิ่มเติม',
              headerColor: '#d97706',
              orderId,
              fullName,
              phone: normalizeThaiPhone_(data[i][3]) || String(data[i][3] || ''),
              organization: String(data[i][4] || ''),
              itemsSummary: String(data[i][8] || ''),
              totalAmount: Number(data[i][10]) || 0,
              statusText: 'รอตรวจสอบสลิป',
              aiSummary: aiSummary.replace(/^\n/, ''),
              buttonLabel: 'เปิดตรวจสลิปทันที',
              buttonUrl: appUrl ? appUrl + '?tab=admin' : '',
              postbackData: 'action=approve_slip&orderId=' + orderId,
              slipUrl: savedSlip ? savedSlip.viewUrl : ''
            });
            sendLineFlex_(settings.line_channel_token, settings.line_target_id, `แนบสลิปใหม่ ${orderId}`, flex);
            if ((typeof uploadDupWarning !== 'undefined' && uploadDupWarning) || (typeof aiRes !== 'undefined' && aiRes && aiRes.amount && Number(aiRes.amount) < (Number(data[i][10]) || 0))) {
              sendSlipAnomalyAlert_(settings, appUrl, {
                orderId, fullName, phone: normalizeThaiPhone_(data[i][3]) || String(data[i][3] || ''),
                organization: String(data[i][4] || ''), itemsSummary: String(data[i][8] || ''),
                totalAmount: Number(data[i][10]) || 0,
                reason: (typeof uploadDupWarning !== 'undefined' && uploadDupWarning) ? uploadDupWarning : ('ยอดโอนในสลิป (' + aiRes.amount + ' บ.) น้อยกว่ายอดจอง'),
                aiSummary: aiSummary.replace(/^\n/, ''),
                slipUrl: savedSlip ? savedSlip.viewUrl : ''
              });
            }
          }
        } catch (notifyErr) {}
        return { success: true, slipUrl: savedSlip.viewUrl, paymentStatus: 'รอตรวจสอบสลิป', duplicateWarning: typeof uploadDupWarning !== 'undefined' ? uploadDupWarning : '' };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่คำสั่งจอง ' + orderId };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ตรวจสอบรหัสผ่านแอดมิน
 */
function resolveAdminIdentity_(passcode) {
  const code = String(passcode || '').trim();
  if (!code) return { valid: false, name: '', isSuperAdmin: false };
  const settings = getSettingsMap_();
  const realCode = String(settings.admin_passcode || DEFAULT_ADMIN_PASSCODE).trim();
  if (code === realCode) {
    return { valid: true, name: 'ผู้ดูแลระบบ', isSuperAdmin: true };
  }
  const staffRaw = String(settings.staff_pins || '').trim();
  if (staffRaw) {
    const pairs = staffRaw.split(/[\n,;]+/).map(s => s.trim()).filter(Boolean);
    for (let i = 0; i < pairs.length; i++) {
      const idx = pairs[i].indexOf(':');
      if (idx > -1) {
        const pin = pairs[i].slice(0, idx).trim();
        const rawName = pairs[i].slice(idx + 1).trim();
        if (pin && pin === code) {
          const atIdx = rawName.indexOf('@');
          const staffName = atIdx > -1 ? rawName.slice(0, atIdx).trim() : rawName;
          const orgScope = atIdx > -1 ? rawName.slice(atIdx + 1).trim() : '';
          return { valid: true, name: staffName || 'เจ้าหน้าที่', isSuperAdmin: false, orgScope: orgScope };
        }
      }
    }
  }
  return { valid: false, name: '', isSuperAdmin: false };
}

function verifyAdminPasscode_(passcode) {
  return resolveAdminIdentity_(passcode).valid;
}

function verifyAdminLogin(passcode) {
  ensureSheetsExist_();
  const id = resolveAdminIdentity_(passcode);
  if (id.valid) {
    return { success: true, staffName: id.name, isSuperAdmin: id.isSuperAdmin };
  }
  return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
}

/**
 * ดึงข้อมูลทั้งหมดสำหรับหน้า Dashboard แอดมิน
 */
function getAdminDashboardData(passcode) {
  ensureSheetsExist_();
  const identity = resolveAdminIdentity_(passcode);
  if (!identity.valid) {
    return { success: false, message: 'ไม่มีสิทธิ์เข้าถึง กรุณาเข้าสู่ระบบใหม่' };
  }
  const orgScope = String(identity.orgScope || '').trim();

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const orders = [];
  const sizeStats = {};

  let totalOrders = 0;
  let pendingCheckCount = 0;
  let confirmedCount = 0;
  let totalConfirmedRevenue = 0;
  let totalShirtsQty = 0;

  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    if (!r[0]) continue;
    if (orgScope && String(r[4] || '').trim() !== orgScope) continue;
    totalOrders++;

    const status = String(r[11] || '');
    const amount = Number(r[10]) || 0;
    const qty = Number(r[9]) || 0;
    totalShirtsQty += qty;

    if (status === 'รอตรวจสอบสลิป') pendingCheckCount++;
    if (status === 'ยืนยันการชำระเงินแล้ว') {
      confirmedCount++;
      totalConfirmedRevenue += amount;
    }

    let itemsArr = [];
    try {
      itemsArr = JSON.parse(r[7] || '[]');
      if (status !== 'ยกเลิก') {
        itemsArr.forEach(it => {
          const sz = it.size || 'ไม่ระบุ';
          sizeStats[sz] = (sizeStats[sz] || 0) + (Number(it.qty) || 0);
        });
      }
    } catch (e) {}

    orders.push({
      orderId: String(r[0]),
      timestamp: formatThaiDateTime_(r[1]),
      createdAtMs: (r[1] instanceof Date ? r[1].getTime() : (r[1] ? (new Date(r[1]).getTime() || 0) : 0)),
      hasLine: Boolean(String(r[22] || '').trim()),
      fullName: String(r[2]),
      phone: normalizeThaiPhone_(r[3]) || String(r[3]),
      organization: String(r[4]),
      receiveMethod: String(r[5]),
      address: String(r[6]),
      items: itemsArr,
      itemsSummary: String(r[8]),
      totalQty: qty,
      totalAmount: amount,
      paymentStatus: status,
      slipFileId: String(r[12] || ''),
      slipUrl: String(r[13] || ''),
      transferDateTime: formatThaiDateTime_(r[14]),
      transferAmount: r[15] ? Number(r[15]) : '',
      verifiedBy: String(r[16] || ''),
      verifiedAt: formatThaiDateTime_(r[17]),
      adminNote: String(r[18] || ''),
      fulfillmentStatus: String(r[19] || 'รอดำเนินการ'),
      trackingNumber: String(r[20] || ''),
      slipRefNo: String(r[23] || ''),
      recipientName: String(r[24] || ''),
      orderRound: String(r[25] || 'รอบที่ 1'),
      sizeChangeRequest: (function() { try { return r[26] ? JSON.parse(r[26]) : null; } catch (e) { return null; } })(),
      claimInfo: (function() { try { return r[27] ? JSON.parse(r[27]) : null; } catch (e) { return null; } })(),
      paidHistory: (function() { try { return r[28] ? JSON.parse(r[28]) : []; } catch (e) { return []; } })(),
      trackingLog: (function() { try { return r[29] ? JSON.parse(r[29]) : []; } catch (e) { return []; } })()
    });
  }

  const settings = getSettingsMap_();
  const idInfo = resolveAdminIdentity_(passcode);
  return {
    success: true,
    staffName: idInfo.name,
    isSuperAdmin: idInfo.isSuperAdmin,
    orgScope: orgScope,
    stats: {
      totalOrders,
      pendingCheckCount,
      confirmedCount,
      totalConfirmedRevenue,
      totalShirtsQty,
      sizeStats
    },
    orders: orders,
    products: getProductsList_(false),
    stockBuffer: getStockBufferMap_(),
    factoryStockIn: getFactoryStockInList_(),
    projectExpenses: getProjectExpensesList_(),
    cashDeposits: getCashDepositsList_(),
    settings: {
      org_name: settings.org_name || '',
      current_round: settings.current_round || 'รอบที่ 1',
      theme_color: settings.theme_color || 'red',
      logo_url: normalizeDriveImageUrl_(settings.logo_url || ''),
    a5_bg_url: normalizeDriveImageUrl_(settings.a5_bg_url || ''),
    org_list: settings.org_list || 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รพ.สต.บ้านหนองบัว,รพ.สต.บ้านปวงคำ,รพ.สต.บ้านแม่เหวย,รพ.สต.บ้านแม่อุสุ,รพ.สต.บ้านแม่หละ,รพ.สต.บ้านแม่สอง,รพ.สต.บ้านแม่วะหลวง,สถานศึกษา/โรงเรียน,อบต./เทศบาล,ประชาชนทั่วไป',
      promptpay_id: settings.promptpay_id || '',
      bank_name: settings.bank_name || '',
      bank_account: settings.bank_account || '',
      bank_account_name: settings.bank_account_name || '',
      shipping_fee: settings.shipping_fee || '50',
      payment_mode: settings.payment_mode || 'BOTH',
      order_open: settings.order_open || 'TRUE',
      order_deadline: settings.order_deadline || '',
      contact_info: settings.contact_info || '',
      pickup_note: settings.pickup_note || '***กรุณานำใบยืนยันนี้ (หรือ QR Code) มาแสดงต่อเจ้าหน้าที่เพื่อรับเสื้อ',
      pickup_points: settings.pickup_points || 'สสอ.ท่าสองยาง,รพ.ท่าสองยาง,รับผ่านตัวแทน รพ.สต.',
      pickup_slots: settings.pickup_slots || '',
      bank_qr_url: normalizeDriveImageUrl_(settings.bank_qr_url || ''),
      line_channel_token: settings.line_channel_token || '',
      line_target_id: settings.line_target_id || '',
      gemini_api_key: settings.gemini_api_key || '',
      ai_knowledge_base: settings.ai_knowledge_base || '',
      liff_id: settings.liff_id || '',
      line_oa_id: settings.line_oa_id || '@759iuyzn',
      staff_pins: settings.staff_pins || '',
      round_accounts: settings.round_accounts || ''
    }
  };
}

/**
 * แอดมินกดยืนยัน / ปฏิเสธสลิป / อัปเดตสถานะจัดส่ง
 */
function updateOrderStatus(payload) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  let lockReleased = false;
  try {
    const orderId = String(payload.orderId || '').trim();
    const action = String(payload.action || '');
    const verifier = String(payload.verifiedBy || 'เจ้าหน้าที่').trim();
    const note = String(payload.adminNote || '').trim();

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const rowNum = i + 1;
        if (action === 'confirm_payment' || action === 'confirm_cash') {
          const isCash = action === 'confirm_cash';
          const finalNote = isCash ? (note ? (note + ' | รับเงินสดหน้างาน') : 'รับเงินสดหน้างาน') : note;
          const histStatus = isCash ? 'ยืนยันแล้ว (เงินสด)' : 'ยืนยันแล้ว';
          let hist = [];
          try { hist = JSON.parse(data[i][28] || '[]'); } catch (e) {}
          if (hist.length === 0) {
            hist.push({ amount: Number(data[i][15] || data[i][10]) || 0, dateTime: String(data[i][14] || nowStr), slipUrl: String(data[i][13] || ''), status: histStatus, verifiedBy: verifier });
          } else {
            hist.forEach(h => { if (h.status === 'รอตรวจสอบสลิป') { h.status = histStatus; h.verifiedBy = verifier; } });
          }
          sheet.getRange(rowNum, 12).setValue('ยืนยันการชำระเงินแล้ว');
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
          sheet.getRange(rowNum, 19).setValue(finalNote);
          sheet.getRange(rowNum, 29).setValue(JSON.stringify(hist));
          notifyCustomerStatus_(data[i], 'ยืนยันการชำระเงินแล้ว', finalNote);
        } else if (action === 'confirm_partial') {
          let hist = [];
          try { hist = JSON.parse(data[i][28] || '[]'); } catch (e) {}
          const lastAmt = Number(payload.partialAmount || data[i][15]) || 0;
          if (hist.length === 0) {
            hist.push({ amount: lastAmt, dateTime: String(data[i][14] || nowStr), slipUrl: String(data[i][13] || ''), status: 'ยืนยันแล้ว', verifiedBy: verifier });
          } else {
            let updatedAny = false;
            hist.forEach(h => { if (h.status === 'รอตรวจสอบสลิป') { h.status = 'ยืนยันแล้ว'; h.verifiedBy = verifier; if (payload.partialAmount) h.amount = lastAmt; updatedAny = true; } });
            if (!updatedAny && payload.partialAmount) {
              hist.push({ amount: lastAmt, dateTime: nowStr, slipUrl: '', status: 'ยืนยันแล้ว', verifiedBy: verifier });
            }
          }
          const paidSum = hist.filter(h => h.status === 'ยืนยันแล้ว').reduce((s, h) => s + (Number(h.amount) || 0), 0);
          const totalReq = Number(data[i][10]) || 0;
          const newStatus = paidSum >= totalReq ? 'ยืนยันการชำระเงินแล้ว' : 'มัดจำแล้ว/รอชำระส่วนที่เหลือ';
          const autoNote = note || (`ชำระแล้ว ${paidSum.toLocaleString()} บ.` + (paidSum < totalReq ? ` (คงเหลือ ${(totalReq - paidSum).toLocaleString()} บ.)` : ''));
          sheet.getRange(rowNum, 12).setValue(newStatus);
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
          sheet.getRange(rowNum, 19).setValue(autoNote);
          sheet.getRange(rowNum, 29).setValue(JSON.stringify(hist));
          notifyCustomerStatus_(data[i], newStatus, autoNote);
        } else if (action === 'reject_slip') {
          const rejNote = note || 'กรุณาตรวจสอบและแนบสลิปใหม่อีกครั้ง';
          sheet.getRange(rowNum, 12).setValue('สลิปไม่ถูกต้อง/รอแนบใหม่');
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
          sheet.getRange(rowNum, 19).setValue(rejNote);
          notifyCustomerStatus_(data[i], 'สลิปไม่ถูกต้อง/รอแนบใหม่', rejNote);
        } else if (action === 'update_fulfillment' || action === 'mark_fulfilled') {
          const newStage = action === 'mark_fulfilled'
            ? 'รับเสื้อ/จัดส่งแล้ว'
            : (String(payload.fulfillmentStatus || 'รอดำเนินการ').trim() || 'รอดำเนินการ');
          const locText = String(payload.deliveryLocation || '').trim();
          sheet.getRange(rowNum, 20).setValue(newStage);
          if (payload.trackingNumber !== undefined) {
            sheet.getRange(rowNum, 21).setValue(String(payload.trackingNumber || '').trim());
          }
          if (payload.recipientName !== undefined) {
            sheet.getRange(rowNum, 25).setValue(String(payload.recipientName || '').trim());
          }
          if (note) {
            sheet.getRange(rowNum, 19).setValue(note);
          }
          if (!String(data[i][16] || '').trim()) {
            sheet.getRange(rowNum, 17).setValue(verifier);
            sheet.getRange(rowNum, 18).setValue(nowStr);
          }
          let tLog = [];
          try { tLog = JSON.parse(data[i][29] || '[]'); } catch (e) {}
          tLog.push({
            stage: newStage,
            location: locText || String(data[i][5] || ''),
            trackingNumber: String(payload.trackingNumber !== undefined ? payload.trackingNumber : (data[i][20] || '')).trim(),
            note: note,
            time: nowStr,
            by: verifier
          });
          sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
          data[i][19] = newStage;
          if (payload.trackingNumber !== undefined) data[i][20] = String(payload.trackingNumber || '').trim();
          data[i][29] = JSON.stringify(tLog);
          if (newStage !== 'รอดำเนินการ' || (payload.trackingNumber && String(payload.trackingNumber).trim())) {
            const msgExtra = [locText ? ('สถานที่: ' + locText) : '', note].filter(Boolean).join(' | ');
            try { notifyCustomerStatus_(data[i], newStage, msgExtra); } catch (e) {}
          }
        } else if (action === 'cancel_order') {
          sheet.getRange(rowNum, 12).setValue('ยกเลิก');
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
          sheet.getRange(rowNum, 19).setValue(note);
        }
        return { success: true };
      }
    }
    return { success: false, message: 'ไม่พบคำสั่งซื้อ' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * บันทึกการตั้งค่าระบบและบัญชีรับเงินจากหน้า Admin
 */
function saveAssetToDrive_(base64Data, mimeType, prefix) {
  if (!base64Data) return '';
  const folder = DriveApp.getFolderById(SLIP_FOLDER_ID);
  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const decoded = Utilities.base64Decode(cleanBase64);
  const ext = (mimeType && mimeType.indexOf('png') > -1) ? 'png' : 'jpg';
  const fileName = `${prefix}_${Date.now()}.${ext}`;
  const blob = Utilities.newBlob(decoded, mimeType || 'image/jpeg', fileName);
  const file = folder.createFile(blob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return `https://drive.google.com/thumbnail?id=${file.getId()}&sz=w1000`;
}

function saveAdminSettings(payload) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }

  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  const updates = payload.settings || {};

  if (payload.logoBase64) {
    updates.logo_url = saveAssetToDrive_(payload.logoBase64, payload.logoMimeType, 'LOGO');
  } else if (updates.logo_url !== undefined) {
    updates.logo_url = normalizeDriveImageUrl_(updates.logo_url);
  }
  if (payload.a5BgBase64) {
    updates.a5_bg_url = saveAssetToDrive_(payload.a5BgBase64, payload.a5BgMimeType, 'A5_BG');
  } else if (updates.a5_bg_url !== undefined) {
    updates.a5_bg_url = normalizeDriveImageUrl_(updates.a5_bg_url);
  }
  if (payload.bankQrBase64) {
    updates.bank_qr_url = saveAssetToDrive_(payload.bankQrBase64, payload.bankQrMimeType, 'BANK_QR');
  } else if (updates.bank_qr_url !== undefined) {
    updates.bank_qr_url = normalizeDriveImageUrl_(updates.bank_qr_url);
  }

  const keyRowMap = {};
  for (let i = 1; i < data.length; i++) {
    keyRowMap[String(data[i][0]).trim()] = i + 1;
  }

  Object.keys(updates).forEach(k => {
    if (k === 'new_passcode') {
      if (updates[k] && keyRowMap['admin_passcode']) {
        sheet.getRange(keyRowMap['admin_passcode'], 2).setValue(String(updates[k]).trim());
      }
      return;
    }
    let valToSave = String(updates[k]);
    if ((k === 'promptpay_id' || k === 'bank_account') && /^0/.test(valToSave)) {
      valToSave = "'" + valToSave;
    }
    if (keyRowMap[k]) {
      const rng = sheet.getRange(keyRowMap[k], 2);
      if (k === 'promptpay_id' || k === 'bank_account') rng.setNumberFormat('@');
      rng.setValue(valToSave);
    } else {
      sheet.appendRow([k, valToSave, '']);
    }
  });

  return { success: true, logo_url: updates.logo_url || '' };
}

function saveAdminProduct(payload) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }

  const p = payload.product || {};
  const name = String(p.name || '').trim();
  if (!name) {
    return { success: false, message: 'กรุณาระบุชื่อแบบเสื้อ' };
  }

  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_PRODUCTS);
  const data = sheet.getDataRange().getValues();

  let prodId = String(p.id || '').trim();
  let targetRow = -1;
  if (prodId) {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === prodId) {
        targetRow = i + 1;
        break;
      }
    }
  }
  if (!prodId) {
    prodId = 'P' + String(data.length).padStart(3, '0');
  }

  let imageUrlsArr = String(p.imageUrl || '').split(/[,\n]+/).map(s => normalizeDriveImageUrl_(s.trim())).filter(Boolean);
  if (payload.imageBase64) {
    const uploadedUrl = saveAssetToDrive_(payload.imageBase64, payload.imageMimeType, 'SHIRT_' + prodId);
    if (uploadedUrl) {
      const repIdx = typeof payload.replaceImageIndex === 'number' ? payload.replaceImageIndex : -1;
      if (repIdx >= 0 && repIdx < imageUrlsArr.length) {
        imageUrlsArr[repIdx] = uploadedUrl;
      } else {
        imageUrlsArr.push(uploadedUrl);
      }
    }
  }
  let imageUrl = imageUrlsArr.join(', ');

  const rowValues = [
    prodId,
    name,
    String(p.category || 'เสื้อ').trim(),
    Number(p.price) || 0,
    String(p.sizes || 'S,M,L,XL').trim(),
    String(p.colors || 'มาตรฐาน').trim(),
    p.active ? 'TRUE' : 'FALSE',
    imageUrl,
    String(p.sizeChart || '').trim(),
    Number(p.costPrice) || 0
  ];

  if (targetRow > 0) {
    sheet.getRange(targetRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return {
    success: true,
    products: getProductsList_(false),
    activeProducts: getProductsList_(true)
  };
}


/**
 * ผู้จองยกเลิกคำสั่งจองด้วยตนเอง (เฉพาะสถานะ รอชำระเงิน)
 */
function customerCancelOrder(payload) {
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String(payload.orderId || '').trim();
    const phoneDigits = String(payload.phone || '').replace(/[^0-9]/g, '');
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const rowPhone = normalizeThaiPhone_(data[i][3]);
        if (phoneDigits && rowPhone !== phoneDigits) {
          return { success: false, message: 'เบอร์โทรศัพท์ไม่ตรงกับข้อมูลผู้สั่งจอง' };
        }
        const status = String(data[i][11] || '');
        if (status !== 'รอชำระเงิน') {
          return { success: false, message: 'สามารถยกเลิกเองได้เฉพาะรายการที่ยังไม่ชำระเงินเท่านั้น' };
        }
        const rowNum = i + 1;
        sheet.getRange(rowNum, 12).setValue('ยกเลิก');
        sheet.getRange(rowNum, 19).setValue('ผู้จองยกเลิกคำสั่งจองด้วยตนเอง (' + nowStr + ')');
        return { success: true };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่คำสั่งจอง' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ผู้จองแก้ไขไซส์/สี/จำนวนด้วยตนเอง (เฉพาะสถานะ รอชำระเงิน)
 */
function customerUpdateOrderItems(payload) {
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String(payload.orderId || '').trim();
    const phoneDigits = String(payload.phone || '').replace(/[^0-9]/g, '');
    const newItems = payload.items || [];
    if (!orderId || newItems.length === 0) {
      return { success: false, message: 'กรุณาระบุรายการเสื้ออย่างน้อย 1 รายการ' };
    }

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const settings = getSettingsMap_();
    const products = getProductsList_(false);
    const productMap = {};
    products.forEach(p => { productMap[p.id] = p; });

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const rowPhone = normalizeThaiPhone_(data[i][3]);
        if (phoneDigits && rowPhone !== phoneDigits) {
          return { success: false, message: 'เบอร์โทรศัพท์ไม่ตรงกับข้อมูลผู้สั่งจอง' };
        }
        const status = String(data[i][11] || '');
        if (status !== 'รอชำระเงิน') {
          return { success: false, message: 'สามารถแก้ไขได้เฉพาะรายการที่ยังไม่ชำระเงินเท่านั้น' };
        }

        let totalQty = 0;
        let itemsSubtotal = 0;
        const verifiedItems = [];
        const summaryParts = [];

        for (let j = 0; j < newItems.length; j++) {
          const it = newItems[j];
          const prod = productMap[it.productId];
          if (!prod) continue;
          const qty = Math.max(1, parseInt(it.qty, 10) || 1);
          const lineTotal = prod.price * qty;
          totalQty += qty;
          itemsSubtotal += lineTotal;
          verifiedItems.push({
            productId: prod.id,
            productName: prod.name,
            color: String(it.color || ''),
            size: String(it.size || ''),
            qty: qty,
            unitPrice: prod.price,
            lineTotal: lineTotal
          });
          summaryParts.push(`${prod.name} (${it.color}/${it.size}) x${qty}`);
        }

        if (verifiedItems.length === 0) {
          return { success: false, message: 'ไม่พบข้อมูลสินค้าที่ถูกต้อง' };
        }

        const receiveMethod = String(data[i][5] || '');
        const shippingFee = receiveMethod === 'จัดส่งพัสดุ' ? (Number(settings.shipping_fee) || 0) : 0;
        const totalAmount = itemsSubtotal + shippingFee;
        const rowNum = i + 1;

        sheet.getRange(rowNum, 8).setValue(JSON.stringify(verifiedItems));
        sheet.getRange(rowNum, 9).setValue(summaryParts.join(', '));
        sheet.getRange(rowNum, 10).setValue(totalQty);
        sheet.getRange(rowNum, 11).setValue(totalAmount);

        return {
          success: true,
          totalAmount: totalAmount,
          itemsSummary: summaryParts.join(', ')
        };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่คำสั่งจอง' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}


function isOrderCurrentlyOpen_(settings) {
  if (String(settings.order_open || 'TRUE').toUpperCase() !== 'TRUE') return false;
  if (settings.order_deadline) {
    const dl = new Date(settings.order_deadline);
    if (!isNaN(dl.getTime()) && new Date() > dl) return false;
  }
  return true;
}

function sendLinePush_(channelToken, targetId, text) {
  if (!channelToken || !targetId || !text) return;
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: JSON.stringify({
      to: targetId,
      messages: [{ type: 'text', text: text }]
    }),
    muteHttpExceptions: true
  });
}

function callGeminiWithFallback_(apiKey, requestPayload) {
  const models = ['gemini-2.5-flash', 'gemini-2.5-flash-lite', 'gemini-2.0-flash'];
  let lastErr = '';
  for (let i = 0; i < models.length; i++) {
    const model = models[i];
    const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(apiKey);
    try {
      const payloadToSend = JSON.parse(JSON.stringify(requestPayload));
      if (model.indexOf('2.5') === -1 && payloadToSend.generationConfig && payloadToSend.generationConfig.thinkingConfig) {
        delete payloadToSend.generationConfig.thinkingConfig;
      }
      const res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payloadToSend),
        muteHttpExceptions: true
      });
      const code = res.getResponseCode();
      const json = JSON.parse(res.getContentText() || '{}');
      if (code === 200 && json.candidates && json.candidates[0] && json.candidates[0].content) {
        return { success: true, json: json, model: model };
      }
      lastErr = (json.error && json.error.message) ? json.error.message : ('HTTP ' + code);
    } catch (e) {
      lastErr = e.message;
    }
    if (i < models.length - 1) Utilities.sleep(500);
  }
  const friendly = (String(lastErr).toLowerCase().indexOf('demand') > -1 || String(lastErr).indexOf('503') > -1 || String(lastErr).indexOf('429') > -1)
    ? 'ขณะนี้ระบบ AI มีผู้ใช้งานหนาแน่นชั่วคราว กรุณากดลองใหม่อีกครั้งในอีกสักครู่ครับ'
    : ('Gemini Error: ' + lastErr);
  return { success: false, message: friendly };
}

function analyzeSlipWithGemini_(base64Data, mimeType, apiKey) {
  if (!base64Data || !apiKey) return { success: false, message: 'ยังไม่ได้ตั้งค่า Gemini API Key' };
  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const prompt = 'อ่านข้อมูลจากสลิปโอนเงินนี้ แล้วตอบเป็น JSON object ที่มี key: amount (ตัวเลขยอดเงิน ไม่มีจุลภาค หรือ null), dateTime (วันเวลาที่โอน), refNo (รหัสอ้างอิง/เลขที่รายการ Transaction ID เฉพาะตัวเลขหรือตัวอักษรติดกัน ไม่เอาชื่อธนาคาร ถ้าไม่พบให้เป็นค่าว่าง), bankOrRef (ชื่อธนาคารและเลขที่อ้างอิงย่อ), receiver (ชื่อผู้รับโอนถ้ามี)';

  const callRes = callGeminiWithFallback_(apiKey, {
    contents: [{
      parts: [
        { text: prompt },
        { inlineData: { mimeType: mimeType || 'image/jpeg', data: cleanBase64 } }
      ]
    }],
    generationConfig: {
      responseMimeType: 'application/json',
      thinkingConfig: { thinkingBudget: 0 }
    }
  });
  if (!callRes.success) {
    return { success: false, message: callRes.message };
  }
  const json = callRes.json;
  const text = json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts[0]
    ? json.candidates[0].content.parts[0].text : '';
  const cleaned = text.replace(/```json|```/g, '').trim();
  const match = cleaned.match(/\{[\s\S]*\}/);
  const jsonStr = match ? match[0] : cleaned;
  try {
    const parsed = JSON.parse(jsonStr);
    let amt = null;
    if (parsed.amount !== null && parsed.amount !== undefined && parsed.amount !== '') {
      const n = parseFloat(String(parsed.amount).replace(/,/g, ''));
      if (!isNaN(n)) amt = n;
    }
    return {
      success: true,
      amount: amt,
      dateTime: parsed.dateTime || '',
      refNo: String(parsed.refNo || '').trim(),
      bankOrRef: parsed.bankOrRef || '',
      receiver: parsed.receiver || ''
    };
  } catch (e) {
    return { success: false, message: 'AI ไม่สามารถแยกข้อมูลสลิปได้ชัดเจน (' + cleaned.slice(0, 80) + ')' };
  }
}

/**
 * ให้แอดมินกดเรียก AI อ่านสลิปจากไฟล์ใน Drive ในหน้าตรวจสลิป
 */
function analyzeSlipByOrderId(passcode, orderId) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const settings = getSettingsMap_();
  if (!settings.gemini_api_key) {
    return { success: false, message: 'กรุณาตั้งค่า Gemini API Key ในเมนูตั้งค่าก่อน' };
  }
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(orderId).trim()) {
      const fileId = String(data[i][12] || '').trim();
      if (!fileId) return { success: false, message: 'คำสั่งจองนี้ยังไม่มีไฟล์สลิป' };
      const file = DriveApp.getFileById(fileId);
      const blob = file.getBlob();
      const b64 = Utilities.base64Encode(blob.getBytes());
      const res = analyzeSlipWithGemini_(b64, blob.getContentType(), settings.gemini_api_key);
      if (res && res.success) {
        if (res.refNo) {
          ss.getSheetByName(SHEET_ORDERS).getRange(i + 1, 24).setValue(res.refNo);
        }
        res.duplicateCheck = res.refNo ? findDuplicateSlipRef_(res.refNo, orderId) : { isDuplicate: false };
      }
      return res;
    }
  }
  return { success: false, message: 'ไม่พบคำสั่งจอง' };
}


/**
 * แจ้งเตือนผู้จองผ่าน LINE หรือ อีเมล เมื่อเจ้าหน้าที่ยืนยัน/ปฏิเสธสลิป
 */
function notifyCustomerStatus_(row, newStatus, note) {
  try {
    const settings = getSettingsMap_();
    const orderId = String(row[0] || '');
    const fullName = String(row[2] || '');
    const itemsSummary = String(row[8] || '');
    const totalAmount = Number(row[10]) || 0;
    const email = String(row[21] || '').trim();
    const lineUserId = String(row[22] || '').trim();
    let appUrl = '';
    try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

    let statusText = `ℹ️ อัปเดตสถานะ: ${newStatus}` + (note ? ` (${note})` : '');
    if (newStatus === 'ยืนยันการชำระเงินแล้ว') {
      statusText = `✅ ยืนยันการชำระเงินเรียบร้อยแล้ว! ท่านสามารถเปิด E-Ticket เพื่อใช้รับเสื้อได้`;
    } else if (newStatus === 'สลิปไม่ถูกต้อง/รอแนบใหม่') {
      statusText = `⚠️ สลิปการโอนเงินไม่ถูกต้อง/รอแนบใหม่ (${note || '-'})`;
    } else if (newStatus === 'พร้อมรับเสื้อ' || newStatus === 'กำลังส่งมอบ') {
      statusText = `📦 เสื้อของคุณพร้อมให้รับแล้ว!` + (note ? ` (${note})` : '');
    } else if (newStatus === 'กำลังจัดส่ง' || newStatus === 'รับเสื้อ/จัดส่งแล้ว') {
      const trk = String(row[20] || '').trim();
      statusText = `🚚 อัปเดตสถานะ: ${newStatus}` + (trk ? ` | เลขพัสดุ: ${trk}` : '') + (note ? ` (${note})` : '');
    }

    if (settings.line_channel_token) {
      const flex = buildTimelineFlexCard_(row, appUrl, note ? (newStatus + ' - ' + note) : newStatus);
      // ส่งเข้า LINE ผู้จอง (ถ้ามี LineUserId จาก LIFF หรือการผูกบัญชี)
      if (lineUserId) {
        if (newStatus === 'ยืนยันการชำระเงินแล้ว') {
          const eticketFlex = buildETicketQrFlexCard_(row, settings, appUrl);
          const refFlex = buildThankYouReferralFlexCard_(row, settings, appUrl);
          sendLineMessages_(settings.line_channel_token, lineUserId, [
            { type: 'flex', altText: `อัปเดตสถานะ ${orderId}: ${newStatus}`, contents: flex },
            { type: 'flex', altText: `🎫 E-Ticket รับเสื้อ ${orderId}`, contents: eticketFlex },
            { type: 'flex', altText: `ขอบคุณที่ร่วมสนับสนุน TO BE NUMBER ONE ท่าสองยาง`, contents: refFlex }
          ]);
        } else {
          sendLineFlex_(settings.line_channel_token, lineUserId, `อัปเดตสถานะ ${orderId}: ${newStatus}`, flex);
        }
      }
      // ส่งเข้า LINE เจ้าหน้าที่ด้วย (ถ้าตั้งค่า line_target_id ไว้ และไม่ซ้ำกับผู้จอง)
      if (settings.line_target_id && settings.line_target_id !== lineUserId) {
        const isPaidUnfulfilled = String(row[11] || '') === 'ยืนยันการชำระเงินแล้ว' && String(row[19] || '') !== 'รับเสื้อ/จัดส่งแล้ว';
        if (isPaidUnfulfilled) {
          const admFlex = buildOrderFlexCard_({
            title: '📦 อัปเดตสถานะ: ' + newStatus,
            headerColor: '#0369a1',
            orderId: orderId,
            fullName: fullName,
            phone: normalizeThaiPhone_(row[3]) || String(row[3] || ''),
            organization: String(row[4] || ''),
            itemsSummary: itemsSummary,
            totalAmount: totalAmount,
            statusText: String(row[19] || 'รอดำเนินการ') + (note ? ' (' + note + ')' : ''),
            handoverOrderId: orderId,
            buttonLabel: 'เปิดหน้าเจ้าหน้าที่',
            buttonUrl: appUrl ? appUrl + '?tab=admin' : ''
          });
          sendLineFlex_(settings.line_channel_token, settings.line_target_id, `อัปเดตสถานะ ${orderId}: ${newStatus}`, admFlex);
        } else {
          sendLineFlex_(settings.line_channel_token, settings.line_target_id, `อัปเดตสถานะ ${orderId}: ${newStatus}`, flex);
        }
      }
    }

    if (email && email.indexOf('@') > -1) {
      const subject = `[${orderId}] แจ้งสถานะการสั่งจองเสื้อ ${settings.org_name || 'TO BE NUMBER ONE ปี 2027'}`;
      const body = `เรียน คุณ${fullName}\n\nคำสั่งจองเลขที่: ${orderId}\nรายการ: ${itemsSummary}\nยอดชำระ: ${totalAmount.toLocaleString()} บาท\nสถานะล่าสุด: ${statusText}\n${appUrl ? '\nตรวจสอบสถานะและพิมพ์ E-Ticket ได้ที่: ' + appUrl : ''}`;
      MailApp.sendEmail(email, subject, body);
    }
  } catch (e) {}
}

/**
 * บันทึกรับเสื้อแบบกลุ่ม (หลาย OrderID พร้อมกัน)
 */
function bulkMarkFulfilled(payload) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const orderIds = payload.orderIds || [];
  if (!orderIds.length) {
    return { success: false, message: 'กรุณาเลือกรายการอย่างน้อย 1 รายการ' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const idSet = {};
    orderIds.forEach(id => { idSet[String(id).trim()] = true; });
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    let count = 0;
    for (let i = 1; i < data.length; i++) {
      if (idSet[String(data[i][0]).trim()]) {
        sheet.getRange(i + 1, 20).setValue('รับเสื้อ/จัดส่งแล้ว');
        count++;
      }
    }
    return { success: true, updatedCount: count };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function sendLineFlex_(channelToken, targetId, altText, flexContents) {
  if (!channelToken || !targetId || !flexContents) return;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: JSON.stringify({
      to: targetId,
      messages: [{
        type: 'flex',
        altText: altText || 'แจ้งเตือนระบบสั่งจองเสื้อ',
        contents: flexContents
      }]
    }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    Logger.log('LINE Flex Error (' + res.getResponseCode() + '): ' + res.getContentText());
  }
}

function sendLineMessages_(channelToken, targetId, messages) {
  if (!channelToken || !targetId || !messages || !messages.length) return;
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + channelToken },
    payload: JSON.stringify({ to: targetId, messages: messages.slice(0, 5) }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    Logger.log('LINE Push Messages Error (' + res.getResponseCode() + '): ' + res.getContentText());
  }
}

function buildETicketQrFlexCard_(row, settings, appUrl) {
  const oid = String(row[0] || '');
  const fullName = String(row[2] || '-');
  const org = String(row[4] || '-');
  const recv = String(row[5] || '-');
  const itemsSummary = String(row[8] || '-');
  const totalQty = Number(row[9]) || 0;
  const qrUrl = 'https://quickchart.io/qr?size=320&margin=2&text=' + encodeURIComponent(oid);
  const trackLink = appUrl ? (appUrl + '?tab=track&q=' + encodeURIComponent(oid) + '&eticket=1') : '';
  return {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#047857', paddingAll: '14px',
      contents: [
        { type: 'text', text: '🎫 E-TICKET สำหรับรับเสื้อ', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: (settings.org_name || 'TO BE NUMBER ONE ปี 2027') + ' | ' + oid, color: '#d1fae5', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    hero: {
      type: 'image',
      url: qrUrl,
      size: 'md',
      aspectRatio: '1:1',
      aspectMode: 'fit',
      backgroundColor: '#ffffff'
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '14px',
      contents: [
        { type: 'text', text: 'เลขที่ใบจอง: ' + oid, size: 'md', weight: 'bold', color: '#0f172a', align: 'center' },
        { type: 'text', text: 'แสดง QR Code นี้ให้เจ้าหน้าที่สแกนวันรับเสื้อได้เลยครับ', size: 'xxs', color: '#047857', align: 'center', wrap: true },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: 'ผู้จอง: ' + fullName + ' (' + org + ')', size: 'xs', weight: 'bold', color: '#1e293b', wrap: true, margin: 'sm' },
        { type: 'text', text: 'รายการ: ' + itemsSummary + ' (รวม ' + totalQty + ' ตัว)', size: 'xs', color: '#475569', wrap: true },
        { type: 'text', text: 'วิธีรับ: ' + recv, size: 'xs', color: '#0369a1', wrap: true }
      ]
    },
    ...(trackLink ? {
      footer: {
        type: 'box', layout: 'vertical', paddingAll: '12px',
        contents: [{
          type: 'button', style: 'primary', color: '#047857', height: 'sm',
          action: { type: 'uri', label: 'เปิดใบยืนยัน A5 บนเว็บ', uri: trackLink }
        }]
      }
    } : {})
  };
}

function sendLastCallBroadcast(passcode, includeUnpaidUsers) {
  if (!verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  const targetId = String(settings.line_target_id || '').trim();
  if (!token) return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token' };

  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  const dlStr = settings.order_deadline ? formatThaiDateTime_(settings.order_deadline) : 'เร็วๆ นี้';

  const card = {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#b91c1c', paddingAll: '14px',
      contents: [
        { type: 'text', text: '📣 โค้งสุดท้ายก่อนปิดรอบจอง!', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: (settings.org_name || 'TO BE NUMBER ONE ปี 2027') + ' (' + (settings.current_round || 'รอบที่ 1') + ')', color: '#fee2e2', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
      contents: [
        { type: 'text', text: '⏰ กำหนดปิดรับจอง: ' + dlStr, size: 'sm', weight: 'bold', color: '#b91c1c', wrap: true },
        { type: 'text', text: 'ท่านที่ยังไม่ได้สั่งจองหรือยังไม่ได้แนบสลิปโอนเงิน สามารถดำเนินการได้ทันทีก่อนปิดรอบครับ', size: 'xs', color: '#334155', wrap: true }
      ]
    },
    ...(appUrl ? {
      footer: {
        type: 'box', layout: 'vertical', paddingAll: '12px',
        contents: [{
          type: 'button', style: 'primary', color: '#b91c1c', height: 'sm',
          action: { type: 'uri', label: '🛒 สั่งจอง / แนบสลิปเลย', uri: appUrl }
        }]
      }
    } : {})
  };

  let sentCount = 0;
  if (targetId) {
    sendLineFlex_(token, targetId, '📣 โค้งสุดท้ายก่อนปิดรอบจองเสื้อ!', card);
    sentCount++;
  }

  if (includeUnpaidUsers) {
    const ss = getSpreadsheet_();
    const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
    const seen = {};
    for (let i = 1; i < data.length; i++) {
      const uid = String(data[i][22] || '').trim();
      const pay = String(data[i][11] || '');
      if (uid && !seen[uid] && (pay === 'รอชำระเงิน' || pay === 'สลิปไม่ถูกต้อง/รอแนบใหม่')) {
        seen[uid] = true;
        sendLineFlex_(token, uid, '📣 โค้งสุดท้ายก่อนปิดรอบจองเสื้อ! (ใบจอง ' + data[i][0] + ')', card);
        sentCount++;
      }
    }
  }
  return { success: true, message: 'ส่งแจ้งเตือนโค้งสุดท้ายเข้า LINE แล้ว (' + sentCount + ' เป้าหมาย)' };
}

function getStockBufferMap_() {
  const settings = getSettingsMap_();
  let map = {};
  try { map = JSON.parse(settings.stock_buffer || '{}'); } catch (e) {}
  return map;
}

function saveStockBuffer(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_SETTINGS);
    const data = sheet.getDataRange().getValues();
    const jsonStr = JSON.stringify(payload.stockBuffer || {});
    let updated = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === 'stock_buffer') {
        sheet.getRange(i + 1, 2).setValue(jsonStr);
        updated = true;
        break;
      }
    }
    if (!updated) sheet.appendRow(['stock_buffer', jsonStr]);
    return { success: true, stockBuffer: payload.stockBuffer || {} };
  } finally {
    lock.releaseLock();
  }
}

function adjustStockBuffer(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const map = getStockBufferMap_();
    if (payload.mode === 'swap') {
      const fromSz = String(payload.fromSize || '').trim();
      const toSz = String(payload.toSize || '').trim();
      const qty = Math.max(1, Number(payload.qty) || 1);
      if (fromSz) map[fromSz] = (Number(map[fromSz]) || 0) + qty;
      if (toSz) map[toSz] = Math.max(0, (Number(map[toSz]) || 0) - qty);
    } else {
      const sz = String(payload.size || '').trim();
      const delta = Number(payload.delta) || 0;
      if (sz) map[sz] = Math.max(0, (Number(map[sz]) || 0) + delta);
    }
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_SETTINGS);
    const data = sheet.getDataRange().getValues();
    const jsonStr = JSON.stringify(map);
    let updated = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === 'stock_buffer') {
        sheet.getRange(i + 1, 2).setValue(jsonStr);
        updated = true;
        break;
      }
    }
    if (!updated) sheet.appendRow(['stock_buffer', jsonStr]);
    return { success: true, stockBuffer: map };
  } finally {
    lock.releaseLock();
  }
}

function buildThankYouReferralFlexCard_(row, settings, appUrl) {
  const orderId = String(row[0] || '');
  const fullName = String(row[2] || 'ผู้ร่วมสนับสนุน');
  const orgName = (settings && settings.org_name) || 'TO BE NUMBER ONE อำเภอท่าสองยาง';
  const shareUrls = buildShareUrls_(settings, appUrl);
  return {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#059669', paddingAll: '14px',
      contents: [
        { type: 'text', text: '💚 ขอบคุณที่ร่วมเป็นส่วนหนึ่ง', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: orgName, color: '#d1fae5', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
      contents: [
        { type: 'text', text: 'ขอบคุณ คุณ' + fullName + (orderId ? ' (' + orderId + ')' : ''), weight: 'bold', size: 'sm', color: '#0f172a', wrap: true },
        { type: 'text', text: 'รายได้จากการจำหน่ายเสื้อร่วมสนับสนุนกองทุนขับเคลื่อนโครงการ TO BE NUMBER ONE อำเภอท่าสองยาง "เป็นหนึ่งโดยไม่พึ่งยาเสพติด"', size: 'xs', color: '#475569', wrap: true },
        { type: 'box', layout: 'vertical', backgroundColor: '#ecfdf5', cornerRadius: '8px', paddingAll: '10px', margin: 'sm', contents: [
          { type: 'text', text: 'ช่วยกันส่งต่อพลังบวก ชวนเพื่อนและกลุ่ม รพ.สต./โรงเรียน ร่วมสั่งจองได้ทันทีด้านล่างครับ 👇', size: 'xs', color: '#065f46', weight: 'bold', wrap: true }
        ] }
      ]
    },
    footer: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '12px',
      contents: [
        { type: 'button', style: 'primary', color: '#06c755', height: 'sm', action: { type: 'uri', label: '📤 ชวนเพื่อน / ส่งเข้ากลุ่มร่วมสั่งจอง', uri: shareUrls.shareCampaignUrl } },
        { type: 'button', style: 'secondary', height: 'sm', action: { type: 'uri', label: '💚 แนะนำ LINE OA ให้เพื่อน', uri: shareUrls.recommendOaUrl } }
      ]
    }
  };
}

function handleOrgSummaryCommand_(rawTxt, settings, appUrl) {
  const cleaned = String(rawTxt || '').trim();
  const isPromptListOnly = /^(ยอดหน่วยงาน|เช็กยอดหน่วยงาน|สรุปหน่วยงาน)$/i.test(cleaned);
  const query = isPromptListOnly ? '' : cleaned.replace(/^(ยอดหน่วยงาน|เช็กยอดหน่วยงาน|สรุปหน่วยงาน|ยอด|สรุป)\s*/i, '').trim();

  const ss = getSpreadsheet_();
  const rows = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const orgMap = {};
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!r[0]) continue;
    if (String(r[11] || '') === 'ยกเลิก') continue;
    const org = String(r[4] || 'ไม่ระบุหน่วยงาน').trim();
    if (!orgMap[org]) {
      orgMap[org] = {
        name: org, ordersCount: 0, totalQty: 0, totalAmount: 0,
        paidCount: 0, pendingSlipCount: 0, unpaidCount: 0,
        fulfilledCount: 0, unfulfilledCount: 0, sizeCounts: {}
      };
    }
    const st = orgMap[org];
    st.ordersCount++;
    st.totalQty += Number(r[9]) || 0;
    st.totalAmount += Number(r[10]) || 0;
    const pay = String(r[11] || '');
    if (pay === 'ยืนยันการชำระเงินแล้ว') st.paidCount++;
    else if (pay === 'รอตรวจสอบสลิป') st.pendingSlipCount++;
    else st.unpaidCount++;
    if (String(r[19] || '') === 'รับเสื้อ/จัดส่งแล้ว') st.fulfilledCount++;
    else st.unfulfilledCount++;
    try {
      const items = JSON.parse(r[7] || '[]');
      items.forEach(it => {
        const sz = String(it.size || 'ไม่ระบุ');
        st.sizeCounts[sz] = (st.sizeCounts[sz] || 0) + (Number(it.qty) || 0);
      });
    } catch (e) {}
  }

  const allOrgs = Object.keys(orgMap);
  if (!allOrgs.length) {
    return [{ type: 'text', text: 'ยังไม่มีข้อมูลการสั่งจองจากหน่วยงานใดในขณะนี้ครับ' }];
  }

  if (isPromptListOnly || !query) {
    const sortedOrgs = allOrgs.sort((a, b) => orgMap[b].totalQty - orgMap[a].totalQty).slice(0, 12);
    const qrItems = sortedOrgs.map(name => ({
      type: 'action',
      action: { type: 'message', label: name.slice(0, 20), text: 'ยอด ' + name }
    }));
    return [{
      type: 'text',
      text: '🏢 เลือกหน่วยงานที่ต้องการดูสรุปยอดจากปุ่มด้านล่างได้เลยครับ\n(หรือพิมพ์ "ยอด ตามด้วยชื่อหน่วยงาน" เช่น ยอด รพ.สต.บ้านหนองบัว)',
      quickReply: { items: qrItems }
    }];
  }

  const qLower = query.toLowerCase();
  const exactOrg = allOrgs.find(n => n.toLowerCase() === qLower);
  const matchedOrgs = exactOrg ? [exactOrg] : allOrgs.filter(n => n.toLowerCase().indexOf(qLower) > -1);

  if (!matchedOrgs.length) {
    return [{
      type: 'text',
      text: 'ไม่พบยอดจองของหน่วยงาน "' + query + '" ครับ\nลองพิมพ์ "ยอดหน่วยงาน" เพื่อเลือกจากรายชื่อหน่วยงานที่มีการจองแล้วได้เลยครับ'
    }];
  }

  if (matchedOrgs.length > 1) {
    const qrItems = matchedOrgs.slice(0, 12).map(name => ({
      type: 'action',
      action: { type: 'message', label: name.slice(0, 20), text: 'ยอด ' + name }
    }));
    return [{
      type: 'text',
      text: 'พบหลายหน่วยงานที่ตรงกับ "' + query + '" กรุณาเลือกหน่วยงานที่ต้องการครับ 👇',
      quickReply: { items: qrItems }
    }];
  }

  const info = orgMap[matchedOrgs[0]];
  const sizeOrder = ['SS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL'];
  const szKeys = Object.keys(info.sizeCounts).sort((a, b) => {
    const ia = sizeOrder.indexOf(a), ib = sizeOrder.indexOf(b);
    return (ia === -1 ? 99 : ia) - (ib === -1 ? 99 : ib);
  });
  const sizeText = szKeys.length ? szKeys.map(k => k + ': ' + info.sizeCounts[k]).join(' | ') : '-';

  const flex = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#6d28d9', paddingAll: '14px',
      contents: [
        { type: 'text', text: '📊 สรุปยอดจองหน่วยงาน', color: '#ede9fe', size: 'xs', weight: 'bold' },
        { type: 'text', text: info.name, color: '#ffffff', size: 'md', weight: 'bold', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
      contents: [
        {
          type: 'box', layout: 'horizontal', spacing: 'sm',
          contents: [
            { type: 'box', layout: 'vertical', flex: 1, backgroundColor: '#f8fafc', cornerRadius: '8px', paddingAll: '10px', contents: [
              { type: 'text', text: 'จำนวนผู้จอง', size: 'xxs', color: '#64748b' },
              { type: 'text', text: info.ordersCount + ' ใบจอง', size: 'md', weight: 'bold', color: '#0f172a' }
            ] },
            { type: 'box', layout: 'vertical', flex: 1, backgroundColor: '#fef2f2', cornerRadius: '8px', paddingAll: '10px', contents: [
              { type: 'text', text: 'จำนวนเสื้อรวม', size: 'xxs', color: '#991b1b' },
              { type: 'text', text: info.totalQty + ' ตัว', size: 'md', weight: 'bold', color: '#b91c1c' }
            ] }
          ]
        },
        { type: 'text', text: '💰 ยอดเงินรวมทั้งหมด: ' + info.totalAmount.toLocaleString() + ' บาท', size: 'sm', weight: 'bold', color: '#0f172a', margin: 'xs' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '👕 จำนวนแยกตามไซส์', size: 'xs', weight: 'bold', color: '#475569', margin: 'sm' },
        { type: 'text', text: sizeText, size: 'xs', color: '#1e293b', wrap: true },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '💳 สถานะการชำระเงิน', size: 'xs', weight: 'bold', color: '#475569', margin: 'sm' },
        { type: 'text', text: '✅ ชำระเงินแล้ว: ' + info.paidCount + ' ใบ | ⏳ รอตรวจสลิป: ' + info.pendingSlipCount + ' ใบ | ค้างโอน: ' + info.unpaidCount + ' ใบ', size: 'xs', color: '#334155', wrap: true },
        { type: 'text', text: '📦 สถานะรับเสื้อ', size: 'xs', weight: 'bold', color: '#475569', margin: 'sm' },
        { type: 'text', text: 'รับเสื้อ/จัดส่งแล้ว: ' + info.fulfilledCount + ' ใบ | รอรับเสื้อ: ' + info.unfulfilledCount + ' ใบ', size: 'xs', color: '#334155', wrap: true }
      ]
    },
    footer: appUrl ? {
      type: 'box', layout: 'vertical', paddingAll: '12px',
      contents: [
        { type: 'button', style: 'primary', color: '#6d28d9', height: 'sm', action: { type: 'uri', label: '📊 เปิดดูยอดหน่วยงานบนเว็บ', uri: appUrl + '?tab=org' } }
      ]
    } : undefined
  };
  if (!flex.footer) delete flex.footer;

  return [{ type: 'flex', altText: 'สรุปยอดจอง ' + info.name, contents: flex }];
}

function sendSlipAnomalyAlert_(settings, appUrl, opts) {
  try {
    const token = String((settings && settings.line_channel_token) || '').trim();
    const targetId = String((settings && settings.line_target_id) || '').trim();
    if (!token || !targetId) return;
    const flex = buildOrderFlexCard_({
      title: '🚨 แจ้งเตือนสลิปผิดปกติ / ยอดไม่ตรง',
      headerColor: '#be123c',
      orderId: opts.orderId,
      fullName: opts.fullName,
      phone: opts.phone || '',
      organization: opts.organization || '',
      itemsSummary: opts.itemsSummary || '',
      totalAmount: opts.totalAmount || 0,
      statusText: opts.reason || 'กรุณาตรวจสอบสลิปอย่างละเอียด',
      aiSummary: opts.aiSummary || '',
      buttonLabel: 'เปิดหน้าตรวจสลิป',
      buttonUrl: appUrl ? appUrl + '?tab=admin' : '',
      postbackData: 'action=approve_slip&orderId=' + opts.orderId,
      slipUrl: opts.slipUrl || ''
    });
    sendLineFlex_(token, targetId, '🚨 เตือนสลิปผิดปกติ ' + opts.orderId, flex);
  } catch (e) {}
}

function buildOrderFlexCard_(opts) {
  const bodyContents = [
    { type: 'text', text: opts.orderId || '-', weight: 'bold', size: 'lg', color: '#1e293b' },
    { type: 'separator', margin: 'md' },
    {
      type: 'box', layout: 'vertical', margin: 'md', spacing: 'xs',
      contents: [
        { type: 'text', text: '👤 ' + (opts.fullName || '-') + (opts.phone ? ' (' + opts.phone + ')' : ''), size: 'sm', wrap: true, color: '#334155' },
        { type: 'text', text: '🏢 ' + (opts.organization || '-'), size: 'xs', wrap: true, color: '#64748b' },
        { type: 'text', text: '👕 ' + (opts.itemsSummary || '-'), size: 'xs', wrap: true, color: '#334155' },
        { type: 'text', text: '💰 ยอดรวม: ' + Number(opts.totalAmount || 0).toLocaleString() + ' บาท', size: 'sm', weight: 'bold', color: '#dc2626', margin: 'sm' },
        { type: 'text', text: '📌 สถานะ: ' + (opts.statusText || '-'), size: 'xs', wrap: true, color: '#475569' }
      ]
    }
  ];

  if (opts.aiSummary) {
    bodyContents.push({
      type: 'text', text: opts.aiSummary, size: 'xs', wrap: true, color: '#4338ca', margin: 'sm'
    });
  }

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: opts.headerColor || '#dc2626', paddingAll: '14px',
      contents: [
        { type: 'text', text: opts.title || 'แจ้งเตือนระบบสั่งจองเสื้อ', color: '#ffffff', weight: 'bold', size: 'md' }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', paddingAll: '16px', contents: bodyContents
    }
  };

  const footerBtns = [];
  if (opts.postbackData) {
    footerBtns.push({
      type: 'box', layout: 'horizontal', spacing: 'xs',
      contents: [
        {
          type: 'button', style: 'primary', color: '#16a34a', height: 'sm', flex: 1,
          action: { type: 'postback', label: '✅ ยืนยันสลิป', data: opts.postbackData, displayText: 'ยืนยันสลิป ' + (opts.orderId || '') }
        },
        {
          type: 'button', style: 'primary', color: '#e11d48', height: 'sm', flex: 1,
          action: { type: 'postback', label: '❌ ปฏิเสธสลิป', data: 'action=reject_slip&orderId=' + (opts.orderId || ''), displayText: 'ปฏิเสธสลิป ' + (opts.orderId || '') }
        }
      ]
    });
  }
  if (opts.handoverOrderId) {
    footerBtns.push({
      type: 'button', style: 'primary', color: '#0369a1', height: 'sm',
      action: { type: 'postback', label: '✅ บันทึกจ่ายเสื้อแล้ว', data: 'action=handover_order&orderId=' + opts.handoverOrderId, displayText: 'บันทึกจ่ายเสื้อ ' + opts.handoverOrderId }
    });
  }
  if (opts.slipUrl && /^https?:\/\//i.test(opts.slipUrl)) {
    footerBtns.push({
      type: 'button', style: 'secondary', height: 'sm',
      action: { type: 'uri', label: 'เปิดดูรูปสลิป', uri: opts.slipUrl }
    });
  }
  if (opts.buttonUrl) {
    footerBtns.push({
      type: 'button', style: opts.postbackData ? 'secondary' : 'primary',
      color: opts.postbackData ? undefined : (opts.headerColor || '#dc2626'),
      height: 'sm',
      action: { type: 'uri', label: opts.buttonLabel || 'เปิดระบบ', uri: opts.buttonUrl }
    });
  }
  if (footerBtns.length > 0) {
    bubble.footer = { type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px', contents: footerBtns };
  }
  return bubble;
}

/**
 * ทดสอบส่งข้อความและ Flex Card เข้า LINE เพื่อตรวจสอบ Token และ Target ID
 */
function testLineNotification(passcode, overrideToken, overrideTargetId) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const settings = getSettingsMap_();
  const token = String(overrideToken || settings.line_channel_token || '').trim();
  const targetId = String(overrideTargetId || settings.line_target_id || '').trim();

  if (!token || !targetId) {
    return { success: false, message: 'กรุณากรอก LINE Channel Access Token และ User ID / Group ID ให้ครบถ้วน' };
  }

  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const flex = buildOrderFlexCard_({
    title: '🔔 ทดสอบการแจ้งเตือน LINE',
    headerColor: '#dc2626',
    orderId: 'TEST-0001',
    fullName: 'ทดสอบระบบ',
    phone: '0800000000',
    organization: settings.org_name || 'TO BE NUMBER ONE ปี 2027',
    itemsSummary: 'เสื้อโปโล (ขาว/L) x1',
    totalAmount: 350,
    statusText: 'เชื่อมต่อ LINE Messaging API สำเร็จ',
    aiSummary: '',
    buttonLabel: 'เปิดระบบสั่งจองเสื้อ',
    buttonUrl: appUrl || ''
  });

  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      to: targetId,
      messages: [{
        type: 'flex',
        altText: 'ทดสอบแจ้งเตือนระบบสั่งจองเสื้อ',
        contents: flex
      }]
    }),
    muteHttpExceptions: true
  });

  const statusCode = res.getResponseCode();
  const body = res.getContentText();
  if (statusCode === 200) {
    return { success: true, message: 'ส่ง Flex Card เข้า LINE สำเร็จแล้ว! กรุณาเช็กในแชท LINE' };
  }
  return { success: false, message: 'LINE API ตอบกลับ Error (' + statusCode + '): ' + body };
}


/**
 * Webhook สำหรับตอบกลับ User ID / Group ID เมื่อพิมพ์คำว่า id ในแชทบอท
 */

/**
 * สร้าง LINE Flex Card แสดงไทม์ไลน์ 5 ขั้นตอนสำหรับตอบกลับอัตโนมัติในแชท LINE OA
 */
function buildTimelineFlexCard_(r, appUrl, extraNote) {
  const oid = String(r[0] || '');
  const fullName = String(r[2] || '-');
  const itemsSummary = String(r[8] || '-');
  const totalAmount = Number(r[10] || 0);
  const payStatus = String(r[11] || 'รอชำระเงิน');
  const fulfillStatus = String(r[19] || 'รอดำเนินการ');
  const trackingNo = String(r[20] || '').trim();
  let tLog = [];
  try { tLog = JSON.parse(r[29] || '[]'); } catch (e) {}
  const lastLog = tLog.length ? tLog[tLog.length - 1] : null;
  const locText = (lastLog && lastLog.location) || String(r[6] || r[5] || '-');

  const stageRank = {
    'รอดำเนินการ': 1,
    'เสื้อกำลังผลิต': 2,
    'กำลังจัดส่ง': 3,
    'พร้อมรับเสื้อ': 4,
    'กำลังส่งมอบ': 4,
    'รับเสื้อ/จัดส่งแล้ว': 5
  };
  const curRank = payStatus === 'ยกเลิก' ? 0 : (stageRank[fulfillStatus] || 1);
  const stages = [
    { rank: 1, label: 'รับคำสั่งจอง / ตรวจยอด (' + payStatus + ')' },
    { rank: 2, label: 'เสื้อกำลังผลิต' },
    { rank: 3, label: 'กำลังจัดส่ง' },
    { rank: 4, label: 'กำลังส่งมอบ' },
    { rank: 5, label: 'รับเสื้อ / ส่งมอบสำเร็จ' }
  ];

  const stepRows = stages.map(st => {
    const done = curRank > st.rank || (curRank === 5 && st.rank === 5);
    const active = curRank === st.rank && curRank > 0 && curRank < 5;
    const icon = done ? '✅' : (active ? '🔵' : '⚪');
    const color = done ? '#047857' : (active ? '#0369a1' : '#94a3b8');
    const weight = (done || active) ? 'bold' : 'regular';
    return {
      type: 'text',
      text: icon + ' ' + st.label,
      size: 'xs',
      color: color,
      weight: weight,
      wrap: true
    };
  });

  const isPaid = payStatus === 'ยืนยันการชำระเงินแล้ว';
  const trackLink = appUrl
    ? (appUrl + '?tab=track&q=' + encodeURIComponent(oid) + (isPaid ? '&eticket=1' : ''))
    : '';

  const bubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box',
      layout: 'vertical',
      backgroundColor: curRank === 5 ? '#047857' : (curRank === 0 ? '#be123c' : '#b91c1c'),
      paddingAll: '14px',
      contents: [
        { type: 'text', text: 'สถานะคำสั่งจอง ' + oid, color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: curRank === 0 ? 'ยกเลิกแล้ว' : ('ขั้นตอน: ' + fulfillStatus), color: '#fef2f2', size: 'xs', margin: 'xs' }
      ]
    },
    body: {
      type: 'box',
      layout: 'vertical',
      spacing: 'sm',
      paddingAll: '14px',
      contents: [
        { type: 'text', text: 'ผู้จอง: ' + fullName, size: 'sm', weight: 'bold', color: '#0f172a', wrap: true },
        { type: 'text', text: itemsSummary, size: 'xs', color: '#334155', wrap: true },
        { type: 'text', text: 'ยอดรวม: ' + totalAmount.toLocaleString() + ' บาท', size: 'xs', weight: 'bold', color: '#b91c1c' },
        { type: 'separator', margin: 'sm' },
        { type: 'box', layout: 'vertical', spacing: 'xs', margin: 'sm', contents: stepRows },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: 'สถานที่ / วิธีรับ: ' + locText, size: 'xs', color: '#475569', wrap: true },
        ...((function() {
          try {
            const pts = parsePickupPoints_(getSettingsMap_().pickup_points);
            const recv = String(r[5] || '');
            const matchedPt = pts.find(p => recv.indexOf(p.name) > -1 || locText.indexOf(p.name) > -1);
            return (matchedPt && matchedPt.hours)
              ? [{ type: 'text', text: 'เวลาเปิดรับ: ' + matchedPt.hours, size: 'xs', color: '#0369a1', wrap: true }]
              : [];
          } catch (e) { return []; }
        })()),
        ...(trackingNo ? [{ type: 'text', text: 'เลขพัสดุ: ' + trackingNo, size: 'xs', color: '#0369a1', weight: 'bold', wrap: true }] : []),
        ...(extraNote ? [{ type: 'text', text: 'หมายเหตุ: ' + extraNote, size: 'xs', color: '#b91c1c', weight: 'bold', wrap: true }] : []),
        ...(lastLog && lastLog.time ? [{ type: 'text', text: 'อัปเดตล่าสุด: ' + formatThaiDateTime_(lastLog.time), size: 'xxs', color: '#94a3b8', wrap: true }] : [])
      ]
    }
  };

  const footerBtns = [];
  if (trackingNo) {
    footerBtns.push({
      type: 'button',
      style: 'primary',
      color: '#0369a1',
      height: 'sm',
      action: {
        type: 'uri',
        label: ('🔍 เช็กพัสดุ (' + trackingNo + ')').slice(0, 40),
        uri: 'https://t.17track.net/th#nums=' + encodeURIComponent(trackingNo)
      }
    });
  }
  if (trackLink) {
    footerBtns.push({
      type: 'button',
      style: 'primary',
      color: '#b91c1c',
      height: 'sm',
      action: {
        type: 'uri',
        label: isPaid ? 'เปิดใบยืนยัน A5 / เช็กไทม์ไลน์' : 'เช็กไทม์ไลน์ / แนบสลิป',
        uri: trackLink
      }
    });
  }
  try {
    const pts = parsePickupPoints_(getSettingsMap_().pickup_points);
    const recv = String(r[5] || '');
    const matchedPt = pts.find(p => recv.indexOf(p.name) > -1 || locText.indexOf(p.name) > -1);
    if (matchedPt && matchedPt.mapUrl && /^https?:\/\//i.test(matchedPt.mapUrl)) {
      footerBtns.push({
        type: 'button',
        style: 'secondary',
        height: 'sm',
        action: {
          type: 'uri',
          label: 'นำทางจุดรับเสื้อ (Maps)',
          uri: matchedPt.mapUrl
        }
      });
    }
  } catch (e) {}
  if (footerBtns.length > 0) {
    bubble.footer = {
      type: 'box',
      layout: 'vertical',
      spacing: 'xs',
      paddingAll: '12px',
      contents: footerBtns
    };
  }
  return bubble;
}

function getLineQuickReply_() {
  return {
    items: [
      { type: 'action', action: { type: 'message', label: '⚡ สั่งจองด่วน', text: 'สั่งด่วน' } },
      { type: 'action', action: { type: 'message', label: '📦 สถานะของฉัน', text: 'สถานะ' } },
      { type: 'action', action: { type: 'message', label: '👕 แบบเสื้อ/ไซส์', text: 'แบบเสื้อ' } },
      { type: 'action', action: { type: 'message', label: '🏦 เลขบัญชี', text: 'บัญชี' } },
      { type: 'action', action: { type: 'message', label: '📍 จุดรับเสื้อ', text: 'จุดรับ' } },
      { type: 'action', action: { type: 'message', label: '💬 ติดต่อเจ้าหน้าที่', text: 'ติดต่อเจ้าหน้าที่' } }
    ]
  };
}

function replyLineMessages_(token, replyToken, messages, attachQuickReply) {
  if (!token || !replyToken || !messages || !messages.length) return;
  if (attachQuickReply) {
    messages[messages.length - 1].quickReply = getLineQuickReply_();
  }
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({ replyToken: replyToken, messages: messages }),
    muteHttpExceptions: true
  });
}

function buildShareUrls_(settings, appUrl) {
  let oaId = String((settings && settings.line_oa_id) || '@759iuyzn').trim();
  if (oaId && oaId.charAt(0) !== '@') oaId = '@' + oaId;
  const oaAddUrl = oaId ? ('https://line.me/R/ti/p/' + encodeURIComponent(oaId)) : '';
  const orgName = (settings && settings.org_name) || 'TO BE NUMBER ONE ปี 2027';
  const shareText = '✨ เชิญร่วมสั่งจองเสื้อ ' + orgName
    + (appUrl ? ('\n🛒 สั่งจองออนไลน์: ' + appUrl) : '')
    + (oaAddUrl ? ('\n💚 แอด LINE OA: ' + oaAddUrl) : '');
  return {
    shareCampaignUrl: 'https://line.me/R/share?text=' + encodeURIComponent(shareText),
    recommendOaUrl: oaId ? ('https://line.me/R/nv/recommendOA/' + encodeURIComponent(oaId)) : ('https://line.me/R/share?text=' + encodeURIComponent(shareText))
  };
}

function buildMenuFlexCard_(settings, appUrl) {
  const orgName = settings.org_name || 'TO BE THASONGYANG';
  const roundName = settings.current_round || 'รอบที่ 1';
  const logoUrl = normalizeDriveImageUrl_(settings.logo_url || '');

  const bubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#991b1b', paddingAll: '16px',
      contents: [
        { type: 'text', text: '✨ ' + orgName, color: '#ffffff', weight: 'bold', size: 'lg', wrap: true },
        { type: 'text', text: 'เป็นหนึ่งโดยไม่พึ่งยาเสพติด | พลังบวกของคนท่าสองยาง', color: '#fecaca', size: 'xxs', margin: 'xs', wrap: true },
        {
          type: 'box', layout: 'horizontal', margin: 'sm',
          contents: [
            {
              type: 'box', layout: 'vertical', backgroundColor: '#7f1d1d', cornerRadius: '20px', paddingStart: '10px', paddingEnd: '10px', paddingTop: '4px', paddingBottom: '4px', flex: 0,
              contents: [{ type: 'text', text: '🔥 เปิดจอง ' + roundName, color: '#fef2f2', size: 'xxs', weight: 'bold' }]
            }
          ]
        }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '16px',
      contents: [
        { type: 'text', text: 'ยินดีต้อนรับสู่ระบบบริการออนไลน์ 24 ชม. เลือกทำรายการที่ต้องการได้ทันทีครับ 👇', size: 'xs', color: '#334155', wrap: true },
        {
          type: 'box', layout: 'vertical', spacing: 'xs',
          contents: [
            { type: 'button', style: 'secondary', height: 'sm', action: { type: 'message', label: '👕 แบบเสื้อ / ตารางไซส์', text: 'แบบเสื้อ' } },
            { type: 'button', style: 'secondary', height: 'sm', action: { type: 'message', label: '🎯 วัตถุประสงค์โครงการ', text: 'วัตถุประสงค์' } }
          ]
        },
        {
          type: 'box', layout: 'vertical', backgroundColor: '#fef2f2', borderColor: '#fecaca', borderWidth: '1px', cornerRadius: '10px', paddingAll: '10px', spacing: 'xs',
          contents: [
            { type: 'text', text: '💡 ทริคใช้งานไวในแชทนี้', size: 'xs', weight: 'bold', color: '#991b1b' },
            { type: 'text', text: '🔗 พิมพ์เบอร์โทร 10 หลัก เพื่อผูกบัญชี & เช็กไทม์ไลน์', size: 'xxs', color: '#475569', wrap: true },
            { type: 'text', text: '📸 โอนเงินแล้ว ส่งรูปสลิปเข้าแชทนี้ได้ทันทีครับ', size: 'xxs', color: '#475569', wrap: true }
          ]
        }
      ]
    }
  };

  if (logoUrl && /^https?:\/\//i.test(logoUrl)) {
    bubble.hero = { type: 'image', url: logoUrl, size: 'full', aspectRatio: '20:9', aspectMode: 'fit', backgroundColor: '#ffffff' };
  }
  const sh = buildShareUrls_(settings, appUrl);
  const menuFooterBtns = [];
  if (appUrl) {
    menuFooterBtns.push({ type: 'button', style: 'primary', color: '#b91c1c', height: 'sm', action: { type: 'uri', label: '🛒 เปิดหน้าเว็บสั่งจองเสื้อออนไลน์', uri: appUrl } });
  }
  menuFooterBtns.push({
    type: 'box', layout: 'horizontal', spacing: 'xs',
    contents: [
      { type: 'button', style: 'secondary', height: 'sm', flex: 1, action: { type: 'uri', label: '📤 แชร์ชวนจอง', uri: sh.shareCampaignUrl } },
      { type: 'button', style: 'secondary', height: 'sm', flex: 1, action: { type: 'uri', label: '💚 แชร์ LINE OA', uri: sh.recommendOaUrl } }
    ]
  });
  bubble.footer = { type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px', contents: menuFooterBtns };
  return bubble;
}

function buildObjectiveFlexCard_(settings, appUrl) {
  const logoUrl = normalizeDriveImageUrl_(settings.logo_url || '');
  const bubble = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#991b1b', paddingAll: '16px',
      contents: [
        { type: 'text', text: '🎯 วัตถุประสงค์โครงการ', color: '#ffffff', weight: 'bold', size: 'lg', wrap: true },
        { type: 'text', text: 'TO BE NUMBER ONE อำเภอท่าสองยาง', color: '#fecaca', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'md', paddingAll: '16px',
      contents: [
        {
          type: 'box', layout: 'vertical', backgroundColor: '#fef2f2', borderColor: '#fecaca', borderWidth: '1px', cornerRadius: '12px', paddingAll: '14px',
          contents: [
            {
              type: 'text',
              text: 'วัตถุประสงค์หลักของการจำหน่ายเสื้อ TO BE NUMBER ONE อำเภอท่าสองยาง เพื่อระดมทุนเป็นกองทุนสนับสนุนการขับเคลื่อนโครงการ TO BE NUMBER ONE ในพื้นที่ สำหรับใช้ในการดำเนินงานป้องกันและแก้ไขปัญหายาเสพติดอย่างต่อเนื่อง พร้อมทั้งใช้เสื้อเป็นสื่อประชาสัมพันธ์ รณรงค์สร้างกระแสการมีส่วนร่วม และสร้างเครือข่ายความร่วมมือจากทุกภาคส่วนในอำเภอท่าสองยาง เพื่อมุ่งสู่เป้าหมาย “เป็นหนึ่งโดยไม่พึ่งยาเสพติด”',
              size: 'xs',
              color: '#1e293b',
              wrap: true,
              lineSpacing: '4px'
            }
          ]
        }
      ]
    },
    footer: (function() {
      const sh = buildShareUrls_(settings, appUrl);
      return {
        type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px',
        contents: [
          ...(appUrl ? [{
            type: 'button', style: 'primary', color: '#b91c1c', height: 'sm',
            action: { type: 'uri', label: '🛒 สั่งจองเสื้อร่วมสนับสนุนโครงการ', uri: appUrl }
          }] : []),
          {
            type: 'button', style: 'secondary', height: 'sm',
            action: { type: 'message', label: '👕 ดูแบบเสื้อ / ตารางไซส์', text: 'แบบเสื้อ' }
          },
          {
            type: 'box', layout: 'horizontal', spacing: 'xs',
            contents: [
              { type: 'button', style: 'secondary', height: 'sm', flex: 1, action: { type: 'uri', label: '📤 แชร์ชวนจอง', uri: sh.shareCampaignUrl } },
              { type: 'button', style: 'secondary', height: 'sm', flex: 1, action: { type: 'uri', label: '💚 แชร์ LINE OA', uri: sh.recommendOaUrl } }
            ]
          }
        ]
      };
    })()
  };
  if (logoUrl && /^https?:\/\//i.test(logoUrl)) {
    bubble.hero = { type: 'image', url: logoUrl, size: 'full', aspectRatio: '20:9', aspectMode: 'fit', backgroundColor: '#ffffff' };
  }
  return bubble;
}

function buildProductsFlexCarousel_(products, settings, appUrl) {
  if (!products || !products.length) {
    return {
      type: 'bubble',
      body: {
        type: 'box', layout: 'vertical', paddingAll: '16px',
        contents: [{ type: 'text', text: '👕 ขณะนี้ยังไม่มีรายการเสื้อที่เปิดจองครับ', size: 'sm', color: '#475569', wrap: true }]
      }
    };
  }
  const defaultChart = 'SS: อก 34" ยาว 25" | S: อก 36" ยาว 26" | M: อก 38" ยาว 27" | L: อก 40" ยาว 28" | XL: อก 42" ยาว 29" | 2XL: อก 44" ยาว 30" | 3XL: อก 46" ยาว 31" | 4XL: อก 48" ยาว 32"';
  const bubbles = products.slice(0, 10).map(p => {
    const rawChart = p.sizeChart || defaultChart;
    const parts = rawChart.split('|').map(s => s.trim()).filter(Boolean);
    const tableRows = [
      {
        type: 'box', layout: 'horizontal', backgroundColor: '#e2e8f0', paddingAll: '6px',
        contents: [
          { type: 'text', text: 'ไซส์', size: 'xxs', weight: 'bold', color: '#0f172a', flex: 2 },
          { type: 'text', text: 'รอบอก', size: 'xxs', weight: 'bold', color: '#0f172a', flex: 3, align: 'center' },
          { type: 'text', text: 'ความยาว', size: 'xxs', weight: 'bold', color: '#0f172a', flex: 3, align: 'center' }
        ]
      }
    ];
    parts.forEach((part, idx) => {
      const colonIdx = part.indexOf(':');
      const sz = colonIdx > -1 ? part.slice(0, colonIdx).trim() : part;
      const detail = colonIdx > -1 ? part.slice(colonIdx + 1).trim() : '';
      const chestM = detail.match(/อก\s*([^\s]+)/);
      const lenM = detail.match(/ยาว\s*([^\s]+)/);
      const chestTxt = chestM ? chestM[1] : (detail || '-');
      const lenTxt = lenM ? lenM[1] : '-';
      tableRows.push({
        type: 'box', layout: 'horizontal',
        backgroundColor: idx % 2 === 0 ? '#ffffff' : '#f8fafc',
        paddingStart: '6px', paddingEnd: '6px', paddingTop: '4px', paddingBottom: '4px',
        contents: [
          { type: 'text', text: sz, size: 'xxs', weight: 'bold', color: '#b91c1c', flex: 2 },
          { type: 'text', text: chestTxt, size: 'xxs', color: '#334155', flex: 3, align: 'center' },
          { type: 'text', text: lenTxt, size: 'xxs', color: '#334155', flex: 3, align: 'center' }
        ]
      });
    });

    const bubble = {
      type: 'bubble',
      body: {
        type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '14px',
        contents: [
          { type: 'text', text: '👕 ' + p.name, weight: 'bold', size: 'md', color: '#0f172a', wrap: true },
          {
            type: 'box', layout: 'horizontal', spacing: 'sm', alignItems: 'center',
            contents: [
              { type: 'text', text: '💰 ' + Number(p.price || 0).toLocaleString() + ' บาท', weight: 'bold', size: 'sm', color: '#b91c1c', flex: 1 },
              { type: 'text', text: '🎨 ' + (p.colors || ['มาตรฐาน']).join(', '), size: 'xxs', color: '#475569', align: 'end', wrap: true, flex: 1 }
            ]
          },
          { type: 'separator', margin: 'xs' },
          { type: 'text', text: '📏 ตารางขนาดไซส์ (นิ้ว)', size: 'xs', weight: 'bold', color: '#334155', margin: 'xs' },
          {
            type: 'box', layout: 'vertical', borderColor: '#cbd5e1', borderWidth: '1px', cornerRadius: '8px',
            contents: tableRows
          }
        ]
      },
      footer: {
        type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px',
        contents: [
          ...(appUrl ? [{
            type: 'button', style: 'primary', color: '#b91c1c', height: 'sm',
            action: { type: 'uri', label: '🛒 สั่งเสื้อ', uri: appUrl }
          }] : []),
          {
            type: 'button', style: 'secondary', height: 'sm',
            action: { type: 'message', label: '💡 ช่วยแนะนำไซส์', text: ('ช่วยแนะนำไซส์ ' + p.name).slice(0, 300) }
          }
        ]
      }
    };
    const imgUrl = p.imageUrl || normalizeDriveImageUrl_(settings.logo_url || '');
    if (imgUrl && /^https?:\/\//i.test(imgUrl)) {
      bubble.hero = { type: 'image', url: imgUrl, size: 'full', aspectRatio: '16:10', aspectMode: 'cover' };
    }
    return bubble;
  });
  return bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles };
}

function buildLinkAccountFlexCard_(settings, appUrl) {
  const btns = [];
  if (appUrl) {
    btns.push({
      type: 'button', style: 'primary', color: '#0369a1', height: 'sm',
      action: { type: 'uri', label: '🔎 เปิดเว็บเช็กสถานะ / แนบสลิป', uri: appUrl + '?tab=track' }
    });
    btns.push({
      type: 'button', style: 'secondary', height: 'sm',
      action: { type: 'uri', label: '🛒 สั่งจองเสื้อใหม่', uri: appUrl }
    });
  }
  return {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#0369a1', paddingAll: '14px',
      contents: [
        { type: 'text', text: '🔗 เชื่อมต่อบัญชี LINE กับใบจอง', color: '#ffffff', weight: 'bold', size: 'md', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '14px',
      contents: [
        { type: 'text', text: 'ยังไม่พบใบจองที่ผูกกับบัญชี LINE นี้ครับ ทำตามขั้นตอนง่ายๆ ได้เลย:', size: 'xs', color: '#334155', wrap: true },
        {
          type: 'box', layout: 'vertical', backgroundColor: '#f0f9ff', cornerRadius: '8px', paddingAll: '10px', spacing: 'xs',
          contents: [
            { type: 'text', text: '1️⃣ พิมพ์เบอร์โทร 10 หลัก (เช่น 0812345678)', size: 'xs', weight: 'bold', color: '#0c4a6e', wrap: true },
            { type: 'text', text: '2️⃣ หรือพิมพ์เลขใบจอง (เช่น TBN27-0001)', size: 'xs', weight: 'bold', color: '#0c4a6e', wrap: true },
            { type: 'text', text: '✨ บอทจะจำบัญชีของคุณให้อัตโนมัติ ครั้งต่อไปกด "สถานะของฉัน" ได้ทันที!', size: 'xxs', color: '#0369a1', wrap: true, margin: 'xs' }
          ]
        }
      ]
    },
    footer: btns.length ? { type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px', contents: btns } : undefined
  };
}

function buildBankFlexCard_(settings, appUrl) {
  const m = parseRoundAccounts_(settings.round_accounts);
  const roundName = settings.current_round || 'รอบที่ 1';
  const rk = String(roundName).trim().toUpperCase();
  const acc = m[rk] || {};
  const pp = acc.promptpay_id || settings.promptpay_id || '-';
  const bName = acc.bank_name || settings.bank_name || '-';
  const bAcc = acc.bank_account || settings.bank_account || '-';
  const bAccName = acc.bank_account_name || settings.bank_account_name || '-';
  const bankQrUrl = normalizeDriveImageUrl_(settings.bank_qr_url || '');
  const bubble = {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#0f766e', paddingAll: '14px',
      contents: [
        { type: 'text', text: '🏦 ช่องทางโอนเงิน (' + roundName + ')', color: '#ffffff', weight: 'bold', size: 'md' }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '14px',
      contents: [
        { type: 'text', text: '🏛️ ธนาคาร: ' + bName, size: 'sm', weight: 'bold', color: '#0f172a', wrap: true },
        { type: 'text', text: '💳 เลขบัญชี: ' + bAcc, size: 'md', weight: 'bold', color: '#0f766e', wrap: true },
        { type: 'text', text: '👤 ชื่อบัญชี: ' + bAccName, size: 'xs', color: '#334155', wrap: true },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '📲 พร้อมเพย์: ' + pp, size: 'xs', weight: 'bold', color: '#0f172a', margin: 'sm', wrap: true },
        { type: 'text', text: '📸 โอนเสร็จแล้วส่งรูปสลิปเข้าแชทนี้ได้เลยครับ บอทจะตรวจยอดให้ทันที!', size: 'xxs', color: '#64748b', margin: 'sm', wrap: true }
      ]
    }
  };
  if (bankQrUrl) {
    bubble.hero = {
      type: 'image', url: bankQrUrl, size: 'full', aspectRatio: '1:1', aspectMode: 'fit', backgroundColor: '#ffffff'
    };
  }
  if (appUrl) {
    bubble.footer = {
      type: 'box', layout: 'vertical', paddingAll: '12px',
      contents: [{ type: 'button', style: 'primary', color: '#0f766e', height: 'sm', action: { type: 'uri', label: '🌐 เปิดหน้าสั่งจอง / แนบสลิป', uri: appUrl } }]
    };
  }
  return bubble;
}

function buildPickupPointsFlex_(settings) {
  const pts = parsePickupPoints_(settings.pickup_points);
  const bubbles = pts.slice(0, 10).map(pt => {
    const coordM = String(pt.mapUrl || '').match(/(-?\d+\.\d+)\s*,\s*(-?\d+\.\d+)/);
    const coordText = coordM ? ('🧭 พิกัด: ' + coordM[1] + ', ' + coordM[2]) : '';
    const bodyContents = [
      {
        type: 'box', layout: 'vertical', backgroundColor: '#f0f9ff', cornerRadius: '8px', paddingAll: '10px', spacing: 'xs',
        contents: [
          { type: 'text', text: '⏰ เวลาเปิดรับ: ' + (pt.hours || 'ตามเวลาราชการ / ตามนัดหมาย'), size: 'xs', weight: 'bold', color: '#0369a1', wrap: true },
          ...(coordText ? [{ type: 'text', text: coordText, size: 'xxs', color: '#0c4a6e', wrap: true }] : [])
        ]
      },
      { type: 'text', text: '🎫 ' + (settings.pickup_note || 'กรุณาแสดงใบยืนยัน A5 หรือ QR Code เพื่อรับเสื้อ'), size: 'xxs', color: '#64748b', wrap: true, margin: 'xs' }
    ];
    const b = {
      type: 'bubble',
      header: {
        type: 'box', layout: 'vertical', backgroundColor: '#0369a1', paddingAll: '12px',
        contents: [{ type: 'text', text: '📍 ' + pt.name, color: '#ffffff', weight: 'bold', size: 'sm', wrap: true }]
      },
      body: {
        type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '14px',
        contents: bodyContents
      }
    };
    if (pt.mapUrl && /^https?:\/\//i.test(pt.mapUrl)) {
      b.footer = {
        type: 'box', layout: 'vertical', paddingAll: '12px',
        contents: [{ type: 'button', style: 'primary', color: '#0369a1', height: 'sm', action: { type: 'uri', label: '🗺️ นำทาง Google Maps', uri: pt.mapUrl } }]
      };
    }
    return b;
  });
  return bubbles.length === 1 ? bubbles[0] : { type: 'carousel', contents: bubbles };
}

function handleLinePostback_(ev, token, settings, appUrl) {
  const dataStr = String((ev.postback && ev.postback.data) || '');
  const params = {};
  dataStr.split('&').forEach(pair => {
    const idx = pair.indexOf('=');
    if (idx > -1) params[decodeURIComponent(pair.slice(0, idx))] = decodeURIComponent(pair.slice(idx + 1));
  });
  const act = params.action;
  if (act === 'quick_order_size') {
    const uid = String((ev.source && ev.source.userId) || '').trim();
    if (!uid) return;
    const prods = getProductsList_(true);
    const chosen = prods.find(p => String(p.id) === String(params.prod || '')) || prods[0];
    const sz = String(params.size || '').trim();
    if (!chosen || !sz) return;
    setLineUserState_(uid, {
      mode: 'qo_qty',
      product: { id: chosen.id, name: chosen.name, price: chosen.price, color: (chosen.colors && chosen.colors[0]) || 'มาตรฐาน', sizes: chosen.sizes },
      size: sz
    });
    replyLineMessages_(token, ev.replyToken, [{
      type: 'text',
      text: '⚡ สั่งด่วน: ' + chosen.name + ' (ไซส์ ' + sz + ' - ' + chosen.price + ' บ.)\nกรุณาเลือก "จำนวน (ตัว)" จากปุ่มด้านล่าง หรือพิมพ์ตัวเลขได้เลยครับ 👇',
      quickReply: {
        items: [
          { type: 'action', action: { type: 'message', label: '1 ตัว', text: '1' } },
          { type: 'action', action: { type: 'message', label: '2 ตัว', text: '2' } },
          { type: 'action', action: { type: 'message', label: '3 ตัว', text: '3' } },
          { type: 'action', action: { type: 'message', label: '5 ตัว', text: '5' } },
          { type: 'action', action: { type: 'message', label: '10 ตัว', text: '10' } },
          { type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }
        ]
      }
    }], false);
    return;
  }
  const oid = params.orderId;
  if (!oid || (act !== 'approve_slip' && act !== 'reject_slip' && act !== 'handover_order')) return;

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const rows = sheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() === oid) {
        const rowNum = i + 1;
        const nowStr = formatThaiDateTime_(new Date());
        const verifier = 'แอดมิน LINE';
        let tLog = [];
        try { tLog = JSON.parse(rows[i][29] || '[]'); } catch (e) {}

        if (act === 'approve_slip') {
          if (String(rows[i][11] || '') === 'ยืนยันการชำระเงินแล้ว') {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ใบจอง ' + oid + ' ยืนยันการชำระเงินไปเรียบร้อยแล้วครับ' }], false);
            return;
          }
          sheet.getRange(rowNum, 12).setValue('ยืนยันการชำระเงินแล้ว');
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
          tLog.push({ stage: 'ยืนยันการชำระเงินแล้ว', location: String(rows[i][5] || ''), trackingNumber: '', note: 'อนุมัติผ่าน LINE OA', time: nowStr, by: verifier });
          sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
          rows[i][11] = 'ยืนยันการชำระเงินแล้ว';
          rows[i][16] = verifier;
          rows[i][17] = nowStr;
          rows[i][29] = JSON.stringify(tLog);
          try { notifyCustomerStatus_(rows[i], 'ยืนยันการชำระเงินแล้ว', 'อนุมัติผ่าน LINE'); } catch (e) {}
          replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '✅ ยืนยันการชำระเงินใบจอง ' + oid + ' (' + rows[i][2] + ') เรียบร้อยแล้วครับ' }], false);
          return;
        }

        if (act === 'reject_slip') {
          sheet.getRange(rowNum, 12).setValue('สลิปไม่ถูกต้อง/รอแนบใหม่');
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
          sheet.getRange(rowNum, 19).setValue('ปฏิเสธสลิปผ่าน LINE OA (กรุณาแนบสลิปใหม่)');
          tLog.push({ stage: 'สลิปไม่ถูกต้อง/รอแนบใหม่', location: '', trackingNumber: '', note: 'ปฏิเสธสลิปผ่าน LINE OA', time: nowStr, by: verifier });
          sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
          rows[i][11] = 'สลิปไม่ถูกต้อง/รอแนบใหม่';
          rows[i][29] = JSON.stringify(tLog);
          try { notifyCustomerStatus_(rows[i], 'สลิปไม่ถูกต้อง/รอแนบใหม่', 'กรุณาแนบสลิปใหม่อีกครั้ง'); } catch (e) {}
          replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '❌ ปฏิเสธสลิปใบจอง ' + oid + ' และแจ้งลูกค้าให้ส่งสลิปใหม่เรียบร้อยแล้วครับ' }], false);
          return;
        }

        if (act === 'handover_order') {
          if (String(rows[i][19] || '') === 'รับเสื้อ/จัดส่งแล้ว') {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ใบจอง ' + oid + ' บันทึกจ่ายเสื้อไปแล้วครับ' }], false);
            return;
          }
          sheet.getRange(rowNum, 20).setValue('รับเสื้อ/จัดส่งแล้ว');
          tLog.push({ stage: 'รับเสื้อ/จัดส่งแล้ว', location: String(rows[i][5] || 'รับด้วยตนเอง'), trackingNumber: String(rows[i][20] || ''), note: 'บันทึกจ่ายเสื้อผ่าน LINE OA', time: nowStr, by: verifier });
          sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
          rows[i][19] = 'รับเสื้อ/จัดส่งแล้ว';
          rows[i][29] = JSON.stringify(tLog);
          try { notifyCustomerStatus_(rows[i], 'รับเสื้อ/จัดส่งแล้ว', 'ส่งมอบเรียบร้อย'); } catch (e) {}
          replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '✅ บันทึกจ่ายเสื้อใบจอง ' + oid + ' (' + rows[i][2] + ') เรียบร้อยแล้วครับ' }], false);
          return;
        }

        if (act === 'customer_cancel_order') {
          const uid = String(ev.source && ev.source.userId || '').trim();
          const rowUid = String(rows[i][22] || '').trim();
          if (!uid || !rowUid || uid !== rowUid) {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ขออภัยครับ เฉพาะผู้สั่งจองใบนี้เท่านั้นที่สามารถกดยกเลิกได้' }], false);
            return;
          }
          const st = String(rows[i][11] || '');
          if (st !== 'รอชำระเงิน' && st !== 'สลิปไม่ถูกต้อง/รอแนบใหม่') {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ใบจอง ' + oid + ' อยู่ในสถานะ "' + st + '" ไม่สามารถยกเลิกเองได้ครับ' }], false);
            return;
          }
          sheet.getRange(rowNum, 12).setValue('ยกเลิก');
          sheet.getRange(rowNum, 19).setValue('ผู้จองกดยกเลิกเองผ่าน LINE');
          tLog.push({ stage: 'ยกเลิก', location: '', trackingNumber: '', note: 'ผู้จองกดยกเลิกเองผ่าน LINE', time: nowStr, by: 'ผู้จอง' });
          sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
          replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '❌ ยกเลิกใบจอง ' + oid + ' เรียบร้อยแล้วครับ หากต้องการสั่งใหม่สามารถกดเมนูสั่งจองได้เลย' }], false);
          return;
        }
      }
    }
    replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ไม่พบเลขที่ใบจอง ' + oid }], false);
  } finally {
    lock.releaseLock();
  }
}

function getLineUserState_(userId) {
  if (!userId) return null;
  try {
    const raw = CacheService.getScriptCache().get('line_state_' + userId);
    return raw ? JSON.parse(raw) : null;
  } catch (e) { return null; }
}

function setLineUserState_(userId, obj) {
  if (!userId) return;
  try {
    if (!obj) CacheService.getScriptCache().remove('line_state_' + userId);
    else CacheService.getScriptCache().put('line_state_' + userId, JSON.stringify(obj), 600);
  } catch (e) {}
}

function getLatestOrderRowByUser_(userId, filterFn) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][22] || '').trim() === userId && String(rows[i][11] || '') !== 'ยกเลิก') {
      if (!filterFn || filterFn(rows[i])) return { sheet: sheet, rowIndex: i, rowNum: i + 1, row: rows[i] };
    }
  }
  return null;
}

function getLineDisplayName_(token, userId) {
  try {
    const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/profile/' + encodeURIComponent(userId), {
      headers: { Authorization: 'Bearer ' + token },
      muteHttpExceptions: true
    });
    if (res.getResponseCode() === 200) return JSON.parse(res.getContentText()).displayName || '';
  } catch (e) {}
  return '';
}

function handleLineImageSlip_(ev, token, settings, appUrl) {
  const src = ev.source || {};
  if (src.type !== 'user' || !src.userId) return;
  const userId = String(src.userId);
  const state = getLineUserState_(userId);

  const msgId = ev.message.id;
  const imgRes = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/message/' + msgId + '/content', {
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (imgRes.getResponseCode() !== 200) {
    replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ไม่สามารถดาวน์โหลดรูปภาพจาก LINE ได้ กรุณาลองส่งใหม่อีกครั้งครับ' }], true);
    return;
  }
  const blob = imgRes.getBlob();
  const mimeType = blob.getContentType() || 'image/jpeg';
  const base64Data = Utilities.base64Encode(blob.getBytes());

  // กรณีอยู่ในโหมดแจ้งเคลม (ส่งรูปตำหนิ)
  if (state && state.mode === 'claim_wait' && state.orderId) {
    const found = getLatestOrderRowByUser_(userId, r => String(r[0]) === state.orderId);
    setLineUserState_(userId, null);
    if (found) {
      const savedImg = saveSlipToDrive_(base64Data, mimeType, 'CLAIM_' + state.orderId, String(found.row[2]));
      const nowStr = formatThaiDateTime_(new Date());
      const claimObj = { issue: 'แจ้งเคลมพร้อมรูปภาพผ่าน LINE OA', photoUrl: savedImg ? savedImg.viewUrl : '', status: 'รอดำเนินการ', createdAt: nowStr };
      found.sheet.getRange(found.rowNum, 28).setValue(JSON.stringify(claimObj));
      if (settings.line_target_id) {
        const flex = buildOrderFlexCard_({
          title: '🛠️ แจ้งเคลม/ตำหนิ (LINE OA)',
          headerColor: '#be123c',
          orderId: state.orderId,
          fullName: String(found.row[2]),
          phone: normalizeThaiPhone_(found.row[3]) || String(found.row[3] || ''),
          organization: String(found.row[4] || ''),
          itemsSummary: String(found.row[8] || ''),
          totalAmount: Number(found.row[10]) || 0,
          statusText: 'แจ้งเคลมผ่าน LINE (มีรูปภาพประกอบ)',
          slipUrl: savedImg ? savedImg.viewUrl : '',
          buttonLabel: 'เปิดจัดการเคลม',
          buttonUrl: appUrl ? appUrl + '?tab=admin' : ''
        });
        sendLineFlex_(token, settings.line_target_id, 'แจ้งเคลม ' + state.orderId, flex);
      }
      replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '🛠️ บันทึกคำขอเคลมพร้อมรูปภาพสำหรับใบจอง ' + state.orderId + ' เรียบร้อยแล้วครับ ทีมงานจะตรวจสอบและติดต่อกลับโดยเร็วครับ' }], true);
      return;
    }
  }

  // โหมดส่งสลิปโอนเงินปกติ
  const foundOrder = getLatestOrderRowByUser_(userId, r => {
    const st = String(r[11] || '');
    return st === 'รอชำระเงิน' || st === 'มัดจำแล้ว/รอชำระส่วนที่เหลือ' || st === 'สลิปไม่ถูกต้อง/รอแนบใหม่' || st === 'รอตรวจสอบสลิป';
  });

  if (!foundOrder) {
    replyLineMessages_(token, ev.replyToken, [{
      type: 'text',
      text: 'ยังไม่พบใบจองที่รอชำระเงินของบัญชี LINE นี้ครับ\nกรุณาพิมพ์เลขใบจอง (เช่น TBN27-0001) หรือเบอร์โทรเพื่อผูกบัญชี หรือกด "⚡ สั่งจองด่วน" ด้านล่างครับ'
    }], true);
    return;
  }

  const orderId = String(foundOrder.row[0]);
  const fullName = String(foundOrder.row[2]);
  const totalAmount = Number(foundOrder.row[10]) || 0;
  const rowNum = foundOrder.rowNum;
  const savedSlip = saveSlipToDrive_(base64Data, mimeType, orderId, fullName);
  const nowStr = formatThaiDateTime_(new Date());
  let aiAmount = totalAmount;
  let aiDateTime = nowStr;
  let aiRefNo = '';
  let aiSummary = '';
  let dupWarn = '';

  if (settings.gemini_api_key && savedSlip) {
    const aiRes = analyzeSlipWithGemini_(base64Data, mimeType, settings.gemini_api_key);
    if (aiRes) {
      if (aiRes.amount) aiAmount = aiRes.amount;
      if (aiRes.dateTime) aiDateTime = aiRes.dateTime;
      if (aiRes.refNo) {
        aiRefNo = aiRes.refNo;
        const dup = checkDuplicateSlipRef_(aiRefNo, orderId);
        if (dup && dup.isDuplicate) {
          dupWarn = 'พบเลขอ้างอิงสลิป (' + aiRefNo + ') ซ้ำกับใบจอง ' + dup.duplicateOrderId + ' (' + dup.duplicateName + ')';
        }
      }
      aiSummary = 'AI อ่านสลิป: ยอด ' + (aiRes.amount || '-') + ' บ. | เวลา ' + (aiRes.dateTime || '-') + (aiRes.refNo ? (' | Ref: ' + aiRes.refNo) : '');
    }
  }

  foundOrder.sheet.getRange(rowNum, 12).setValue('รอตรวจสอบสลิป');
  if (savedSlip) {
    foundOrder.sheet.getRange(rowNum, 13).setValue(savedSlip.fileId);
    foundOrder.sheet.getRange(rowNum, 14).setValue(savedSlip.viewUrl);
  }
  foundOrder.sheet.getRange(rowNum, 15).setValue(aiDateTime);
  foundOrder.sheet.getRange(rowNum, 16).setValue(aiAmount);
  if (aiRefNo) foundOrder.sheet.getRange(rowNum, 24).setValue(aiRefNo);
  if (dupWarn) foundOrder.sheet.getRange(rowNum, 19).setValue('⚠️ ' + dupWarn);

  if (settings.line_target_id) {
    const flex = buildOrderFlexCard_({
      title: '🧾 รับสลิปผ่านแชท LINE OA',
      headerColor: '#d97706',
      orderId,
      fullName,
      phone: normalizeThaiPhone_(foundOrder.row[3]) || String(foundOrder.row[3] || ''),
      organization: String(foundOrder.row[4] || ''),
      itemsSummary: String(foundOrder.row[8] || ''),
      totalAmount: totalAmount,
      statusText: 'รอตรวจสอบสลิป',
      aiSummary: aiSummary + (dupWarn ? ('\n🚨 ' + dupWarn) : ''),
      buttonLabel: 'เปิดหน้าตรวจสลิป',
      buttonUrl: appUrl ? appUrl + '?tab=admin' : '',
      postbackData: 'action=approve_slip&orderId=' + orderId,
      slipUrl: savedSlip ? savedSlip.viewUrl : ''
    });
    sendLineFlex_(token, settings.line_target_id, 'รับสลิปผ่าน LINE ' + orderId, flex);
    if (dupWarn || (aiAmount && Number(aiAmount) < totalAmount)) {
      sendSlipAnomalyAlert_(settings, appUrl, {
        orderId, fullName,
        phone: normalizeThaiPhone_(foundOrder.row[3]) || String(foundOrder.row[3] || ''),
        organization: String(foundOrder.row[4] || ''),
        itemsSummary: String(foundOrder.row[8] || ''),
        totalAmount: totalAmount,
        reason: dupWarn || ('ยอดโอนในสลิป (' + aiAmount + ' บ.) น้อยกว่ายอดจอง (' + totalAmount + ' บ.)'),
        aiSummary: aiSummary,
        slipUrl: savedSlip ? savedSlip.viewUrl : ''
      });
    }
  }

  replyLineMessages_(token, ev.replyToken, [{
    type: 'text',
    text: 'ได้รับสลิปสำหรับใบจอง ' + orderId + ' (' + fullName + ') เรียบร้อยแล้วครับ\n' + (aiSummary ? (aiSummary + '\n') : '') + 'เจ้าหน้าที่จะตรวจสอบและแจ้งผลกลับเป็น Flex Card ให้ทราบทันทีครับ'
  }], true);
}

function recommendShirtSizeForLine_(rawTxt, prodName) {
  const prods = getProductsList_(true);
  if (!prods.length) return null;
  let prod = prods[0];
  if (prodName) {
    const foundP = prods.find(p => p.name === prodName || prodName.indexOf(p.name) > -1 || p.name.indexOf(prodName) > -1);
    if (foundP) prod = foundP;
  }
  const nums = (String(rawTxt || '').match(/\d+(?:\.\d+)?/g) || []).map(Number).filter(n => !isNaN(n));
  if (!nums.length) return null;

  const isJacket = (prod.name || '').indexOf('แจ็คเก็ต') > -1 || (prod.category || '').indexOf('แจ็คเก็ต') > -1;
  const ease = isJacket ? 4 : 2;
  let targetShirtChest = 0;
  let reason = '';

  if (nums.length >= 2) {
    let hVal = nums[0], wVal = nums[1];
    if (hVal < 100 && wVal >= 100) { const tmp = hVal; hVal = wVal; wVal = tmp; }
    if (hVal >= 100 && hVal <= 230 && wVal >= 20 && wVal <= 220) {
      const estChest = 24 + (wVal * 0.23) + (hVal - 155) * 0.04;
      targetShirtChest = Math.round(estChest + ease);
      reason = 'คำนวณจากส่วนสูง ' + hVal + ' ซม. น้ำหนัก ' + wVal + ' กก. (ประมาณรอบอกเสื้อ ' + targetShirtChest + '")';
    }
  } else if (nums.length === 1 && nums[0] >= 20 && nums[0] <= 70) {
    const chestVal = nums[0];
    targetShirtChest = chestVal + ease;
    reason = 'รอบอกจริง ' + chestVal + '" + เผื่อใส่สบาย ' + ease + '" = รอบอกเสื้อประมาณ ' + targetShirtChest + '"';
  }
  if (!targetShirtChest) return null;

  const rawChart = prod.sizeChart || 'SS: อก 34" ยาว 25" | S: อก 36" ยาว 26" | M: อก 38" ยาว 27" | L: อก 40" ยาว 28" | XL: อก 42" ยาว 29" | 2XL: อก 44" ยาว 30" | 3XL: อก 46" ยาว 31" | 4XL: อก 48" ยาว 32"';
  const parsedSizes = [];
  rawChart.split('|').forEach(part => {
    const m = part.trim().match(/^([^:]+):.*?(\d+(?:\.\d+)?)/);
    if (m) parsedSizes.push({ size: m[1].trim(), chest: parseFloat(m[2]), desc: part.trim() });
  });
  let chosen = (prod.sizes && prod.sizes[0]) || 'L';
  let chosenDesc = '';
  if (parsedSizes.length) {
    const available = parsedSizes.filter(x => !prod.sizes || !prod.sizes.length || prod.sizes.indexOf(x.size) > -1);
    const pool = available.length ? available : parsedSizes;
    const fit = pool.find(x => x.chest >= targetShirtChest) || pool[pool.length - 1];
    chosen = fit.size;
    chosenDesc = fit.desc;
  }
  return { prod: prod, size: chosen, desc: chosenDesc, reason: reason };
}

function handleLineStateFlow_(ev, rawTxt, userId, token, settings, appUrl) {
  const state = getLineUserState_(userId);
  if (!state) return false;
  if (rawTxt === 'ยกเลิก' || rawTxt === 'cancel') {
    setLineUserState_(userId, null);
    replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ยกเลิกการทำรายการเรียบร้อยครับ สามารถเลือกเมนูด้านล่างได้เลยครับ' }], true);
    return true;
  }

  if (state.mode === 'size_advisor_wait') {
    const low = rawTxt.toLowerCase();
    if (low === 'เมนู' || low === 'สถานะ' || low === 'แบบเสื้อ' || low === 'สั่งด่วน' || low === 'บัญชี' || low === 'จุดรับ' || low.indexOf('แนะนำไซส์') > -1) {
      setLineUserState_(userId, null);
      return false;
    }
    const rec = recommendShirtSizeForLine_(rawTxt, state.prodName || '');
    if (!rec) {
      replyLineMessages_(token, ev.replyToken, [{
        type: 'text',
        text: 'กรุณาพิมพ์ "รอบอกจริง (นิ้ว)" เช่น 38\nหรือพิมพ์ "ส่วนสูง น้ำหนัก" เช่น 165 62 ครับ (พิมพ์ "ยกเลิก" เพื่อออก)',
        quickReply: {
          items: [
            { type: 'action', action: { type: 'message', label: 'อก 36"', text: '36' } },
            { type: 'action', action: { type: 'message', label: 'อก 38"', text: '38' } },
            { type: 'action', action: { type: 'message', label: 'อก 40"', text: '40' } },
            { type: 'action', action: { type: 'message', label: 'สูง 165 หนัก 60', text: '165 60' } },
            { type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }
          ]
        }
      }], false);
      return true;
    }
    setLineUserState_(userId, null);
    const flexCard = {
      type: 'bubble',
      body: {
        type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
        contents: [
          { type: 'text', text: '💡 ไซส์ที่แนะนำสำหรับคุณ', size: 'xs', weight: 'bold', color: '#b91c1c' },
          { type: 'text', text: 'ไซส์ ' + rec.size, size: '3xl', weight: 'bold', color: '#0f172a', margin: 'xs' },
          { type: 'text', text: rec.prod.name, size: 'xs', color: '#475569', wrap: true },
          ...(rec.desc ? [{ type: 'text', text: '📏 ' + rec.desc, size: 'xs', color: '#0369a1', weight: 'bold', wrap: true }] : []),
          { type: 'text', text: rec.reason, size: 'xxs', color: '#64748b', wrap: true, margin: 'xs' }
        ]
      },
      footer: {
        type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px',
        contents: [
          {
            type: 'button', style: 'primary', color: '#b91c1c', height: 'sm',
            action: {
              type: 'postback',
              label: '⚡ สั่งด่วนไซส์ ' + rec.size + ' ในแชทเลย',
              data: ('action=quick_order_size&prod=' + encodeURIComponent(rec.prod.id) + '&size=' + encodeURIComponent(rec.size)).slice(0, 300)
            }
          },
          ...(appUrl ? [{
            type: 'button', style: 'secondary', height: 'sm',
            action: { type: 'uri', label: '🛒 สั่งผ่านหน้าเว็บ', uri: appUrl }
          }] : []),
          {
            type: 'button', style: 'secondary', height: 'sm',
            action: { type: 'message', label: '📏 วัด/คำนวณไซส์ใหม่', text: ('ช่วยแนะนำไซส์ ' + rec.prod.name).slice(0, 300) }
          }
        ]
      }
    };
    replyLineMessages_(token, ev.replyToken, [{
      type: 'flex',
      altText: 'แนะนำไซส์ ' + rec.size + ' (' + rec.prod.name + ')',
      contents: flexCard
    }], true);
    return true;
  }

  if (state.mode === 'claim_wait') {
    const found = getLatestOrderRowByUser_(userId, r => String(r[0]) === state.orderId);
    setLineUserState_(userId, null);
    if (!found) return false;
    const nowStr = formatThaiDateTime_(new Date());
    const claimObj = { issue: rawTxt, status: 'รอดำเนินการ', createdAt: nowStr };
    found.sheet.getRange(found.rowNum, 28).setValue(JSON.stringify(claimObj));
    if (settings.line_target_id) {
      const flex = buildOrderFlexCard_({
        title: '🛠️ แจ้งเคลม/ตำหนิ (LINE OA)',
        headerColor: '#be123c',
        orderId: state.orderId,
        fullName: String(found.row[2]),
        phone: normalizeThaiPhone_(found.row[3]) || String(found.row[3] || ''),
        organization: String(found.row[4] || ''),
        itemsSummary: String(found.row[8] || ''),
        totalAmount: Number(found.row[10]) || 0,
        statusText: 'แจ้งเคลม: ' + rawTxt,
        buttonLabel: 'เปิดจัดการเคลม',
        buttonUrl: appUrl ? appUrl + '?tab=admin' : ''
      });
      sendLineFlex_(token, settings.line_target_id, 'แจ้งเคลม ' + state.orderId, flex);
    }
    replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '🛠️ บันทึกคำขอเคลมสำหรับใบจอง ' + state.orderId + ' เรียบร้อยแล้วครับ ทีมงานจะรีบตรวจสอบให้ครับ' }], true);
    return true;
  }

  if (state.mode === 'size_change_wait') {
    const found = getLatestOrderRowByUser_(userId, r => String(r[0]) === state.orderId);
    setLineUserState_(userId, null);
    if (!found) return false;
    const nowStr = formatThaiDateTime_(new Date());
    const scObj = { status: 'รออนุมัติ', note: 'แจ้งผ่าน LINE OA: ' + rawTxt, items: [], createdAt: nowStr };
    found.sheet.getRange(found.rowNum, 27).setValue(JSON.stringify(scObj));
    if (settings.line_target_id) {
      const flex = buildOrderFlexCard_({
        title: '🔄 ขอเปลี่ยนไซส์ (LINE OA)',
        headerColor: '#7e22ce',
        orderId: state.orderId,
        fullName: String(found.row[2]),
        phone: normalizeThaiPhone_(found.row[3]) || String(found.row[3] || ''),
        organization: String(found.row[4] || ''),
        itemsSummary: String(found.row[8] || ''),
        totalAmount: Number(found.row[10]) || 0,
        statusText: 'คำขอเปลี่ยนไซส์: ' + rawTxt,
        buttonLabel: 'เปิดอนุมัติเปลี่ยนไซส์',
        buttonUrl: appUrl ? appUrl + '?tab=admin' : ''
      });
      sendLineFlex_(token, settings.line_target_id, 'ขอเปลี่ยนไซส์ ' + state.orderId, flex);
    }
    replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '🔄 ส่งคำขอเปลี่ยนไซส์สำหรับใบจอง ' + state.orderId + ' เรียบร้อยแล้วครับ (' + rawTxt + ')' }], true);
    return true;
  }

  // Quick Order Multi-Step Flow
  if (state.mode === 'qo_prod') {
    const prods = getProductsList_(true);
    const chosen = prods.find(p => rawTxt.indexOf(p.name) > -1 || p.name.indexOf(rawTxt) > -1);
    if (!chosen) {
      replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'กรุณากดเลือกแบบเสื้อจากปุ่มด้านล่าง (หรือพิมพ์ "ยกเลิก") ครับ', quickReply: { items: prods.slice(0, 10).map(p => ({ type: 'action', action: { type: 'message', label: p.name.slice(0, 20), text: p.name } })).concat([{ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }]) } }], false);
      return true;
    }
    state.mode = 'qo_size';
    state.product = { id: chosen.id, name: chosen.name, price: chosen.price, color: (chosen.colors && chosen.colors[0]) || 'มาตรฐาน', sizes: chosen.sizes };
    setLineUserState_(userId, state);
    replyLineMessages_(token, ev.replyToken, [{
      type: 'text',
      text: '👕 เลือกรุ่น: ' + chosen.name + ' (' + chosen.price + ' บ.)\nกรุณาเลือก "ไซส์เสื้อ" จากปุ่มด้านล่างครับ 👇',
      quickReply: { items: chosen.sizes.slice(0, 11).map(s => ({ type: 'action', action: { type: 'message', label: 'ไซส์ ' + s, text: s } })).concat([{ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }]) }
    }], false);
    return true;
  }

  if (state.mode === 'qo_size') {
    const sz = state.product.sizes.find(s => s.toUpperCase() === rawTxt.replace(/ไซส์/g, '').trim().toUpperCase());
    if (!sz) {
      replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'กรุณาเลือกไซส์จากปุ่มด้านล่างครับ', quickReply: { items: state.product.sizes.slice(0, 11).map(s => ({ type: 'action', action: { type: 'message', label: 'ไซส์ ' + s, text: s } })).concat([{ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }]) } }], false);
      return true;
    }
    state.mode = 'qo_qty';
    state.size = sz;
    setLineUserState_(userId, state);
    replyLineMessages_(token, ev.replyToken, [{
      type: 'text',
      text: '📏 ไซส์: ' + sz + '\nต้องการจองกี่ตัวครับ? (กดเลือกหรือพิมพ์ตัวเลข)',
      quickReply: { items: ['1', '2', '3', '4', '5'].map(n => ({ type: 'action', action: { type: 'message', label: n + ' ตัว', text: n } })).concat([{ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }]) }
    }], false);
    return true;
  }

  if (state.mode === 'qo_qty') {
    const qty = parseInt(rawTxt.replace(/[^0-9]/g, ''), 10);
    if (!qty || qty < 1 || qty > 100) {
      replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'กรุณาระบุจำนวนเป็นตัวเลข (1-100) ครับ' }], false);
      return true;
    }
    state.mode = 'qo_recv';
    state.qty = qty;
    setLineUserState_(userId, state);
    const pts = parsePickupPoints_(settings.pickup_points).slice(0, 4);
    const recvItems = pts.map(p => ({ type: 'action', action: { type: 'message', label: ('รับที่ ' + p.name).slice(0, 20), text: 'รับด้วยตนเอง (' + p.name + ')' } }));
    recvItems.push({ type: 'action', action: { type: 'message', label: '📦 จัดส่งพัสดุ', text: 'จัดส่งพัสดุ' } });
    recvItems.push({ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } });
    replyLineMessages_(token, ev.replyToken, [{
      type: 'text',
      text: '🔢 จำนวน: ' + qty + ' ตัว\nเลือกวิธีรับเสื้อด้านล่างครับ 👇',
      quickReply: { items: recvItems }
    }], false);
    return true;
  }

  if (state.mode === 'qo_recv') {
    state.mode = 'qo_info';
    state.receiveMethod = rawTxt;
    setLineUserState_(userId, state);
    replyLineMessages_(token, ev.replyToken, [{
      type: 'text',
      text: '📍 วิธีรับ: ' + rawTxt + '\nขั้นสุดท้าย! พิมพ์ "ชื่อ-นามสกุล เบอร์โทร" ของคุณส่งมาได้เลยครับ\n(ตัวอย่าง: สมชาย ใจดี 0812345678)'
    }], false);
    return true;
  }

  if (state.mode === 'qo_info') {
    const phoneM = rawTxt.match(/0[0-9\-\s]{8,12}/);
    const phone = phoneM ? normalizeThaiPhone_(phoneM[0]) : '';
    const fullName = rawTxt.replace(phoneM ? phoneM[0] : '', '').trim();
    if (!fullName || !phone || phone.length < 9) {
      replyLineMessages_(token, ev.replyToken, [{
        type: 'text',
        text: 'กรุณาพิมพ์ทั้ง "ชื่อ-นามสกุล" และ "เบอร์โทร 10 หลัก" ให้ครบนะครับ (เช่น สมชาย ใจดี 0812345678)'
      }], false);
      return true;
    }
    setLineUserState_(userId, null);
    const orderRes = createOrder({
      fullName: fullName,
      phone: phone,
      organization: 'สั่งจองผ่าน LINE OA',
      receiveMethod: state.receiveMethod,
      address: state.receiveMethod === 'จัดส่งพัสดุ' ? 'แจ้งที่อยู่เพิ่มเติมกับแอดมิน' : '',
      lineUserId: userId,
      items: [{
        productId: state.product.id,
        productName: state.product.name,
        color: state.product.color,
        size: state.size,
        qty: state.qty
      }]
    });
    if (orderRes && orderRes.success) {
      const bankFlex = buildBankFlexCard_(settings, appUrl);
      replyLineMessages_(token, ev.replyToken, [
        { type: 'text', text: '🎉 สร้างใบจอง ' + orderRes.orderId + ' เรียบร้อยแล้วครับ!\n👤 ' + fullName + ' (' + phone + ')\n👕 ' + orderRes.itemsSummary + '\n💰 ยอดชำระ: ' + Number(orderRes.totalAmount).toLocaleString() + ' บาท\n\nโอนเงินแล้วส่งรูปสลิปเข้าแชทนี้ได้เลยครับ 👇' },
        { type: 'flex', altText: 'ช่องทางโอนเงิน ' + orderRes.orderId, contents: bankFlex }
      ], true);
    } else {
      replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ขออภัย สร้างใบจองไม่สำเร็จ: ' + ((orderRes && orderRes.message) || '') }], true);
    }
    return true;
  }

  if (state.mode === 'ai_support_chat') {
    const low = rawTxt.toLowerCase();
    if (low === 'ให้เจ้าหน้าที่โทรกลับด่วน' || low === 'โทรกลับด่วน' || low === 'ติดต่อคนจริง' || low === 'ส่งเรื่องให้แอดมิน') {
      setLineUserState_(userId, null);
      sendContactStaffAlertToGroup_(userId, rawTxt, token, settings, appUrl);
      replyLineMessages_(token, ev.replyToken, [{
        type: 'text',
        text: '📞 ส่งเรื่องแจ้งทีมงานแอดมินเรียบร้อยแล้วครับ!' + (settings.contact_info ? ('\nช่องทางติดต่อด่วน: ' + settings.contact_info) : '') + '\nทีมงานจะติดต่อกลับโดยเร็วที่สุดครับ'
      }], true);
      return true;
    }
    if (/^(สถานะ|บัญชี|โอน|พร้อมเพย์|จุดรับ|แผนที่|แบบเสื้อ|สั่งด่วน|จองด่วน|เคลม|เปลี่ยนไซส์|ยอดหน่วยงาน|เมนู|ต้อนรับ)/.test(low)) {
      setLineUserState_(userId, null);
      return false;
    }
    setLineUserState_(userId, state);
    const aiReply = answerLineSupportWithGemini_(rawTxt, userId, token, settings, appUrl);
    if (aiReply && aiReply.reply) {
      if (aiReply.needHuman) {
        sendContactStaffAlertToGroup_(userId, rawTxt, token, settings, appUrl);
      }
      replyLineMessages_(token, ev.replyToken, [{
        type: 'text',
        text: aiReply.reply + (aiReply.needHuman ? '\n\n📩 (ส่งข้อความนี้แจ้งทีมงานแอดมินเพิ่มเติมให้แล้วครับ)' : ''),
        quickReply: {
          items: [
            { type: 'action', action: { type: 'message', label: '📞 ให้เจ้าหน้าที่โทรกลับ', text: 'ให้เจ้าหน้าที่โทรกลับด่วน' } },
            { type: 'action', action: { type: 'message', label: '📦 เช็กสถานะใบจอง', text: 'สถานะ' } },
            { type: 'action', action: { type: 'message', label: '❌ จบการสนทนา', text: 'ยกเลิก' } }
          ]
        }
      }], false);
    } else {
      sendContactStaffAlertToGroup_(userId, rawTxt, token, settings, appUrl);
      replyLineMessages_(token, ev.replyToken, [{
        type: 'text',
        text: '📩 ส่งข้อความ "' + rawTxt + '" ให้ทีมงานแอดมินเรียบร้อยแล้วครับ เจ้าหน้าที่จะติดต่อกลับโดยเร็วที่สุด'
      }], true);
    }
    return true;
  }

  return false;
}

function matchKnowledgeBaseFallback_(question, kbText) {
  const kb = String(kbText || '').trim();
  if (!kb) return '';
  const q = String(question || '').trim().toLowerCase();
  const lines = kb.split(/\r?\n/).map(s => s.trim()).filter(Boolean);
  const matched = lines.filter(line => {
    const lLow = line.toLowerCase();
    if (q.length >= 2 && lLow.indexOf(q) > -1) return true;
    const words = q.split(/\s+/).filter(w => w.length >= 2);
    return words.some(w => lLow.indexOf(w) > -1);
  });
  if (matched.length > 0) return matched.join('\n');
  return kb;
}

function answerLineFaqWithGemini_(question, settings, appUrl) {
  const apiKey = String((settings && settings.gemini_api_key) || '').trim();
  const kb = String((settings && settings.ai_knowledge_base) || '').trim();
  if (!apiKey) {
    return kb ? matchKnowledgeBaseFallback_(question, kb) : '';
  }
  try {
    const prods = getProductsList_(true);
    const prodText = prods.map(p => p.name + ' ราคา ' + p.price + ' บาท (สี: ' + p.colors.join(', ') + ', ไซส์: ' + p.sizes.join(', ') + ')').join('; ');
    const ptsText = parsePickupPoints_(settings.pickup_points).map(p => p.name + (p.hours ? (' [' + p.hours + ']') : '')).join(', ');
    const prompt = 'คุณคือผู้ช่วยแอดมิน LINE OA ของโครงการ "' + (settings.org_name || 'TO BE NUMBER ONE ปี 2027') + '" ตอบคำถามลูกค้าเป็นภาษาไทยอย่างสุภาพ กระชับ ชัดเจน (2-5 ประโยค) ห้ามใช้สัญลักษณ์จุด bullet (•)\n'
      + 'ข้อมูลระบบปัจจุบัน:\n'
      + '- รอบเปิดจอง: ' + (settings.current_round || 'รอบที่ 1') + (isOrderCurrentlyOpen_(settings) ? ' (เปิดรับจองอยู่)' : ' (ปิดรับจองชั่วคราว)') + '\n'
      + '- สินค้า: ' + (prodText || '-') + '\n'
      + '- ค่าจัดส่งพัสดุ: ' + (Number(settings.shipping_fee) || 0) + ' บาท (รับด้วยตนเองฟรี)\n'
      + '- จุดรับเสื้อ: ' + ptsText + '\n'
      + '- ติดต่อสอบถาม: ' + (settings.contact_info || '-') + '\n'
      + (kb ? ('- คลังความรู้เพิ่มเติมจากแอดมิน (ให้ยึดข้อมูลนี้เป็นหลักในการตอบเรื่องเนื้อผ้า ความหมาย โครงการ และเงื่อนไขต่างๆ):\n' + kb + '\n') : '')
      + (appUrl ? ('- ลิงก์สั่งจอง/เช็กสถานะ: ' + appUrl + '\n') : '')
      + 'คำถาม/ข้อความจากลูกค้า: ' + question;

    const callRes = callGeminiWithFallback_(apiKey, {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: { thinkingConfig: { thinkingBudget: 0 } }
    });
    if (callRes.success && callRes.json) {
      const json = callRes.json;
      const text = json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts && json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text;
      const cleaned = String(text || '').replace(/•/g, '-').trim();
      if (cleaned) return cleaned;
    }
    return kb ? matchKnowledgeBaseFallback_(question, kb) : '';
  } catch (e) {
    return kb ? matchKnowledgeBaseFallback_(question, kb) : '';
  }
}

function sendContactStaffAlertToGroup_(uid, customerMsg, token, settings, appUrl) {
  if (!settings || !settings.line_target_id) return;
  const dispName = uid ? getLineDisplayName_(token, uid) : '';
  const found = uid ? getLatestOrderRowByUser_(uid, null) : null;
  const alertCard = buildOrderFlexCard_({
    title: '💬 ลูกค้าขอติดต่อเจ้าหน้าที่',
    headerColor: '#0284c7',
    orderId: found ? String(found.row[0]) : ('LINE: ' + (dispName || 'ผู้ใช้ทั่วไป')),
    fullName: found ? String(found.row[2]) : (dispName || 'ลูกค้า LINE OA'),
    phone: found ? (normalizeThaiPhone_(found.row[3]) || String(found.row[3] || '')) : '-',
    organization: found ? String(found.row[4] || '') : 'ทักจาก LINE OA',
    itemsSummary: found ? String(found.row[8] || '') : 'ยังไม่ได้ผูกใบจอง',
    totalAmount: found ? (Number(found.row[10]) || 0) : 0,
    statusText: customerMsg ? ('ข้อความลูกค้า: ' + customerMsg) : 'รบกวนทีมงานติดต่อกลับลูกค้าทางโทรศัพท์ครับ',
    buttonLabel: 'เปิดหน้าแอดมิน',
    buttonUrl: appUrl ? appUrl + '?tab=admin' : ''
  });
  sendLineFlex_(token, settings.line_target_id, '💬 ลูกค้าขอติดต่อเจ้าหน้าที่', alertCard);
}

function answerLineSupportWithGemini_(question, userId, token, settings, appUrl) {
  const apiKey = String((settings && settings.gemini_api_key) || '').trim();
  if (!apiKey) return null;
  try {
    const prods = getProductsList_(true);
    const prodText = prods.map(p => p.name + ' ราคา ' + p.price + ' บาท (สี: ' + p.colors.join(', ') + ', ไซส์: ' + p.sizes.join(', ') + ')').join('; ');
    const ptsText = parsePickupPoints_(settings.pickup_points).map(p => p.name + (p.hours ? (' [' + p.hours + ']') : '')).join(', ');
    const found = userId ? getLatestOrderRowByUser_(userId, null) : null;
    let orderContext = 'ลูกค้ายังไม่ได้ผูกใบจองกับบัญชี LINE (แนะนำให้พิมพ์เบอร์โทร 10 หลักเพื่อผูกบัญชีหากต้องการเช็กใบจอง)';
    if (found && found.row) {
      const r = found.row;
      orderContext = 'ข้อมูลใบจองล่าสุดของลูกค้ารายนี้: เลขที่ ' + r[0]
        + ', ชื่อ ' + r[2]
        + ', หน่วยงาน ' + r[4]
        + ', รายการ ' + r[8]
        + ', ยอดรวม ' + r[10] + ' บาท'
        + ', วิธีรับ ' + r[5]
        + ', สถานะชำระเงิน: ' + r[11]
        + ', สถานะจัดส่ง/รับเสื้อ: ' + (r[19] || 'รอดำเนินการ')
        + (r[20] ? (', เลขพัสดุ: ' + r[20]) : '');
    }
    const prompt = 'คุณคือผู้ช่วย AI ฝ่ายบริการลูกค้า LINE OA ของโครงการ "' + (settings.org_name || 'TO BE NUMBER ONE อำเภอท่าสองยาง') + '" ตอบคำถามเป็นภาษาไทยอย่างสุภาพ อบอุ่น กระชับ ชัดเจน (ไม่เกิน 4-5 ประโยค) ห้ามใช้สัญลักษณ์จุด bullet (•)\n'
      + 'ข้อมูลระบบ:\n'
      + '- รอบจอง: ' + (settings.current_round || 'รอบที่ 1') + (isOrderCurrentlyOpen_(settings) ? ' (เปิดจอง)' : ' (ปิดจองชั่วคราว)') + '\n'
      + '- สินค้า: ' + (prodText || '-') + '\n'
      + '- การชำระเงิน: ธนาคาร ' + (settings.bank_name || '-') + ' เลขบัญชี ' + (settings.bank_account || '-') + ' ชื่อบัญชี ' + (settings.bank_account_name || '-') + (settings.promptpay_id ? (' / พร้อมเพย์ ' + settings.promptpay_id) : '') + '\n'
      + '- ค่าจัดส่งพัสดุ: ' + (Number(settings.shipping_fee) || 0) + ' บาท (รับด้วยตนเองฟรี)\n'
      + '- จุดรับเสื้อ: ' + ptsText + '\n'
      + '- ช่องทางติดต่อด่วน: ' + (settings.contact_info || '-') + '\n'
      + (settings.ai_knowledge_base ? ('- คลังความรู้เพิ่มเติมจากแอดมิน (เนื้อผ้า / ข้อมูลโครงการ TO BE NUMBER ONE / เงื่อนไข): ' + settings.ai_knowledge_base + '\n') : '')
      + (appUrl ? ('- ลิงก์เว็บสั่งจอง/เช็กสถานะ: ' + appUrl + '\n') : '')
      + '- ' + orderContext + '\n\n'
      + 'คำถาม/ข้อความลูกค้า: "' + question + '"\n\n'
      + 'ตอบเป็น JSON object ที่มี key: "reply" (ข้อความตอบลูกค้า) และ "needHuman" (boolean: true เฉพาะกรณีลูกค้าขอคืนเงิน/ร้องเรียน/ขอแก้ข้อมูลสำคัญที่ต้องให้เจ้าหน้าที่คนจริงโทรกลับ, false ถ้า AI ตอบได้ครบถ้วน)';

    const callRes = callGeminiWithFallback_(apiKey, {
      contents: [{ parts: [{ text: prompt }] }],
      generationConfig: {
        responseMimeType: 'application/json',
        thinkingConfig: { thinkingBudget: 0 }
      }
    });
    if (!callRes.success || !callRes.json) return null;
    const json = callRes.json;
    const text = json.candidates && json.candidates[0] && json.candidates[0].content && json.candidates[0].content.parts && json.candidates[0].content.parts[0] && json.candidates[0].content.parts[0].text;
    const parsed = JSON.parse(String(text || '{}').replace(/```json|```/g, '').trim());
    return {
      reply: String(parsed.reply || '').replace(/•/g, '-').trim(),
      needHuman: !!parsed.needHuman
    };
  } catch (e) {
    return null;
  }
}

function doPost(e) {
  try {
    const json = JSON.parse(e.postData.contents || '{}');
    const events = json.events || [];
    const settings = getSettingsMap_();
    const token = String(settings.line_channel_token || '').trim();
    if (!token || !events.length) return ContentService.createTextOutput('OK');
    let appUrl = '';
    try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (errUrl) {}

    events.forEach(ev => {
      if (ev.type === 'follow') {
        const menuFlex = buildMenuFlexCard_(settings, appUrl);
        replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'ยินดีต้อนรับสู่ระบบสั่งจองเสื้อ', contents: menuFlex }], true);
        return;
      }

      if (ev.type === 'postback') {
        handleLinePostback_(ev, token, settings, appUrl);
        return;
      }

      if (ev.type === 'message' && ev.message && ev.message.type === 'image') {
        handleLineImageSlip_(ev, token, settings, appUrl);
        return;
      }

      if (ev.type === 'message' && ev.message && ev.message.type === 'text') {
        const rawTxt = String(ev.message.text || '').trim();
        const txt = rawTxt.toLowerCase();
        const src = ev.source || {};
        if (src.type === 'user' && src.userId && handleLineStateFlow_(ev, rawTxt, String(src.userId), token, settings, appUrl)) {
          return;
        }

        if (txt === 'id' || txt === 'เช็กไอดี') {
          const msg = src.groupId
            ? 'Group ID: ' + src.groupId + '\n(User ID ของคุณ: ' + (src.userId || '-') + ')'
            : 'User ID ของคุณคือ:\n' + (src.userId || '-');
          replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: msg }], false);
        } else if (txt === 'เมนู' || txt === 'ต้อนรับ' || txt === 'สวัสดี' || txt === 'วิธีจอง' || txt === 'ช่วยด้วย' || txt === 'help') {
          const menuFlex = buildMenuFlexCard_(settings, appUrl);
          replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'เมนูหลักระบบสั่งจองเสื้อ', contents: menuFlex }], true);
        } else if (txt.indexOf('วัตถุประสงค์') > -1) {
          const objFlex = buildObjectiveFlexCard_(settings, appUrl);
          replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'วัตถุประสงค์โครงการ TO BE NUMBER ONE อำเภอท่าสองยาง', contents: objFlex }], true);
        } else if (txt === 'ยอดหน่วยงาน' || txt === 'เช็กยอดหน่วยงาน' || txt === 'สรุปหน่วยงาน' || txt.indexOf('ยอด ') === 0 || txt.indexOf('สรุป ') === 0) {
          const orgMsgs = handleOrgSummaryCommand_(rawTxt, settings, appUrl);
          replyLineMessages_(token, ev.replyToken, orgMsgs, false);
        } else if (txt === 'สั่งด่วน' || txt === 'จองด่วน') {
          if (src.type !== 'user' || !src.userId) return;
          const prods = getProductsList_(true);
          if (!prods.length) {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ขณะนี้ปิดรับจองชั่วคราวครับ' }], true);
          } else {
            setLineUserState_(String(src.userId), { mode: 'qo_prod' });
            const qrItems = prods.slice(0, 10).map(p => ({ type: 'action', action: { type: 'message', label: (p.name + ' ' + p.price + 'บ.').slice(0, 20), text: p.name } }));
            qrItems.push({ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } });
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '⚡ สั่งจองด่วนในแชท LINE\nกรุณากดเลือก "แบบเสื้อ" ที่ต้องการจากปุ่มด้านล่างได้เลยครับ 👇',
              quickReply: { items: qrItems }
            }], false);
          }
        } else if (txt.indexOf('เคลม') > -1) {
          if (src.type !== 'user' || !src.userId) return;
          const found = getLatestOrderRowByUser_(String(src.userId), null);
          if (!found) {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'กรุณาพิมพ์เลขใบจอง หรือเบอร์โทร 10 หลักเพื่อผูกบัญชีก่อนแจ้งเคลมครับ' }], true);
          } else {
            setLineUserState_(String(src.userId), { mode: 'claim_wait', orderId: String(found.row[0]) });
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '🛠️ แจ้งเคลม / เสื้อมีตำหนิ สำหรับใบจอง ' + found.row[0] + '\nกรุณาส่ง "รูปถ่ายตำหนิ" หรือ "พิมพ์รายละเอียดปัญหา" เข้ามาได้เลยครับ (พิมพ์ "ยกเลิก" เพื่อยกเลิก)',
              quickReply: { items: [{ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }] }
            }], false);
          }
        } else if (txt.indexOf('เปลี่ยนไซส์') > -1) {
          if (src.type !== 'user' || !src.userId) return;
          const found = getLatestOrderRowByUser_(String(src.userId), r => String(r[19] || '') !== 'รับเสื้อ/จัดส่งแล้ว');
          if (!found) {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ไม่พบใบจองที่ยังไม่รับเสื้อของบัญชี LINE นี้ครับ (หากยังไม่ผูกบัญชี พิมพ์เลขใบจองหรือเบอร์โทรได้เลย)' }], true);
          } else {
            setLineUserState_(String(src.userId), { mode: 'size_change_wait', orderId: String(found.row[0]) });
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '🔄 ขอเปลี่ยนไซส์สำหรับใบจอง ' + found.row[0] + ' (' + found.row[8] + ')\nพิมพ์ไซส์เดิมและไซส์ใหม่ที่ต้องการส่งมาได้เลยครับ (เช่น ขอเปลี่ยน L เป็น XL)',
              quickReply: { items: [{ type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }] }
            }], false);
          }
        } else if (txt.indexOf('ติดต่อเจ้าหน้าที่') > -1 || txt.indexOf('ติดต่อแอดมิน') > -1 || txt.indexOf('คุยกับแอดมิน') > -1) {
          const uid = String(src.userId || '');
          const extraQ = rawTxt.replace(/^(ติดต่อเจ้าหน้าที่|ติดต่อแอดมิน|คุยกับแอดมิน)\s*/i, '').trim();
          if (extraQ && uid) {
            const aiReply = answerLineSupportWithGemini_(extraQ, uid, token, settings, appUrl);
            if (aiReply && aiReply.reply) {
              if (aiReply.needHuman) sendContactStaffAlertToGroup_(uid, extraQ, token, settings, appUrl);
              setLineUserState_(uid, { mode: 'ai_support_chat' });
              replyLineMessages_(token, ev.replyToken, [{
                type: 'text',
                text: aiReply.reply + (aiReply.needHuman ? '\n\n📩 (ส่งข้อความนี้แจ้งทีมงานแอดมินเพิ่มเติมให้แล้วครับ)' : ''),
                quickReply: {
                  items: [
                    { type: 'action', action: { type: 'message', label: '📞 ให้เจ้าหน้าที่โทรกลับ', text: 'ให้เจ้าหน้าที่โทรกลับด่วน' } },
                    { type: 'action', action: { type: 'message', label: '❌ จบการสนทนา', text: 'ยกเลิก' } }
                  ]
                }
              }], false);
            } else {
              sendContactStaffAlertToGroup_(uid, extraQ, token, settings, appUrl);
              replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: '💬 ส่งเรื่องให้ทีมงานแอดมินเรียบร้อยแล้วครับ เจ้าหน้าที่จะติดต่อกลับโดยเร็วที่สุด' }], true);
            }
          } else if (uid && settings.gemini_api_key) {
            setLineUserState_(uid, { mode: 'ai_support_chat' });
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '🤖 สวัสดีครับ! ผมเป็นผู้ช่วย AI ประจำโครงการ TO BE NUMBER ONE อำเภอท่าสองยาง\nพิมพ์คำถามหรือเรื่องที่ต้องการสอบถามเข้ามาได้เลยครับ ผมเช็กข้อมูลใบจองและตอบให้ได้ทันที 👇\n(หากต้องการให้ทีมงานโทรกลับ กดปุ่ม "📞 ให้เจ้าหน้าที่โทรกลับ" ด้านล่างครับ)',
              quickReply: {
                items: [
                  { type: 'action', action: { type: 'message', label: '📦 เช็กสถานะใบจอง', text: 'สถานะ' } },
                  { type: 'action', action: { type: 'message', label: '🏦 เลขบัญชี/ส่งสลิป', text: 'บัญชี' } },
                  { type: 'action', action: { type: 'message', label: '📍 จุดรับเสื้อ/พิกัด', text: 'จุดรับ' } },
                  { type: 'action', action: { type: 'message', label: '📞 ให้เจ้าหน้าที่โทรกลับ', text: 'ให้เจ้าหน้าที่โทรกลับด่วน' } },
                  { type: 'action', action: { type: 'message', label: '❌ จบการสนทนา', text: 'ยกเลิก' } }
                ]
              }
            }], false);
          } else {
            sendContactStaffAlertToGroup_(uid, '', token, settings, appUrl);
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '💬 ส่งเรื่องแจ้งทีมงานแอดมินเรียบร้อยแล้วครับ!' + (settings.contact_info ? ('\nช่องทางติดต่อด่วน: ' + settings.contact_info) : '')
            }], true);
          }
        } else if (txt.indexOf('บัญชี') > -1 || txt.indexOf('โอน') > -1 || txt.indexOf('พร้อมเพย์') > -1) {
          const bankFlex = buildBankFlexCard_(settings, appUrl);
          replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'ช่องทางโอนเงินสั่งจองเสื้อ', contents: bankFlex }], true);
        } else if (txt.indexOf('จุดรับ') > -1 || txt.indexOf('แผนที่') > -1 || txt.indexOf('รับเสื้อที่ไหน') > -1) {
          const ppFlex = buildPickupPointsFlex_(settings);
          replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'จุดรับเสื้อและเวลาทำการ', contents: ppFlex }], true);
        } else if (txt.indexOf('แนะนำไซส์') > -1 || txt.indexOf('คำนวณไซส์') > -1 || txt.indexOf('เทียบไซส์') > -1) {
          const uid = String(src.userId || '');
          const extraProd = rawTxt.replace(/^(ช่วยแนะนำไซส์|แนะนำไซส์|คำนวณไซส์|เทียบไซส์)\s*/i, '').trim();
          const isProdArg = extraProd && getProductsList_(true).some(p => p.name === extraProd || extraProd.indexOf(p.name) > -1);
          const directRec = isProdArg ? null : recommendShirtSizeForLine_(extraProd, '');
          if (directRec) {
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '💡 ไซส์ที่แนะนำสำหรับคุณคือ: ' + directRec.size + (directRec.desc ? (' (' + directRec.desc + ')') : '') + '\n' + directRec.reason + (appUrl ? ('\n\n🛒 สั่งเสื้อได้ที่: ' + appUrl) : ''),
              quickReply: {
                items: [
                  { type: 'action', action: { type: 'message', label: '⚡ สั่งด่วนในแชท', text: 'สั่งด่วน' } },
                  { type: 'action', action: { type: 'message', label: '📏 คำนวณใหม่', text: 'ช่วยแนะนำไซส์' } }
                ]
              }
            }], false);
          } else {
            if (src.type === 'user' && uid) {
              setLineUserState_(uid, { mode: 'size_advisor_wait', prodName: extraProd });
            }
            replyLineMessages_(token, ev.replyToken, [{
              type: 'text',
              text: '📏 ตัวช่วยแนะนำไซส์เสื้ออัตโนมัติ' + (extraProd ? (' (' + extraProd + ')') : '') + '\nกรุณาพิมพ์ "รอบอกจริง (นิ้ว)" เช่น 38\nหรือพิมพ์ "ส่วนสูง น้ำหนัก" เช่น 165 62\nระบบจะคำนวณไซส์ที่ใส่สบายให้ทันทีครับ 👇',
              quickReply: {
                items: [
                  { type: 'action', action: { type: 'message', label: 'อก 36"', text: '36' } },
                  { type: 'action', action: { type: 'message', label: 'อก 38"', text: '38' } },
                  { type: 'action', action: { type: 'message', label: 'อก 40"', text: '40' } },
                  { type: 'action', action: { type: 'message', label: 'สูง 165 หนัก 60', text: '165 60' } },
                  { type: 'action', action: { type: 'message', label: '❌ ยกเลิก', text: 'ยกเลิก' } }
                ]
              }
            }], false);
          }
        } else if (txt.indexOf('ไซส์') > -1 || txt.indexOf('ขนาด') > -1 || txt.indexOf('ราคา') > -1 || txt.indexOf('แบบเสื้อ') > -1) {
          const prods = getProductsList_(true);
          const prodFlex = buildProductsFlexCarousel_(prods, settings, appUrl);
          replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'แบบเสื้อและตารางไซส์ที่เปิดจอง', contents: prodFlex }], true);
        } else if (txt === 'สต็อก' || txt === 'เช็กสต็อก' || txt === 'เช็คสต็อก' || txt === 'stock') {
          const stkFlex = buildFactoryStockFlexCard_(settings);
          replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: '🏭 สรุปสต็อกรับเข้า-คงเหลือ', contents: stkFlex }], false);
        } else if (txt === 'e-ticket' || txt === 'eticket' || txt === 'บัตรรับเสื้อ' || txt === 'qrรับเสื้อ') {
          const uid = String(src.userId || '').trim();
          const found = uid ? getLatestOrderRowByUser_(uid, r => String(r[11] || '') === 'ยืนยันการชำระเงินแล้ว') : null;
          if (found && found.row) {
            const etFlex = buildETicketQrFlexCard_(found.row, settings, appUrl);
            replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: '🎫 E-Ticket รับเสื้อ ' + found.row[0], contents: etFlex }], true);
          } else {
            replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: 'ยังไม่พบใบจองที่ยืนยันชำระเงินแล้วสำหรับบัญชี LINE นี้ครับ (หากยังไม่ได้ผูกบัญชี กรุณาพิมพ์เบอร์โทร 10 หลัก)' }], true);
          }
        } else if (txt === 'สถานะ' || txt === 'สถานะของฉัน' || txt === 'เช็กสถานะ' || txt === 'my') {
          const uid = String(src.userId || '').trim();
          if (!uid) return;
          const ss = getSpreadsheet_();
          const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
          const matched = [];
          for (let i = data.length - 1; i >= 1; i--) {
            if (String(data[i][22] || '').trim() === uid && String(data[i][11] || '') !== 'ยกเลิก') {
              matched.push(data[i]);
            }
          }
          if (matched.length > 0) {
            const bubbles = matched.slice(0, 5).map(r => buildTimelineFlexCard_(r, appUrl));
            const flexMsg = bubbles.length === 1
              ? { type: 'flex', altText: 'สถานะใบจอง ' + matched[0][0], contents: bubbles[0] }
              : { type: 'flex', altText: 'พบรายการสั่งจอง ' + bubbles.length + ' รายการ', contents: { type: 'carousel', contents: bubbles } };
            replyLineMessages_(token, ev.replyToken, [flexMsg], true);
          } else {
            const linkFlex = buildLinkAccountFlexCard_(settings, appUrl);
            replyLineMessages_(token, ev.replyToken, [{ type: 'flex', altText: 'เชื่อมต่อบัญชี LINE กับใบจอง', contents: linkFlex }], true);
          }
        } else {
          const digits = normalizeThaiPhone_(rawTxt);
          const isOrderId = /^TBN\d+-\d+/i.test(rawTxt);
          if (isOrderId || digits.length >= 9) {
            const ss = getSpreadsheet_();
            const sheet = ss.getSheetByName(SHEET_ORDERS);
            const data = sheet.getDataRange().getValues();
            const matched = [];
            for (let i = data.length - 1; i >= 1; i--) {
              const oid = String(data[i][0] || '').trim();
              const phone = normalizeThaiPhone_(data[i][3]);
              if ((isOrderId && oid.toUpperCase() === rawTxt.toUpperCase()) || (!isOrderId && digits.length >= 9 && phone === digits)) {
                if (src.type === 'user' && src.userId && !String(data[i][22] || '').trim()) {
                  sheet.getRange(i + 1, 23).setValue(src.userId);
                  data[i][22] = src.userId;
                }
                matched.push(data[i]);
              }
            }
            if (matched.length > 0) {
              const bubbles = matched.slice(0, 5).map(r => buildTimelineFlexCard_(r, appUrl));
              const flexMsg = bubbles.length === 1
                ? { type: 'flex', altText: 'สถานะใบจอง ' + matched[0][0], contents: bubbles[0] }
                : { type: 'flex', altText: 'พบรายการสั่งจอง ' + bubbles.length + ' รายการ', contents: { type: 'carousel', contents: bubbles } };
              replyLineMessages_(token, ev.replyToken, [flexMsg], true);
            } else {
              replyLineMessages_(token, ev.replyToken, [{
                type: 'text',
                text: 'ไม่พบข้อมูลคำสั่งจองสำหรับ "' + rawTxt + '" ครับ (กรุณาตรวจสอบเลขที่ใบจองหรือเบอร์โทรศัพท์อีกครั้ง)'
              }], true);
            }
          } else if (src.type === 'user' && rawTxt.length >= 2 && (settings.gemini_api_key || settings.ai_knowledge_base)) {
            const faqAns = answerLineFaqWithGemini_(rawTxt, settings, appUrl);
            if (faqAns) {
              replyLineMessages_(token, ev.replyToken, [{ type: 'text', text: faqAns }], true);
            }
          }
        }
      }
    });
  } catch (err) {}
  return ContentService.createTextOutput('OK');
}

/**
 * ส่งแจ้งเตือน LINE Flex Card มารับเสื้อตามจุดรับ (Broadcast by Pickup Point)
 */
function broadcastPickupReady(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  if (!token) {
    return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token' };
  }
  const pickupPoint = String((payload && payload.pickupPoint) || 'ALL').trim();
  const customMsg = String((payload && payload.customMessage) || '').trim();
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  let sentCount = 0;
  let skippedNoLine = 0;

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    const payStatus = String(r[11] || '');
    const fulfill = String(r[19] || '');
    const recv = String(r[5] || '');
    const uid = String(r[22] || '').trim();
    if (payStatus !== 'ยืนยันการชำระเงินแล้ว' || fulfill === 'รับเสื้อ/จัดส่งแล้ว') continue;
    if (recv.indexOf('จัดส่งพัสดุ') > -1) continue;
    if (pickupPoint !== 'ALL' && recv.indexOf(pickupPoint) === -1) continue;

    if (!uid) {
      skippedNoLine++;
      continue;
    }
    const noteText = customMsg || ('เสื้อพร้อมให้รับแล้วที่ ' + (pickupPoint === 'ALL' ? recv : pickupPoint));
    const flex = buildTimelineFlexCard_(r, appUrl, noteText);
    sendLineFlex_(token, uid, 'แจ้งเตือนมารับเสื้อ ' + r[0], flex);
    sentCount++;
  }
  return { success: true, sentCount: sentCount, skippedNoLine: skippedNoLine };
}

/**
 * ตั้งค่า Time Trigger ให้ส่งสรุปยอดประจำวันอัตโนมัติทุกเช้าเวลา 08:00 - 09:00 น.
 * (กด Run ฟังก์ชันนี้ 1 ครั้งใน Google Apps Script Editor)
 */
function setupEveningSummaryTrigger(passcode) {
  if (passcode !== undefined && !verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    const fn = t.getHandlerFunction();
    if (fn === 'sendDailyMorningSummary' || fn === 'sendDailyEveningSummary') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('sendDailyEveningSummary')
    .timeBased()
    .everyDays(1)
    .atHour(18)
    .create();
  return { success: true, message: 'ตั้งเวลาส่งสรุปยอดเข้ากลุ่ม LINE อัตโนมัติทุกวันเวลา 18:00 - 19:00 น. เรียบร้อยแล้ว' };
}

function setupDailyTrigger() {
  return setupEveningSummaryTrigger().message;
}

function sendDailySummaryNow(passcode) {
  if (!verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const res = sendDailyEveningSummary();
  return res || { success: true, message: 'ส่งสรุปยอดเข้ากลุ่ม LINE เรียบร้อยแล้ว' };
}

function sendDailyMorningSummary() {
  return sendDailyEveningSummary();
}

/**
 * ส่ง Flex Card สรุปยอดจองประจำวัน (ใบจองใหม่วันนี้ + รอตรวจสลิป + ยอดเสื้อแยกไซส์) เข้า LINE กลุ่มเจ้าหน้าที่
 */
function sendDailyEveningSummary() {
  ensureSheetsExist_();
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  const targetId = String(settings.line_target_id || '').trim();
  if (!token || !targetId) return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Token หรือ Target ID' };

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const todayIso = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd');
  const todayTh = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy');

  let totalOrders = 0;
  let totalShirts = 0;
  let todayOrders = 0;
  let todayShirts = 0;
  let pendingCheck = 0;
  let unpaid = 0;
  let confirmed = 0;
  let confirmedRevenue = 0;
  const sizeCounts = {};

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    const status = String(r[11] || '');
    if (status === 'ยกเลิก') continue;
    const qty = Number(r[9]) || 0;
    totalOrders++;
    totalShirts += qty;

    let createdStr = '';
    try {
      if (r[1] instanceof Date) createdStr = Utilities.formatDate(r[1], 'Asia/Bangkok', 'yyyy-MM-dd');
      else createdStr = String(r[1] || '').slice(0, 10);
    } catch (e) {}
    if (createdStr === todayIso) {
      todayOrders++;
      todayShirts += qty;
    }

    if (status === 'รอตรวจสอบสลิป') pendingCheck++;
    else if (status === 'รอชำระเงิน') unpaid++;
    else if (status === 'ยืนยันการชำระเงินแล้ว') {
      confirmed++;
      confirmedRevenue += Number(r[10]) || 0;
    }

    try {
      const items = JSON.parse(r[7] || '[]');
      items.forEach(it => {
        const sz = String(it.size || 'ไม่ระบุ').trim();
        sizeCounts[sz] = (sizeCounts[sz] || 0) + (Number(it.qty) || 0);
      });
    } catch (e) {}
  }

  const sizeOrder = ['SSS', 'SS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL', '5XL', '6XL', '7XL'];
  const sortedSizes = Object.keys(sizeCounts).sort((a, b) => {
    const ia = sizeOrder.indexOf(a.toUpperCase());
    const ib = sizeOrder.indexOf(b.toUpperCase());
    if (ia > -1 && ib > -1) return ia - ib;
    if (ia > -1) return -1;
    if (ib > -1) return 1;
    return a.localeCompare(b);
  });
  const sizeText = sortedSizes.length
    ? sortedSizes.map(s => s + ': ' + sizeCounts[s]).join(' | ')
    : '-';

  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#b91c1c', paddingAll: '14px',
      contents: [
        { type: 'text', text: '📊 สรุปยอดจองเสื้อประจำวัน', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: (settings.org_name || 'TO BE NUMBER ONE ปี 2027') + ' (' + todayTh + ')', color: '#fee2e2', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', paddingAll: '16px', spacing: 'sm',
      contents: [
        { type: 'text', text: '🆕 ใบจองใหม่วันนี้: ' + todayOrders + ' ใบ (' + todayShirts + ' ตัว)', size: 'sm', weight: 'bold', color: '#0369a1' },
        { type: 'text', text: '📦 ยอดสะสมทั้งหมด: ' + totalOrders + ' ใบ (' + totalShirts + ' ตัว)', size: 'sm', weight: 'bold', color: '#1e293b' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '⏳ รอตรวจสอบสลิป: ' + pendingCheck + ' ใบ', size: 'sm', weight: 'bold', color: pendingCheck > 0 ? '#d97706' : '#475569' },
        { type: 'text', text: '💳 รอชำระเงิน: ' + unpaid + ' ใบ', size: 'xs', color: '#64748b' },
        { type: 'text', text: '✅ ยืนยันชำระเงินแล้ว: ' + confirmed + ' ใบ (' + confirmedRevenue.toLocaleString() + ' บ.)', size: 'xs', weight: 'bold', color: '#16a34a', wrap: true },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '👕 ยอดเสื้อสะสมแยกไซส์:', size: 'xs', weight: 'bold', color: '#334155' },
        { type: 'text', text: sizeText, size: 'xs', color: '#475569', wrap: true }
      ]
    }
  };

  if (appUrl) {
    bubble.footer = {
      type: 'box', layout: 'vertical', paddingAll: '12px',
      contents: [{
        type: 'button', style: 'primary', color: '#b91c1c', height: 'sm',
        action: { type: 'uri', label: 'เปิดหน้าเจ้าหน้าที่ / ตรวจสลิป', uri: appUrl + '?tab=admin' }
      }]
    };
  }

  sendLineFlex_(token, targetId, '📊 สรุปยอดจองเสื้อประจำวัน ' + todayTh, bubble);
  try { checkSlipSlaAlertsInternal_(settings, data); } catch (e) {}
  return { success: true, message: 'ส่งสรุปยอดเข้ากลุ่ม LINE เรียบร้อยแล้ว' };
}


/**
 * ใช้ Gemini Vision ช่วยอ่านเลขที่ใบจอง (เช่น TBN27-0001) จากภาพถ่ายใบยืนยันกรณีสแกน QR ปกติไม่ติด
 */
function readOrderIdFromImageAI(passcode, base64Data, mimeType) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(passcode)) return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  const settings = getSettingsMap_();
  if (!settings.gemini_api_key) return { success: false, message: 'ยังไม่ได้ตั้งค่า Gemini API Key' };
  const cleanBase64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const callRes = callGeminiWithFallback_(settings.gemini_api_key, {
    contents: [{
      parts: [
        { text: 'อ่านเลขที่ใบจอง (รูปแบบ เช่น TBN27-0001) หรือถอดรหัสจาก QR Code ในภาพนี้ แล้วตอบเป็น JSON object {"orderId": "TBN27-XXXX"} เท่านั้น หากไม่พบให้ตอบ {"orderId": ""}' },
        { inlineData: { mimeType: mimeType || 'image/jpeg', data: cleanBase64 } }
      ]
    }],
    generationConfig: { responseMimeType: 'application/json' }
  });
  try {
    if (!callRes.success) return { success: false, message: callRes.message };
    const json = callRes.json;
    const txt = json.candidates[0].content.parts[0].text.replace(/```json|```/g, '').trim();
    const parsed = JSON.parse(txt);
    if (parsed.orderId) return { success: true, orderId: String(parsed.orderId).trim().toUpperCase() };
  } catch (e) {}
  return { success: false, message: 'ไม่พบเลขที่ใบจองในภาพ' };
}


/**
 * แปลงรูปภาพจาก Google Drive URL เป็น Data URI (ใช้ตอนกดบันทึกรูปภาพ PNG เพื่อเลี่ยงปัญหา CORS)
 */
function getDriveImagesAsDataUri(urls) {
  const result = {};
  (urls || []).forEach(u => {
    const s = String(u || '').trim();
    if (!s || s.startsWith('data:')) {
      result[s] = s;
      return;
    }
    try {
      const m1 = s.match(/\/file\/d\/([a-zA-Z0-9_-]+)/);
      const m2 = s.match(/[?&]id=([a-zA-Z0-9_-]+)/);
      const fileId = (m1 && m1[1]) || (m2 && m2[1]);
      if (fileId) {
        const blob = DriveApp.getFileById(fileId).getBlob();
        result[s] = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
      } else {
        const resp = UrlFetchApp.fetch(s, { muteHttpExceptions: true });
        if (resp.getResponseCode() === 200) {
          const blob = resp.getBlob();
          result[s] = 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
        }
      }
    } catch (e) {}
  });
  return result;
}

/**
 * ตรวจหาเลขอ้างอิงสลิปซ้ำในฐานข้อมูล Orders (ไม่นับใบจองที่ยกเลิก และไม่นับใบจองตัวเอง)
 */
function findDuplicateSlipRef_(refNo, excludeOrderId) {
  const cleanRef = String(refNo || '').replace(/\s+/g, '').toUpperCase();
  if (!cleanRef || cleanRef.length < 4) return { isDuplicate: false };
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const oid = String(data[i][0] || '').trim();
    const status = String(data[i][11] || '');
    if (!oid || oid === String(excludeOrderId || '').trim() || status === 'ยกเลิก') continue;
    const rowRef = String(data[i][23] || '').replace(/\s+/g, '').toUpperCase();
    if (rowRef && rowRef === cleanRef) {
      return {
        isDuplicate: true,
        duplicateOrderId: oid,
        duplicateName: String(data[i][2] || ''),
        duplicateStatus: status
      };
    }
  }
  return { isDuplicate: false };
}


/**
 * สรุปยอดสั่งจองแบบเรียลไทม์แยกตามหน่วยงาน (PDPA-safe: ไม่เปิดเผยข้อมูลส่วนบุคคล)
 */
function getPublicLeaderboard(roundFilter) {
  ensureSheetsExist_();
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const settings = getSettingsMap_();
  const orgMap = {};
  let totalOrders = 0;
  let totalShirts = 0;
  const roundSet = {};

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    const status = String(r[11] || '');
    if (status === 'ยกเลิก') continue;
    const round = String(r[25] || 'รอบที่ 1').trim() || 'รอบที่ 1';
    roundSet[round] = true;
    if (roundFilter && roundFilter !== 'ALL' && round !== roundFilter) continue;

    totalOrders++;
    const qty = Number(r[9]) || 0;
    totalShirts += qty;
    const org = String(r[4] || 'ไม่ระบุหน่วยงาน').trim() || 'ไม่ระบุหน่วยงาน';
    if (!orgMap[org]) orgMap[org] = { org: org, ordersCount: 0, shirtsCount: 0 };
    orgMap[org].ordersCount++;
    orgMap[org].shirtsCount += qty;
  }

  const orgStats = Object.values(orgMap).sort((a, b) => b.shirtsCount - a.shirtsCount);
  return {
    success: true,
    currentRound: settings.current_round || 'รอบที่ 1',
    rounds: Object.keys(roundSet),
    totalOrders: totalOrders,
    totalShirts: totalShirts,
    orgStats: orgStats
  };
}

/**
 * แจ้งเตือนผู้ค้างชำระเงิน (สถานะ รอชำระเงิน) ทาง LINE และอีเมล
 */
function sendPendingPaymentReminders(passcode) {
  ensureSheetsExist_();
  if (passcode !== undefined && !verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const settings = getSettingsMap_();
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  let totalPending = 0;
  let lineSent = 0;
  let emailSent = 0;

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0] || String(r[11] || '') !== 'รอชำระเงิน') continue;
    totalPending++;
    const orderId = String(r[0]);
    const fullName = String(r[2] || '');
    const amount = Number(r[10]) || 0;
    const itemsSummary = String(r[8] || '');
    const email = String(r[21] || '').trim();
    const lineUserId = String(r[22] || '').trim();
    const trackUrl = appUrl ? (appUrl + '?tab=track&q=' + encodeURIComponent(orderId)) : '';

    if (lineUserId && settings.line_channel_token) {
      try {
        const flex = buildOrderFlexCard_({
          title: '⏰ แจ้งเตือนชำระเงินสั่งจองเสื้อ',
          headerColor: '#d97706',
          orderId: orderId,
          fullName: fullName,
          phone: normalizeThaiPhone_(r[3]) || String(r[3] || ''),
          organization: String(r[4] || ''),
          itemsSummary: itemsSummary,
          totalAmount: amount,
          statusText: 'รอชำระเงิน / รอแนบสลิป',
          aiSummary: 'กรุณาโอนเงินและแนบสลิปเพื่อยืนยันคำสั่งจองของท่าน',
          buttonLabel: 'แนบสลิป / ตรวจสอบสถานะ',
          buttonUrl: trackUrl
        });
        sendLineFlex_(settings.line_channel_token, lineUserId, 'แจ้งเตือนชำระเงินใบจอง ' + orderId, flex);
        lineSent++;
      } catch (e) {}
    }

    if (email) {
      try {
        const subject = '[TO BE NUMBER ONE 2027] แจ้งเตือนชำระเงินใบจอง ' + orderId;
        const body = 'เรียนคุณ ' + fullName + '\n\n'
          + 'ท่านมีรายการสั่งจองเสื้อ TO BE NUMBER ONE ปี 2027 ที่ยังรอชำระเงิน/แนบสลิป:\n'
          + 'เลขที่ใบจอง: ' + orderId + '\n'
          + 'รายการ: ' + itemsSummary + '\n'
          + 'ยอดชำระ: ' + amount.toLocaleString() + ' บาท\n'
          + (trackUrl ? ('\nสามารถเข้าแนบสลิปได้ที่: ' + trackUrl + '\n') : '')
          + '\nขอขอบคุณครับ';
        MailApp.sendEmail(email, subject, body);
        emailSent++;
      } catch (e) {}
    }
  }

  return {
    success: true,
    totalPending: totalPending,
    lineSent: lineSent,
    emailSent: emailSent
  };
}

/**
 * ผู้จองส่งคำขอเปลี่ยนไซส์หลังชำระเงินแล้ว (รอเจ้าหน้าที่อนุมัติ)
 */
function requestSizeChange(payload) {
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String(payload.orderId || '').trim();
    const newItems = payload.items || [];
    const reason = String(payload.reason || '').trim();
    if (!orderId || !newItems.length) {
      return { success: false, message: 'ข้อมูลคำขอเปลี่ยนไซส์ไม่ครบถ้วน' };
    }
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        if (String(data[i][11]) !== 'ยืนยันการชำระเงินแล้ว') {
          return { success: false, message: 'ส่งคำขอได้เฉพาะรายการที่ยืนยันการชำระเงินแล้วเท่านั้น' };
        }
        if (String(data[i][19]) === 'รับเสื้อ/จัดส่งแล้ว') {
          return { success: false, message: 'ไม่สามารถขอเปลี่ยนไซส์ได้ เนื่องจากส่งมอบเสื้อแล้ว' };
        }
        const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
        const reqObj = {
          status: 'รออนุมัติ',
          requestedAt: nowStr,
          reason: reason,
          items: newItems
        };
        sheet.getRange(i + 1, 27).setValue(JSON.stringify(reqObj));

        try {
          const settings = getSettingsMap_();
          if (settings.line_channel_token && settings.line_target_id) {
            let appUrl = '';
            try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
            const summaryNew = newItems.map(it => `${it.productName} (${it.color}/${it.newSize}) x${it.qty}`).join(', ');
            const flex = buildOrderFlexCard_({
              title: '🔄 คำขอเปลี่ยนไซส์เสื้อ',
              headerColor: '#7c3aed',
              orderId: orderId,
              fullName: String(data[i][2] || ''),
              phone: normalizeThaiPhone_(data[i][3]) || String(data[i][3] || ''),
              organization: String(data[i][4] || ''),
              itemsSummary: 'ขอเปลี่ยนเป็น: ' + summaryNew,
              totalAmount: Number(data[i][10]) || 0,
              statusText: 'รออนุมัติเปลี่ยนไซส์',
              aiSummary: reason ? ('เหตุผล: ' + reason) : '',
              buttonLabel: 'เปิดหน้าเจ้าหน้าที่เพื่ออนุมัติ',
              buttonUrl: appUrl ? appUrl + '?tab=admin' : ''
            });
            sendLineFlex_(settings.line_channel_token, settings.line_target_id, 'คำขอเปลี่ยนไซส์ ' + orderId, flex);
          }
        } catch (e) {}

        return { success: true, request: reqObj };
      }
    }
    return { success: false, message: 'ไม่พบคำสั่งจอง' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * เจ้าหน้าที่อนุมัติหรือปฏิเสธคำขอเปลี่ยนไซส์
 */
function resolveSizeChangeRequest(payload) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String(payload.orderId || '').trim();
    const decision = String(payload.decision || '');
    const verifier = String(payload.verifiedBy || 'เจ้าหน้าที่').trim();
    const note = String(payload.note || '').trim();

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const rowNum = i + 1;
        let reqObj = null;
        try { reqObj = JSON.parse(data[i][26] || 'null'); } catch (e) {}
        if (!reqObj) return { success: false, message: 'ไม่พบคำขอเปลี่ยนไซส์' };

        if (decision === 'approve') {
          let currentItems = [];
          try { currentItems = JSON.parse(data[i][7] || '[]'); } catch (e) {}
          const updatedItems = currentItems.map((it, idx) => {
            const reqIt = reqObj.items && reqObj.items[idx];
            if (reqIt && reqIt.newSize) {
              it.size = String(reqIt.newSize);
            }
            return it;
          });
          const summaryParts = updatedItems.map(it =>
            `${it.productName} (${it.color}/${it.size}) x${it.qty}` + (it.note ? ` [${it.note}]` : '')
          );
          sheet.getRange(rowNum, 8).setValue(JSON.stringify(updatedItems));
          sheet.getRange(rowNum, 9).setValue(summaryParts.join(', '));
          reqObj.status = 'อนุมัติแล้ว';
          reqObj.resolvedBy = verifier;
          reqObj.resolvedAt = nowStr;
          reqObj.adminNote = note;
          sheet.getRange(rowNum, 27).setValue(JSON.stringify(reqObj));
          const oldNote = String(data[i][18] || '').trim();
          const logMsg = `อนุมัติเปลี่ยนไซส์ (${nowStr})`;
          sheet.getRange(rowNum, 19).setValue(oldNote ? (oldNote + ' | ' + logMsg) : logMsg);
          notifyCustomerStatus_(data[i], 'อนุมัติเปลี่ยนไซส์แล้ว', 'รายการใหม่: ' + summaryParts.join(', '));
        } else {
          reqObj.status = 'ปฏิเสธ';
          reqObj.resolvedBy = verifier;
          reqObj.resolvedAt = nowStr;
          reqObj.adminNote = note || 'ไม่สามารถเปลี่ยนไซส์ได้';
          sheet.getRange(rowNum, 27).setValue(JSON.stringify(reqObj));
          notifyCustomerStatus_(data[i], 'ไม่อนุมัติเปลี่ยนไซส์', reqObj.adminNote);
        }
        return { success: true };
      }
    }
    return { success: false, message: 'ไม่พบคำสั่งจอง' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}


/**
 * แจ้งเคลม / ขอเปลี่ยนตัวใหม่กรณีเสื้อมีตำหนิ
 */
function submitOrderClaim(payload) {
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String(payload.orderId || '').trim();
    const issue = String(payload.issue || '').trim();
    if (!orderId || !issue) {
      return { success: false, message: 'กรุณาระบุเลขที่ใบจองและรายละเอียดตำหนิ' };
    }
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const claimObj = {
          status: 'รอเปลี่ยน/ติดต่อโรงงาน',
          issue: issue,
          createdAt: nowStr,
          createdBy: String(payload.createdBy || data[i][2] || '').trim()
        };
        sheet.getRange(i + 1, 28).setValue(JSON.stringify(claimObj));
        try {
          const settings = getSettingsMap_();
          if (settings.line_channel_token && settings.line_target_id) {
            const flex = buildOrderFlexCard_({
              title: '⚠️ แจ้งเคลมเสื้อมีตำหนิ',
              headerColor: '#e11d48',
              orderId: orderId,
              fullName: String(data[i][2] || ''),
              phone: normalizeThaiPhone_(data[i][3]) || String(data[i][3] || ''),
              organization: String(data[i][4] || ''),
              itemsSummary: String(data[i][8] || ''),
              totalAmount: Number(data[i][10]) || 0,
              statusText: 'รอเปลี่ยน/ติดต่อโรงงาน',
              aiSummary: 'อาการ/ตำหนิ: ' + issue
            });
            sendLineFlex_(settings.line_channel_token, settings.line_target_id, 'แจ้งเคลม ' + orderId, flex);
          }
        } catch (e) {}
        return { success: true, claim: claimObj };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่ใบจอง' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * เจ้าหน้าที่ปิดเคสเคลม (เปลี่ยนตัวใหม่เรียบร้อยแล้ว)
 */
function resolveOrderClaim(payload) {
  ensureSheetsExist_();
  if (!verifyAdminPasscode_(payload.passcode)) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data = sheet.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const verifier = String(payload.verifiedBy || resolveAdminIdentity_(payload.passcode).name || 'เจ้าหน้าที่').trim();

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === String(payload.orderId || '').trim()) {
      let claimObj = {};
      try { claimObj = JSON.parse(data[i][27] || '{}'); } catch (e) {}
      claimObj.status = 'เปลี่ยนตัวใหม่แล้ว';
      claimObj.resolvedAt = nowStr;
      claimObj.resolvedBy = verifier;
      sheet.getRange(i + 1, 28).setValue(JSON.stringify(claimObj));
      notifyCustomerStatus_(data[i], 'เปลี่ยนตัวใหม่เรียบร้อยแล้ว', 'เคสเคลม: ' + (claimObj.issue || ''));
      return { success: true };
    }
  }
  return { success: false, message: 'ไม่พบใบจอง' };
}

/**
 * ลบคำสั่งจองออกจากชีต (เฉพาะแอดมิน)
 */
function deleteOrder(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String((payload && payload.orderId) || '').trim();
    if (!orderId) return { success: false, message: 'ไม่พบรหัสใบจอง' };

    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const trashSheet = ss.getSheetByName(SHEET_TRASH);
    if (!sheet) return { success: false, message: 'ไม่พบชีต Orders' };
    const data = sheet.getDataRange().getValues();
    const nowStr = formatThaiDateTime_(new Date());
    const deletedBy = String((payload && payload.deletedBy) || resolveAdminIdentity_(payload.passcode).name || 'เจ้าหน้าที่');

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const rowCopy = data[i].slice(0, 30);
        while (rowCopy.length < 30) rowCopy.push('');
        rowCopy.push(nowStr, deletedBy);
        trashSheet.appendRow(rowCopy);
        sheet.deleteRow(i + 1);
        return { success: true, orderId: orderId };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่คำสั่งจอง ' + orderId };
  } catch (err) {
    return { success: false, message: 'เกิดข้อผิดพลาด: ' + err.message };
  } finally {
    lock.releaseLock();
  }
}

function getTrashOrders(passcode) {
  if (!verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  ensureSheetsExist_();
  const ss = getSpreadsheet_();
  const trashSheet = ss.getSheetByName(SHEET_TRASH);
  if (!trashSheet) return { success: true, items: [] };
  const data = trashSheet.getDataRange().getValues();
  const items = [];
  for (let i = data.length - 1; i >= 1; i--) {
    const r = data[i];
    if (!r[0]) continue;
    items.push({
      orderId: String(r[0]),
      timestamp: formatThaiDateTime_(r[1]),
      fullName: String(r[2] || ''),
      phone: normalizeThaiPhone_(r[3]) || String(r[3] || ''),
      organization: String(r[4] || ''),
      itemsSummary: String(r[8] || ''),
      totalAmount: Number(r[10] || 0),
      paymentStatus: String(r[11] || ''),
      deletedAt: formatThaiDateTime_(r[30]),
      deletedBy: String(r[31] || '')
    });
  }
  return { success: true, items: items };
}

function restoreOrderFromTrash(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  ensureSheetsExist_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String((payload && payload.orderId) || '').trim();
    const ss = getSpreadsheet_();
    const ordersSheet = ss.getSheetByName(SHEET_ORDERS);
    const trashSheet = ss.getSheetByName(SHEET_TRASH);
    const data = trashSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        const origRow = data[i].slice(0, 30);
        while (origRow.length < 30) origRow.push('');
        ordersSheet.appendRow(origRow);
        trashSheet.deleteRow(i + 1);
        return { success: true, orderId: orderId };
      }
    }
    return { success: false, message: 'ไม่พบรายการในถังขยะ' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

function permanentlyDeleteFromTrash(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const orderId = String((payload && payload.orderId) || '').trim();
    const ss = getSpreadsheet_();
    const trashSheet = ss.getSheetByName(SHEET_TRASH);
    const data = trashSheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        trashSheet.deleteRow(i + 1);
        return { success: true };
      }
    }
    return { success: false, message: 'ไม่พบรายการในถังขยะ' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * อัปเดตสถานะจัดส่ง / ผลิต (Timeline) แบบหลายรายการพร้อมกัน
 */
function bulkUpdateFulfillment(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  const orderIds = (payload && payload.orderIds) || [];
  if (!orderIds.length) return { success: false, message: 'ยังไม่ได้เลือกรายการ' };

  const newStage = String(payload.fulfillmentStatus || 'เสื้อกำลังผลิต').trim();
  const locText = String(payload.deliveryLocation || '').trim();
  const verifier = String(payload.verifiedBy || resolveAdminIdentity_(payload.passcode).name || 'เจ้าหน้าที่').trim();

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const idSet = {};
    orderIds.forEach(id => { idSet[String(id).trim()] = true; });
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const nowStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    let count = 0;

    for (let i = 1; i < data.length; i++) {
      const oid = String(data[i][0] || '').trim();
      if (idSet[oid]) {
        const rowNum = i + 1;
        sheet.getRange(rowNum, 20).setValue(newStage);
        let tLog = [];
        try { tLog = JSON.parse(data[i][29] || '[]'); } catch (e) {}
        tLog.push({
          stage: newStage,
          location: locText || String(data[i][5] || ''),
          trackingNumber: String(data[i][20] || '').trim(),
          note: '',
          time: nowStr,
          by: verifier
        });
        sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
        data[i][19] = newStage;
        data[i][29] = JSON.stringify(tLog);
        if (newStage !== 'รอดำเนินการ') {
          try { notifyCustomerStatus_(data[i], newStage, locText ? ('สถานที่: ' + locText) : ''); } catch (e) {}
        }
        count++;
      }
    }
    return { success: true, updatedCount: count };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * จ่ายเสื้อด่วนหลายรายการพร้อมกัน (Fast Desk Handover)
 */
function bulkHandoverOrders(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  const orderIds = (payload && payload.orderIds) || [];
  if (!orderIds.length) return { success: false, message: 'ยังไม่ได้เลือกรายการ' };

  const recipientName = String((payload && payload.recipientName) || '').trim();
  const verifier = String((payload && payload.verifiedBy) || resolveAdminIdentity_(payload.passcode).name || 'เจ้าหน้าที่').trim();

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const idSet = {};
    orderIds.forEach(id => { idSet[String(id).trim()] = true; });
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const nowStr = formatThaiDateTime_(new Date());
    let count = 0;

    for (let i = 1; i < data.length; i++) {
      const oid = String(data[i][0] || '').trim();
      if (idSet[oid]) {
        const rowNum = i + 1;
        sheet.getRange(rowNum, 20).setValue('รับเสื้อ/จัดส่งแล้ว');
        if (recipientName) {
          sheet.getRange(rowNum, 25).setValue(recipientName);
        }
        if (!String(data[i][16] || '').trim()) {
          sheet.getRange(rowNum, 17).setValue(verifier);
          sheet.getRange(rowNum, 18).setValue(nowStr);
        }
        let tLog = [];
        try { tLog = JSON.parse(data[i][29] || '[]'); } catch (e) {}
        tLog.push({
          stage: 'รับเสื้อ/จัดส่งแล้ว',
          location: String(data[i][5] || 'รับด้วยตนเอง'),
          trackingNumber: String(data[i][20] || ''),
          note: recipientName ? ('ผู้รับ: ' + recipientName) : '',
          time: nowStr,
          by: verifier
        });
        sheet.getRange(rowNum, 30).setValue(JSON.stringify(tLog));
        try { notifyCustomerStatus_(data[i], 'รับเสื้อ/จัดส่งแล้ว', recipientName ? ('ผู้รับ: ' + recipientName) : ''); } catch (e) {}
        count++;
      }
    }
    return { success: true, updatedCount: count };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * สร้าง อัปโหลดรูป และตั้งค่า Rich Menu เริ่มต้นบน LINE OA
 */
function deployLineRichMenu(payload) {
  if (!verifyAdminPasscode_(payload && payload.passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  const settings = getSettingsMap_();
  const token = String((payload && payload.tokenOverride) || settings.line_channel_token || '').trim();
  if (!token) {
    return { success: false, message: 'กรุณากรอก LINE Channel Access Token ในหน้าตั้งค่าทั่วไปก่อนครับ' };
  }
  const base64Data = String((payload && payload.imageBase64) || '');
  if (!base64Data) {
    return { success: false, message: 'กรุณาอัปโหลดรูปภาพ หรือกดสร้างภาพ Rich Menu ก่อนครับ' };
  }
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const layout = String((payload && payload.layout) || '6');
  const rmHeight = layout === '3' ? 843 : 1686;
  const chatBarText = String((payload && payload.chatBarText) || 'เมนูสั่งจองเสื้อ').trim().slice(0, 14) || 'เมนูหลัก';
  const orderAction = appUrl
    ? { type: 'uri', label: 'สั่งจองเสื้อ', uri: appUrl }
    : { type: 'message', label: 'สั่งจองเสื้อ', text: 'เมนู' };

  const resolveSlotAction = (slot) => {
    const t = String((slot && slot.actionType) || '');
    const val = String((slot && slot.customValue) || '').trim();
    const lbl = String((slot && slot.label) || 'เมนู').slice(0, 20);
    if (t === 'url_order') return appUrl ? { type: 'uri', label: lbl, uri: appUrl } : { type: 'message', label: lbl, text: 'ต้อนรับ' };
    if (t === 'url_track') return appUrl ? { type: 'uri', label: lbl, uri: appUrl + '?tab=track' } : { type: 'message', label: lbl, text: 'สถานะ' };
    if (t === 'url_admin') return appUrl ? { type: 'uri', label: lbl, uri: appUrl + '?tab=admin' } : { type: 'message', label: lbl, text: 'เมนู' };
    if (t === 'msg_status') return { type: 'message', label: lbl, text: 'สถานะ' };
    if (t === 'msg_shirts') return { type: 'message', label: lbl, text: 'แบบเสื้อ' };
    if (t === 'msg_bank') return { type: 'message', label: lbl, text: 'บัญชี' };
    if (t === 'msg_pickup') return { type: 'message', label: lbl, text: 'จุดรับ' };
    if (t === 'msg_obj') return { type: 'message', label: lbl, text: 'วัตถุประสงค์' };
    if (t === 'msg_menu') return { type: 'message', label: lbl, text: 'ต้อนรับ' };
    if (t === 'msg_quickorder') return { type: 'message', label: lbl, text: 'สั่งด่วน' };
    if (t === 'msg_contact') return { type: 'message', label: lbl, text: 'ติดต่อเจ้าหน้าที่' };
    if (t === 'msg_org_summary') return { type: 'message', label: lbl, text: 'ยอดหน่วยงาน' };
    if (t === 'custom_url' && /^https?:\/\//i.test(val)) return { type: 'uri', label: lbl, uri: val };
    if (t === 'custom_msg' && val) return { type: 'message', label: lbl, text: val };
    return { type: 'message', label: lbl, text: 'ต้อนรับ' };
  };

  let boundsList = [];
  if (layout === '3') {
    boundsList = [
      { x: 0, y: 0, width: 833, height: 843 },
      { x: 833, y: 0, width: 834, height: 843 },
      { x: 1667, y: 0, width: 833, height: 843 }
    ];
  } else if (layout === '4') {
    boundsList = [
      { x: 0, y: 0, width: 1250, height: 843 },
      { x: 1250, y: 0, width: 1250, height: 843 },
      { x: 0, y: 843, width: 1250, height: 843 },
      { x: 1250, y: 843, width: 1250, height: 843 }
    ];
  } else {
    boundsList = [
      { x: 0, y: 0, width: 833, height: 843 },
      { x: 833, y: 0, width: 834, height: 843 },
      { x: 1667, y: 0, width: 833, height: 843 },
      { x: 0, y: 843, width: 833, height: 843 },
      { x: 833, y: 843, width: 834, height: 843 },
      { x: 1667, y: 843, width: 833, height: 843 }
    ];
  }

  const customSlots = (payload && Array.isArray(payload.slots)) ? payload.slots : [];
  let areas = [];
  if (customSlots.length === boundsList.length) {
    areas = boundsList.map((b, idx) => ({ bounds: b, action: resolveSlotAction(customSlots[idx]) }));
  } else if (layout === '3') {
    areas = [
      { bounds: boundsList[0], action: orderAction },
      { bounds: boundsList[1], action: { type: 'message', label: 'เช็กสถานะ', text: 'สถานะ' } },
      { bounds: boundsList[2], action: appUrl ? { type: 'uri', label: 'สำหรับเจ้าหน้าที่', uri: appUrl + '?tab=admin' } : { type: 'message', label: 'แบบเสื้อ', text: 'แบบเสื้อ' } }
    ];
  } else if (layout === '4') {
    areas = [
      { bounds: boundsList[0], action: orderAction },
      { bounds: boundsList[1], action: { type: 'message', label: 'สถานะของฉัน', text: 'สถานะ' } },
      { bounds: boundsList[2], action: { type: 'message', label: 'แบบเสื้อ/ไซส์', text: 'แบบเสื้อ' } },
      { bounds: boundsList[3], action: { type: 'message', label: 'จุดรับเสื้อ/บัญชี', text: 'จุดรับ' } }
    ];
  } else {
    areas = [
      { bounds: boundsList[0], action: orderAction },
      { bounds: boundsList[1], action: { type: 'message', label: 'แบบเสื้อ/ไซส์', text: 'แบบเสื้อ' } },
      { bounds: boundsList[2], action: { type: 'message', label: 'สถานะของฉัน', text: 'สถานะ' } },
      { bounds: boundsList[3], action: { type: 'message', label: 'เลขบัญชีโอน', text: 'บัญชี' } },
      { bounds: boundsList[4], action: { type: 'message', label: 'จุดรับเสื้อ/Maps', text: 'จุดรับ' } },
      { bounds: boundsList[5], action: { type: 'message', label: 'เมนูหลัก', text: 'ต้อนรับ' } }
    ];
  }

  // Step 1: Create Rich Menu
  const createRes = UrlFetchApp.fetch('https://api.line.me/v2/bot/richmenu', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + token },
    payload: JSON.stringify({
      size: { width: 2500, height: rmHeight },
      selected: true,
      name: 'TBN2027_RichMenu_' + Date.now(),
      chatBarText: chatBarText,
      areas: areas
    }),
    muteHttpExceptions: true
  });
  if (createRes.getResponseCode() !== 200) {
    return { success: false, message: 'สร้าง Rich Menu ไม่สำเร็จ (' + createRes.getResponseCode() + '): ' + createRes.getContentText() };
  }
  const richMenuId = JSON.parse(createRes.getContentText()).richMenuId;

  // Step 2: Upload Image
  const cleanB64 = base64Data.indexOf(',') > -1 ? base64Data.split(',')[1] : base64Data;
  const mimeType = String((payload && payload.mimeType) || 'image/jpeg');
  const imgBytes = Utilities.base64Decode(cleanB64);
  const uploadRes = UrlFetchApp.fetch('https://api-data.line.me/v2/bot/richmenu/' + richMenuId + '/content', {
    method: 'post',
    contentType: mimeType,
    headers: { Authorization: 'Bearer ' + token },
    payload: imgBytes,
    muteHttpExceptions: true
  });
  if (uploadRes.getResponseCode() !== 200) {
    return { success: false, message: 'อัปโหลดรูป Rich Menu ไม่สำเร็จ (' + uploadRes.getResponseCode() + '): ' + uploadRes.getContentText() };
  }

  // Step 3: Set as Default Rich Menu for all users
  const defRes = UrlFetchApp.fetch('https://api.line.me/v2/bot/user/all/richmenu/' + richMenuId, {
    method: 'post',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (defRes.getResponseCode() !== 200) {
    return { success: false, message: 'เปิดใช้งาน Rich Menu ไม่สำเร็จ (' + defRes.getResponseCode() + '): ' + defRes.getContentText() };
  }

  return { success: true, richMenuId: richMenuId };
}

/**
 * ยกเลิก Rich Menu เริ่มต้นบน LINE OA
 */
function clearLineRichMenus(passcode, tokenOverride) {
  if (!verifyAdminPasscode_(passcode)) {
    return { success: false, message: 'รหัสผ่านผู้ดูแลระบบไม่ถูกต้อง' };
  }
  const settings = getSettingsMap_();
  const token = String(tokenOverride || settings.line_channel_token || '').trim();
  if (!token) {
    return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token' };
  }
  const delRes = UrlFetchApp.fetch('https://api.line.me/v2/bot/user/all/richmenu', {
    method: 'delete',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true
  });
  if (delRes.getResponseCode() !== 200 && delRes.getResponseCode() !== 404) {
    return { success: false, message: 'ปิด Rich Menu ไม่สำเร็จ (' + delRes.getResponseCode() + '): ' + delRes.getContentText() };
  }
  return { success: true };
}



function preCheckSlipAI(base64Data, mimeType, expectedAmount) {
  try {
    const settings = getSettingsMap_();
    const apiKey = String(settings.gemini_api_key || '').trim();
    if (!apiKey) return { success: false, skip: true, message: 'ยังไม่ได้เปิดใช้ AI ตรวจสลิป' };
    const ai = analyzeSlipWithGemini_(base64Data, mimeType, apiKey);
    if (!ai || !ai.success) {
      return { success: false, message: (ai && ai.message) || 'ไม่สามารถอ่านข้อมูลจากสลิปได้' };
    }
    const refNo = String(ai.refNo || '').trim();
    const dupOrderId = refNo ? findDuplicateSlipRef_(refNo, '') : '';
    const slipAmt = Number(ai.amount) || 0;
    const expAmt = Number(expectedAmount) || 0;
    const isAmountMismatch = expAmt > 0 && slipAmt > 0 && Math.abs(slipAmt - expAmt) > 0.01;
    return {
      success: true,
      amount: slipAmt,
      dateTime: String(ai.dateTime || ''),
      refNo: refNo,
      receiverName: String(ai.receiverName || ''),
      isDuplicate: Boolean(dupOrderId),
      duplicateOrderId: dupOrderId || '',
      isAmountMismatch: isAmountMismatch,
      expectedAmount: expAmt
    };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function sendExecutiveSummaryToLine(passcode, customTargetId) {
  const identity = resolveAdminIdentity_(passcode);
  if (!identity.valid || !identity.isSuperAdmin) {
    return { success: false, message: 'ต้องใช้สิทธิ์ผู้ดูแลระบบหลักเท่านั้น' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  const targetId = String(customTargetId || settings.line_target_id || '').trim();
  if (!token || !targetId) {
    return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Token หรือ Target ID' };
  }

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const products = getProductsList_(false);
  const prodCostMap = {};
  products.forEach(p => { prodCostMap[p.id] = Number(p.costPrice || p.cost || 0); });
  const defaultShipFee = Number(settings.shipping_fee) || 50;

  let totalOrders = 0;
  let totalShirts = 0;
  let confirmedOrders = 0;
  let confirmedShirts = 0;
  let confirmedTotalRev = 0;
  let confirmedShipRev = 0;
  let totalCostAll = 0;

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    const payStatus = String(r[11] || '');
    if (payStatus === 'ยกเลิก') continue;
    const qty = Number(r[9]) || 0;
    const amt = Number(r[10]) || 0;
    totalOrders++;
    totalShirts += qty;

    let orderCost = 0;
    try {
      const items = JSON.parse(r[7] || '[]');
      items.forEach(it => {
        orderCost += (prodCostMap[it.productId] || 0) * (Number(it.qty) || 0);
      });
    } catch (e) {}
    totalCostAll += orderCost;

    if (payStatus === 'ยืนยันการชำระเงินแล้ว') {
      confirmedOrders++;
      confirmedShirts += qty;
      confirmedTotalRev += amt;
      const isParcel = String(r[5] || '').indexOf('จัดส่งพัสดุ') > -1;
      if (isParcel) confirmedShipRev += defaultShipFee;
    }
  }

  const confirmedShirtRev = Math.max(0, confirmedTotalRev - confirmedShipRev);
  const netProfit = confirmedShirtRev - totalCostAll;
  const dateStr = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'dd/MM/yyyy HH:mm');
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const card = {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#1e293b', paddingAll: '14px',
      contents: [
        { type: 'text', text: '📈 สรุปภาพรวมโครงการ (ผู้บริหาร)', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: (settings.org_name || 'TO BE NUMBER ONE ปี 2027') + ' | ' + dateStr + ' น.', color: '#cbd5e1', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
      contents: [
        { type: 'text', text: '📦 ยอดจองรวม: ' + totalOrders + ' ใบ (' + totalShirts + ' ตัว)', size: 'sm', weight: 'bold', color: '#0f172a' },
        { type: 'text', text: '✅ ยืนยันชำระเงินแล้ว: ' + confirmedOrders + ' ใบ (' + confirmedShirts + ' ตัว)', size: 'xs', color: '#15803d', weight: 'bold' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '💰 ยอดเงินโอนยืนยันแล้ว: ' + confirmedTotalRev.toLocaleString() + ' บาท', size: 'sm', weight: 'bold', color: '#b91c1c' },
        { type: 'text', text: '👕 ค่าเสื้อล้วน: ' + confirmedShirtRev.toLocaleString() + ' บาท', size: 'xs', color: '#334155' },
        { type: 'text', text: '🚚 ค่าจัดส่งพัสดุ: ' + confirmedShipRev.toLocaleString() + ' บาท', size: 'xs', color: '#0369a1' },
        { type: 'text', text: '🏭 ต้นทุนผลิตรวม: ' + totalCostAll.toLocaleString() + ' บาท', size: 'xs', color: '#64748b' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '✨ กำไรสุทธิเข้าโครงการ: ' + netProfit.toLocaleString() + ' บาท', size: 'md', weight: 'bold', color: netProfit >= 0 ? '#047857' : '#be123c' }
      ]
    },
    ...(appUrl ? {
      footer: {
        type: 'box', layout: 'vertical', paddingAll: '12px',
        contents: [{
          type: 'button', style: 'primary', color: '#1e293b', height: 'sm',
          action: { type: 'uri', label: 'เปิดแดชบอร์ดผู้บริหาร', uri: appUrl + '?tab=admin' }
        }]
      }
    } : {})
  };

  sendLineFlex_(token, targetId, '📈 สรุปภาพรวมโครงการ TO BE NUMBER ONE ปี 2027', card);
  return { success: true, message: 'ส่งการ์ดสรุปผู้บริหารเข้า LINE เรียบร้อยแล้ว' };
}


function getFactoryStockInList_() {
  const settings = getSettingsMap_();
  let list = [];
  try { list = JSON.parse(settings.factory_stock_in || '[]'); } catch (e) {}
  return Array.isArray(list) ? list : [];
}

function saveFactoryStockInList_(list) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  const jsonStr = JSON.stringify(list || []);
  let updated = false;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === 'factory_stock_in') {
      sheet.getRange(i + 1, 2).setValue(jsonStr);
      updated = true;
      break;
    }
  }
  if (!updated) sheet.appendRow(['factory_stock_in', jsonStr]);
}

function addFactoryStockIn(payload) {
  const identity = resolveAdminIdentity_(payload && payload.passcode);
  if (!identity.valid || !identity.isSuperAdmin) {
    return { success: false, message: 'ต้องใช้สิทธิ์ผู้ดูแลระบบหลักเท่านั้น' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const list = getFactoryStockInList_();
    const entry = {
      id: 'FSI-' + Date.now(),
      date: String(payload.date || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd')).trim(),
      note: String(payload.note || '').trim(),
      items: payload.items || {},
      recordedBy: identity.name || 'ผู้ดูแลระบบ',
      createdAt: formatThaiDateTime_(new Date())
    };
    list.unshift(entry);
    saveFactoryStockInList_(list);
    return { success: true, factoryStockIn: list };
  } finally {
    lock.releaseLock();
  }
}

function deleteFactoryStockIn(payload) {
  const identity = resolveAdminIdentity_(payload && payload.passcode);
  if (!identity.valid || !identity.isSuperAdmin) {
    return { success: false, message: 'ต้องใช้สิทธิ์ผู้ดูแลระบบหลักเท่านั้น' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const targetId = String((payload && payload.id) || '').trim();
    const list = getFactoryStockInList_().filter(x => String(x.id) !== targetId);
    saveFactoryStockInList_(list);
    return { success: true, factoryStockIn: list };
  } finally {
    lock.releaseLock();
  }
}


function buildFactoryStockFlexCard_(settings) {
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const fsiList = getFactoryStockInList_();
  const sizes = ['SSS', 'SS', 'S', 'M', 'L', 'XL', '2XL', '3XL', '4XL', '5XL', '6XL', '7XL'];
  const ordered = {};
  const handedOut = {};
  const received = {};
  sizes.forEach(s => { ordered[s] = 0; handedOut[s] = 0; received[s] = 0; });

  let totalOrd = 0, totalHand = 0, totalRec = 0;
  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    if (String(r[11] || '') === 'ยกเลิก') continue;
    const isHanded = String(r[19] || '') === 'รับเสื้อ/จัดส่งแล้ว';
    try {
      const items = JSON.parse(r[7] || '[]');
      items.forEach(it => {
        const sz = String(it.size || '').trim().toUpperCase();
        const q = Number(it.qty) || 0;
        ordered[sz] = (ordered[sz] || 0) + q;
        totalOrd += q;
        if (isHanded) {
          handedOut[sz] = (handedOut[sz] || 0) + q;
          totalHand += q;
        }
      });
    } catch (e) {}
  }

  fsiList.forEach(b => {
    const items = b.items || {};
    Object.keys(items).forEach(sz => {
      const k = sz.toUpperCase();
      const q = Number(items[sz]) || 0;
      received[k] = (received[k] || 0) + q;
      totalRec += q;
    });
  });

  const diff = totalRec - totalOrd;
  const inStockTotal = totalRec - totalHand;
  const diffText = diff === 0 ? '✅ ครบตามยอดสั่งผลิตแล้ว' : (diff < 0 ? ('⚠️ ยังขาดจากร้าน ' + Math.abs(diff) + ' ตัว') : ('➕ เกินยอดสั่ง ' + diff + ' ตัว'));

  const allKeys = [...new Set([...sizes, ...Object.keys(ordered), ...Object.keys(received)])];
  const sizeLines = allKeys.filter(k => (ordered[k] || 0) > 0 || (received[k] || 0) > 0).map(k => {
    const rem = (received[k] || 0) - (handedOut[k] || 0);
    return k + ': เหลือ ' + rem + ' (รับ ' + (received[k] || 0) + '/' + (ordered[k] || 0) + ')';
  });

  return {
    type: 'bubble',
    size: 'mega',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#0e7490', paddingAll: '14px',
      contents: [
        { type: 'text', text: '🏭 สรุปสต็อกรับเข้า-คงเหลือ', color: '#ffffff', weight: 'bold', size: 'md' },
        { type: 'text', text: (settings.org_name || 'TO BE NUMBER ONE ปี 2027'), color: '#cffafe', size: 'xs', margin: 'xs', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
      contents: [
        { type: 'text', text: '📋 ยอดสั่งผลิตรวม: ' + totalOrd.toLocaleString() + ' ตัว', size: 'sm', weight: 'bold', color: '#0f172a' },
        { type: 'text', text: '📥 รับเข้าจากร้านแล้ว: ' + totalRec.toLocaleString() + ' ตัว', size: 'sm', weight: 'bold', color: '#0e7490' },
        { type: 'text', text: diffText, size: 'xs', weight: 'bold', color: diff < 0 ? '#be123c' : '#047857' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '📦 จ่าย/ส่งมอบแล้ว: ' + totalHand.toLocaleString() + ' ตัว', size: 'xs', color: '#b45309', weight: 'bold' },
        { type: 'text', text: '✅ คงเหลือพร้อมจ่ายในคลัง: ' + inStockTotal.toLocaleString() + ' ตัว', size: 'sm', weight: 'bold', color: inStockTotal < 0 ? '#be123c' : '#047857' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: 'แยกตามไซส์ (คงเหลือ / รับเข้า / สั่ง):', size: 'xs', weight: 'bold', color: '#334155' },
        { type: 'text', text: sizeLines.length ? sizeLines.join('\n') : 'ยังไม่มีข้อมูล', size: 'xxs', color: '#475569', wrap: true }
      ]
    }
  };
}


function backupDatabaseSheetInternal_() {
  const ss = getSpreadsheet_();
  const ssFile = DriveApp.getFileById(ss.getId());
  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd_HHmm');
  const backupName = 'Backup_TOBE2027_' + stamp;
  let copyFile = null;
  try {
    const folder = DriveApp.getFolderById(SLIP_FOLDER_ID);
    copyFile = ssFile.makeCopy(backupName, folder);
  } catch (e) {
    copyFile = ssFile.makeCopy(backupName);
  }
  return {
    fileName: backupName,
    viewUrl: copyFile ? copyFile.getUrl() : ''
  };
}

function backupDatabaseSheet(passcode) {
  const identity = resolveAdminIdentity_(passcode);
  if (!identity.valid || !identity.isSuperAdmin) {
    return { success: false, message: 'ต้องใช้สิทธิ์ผู้ดูแลระบบหลักเท่านั้น' };
  }
  try {
    const info = backupDatabaseSheetInternal_();
    return {
      success: true,
      fileName: info.fileName,
      viewUrl: info.viewUrl,
      message: 'สำรองไฟล์ "' + info.fileName + '" ลง Google Drive เรียบร้อยแล้ว'
    };
  } catch (e) {
    return { success: false, message: 'สำรองข้อมูลไม่สำเร็จ: ' + e.message };
  }
}

function setupWeeklyBackupTrigger(passcode) {
  const identity = resolveAdminIdentity_(passcode);
  if (!identity.valid || !identity.isSuperAdmin) {
    return { success: false, message: 'ต้องใช้สิทธิ์ผู้ดูแลระบบหลักเท่านั้น' };
  }
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'runWeeklyAutoBackup_') {
      ScriptApp.deleteTrigger(t);
    }
  });
  ScriptApp.newTrigger('runWeeklyAutoBackup_')
    .timeBased()
    .everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay.SUNDAY)
    .atHour(2)
    .create();
  return { success: true, message: 'ตั้งเวลาสำรองฐานข้อมูลลง Google Drive อัตโนมัติทุกวันอาทิตย์ (02:00 - 03:00 น.) เรียบร้อยแล้ว' };
}

function runWeeklyAutoBackup_() {
  try {
    const info = backupDatabaseSheetInternal_();
    const settings = getSettingsMap_();
    if (settings.line_channel_token && settings.line_target_id) {
      sendLinePush_(
        settings.line_channel_token,
        settings.line_target_id,
        '💾 สำรองฐานข้อมูลอัตโนมัติรายสัปดาห์เรียบร้อยแล้ว\nไฟล์: ' + info.fileName + (info.viewUrl ? ('\nลิงก์: ' + info.viewUrl) : '')
      );
    }
  } catch (e) {}
}


/**
 * ==========================================
 * EXPENSES TRACKER, SLA ALERT & CUSTOM BROADCAST
 * ==========================================
 */
function getProjectExpensesList_() {
  const settings = getSettingsMap_();
  try {
    const arr = JSON.parse(settings.project_expenses || '[]');
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}

function saveProjectExpensesList_(arr) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  const jsonStr = JSON.stringify(arr || []);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'project_expenses') {
      sheet.getRange(i + 1, 2).setValue(jsonStr);
      return;
    }
  }
  sheet.appendRow(['project_expenses', jsonStr, 'รายการค่าใช้จ่ายจิปาถะโครงการ (JSON)']);
}

function addProjectExpense(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const title = String(payload.title || '').trim();
  const amount = Number(payload.amount) || 0;
  if (!title || amount <= 0) {
    return { success: false, message: 'กรุณาระบุรายการและจำนวนเงินที่ถูกต้อง' };
  }
  const list = getProjectExpensesList_();
  const item = {
    id: 'EXP_' + Date.now(),
    date: String(payload.date || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd')).trim(),
    title: title,
    amount: amount,
    note: String(payload.note || '').trim(),
    by: idInfo.name || 'แอดมิน'
  };
  list.unshift(item);
  saveProjectExpensesList_(list);
  return { success: true, projectExpenses: list, message: 'บันทึกรายจ่ายเรียบร้อยแล้ว' };
}

function deleteProjectExpense(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const targetId = String(payload.id || '').trim();
  const list = getProjectExpensesList_().filter(x => String(x.id) !== targetId);
  saveProjectExpensesList_(list);
  return { success: true, projectExpenses: list, message: 'ลบรายการเรียบร้อยแล้ว' };
}

function checkSlipSlaAlertsInternal_(settings, ordersData) {
  const token = String(settings.line_channel_token || '').trim();
  const targetId = String(settings.line_target_id || '').trim();
  if (!token || !targetId) return { success: false, count: 0, message: 'ยังไม่ได้ตั้งค่า LINE Token หรือ Target ID' };

  const nowMs = Date.now();
  const thresholdMs = 24 * 60 * 60 * 1000;
  const overdue = [];

  for (let i = 1; i < ordersData.length; i++) {
    const r = ordersData[i];
    if (!r[0]) continue;
    if (String(r[11] || '') !== 'รอตรวจสอบสลิป') continue;
    let tsMs = 0;
    try {
      if (r[1] instanceof Date) tsMs = r[1].getTime();
      else if (r[1]) tsMs = new Date(r[1]).getTime();
    } catch (e) {}
    if (!tsMs || isNaN(tsMs)) continue;
    const diffMs = nowMs - tsMs;
    if (diffMs >= thresholdMs) {
      const hours = Math.floor(diffMs / (60 * 60 * 1000));
      overdue.push({
        orderId: String(r[0]),
        name: String(r[2] || '-'),
        org: String(r[4] || '-'),
        amount: Number(r[10]) || 0,
        hours: hours
      });
    }
  }

  if (overdue.length === 0) {
    return { success: true, count: 0, message: 'ไม่พบสลิปค้างตรวจเกิน 24 ชั่วโมง' };
  }

  const lines = overdue.slice(0, 15).map(o =>
    '- ' + o.orderId + ' | ' + o.name + ' (' + o.org + ') ' + o.amount.toLocaleString() + ' บ. [ค้าง ' + o.hours + ' ชม.]'
  );
  if (overdue.length > 15) {
    lines.push('...และอีก ' + (overdue.length - 15) + ' รายการ');
  }
  const msg = '⏰ แจ้งเตือนสลิปค้างตรวจเกิน 24 ชั่วโมง (' + overdue.length + ' รายการ)\n\n' + lines.join('\n') + '\n\nกรุณาเข้าหน้าแอดมินเพื่อตรวจสอบสลิปครับ';
  sendLinePush_(token, targetId, msg);
  return { success: true, count: overdue.length, message: 'แจ้งเตือนสลิปค้างตรวจ ' + overdue.length + ' รายการเข้ากลุ่ม LINE แล้ว' };
}

function checkSlipSlaAlertsNow(passcode) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(passcode);
  if (!idInfo.valid) return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  const settings = getSettingsMap_();
  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  return checkSlipSlaAlertsInternal_(settings, data);
}

function broadcastCustomNewsToLine(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  if (!token) return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token' };

  const title = String(payload.title || '').trim();
  const message = String(payload.message || '').trim();
  if (!title || !message) {
    return { success: false, message: 'กรุณาระบุหัวข้อและข้อความประกาศ' };
  }

  const roundFilter = String(payload.roundFilter || 'ALL').trim();
  const orgFilter = String(payload.orgFilter || 'ALL').trim();
  const includeGroup = !!payload.includeGroup;

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const uidSet = {};

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    if (String(r[11] || '') === 'ยกเลิก') continue;
    const uid = String(r[22] || '').trim();
    if (!uid) continue;
    const org = String(r[4] || '').trim();
    const rnd = String(r[25] || 'รอบที่ 1').trim();
    if (roundFilter !== 'ALL' && rnd !== roundFilter) continue;
    if (orgFilter !== 'ALL' && org !== orgFilter) continue;
    uidSet[uid] = true;
  }

  const targets = Object.keys(uidSet);
  if (includeGroup && settings.line_target_id) {
    const gid = String(settings.line_target_id).trim();
    if (gid && !uidSet[gid]) targets.push(gid);
  }

  if (targets.length === 0) {
    return { success: false, message: 'ไม่พบผู้รับที่มี LINE User ID ตามเงื่อนไขที่เลือก' };
  }

  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#1d4ed8', paddingAll: '14px',
      contents: [
        { type: 'text', text: '📢 ' + title, color: '#ffffff', weight: 'bold', size: 'md', wrap: true }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'sm', paddingAll: '16px',
      contents: [
        { type: 'text', text: message, size: 'sm', color: '#1e293b', wrap: true },
        { type: 'separator', margin: 'md' },
        { type: 'text', text: 'ประกาศจาก: ' + (settings.org_name || 'TO BE NUMBER ONE ท่าสองยาง'), size: 'xxs', color: '#64748b', margin: 'sm', wrap: true }
      ]
    }
  };
  if (appUrl) {
    bubble.footer = {
      type: 'box', layout: 'vertical', paddingAll: '12px',
      contents: [{ type: 'button', style: 'primary', color: '#1d4ed8', height: 'sm', action: { type: 'uri', label: '🌐 เปิดหน้าเว็บไซต์โครงการ', uri: appUrl } }]
    };
  }

  let sentCount = 0;
  let failCount = 0;
  targets.forEach(uid => {
    try {
      const ok = sendLineFlex_(token, uid, '📢 ' + title, bubble);
      if (ok) sentCount++;
      else failCount++;
    } catch (e) {
      failCount++;
    }
  });

  return {
    success: true,
    sentCount: sentCount,
    failCount: failCount,
    message: 'ส่งประกาศข่าวสารสำเร็จ ' + sentCount + ' ราย' + (failCount > 0 ? (' (ไม่สำเร็จ ' + failCount + ' ราย)') : '')
  };
}


/**
 * แอดมินแก้ไขข้อมูลผู้จอง (ชื่อ-สกุล / เบอร์โทร / หน่วยงาน / วิธีรับ / ที่อยู่)
 */
function adminUpdateOrderCustomerInfo(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const orderId = String(payload.orderId || '').trim();
  const fullName = String(payload.fullName || '').trim();
  const phone = String(payload.phone || '').trim();
  const organization = String(payload.organization || '').trim();
  const receiveMethod = String(payload.receiveMethod || '').trim();
  const address = String(payload.address || '').trim();

  if (!orderId || !fullName) {
    return { success: false, message: 'กรุณาระบุเลขที่ใบจองและชื่อ-นามสกุลผู้จอง' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        if (idInfo.orgScope && String(data[i][4] || '').trim() !== idInfo.orgScope) {
          return { success: false, message: 'ไม่มีสิทธิ์แก้ไขใบจองของหน่วยงานอื่น' };
        }
        const rowNum = i + 1;
        sheet.getRange(rowNum, 3).setValue(fullName);
        if (phone) {
          const phoneVal = /^0/.test(phone) ? ("'" + phone) : phone;
          sheet.getRange(rowNum, 4).setValue(phoneVal);
        }
        if (organization) sheet.getRange(rowNum, 5).setValue(organization);
        if (receiveMethod) sheet.getRange(rowNum, 6).setValue(receiveMethod);
        sheet.getRange(rowNum, 7).setValue(address);
        return { success: true, message: 'อัปเดตข้อมูลผู้จองเรียบร้อยแล้ว' };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่ใบจองนี้' };
  } finally {
    lock.releaseLock();
  }
}


/**
 * แอดมินแก้ไขรายการเสื้อ / ไซส์ / จำนวนในใบจองเดิม และคำนวณยอดเงินใหม่
 */
function adminUpdateOrderItems(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid) {
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง' };
  }
  const orderId = String(payload.orderId || '').trim();
  const newItems = payload.items || [];
  if (!orderId || newItems.length === 0) {
    return { success: false, message: 'กรุณาระบุรายการเสื้ออย่างน้อย 1 รายการ' };
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SHEET_ORDERS);
    const data = sheet.getDataRange().getValues();
    const settings = getSettingsMap_();
    const products = getProductsList_(false);
    const productMap = {};
    products.forEach(p => { productMap[p.id] = p; });

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === orderId) {
        if (idInfo.orgScope && String(data[i][4] || '').trim() !== idInfo.orgScope) {
          return { success: false, message: 'ไม่มีสิทธิ์แก้ไขใบจองของหน่วยงานอื่น' };
        }
        if (String(data[i][11] || '') === 'ยกเลิก') {
          return { success: false, message: 'ไม่สามารถแก้ไขใบจองที่ยกเลิกแล้วได้' };
        }

        let totalQty = 0;
        let itemsSubtotal = 0;
        const verifiedItems = [];
        const summaryParts = [];

        for (let j = 0; j < newItems.length; j++) {
          const it = newItems[j];
          const prod = productMap[it.productId];
          if (!prod) continue;
          const qty = Math.max(1, parseInt(it.qty, 10) || 1);
          const lineTotal = prod.price * qty;
          const noteStr = String(it.note || '').trim();
          totalQty += qty;
          itemsSubtotal += lineTotal;
          verifiedItems.push({
            productId: prod.id,
            productName: prod.name,
            color: String(it.color || ''),
            size: String(it.size || ''),
            qty: qty,
            unitPrice: prod.price,
            lineTotal: lineTotal,
            note: noteStr
          });
          summaryParts.push(`${prod.name} (${it.color}/${it.size}) x${qty}${noteStr ? ' [' + noteStr + ']' : ''}`);
        }

        if (verifiedItems.length === 0) {
          return { success: false, message: 'ไม่พบข้อมูลสินค้าที่ถูกต้อง' };
        }

        const receiveMethod = String(data[i][5] || '');
        const shippingFee = receiveMethod.indexOf('จัดส่งพัสดุ') > -1 ? (Number(settings.shipping_fee) || 0) : 0;
        const totalAmount = itemsSubtotal + shippingFee;
        const rowNum = i + 1;

        sheet.getRange(rowNum, 8).setValue(JSON.stringify(verifiedItems));
        sheet.getRange(rowNum, 9).setValue(summaryParts.join(', '));
        sheet.getRange(rowNum, 10).setValue(totalQty);
        sheet.getRange(rowNum, 11).setValue(totalAmount);

        return {
          success: true,
          items: verifiedItems,
          itemsSummary: summaryParts.join(', '),
          totalQty: totalQty,
          totalAmount: totalAmount,
          message: 'อัปเดตรายการเสื้อและยอดเงินใหม่เรียบร้อยแล้ว'
        };
      }
    }
    return { success: false, message: 'ไม่พบเลขที่ใบจองนี้' };
  } catch (err) {
    return { success: false, message: err.message };
  } finally {
    lock.releaseLock();
  }
}

/**
 * ส่งแจ้งเตือน LINE เตือนวันนัดรับเสื้อล่วงหน้า พร้อม QR Code และลิงก์ Google Maps
 */
function sendPickupRemindersToLine(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  if (!token) return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token' };

  const roundFilter = String(payload.roundFilter || 'ALL').trim();
  const slotFilter = String(payload.slotFilter || 'ALL').trim();
  const customNote = String(payload.customNote || '').trim();
  const paidOnly = payload.paidOnly !== false;

  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  const pickupPts = parsePickupPoints_(settings.pickup_points);

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  let sentCount = 0;
  let failCount = 0;
  let matchedCount = 0;

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    if (!r[0]) continue;
    const status = String(r[11] || '');
    if (status === 'ยกเลิก') continue;
    if (paidOnly && status !== 'ยืนยันการชำระเงินแล้ว') continue;
    if (String(r[19] || '') === 'รับเสื้อ/จัดส่งแล้ว') continue;

    const uid = String(r[22] || '').trim();
    if (!uid) continue;

    const receiveMethod = String(r[5] || '');
    if (receiveMethod.indexOf('รับด้วยตนเอง') === -1) continue;

    const rnd = String(r[25] || 'รอบที่ 1').trim();
    if (roundFilter !== 'ALL' && rnd !== roundFilter) continue;
    if (slotFilter !== 'ALL' && receiveMethod.indexOf(slotFilter) === -1) continue;

    matchedCount++;
    const orderId = String(r[0]);
    const fullName = String(r[2] || '-');
    const itemsSummary = String(r[8] || '-');
    const totalQty = Number(r[9]) || 0;

    let mapUrl = '';
    for (let k = 0; k < pickupPts.length; k++) {
      if (receiveMethod.indexOf(pickupPts[k].name) > -1 && pickupPts[k].mapUrl && /^https?:\/\//i.test(pickupPts[k].mapUrl)) {
        mapUrl = pickupPts[k].mapUrl;
        break;
      }
    }

    const qrContent = appUrl ? (appUrl + '?tab=admin&scan=' + encodeURIComponent(orderId)) : orderId;
    const qrImgUrl = 'https://quickchart.io/qr?size=300&margin=2&text=' + encodeURIComponent(qrContent);

    const bodyContents = [
      { type: 'text', text: '🎫 เลขที่ใบจอง: ' + orderId, weight: 'bold', size: 'md', color: '#0f766e' },
      { type: 'text', text: '👤 ผู้จอง: ' + fullName, size: 'sm', color: '#1e293b', wrap: true },
      { type: 'text', text: '📍 จุดรับ / นัดรับ: ' + receiveMethod, size: 'xs', weight: 'bold', color: '#0369a1', wrap: true },
      { type: 'text', text: '👕 รายการ (' + totalQty + ' ตัว): ' + itemsSummary, size: 'xs', color: '#475569', wrap: true }
    ];
    if (customNote) {
      bodyContents.push({ type: 'separator', margin: 'sm' });
      bodyContents.push({ type: 'text', text: '📌 ' + customNote, size: 'xs', color: '#b45309', wrap: true, margin: 'sm' });
    }
    bodyContents.push({ type: 'text', text: 'กรุณานำ QR Code ด้านบนมาแสดงต่อเจ้าหน้าที่เพื่อรับเสื้อครับ', size: 'xxs', color: '#64748b', wrap: true, margin: 'sm' });

    const bubble = {
      type: 'bubble',
      header: {
        type: 'box', layout: 'vertical', backgroundColor: '#0f766e', paddingAll: '12px',
        contents: [{ type: 'text', text: '⏰ แจ้งเตือนกำหนดรับเสื้อ', color: '#ffffff', weight: 'bold', size: 'md' }]
      },
      hero: {
        type: 'image', url: qrImgUrl, size: 'lg', aspectRatio: '1:1', aspectMode: 'fit', backgroundColor: '#ffffff'
      },
      body: {
        type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '14px',
        contents: bodyContents
      }
    };

    const footerBtns = [];
    if (mapUrl) {
      footerBtns.push({ type: 'button', style: 'primary', color: '#0284c7', height: 'sm', action: { type: 'uri', label: '📍 เปิดแผนที่ Google Maps', uri: mapUrl } });
    }
    if (appUrl) {
      footerBtns.push({ type: 'button', style: 'secondary', height: 'sm', action: { type: 'uri', label: '🎫 ดูใบยืนยัน A5', uri: appUrl + '?orderId=' + encodeURIComponent(orderId) } });
    }
    if (footerBtns.length) {
      bubble.footer = { type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px', contents: footerBtns };
    }

    try {
      const ok = sendLineFlex_(token, uid, '⏰ แจ้งเตือนรับเสื้อ ' + orderId, bubble);
      if (ok) sentCount++;
      else failCount++;
    } catch (e) {
      failCount++;
    }
  }

  if (matchedCount === 0) {
    return { success: false, message: 'ไม่พบผู้รับเสื้อที่มี LINE ตามเงื่อนไขที่เลือก' };
  }
  return {
    success: true,
    sentCount: sentCount,
    failCount: failCount,
    message: 'ส่งแจ้งเตือนนัดรับเสื้อพร้อม QR Code แล้ว ' + sentCount + ' ราย' + (failCount > 0 ? (' (ไม่สำเร็จ ' + failCount + ' ราย)') : '')
  };
}


/**
 * ==========================================
 * AUTO PAYMENT NUDGE (48H+) & SELECTIVE NUDGE
 * ==========================================
 */
function buildPaymentNudgeFlex_(settings, row, hoursOverdue, appUrl) {
  const orderId = String(row[0]);
  const fullName = String(row[2] || '-');
  const itemsSummary = String(row[8] || '-');
  const totalAmount = Number(row[10]) || 0;
  const trackUrl = appUrl ? (appUrl + '?tab=track&orderId=' + encodeURIComponent(orderId)) : '';

  const bubble = {
    type: 'bubble',
    header: {
      type: 'box', layout: 'vertical', backgroundColor: '#d97706', paddingAll: '12px',
      contents: [
        { type: 'text', text: '⏳ แจ้งเตือนชำระเงิน / แนบสลิป', color: '#ffffff', weight: 'bold', size: 'md' }
      ]
    },
    body: {
      type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '14px',
      contents: [
        { type: 'text', text: 'ใบจอง: ' + orderId, weight: 'bold', size: 'md', color: '#b45309' },
        { type: 'text', text: '👤 ผู้จอง: ' + fullName, size: 'sm', color: '#1e293b', wrap: true },
        { type: 'text', text: '👕 รายการ: ' + itemsSummary, size: 'xs', color: '#475569', wrap: true },
        { type: 'text', text: '💰 ยอดที่ต้องชำระ: ' + totalAmount.toLocaleString() + ' บาท', size: 'sm', weight: 'bold', color: '#dc2626', margin: 'xs' },
        { type: 'separator', margin: 'sm' },
        { type: 'text', text: '⏰ รายการนี้จองค้างไว้แล้วประมาณ ' + hoursOverdue + ' ชั่วโมง (ยังไม่มีการแนบสลิป) สามารถโอนและส่งรูปสลิปเข้าแชทนี้ หรือกดปุ่มด้านล่างได้เลยครับ', size: 'xxs', color: '#64748b', wrap: true, margin: 'sm' }
      ]
    },
    footer: trackUrl ? {
      type: 'box', layout: 'vertical', spacing: 'xs', paddingAll: '12px',
      contents: [
        { type: 'button', style: 'primary', color: '#0f766e', height: 'sm', action: { type: 'uri', label: '📸 แนบสลิปโอนเงินทันที', uri: trackUrl } }
      ]
    } : undefined
  };
  if (!bubble.footer) delete bubble.footer;
  return bubble;
}

function sendPaymentNudgeToOrders(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  if (!token) return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token' };

  const orderIds = Array.isArray(payload.orderIds) ? payload.orderIds.map(x => String(x).trim()) : [];
  if (!orderIds.length) return { success: false, message: 'กรุณาเลือกใบจองอย่างน้อย 1 รายการ' };

  const idSet = {};
  orderIds.forEach(id => { idSet[id] = true; });
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const ss = getSpreadsheet_();
  const data = ss.getSheetByName(SHEET_ORDERS).getDataRange().getValues();
  const nowMs = Date.now();
  let sentCount = 0;
  let failCount = 0;

  for (let i = 1; i < data.length; i++) {
    const r = data[i];
    const oid = String(r[0] || '').trim();
    if (!oid || !idSet[oid]) continue;
    const status = String(r[11] || '');
    if (status !== 'รอชำระเงิน' && status !== 'สลิปไม่ถูกต้อง/รอแนบใหม่') continue;
    const uid = String(r[22] || '').trim();
    if (!uid) {
      failCount++;
      continue;
    }
    let tsMs = 0;
    try { tsMs = r[1] instanceof Date ? r[1].getTime() : new Date(r[1]).getTime(); } catch (e) {}
    const hours = tsMs && !isNaN(tsMs) ? Math.max(1, Math.floor((nowMs - tsMs) / 3600000)) : 48;
    const flex = buildPaymentNudgeFlex_(settings, r, hours, appUrl);
    try {
      const ok = sendLineFlex_(token, uid, '⏳ แจ้งเตือนชำระเงินใบจอง ' + oid, flex);
      if (ok) sentCount++;
      else failCount++;
    } catch (e) {
      failCount++;
    }
  }

  return {
    success: sentCount > 0,
    sentCount: sentCount,
    failCount: failCount,
    message: sentCount > 0
      ? ('ส่งแจ้งเตือนทวงสลิปทาง LINE สำเร็จ ' + sentCount + ' ราย' + (failCount > 0 ? (' (ไม่สำเร็จ ' + failCount + ' ราย)') : ''))
      : 'ไม่สามารถส่งแจ้งเตือนได้ (อาจยังไม่มี LINE User ID)'
  };
}

function runAutoPaymentNudgeInternal_(settings, ordersData) {
  const token = String(settings.line_channel_token || '').trim();
  if (!token) return { count: 0 };
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}
  const props = PropertiesService.getScriptProperties();
  const nowMs = Date.now();
  const thresholdMs = 48 * 60 * 60 * 1000;
  let sentCount = 0;

  for (let i = 1; i < ordersData.length; i++) {
    const r = ordersData[i];
    const oid = String(r[0] || '').trim();
    if (!oid) continue;
    if (String(r[11] || '') !== 'รอชำระเงิน') continue;
    const uid = String(r[22] || '').trim();
    if (!uid) continue;

    let tsMs = 0;
    try { tsMs = r[1] instanceof Date ? r[1].getTime() : new Date(r[1]).getTime(); } catch (e) {}
    if (!tsMs || isNaN(tsMs) || (nowMs - tsMs) < thresholdMs) continue;

    const propKey = 'nudge_48h_' + oid;
    if (props.getProperty(propKey)) continue;

    const hours = Math.floor((nowMs - tsMs) / 3600000);
    const flex = buildPaymentNudgeFlex_(settings, r, hours, appUrl);
    try {
      if (sendLineFlex_(token, uid, '⏳ แจ้งเตือนชำระเงินใบจอง ' + oid, flex)) {
        props.setProperty(propKey, String(nowMs));
        sentCount++;
      }
    } catch (e) {}
  }
  return { count: sentCount };
}


function testSendPaymentNudgeToAdmin(passcode) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const settings = getSettingsMap_();
  const token = String(settings.line_channel_token || '').trim();
  const targetId = String(settings.line_target_id || '').trim();
  if (!token || !targetId) {
    return { success: false, message: 'ยังไม่ได้ตั้งค่า LINE Channel Access Token หรือ LINE Target ID ในตั้งค่า' };
  }
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (e) {}

  const sampleRow = [];
  sampleRow[0] = 'TBN27-TEST';
  sampleRow[2] = 'ตัวอย่าง ผู้สั่งจอง';
  sampleRow[8] = 'เสื้อ TO BE NUMBER ONE (ขาว/M) x2';
  sampleRow[10] = 500;

  const flex = buildPaymentNudgeFlex_(settings, sampleRow, 48, appUrl);
  const ok = sendLineFlex_(token, targetId, '🧪 [ตัวอย่าง] แจ้งเตือนชำระเงินใบจอง TBN27-TEST', flex);
  return ok
    ? { success: true, message: 'ส่งการ์ดตัวอย่างเข้า LINE แอดมินเรียบร้อยแล้ว' }
    : { success: false, message: 'ส่งไม่สำเร็จ กรุณาตรวจสอบ LINE Token และ Target ID' };
}


/**
 * ==========================================
 * CASH DEPOSIT LOG (บันทึกใบนำฝากเงินสดเข้าธนาคาร)
 * ==========================================
 */
function getCashDepositsList_() {
  const settings = getSettingsMap_();
  try {
    const arr = JSON.parse(settings.cash_deposits || '[]');
    return Array.isArray(arr) ? arr : [];
  } catch (e) {
    return [];
  }
}

function saveCashDepositsList_(arr) {
  const ss = getSpreadsheet_();
  const sheet = ss.getSheetByName(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  const jsonStr = JSON.stringify(arr || []);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === 'cash_deposits') {
      sheet.getRange(i + 1, 2).setValue(jsonStr);
      return;
    }
  }
  sheet.appendRow(['cash_deposits', jsonStr, 'ประวัติการนำฝากเงินสดหน้างานเข้าธนาคาร (JSON)']);
}

function addCashDeposit(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const amount = Number(payload.amount) || 0;
  if (amount <= 0) {
    return { success: false, message: 'กรุณาระบุจำนวนเงินที่นำฝากให้ถูกต้อง' };
  }
  let slipUrl = '';
  if (payload.slipBase64) {
    slipUrl = saveAssetToDrive_(payload.slipBase64, payload.slipMimeType || 'image/jpeg', 'CASH_DEPOSIT');
  }
  const list = getCashDepositsList_();
  list.unshift({
    id: 'DEP_' + Date.now(),
    date: String(payload.date || Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd')).trim(),
    amount: amount,
    bankNote: String(payload.bankNote || '').trim(),
    slipUrl: slipUrl,
    by: idInfo.name || 'แอดมิน'
  });
  saveCashDepositsList_(list);
  return { success: true, cashDeposits: list, message: 'บันทึกใบนำฝากเงินสดเรียบร้อยแล้ว' };
}

function deleteCashDeposit(payload) {
  ensureSheetsExist_();
  const idInfo = resolveAdminIdentity_(payload.passcode);
  if (!idInfo.valid || !idInfo.isSuperAdmin) {
    return { success: false, message: 'เฉพาะผู้ดูแลระบบส่วนกลางเท่านั้น' };
  }
  const targetId = String(payload.id || '').trim();
  const list = getCashDepositsList_().filter(x => String(x.id) !== targetId);
  saveCashDepositsList_(list);
  return { success: true, cashDeposits: list, message: 'ลบรายการนำฝากเรียบร้อยแล้ว' };
}
