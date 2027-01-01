/** DOZ CHOP: Google Forms response sheet -> Orders tab. No WhatsApp or publishing. */
const DOZ_CONFIG = { responseSheetName: 'Form_Responses', ordersSheetName: 'Orders', headerRow: 1 };

function onFormSubmit(e) {
  if (!e || !e.range) throw new Error('Run from an installed spreadsheet form-submit trigger.');
  const ss = e.source || SpreadsheetApp.getActiveSpreadsheet();
  const source = e.range.getSheet();
  if (source.getName() !== DOZ_CONFIG.responseSheetName) return;
  const rowNumber = e.range.getRow();
  if (rowNumber <= DOZ_CONFIG.headerRow) return;
  const lastCol = source.getLastColumn();
  const headers = source.getRange(DOZ_CONFIG.headerRow, 1, 1, lastCol).getDisplayValues()[0];
  const values = source.getRange(rowNumber, 1, 1, lastCol).getDisplayValues()[0];
  const record = {};
  headers.forEach((h, i) => { if (String(h).trim()) record[String(h).trim()] = values[i]; });
  const orders = getOrCreateOrdersSheet_(ss);
  const sourceKey = source.getSheetId() + ':' + rowNumber;
  const existing = orders.getLastRow() > 1 ? orders.getRange(2, 1, orders.getLastRow() - 1, 1).getDisplayValues().flat() : [];
  if (existing.includes(sourceKey)) return;
  const timestamp = pick_(record, ['Timestamp', 'Horodateur', 'الطابع الزمني', 'تاريخ الطلب']);
  const name = pick_(record, ['Full name', 'Name', 'الاسم الكامل', 'الاسم']);
  const phone = pick_(record, ['Phone', 'WhatsApp', 'رقم الهاتف', 'الهاتف']);
  const city = pick_(record, ['City', 'المدينة']);
  const address = pick_(record, ['Address', 'العنوان']);
  const product = pick_(record, ['Product', 'المنتج']);
  const quantity = pick_(record, ['Quantity', 'Qty', 'الكمية']);
  const packageValue = pick_(record, ['Commercial package', 'Package', 'الباقة التجارية', 'الباقة']);
  const notes = pick_(record, ['Notes', 'ملاحظات']);
  const orderId = 'DZ-' + Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyyMMdd') + '-' + String(rowNumber).padStart(4, '0');
  orders.appendRow([sourceKey, orderId, timestamp, name, phone, city, address, product, quantity, packageValue, '', '', 'جديد', notes, JSON.stringify(record)]);
}

function getOrCreateOrdersSheet_(ss) {
  let sheet = ss.getSheetByName(DOZ_CONFIG.ordersSheetName);
  if (!sheet) sheet = ss.insertSheet(DOZ_CONFIG.ordersSheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(['Source_Key','Order_ID','Submitted_At','Customer_Name','Phone','City','Address','Product','Quantity','Package','Unit_Price_DH','Delivery_Fee_DH','Status','Notes','Raw_Response_JSON']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function pick_(record, candidates) {
  const keys = Object.keys(record);
  for (const candidate of candidates) {
    const exact = keys.find(k => k.trim().toLowerCase() === candidate.toLowerCase());
    if (exact) return record[exact];
  }
  const partial = keys.find(k => candidates.some(c => k.toLowerCase().includes(c.toLowerCase())));
  return partial ? record[partial] : '';
}

function installDozChopTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(DOZ_CONFIG.responseSheetName)) throw new Error('Response tab not found: ' + DOZ_CONFIG.responseSheetName);
  const exists = ScriptApp.getProjectTriggers().some(t => t.getHandlerFunction() === 'onFormSubmit' && t.getEventType() === ScriptApp.EventType.ON_FORM_SUBMIT);
  if (!exists) ScriptApp.newTrigger('onFormSubmit').forSpreadsheet(ss).onFormSubmit().create();
}