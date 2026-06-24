// =============================================
//  EE Lab Inventory — Code.gs
// =============================================

var INVENTORY_SHEET = "Inventory";
var REQUESTS_SHEET  = "Requests";

// Inventory columns:
// A: Item Name | B: Category | C: Quantity | D: Assigned Icon | E: Item Type | F: Price

// Requests columns:
// A: Name | B: Section | C: Type | D: Timestamp | E: Materials | F: Reason | G: Status

// =============================================
//  Custom Menu
// =============================================
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('⚡ EE Lab Admin')
    .addItem('Open Admin Panel', 'openAdminSidebar')
    .addToUi();
}

function openAdminSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('AdminSidebar')
    .setTitle('EE Lab Admin Panel')
    .setWidth(480);
  SpreadsheetApp.getUi().showSidebar(html);
}

// =============================================
//  doGet — inventory, requests, or status update
// =============================================
function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var action = params.action || 'inventory';

  try {
    // Status update via GET to avoid CORS issues with POST
    if (action === 'updateStatus') {
      var rowNum   = parseInt(params.row, 10);
      var newStatus = params.status || '';
      var result   = updateRequestStatus(rowNum, newStatus);
      return jsonOut(result);
    }

    if (action === 'requests') return jsonOut(getRequestsData());
    return jsonOut(getInventoryData());

  } catch (err) {
    return jsonOut({ error: err.message });
  }
}

// =============================================
//  doPost — new form submissions
// =============================================
function doPost(e) {
  try {
    var p        = e.parameter;
    var name     = p.name     || '';
    var section  = p.section  || '';
    var type     = p.type     || '';
    var item     = p.item     || '';
    var quantity = p.quantity || '1';
    var reason   = p.reason   || '';

    var materials = item + (quantity && quantity !== '1' ? ' (x' + quantity + ')' : '');

    var status;
    if (type === 'Borrow')      status = 'Not Returned';
    else if (type === 'Buy')    status = 'Pending';
    else                        status = 'Acknowledged';

    var now = Utilities.formatDate(new Date(), 'Asia/Manila', 'yyyy-MM-dd HH:mm:ss');

    var ss    = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName(REQUESTS_SHEET);

    if (!sheet) {
      sheet = ss.insertSheet(REQUESTS_SHEET);
      sheet.appendRow(['Name','Course / Year Level / Section',
                       'Type of Transaction','Time of Transaction',
                       'Materials','Reason','Status']);
    }

    // 7 columns: A-G
    sheet.appendRow([name, section, type, now, materials, reason, status]);

    return jsonOut({ success: true });
  } catch (err) {
    return jsonOut({ success: false, error: err.message });
  }
}

// =============================================
//  updateRequestStatus
//  Called from sidebar via google.script.run
//  AND from doGet?action=updateStatus
// =============================================
function updateRequestStatus(rowNumber, newStatus) {
  try {
    var ss       = SpreadsheetApp.getActiveSpreadsheet();
    var reqSheet = ss.getSheetByName(REQUESTS_SHEET);
    var invSheet = ss.getSheetByName(INVENTORY_SHEET);

    if (!reqSheet) throw new Error('Requests sheet not found.');

    var row       = reqSheet.getRange(rowNumber, 1, 1, 7).getValues()[0];
    var type      = row[2]; // C: Type
    var materials = row[4]; // E: Materials

    // Write new status to G
    reqSheet.getRange(rowNumber, 7).setValue(newStatus);

    // --- Auto Inventory Update ---
    if (invSheet) {
      var itemName = materials.replace(/\s*\(x\d+\)\s*$/, '').trim();
      var qtyMatch = materials.match(/\(x(\d+)\)/);
      var qty      = qtyMatch ? parseInt(qtyMatch[1], 10) : 1;

      var invData = invSheet.getDataRange().getValues();
      var invRow  = -1;
      for (var i = 1; i < invData.length; i++) {
        if (String(invData[i][0]).trim().toLowerCase() === itemName.toLowerCase()) {
          invRow = i + 1;
          break;
        }
      }

      if (invRow > 0) {
        var currentQty = Number(invSheet.getRange(invRow, 3).getValue()) || 0;
        if (type === 'Borrow' && newStatus === 'Returned') {
          invSheet.getRange(invRow, 3).setValue(currentQty + qty);
        } else if (type === 'Buy' && newStatus === 'Complete') {
          invSheet.getRange(invRow, 3).setValue(Math.max(0, currentQty - qty));
        }
      }
    }

    return { success: true };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

// =============================================
//  getRequestsData — shared by sidebar + doGet
// =============================================
function getRequestsData() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(REQUESTS_SHEET);
  if (!sheet) return [];

  var rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];

  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    if (!row[0] && !row[2]) continue;
    result.push({
      rowNumber : i + 1,
      name      : row[0] || '',
      section   : row[1] || '',
      type      : row[2] || '',
      timestamp : row[3] ? String(row[3]) : '',
      materials : row[4] || '',
      reason    : row[5] || '',
      status    : row[6] || '',
    });
  }
  return result.reverse();
}

// =============================================
//  getInventoryData
// =============================================
function getInventoryData() {
  var ss    = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(INVENTORY_SHEET);
  if (!sheet) throw new Error('Inventory sheet not found.');

  var rows   = sheet.getDataRange().getValues();
  var result = [];
  for (var i = 1; i < rows.length; i++) {
    var row = rows[i];
    if (!row[0]) continue;
    result.push({
      itemName : row[0] || '',
      category : row[1] || '',
      quantity : Number(row[2]) || 0,
      iconUrl  : String(row[3] || "").trim(),
      itemType : String(row[4] || 'Lendable').trim(),
      price    : (row[5] !== '' && row[5] !== undefined && row[5] !== null)
                   ? Number(row[5]) : null,
    });
  }
  return result;
}

// =============================================
//  Helper
// =============================================
function jsonOut(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
