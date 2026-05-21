/**
 * Fungsi utama untuk melayani Web App
 */
function doGet() {
  return HtmlService.createTemplateFromFile('index')
    .evaluate()
    .setTitle('Aluminium Management System')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Fungsi pembantu untuk menyisipkan file HTML lain
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Mendapatkan data dari Sheet
 */
function getData(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];
  
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  const headers = data.shift();
  return data.map(row => {
    const obj = {};
    headers.forEach((header, i) => { obj[header] = row[i]; });
    return obj;
  });
}

/**
 * Menyimpan data ke Sheet
 */
function saveData(sheetName, obj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(sheetName);
  
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.appendRow(Object.keys(obj));
  }
  
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const newRow = headers.map(header => {
    return obj[header] !== undefined ? obj[header] : "";
  });
  
  sheet.appendRow(newRow);
  return { success: true };
}

/**
 * PROSES TRANSAKSI PEMBELIAN
 * Mengupdate header, detail (termasuk warehouse_code), stok, dan average cost berdasarkan ID
 */
function processPurchase(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const itemSheet = ss.getSheetByName('mst_item');
  const hdrSheet = ss.getSheetByName('tr_purchase_hdr') || ss.insertSheet('tr_purchase_hdr');
  const dtlSheet = ss.getSheetByName('tr_purchase_dtl') || ss.insertSheet('tr_purchase_dtl');

  const timestamp = new Date();
  const purchaseId = "PUR-" + timestamp.getTime();

  // 1. Simpan Header (Menggunakan partner_id)
  if (hdrSheet.getLastRow() === 0) {
    hdrSheet.appendRow(['purchase_id', 'date', 'partner_id', 'total_amount']);
  }
  hdrSheet.appendRow([purchaseId, timestamp, payload.partner_id, payload.total_amount]);

  // 2. Simpan Detail & Update Master Item (Menggunakan item_id)
  // Perubahan: Menambahkan warehouse_code setelah purchase_id
  if (dtlSheet.getLastRow() === 0) {
    dtlSheet.appendRow(['purchase_id', 'warehouse_code', 'item_id', 'qty', 'price', 'subtotal']);
  }
  
  const itemData = itemSheet.getDataRange().getValues();
  const itemHeaders = itemData[0];
  
  // Cari index kolom yang dibutuhkan di mst_item
  const idxId = itemHeaders.indexOf('item_id');
  const idxStock = itemHeaders.indexOf('stock_qty');
  const idxValue = itemHeaders.indexOf('stock_value');
  const idxAvg = itemHeaders.indexOf('avg_cost');
  
  payload.items.forEach(line => {
    // Simpan ke detail dengan warehouse_code
    dtlSheet.appendRow([purchaseId, line.warehouse_code, line.item_id, line.qty, line.price, line.subtotal]);
    
    // Update Master Item berdasarkan item_id
    for (let i = 1; i < itemData.length; i++) {
      if (String(itemData[i][idxId]) === String(line.item_id)) {
        let currentStock = Number(itemData[i][idxStock]) || 0;
        let currentValue = Number(itemData[i][idxValue]) || 0;
        
        let newQty = currentStock + Number(line.qty);
        let newValue = currentValue + Number(line.subtotal);
        let newAvg = newQty > 0 ? newValue / newQty : 0;
        
        // Update baris di sheet (i+1 karena index 0 adalah header)
        itemSheet.getRange(i + 1, idxStock + 1).setValue(newQty);
        itemSheet.getRange(i + 1, idxValue + 1).setValue(newValue);
        itemSheet.getRange(i + 1, idxAvg + 1).setValue(newAvg);
        break;
      }
    }
  });

  return { success: true, purchaseId: purchaseId };
}

/**
 * PROSES MATERIAL (ACTIVITY)
 * Menyimpan header dan detail proses produksi/material
 */
function saveProcessMaterial(payload) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hdrSheet = ss.getSheetByName('tr_process_hdr') || ss.insertSheet('tr_process_hdr');
  const dtlSheet = ss.getSheetByName('tr_process_dtl') || ss.insertSheet('tr_process_dtl');

  const timestamp = new Date().getTime();
  const processId = "ACT-" + timestamp;

  // 1. Simpan Header
  const hdrCols = ['process_id', 'process_date', 'process_date_finish', 'warehouse_from', 'warehouse_to', 'partner_id', 'status', 'notes'];
  if (hdrSheet.getLastRow() === 0) hdrSheet.appendRow(hdrCols);
  
  hdrSheet.appendRow([
    processId, 
    payload.process_date, 
    payload.process_date_finish, 
    payload.warehouse_from, 
    payload.warehouse_to, 
    payload.partner_id, 
    'Processed', 
    payload.notes
  ]);

  // 2. Simpan Detail
  const dtlCols = ['process_id', 'process_line', 'item_id', 'qty_before', 'qty_after', 'loss_qty', 'loss_percent', 'stock_value'];
  if (dtlSheet.getLastRow() === 0) dtlSheet.appendRow(dtlCols);

  

  payload.items.forEach((line, index) => {
    dtlSheet.appendRow([
      processId,
      index + 1,
      line.item_id,
      line.qty_before,
      line.qty_after,
      line.loss_qty,
      line.loss_percent,
      line.stock_value,
    ]);
  });

  return { success: true, processId: processId };
}

/**
 * GENERATE FINISHED GOODS (FG)
 */
function generateFG(processId) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const hdrSheet = ss.getSheetByName('tr_process_hdr');
  const dtlSheet = ss.getSheetByName('tr_process_dtl');
  
  // Update Header Status
  const hdrData = hdrSheet.getDataRange().getValues();
  for (let i = 1; i < hdrData.length; i++) {
    if (hdrData[i][0] === processId) {
      hdrSheet.getRange(i + 1, 7).setValue('Completed'); // Kolom Status
      break;
    }
  }
  
 
  
  return { success: true };
}

function getFinishedGoods() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const dtlSheet = ss.getSheetByName('tr_process_dtl');
  const hdrSheet = ss.getSheetByName('tr_process_hdr');
  const itemSheet = ss.getSheetByName('mst_item');
  
  if (!dtlSheet || !hdrSheet) return [];
  
  // Ambil data dalam bentuk teks (getDisplayValues) untuk menghindari masalah objek Date/Number saat filter
  const dtlRows = dtlSheet.getDataRange().getDisplayValues();
  const hdrRows = hdrSheet.getDataRange().getDisplayValues();
  const itemRows = itemSheet ? itemSheet.getDataRange().getDisplayValues() : [];
  
  if (dtlRows.length <= 1 || hdrRows.length <= 1) return [];

  const dtlHeaders = dtlRows.shift().map(h => h.toString().trim().toLowerCase());
  const hdrHeaders = hdrRows.shift().map(h => h.toString().trim().toLowerCase());
  const itemHeaders = itemRows.length > 0 ? itemRows.shift().map(h => h.toString().trim().toLowerCase()) : [];
  
  // Index Detail
  const idxDtlProcId = dtlHeaders.indexOf('process_id');
  const idxDtlItemId = dtlHeaders.indexOf('item_id');
  const idxDtlQtyAfter = dtlHeaders.indexOf('qty_after');
  
  // Index Header
  const idxHdrId = hdrHeaders.indexOf('process_id');
  const idxHdrStatus = hdrHeaders.indexOf('status');
  const idxHdrDateFin = hdrHeaders.indexOf('process_date_finish');
  const idxHdrWhTo = hdrHeaders.indexOf('warehouse_to');

  // Index Item Master
  const idxItemMasterId = itemHeaders.indexOf('item_id');
  const idxItemMasterName = itemHeaders.indexOf('item_name');

  // 1. Ambil list process_id yang statusnya 'Completed'
  const completedProcessIds = hdrRows
    .filter(h => {
      const statusValue = h[idxHdrStatus] ? h[idxHdrStatus].toString().trim().toUpperCase() : "";
      return statusValue === 'COMPLETED';
    })
    .map(h => h[idxHdrId]);

  if (completedProcessIds.length === 0) return [];

  // 2. Filter detail hanya untuk proses yang sudah Completed
  return dtlRows
    .filter(row => completedProcessIds.indexOf(row[idxDtlProcId]) !== -1)
    .map(row => {
      const header = hdrRows.find(h => h[idxHdrId] === row[idxDtlProcId]) || [];
      
      let itemName = "Unknown Item";
      if (itemRows.length > 0 && idxItemMasterId !== -1) {
        const itemObj = itemRows.find(i => i[idxItemMasterId] === row[idxDtlItemId]);
        if (itemObj) itemName = itemObj[idxItemMasterName];
      }

      return {
        item_id: row[idxDtlItemId],
        item_name: itemName,
        process_id: row[idxDtlProcId],
        qty_fg: row[idxDtlQtyAfter],
        finish_date: header[idxHdrDateFin] || "-",
        warehouse: header[idxHdrWhTo] || "-"
      };
    });
}

function getDashboardStats() {
  const items = getData('mst_item');
  let totalStok = 0;
  let totalNilaiStok = 0;
  items.forEach(item => {
    totalStok += Number(item.stock_qty || 0);
    totalNilaiStok += Number(item.stock_value || 0);
  });
  return { totalStok: totalStok, totalNilaiStok: totalNilaiStok };
}