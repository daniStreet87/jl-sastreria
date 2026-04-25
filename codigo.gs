/*******************************************
 * Code.gs - Versión Corregida y Funcional
 *******************************************/

/* -------------------- 1) Inicio / helpers base -------------------- */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Sastrería')
    .addItem('Abrir panel', 'showSidebar')
    .addToUi();
}

// ----- CORRECCIÓN #1: Usar showSidebar para el nuevo diseño -----
function showSidebar() {
  var html = HtmlService.createHtmlOutputFromFile('sidebar')
    .setTitle('JL Sastrería - Panel de Control')
    .setWidth(3000)
    .setHeight(1000)
 SpreadsheetApp.getUi().showModalDialog(html, 'Sastrería - Panel');
}

function getSS() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

/* -------------------- 2) Asegurar hojas y utilidades -------------------- */
// (Esta sección no necesita cambios, se mantiene igual)
function ensureSheets() {
  var ss = getSS();
  var sheets = {};
  var sheetNames = ['Receipts', 'Receipt_Items', 'Movimientos'];
  
  sheetNames.forEach(function(name) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) {
      sheet = ss.insertSheet(name);
      if (name === 'Receipts') {
        sheet.appendRow(['code', 'cliente', 'telefono', 'order_date', 'delivery_datetime', 'garment_count', 'total', 'paid', 'balance', 'notes', 'created_at']);
      } else if (name === 'Receipt_Items') {
        sheet.appendRow(['code', 'line_number', 'description', 'price', 'created_at']);
      } else if (name === 'Movimientos') {
        sheet.appendRow(['date', 'type', 'amount', 'receipt_code', 'description', 'category', 'created_at']);
      }
    }
    sheets[name.toLowerCase().replace(/_(\w)/g, (m, c) => c.toUpperCase())] = sheet;
  });
  
  return sheets;
}

function normalizeMoney(value) {
  if (value === null || value === undefined) return 0;
  var v = String(value).trim();
  v = v.replace(/[^\d,.\-]/g, '');
  if (v.indexOf(',') > -1 && v.indexOf('.') > -1) {
    if (v.lastIndexOf(',') > v.lastIndexOf('.')) v = v.replace(/\./g, '').replace(',', '.');
    else v = v.replace(/,/g, '');
  } else if (v.indexOf(',') > -1) {
    v = v.replace(',', '.');
  }
  var n = parseFloat(v);
  return isNaN(n) ? 0 : n;
}

function generarSiguienteCodigo() {
  var cache = CacheService.getScriptCache();
  var lastCode = cache.get('lastReceiptCode');
  if (lastCode) {
    var n = (parseInt(lastCode.replace(/^0+/, ''), 10) || 0) + 1;
    var newCode = Utilities.formatString('%04d', n);
    cache.put('lastReceiptCode', newCode, 21600);
    return newCode;
  }
  
  var receipts = ensureSheets().receipts;
  var lastRow = receipts.getLastRow();
  var finalCode = '0001';
  if (lastRow > 1) {
    var lastCodeValue = String(receipts.getRange(lastRow, 1).getValue() || '');
    var n = (parseInt(lastCodeValue.replace(/^0+/, ''), 10) || 0) + 1;
    finalCode = Utilities.formatString('%04d', n);
  }
  cache.put('lastReceiptCode', finalCode, 21600);
  return finalCode;
}

/* -------------------- 3) Funciones principales (CRUD) -------------------- */
// (Esta sección no necesita cambios, se mantiene igual)
function saveReceiptFromSidebar(data) {
  try {
    const shs = ensureSheets();
    const receipts = shs.receipts;
    const items = shs.receiptItems;

    const cliente = (data && data.cliente || '').toString().trim();
    if (!cliente) throw new Error('El campo "Cliente" es obligatorio.');

    const telefono = (data && data.telefono || '').toString().trim();
    const order_date_raw = (data && data.order_date) ? data.order_date : new Date();
    const order_date = (order_date_raw === '' ? new Date() : new Date(order_date_raw));
    const delivery = (data && data.delivery || '').toString().trim();
    const garment_count = parseInt((data && data.garment_count) || 0, 10) || 0;
    const paid = normalizeMoney((data && data.paid) || 0);

    const notes = (data && data.notes || '').toString().trim();

    let lineItems = Array.isArray(data.items) ? data.items : [];
    lineItems = lineItems.map((it, idx) => {
      const desc = (it && it.description || '').toString().trim();
      const price = normalizeMoney(it && it.price);
      return { description: desc, price: price, idx: idx + 1 };
    }).filter(it => it.description !== '' || it.price !== 0);

    if (lineItems.length === 0) {
      throw new Error('Añade al menos una línea de trabajo con descripción y/o precio.');
    }

    const total = Number(lineItems.reduce((acc, it) => acc + (Number(it.price) || 0), 0).toFixed(2));
    const balance = Number((total - paid).toFixed(2));
    const code = generarSiguienteCodigo();
    const now = new Date();

    receipts.appendRow([
      code, cliente, telefono, order_date, delivery, garment_count, total, paid, balance, notes, now
    ]);

    const rows = lineItems.map((it, i) => [code, i + 1, it.description, it.price, now]);
    if (rows.length) items.getRange(items.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);

    if (Number(paid) > 0) {
      recordMovement(Number(paid), 'ingreso', code, 'Abono al crear recibo ' + code, 'abono');
    }

    return { ok: true, code, total, balance, paid };
  } catch (err) {
    throw err;
  }
}
function fetchReceipts(params) {
  try {
    var ss = getSS();
    var sheet = ss.getSheetByName('Receipts');
    if (!sheet) return [];
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return [];

    var rows = data.slice(1);
    var q = (params && params.q) ? String(params.q).toLowerCase().trim() : '';
    var start = (params && params.startDate) ? new Date(params.startDate + 'T00:00:00') : null;
    var end = (params && params.endDate) ? new Date(params.endDate + 'T23:59:59') : null;

    var out = [];
    for (var i = 0; i < rows.length; i++) {
      var r = rows[i];
      var order_date_raw = r[3];
      var order_date = (order_date_raw instanceof Date) ? Utilities.formatDate(order_date_raw, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(order_date_raw || '');
      
      var item = {
        code: String(r[0] || ''),
        cliente: String(r[1] || ''),
        telefono: String(r[2] || ''),
        order_date: order_date,
        delivery: String(r[4] || ''),
        garment_count: Number(r[5] || 0),
        total: Number(r[6] || 0),
        paid: Number(r[7] || 0),
        balance: Number(r[8] || 0),
        notes: String(r[9] || ''),
        created_at: (r[10] instanceof Date) ? Utilities.formatDate(r[10], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[10] || '')
      };

      if (q && (item.code + ' ' + item.cliente + ' ' + item.telefono).toLowerCase().indexOf(q) === -1) {
        continue;
      }

      if ((start || end) && item.order_date) {
        var od = new Date(item.order_date + 'T00:00:00');
        if (start && od < start) continue;
        if (end && od > end) continue;
      }
      out.push(item);
    }
    return out.sort((a,b) => b.code.localeCompare(a.code)); // Ordenar por código descendente
  } catch (err) {
    Logger.log('fetchReceipts ERROR: ' + err.message);
    return [];
  }
}
function fetchReceiptDetails(code) {
  var ss = getSS();
  var rSh = ss.getSheetByName('Receipts');
  var itSh = ss.getSheetByName('Receipt_Items');
  if (!rSh) throw new Error('Hoja "Receipts" no encontrada.');

  var rData = rSh.getDataRange().getValues();
  if (rData.length < 2) throw new Error('No hay recibos.');

  var rec = null;
  for (var i = 1; i < rData.length; i++) {
    if (String(rData[i][0]) === String(code)) {
      var r = rData[i];
      rec = {
        code: r[0],
        cliente: r[1],
        telefono: r[2],
        order_date: (r[3] instanceof Date) ? Utilities.formatDate(r[3], Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(r[3] || ''),
        delivery: r[4],
        garment_count: r[5],
        total: r[6],
        paid: r[7],
        balance: r[8],
        notes: r[9],
        created_at: (r[10] instanceof Date) ? Utilities.formatDate(r[10], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss') : String(r[10] || '')
      };
      break;
    }
  }
  if (!rec) throw new Error('Recibo no encontrado: ' + code);

  rec.items = [];
  if (itSh) {
    var itemsData = itSh.getDataRange().getValues();
    for (var j = 1; j < itemsData.length; j++) {
      if (String(itemsData[j][0]) === String(code)) {
        rec.items.push({
          line_number: itemsData[j][1],
          description: itemsData[j][2],
          price: itemsData[j][3]
        });
      }
    }
  }
  return rec;
}
function updateReceiptFull(data) {
  var ss = getSS();
  var receiptsSheet = ss.getSheetByName('Receipts');
  var itemsSheet = ss.getSheetByName('Receipt_Items');
  if (!receiptsSheet) throw new Error('Hoja "Receipts" no encontrada.');

  var rData = receiptsSheet.getDataRange().getValues();
  var rowIndex = -1;
  for (var i = 1; i < rData.length; i++) {
    if (String(rData[i][0]) === String(data.code)) { rowIndex = i + 1; break; }
  }
  if (rowIndex === -1) throw new Error('Recibo no encontrado: ' + data.code);

  var items = Array.isArray(data.items) ? data.items : [];
  var total = Number(items.reduce((acc, it) => acc + Number(it.price || 0), 0).toFixed(2));
  var paid = normalizeMoney(data.paid || 0);
  var balance = Number((total - paid).toFixed(2));

  receiptsSheet.getRange(rowIndex, 2, 1, 9).setValues([[
    data.cliente || '',
    data.telefono || '',
    new Date(data.order_date),
    data.delivery || '',
    Number(data.garment_count || 0),
    total,
    paid,
    balance,
    data.notes || ''
  ]]);

  if (itemsSheet) {
    var itData = itemsSheet.getDataRange().getValues();
    var rowsToDelete = [];
    for (var r = itData.length - 1; r >= 1; r--) {
        if (String(itData[r][0]) === String(data.code)) {
            rowsToDelete.push(r + 1);
        }
    }
    rowsToDelete.forEach(rowNum => itemsSheet.deleteRow(rowNum));

    if (items.length > 0) {
      var now = new Date();
      var rows = items.map(function(it, idx) { return [data.code, idx + 1, it.description || '', Number(it.price || 0), now]; });
      itemsSheet.getRange(itemsSheet.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
    }
  }

  return { ok: true, code: data.code, total: total, balance: balance };
}
function deleteReceipt(code) {
  var ss = getSS();
  var receiptsSheet = ss.getSheetByName('Receipts');
  var itemsSheet = ss.getSheetByName('Receipt_Items');
  var movementsSheet = ss.getSheetByName('Movimientos');
  if (!receiptsSheet || !movementsSheet) throw new Error('Hojas necesarias no encontradas.');
  
  // Eliminar movimientos asociados
  var mData = movementsSheet.getDataRange().getValues();
  for (var j = mData.length - 1; j >= 1; j--) {
    if (String(mData[j][3]) === String(code)) {
      movementsSheet.deleteRow(j + 1);
    }
  }
  
  // Eliminar recibo
  var rData = receiptsSheet.getDataRange().getValues();
  for (var i = rData.length - 1; i >= 1; i--) {
    if (String(rData[i][0]) === String(code)) { receiptsSheet.deleteRow(i + 1); break; }
  }

  // Eliminar ítems del recibo
  if (itemsSheet) {
    var itData = itemsSheet.getDataRange().getValues();
    for (var k = itData.length - 1; k >= 1; k--) {
      if (String(itData[k][0]) === String(code)) { itemsSheet.deleteRow(k + 1); }
    }
  }
  
  return { ok: true };
}

/* -------------------- 4) PDF y helpers adicionales -------------------- */

// ----- CORRECCIÓN #2: AÑADIR esta función completa -----
// AGREGA esta nueva función completa en tu archivo code.gs

function generatePublicPdfLink(receiptCode) {
  try {
    // 1. Generamos el PDF y lo guardamos en la carpeta "Recibos".
    var pdfFile = generateReceiptPdf(receiptCode);
    
    // 2. Le damos permisos para que cualquiera con el enlace pueda verlo.
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // 3. Forzamos a Drive a aplicar los cambios para evitar el error 404.
    DriveApp.getApp().flush();
    
    // 4. Construimos la URL de acceso directo CORRECTA.
    var publicUrl = 'https://drive.google.com/uc?export=view&id=' + pdfFile.getId();
    
    // 5. Devolvemos el resultado.
    return { ok: true, url: publicUrl };

  } catch (err) {
    Logger.log('generatePublicPdfLink ERROR: ' + err.message);
    return { ok: false, err: err.message };
  }
}
function getReceiptsFolder() {
  const folderName = "Recibos";
  const folders = DriveApp.getFoldersByName(folderName);
  
  if (folders.hasNext()) {
    // Si la carpeta ya existe, la usamos
    return folders.next();
  } else {
    // Si no existe, la creamos en la raíz de tu Drive
    return DriveApp.createFolder(folderName);
  }
}
// Esta es la función para crear el PDF, ahora devuelve el archivo
function generateReceiptPdf(receiptCode) {
  try {
    // --- IMPORTANTE: Asegúrate de que este ID sea el correcto ---
    var TEMPLATE_ID = '1fgr7urX0Uw5uB6ECb1cIW0aMbn1hOHupNXi4CSdki5w';
    // -----------------------------------------------------------------

    // ----> CORRECCIÓN: Obtenemos la carpeta donde guardaremos todo <----
    var receiptsFolder = getReceiptsFolder();

    var receiptData = fetchReceiptDetails(receiptCode);
    if (!receiptData) throw new Error('No se encontraron los datos del recibo: ' + receiptCode);

    var docName = 'Recibo ' + receiptCode + ' - ' + receiptData.cliente;
    
    // Hacemos la copia de la plantilla DENTRO de la carpeta "Recibos"
    var tempDocFile = DriveApp.getFileById(TEMPLATE_ID).makeCopy(docName, receiptsFolder);
    var tempDoc = DocumentApp.openById(tempDocFile.getId());
    var body = tempDoc.getBody();

    // (El resto del código que reemplaza el texto se mantiene igual)
    body.replaceText('{{codigo}}', receiptData.code);
    body.replaceText('{{cliente}}', receiptData.cliente);
    body.replaceText('{{telefono}}', receiptData.telefono || 'N/A');
    body.replaceText('{{fecha_pedido}}', receiptData.order_date);
    body.replaceText('{{fecha_entrega}}', receiptData.delivery);
    body.replaceText('{{total}}', '$' + Number(receiptData.total).toLocaleString('es-CO'));
    body.replaceText('{{pagado}}', '$' + Number(receiptData.paid).toLocaleString('es-CO'));
    body.replaceText('{{saldo}}', '$' + Number(receiptData.balance).toLocaleString('es-CO'));

    var items = receiptData.items || [];
    var tableData = [['#', 'Descripción', 'Precio']];
    items.forEach(function(item, index) {
      tableData.push([index + 1, item.description, '$' + Number(item.price).toLocaleString('es-CO')]);
    });
    
    var rangeElement = body.findText('{{tabla_items}}');
    if (rangeElement) {
      var element = rangeElement.getElement().getParent();
      var childIndex = body.getChildIndex(element);
      body.insertTable(childIndex, tableData).setBorderWidth(0);
      body.replaceText('{{tabla_items}}', '');
    } else {
      body.appendTable(tableData);
    }
    
    tempDoc.saveAndClose();
    var pdfBlob = tempDocFile.getAs('application/pdf');

    // ----> CORRECCIÓN: Creamos el PDF final DENTRO de la misma carpeta <----
    var finalPdfFile = receiptsFolder.createFile(pdfBlob).setName(docName + '.pdf');
    
    // Eliminamos la copia temporal del Doc que ya no necesitamos
    tempDocFile.setTrashed(true);
    
    return finalPdfFile; // Devolvemos el objeto archivo

  } catch (err) {
    Logger.log('generateReceiptPdf ERROR: ' + err.message);
    throw err;
  }
}
// AGREGA esta nueva función completa en tu archivo code.gs

function generatePublicPdfLink(receiptCode) {
  try {
    // Primero, generamos el PDF usando la función que ya teníamos
    var pdfFile = generateReceiptPdf(receiptCode); // Reutilizamos la lógica de creación
    
    // Hacemos el archivo públicamente visible
    pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    // Obtenemos la URL pública para compartir
    // Usamos un formato de link directo para la descarga/visualización
    var publicUrl = 'https://drive.google.com/drive/u/0/folders/1CBwNKZwGF-MpU62xJxDDjg9uqzrW3DIY' + pdfFile.getId();
    
    return { ok: true, url: publicUrl };

  } catch (err) {
    Logger.log('generatePublicPdfLink ERROR: ' + err.message);
    return { ok: false, err: err.message };
  }
}
/* -------------------- 5) Movimientos (ingresos/gastos) -------------------- */
// (Esta sección no necesita cambios, se mantiene igual)
function recordMovement(amount, type, receiptCode, description, category) {
  var sh = ensureSheets().movimientos;
  var now = new Date();
  var row = [now, String(type || ''), Number(amount || 0), String(receiptCode || ''), String(description || ''), String(category || ''), now];
  sh.appendRow(row);
  return { ok: true, date: now, amount: Number(amount || 0) };
}

function markReceiptAsPaidServer(codeIn) {
  var ss = getSS();
  var receipts = ss.getSheetByName('Receipts');
  if (!receipts) throw new Error('Hoja "Receipts" no encontrada.');
  var code = (codeIn === null || codeIn === undefined) ? '' : String(codeIn).trim();
  var data = receipts.getDataRange().getValues();
  var foundRow = -1;
  for (var i = 1; i < data.length; i++) {
    var c = String(data[i][0] || '');
    if (c === code || c.replace(/^0+/, '') === code.replace(/^0+/, '')) { foundRow = i + 1; break; }
  }
  if (foundRow === -1) throw new Error('Recibo no encontrado: ' + code);

  var total = Number(receipts.getRange(foundRow, 7).getValue() || 0);
  var paid = Number(receipts.getRange(foundRow, 8).getValue() || 0);
  var balance = Number((total - paid).toFixed(2));
  if (balance <= 0) throw new Error('El recibo ya está pagado.');

  var newPaid = Number((paid + balance).toFixed(2));
  receipts.getRange(foundRow, 8).setValue(newPaid);
  receipts.getRange(foundRow, 9).setValue(0);

  recordMovement(balance, 'ingreso', code, 'Pago restante - marcado como pagado', 'pago_final');

  return { ok: true, code: code, amount: balance, newPaid: newPaid, message: 'Recibo marcado como pagado. Se registró ingreso: ' + balance };
}

function rollbackPaymentServer(codeIn) {
  var ss = getSS();
  var receipts = ss.getSheetByName('Receipts');
  var movements = ensureSheets().movimientos;
  if (!receipts || !movements) throw new Error('Hojas necesarias no encontradas.');
  var code = (codeIn === null || codeIn === undefined) ? '' : String(codeIn).trim();
  var mData = movements.getDataRange().getValues();
  var foundIndex = -1;
  var foundAmount = 0;
  for (var i = mData.length - 1; i >= 1; i--) {
    var rCode = String(mData[i][3] || '');
    var category = String(mData[i][5] || '').toLowerCase();
    var type = String(mData[i][1] || '').toLowerCase();
    if (rCode.replace(/^0+/, '') === code.replace(/^0+/, '') && type === 'ingreso' && category === 'pago_final') {
      foundIndex = i + 1;
      foundAmount = Number(mData[i][2] || 0);
      break;
    }
  }
  if (foundIndex === -1) throw new Error('No se encontró ningún pago final para revertir en este recibo.');

  var rData = receipts.getDataRange().getValues();
  var rRow = -1;
  for (var j = 1; j < rData.length; j++) {
    var c = String(rData[j][0] || '');
    if (c.replace(/^0+/, '') === code.replace(/^0+/, '')) { rRow = j + 1; break; }
  }
  if (rRow === -1) throw new Error('Recibo no encontrado al actualizar tras rollback.');

  var oldPaid = Number(receipts.getRange(rRow, 8).getValue() || 0);
  var newPaid = Number((oldPaid - foundAmount).toFixed(2));
  if (newPaid < 0) newPaid = 0;
  var total = Number(receipts.getRange(rRow, 7).getValue() || 0);
  var newBalance = Number((total - newPaid).toFixed(2));

  receipts.getRange(rRow, 8).setValue(newPaid);
  receipts.getRange(rRow, 9).setValue(newBalance);

  movements.deleteRow(foundIndex);

  return { ok: true, code: code, refundedAmount: foundAmount, newPaid: newPaid, newBalance: newBalance, message: 'Pago revertido: ' + foundAmount };
}

/* -------------------- 6) Reportes y utilidades -------------------- */
// (Esta sección no necesita cambios, se mantiene igual)
function getDailySummary(startStr, endStr) {
  var sh = ensureSheets().movimientos;
  var data = sh.getDataRange().getValues();
  if (!data || data.length < 2) return [];

  var start = startStr ? new Date(startStr + 'T00:00:00') : null;
  var end = endStr ? new Date(endStr + 'T23:59:59') : null;
  
  var map = {};
  for (var i = 1; i < data.length; i++) {
    var row = data[i];
    var createdAt = row[6];
    
    if (!(createdAt instanceof Date)) continue;

    if (start && createdAt.getTime() < start.getTime()) continue;
    if (end && createdAt.getTime() > end.getTime()) continue;
    
    var key = Utilities.formatDate(createdAt, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    var type = String(row[1] || '').toLowerCase();
    var amt = Number(row[2] || 0);
    
    if (!map[key]) {
      map[key] = { ingresos: 0, gastos: 0, gastoDescriptions: [] };
    }
    
    if (type === 'ingreso') {
      map[key].ingresos += amt;
    } else if (type === 'gasto') {
      map[key].gastos += amt;
      map[key].gastoDescriptions.push({ description: String(row[4] || ''), amount: amt });
    }
  }
  
  var out = [];
  for (var k in map) {
    out.push({ 
      date: k, 
      total_ingresos: Number(map[k].ingresos.toFixed(2)), 
      total_gastos: Number(map[k].gastos.toFixed(2)),
      gasto_details: map[k].gastoDescriptions
    });
  }
  out.sort(function(a, b) { return a.date < b.date ? -1 : 1; });
  return out;
}

function getUniqueMovementDates() {
  var sh = ensureSheets().movimientos;
  var data = sh.getDataRange().getValues();
  if (data.length < 2) return [];

  var dates = new Set();
  for (var i = 1; i < data.length; i++) {
    var createdAt = data[i][6];
    if (createdAt && createdAt instanceof Date) {
      dates.add(Utilities.formatDate(createdAt, Session.getScriptTimeZone(), 'yyyy-MM-dd'));
    }
  }
  return Array.from(dates).sort().reverse();
}

function getFinancialReport() {
  const sh = ensureSheets().movimientos;
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return {daily: [], monthly: [], yearly: [], pending: [], paid: []};
  
  const dailyData = {};
  const monthlyData = {};
  const yearlyData = {};
  
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const date = new Date(row[0]);
    if (!(date instanceof Date) || isNaN(date.getTime())) continue;

    const type = String(row[1] || '').toLowerCase();
    const amount = Number(row[2] || 0);
    
    if (amount === 0) continue;

    const dayKey = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const monthKey = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy-MM');
    const yearKey = Utilities.formatDate(date, Session.getScriptTimeZone(), 'yyyy');
    
    if (!dailyData[dayKey]) dailyData[dayKey] = {ingresos: 0, gastos: 0};
    if (type === 'ingreso') dailyData[dayKey].ingresos += amount;
    else if (type === 'gasto') dailyData[dayKey].gastos += amount;

    if (!monthlyData[monthKey]) monthlyData[monthKey] = {ingresos: 0, gastos: 0};
    if (type === 'ingreso') monthlyData[monthKey].ingresos += amount;
    else if (type === 'gasto') monthlyData[monthKey].gastos += amount;
    
    if (!yearlyData[yearKey]) yearlyData[yearKey] = {ingresos: 0, gastos: 0};
    if (type === 'ingreso') yearlyData[yearKey].ingresos += amount;
    else if (type === 'gasto') yearlyData[yearKey].gastos += amount;
  }
  
  const daily = Object.keys(dailyData).map(d => ({ date: d, ...dailyData[d] })).sort((a,b) => a.date.localeCompare(b.date));
  const monthly = Object.keys(monthlyData).map(m => ({ date: m, ...monthlyData[m] })).sort((a,b) => a.date.localeCompare(b.date));
  const yearly = Object.keys(yearlyData).map(y => ({ date: y, ...yearlyData[y] })).sort((a,b) => a.date.localeCompare(b.date));
  
  const receiptsSheet = ensureSheets().receipts;
  const receiptsData = receiptsSheet.getDataRange().getValues();
  const pendingReceipts = [];
  const paidReceipts = [];
  
  for (let i = 1; i < receiptsData.length; i++) {
    const r = receiptsData[i];
    const rec = {
      code: r[0],
      cliente: r[1],
      total: Number(r[6] || 0),
      paid: Number(r[7] || 0),
      balance: Number(r[8] || 0)
    };
    if (rec.balance > 0) pendingReceipts.push(rec);
    else paidReceipts.push(rec);
  }
  
  return { daily, monthly, yearly, pending: pendingReceipts, paid: paidReceipts };
}

/* -------------------- 7) Wrappers cliente (evitan colisiones) -------------------- */
// (Esta sección no necesita cambios, se mantiene igual)
function fetchReceiptsClient(params) {
  try { return fetchReceipts(params); } catch (e) { Logger.log('fetchReceiptsClient error: ' + e); return []; }
}
function fetchReceiptDetailsClient(code) {
  try { return fetchReceiptDetails(code); } catch (e) { throw e; }
}
function saveReceiptFromSidebarClient(data) {
  try { return saveReceiptFromSidebar(data); } catch (e) { throw e; }
}
function updateReceiptFullClient(data) {
  try { return updateReceiptFull(data); } catch (e) { throw e; }
}
function deleteReceiptClient(code) {
  try { return deleteReceipt(code); } catch (e) { throw e; }
}
function recordMovementClient(amount, type, receiptCode, description, category) {
  try { return recordMovement(amount, type, receiptCode, description, category); } catch (e) { throw e; }
}
function getDailySummaryClient(startStr, endStr) {
  try { return getDailySummary(startStr, endStr); } catch (e) { Logger.log('getDailySummaryClient error: ' + e); return []; }
}
function getUniqueMovementDatesClient() {
  try { return getUniqueMovementDates(); } catch (e) { Logger.log('getUniqueMovementDatesClient error: ' + e); return []; }
}
function markReceiptAsPaidClient(code) {
  try { return markReceiptAsPaidServer(code); } catch (e) { return { ok: false, err: String(e.message || e) }; }
}
function rollbackPaymentClient(code) {
  try { return rollbackPaymentServer(code); } catch (e) { return { ok: false, err: String(e.message || e) }; }
}
function getFinancialReportClient() {
  try { return getFinancialReport(); } catch (e) { Logger.log('getFinancialReportClient error: ' + e); return {daily: [], monthly: [], yearly: [], pending: [], paid: []}; }
}
