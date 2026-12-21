var TJ_HEADERS = ['PROD_DATE', 'ARRIVE_DATE', 'LOCATION', 'PO_NUMBER', 'ORDER_TYPE', 'PRODUCT', 'QTY', 'UOM', 'NOTES'];
var TJ_LABEL = '[TRJO]';
var TJ_RECEIPTS = 'Recepciones PO';
var TJ_CONSOLIDATED = 'Concentrado PO';
var TJ_RECEIPT_HEADERS = ['PO_KEY', 'FECHA_RECEPCION'];
var TJ_CONSOLIDATED_HEADERS = ['FECHA_RECEPCION'].concat(TJ_HEADERS);
var TJ_SPREADSHEET_PROPERTY = 'TJ_SPREADSHEET_ID';
var TJ_PRODUCTS = {
  'HOL SIDE CORN PUDDING': 'Holiday Side Corn Pudding',
  'HOL SIDE VANILLA BEAN WHIPPED SWEET POTATOES': 'Holiday Vanilla Bean Whipped Sweet Potatoes',
  'HOL SIDE VAINILLA BEAN WHIPPED SWEET POTATOES': 'Holiday Vanilla Bean Whipped Sweet Potatoes'
};

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Trader Joe’s')
    .addItem('Importar PO de Gmail', 'importarPedidosTraderJoes')
    .addItem('Activar actualización automática', 'activarActualizacionTraderJoes')
    .addItem('Desactivar actualización automática', 'desactivarActualizacionTraderJoes')
    .addItem('Dar formato a filas existentes', 'formatearPedidosTraderJoes')
    .addToUi();
}

function formatearPedidosTraderJoes() {
  var ui = SpreadsheetApp.getUi();
  var answer = ui.prompt('Formato de pedidos', 'Número de la primera fila que deseas formatear (por ejemplo, 17):', ui.ButtonSet.OK_CANCEL);
  if (answer.getSelectedButton() !== ui.Button.OK) return;
  var input = answer.getResponseText().trim();
  var first = Number(input);
  if (!/^\d+$/.test(input) || !Number.isSafeInteger(first) || first < 4) {
    throw new Error('Introduce un número de fila entero desde la fila 4. Las filas 2 y 3 son las plantillas.');
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otra operación está en curso. Inténtalo nuevamente.');
  try {
    var sheet = tjDatos_(SpreadsheetApp.getActiveSpreadsheet());
    var count = sheet.getLastRow() - first + 1;
    if (count < 1) throw new Error('La fila indicada está después de la última fila con datos.');
    var types = sheet.getRange(first, 5, count, 1).getDisplayValues().map(function(row) { return row[0]; });
    if (!tjFormatRows_(sheet, first, types, true)) {
      throw new Error('Las filas 2 y 3 deben ser pedidos Regular con el formato que quieres copiar.');
    }
    ui.alert('Formato aplicado', 'Se formatearon ' + count + ' filas desde la fila ' + first + '.', ui.ButtonSet.OK);
  } finally {
    lock.releaseLock();
  }
}

function tjDatos_(ss) {
  var sheet = ss.getSheetByName('Datos');
  if (!sheet) throw new Error('No existe la pestaña Datos.');
  var headers = sheet.getRange(1, 1, 1, TJ_HEADERS.length).getDisplayValues()[0];
  if (headers.some(function(value, i) { return value.trim() !== TJ_HEADERS[i]; })) {
    throw new Error('Las primeras nueve columnas de Datos no coinciden con los encabezados esperados.');
  }
  return sheet;
}

function tjFormatRows_(sheet, first, types, preserveNumberFormats) {
  var count = types.length;
  if (!count) return true;
  if (first < 4 || sheet.getRange(2, 5, 2, 1).getDisplayValues().some(function(row) {
    return String(row[0]).trim().toLowerCase() !== 'regular';
  })) return false;
  var target = sheet.getRange(first, 1, count, TJ_HEADERS.length);
  var numberFormats = preserveNumberFormats ? target.getNumberFormats() : null;
  var heights = [sheet.getRowHeight(2), sheet.getRowHeight(3)];
  types.forEach(function(_, i) {
    var row = first + i;
    var template = row % 2 === 0 ? 2 : 3;
    if (row !== template) {
      sheet.getRange(template, 1, 1, TJ_HEADERS.length).copyTo(
        sheet.getRange(row, 1, 1, TJ_HEADERS.length), { formatOnly: true });
    }
    sheet.setRowHeight(row, heights[template - 2]);
  });
  var alignments = ['center', 'center', 'center', 'center', 'center', 'left', 'right', 'left', 'left'];
  target.setBackgrounds(types.map(function(type, i) {
    var demo = String(type).trim().toLowerCase() === 'demo';
    var color = demo ? '#fef3c9' : ((first + i) % 2 === 0 ? '#f8fafc' : '#ffffff');
    return Array(TJ_HEADERS.length).fill(color);
  }));
  target.setHorizontalAlignments(types.map(function() { return alignments.slice(); }));
  target.setVerticalAlignment('middle');
  target.setBorder(true, true, true, true, true, true, '#cbd5e0', SpreadsheetApp.BorderStyle.SOLID);
  types.forEach(function(type, i) {
    if (String(type).trim().toLowerCase() === 'demo') {
      sheet.getRange(first + i, 1, 1, TJ_HEADERS.length).setFontWeight('bold');
    }
  });
  if (numberFormats) target.setNumberFormats(numberFormats);
  return true;
}

function importarPedidosTraderJoes() {
  var ui = SpreadsheetApp.getUi();
  var start = ui.prompt('Importar PO', 'Fecha inicial ARRIVE (AAAA-MM-DD). Se revisan correos de los últimos 10 días:', ui.ButtonSet.OK_CANCEL);
  if (start.getSelectedButton() !== ui.Button.OK) return;
  var end = ui.prompt('Importar PO', 'Fecha final ARRIVE (AAAA-MM-DD), inclusive:', ui.ButtonSet.OK_CANCEL);
  if (end.getSelectedButton() !== ui.Button.OK) return;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otra importación está en curso. Inténtalo nuevamente.');
  try {
    var report = tjImport_(SpreadsheetApp.getActiveSpreadsheet(), start.getResponseText().trim(), end.getResponseText().trim());
    ui.alert('Importación terminada', report, ui.ButtonSet.OK);
  } finally {
    lock.releaseLock();
  }
}

function activarActualizacionTraderJoes() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otra operación está en curso. Inténtalo nuevamente.');
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    tjDatos_(ss);
    if (ss.getSpreadsheetTimeZone() !== 'America/Los_Angeles') {
      throw new Error('Configura la zona horaria de la hoja como America/Los_Angeles.');
    }
    var props = PropertiesService.getScriptProperties();
    var configuredId = props.getProperty(TJ_SPREADSHEET_PROPERTY);
    if (configuredId && configuredId !== ss.getId()) throw new Error('Este proyecto ya está configurado para otra hoja.');
    tjEnsureConsolidated_(ss, true);
    var oldTriggers = ScriptApp.getProjectTriggers().filter(function(trigger) {
      return trigger.getHandlerFunction() === 'actualizarPedidosTraderJoes';
    });
    var created = [];
    try {
      [11, 22].forEach(function(hour) {
        created.push(ScriptApp.newTrigger('actualizarPedidosTraderJoes').timeBased()
          .everyDays(1).atHour(hour).inTimezone('America/Los_Angeles').create());
      });
      props.setProperty(TJ_SPREADSHEET_PROPERTY, ss.getId());
    } catch (e) {
      created.forEach(function(trigger) { ScriptApp.deleteTrigger(trigger); });
      throw e;
    }
    oldTriggers.forEach(function(trigger) { ScriptApp.deleteTrigger(trigger); });
    SpreadsheetApp.getUi().alert('Actualización activada', 'Se ejecutará durante las horas de las 11 a. m. y 10 p. m. de Los Ángeles. Solo una cuenta debe activar los disparadores.', SpreadsheetApp.getUi().ButtonSet.OK);
  } finally {
    lock.releaseLock();
  }
}

function desactivarActualizacionTraderJoes() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otra operación está en curso. Inténtalo nuevamente.');
  try {
    ScriptApp.getProjectTriggers().forEach(function(trigger) {
      if (trigger.getHandlerFunction() === 'actualizarPedidosTraderJoes') ScriptApp.deleteTrigger(trigger);
    });
    PropertiesService.getScriptProperties().deleteProperty(TJ_SPREADSHEET_PROPERTY);
    SpreadsheetApp.getUi().alert('Actualización desactivada para esta cuenta.');
  } finally {
    lock.releaseLock();
  }
}

function actualizarPedidosTraderJoes() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Otra operación está en curso; revisa esta ejecución.');
  try {
    var id = PropertiesService.getScriptProperties().getProperty(TJ_SPREADSHEET_PROPERTY);
    if (!id) throw new Error('Activa primero la actualización automática desde la hoja.');
    var ss = SpreadsheetApp.openById(id);
    tjEnsureConsolidated_(ss, false);
    var result = tjImport_(ss, null, null);
    console.log(result);
    if (/PO existentes con diferencias \(no modificados\): (?!ninguno\.)|No se aplicó el formato/.test(result)) {
      throw new Error('La importación terminó con advertencias: ' + result);
    }
  } finally {
    lock.releaseLock();
  }
}

function tjConsolidatedFormula_() {
  return '=IF(COUNTIF(Datos!D2:D,"<>")=0,"",SORT(FILTER({ARRAYFORMULA(IFNA(VLOOKUP(REGEXREPLACE(TO_TEXT(Datos!D2:D),"^0+([0-9])","$1"),\'Recepciones PO\'!A2:B,2,FALSE),"")),Datos!A2:I},Datos!D2:D<>""),1,TRUE,4,TRUE,5,TRUE))';
}

function tjEnsureConsolidated_(ss, create) {
  var receipts = ss.getSheetByName(TJ_RECEIPTS);
  var view = ss.getSheetByName(TJ_CONSOLIDATED);
  if (!receipts && !view && create) {
    receipts = ss.insertSheet(TJ_RECEIPTS);
    view = ss.insertSheet(TJ_CONSOLIDATED);
    receipts.getRange(1, 1, 1, 2).setValues([TJ_RECEIPT_HEADERS]);
    view.getRange(1, 1, 1, TJ_CONSOLIDATED_HEADERS.length).setValues([TJ_CONSOLIDATED_HEADERS]);
    view.getRange(2, 1).setFormula(tjConsolidatedFormula_());
    view.setFrozenRows(1);
    tjFormatConsolidated_(view);
  } else if (!receipts || !view ||
      receipts.getRange(1, 1, 1, 2).getDisplayValues()[0].join('|') !== TJ_RECEIPT_HEADERS.join('|') ||
      view.getRange(1, 1, 1, TJ_CONSOLIDATED_HEADERS.length).getDisplayValues()[0].join('|') !== TJ_CONSOLIDATED_HEADERS.join('|') ||
      view.getRange(2, 1).getFormula() !== tjConsolidatedFormula_()) {
    throw new Error('Las pestañas del concentrado faltan o fueron modificadas. Revisa antes de continuar.');
  }
  var needed = ss.getSheetByName('Datos').getLastRow() - view.getMaxRows();
  if (needed > 0) {
    var previous = view.getMaxRows();
    view.insertRowsAfter(previous, needed);
    tjFormatConsolidated_(view);
  }
  return receipts;
}

function tjFormatConsolidated_(view) {
  view.getRange(2, 2, view.getMaxRows() - 1, 2).setNumberFormat('yyyy-mm-dd');
  view.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied('=$F2="Demo"').setBackground('#fef3c9').setBold(true)
    .setRanges([view.getRange(2, 1, view.getMaxRows() - 1, TJ_CONSOLIDATED_HEADERS.length)]).build()]);
}

function tjReadReceipts_(sheet) {
  var last = sheet.getLastRow();
  var existing = {};
  if (last > 1) {
    sheet.getRange(2, 1, last - 1, 2).getDisplayValues().forEach(function(row, i) {
      var key = tjPoKey_(row[0]);
      if (!key || !/^\d{4}-\d{2}-\d{2}$/.test(row[1]) || existing[key]) {
        throw new Error('Datos inválidos o duplicados en ' + TJ_RECEIPTS + ', fila ' + (i + 2) + '.');
      }
      tjParseIso_(row[1]);
      existing[key] = { date: row[1], row: i + 2 };
    });
  }
  return existing;
}

function tjSaveReceipts_(sheet, orders, existing) {
  var last = sheet.getLastRow();
  var additions = [];
  Object.keys(orders).forEach(function(key) {
    var date = orders[key].received;
    if (!existing[key]) additions.push([key, date]);
    else if (date < existing[key].date) sheet.getRange(existing[key].row, 2).setValue(date);
  });
  if (additions.length) {
    var required = last + additions.length - sheet.getMaxRows();
    if (required > 0) sheet.insertRowsAfter(sheet.getMaxRows(), required);
    sheet.getRange(last + 1, 1, additions.length, 2).setNumberFormat('@');
    sheet.getRange(last + 1, 1, additions.length, 2).setValues(additions);
  }
}

function tjImport_(ss, start, end, now) {
  var automatic = start === null && end === null;
  if (!automatic) {
    tjParseIso_(start);
    tjParseIso_(end);
    if (start > end) throw new Error('La fecha inicial debe ser anterior o igual a la final.');
  }
  var sheet = tjDatos_(ss);
  var timezone = ss.getSpreadsheetTimeZone();
  if (timezone !== 'America/Los_Angeles') {
    throw new Error('Configura la zona horaria de la hoja como America/Los_Angeles antes de importar.');
  }
  var receipts = ss.getSheetByName(TJ_RECEIPTS);
  var receiptDates;
  if (receipts || ss.getSheetByName(TJ_CONSOLIDATED)) {
    receipts = tjEnsureConsolidated_(ss, false);
    receiptDates = tjReadReceipts_(receipts);
  }
  var today = Utilities.formatDate(now || new Date(), timezone, 'yyyy-MM-dd');
  var receivedFrom = tjShiftDate_(today, -9);
  var query = 'label:' + TJ_LABEL + ' after:' + tjShiftDate_(receivedFrom, -1).replace(/-/g, '/') +
    ' before:' + tjShiftDate_(today, 2).replace(/-/g, '/');
  var orders = {};
  var offset = 0;
  var threads;
  do {
    threads = GmailApp.search(query, offset, 100);
    threads.forEach(function(thread) {
      thread.getMessages().forEach(function(message) {
        var date = Utilities.formatDate(message.getDate(), timezone, 'yyyy-MM-dd');
        if (date < receivedFrom || date > today) return;
        var body = message.getPlainBody();
        if (!/PURCHASE AGREEMENT/i.test(body)) return;
        var order;
        try {
          var arrive = tjArrivalFromBody_(body);
          if (!automatic && (arrive < start || arrive > end)) return;
          order = tjParseOrder_(body);
        } catch (e) {
          throw new Error('No se pudo leer el correo ' + message.getId() + ': ' + e.message);
        }
        var key = tjPoKey_(order.po);
        if (orders[key] && tjOrderSignature_(orders[key]) !== tjOrderSignature_(order)) {
          throw new Error('El PO ' + order.po + ' aparece con datos distintos en los correos. Revisa antes de importar.');
        }
        if (!orders[key]) {
          order.received = date;
          orders[key] = order;
        } else if (date < orders[key].received) {
          orders[key].received = date;
        }
      });
    });
    offset += threads.length;
  } while (threads.length === 100);

  var lastRow = sheet.getLastRow();
  var existing = {};
  if (lastRow > 1) {
    var range = sheet.getRange(2, 1, lastRow - 1, TJ_HEADERS.length);
    var values = range.getValues();
    var displayed = range.getDisplayValues();
    values.forEach(function(row, i) {
      var po = String(displayed[i][3]).trim();
      if (!po) return;
      var key = tjPoKey_(po);
      if (!existing[key]) existing[key] = [];
      existing[key].push(tjExistingSignature_(row, displayed[i], timezone));
    });
  }
  var rows = [];
  var skipped = [];
  var changed = [];
  var receivedOrders = {};
  var formatWarning = '';
  Object.keys(orders).sort().forEach(function(key) {
    var order = orders[key];
    if (existing[key]) {
      var oldSignature = existing[key].slice().sort().join('\n');
      var newSignature = order.items.map(function(item) { return tjItemSignature_(order, item); }).sort().join('\n');
      if (oldSignature !== newSignature) changed.push(order.po);
      else {
        skipped.push(order.po);
        receivedOrders[key] = order;
      }
      return;
    }
    receivedOrders[key] = order;
    order.items.forEach(function(item) {
      rows.push([tjSheetDate_(tjShiftDate_(order.arrive, -1), timezone), tjSheetDate_(order.arrive, timezone),
        order.location, order.po, order.type, item.product, item.qty, item.uom, '']);
    });
  });
  if (rows.length) {
    var first = lastRow + 1;
    var requiredRows = first + rows.length - 1 - sheet.getMaxRows();
    if (requiredRows > 0) sheet.insertRowsAfter(sheet.getMaxRows(), requiredRows);
    if (!tjFormatRows_(sheet, first, rows.map(function(row) { return row[4]; }), false)) {
      formatWarning = ' No se aplicó el formato: las filas 2 y 3 deben ser pedidos Regular con el formato deseado.';
    }
    sheet.getRange(first, 4, rows.length, 1).setNumberFormat('@');
    sheet.getRange(first, 1, rows.length, 2).setNumberFormat('yyyy-mm-dd');
    sheet.getRange(first, 1, rows.length, TJ_HEADERS.length).setValues(rows);
  }
  if (receipts) {
    tjEnsureConsolidated_(ss, false);
    tjSaveReceipts_(receipts, receivedOrders, receiptDates);
  }
  return 'Correos revisados del ' + receivedFrom + ' al ' + today +
    (automatic ? '. Todos los ARRIVE' : '. ARRIVE del ' + start + ' al ' + end) +
    '. Filas nuevas: ' + rows.length + '. PO existentes sin cambios: ' + skipped.length +
    '. PO existentes con diferencias (no modificados): ' + (changed.join(', ') || 'ninguno') + '.' + formatWarning;
}

function tjPoKey_(po) {
  var value = String(po).trim();
  return /^\d+$/.test(value) ? value.replace(/^0+(?=\d)/, '') : value;
}

function tjParseOrder_(body) {
  var poMatches = body.match(/^[ \t]*P\.O\.[ \t]*:/gim) || [];
  if (poMatches.length !== 1) throw new Error('Se esperaba exactamente un P.O. por correo.');
  function field(name) {
    var match = body.match(new RegExp('^[ \\t]*' + name + '[ \\t]*:[ \\t]*([^\\r\\n]+)', 'im'));
    if (!match || !match[1].trim()) throw new Error('Falta ' + name + '.');
    return match[1].trim();
  }
  var po = field('P\\.O\\.');
  if (!/^\d+$/.test(po)) throw new Error('P.O. no numérico: ' + po);
  var locationText = field('DELIVER TO').toUpperCase();
  var matches = locationText.match(/\b(?:PALMDALE|FONTANA|STOCKTON|SACRAMENTO|LACEY|ARIZONA|TEXAS|COLORADO)\b/g) || [];
  matches = matches.filter(function(value, index) { return matches.indexOf(value) === index; });
  if (matches.length !== 1) throw new Error('Ubicación desconocida o ambigua: ' + locationText);
  var arrive = tjArrivalFromBody_(body);

  var sections = body.split(/^[ \t]*PRODUCT NAME[ \t]*:[ \t]*/im);
  if (sections.length < 2) throw new Error('No se encontraron productos.');
  var productLines = body.match(/^[ \t]*PRODUCT NAME\b/gim) || [];
  if (productLines.length !== sections.length - 1) throw new Error('Hay encabezados de producto inválidos.');
  var seen = {};
  var items = sections.slice(1).map(function(section) {
    var name = section.split(/\r?\n/)[0].trim();
    var sku = section.match(/^[ \t]*SKU[ \t]*:[ \t]*([^\s\r\n]+)/im);
    var qtyLines = section.match(/^[ \t]*(?:Case|Each)[ \t]+QTY[ \t]*:/gim) || [];
    var qty = section.match(/^[ \t]*(Case|Each)[ \t]+QTY[ \t]*:[ \t]*([\d,]+)[ \t]*$/im);
    if (!name || name.charAt(0) === '=' || !sku || qtyLines.length !== 1 || !qty || !/^\d{1,3}(?:,\d{3})*$|^\d+$/.test(qty[2])) {
      throw new Error('Producto, SKU o cantidad inválidos: ' + name);
    }
    var quantity = Number(qty[2].replace(/,/g, ''));
    if (!Number.isSafeInteger(quantity) || quantity <= 0) throw new Error('Cantidad inválida: ' + name);
    var key = sku[1].toUpperCase();
    if (seen[key]) throw new Error('SKU repetido en el PO: ' + key);
    seen[key] = true;
    var normalizedName = name.replace(/\s+/g, ' ').toUpperCase();
    return { sku: key, product: TJ_PRODUCTS[normalizedName] || name.replace(/\s+/g, ' '),
      qty: quantity, uom: qty[1].toUpperCase() === 'CASE' ? 'CASES' : 'UNITS' };
  });
  return { po: po, location: matches[0], arrive: arrive, type: items.length < 8 ? 'Demo' : 'Regular', items: items };
}

function tjArrivalFromBody_(body) {
  var poMatches = body.match(/^[ \t]*P\.O\.[ \t]*:/gim) || [];
  if (poMatches.length !== 1) throw new Error('Se esperaba exactamente un P.O. por correo.');
  var matches = body.match(/^[ \t]*ARRIVE[ \t]*:[ \t]*([^\r\n]*)/gim) || [];
  if (matches.length !== 1) throw new Error('Se esperaba exactamente una fecha ARRIVE por correo.');
  var rawDate = matches[0].replace(/^[ \t]*ARRIVE[ \t]*:[ \t]*/i, '').trim();
  var dateMatch = rawDate.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2}|\d{4})$/);
  if (!dateMatch) throw new Error('Fecha ARRIVE inválida: ' + rawDate);
  var year = Number(dateMatch[3]);
  if (dateMatch[3].length === 2) year += 2000;
  var arrive = year + '-' + ('0' + dateMatch[1]).slice(-2) + '-' + ('0' + dateMatch[2]).slice(-2);
  tjParseIso_(arrive);
  return arrive;
}

function tjParseIso_(value) {
  var match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) throw new Error('Fecha inválida: ' + value + '. Usa AAAA-MM-DD.');
  var date = new Date(Date.UTC(Number(match[1]), Number(match[2]) - 1, Number(match[3]), 12));
  if (date.getUTCFullYear() !== Number(match[1]) || date.getUTCMonth() !== Number(match[2]) - 1 ||
      date.getUTCDate() !== Number(match[3])) throw new Error('Fecha inválida: ' + value);
  return date;
}

function tjShiftDate_(value, days) {
  var date = tjParseIso_(value);
  date.setUTCDate(date.getUTCDate() + days);
  return date.toISOString().slice(0, 10);
}

function tjSheetDate_(value, timezone) {
  return Utilities.parseDate(value + ' 12:00', timezone, 'yyyy-MM-dd HH:mm');
}

function tjItemSignature_(order, item) {
  return JSON.stringify([order.arrive, order.location, order.type, item.product, item.qty, item.uom]);
}

function tjOrderSignature_(order) {
  return order.items.map(function(item) { return item.sku + '|' + tjItemSignature_(order, item); }).sort().join('\n');
}

function tjExistingSignature_(row, displayed, timezone) {
  var date = row[1] instanceof Date ? Utilities.formatDate(row[1], timezone, 'yyyy-MM-dd') : String(displayed[1]).trim();
  return JSON.stringify([date, String(displayed[2]).trim(), String(displayed[4]).trim(),
    String(displayed[5]).trim(), Number(row[6]), String(displayed[7]).trim()]);
}
