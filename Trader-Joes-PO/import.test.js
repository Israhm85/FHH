'use strict';

const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const path = require('node:path');
const now = new Date('2026-11-23T20:00:00Z');

function body(count = 1, po = '0160295112') {
  const items = Array.from({ length: count }, (_, i) =>
    `PRODUCT NAME : ${i ? 'PRODUCT ' + i : 'HOL SIDE CORN PUDDING'}\nSKU : ${151493 + i} 8 16 Wgt Oz BOX\nCase QTY : ${i + 1}\nCOST : $ 31.20`).join('\n');
  return `PURCHASE AGREEMENT\nP.O. : ${po}\nDELIVER TO : WCD PALMDALE 5028 / 5028-PALMDALE XDOCK\nARRIVE : 11/28/26\n${items}\nTOTALS : $ 32.37`;
}

function load() {
  const context = vm.createContext({ Date, Number, JSON, Error,
    SpreadsheetApp: { BorderStyle: { SOLID: 'SOLID' } },
    Utilities: {
      formatDate(date, timezone) {
        return new Intl.DateTimeFormat('en-CA', { timeZone: timezone, year: 'numeric', month: '2-digit', day: '2-digit' }).format(date);
      },
      parseDate(value) { return new Date(value.replace(' ', 'T') + ':00-08:00'); }
    } });
  vm.runInContext(fs.readFileSync(path.join(__dirname, 'Code.gs'), 'utf8'), context);
  return context;
}

function setup(context, messages, existing = [
  ['', '', '', '', 'Regular', '', '', '', ''],
  ['', '', '', '', 'Regular', '', '', '', '']
]) {
  const header = ['PROD_DATE', 'ARRIVE_DATE', 'LOCATION', 'PO_NUMBER', 'ORDER_TYPE', 'PRODUCT', 'QTY', 'UOM', 'NOTES'];
  const cells = [header, ...existing];
  const writes = [];
  const formatting = [];
  const queries = [];
  let maxRows = 100;
  const sheet = {
    getLastRow: () => cells.length,
    getMaxRows: () => maxRows,
    getRowHeight: row => row === 2 ? 26 : 27,
    setRowHeight: (row, value) => formatting.push({ kind: 'height', row, value }),
    insertRowsAfter: (_, n) => { maxRows += n; },
    getRange(row, col, numRows, numCols) {
      return {
        row, col, numRows, numCols,
        getValues: () => cells.slice(row - 1, row - 1 + numRows).map(r => r.slice(col - 1, col - 1 + numCols)),
        getDisplayValues: () => cells.slice(row - 1, row - 1 + numRows).map(r => r.slice(col - 1, col - 1 + numCols).map(v =>
          v instanceof Date ? context.Utilities.formatDate(v, 'America/Los_Angeles') : String(v))),
        getNumberFormats: () => Array.from({ length: numRows }, () => Array(numCols).fill('original')),
        setNumberFormats: value => { formatting.push({ kind: 'numberFormats', row, value }); },
        copyTo: (target, options) => { formatting.push({ kind: 'copy', source: row, row: target.row, options }); },
        setBackgrounds: value => { formatting.push({ kind: 'backgrounds', row, value }); },
        setHorizontalAlignments: value => { formatting.push({ kind: 'alignments', row, value }); },
        setVerticalAlignment: value => { formatting.push({ kind: 'vertical', row, value }); },
        setBorder: (...args) => { formatting.push({ kind: 'border', row, args }); },
        setFontWeight: weight => { formatting.push({ kind: 'weight', row, weight }); },
        setNumberFormat: () => {},
        setValues: rows => { writes.push(...rows); cells.push(...rows); }
      };
    }
  };
  const ss = { getSheetByName: name => name === 'Datos' ? sheet : null, getSpreadsheetTimeZone: () => 'America/Los_Angeles' };
  context.GmailApp = { search: (query, offset, count) => {
    queries.push(query);
    return messages.slice(offset, offset + count).map((message, i) => ({
      getMessages: () => [{
        getDate: () => message.date ? new Date(message.date) : now,
        getPlainBody: () => message.text || message,
        getId: () => String(offset + i)
      }]
    }));
  } };
  return { ss, sheet, cells, writes, formatting, queries };
}

test('example is a one-case demo and dates cross month boundaries correctly', () => {
  const c = load();
  const order = c.tjParseOrder_(body());
  assert.equal(order.po, '0160295112');
  assert.equal(order.type, 'Demo');
  assert.equal(order.location, 'PALMDALE');
  assert.equal(order.items[0].product, 'Holiday Side Corn Pudding');
  assert.equal(order.items[0].qty, 1);
  assert.equal(order.items[0].uom, 'CASES');
  assert.equal(c.tjShiftDate_('2026-03-01', -1), '2026-02-28');
  assert.equal(c.tjShiftDate_('2024-03-01', -1), '2024-02-29');
});

test('seven products are demo and eight are regular; each quantities are units', () => {
  const c = load();
  assert.equal(c.tjParseOrder_(body(7)).type, 'Demo');
  const order = c.tjParseOrder_(body(8).replace('Case QTY : 1', 'Each QTY : 1,225'));
  assert.equal(order.type, 'Regular');
  assert.equal(order.items[0].qty, 1225);
  assert.equal(order.items[0].uom, 'UNITS');
});

test('rejects invalid or incomplete orders rather than misclassifying them', () => {
  const c = load();
  for (const invalid of [
    body().replace('11/28/26', '02/30/26'),
    body().replace('Case QTY : 1', 'Case QTY : 0'),
    body().replace('Case QTY : 1', 'Case QTY : 1.5'),
    body().replace('Case QTY : 1', 'Case QTY : 1,2'),
    body().replace('SKU : 151493', 'MISSING : 151493'),
    body(2).replace('PRODUCT NAME : PRODUCT 1', 'PRODUCT NAME PRODUCT 1'),
    body(2).replace('SKU : 151494', 'SKU : 151493'),
    body().replace('PALMDALE 5028 / 5028-PALMDALE', 'UNKNOWN'),
    body().replace('HOL SIDE CORN PUDDING', '=1+1'),
    body() + '\nP.O. : 0160295113'
  ]) assert.throws(() => c.tjParseOrder_(invalid));
});

test('imports once, preserves PO leading zero and warns on changed existing PO', () => {
  const c = load();
  const { ss, cells, writes } = setup(c, [body()]);
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-28', now), /Filas nuevas: 1/);
  assert.equal(writes[0][3], '0160295112');
  assert.equal(c.Utilities.formatDate(writes[0][0], 'America/Los_Angeles'), '2026-11-27');
  assert.equal(c.Utilities.formatDate(writes[0][1], 'America/Los_Angeles'), '2026-11-28');
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-28', now), /sin cambios: 1/);
  assert.equal(writes.length, 1);
  cells[3][6] = 9;
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-28', now), /diferencias \(no modificados\): 0160295112/);
  assert.equal(cells[3][6], 9);
  assert.equal(writes.length, 1);
});

test('formats new regular and demo rows using alternating templates without altering values', () => {
  const c = load();
  const { ss, writes, formatting } = setup(c, [body(8, '0160295111'), body()]);
  c.tjImport_(ss, '2026-11-28', '2026-11-28', now);
  assert.equal(writes.length, 9);
  assert.deepEqual(formatting.filter(f => f.kind === 'copy').map(f => [f.source, f.row]),
    [[2, 4], [3, 5], [2, 6], [3, 7], [2, 8], [3, 9], [2, 10], [3, 11], [2, 12]]);
  const colors = formatting.find(f => f.kind === 'backgrounds').value;
  assert.deepEqual(Array.from(colors, row => row[0]), [
    '#f8fafc', '#ffffff', '#f8fafc', '#ffffff', '#f8fafc', '#ffffff', '#f8fafc', '#ffffff', '#fef3c9'
  ]);
  assert.deepEqual(Array.from(formatting.find(f => f.kind === 'alignments').value[0]),
    ['center', 'center', 'center', 'center', 'center', 'left', 'right', 'left', 'left']);
  assert.equal(formatting.find(f => f.kind === 'border').args[6], '#cbd5e0');
  assert.equal(formatting.find(f => f.kind === 'vertical').value, 'middle');
  assert.deepEqual(formatting.filter(f => f.kind === 'weight').map(f => [f.row, f.weight]), [[12, 'bold']]);
  assert.deepEqual(formatting.filter(f => f.kind === 'height').slice(0, 2).map(f => [f.row, f.value]), [[4, 26], [5, 27]]);
});

test('existing rows retain values and number formats while restoring alternating colors', () => {
  const c = load();
  const original = [
    ['', '', '', '', 'Regular', '', '', '', ''],
    ['', '', '', '', 'Regular', '', '', '', ''],
    ['date', 'date', 'PALMDALE', '000123', 'Demo', 'Corn', 1, 'CASES', 'nota'],
    ['date', 'date', 'LACEY', '000124', 'Regular', 'Corn', 9, 'CASES', '']
  ];
  const { sheet, cells, formatting } = setup(c, [], original);
  const before = JSON.stringify(cells);
  assert.equal(c.tjFormatRows_(sheet, 4, ['Demo', 'Regular'], true), true);
  assert.equal(JSON.stringify(cells), before);
  assert.deepEqual(Array.from(formatting.find(f => f.kind === 'backgrounds').value, r => r[0]), ['#fef3c9', '#ffffff']);
  assert.equal(formatting.find(f => f.kind === 'weight').row, 4);
  assert.equal(formatting.find(f => f.kind === 'numberFormats').value[0][3], 'original');
});

test('missing regular templates never copies demo formatting to other orders', () => {
  const c = load();
  const { ss, writes, formatting } = setup(c, [body()], []);
  const result = c.tjImport_(ss, '2026-11-28', '2026-11-28', now);
  assert.match(result, /No se aplicó el formato/);
  assert.equal(writes.length, 1);
  assert.equal(formatting.length, 0);
});

test('conflicting or malformed messages block all writes', () => {
  for (const messages of [[body(), body().replace('Case QTY : 1', 'Case QTY : 2')],
    [body(), body(1, '0160295113').replace('Case QTY : 1', 'Case QTY : bad')]]) {
    const c = load();
    const { ss, writes } = setup(c, messages);
    assert.throws(() => c.tjImport_(ss, '2026-11-28', '2026-11-28', now));
    assert.equal(writes.length, 0);
  }
});

test('scans all pages, deduplicates messages and ignores non-order mail', () => {
  const c = load();
  const messages = Array(101).fill(body()).concat(['No purchase order here']);
  const { ss, writes } = setup(c, messages);
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-28', now), /Filas nuevas: 1/);
  assert.equal(writes.length, 1);
});

test('filters by inclusive ARRIVE dates while examining only the last ten calendar days', () => {
  const c = load();
  const dated = (po, arrive, date) => ({ text: body(1, po).replace('11/28/26', arrive), date });
  const messages = [
    dated('001', '11/28/26', '2026-11-14T08:00:00Z'),
    dated('002', '11/30/26', '2026-11-23T23:59:59Z'),
    dated('003', '11/27/26', '2026-11-23T20:00:00Z'),
    dated('004', '12/01/26', '2026-11-23T20:00:00Z'),
    dated('005', '11/29/26', '2026-11-14T07:59:59Z'),
    dated('006', '11/29/26', '2026-11-24T08:00:00Z')
  ];
  const { ss, writes, queries } = setup(c, messages);
  const result = c.tjImport_(ss, '2026-11-28', '2026-11-30', now);
  assert.deepEqual(writes.map(row => row[3]), ['001', '002']);
  assert.match(result, /Correos revisados del 2026-11-14 al 2026-11-23/);
  assert.match(result, /ARRIVE del 2026-11-28 al 2026-11-30/);
  assert.equal(queries[0], 'label:[TRJO] after:2026/11/13 before:2026/11/25');
});

test('does not duplicate existing POs or identical emails even when ARRIVE and receipt dates differ', () => {
  const c = load();
  const dated = date => ({ text: body(), date });
  const { ss, writes } = setup(c, [dated('2026-11-15T20:00:00Z'), dated('2026-11-23T20:00:00Z')]);
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-28', now), /Filas nuevas: 1/);
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-30', now), /sin cambios: 1/);
  assert.equal(writes.length, 1);
});

test('existing numeric PO without leading zero prevents duplication and preserves the existing row', () => {
  const c = load();
  const existing = [
    ['', '', '', '', 'Regular', '', '', '', ''],
    ['', '', '', '', 'Regular', '', '', '', ''],
    [new Date('2026-11-27T20:00:00Z'), new Date('2026-11-28T20:00:00Z'), 'PALMDALE',
      160295112, 'Demo', 'Holiday Side Corn Pudding', 1, 'CASES', 'nota']
  ];
  const { ss, cells, writes } = setup(c, [body()], existing);
  const before = JSON.stringify(cells);
  assert.match(c.tjImport_(ss, '2026-11-28', '2026-11-28', now), /sin cambios: 1/);
  assert.equal(writes.length, 0);
  assert.equal(JSON.stringify(cells), before);
});

test('out-of-range orders do not block import, but missing or ambiguous ARRIVE blocks it', () => {
  const c = load();
  const outOfRange = body(1, '001').replace('11/28/26', '12/01/26').replace('Case QTY : 1', 'Case QTY : bad');
  const selected = body(1, '002');
  const valid = setup(c, [outOfRange, selected]);
  c.tjImport_(valid.ss, '2026-11-28', '2026-11-28', now);
  assert.equal(valid.writes.length, 1);
  for (const invalid of [
    selected.replace('ARRIVE : 11/28/26', 'ARRIVE : 02/30/26'),
    selected.replace('ARRIVE : 11/28/26', 'ARRIVE : '),
    selected + '\nARRIVE : 11/30/26'
  ]) {
    const batch = setup(c, [selected, invalid]);
    assert.throws(() => c.tjImport_(batch.ss, '2026-11-28', '2026-11-28', now));
    assert.equal(batch.writes.length, 0);
  }
});

function addConsolidated(context, ss) {
  const original = ss.getSheetByName;
  const sheets = {};
  function makeSheet(name) {
    const cells = [];
    const formulas = {};
    let maxRows = 100;
    return {
      cells,
      getLastRow: () => cells.length,
      getMaxRows: () => maxRows,
      insertRowsAfter: (_, count) => { maxRows += count; },
      setFrozenRows: () => {},
      setConditionalFormatRules: () => {},
      getRange(row, col, numRows = 1, numCols = 1) {
        return {
          getDisplayValues: () => Array.from({ length: numRows }, (_, i) =>
            Array.from({ length: numCols }, (_, j) => String((cells[row - 1 + i] || [])[col - 1 + j] || ''))),
          getFormula: () => formulas[`${row}:${col}`] || '',
          setFormula: value => { formulas[`${row}:${col}`] = value; },
          setNumberFormat: () => {},
          setValue: value => { cells[row - 1][col - 1] = value; },
          setValues: values => values.forEach((valuesRow, i) => {
            if (!cells[row - 1 + i]) cells[row - 1 + i] = [];
            valuesRow.forEach((value, j) => { cells[row - 1 + i][col - 1 + j] = value; });
          })
        };
      }
    };
  }
  ss.getSheetByName = name => sheets[name] || original(name);
  ss.insertSheet = name => (sheets[name] = makeSheet(name));
  const rule = {};
  ['whenFormulaSatisfied', 'setBackground', 'setBold', 'setRanges'].forEach(method => {
    rule[method] = () => rule;
  });
  rule.build = () => ({});
  context.SpreadsheetApp.newConditionalFormatRule = () => rule;
  context.tjEnsureConsolidated_(ss, true);
  return sheets;
}

test('automatic import includes every arrival date and groups by earliest receipt without duplicates', () => {
  const c = load();
  const order = (po, location, arrive, date) => ({
    text: body(1, po).replaceAll('PALMDALE', location).replace('11/28/26', arrive), date
  });
  const messages = [
    order('0003', 'COLORADO', '11/25/26', '2026-11-23T18:00:00Z'),
    order('0002', 'TEXAS', '11/25/26', '2026-11-23T19:00:00Z'),
    order('0001', 'PALMDALE', '11/23/26', '2026-11-23T20:00:00Z')
  ];
  const { ss, writes } = setup(c, messages);
  const sheets = addConsolidated(c, ss);
  assert.match(c.tjImport_(ss, null, null, now), /Todos los ARRIVE.*Filas nuevas: 3/);
  assert.deepEqual(writes.map(row => [row[2], c.Utilities.formatDate(row[1], 'America/Los_Angeles')]),
    [['PALMDALE', '2026-11-23'], ['TEXAS', '2026-11-25'], ['COLORADO', '2026-11-25']]);
  assert.deepEqual(sheets['Recepciones PO'].cells.slice(1).map(row => [...row]),
    [['1', '2026-11-23'], ['2', '2026-11-23'], ['3', '2026-11-23']]);
  messages.push(order('0002', 'TEXAS', '11/25/26', '2026-11-22T20:00:00Z'));
  assert.match(c.tjImport_(ss, null, null, now), /Filas nuevas: 0.*sin cambios: 3/);
  assert.equal(writes.length, 3);
  assert.equal(sheets['Recepciones PO'].cells[2][1], '2026-11-22');
  assert.match(sheets['Concentrado PO'].getRange(2, 1).getFormula(), /1,TRUE,4,TRUE,5,TRUE/);
});

test('manual imports also record receipt dates once the consolidated view is installed', () => {
  const c = load();
  const { ss } = setup(c, [body()]);
  const sheets = addConsolidated(c, ss);
  c.tjImport_(ss, '2026-11-28', '2026-11-28', now);
  assert.deepEqual([...sheets['Recepciones PO'].cells[1]], ['160295112', '2026-11-23']);
});

test('consolidation rejects a missing or modified view rather than replacing it', () => {
  const c = load();
  const { ss } = setup(c, []);
  const sheets = addConsolidated(c, ss);
  sheets['Concentrado PO'].getRange(2, 1).setFormula('=1');
  assert.throws(() => c.tjEnsureConsolidated_(ss, true), /faltan o fueron modificadas/);
});

test('invalid receipt metadata prevents any order writes', () => {
  const c = load();
  const { ss, writes } = setup(c, [body()]);
  const sheets = addConsolidated(c, ss);
  sheets['Recepciones PO'].getRange(2, 1, 1, 2).setValues([['123', 'invalid']]);
  assert.throws(() => c.tjImport_(ss, null, null, now), /Datos inválidos/);
  assert.equal(writes.length, 0);
});

test('a changed existing PO does not acquire the new email receipt date', () => {
  const c = load();
  const existing = [
    ['', '', '', '', 'Regular', '', '', '', ''],
    ['', '', '', '', 'Regular', '', '', '', ''],
    [new Date('2026-11-27T20:00:00Z'), new Date('2026-11-28T20:00:00Z'), 'PALMDALE',
      '0160295112', 'Demo', 'Holiday Side Corn Pudding', 9, 'CASES', '']
  ];
  const { ss } = setup(c, [body()], existing);
  const sheets = addConsolidated(c, ss);
  assert.match(c.tjImport_(ss, null, null, now), /diferencias \(no modificados\): 0160295112/);
  assert.equal(sheets['Recepciones PO'].cells.length, 1);
});

test('scheduled import releases its lock and reports unresolved differences', () => {
  const c = load();
  const { ss } = setup(c, []);
  addConsolidated(c, ss);
  let released = false;
  c.LockService = { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => { released = true; } }) };
  c.PropertiesService = { getScriptProperties: () => ({ getProperty: () => 'spreadsheet-id' }) };
  c.SpreadsheetApp.openById = () => ss;
  c.console = { log: () => {} };
  c.tjImport_ = () => 'PO existentes con diferencias (no modificados): 123.';
  assert.throws(() => c.actualizarPedidosTraderJoes(), /terminó con advertencias/);
  assert.equal(released, true);
});

test('automatic activation replaces its own triggers and uses Los Angeles time', () => {
  const c = load();
  const { ss } = setup(c, []);
  addConsolidated(c, ss);
  ss.getId = () => 'spreadsheet-id';
  const properties = {};
  c.PropertiesService = { getScriptProperties: () => ({
    getProperty: key => properties[key],
    setProperty: (key, value) => { properties[key] = value; },
    deleteProperty: key => { delete properties[key]; }
  }) };
  c.LockService = { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) };
  c.SpreadsheetApp.getActiveSpreadsheet = () => ss;
  c.SpreadsheetApp.getUi = () => ({ alert: () => {}, ButtonSet: { OK: 'OK' } });
  const triggers = [{ getHandlerFunction: () => 'actualizarPedidosTraderJoes' },
    { getHandlerFunction: () => 'unrelated' }];
  const scheduled = [];
  c.ScriptApp = {
    getProjectTriggers: () => [...triggers],
    deleteTrigger: trigger => triggers.splice(triggers.indexOf(trigger), 1),
    newTrigger: handler => {
      const spec = { handler };
      const builder = {
        timeBased: () => builder, everyDays: value => { spec.days = value; return builder; },
        atHour: value => { spec.hour = value; return builder; },
        inTimezone: value => { spec.timezone = value; return builder; },
        create: () => { const trigger = { getHandlerFunction: () => handler }; triggers.push(trigger); scheduled.push(spec); return trigger; }
      };
      return builder;
    }
  };
  c.activarActualizacionTraderJoes();
  assert.equal(properties.TJ_SPREADSHEET_ID, 'spreadsheet-id');
  assert.deepEqual(scheduled, [
    { handler: 'actualizarPedidosTraderJoes', days: 1, hour: 11, timezone: 'America/Los_Angeles' },
    { handler: 'actualizarPedidosTraderJoes', days: 1, hour: 22, timezone: 'America/Los_Angeles' }
  ]);
  assert.equal(triggers.length, 3);
  c.desactivarActualizacionTraderJoes();
  assert.equal(triggers.length, 1);
  assert.equal(triggers[0].getHandlerFunction(), 'unrelated');
  assert.equal(properties.TJ_SPREADSHEET_ID, undefined);
});
