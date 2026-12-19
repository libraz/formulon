// The JS half of test_message_parity.py: each case fails one call and prints [status name, message] per case.
// Usage: node message_parity.mjs <file URL of the staged npm entry>
const SHAPE = { presetGeometry: 'rect', anchor: { fromRow: 2, widthEmu: 914400, heightEmu: 457200 } };
const TABLE = { range: 'A1:B3', name: 'T', columns: ['a', 'b'] };
const CASES = {
  'sheet past the count': (wb) => wb.sheet(5),
  'sheet name matching none': (wb) => wb.sheet('Nope'),
  'malformed defined name': (wb) => wb.setDefinedName({ name: 'A1', formula: '1' }),
  'malformed table name': (wb, ws) => ws.addTable({ range: 'A1:B3', name: 'Has Space', columns: ['a', 'b'] }),
  'write into part of an array': (wb, ws) => {
    ws.setArrayFormula({ range: 'E1:E3', formula: '=A1:A3*2' });
    ws.getValue('E2');
    ws.setValue('E2', 5);
  },
  'setValues given a non-array': (wb, ws) => ws.setValues(0, 0, 'ab'),
  'setValues row that is not an array': (wb, ws) => ws.setValues(0, 0, [[1], 'x']),
  'setValues rows of unequal length': (wb, ws) => ws.setValues(0, 0, [[1, 2], [3]]),
  'setValues element that is not a cell value': (wb, ws) => ws.setValues(0, 0, [[1, {}]]),
  'setValues non-finite number': (wb, ws) => ws.setValues(0, 0, [[1], [Number.NaN]]),
  'getValues past the cell cap': (wb, ws) =>
    ws.getValues({ firstRow: 0, firstCol: 0, lastRow: 1048575, lastCol: 16383 }),
  'getCollationClasses element that is not a Value': () =>
    f.getCollationClasses([{ kind: f.ValueKind.Text, text: 'a' }, 5], f.CollationStrength.Dynamic, 'win-365-en_US'),
  'toNative of a non-Value': () => f.toNative(5),
  'table insertRows last without first': (wb, ws) =>
    ws.addTable({ range: 'A1:B3', name: 'T', columns: ['a', 'b'] }).insertRows(undefined, 1),
  'table insertRows first past the end': (wb, ws) =>
    ws.addTable({ range: 'A1:B3', name: 'T', columns: ['a', 'b'] }).insertRows(3),
  'table insertColumns last below first': (wb, ws) =>
    ws.addTable({ range: 'A1:B3', name: 'T', columns: ['a', 'b'] }).insertColumns(2, 1),
  'removed drawing object': (wb, ws) => {
    const shape = ws.addShape(SHAPE);
    ws.removeDrawing(shape.objectId);
    shape.getProperties();
  },
  'drawing id naming no object': (wb, ws) => ws.drawing(999),
  'drawing id of another kind': (wb, ws) => ws.chart(ws.addShape(SHAPE).objectId),
  'workbook table name naming none': (wb) => wb.table('Nope'),
  'table name naming none on a sheet': (wb, ws) => ws.table('Nope'),
  'pivot name naming none': (wb, ws) => ws.pivot('Nope'),
  'pivot cache id naming none': (wb) => wb.pivotCache(99),
  'cache field naming none': (wb) => {
    const cache = wb.addPivotCache();
    cache.addField('Region');
    cache.listFieldSharedItems('Nope');
  },
  'table column naming none': (wb, ws) =>
    ws.addSlicer(ws.addTable(TABLE), 'Nope', { anchor: { fromRow: 4, fromCol: 3, toRow: 14, toCol: 5 } }),
  'cf rule id naming none': (wb, ws) => ws.updateCfRule('nope', { stopIfTrue: true }),
  'table handle of another sheet': (wb, ws) => ws.table(wb.addSheet('Other').addTable(TABLE)),
  'cell address naming a sheet': (wb, ws) => ws.getValue('Sheet1!A1'),
  'cell address naming a range': (wb, ws) => ws.getValue('A1:B2'),
  'range naming a sheet': (wb, ws) => ws.getValues('Sheet1!A1:B2'),
  'setValues reaching past the last row': (wb, ws) => ws.setValues(1048575, 0, [[1], [2]]),
  'geometry mode that is no member': (wb, ws) => ws.getColumnWidthPt(0, 99),
  'getDate of a text cell': (wb, ws) => {
    ws.setText(0, 0, 'x');
    ws.getDate(0, 0);
  },
  'sheet of another workbook': (wb) => {
    const other = f.Workbook.createDefault();
    try {
      wb.sheet(other.sheet(0));
    } finally {
      other.dispose();
    }
  },
  'pivot source sheet differing from the range': (wb) => {
    wb.addSheet('Other');
    wb.addPivotCache().setWorksheetSource({ range: 'Sheet1!A1:B3', sheet: 'Other' });
  },
  'table range naming a sheet': (wb, ws) => ws.addTable({ range: 'Sheet1!A1:B3', name: 'T', columns: ['a', 'b'] }),
  'threaded comment cell naming a sheet': (wb, ws) =>
    ws.addThreadedComment({ personId: 'p', text: 't', cell: 'Sheet1!A1' }),
  'threaded comment cell naming a range': (wb, ws) =>
    ws.addThreadedComment({ personId: 'p', text: 't', cell: 'A1:B2' }),
  'host callback reentry from a method': (wb, ws) => reenter(wb, ws, () => wb.listSheets()),
  'host callback reentry from a getter': (wb, ws) => reenter(wb, ws, () => ws.name),
  'progress callback reentry from a method': (wb, ws) => reenterProgress(wb, ws, () => wb.listSheets()),
  'progress callback reentry from a getter': (wb, ws) => reenterProgress(wb, ws, () => ws.name),
  'removed sheet read by a getter': (wb) => removedSheet(wb).name,
  'removed sheet read by a method': (wb) => removedSheet(wb).getValue('A1'),
};

// Throws the refusal `call` meets inside a host function callback.
function reenter(wb, ws, call) {
  const caught = [];
  wb.addHostFunction({ name: 'HOSTTEST' }, () => {
    try {
      call();
    } catch (e) {
      caught.push(e);
    }
    return 7;
  });
  ws.setFormula('D5', '=HOSTTEST()');
  ws.getValue('D5');
  throw caught[0];
}

// Throws the refusal `call` meets inside an iterative progress callback.
function reenterProgress(wb, ws, call) {
  const caught = [];
  wb.updateIterative({ enabled: true, maxIterations: 100, maxChange: 0.0001 });
  wb.setIterativeProgress(() => {
    try {
      call();
    } catch (e) {
      caught.push(e);
    }
    return false;
  });
  ws.setFormula('A1', '=(A1+10)/2');
  throw caught[0];
}

function removedSheet(wb) {
  const removed = wb.addSheet('Other');
  wb.removeSheet(removed);
  return removed;
}

const { createFormulon } = await import(process.argv[2]);
const f = await createFormulon();
const out = {};
for (const [id, call] of Object.entries(CASES)) {
  const wb = f.Workbook.createDefault();
  try {
    call(wb, wb.sheet(0));
    out[id] = null;
  } catch (e) {
    const code =
      e.name === 'FormulonError' ? Object.keys(f.StatusCode).find((k) => f.StatusCode[k] === e.code) : e.name;
    out[id] = [code, e.message];
  } finally {
    wb.dispose();
  }
}
console.log(JSON.stringify(out));
