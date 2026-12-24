// Argument refusals of the facade: a negative quantity, an error as a pivot cache value, `today` with time-period
// rules off, and inverted or negative rectangles in block reads.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const isFormulonError = (code) => (e) => e.name === 'FormulonError' && e.code === code;

test('a negative format quantity is InvalidArgument and a fraction a RangeError', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const invalid = isFormulonError(f.StatusCode.InvalidArgument);
    assert.throws(() => ws.updateCellFormat('A1', { alignment: { horizontal: -1 } }), invalid);
    assert.throws(() => ws.updateCellFormat('A1', { font: { color: { kind: -1 } } }), invalid);
    assert.throws(() => ws.updateCellFormat('A1', { alignment: { horizontal: 1.5 } }), RangeError);
  });
});

test('an ExcelError is a pivot cache value and reads back as the same error', async () => {
  await withWorkbook((wb, f) => {
    const cache = wb.addPivotCache();
    cache.addField('Region');
    const first = cache.addRecord();
    const second = cache.addRecord();
    cache.setRecordValue(first, 0, new f.ExcelError(f.ErrorCode.NA));
    const read = cache.getRecordValue(first, 0);
    cache.setRecordValue(second, 0, read);
    assert.deepEqual(cache.getRecordValue(second, 0), read);
    cache.addFieldSharedItem(0, new f.ExcelError(f.ErrorCode.Div0));
  });
});

test('evaluateCfRange ignores today when time-period rules are off and still validates it', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setNumber('A1', 43845);
    ws.addCfRule({ type: f.CfRuleType.TimePeriod, ranges: 'A1', timePeriod: f.DatePeriod.Today });
    const today = { year: 2020, month: 1, day: 15, hour: 12, minute: 0, second: 0 };
    assert.equal(ws.evaluateCfRange('A1', { today, timePeriodRules: false }).length, 0);
    assert.throws(() => ws.evaluateCfRange('A1', { today: new Date(Number.NaN), timePeriodRules: false }), RangeError);
    assert.throws(() => ws.evaluateCfRange('A1', { today: new Date(Number.NaN) }), RangeError);
  });
});

test('block reads refuse an inverted or negative rectangle as InvalidArgument', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setNumber('A1', 1);
    const invalid = isFormulonError(f.StatusCode.InvalidArgument);
    const rect = (firstRow, firstCol, lastRow, lastCol) => ({ firstRow, firstCol, lastRow, lastCol });
    const bad = [
      rect(5, 0, 2, 3),
      rect(0, 5, 3, 2),
      rect(5, 5, 2, 2),
      rect(1048575, 16383, 0, 0),
      rect(-1, 0, 2, 2),
      rect(0, -1, 2, 2),
      rect(0, 0, -1, 2),
      rect(0, 0, 2, -1),
    ];
    for (const range of bad) {
      assert.throws(() => ws.getValues(range), invalid, JSON.stringify(range));
      assert.throws(() => ws.getTypedValues(range), invalid, JSON.stringify(range));
      assert.throws(() => ws.iterRows(range), invalid, JSON.stringify(range));
    }
    const fraction = rect(0.5, 0, 2, 2);
    assert.throws(() => ws.getValues(fraction), RangeError);
    assert.throws(() => ws.getTypedValues(fraction), RangeError);
    assert.throws(() => ws.iterRows(fraction), RangeError);
    assert.equal(ws.getValues(rect(0, 0, 0, 0))[0][0], 1);
  });
});
