// The getters that return a number-format code read a built-in id as Excel's NumberFormat reads it, and a locale's
// rendering of that id as entered: differential formats, a cell's effective style and pivot value cells.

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

// ja-JP reads id 14 as m/d/yy and id 27 as the Japanese-era date below; it renders id 27 in another order.
const READ_14 = 'm/d/yy';
const READ_27 = '[$-411]m.d.ge';
const RENDERED_27 = '[$-411]ge\\.m\\.d';

test('a differential format reads a built-in code as Excel reads its id and a rendering as entered', async () => {
  await withWorkbook((wb) => {
    wb.setProfileId('mac-365-ja_JP');
    const { ooxml } = wb;
    assert.equal(ooxml.getDxf(ooxml.addDxf({ numberFormat: READ_14 })).numberFormat, READ_14);
    assert.equal(ooxml.getDxf(ooxml.addDxf({ numberFormat: READ_27 })).numberFormat, READ_27);
    assert.equal(ooxml.getDxf(ooxml.addDxf({ numberFormat: RENDERED_27 })).numberFormat, RENDERED_27);
  });
});

test("a cell's effective style reads a built-in code as Excel reads its id and a rendering as entered", async () => {
  await withWorkbook((wb) => {
    wb.setProfileId('mac-365-ja_JP');
    const ws = wb.sheet(0);
    ws.updateCellFormat('A1', { numberFormat: READ_14 });
    ws.updateCellFormat('A2', { numberFormat: READ_27 });
    ws.updateCellFormat('A3', { numberFormat: RENDERED_27 });
    assert.equal(ws.ooxml.getEffectiveStyle('A1').numberFormat, READ_14);
    assert.equal(ws.ooxml.getEffectiveStyle('A2').numberFormat, READ_27);
    assert.equal(ws.ooxml.getEffectiveStyle('A3').numberFormat, RENDERED_27);
  });
});

test("a pivot value cell reads its data field's built-in code as Excel reads the id", async () => {
  await withWorkbook((wb, f) => {
    wb.setProfileId('mac-365-ja_JP');
    const ws = wb.sheet(0);
    ws.setText(0, 0, 'Region');
    ws.setText(0, 1, 'Amount');
    ws.setText(1, 0, 'East');
    ws.setNumber(1, 1, 10);
    const cache = wb.addPivotCache();
    cache.setWorksheetSource({ range: 'A1:B2', sheet: 'Sheet1' });
    cache.addField('Region');
    cache.addField('Amount');
    const rec = cache.addRecord();
    cache.setRecordValue(rec, 0, 'East');
    cache.setRecordValue(rec, 1, 10);
    const pivot = ws.addPivot({ name: 'P1', cacheId: cache.cacheId, anchor: { row: 0, col: 4 } });
    pivot.setFieldAxis('Region', f.PivotAxis.Row);
    pivot.setFieldAxis('Amount', f.PivotAxis.Value);
    const dataCodes = () =>
      pivot
        .getLayout()
        .cells.filter((cell) => cell.kind === f.PivotCellKind.Data)
        .map((cell) => cell.numberFormat);
    pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: 0, numberFormat: READ_27 });
    assert.deepEqual(dataCodes(), [READ_27]);
    pivot.setDataField(0, { name: 'Sum of Amount', fieldIndex: 1, aggregation: 0, numberFormat: RENDERED_27 });
    assert.deepEqual(dataCodes(), [RENDERED_27]);
  });
});
