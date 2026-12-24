// A number-format code passed to a setter reads as typed in the profile's locale; a code a file holds reads as stored.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

// yyyy/mm/dd followed by an ideographic comma.
const DATE_JA_COMMA = 'yyyy/mm/dd\u3001';

test('a date section narrows as typed under ja-JP, and en-US narrows neither', async () => {
  await withWorkbook((wb) => {
    wb.setProfileId('mac-365-ja_JP');
    assert.equal(wb.ooxml.getNumberFormat(wb.ooxml.addNumberFormat(DATE_JA_COMMA)), 'yyyy/mm/dd,');
    wb.setProfileId('mac-365-en_US');
    assert.equal(wb.ooxml.getNumberFormat(wb.ooxml.addNumberFormat('0\uFF05')), '0\uFF05');
    assert.equal(wb.ooxml.getNumberFormat(wb.ooxml.addNumberFormat(DATE_JA_COMMA)), DATE_JA_COMMA);
  });
});

test('a code a file holds reads back as stored and narrows when passed back to a setter', async () => {
  await withWorkbook((wb, f) => {
    wb.setProfileId('mac-365-en_US');
    wb.sheet(0).updateCellFormat('A1', { numberFormat: DATE_JA_COMMA });
    // The en-US save escapes the comma; the file is made to hold it bare.
    const saved = rewritePackage(wb.save(f.WorkbookFormat.Xlsx), {
      'xl/styles.xml': (text) => {
        assert.equal(text.split('yyyy/mm/dd\\\u3001').length, 2);
        return text.replace('yyyy/mm/dd\\\u3001', DATE_JA_COMMA);
      },
    });
    const back = f.Workbook.load(saved);
    try {
      back.setProfileId('mac-365-ja_JP');
      const ws = back.sheet(0);
      const stored = ws.getCellFormat('A1').numberFormat;
      assert.equal(stored, DATE_JA_COMMA);
      ws.updateCellFormat('A2', { numberFormat: stored });
      assert.equal(ws.getCellFormat('A2').numberFormat, 'yyyy/mm/dd,');
    } finally {
      back.dispose();
    }
  });
});

test('a pivot data-field number format reads as typed in the profile locale', async () => {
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
    pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: 0, numberFormat: '0\u3001' });
    assert.equal(pivot.listDataFields()[0].numberFormat, '0,');
    pivot.setDataField(0, { name: 'Sum of Amount', fieldIndex: 1, aggregation: 0, numberFormat: '0\uFF05' });
    assert.equal(pivot.listDataFields()[0].numberFormat, '0%');
  });
});

test('a currency sign reads back as entered and stays apart from the symbol literal under ja-JP', async () => {
  await withWorkbook((wb) => {
    wb.setProfileId('mac-365-ja_JP');
    const currency = wb.ooxml.addNumberFormat('$0');
    assert.equal(wb.ooxml.getNumberFormat(currency), '$0');
    assert.equal(wb.ooxml.addNumberFormat('"$"0'), currency);
    assert.equal(wb.ooxml.addNumberFormat('\uFF040'), currency);
    assert.notEqual(wb.ooxml.addNumberFormat('"\u00A5"0'), currency);
    wb.sheet(0).updateCellFormat('A1', { numberFormat: '$0' });
    assert.equal(wb.sheet(0).getCellFormat('A1').numberFormat, '$0');
    assert.equal(wb.ooxml.getDxf(wb.ooxml.addDxf({ numberFormat: '$0' })).numberFormat, '$0');
  });
});

test('a code that saves alike with a held one takes its id', async () => {
  await withWorkbook((wb) => {
    const held = wb.ooxml.addNumberFormat('d,');
    assert.equal(wb.ooxml.addNumberFormat('d\\,'), held);
    const other = wb.ooxml.addNumberFormat('h\\,');
    assert.equal(wb.ooxml.addNumberFormat('h,'), other);
  });
});

test('formatValue draws the code a built-in id reads as the way a cell on that id shows', async () => {
  await withWorkbook((wb) => {
    wb.setProfileId('mac-365-ja_JP');
    // ja-JP reads id 14 as m/d/yy and shows it as yyyy/m/d.
    assert.equal(wb.ooxml.getNumberFormat(14), 'm/d/yy');
    const ws = wb.sheet(0);
    ws.setNumber(0, 0, 45356.25);
    ws.updateCellFormat('A1', { numberFormat: 'm/d/yy' });
    assert.equal(ws.getCellFormat('A1').numberFormat, 'm/d/yy');
    assert.equal(ws.getDisplayText(0, 0).text, '2024/3/5');
    assert.equal(wb.formatValue(45356.25, 'm/d/yy').text, '2024/3/5');
  });
});
