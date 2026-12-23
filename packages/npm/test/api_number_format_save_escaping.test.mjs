// A number format code entered through each setter reads back as entered until a save, and as the file stores it,
// with its literals escaped as Excel writes them, after a save and reload.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

// Each kind's code as entered and as a save stores it.
const CODES = {
  dateComma: ['d,', 'd\\,'],
  leadingColon: [':d', '\\:d'],
  generalPercent: ['General%', 'General\\%'],
  generalTextSection: ['0;0;0;General', '0;0;0'],
};

// A book of the locale with a pivot over A1:B2 whose data field is Sum of Amount.
function bookWithPivot(f, locale) {
  const wb = f.Workbook.createDefault();
  wb.setProfileId(`mac-365-${locale}`);
  const ws = wb.sheet(0);
  ws.setText(0, 0, 'Region');
  ws.setText(0, 1, 'Amount');
  ws.setText(1, 0, 'East');
  ws.setNumber(1, 1, 10);
  ws.setNumber(9, 0, 45356.25);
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
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: 0 });
  return wb;
}

// Applies `code` through the setter and returns a reader of the code the same record holds in a book.
function applyWith(f, wb, name, code) {
  const { ooxml } = wb;
  const ws = wb.sheet(0);
  const pivot = ws.pivot(0);
  const ruleDxf = (b) => b.ooxml.getDxf(b.sheet(0).listCfRules()[0].dxfIndex).numberFormat;
  const rule = (dxfIndex) =>
    ws.addCfRule({ type: f.CfRuleType.Expression, ranges: 'D1:D10', formula1: 'TRUE', dxfIndex });
  switch (name) {
    case 'addNumberFormat': {
      const id = ooxml.addNumberFormat(code);
      // A cell uses the record, which keeps its id through the save.
      ws.updateCellFormat('A10', { numberFormat: code });
      return (b) => b.ooxml.getNumberFormat(id);
    }
    case 'addDxf':
      rule(ooxml.addDxf({ numberFormat: code }));
      return ruleDxf;
    case 'setDxf': {
      const index = ooxml.addDxf({ numberFormat: '0.00' });
      rule(index);
      ooxml.setDxf(index, { numberFormat: code });
      return ruleDxf;
    }
    case 'updateCellFormat':
      ws.updateCellFormat('A10', { numberFormat: code });
      return (b) => b.sheet(0).getCellFormat('A10').numberFormat;
    case 'pivotUpdateField':
      pivot.updateField(1, { numberFormat: code });
      return (b) => b.sheet(0).pivot(0).listFields()[1].numberFormat;
    case 'pivotAddDataField':
      pivot.addDataField({ name: 'Formatted', fieldIndex: 1, aggregation: 0, numberFormat: code });
      return (b) => b.sheet(0).pivot(0).listDataFields().at(-1).numberFormat;
    case 'pivotSetDataField':
      pivot.setDataField(0, { name: 'Sum of Amount', fieldIndex: 1, aggregation: 0, numberFormat: code });
      return (b) => b.sheet(0).pivot(0).listDataFields()[0].numberFormat;
    default:
      throw new Error(name);
  }
}

// Pairwise over setter x container x code x locale. A pivot is read back after an .xlsx save only: an .xlsb
// PivotTable is kept as stored on load and not listed.
const ROWS = [
  ['setDxf', 'xlsb', 'dateComma', 'en_US'],
  ['updateCellFormat', 'xlsb', 'generalTextSection', 'ja_JP'],
  ['pivotUpdateField', 'xlsx', 'dateComma', 'ja_JP'],
  ['setDxf', 'xlsx', 'leadingColon', 'en_US'],
  ['pivotAddDataField', 'xlsx', 'generalPercent', 'en_US'],
  ['updateCellFormat', 'xlsx', 'dateComma', 'en_US'],
  ['addDxf', 'xlsb', 'generalPercent', 'ja_JP'],
  ['pivotSetDataField', 'xlsx', 'dateComma', 'ja_JP'],
  ['addDxf', 'xlsx', 'generalTextSection', 'en_US'],
  ['addNumberFormat', 'xlsb', 'dateComma', 'ja_JP'],
  ['pivotSetDataField', 'xlsx', 'generalPercent', 'en_US'],
  ['addDxf', 'xlsb', 'leadingColon', 'ja_JP'],
  ['setDxf', 'xlsx', 'generalTextSection', 'ja_JP'],
  ['pivotSetDataField', 'xlsx', 'generalTextSection', 'ja_JP'],
  ['updateCellFormat', 'xlsx', 'generalPercent', 'ja_JP'],
  ['pivotAddDataField', 'xlsx', 'generalTextSection', 'ja_JP'],
  ['pivotSetDataField', 'xlsx', 'leadingColon', 'en_US'],
  ['addNumberFormat', 'xlsx', 'generalTextSection', 'en_US'],
  ['pivotAddDataField', 'xlsx', 'dateComma', 'en_US'],
  ['pivotUpdateField', 'xlsx', 'leadingColon', 'en_US'],
  ['addDxf', 'xlsb', 'dateComma', 'ja_JP'],
  ['pivotUpdateField', 'xlsx', 'generalPercent', 'ja_JP'],
  ['setDxf', 'xlsb', 'generalPercent', 'ja_JP'],
  ['updateCellFormat', 'xlsb', 'leadingColon', 'en_US'],
  ['addNumberFormat', 'xlsx', 'generalPercent', 'ja_JP'],
  ['addNumberFormat', 'xlsb', 'leadingColon', 'en_US'],
  ['pivotUpdateField', 'xlsx', 'generalTextSection', 'en_US'],
  ['pivotAddDataField', 'xlsx', 'leadingColon', 'ja_JP'],
];

for (const [name, container, kind, locale] of ROWS) {
  test(`${name} with ${kind} under ${locale}: as entered, then as stored after a ${container} round trip`, async () => {
    const f = await getModule();
    const [entered, stored] = CODES[kind];
    const wb = bookWithPivot(f, locale);
    try {
      const read = applyWith(f, wb, name, entered);
      assert.equal(read(wb), entered);
      const format = container === 'xlsb' ? f.WorkbookFormat.Xlsb : f.WorkbookFormat.Xlsx;
      const back = f.Workbook.load(wb.save(format));
      try {
        assert.equal(read(back), stored);
      } finally {
        back.dispose();
      }
    } finally {
      wb.dispose();
    }
  });
}

test('addNumberFormat returns the record of a held code that saves alike, which reads as it stands', async () => {
  const f = await getModule();
  for (const [held, alike] of [
    ['d\\,', 'd,'],
    ['d,', 'd\\,'],
  ]) {
    const wb = f.Workbook.createDefault();
    try {
      const id = wb.ooxml.addNumberFormat(held);
      assert.equal(wb.ooxml.addNumberFormat(alike), id);
      assert.equal(wb.ooxml.getNumberFormat(id), held);
    } finally {
      wb.dispose();
    }
  }
});
