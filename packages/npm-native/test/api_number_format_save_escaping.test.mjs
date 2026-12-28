// A number format code entered through each setter reads back as entered until a save, and as the file stores it,
// with its literals escaped as Excel writes them and a currency sign as the profile's quoted symbol, after a save
// and reload. A number-format record reads that code in Excel's spelling, which drops some of its backslashes.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

// The symbol a save writes, quoted, for a currency sign under each locale.
const CURRENCY = {
  ja_JP: '\u00a5',
  en_US: '$',
  de_DE: '\u20ac',
  fr_FR: '\u20ac',
  zh_CN: '\u00a5',
  ko_KR: '\u20a9',
  th_TH: '\u0e3f',
  ru_RU: '\u20bd',
  zh_TW: '$',
  it_IT: '\u20ac',
  es_ES: '\u20ac',
  nl_NL: '\u20ac',
  es_MX: '$',
  pt_BR: 'R$',
};
// Each kind's code as entered and as a save stores it, or how the stored code follows the locale.
const CODES = {
  dateComma: ['d,', 'd\\,'],
  leadingColon: [':d', '\\:d'],
  generalPercent: ['General%', 'General\\%'],
  generalTextSection: ['0;0;0;General', '0;0;0'],
  currencySign: ['$0', (locale) => `"${CURRENCY[locale]}"0`],
  twoCurrencySigns: ['$$0', '"\u00a5""\u00a5"0'],
  signedCurrency: ['$0;-$0', '"\u00a5"0;\\-"\u00a5"0'],
};
// A number-format record reads the stored code in Excel's spelling, which drops the backslash before a literal such
// as `-`; a dxf reads the stored code. The kinds whose spelling differs from the stored code:
const SPELLED = { signedCurrency: '"\u00a5"0;-"\u00a5"0' };
const DXF_SETTERS = ['addDxf', 'setDxf'];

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
// PivotTable is kept as stored on load and not listed. The currency kinds go through .xlsx only; locales past ja-JP
// and en-US carry currencySign only, and twoCurrencySigns and signedCurrency are read under ja-JP.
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
  ['pivotUpdateField', 'xlsx', 'currencySign', 'de_DE'],
  ['setDxf', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['setDxf', 'xlsx', 'currencySign', 'es_ES'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'ko_KR'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'zh_TW'],
  ['addDxf', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['pivotAddDataField', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'es_MX'],
  ['pivotUpdateField', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['pivotUpdateField', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['addDxf', 'xlsx', 'currencySign', 'es_ES'],
  ['updateCellFormat', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['updateCellFormat', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'ko_KR'],
  ['addNumberFormat', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'fr_FR'],
  ['addDxf', 'xlsx', 'currencySign', 'it_IT'],
  ['addDxf', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['setDxf', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['setDxf', 'xlsx', 'currencySign', 'ja_JP'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'zh_CN'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'th_TH'],
  ['addNumberFormat', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['pivotSetDataField', 'xlsx', 'signedCurrency', 'ja_JP'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'pt_BR'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'ru_RU'],
  ['addDxf', 'xlsx', 'currencySign', 'nl_NL'],
  ['pivotSetDataField', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'zh_CN'],
  ['addDxf', 'xlsx', 'currencySign', 'ru_RU'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'nl_NL'],
  ['pivotAddDataField', 'xlsx', 'twoCurrencySigns', 'ja_JP'],
  ['setDxf', 'xlsx', 'currencySign', 'nl_NL'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'de_DE'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'en_US'],
  ['addDxf', 'xlsx', 'currencySign', 'fr_FR'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'es_ES'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'ru_RU'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'zh_TW'],
  ['addDxf', 'xlsx', 'currencySign', 'zh_TW'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'zh_TW'],
  ['addDxf', 'xlsx', 'currencySign', 'ko_KR'],
  ['setDxf', 'xlsx', 'currencySign', 'zh_TW'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'it_IT'],
  ['setDxf', 'xlsx', 'currencySign', 'fr_FR'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'zh_TW'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'pt_BR'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'ko_KR'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'it_IT'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'zh_CN'],
  ['setDxf', 'xlsx', 'currencySign', 'it_IT'],
  ['addDxf', 'xlsx', 'currencySign', 'th_TH'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'es_ES'],
  ['setDxf', 'xlsx', 'currencySign', 'de_DE'],
  ['setDxf', 'xlsx', 'currencySign', 'zh_CN'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'nl_NL'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'th_TH'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'fr_FR'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'ru_RU'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'pt_BR'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'th_TH'],
  ['addDxf', 'xlsx', 'currencySign', 'es_MX'],
  ['addDxf', 'xlsx', 'currencySign', 'zh_CN'],
  ['setDxf', 'xlsx', 'currencySign', 'es_MX'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'ko_KR'],
  ['setDxf', 'xlsx', 'currencySign', 'ko_KR'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'es_ES'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'pt_BR'],
  ['setDxf', 'xlsx', 'currencySign', 'pt_BR'],
  ['addDxf', 'xlsx', 'currencySign', 'pt_BR'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'fr_FR'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'es_MX'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'it_IT'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'es_ES'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'zh_TW'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'pt_BR'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'de_DE'],
  ['setDxf', 'xlsx', 'currencySign', 'ru_RU'],
  ['setDxf', 'xlsx', 'currencySign', 'th_TH'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'es_ES'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'it_IT'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'th_TH'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'it_IT'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'ru_RU'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'es_MX'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'fr_FR'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'ko_KR'],
  ['updateCellFormat', 'xlsx', 'currencySign', 'ru_RU'],
  ['addDxf', 'xlsx', 'currencySign', 'de_DE'],
  ['pivotUpdateField', 'xlsx', 'currencySign', 'nl_NL'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'zh_CN'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'zh_CN'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'es_MX'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'nl_NL'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'es_MX'],
  ['pivotAddDataField', 'xlsx', 'currencySign', 'nl_NL'],
  ['pivotSetDataField', 'xlsx', 'currencySign', 'de_DE'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'th_TH'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'de_DE'],
  ['addNumberFormat', 'xlsx', 'currencySign', 'fr_FR'],
];

for (const [name, container, kind, locale] of ROWS) {
  test(`${name} with ${kind} under ${locale}: as entered, then as stored after a ${container} round trip`, async () => {
    const f = await getModule();
    const [entered, saved] = CODES[kind];
    let stored = typeof saved === 'function' ? saved(locale) : saved;
    if (!DXF_SETTERS.includes(name) && kind in SPELLED) {
      stored = SPELLED[kind];
    }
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

// A book of the locale without a pivot.
function bookOf(f, locale) {
  const wb = f.Workbook.createDefault();
  wb.setProfileId(`mac-365-${locale}`);
  return wb;
}

test('under ja-JP a quoted full-width dollar takes the record of $0, which a save leaves as entered', async () => {
  const f = await getModule();
  const wb = bookOf(f, 'ja_JP');
  try {
    const id = wb.ooxml.addNumberFormat('$0');
    assert.equal(wb.ooxml.addNumberFormat('"\uff04"0'), id);
    wb.save(f.WorkbookFormat.Xlsx);
    assert.equal(wb.ooxml.getNumberFormat(id), '$0');
  } finally {
    wb.dispose();
  }
});

test('a dollar sign escaped, after _ or *, bracketed or in longer quoted text is kept as typed', async () => {
  const f = await getModule();
  const wb = bookOf(f, 'ja_JP');
  try {
    const currency = wb.ooxml.addNumberFormat('$0');
    for (const typed of ['"US$"0', '"$ "0', '"$$"0', '_$0', '*$0', '\\$0', '[$$-409]0']) {
      const id = wb.ooxml.addNumberFormat(typed);
      assert.notEqual(id, currency, typed);
      assert.equal(wb.ooxml.getNumberFormat(id), typed);
    }
  } finally {
    wb.dispose();
  }
});

test('under ja-JP the currency code and the quoted yen literal are two records in either order', async () => {
  const f = await getModule();
  for (const literalFirst of [true, false]) {
    const wb = bookOf(f, 'ja_JP');
    try {
      const { ooxml } = wb;
      const literal = literalFirst ? ooxml.addNumberFormat('"\u00a5"0') : undefined;
      const currency = ooxml.addNumberFormat('$0');
      const yen = literal ?? ooxml.addNumberFormat('"\u00a5"0');
      assert.notEqual(yen, currency);
      assert.equal(ooxml.getNumberFormat(yen), '"\u00a5"0');
      assert.equal(ooxml.getNumberFormat(currency), '$0');
    } finally {
      wb.dispose();
    }
  }
});

test('under ja-JP a currency code takes the built-in id whose code it is', async () => {
  const f = await getModule();
  const wb = bookOf(f, 'ja_JP');
  try {
    assert.equal(wb.ooxml.addNumberFormat('$#,##0_);($#,##0)'), 5);
    // The profile renders id 5 this way, but Excel reads id 5 as the code above.
    const id = wb.ooxml.addNumberFormat('$#,##0;$\\-#,##0');
    assert.ok(id >= 164, `id ${id}`);
    // The record reads in Excel's spelling, without the backslash before `-`.
    assert.equal(wb.ooxml.getNumberFormat(id), '$#,##0;$-#,##0');
  } finally {
    wb.dispose();
  }
});

test('an unclosed quote holding the sign is refused, a held quoted yen notwithstanding', async () => {
  const f = await getModule();
  for (const held of [false, true]) {
    const wb = bookOf(f, 'ja_JP');
    try {
      const { ooxml } = wb;
      if (held) ooxml.addNumberFormat('0"\u00a5"');
      const count = ooxml.listNumberFormats().length;
      assert.throws(
        () => ooxml.addNumberFormat('0"$x'),
        (e) => e.name === 'FormulonError' && e.code === f.StatusCode.InvalidArgument,
      );
      assert.equal(ooxml.listNumberFormats().length, count);
    } finally {
      wb.dispose();
    }
  }
});

test('under ja-JP entry reads a full-width yen as a backslash that escapes what follows', async () => {
  const f = await getModule();
  const wb = bookOf(f, 'ja_JP');
  try {
    const id = wb.ooxml.addNumberFormat('\uffe5$0');
    assert.equal(wb.ooxml.getNumberFormat(id), '\\$0');
    assert.equal(wb.ooxml.addNumberFormat('\\$0'), id);
  } finally {
    wb.dispose();
  }
});

test('id 37 reads as a code whose add selects id 37', async () => {
  const f = await getModule();
  for (const locale of ['fr_FR', 'zh_CN', 'ko_KR', 'th_TH', 'zh_TW', 'nl_NL']) {
    const wb = bookOf(f, locale);
    try {
      const code = wb.ooxml.getNumberFormat(37);
      assert.equal(code, '#,##0_);(#,##0)', locale);
      assert.equal(wb.ooxml.addNumberFormat(code), 37, locale);
    } finally {
      wb.dispose();
    }
  }
});
