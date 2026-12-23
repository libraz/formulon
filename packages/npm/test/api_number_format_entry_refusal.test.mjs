// A new number format code Excel refuses when it is typed into a cell, through every setter that registers a code.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

// Each kind's code and the locales whose entry takes it, as Mac Excel 365 reads a code set through
// Range.NumberFormat. Every kind is used under ja-JP and en-US except rLetterform; lowerExponent and the
// fullWidthLetter, accentedLetter and letterlikeLetter glyphs also under zh-TW and zh-CN, rLetterform under ja-JP,
// zh-TW and zh-CN. The quote-glyph kinds from curlyQuotePair to quoteThenFullWidth are used under every locale here
// except curlyQuotePair under zh-TW and lowQuotePair under zh-TW, zh-CN and ko-KR; ko-KR and de-DE carry only those.
// Kinds whose entry reads their quotes as `"` are used on a fresh book only.
const CODES = {
  mixedDate: '0d',
  lowerExponent: '0e+0',
  upperR: '0R',
  literal: '0"x"',
  fullWidthLetter: '0\uff24',
  accentedLetter: '0\u00e8',
  letterlikeLetter: '0\u210b',
  loneCurlyQuote: '0\u201c',
  thaiDateLetter: '0\u0e1b',
  yenSign: '0\uffe5',
  quotePair: '0\u201ca\u201d',
  rLetterform: '0\u0154',
  cornerQuotePair: '0\u301da\u301d',
  curlyQuotePair: '0\u201da\u201d',
  lowQuotePair: '0\u201ea\u201e',
  fullWidthQuotePair: '0\uff02a\uff02',
  quoteThenCurly: '0"a\u201d',
  curlyThenQuote: '0\u201da"',
  fullWidthThenQuote: '0\uff02a"',
  quoteThenFullWidth: '0"a\uff02',
  mixedLowQuotes: '0\u201ea\u201f',
  unclosedCurlyQuote: '0\u201ca',
};
// The code a taken kind reads back as, where entry rewrites it.
const READ_BACK = Object.fromEntries(
  [
    'cornerQuotePair',
    'curlyQuotePair',
    'lowQuotePair',
    'fullWidthQuotePair',
    'quoteThenCurly',
    'curlyThenQuote',
    'fullWidthThenQuote',
    'quoteThenFullWidth',
  ].map((kind) => [kind, '0"a"']),
);
const TAKEN = {
  mixedDate: [],
  lowerExponent: ['ja_JP', 'zh_TW'],
  upperR: ['en_US'],
  literal: ['ja_JP', 'en_US'],
  fullWidthLetter: [],
  accentedLetter: [],
  letterlikeLetter: [],
  loneCurlyQuote: [],
  thaiDateLetter: [],
  yenSign: ['en_US'],
  quotePair: [],
  rLetterform: ['zh_CN'],
  cornerQuotePair: ['ja_JP', 'en_US'],
  curlyQuotePair: ['ja_JP', 'en_US', 'zh_CN', 'ko_KR', 'de_DE'],
  lowQuotePair: ['ja_JP', 'en_US', 'de_DE'],
  fullWidthQuotePair: ['en_US', 'zh_CN', 'ko_KR', 'de_DE'],
  quoteThenCurly: ['ja_JP', 'zh_TW'],
  curlyThenQuote: ['ja_JP', 'zh_TW'],
  fullWidthThenQuote: ['ja_JP', 'zh_TW', 'zh_CN', 'ko_KR'],
  quoteThenFullWidth: ['zh_CN', 'ko_KR'],
  mixedLowQuotes: [],
  unclosedCurlyQuote: [],
};
// The locales whose entry refuses a kind even over a held code, which entry reads as `0\` under ja-JP.
const REFUSED_WHEN_HELD = { yenSign: ['ja_JP'] };
const customCount = (wb) => wb.ooxml.listNumberFormats().filter((n) => n.numFmtId >= 164).length;

// A book of the locale with a pivot over A1:B2 whose data field is Sum of Amount.
function bookWithPivot(f, locale) {
  const wb = f.Workbook.createDefault();
  wb.setProfileId(`mac-365-${locale}`);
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
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: 0 });
  return wb;
}

// A fresh book, or one loaded from a file whose styles already hold `code` as custom format 164.
function bookInState(f, locale, state, code) {
  const wb = bookWithPivot(f, locale);
  if (state === 'fresh') return wb;
  const numFmt = `<numFmt numFmtId="164" formatCode="${code.replaceAll('"', '&quot;')}"/>`;
  const bytes = rewritePackage(wb.save(f.WorkbookFormat.Xlsx), {
    'xl/styles.xml': (xml) =>
      xml
        .replace(/<numFmts[^>]*\/>|<numFmts[^>]*>[\s\S]*?<\/numFmts>/, '')
        .replace('<fonts', `<numFmts count="1">${numFmt}</numFmts><fonts`),
  });
  wb.dispose();
  const loaded = f.Workbook.load(bytes);
  loaded.setProfileId(`mac-365-${locale}`);
  assert.equal(customCount(loaded), 1);
  return loaded;
}

// Each setter as [apply(code), read the code it now holds, a snapshot a refusal leaves unchanged].
function setter(wb, name) {
  const { ooxml } = wb;
  const ws = wb.sheet(0);
  const pivot = ws.pivot(0);
  const dataFields = () => pivot.listDataFields();
  switch (name) {
    case 'addNumberFormat':
      return [(c) => ooxml.getNumberFormat(ooxml.addNumberFormat(c)), () => customCount(wb)];
    case 'addDxf':
      return [(c) => ooxml.getDxf(ooxml.addDxf({ numberFormat: c })).numberFormat, () => ooxml.listDxfs().length];
    case 'setDxf': {
      const index = ooxml.addDxf({ numberFormat: '0.00' });
      return [
        (c) => {
          ooxml.setDxf(index, { numberFormat: c });
          return ooxml.getDxf(index).numberFormat;
        },
        () => ooxml.getDxf(index).numberFormat,
      ];
    }
    case 'updateCellFormat':
      return [
        (c) => {
          ws.updateCellFormat('A10', { numberFormat: c });
          return ws.getCellFormat('A10').numberFormat;
        },
        () => ws.getCellFormat('A10').numberFormat,
      ];
    case 'pivotUpdateField':
      return [
        (c) => {
          pivot.updateField(1, { numberFormat: c });
          return pivot.listFields()[1].numberFormat;
        },
        () => pivot.listFields()[1].numberFormat,
      ];
    case 'pivotAddDataField':
      return [
        (c) => {
          pivot.addDataField({ name: 'Formatted', fieldIndex: 1, aggregation: 0, numberFormat: c });
          return dataFields().at(-1).numberFormat;
        },
        () => dataFields().length,
      ];
    case 'pivotSetDataField':
      return [
        (c) => {
          pivot.setDataField(0, { name: 'Sum of Amount', fieldIndex: 1, aggregation: 0, numberFormat: c });
          return dataFields()[0].numberFormat;
        },
        () => dataFields()[0].numberFormat,
      ];
    default:
      throw new Error(name);
  }
}

// Pairwise over setter x locale x code x book state, three-wise over locale x code x state, with every pivot setter
// and setDxf given a refused code on a fresh and on a loaded book.
const ROWS = [
  ['setDxf', 'ja_JP', 'mixedDate', 'fresh'],
  ['pivotAddDataField', 'en_US', 'mixedDate', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'mixedDate', 'fresh'],
  ['pivotUpdateField', 'en_US', 'mixedDate', 'fresh'],
  ['pivotAddDataField', 'ja_JP', 'mixedDate', 'loaded'],
  ['pivotSetDataField', 'en_US', 'mixedDate', 'loaded'],
  ['pivotUpdateField', 'ja_JP', 'mixedDate', 'loaded'],
  ['setDxf', 'en_US', 'mixedDate', 'loaded'],
  ['updateCellFormat', 'ja_JP', 'upperR', 'loaded'],
  ['updateCellFormat', 'en_US', 'mixedDate', 'fresh'],
  ['pivotSetDataField', 'en_US', 'upperR', 'fresh'],
  ['addNumberFormat', 'ja_JP', 'lowerExponent', 'loaded'],
  ['pivotUpdateField', 'en_US', 'upperR', 'loaded'],
  ['pivotSetDataField', 'zh_TW', 'lowerExponent', 'loaded'],
  ['addDxf', 'zh_CN', 'lowerExponent', 'fresh'],
  ['pivotUpdateField', 'zh_CN', 'lowerExponent', 'loaded'],
  ['pivotUpdateField', 'zh_TW', 'lowerExponent', 'fresh'],
  ['addDxf', 'ja_JP', 'literal', 'loaded'],
  ['setDxf', 'en_US', 'lowerExponent', 'loaded'],
  ['addNumberFormat', 'zh_TW', 'lowerExponent', 'fresh'],
  ['pivotAddDataField', 'zh_CN', 'lowerExponent', 'fresh'],
  ['pivotAddDataField', 'en_US', 'literal', 'fresh'],
  ['setDxf', 'zh_CN', 'lowerExponent', 'loaded'],
  ['updateCellFormat', 'zh_CN', 'lowerExponent', 'loaded'],
  ['setDxf', 'zh_TW', 'lowerExponent', 'fresh'],
  ['pivotAddDataField', 'zh_TW', 'lowerExponent', 'loaded'],
  ['pivotSetDataField', 'en_US', 'literal', 'loaded'],
  ['addDxf', 'ja_JP', 'mixedDate', 'loaded'],
  ['addNumberFormat', 'en_US', 'mixedDate', 'fresh'],
  ['updateCellFormat', 'zh_TW', 'lowerExponent', 'fresh'],
  ['addNumberFormat', 'ja_JP', 'literal', 'loaded'],
  ['updateCellFormat', 'en_US', 'literal', 'loaded'],
  ['addDxf', 'zh_TW', 'lowerExponent', 'loaded'],
  ['addDxf', 'en_US', 'mixedDate', 'fresh'],
  ['setDxf', 'en_US', 'literal', 'loaded'],
  ['pivotUpdateField', 'en_US', 'literal', 'loaded'],
  ['pivotAddDataField', 'ja_JP', 'literal', 'fresh'],
  ['pivotAddDataField', 'ja_JP', 'upperR', 'fresh'],
  ['setDxf', 'en_US', 'upperR', 'loaded'],
  ['pivotSetDataField', 'ja_JP', 'lowerExponent', 'fresh'],
  ['addNumberFormat', 'en_US', 'upperR', 'fresh'],
  ['addNumberFormat', 'zh_CN', 'lowerExponent', 'fresh'],
  ['addDxf', 'en_US', 'lowerExponent', 'fresh'],
  ['addDxf', 'en_US', 'upperR', 'fresh'],
  ['pivotSetDataField', 'zh_CN', 'lowerExponent', 'fresh'],
  ['pivotUpdateField', 'ja_JP', 'loneCurlyQuote', 'fresh'],
  ['setDxf', 'zh_TW', 'accentedLetter', 'fresh'],
  ['pivotAddDataField', 'en_US', 'fullWidthLetter', 'fresh'],
  ['pivotUpdateField', 'en_US', 'thaiDateLetter', 'fresh'],
  ['addDxf', 'ja_JP', 'yenSign', 'fresh'],
  ['pivotAddDataField', 'en_US', 'accentedLetter', 'loaded'],
  ['pivotAddDataField', 'zh_TW', 'rLetterform', 'loaded'],
  ['pivotSetDataField', 'zh_TW', 'fullWidthLetter', 'loaded'],
  ['pivotAddDataField', 'en_US', 'loneCurlyQuote', 'loaded'],
  ['updateCellFormat', 'zh_TW', 'letterlikeLetter', 'loaded'],
  ['pivotSetDataField', 'ja_JP', 'thaiDateLetter', 'loaded'],
  ['pivotSetDataField', 'zh_TW', 'rLetterform', 'fresh'],
  ['pivotUpdateField', 'en_US', 'yenSign', 'loaded'],
  ['addDxf', 'ja_JP', 'fullWidthLetter', 'fresh'],
  ['pivotAddDataField', 'en_US', 'letterlikeLetter', 'fresh'],
  ['addNumberFormat', 'zh_CN', 'fullWidthLetter', 'loaded'],
  ['pivotAddDataField', 'ja_JP', 'quotePair', 'loaded'],
  ['updateCellFormat', 'zh_CN', 'rLetterform', 'fresh'],
  ['pivotUpdateField', 'zh_CN', 'accentedLetter', 'loaded'],
  ['updateCellFormat', 'en_US', 'fullWidthLetter', 'loaded'],
  ['pivotAddDataField', 'ja_JP', 'thaiDateLetter', 'fresh'],
  ['pivotUpdateField', 'en_US', 'quotePair', 'loaded'],
  ['pivotSetDataField', 'ja_JP', 'loneCurlyQuote', 'loaded'],
  ['addNumberFormat', 'ja_JP', 'rLetterform', 'loaded'],
  ['updateCellFormat', 'en_US', 'quotePair', 'fresh'],
  ['pivotUpdateField', 'zh_TW', 'fullWidthLetter', 'fresh'],
  ['pivotSetDataField', 'zh_TW', 'letterlikeLetter', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'accentedLetter', 'fresh'],
  ['addDxf', 'ja_JP', 'quotePair', 'loaded'],
  ['setDxf', 'zh_CN', 'letterlikeLetter', 'fresh'],
  ['addDxf', 'en_US', 'accentedLetter', 'fresh'],
  ['updateCellFormat', 'zh_CN', 'rLetterform', 'loaded'],
  ['addDxf', 'ja_JP', 'loneCurlyQuote', 'loaded'],
  ['pivotAddDataField', 'zh_TW', 'accentedLetter', 'loaded'],
  ['addNumberFormat', 'en_US', 'thaiDateLetter', 'loaded'],
  ['updateCellFormat', 'ja_JP', 'accentedLetter', 'loaded'],
  ['updateCellFormat', 'zh_CN', 'letterlikeLetter', 'loaded'],
  ['updateCellFormat', 'en_US', 'loneCurlyQuote', 'fresh'],
  ['updateCellFormat', 'en_US', 'yenSign', 'fresh'],
  ['setDxf', 'en_US', 'quotePair', 'loaded'],
  ['setDxf', 'zh_CN', 'fullWidthLetter', 'loaded'],
  ['addNumberFormat', 'zh_TW', 'accentedLetter', 'loaded'],
  ['setDxf', 'ja_JP', 'thaiDateLetter', 'loaded'],
  ['pivotUpdateField', 'ja_JP', 'letterlikeLetter', 'fresh'],
  ['setDxf', 'zh_CN', 'rLetterform', 'loaded'],
  ['addNumberFormat', 'en_US', 'letterlikeLetter', 'loaded'],
  ['addNumberFormat', 'ja_JP', 'quotePair', 'fresh'],
  ['pivotUpdateField', 'ja_JP', 'rLetterform', 'fresh'],
  ['pivotAddDataField', 'ja_JP', 'fullWidthLetter', 'loaded'],
  ['setDxf', 'ja_JP', 'loneCurlyQuote', 'fresh'],
  ['pivotAddDataField', 'ja_JP', 'yenSign', 'loaded'],
  ['updateCellFormat', 'en_US', 'thaiDateLetter', 'fresh'],
  ['addNumberFormat', 'en_US', 'yenSign', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'quotePair', 'loaded'],
  ['addDxf', 'zh_TW', 'letterlikeLetter', 'loaded'],
  ['addDxf', 'zh_CN', 'fullWidthLetter', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'yenSign', 'fresh'],
  ['setDxf', 'zh_CN', 'accentedLetter', 'fresh'],
  ['addNumberFormat', 'ja_JP', 'loneCurlyQuote', 'loaded'],
  ['setDxf', 'en_US', 'yenSign', 'fresh'],
  ['pivotUpdateField', 'ja_JP', 'letterlikeLetter', 'loaded'],
  ['addDxf', 'ja_JP', 'rLetterform', 'fresh'],
  ['addDxf', 'en_US', 'thaiDateLetter', 'fresh'],
  ['pivotUpdateField', 'en_US', 'cornerQuotePair', 'fresh'],
  ['addDxf', 'en_US', 'cornerQuotePair', 'fresh'],
  ['addNumberFormat', 'ja_JP', 'cornerQuotePair', 'fresh'],
  ['updateCellFormat', 'en_US', 'cornerQuotePair', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'cornerQuotePair', 'fresh'],
  ['setDxf', 'en_US', 'cornerQuotePair', 'fresh'],
  ['pivotAddDataField', 'en_US', 'cornerQuotePair', 'fresh'],
  ['addNumberFormat', 'en_US', 'mixedLowQuotes', 'loaded'],
  ['addNumberFormat', 'de_DE', 'quoteThenFullWidth', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'quoteThenFullWidth', 'fresh'],
  ['setDxf', 'ko_KR', 'quoteThenCurly', 'fresh'],
  ['addDxf', 'de_DE', 'curlyQuotePair', 'fresh'],
  ['pivotAddDataField', 'zh_CN', 'fullWidthQuotePair', 'fresh'],
  ['pivotAddDataField', 'de_DE', 'fullWidthThenQuote', 'fresh'],
  ['updateCellFormat', 'ko_KR', 'curlyQuotePair', 'fresh'],
  ['addDxf', 'ko_KR', 'quoteThenFullWidth', 'fresh'],
  ['addDxf', 'en_US', 'unclosedCurlyQuote', 'loaded'],
  ['pivotSetDataField', 'ja_JP', 'mixedLowQuotes', 'loaded'],
  ['pivotUpdateField', 'zh_TW', 'curlyThenQuote', 'fresh'],
  ['pivotAddDataField', 'ko_KR', 'curlyThenQuote', 'fresh'],
  ['addNumberFormat', 'ja_JP', 'quoteThenCurly', 'fresh'],
  ['addDxf', 'zh_TW', 'quoteThenCurly', 'fresh'],
  ['addDxf', 'en_US', 'mixedLowQuotes', 'loaded'],
  ['addDxf', 'zh_CN', 'curlyThenQuote', 'fresh'],
  ['updateCellFormat', 'zh_TW', 'fullWidthThenQuote', 'fresh'],
  ['updateCellFormat', 'de_DE', 'lowQuotePair', 'fresh'],
  ['setDxf', 'zh_TW', 'fullWidthQuotePair', 'fresh'],
  ['pivotUpdateField', 'zh_TW', 'quoteThenFullWidth', 'fresh'],
  ['pivotSetDataField', 'ko_KR', 'fullWidthQuotePair', 'fresh'],
  ['updateCellFormat', 'zh_CN', 'quoteThenCurly', 'fresh'],
  ['updateCellFormat', 'en_US', 'mixedLowQuotes', 'loaded'],
  ['addNumberFormat', 'ko_KR', 'fullWidthThenQuote', 'fresh'],
  ['addNumberFormat', 'zh_CN', 'curlyQuotePair', 'fresh'],
  ['pivotUpdateField', 'de_DE', 'quoteThenCurly', 'fresh'],
  ['updateCellFormat', 'de_DE', 'fullWidthQuotePair', 'fresh'],
  ['updateCellFormat', 'ja_JP', 'unclosedCurlyQuote', 'fresh'],
  ['pivotAddDataField', 'ja_JP', 'mixedLowQuotes', 'fresh'],
  ['addDxf', 'ja_JP', 'fullWidthQuotePair', 'fresh'],
  ['pivotUpdateField', 'ko_KR', 'fullWidthQuotePair', 'fresh'],
  ['addNumberFormat', 'en_US', 'fullWidthQuotePair', 'fresh'],
  ['updateCellFormat', 'zh_CN', 'quoteThenFullWidth', 'fresh'],
  ['pivotSetDataField', 'ja_JP', 'unclosedCurlyQuote', 'loaded'],
  ['pivotAddDataField', 'en_US', 'lowQuotePair', 'fresh'],
  ['updateCellFormat', 'en_US', 'curlyThenQuote', 'fresh'],
  ['pivotUpdateField', 'ja_JP', 'lowQuotePair', 'fresh'],
  ['pivotSetDataField', 'en_US', 'curlyQuotePair', 'fresh'],
  ['pivotUpdateField', 'ja_JP', 'curlyQuotePair', 'fresh'],
  ['pivotUpdateField', 'de_DE', 'curlyThenQuote', 'fresh'],
  ['addDxf', 'de_DE', 'lowQuotePair', 'fresh'],
  ['setDxf', 'ja_JP', 'curlyThenQuote', 'fresh'],
  ['pivotSetDataField', 'de_DE', 'lowQuotePair', 'fresh'],
  ['pivotAddDataField', 'ko_KR', 'quoteThenFullWidth', 'fresh'],
  ['addNumberFormat', 'ja_JP', 'unclosedCurlyQuote', 'loaded'],
  ['pivotUpdateField', 'zh_CN', 'fullWidthThenQuote', 'fresh'],
  ['setDxf', 'de_DE', 'fullWidthThenQuote', 'fresh'],
  ['addNumberFormat', 'de_DE', 'lowQuotePair', 'fresh'],
  ['addDxf', 'ja_JP', 'fullWidthThenQuote', 'fresh'],
  ['pivotAddDataField', 'ko_KR', 'quoteThenCurly', 'fresh'],
  ['pivotSetDataField', 'en_US', 'fullWidthThenQuote', 'fresh'],
  ['addNumberFormat', 'zh_CN', 'curlyThenQuote', 'fresh'],
  ['setDxf', 'ja_JP', 'curlyQuotePair', 'fresh'],
  ['pivotSetDataField', 'zh_TW', 'curlyThenQuote', 'fresh'],
  ['pivotAddDataField', 'en_US', 'unclosedCurlyQuote', 'loaded'],
  ['addDxf', 'en_US', 'quoteThenFullWidth', 'fresh'],
  ['pivotAddDataField', 'de_DE', 'curlyQuotePair', 'fresh'],
  ['addDxf', 'en_US', 'quoteThenCurly', 'fresh'],
  ['pivotSetDataField', 'en_US', 'mixedLowQuotes', 'fresh'],
  ['pivotSetDataField', 'en_US', 'quoteThenCurly', 'fresh'],
  ['setDxf', 'de_DE', 'quoteThenFullWidth', 'fresh'],
  ['pivotUpdateField', 'en_US', 'mixedLowQuotes', 'loaded'],
  ['setDxf', 'ja_JP', 'mixedLowQuotes', 'loaded'],
  ['setDxf', 'en_US', 'unclosedCurlyQuote', 'loaded'],
  ['pivotUpdateField', 'en_US', 'unclosedCurlyQuote', 'fresh'],
  ['setDxf', 'de_DE', 'lowQuotePair', 'fresh'],
];

for (const [name, locale, kind, state] of ROWS) {
  const refused =
    !TAKEN[kind].includes(locale) && (state === 'fresh' || (REFUSED_WHEN_HELD[kind] ?? []).includes(locale));
  test(`${name} with ${kind} under ${locale} on a ${state} book: ${refused ? 'refused' : 'accepted'}`, async () => {
    const f = await getModule();
    const code = CODES[kind];
    const wb = bookInState(f, locale, state, code);
    try {
      const [apply, snapshot] = setter(wb, name);
      const count = customCount(wb);
      if (refused) {
        const before = snapshot();
        assert.throws(
          () => apply(code),
          (e) => e.name === 'FormulonError' && e.code === f.StatusCode.InvalidArgument,
        );
        assert.deepEqual(snapshot(), before);
        assert.equal(customCount(wb), count);
      } else {
        // A held code resolves to its record; a new one Excel takes is appended.
        assert.equal(apply(code), READ_BACK[kind] ?? code);
        assert.equal(customCount(wb), state === 'fresh' ? count + 1 : count);
      }
    } finally {
      wb.dispose();
    }
  });
}
