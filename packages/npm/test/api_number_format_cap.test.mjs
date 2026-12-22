// The 206 custom number formats a workbook takes, through every setter that registers a code.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

const CAP = 206;
const LOADED = CAP + 4;
// The code each kind passes, and the code it reads back as when accepted.
const CODES = {
  new: ['0"new"', '0"new"'],
  registered: ['0"c1"', '0"c1"'],
  builtin: ['0.00', '0.00'],
  localeSpelling: ['0\u3001', '0,'],
};
// The custom codes a book holds: 0, first, then 0"c<n>".
const customCode = (i) => (i === 0 ? '0,' : `0"c${i}"`);
const customCount = (wb) => wb.ooxml.listNumberFormats().filter((n) => n.numFmtId >= 164).length;

// A ja-JP book with a pivot over A1:B2 whose data field is Sum of Amount.
function bookWithPivot(f) {
  const wb = f.Workbook.createDefault();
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
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: 0 });
  return wb;
}

function bookInState(f, state) {
  const wb = bookWithPivot(f);
  if (state !== 'loadedOverCap') {
    const target = state === 'atCap' ? CAP : CAP - 1;
    for (let i = 0; customCount(wb) < target; i += 1) wb.ooxml.addNumberFormat(customCode(i));
    assert.equal(customCount(wb), target);
    return wb;
  }
  // A file holding more custom codes than the cap, which a setter cannot build.
  const numFmts = Array.from(
    { length: LOADED },
    (_, i) => `<numFmt numFmtId="${164 + i}" formatCode="${customCode(i).replaceAll('"', '&quot;')}"/>`,
  ).join('');
  const bytes = rewritePackage(wb.save(f.WorkbookFormat.Xlsx), {
    'xl/styles.xml': (xml) =>
      xml
        .replace(/<numFmts[^>]*\/>|<numFmts[^>]*>[\s\S]*?<\/numFmts>/, '')
        .replace('<fonts', `<numFmts count="${LOADED}">${numFmts}</numFmts><fonts`),
  });
  wb.dispose();
  const loaded = f.Workbook.load(bytes);
  loaded.setProfileId('mac-365-ja_JP');
  assert.equal(customCount(loaded), LOADED);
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
          pivot.addDataField({ name: 'Capped', fieldIndex: 1, aggregation: 0, numberFormat: c });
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

// Pairwise over setter x code x book state, with every pivot setter and updateCellFormat given a new code at the cap.
const ROWS = [
  ['updateCellFormat', 'new', 'atCap'],
  ['pivotUpdateField', 'new', 'atCap'],
  ['pivotAddDataField', 'new', 'atCap'],
  ['pivotSetDataField', 'new', 'atCap'],
  ['addNumberFormat', 'new', 'belowCap'],
  ['pivotSetDataField', 'builtin', 'belowCap'],
  ['updateCellFormat', 'builtin', 'loadedOverCap'],
  ['pivotUpdateField', 'localeSpelling', 'belowCap'],
  ['pivotSetDataField', 'registered', 'loadedOverCap'],
  ['addDxf', 'new', 'loadedOverCap'],
  ['addDxf', 'builtin', 'atCap'],
  ['pivotUpdateField', 'builtin', 'loadedOverCap'],
  ['updateCellFormat', 'localeSpelling', 'atCap'],
  ['addNumberFormat', 'registered', 'atCap'],
  ['addNumberFormat', 'localeSpelling', 'atCap'],
  ['pivotSetDataField', 'localeSpelling', 'loadedOverCap'],
  ['addNumberFormat', 'builtin', 'loadedOverCap'],
  ['pivotAddDataField', 'new', 'loadedOverCap'],
  ['addDxf', 'registered', 'belowCap'],
  ['updateCellFormat', 'registered', 'loadedOverCap'],
  ['pivotAddDataField', 'builtin', 'belowCap'],
  ['pivotUpdateField', 'registered', 'atCap'],
  ['pivotAddDataField', 'registered', 'atCap'],
  ['pivotAddDataField', 'localeSpelling', 'belowCap'],
  ['addDxf', 'localeSpelling', 'belowCap'],
  ['updateCellFormat', 'new', 'belowCap'],
];

test('a loaded book over the cap keeps every code, and a loaded code resolves to its own record', async () => {
  const f = await getModule();
  const wb = bookInState(f, 'loadedOverCap');
  try {
    assert.equal(wb.ooxml.addNumberFormat('0"c1"'), 165);
    assert.equal(wb.ooxml.addNumberFormat('0\u3001'), 164);
    assert.equal(customCount(wb), LOADED);
  } finally {
    wb.dispose();
  }
});

for (const [name, kind, state] of ROWS) {
  const refused = kind === 'new' && state !== 'belowCap';
  test(`${name} with a ${kind} code on a book ${state}: ${refused ? 'refused' : 'accepted'}`, async () => {
    const f = await getModule();
    const wb = bookInState(f, state);
    try {
      const [apply, snapshot] = setter(wb, name);
      const [code, readBack] = CODES[kind];
      const count = customCount(wb);
      if (refused) {
        const before = snapshot();
        assert.throws(
          () => apply(code),
          (e) => e.name === 'FormulonError' && e.code === f.StatusCode.PreconditionFailed,
        );
        assert.deepEqual(snapshot(), before);
        assert.equal(customCount(wb), count);
      } else {
        assert.equal(apply(code), readBack);
        assert.equal(customCount(wb), kind === 'new' ? count + 1 : count);
      }
    } finally {
      wb.dispose();
    }
  });
}
