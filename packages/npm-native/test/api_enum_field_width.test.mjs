// An enum field of an input record crosses into the engine as a signed 32-bit value, like every other enum field.

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');

// The staged entry named by the package's own "main" field.
async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  if (!pkg.main) throw new Error('package.json is missing "main"');
  return import(pathToFileURL(path.resolve(pkgRoot, pkg.main)).href);
}

const f = await (await loadPackage()).createFormulon();

function withWorkbook(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

function expectInvalid(fn) {
  assert.throws(fn, (e) => {
    assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e}`);
    assert.equal(e.code, f.StatusCode.InvalidArgument, `code ${e.code}`);
    return true;
  });
}

/** A pivot over Region / Amount with Region on rows. */
function buildPivot(wb) {
  const ws = wb.sheet(0);
  ws.setText('A1', 'Region');
  ws.setText('B1', 'Amount');
  ws.setText('A2', 'East');
  ws.setNumber('B2', 10);
  const cache = wb.addPivotCache();
  cache.setWorksheetSource({ range: 'A1:B2', sheet: 'Sheet1' });
  for (const name of ['Region', 'Amount']) cache.addField(name);
  cache.addFieldSharedItem(0, 'East');
  const rec = cache.addRecord();
  cache.setRecordValue(rec, 0, 0);
  cache.setRecordValue(rec, 1, 10);
  const pivot = ws.addPivot({ name: 'Pivot1', cacheId: cache.cacheId, anchor: { row: 0, col: 6 } });
  pivot.setFieldAxis('Region', f.PivotAxis.Row);
  return pivot;
}

// Each case writes one enum field; past int32 is a RangeError, below the first member the engine's refusal.
const cases = {
  'a table style element type': (wb, type) => wb.setTableStyle({ name: 'S', elements: [{ type }] }),
  'a fill gradient type': (wb, type) => wb.ooxml.addFill({ gradient: { type } }),
  'a pivot data field aggregation': (wb, aggregation) => buildPivot(wb).addDataField({ fieldIndex: 1, aggregation }),
  'a pivot data field show-as': (wb, showAs) => buildPivot(wb).addDataField({ fieldIndex: 1, showAs }),
  'a pivot filter kind': (wb, kind) => buildPivot(wb).addFilter({ fieldIndex: 0, kind, value: 1 }),
};

describe('an enum field of an input record is a signed 32-bit value', () => {
  for (const [label, write] of Object.entries(cases)) {
    it(`${label} past int32 is a RangeError`, () => {
      withWorkbook((wb) => assert.throws(() => write(wb, 2 ** 31), RangeError));
    });

    it(`${label} below the first member is refused by the engine`, () => {
      withWorkbook((wb) => expectInvalid(() => write(wb, -1)));
    });
  }
});
