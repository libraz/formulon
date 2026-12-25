// The options argument of restoreDrawing, addImage, parseReference, localizeFormula and canonicalizeFormula: an
// array is a TypeError, and null or undefined is the same as omitting it.

import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';
import { FormulonError } from '../dist/common.mjs';

const testDir = path.dirname(fileURLToPath(import.meta.url));
const addonPath =
  process.env.FORMULON_NODE_ADDON ??
  [
    path.resolve(testDir, '..', 'dist', 'prebuilds', `${process.platform}-${process.arch}`, 'formulon.node'),
    path.resolve(testDir, '..', 'dist', 'formulon.node'),
    path.resolve(testDir, '..', 'formulon.node'),
  ].find((candidate) => existsSync(candidate));
assert.ok(addonPath, 'native addon not found; set FORMULON_NODE_ADDON or stage dist/formulon.node');
const addon = createRequire(import.meta.url)(addonPath);
addon.__setErrorClass(FormulonError);

const PNG_1X1 = Uint8Array.from(
  atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='),
  (c) => c.charCodeAt(0),
);

function withWorkbook(fn) {
  const wb = addon.Workbook.createDefault();
  try {
    return fn(wb);
  } finally {
    wb.dispose();
  }
}

const NOT_OBJECT = /options must be an object/;

function refused(fn) {
  assert.throws(fn, (e) => {
    assert.ok(e instanceof TypeError, `expected a TypeError, got ${e}`);
    assert.match(e.message, NOT_OBJECT);
    return true;
  });
}

test('an array options argument is a TypeError on every options-taking call', () => {
  withWorkbook((wb) => {
    refused(() => wb.addImage(0, Uint8Array.from(PNG_1X1), []));
    refused(() => wb.restoreDrawing(0, Uint8Array.from(PNG_1X1), []));
    refused(() => wb.parseReference('A1', []));
    refused(() => addon.localizeFormula('=SUM(A1)', 'win-365-en_US', []));
    refused(() => addon.canonicalizeFormula('=SUM(A1)', 'win-365-en_US', []));
  });
});

for (const [label, absent] of [
  ['null', null],
  ['undefined', undefined],
]) {
  test(`addImage and restoreDrawing take ${label} options as none`, () => {
    withWorkbook((wb) => {
      const id = wb.addImage(0, Uint8Array.from(PNG_1X1), absent);
      assert.deepEqual(wb.getPicture(0, id).bytes, PNG_1X1);
      const restored = wb.restoreDrawing(0, wb.snapshotDrawing(0, id), absent);
      assert.equal(restored, id);
    });
  });
}

test('a function in a record position is a TypeError, and a class instance is a record', () => {
  withWorkbook((wb) => {
    const fn = () => {};
    refused(() => wb.parseReference('A1', fn));
    refused(() => addon.localizeFormula('=SUM(A1)', 'win-365-en_US', fn));
    assert.throws(
      () => wb.resolveColor(fn, 0),
      (e) => e instanceof TypeError && /^Workbook\.resolveColor spec must be an object$/.test(e.message),
    );
    assert.throws(
      () => wb.addHostFunction(fn, {}),
      (e) => e instanceof TypeError && /must be an object$/.test(e.message),
    );
    assert.throws(
      () => wb.addHostFunction({ name: 'HOSTFN', params: [fn] }, {}),
      (e) => e instanceof TypeError && /must be an object$/.test(e.message),
    );
    class Options {}
    assert.ok(wb.parseReference('A1', new Options()));
  });
});

test('a nullish required record is required, and a null array element must not be null', () => {
  withWorkbook((wb) => {
    const thrownBy = (fn, pattern) =>
      assert.throws(fn, (e) => {
        assert.ok(e instanceof TypeError, `expected a TypeError, got ${e}`);
        assert.match(e.message, pattern);
        return true;
      });
    const callback = () => 0;
    const rect = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };
    for (const absent of [null, undefined]) {
      thrownBy(() => wb.resolveColor(absent, 0), /^Workbook\.resolveColor spec is required$/);
      thrownBy(() => wb.recalcViewport(0, absent), / is required$/);
      thrownBy(() => wb.addHostFunction(absent, callback), / input is required$/);
      thrownBy(() => wb.updateCellFormat(0, rect, absent), / is required$/);
      thrownBy(() => wb.setSelection(0, { active: absent }), /\.active is required$/);
    }
    thrownBy(() => wb.setAutoFilter(0, undefined), / filter is required$/);
    thrownBy(() => wb.setHyperlink(0, undefined), / link is required$/);
    thrownBy(() => wb.setSelection(0, { active: 5 }), /\.active must be an object$/);
    thrownBy(() => wb.setAutoFilter(0, 5), / must be an object$/);
    thrownBy(() => wb.addHostFunction({ name: 'HOSTNULL', params: [null], mode: 0 }, callback), / must not be null$/);
  });
});
