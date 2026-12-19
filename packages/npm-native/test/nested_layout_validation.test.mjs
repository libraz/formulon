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

const RANGE = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };

function protectionSnapshot(wb) {
  const result = wb.getSheetProtection(0);
  return structuredClone(result);
}

test('sheet protection rejects a narrow nested integer before mutation', () => {
  const wb = addon.Workbook.createDefault();
  try {
    const beforeSpin = protectionSnapshot(wb);
    assert.throws(() => wb.setSheetProtection(0, { spinCount: 2 ** 32 }), RangeError);
    assert.deepEqual(protectionSnapshot(wb), beforeSpin);
  } finally {
    wb.dispose();
  }
});

test('sheet protection stops at a throwing nested getter before native mutation', () => {
  const wb = addon.Workbook.createDefault();
  try {
    const before = protectionSnapshot(wb);
    const spec = { algorithmName: 'SHA-512' };
    Object.defineProperty(spec, 'allowFormatRows', {
      enumerable: true,
      get() {
        throw new Error('protection getter');
      },
    });
    assert.throws(() => wb.setSheetProtection(0, spec), /protection getter/);
    assert.deepEqual(protectionSnapshot(wb), before);
  } finally {
    wb.dispose();
  }
});

test('sheet format defaults stops at a throwing nested getter before native mutation', () => {
  const wb = addon.Workbook.createDefault();
  try {
    const before = wb.getFormatDefaults(0);
    const spec = { defaultColumnWidthChars: 12.5 };
    Object.defineProperty(spec, 'defaultRowHeightPt', {
      enumerable: true,
      get() {
        throw new Error('format getter');
      },
    });
    assert.throws(() => wb.updateFormatDefaults(0, spec), /format getter/);
    assert.deepEqual(wb.getFormatDefaults(0), before);
  } finally {
    wb.dispose();
  }
});

test('cell geometry rejects fractional nested range coordinates before the query', () => {
  const wb = addon.Workbook.createDefault();
  try {
    assert.throws(() => wb.getCellRectPt(0, { ...RANGE, firstRow: 1.5 }, 0), RangeError);
    assert.throws(() => wb.getCellRectPt(0, { ...RANGE, lastCol: Number.NaN }, 0), RangeError);
    const range = {};
    Object.defineProperty(range, 'firstRow', {
      enumerable: true,
      get() {
        throw new Error('geometry getter');
      },
    });
    assert.throws(() => wb.getCellRectPt(0, range, 0), /geometry getter/);
  } finally {
    wb.dispose();
  }
});

test('partial recalc rejects fractional nested viewport coordinates before recalc', () => {
  const wb = addon.Workbook.createDefault();
  try {
    // Under Manual a read does not compute pending cells, so B1 keeping its entry value proves nothing was recalculated.
    wb.setCalcMode(1);
    wb.setNumber(0, 0, 0, 1);
    wb.setFormula(0, 0, 1, '=A1+1');
    wb.setNumber(0, 0, 0, 5);
    assert.throws(() => wb.recalcViewport(0, { ...RANGE, firstRow: 1.5 }), RangeError);
    const viewport = { firstRow: 0, lastRow: 0, firstCol: 0, lastCol: 0 };
    Object.defineProperty(viewport, 'lastCol', {
      enumerable: true,
      get() {
        throw new Error('viewport getter');
      },
    });
    assert.throws(() => wb.recalcViewport(0, viewport), /viewport getter/);
    const value = wb.getValue(0, 0, 1);
    assert.equal(value.kind, 1);
    assert.equal(value.number, 2);
  } finally {
    wb.dispose();
  }
});
