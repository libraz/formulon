// The apply flags of an xf record: omitted or null takes the table's default, included for a named style and not
// applied for a cell format; a read is always a boolean.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import;
  if (!target) throw new Error(`package.json "exports" has no import target for ${entry}`);
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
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

const GROUPS = ['applyNumberFormat', 'applyFont', 'applyFill', 'applyBorder', 'applyAlignment', 'applyProtection'];
const BASE = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 14 };

function flags(record) {
  return Object.fromEntries(GROUPS.map((k) => [k, record[k]]));
}

function every(value) {
  return Object.fromEntries(GROUPS.map((k) => [k, value]));
}

describe('the apply flags of an xf record take the default of the table it goes to', () => {
  it('includes every group of a named-style xf when the flags are omitted or null', () => {
    withWorkbook((wb) => {
      const omitted = wb.ooxml.addCellStyleXf(BASE);
      assert.deepEqual(flags(wb.ooxml.getCellStyleXf(omitted)), every(true));
      const nulls = wb.ooxml.addCellStyleXf({ ...BASE, ...every(null) });
      assert.deepEqual(flags(wb.ooxml.getCellStyleXf(nulls)), every(true));
    });
  });

  it('applies no group of a cell xf when the flags are omitted or null', () => {
    withWorkbook((wb) => {
      const omitted = wb.ooxml.addCellXf(BASE);
      assert.deepEqual(flags(wb.ooxml.getCellXf(omitted)), every(false));
      const nulls = wb.ooxml.addCellXf({ ...BASE, ...every(null) });
      assert.deepEqual(flags(wb.ooxml.getCellXf(nulls)), every(false));
    });
  });

  it('keeps a stated flag on either table', () => {
    withWorkbook((wb) => {
      const style = wb.ooxml.addCellStyleXf({ ...BASE, applyFont: false });
      assert.deepEqual(flags(wb.ooxml.getCellStyleXf(style)), { ...every(true), applyFont: false });
      const cell = wb.ooxml.addCellXf({ ...BASE, applyFont: true });
      assert.deepEqual(flags(wb.ooxml.getCellXf(cell)), { ...every(false), applyFont: true });
    });
  });

  it('leaves a record unchanged when it is set back as read', () => {
    withWorkbook((wb) => {
      const style = wb.ooxml.addCellStyleXf({ ...BASE, applyFill: false });
      const styleRead = wb.ooxml.getCellStyleXf(style);
      wb.ooxml.setCellStyleXf(style, styleRead);
      assert.deepEqual(wb.ooxml.getCellStyleXf(style), styleRead);
      const cell = wb.ooxml.addCellXf({ ...BASE, applyFill: true });
      const cellRead = wb.ooxml.getCellXf(cell);
      wb.ooxml.setCellXf(cell, cellRead);
      assert.deepEqual(wb.ooxml.getCellXf(cell), cellRead);
    });
  });

  it('refuses a flag that is not a boolean', () => {
    withWorkbook((wb) => {
      assert.throws(() => wb.ooxml.addCellStyleXf({ ...BASE, applyFont: 1 }), TypeError);
      assert.throws(() => wb.ooxml.addCellXf({ ...BASE, applyFont: 2 }), TypeError);
    });
  });
});
