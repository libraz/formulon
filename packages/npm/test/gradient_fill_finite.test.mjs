// A gradient fill refuses a non-finite angle, edge or stop position, named by its public path.
// FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import;
  if (!target) throw new Error(`package.json "exports" has no import target for ${entry}`);
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

let formulonPromise;
function getFormulon() {
  formulonPromise ??= loadPackage().then((mod) => mod.createFormulon());
  return formulonPromise;
}

async function withWorkbook(fn) {
  const f = await getFormulon();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

/** `fn` throws an InvalidArgument FormulonError with exactly `message`. */
function refused(f, fn, message) {
  assert.throws(
    fn,
    (e) => {
      assert.equal(e.name, 'FormulonError', `expected a FormulonError, got ${e?.name}: ${e?.message}`);
      assert.equal(e.code, f.StatusCode.InvalidArgument, `code ${e.code} (${e.message})`);
      assert.equal(e.message, message);
      return true;
    },
    message,
  );
}

test('addFill and setFill name the refused gradient member', async () => {
  await withWorkbook((wb, f) => {
    const before = wb.ooxml.listFills().length;
    refused(
      f,
      () => wb.ooxml.addFill({ gradient: { angleDeg: Number.NaN } }),
      'WorkbookOoxml.addFill record.gradient.angleDeg must be finite',
    );
    refused(
      f,
      () => wb.ooxml.setFill(0, { gradient: { stops: [{ position: 0 }, { position: Number.POSITIVE_INFINITY }] } }),
      'WorkbookOoxml.setFill record.gradient.stops[1].position must be finite',
    );
    assert.equal(wb.ooxml.listFills().length, before);
  });
});

test('addDxf and updateCellFormat name the refused gradient member', async () => {
  await withWorkbook((wb, f) => {
    refused(
      f,
      () => wb.ooxml.addDxf({ fill: { gradient: { left: Number.NaN } } }),
      'WorkbookOoxml.addDxf input.fill.gradient.left must be finite',
    );
    refused(
      f,
      () => wb.sheet(0).updateCellFormat('B2', { fill: { gradient: { bottom: Number.POSITIVE_INFINITY } } }),
      'Sheet.updateCellFormat patch.fill.gradient.bottom must be finite',
    );
  });
});
