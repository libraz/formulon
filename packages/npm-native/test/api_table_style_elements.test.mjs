// Table style elements: every element names its type, and a refused style leaves the workbook without it.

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

describe('a table style element', () => {
  it('refuses an element without a type and adds no style', () => {
    const wb = f.Workbook.createDefault();
    try {
      const before = wb.listTableStyles().length;
      assert.throws(
        () =>
          wb.setTableStyle({
            name: 'Untyped',
            elements: [{ type: f.TableStyleElementType.WholeTable }, { size: 1 }],
          }),
        { name: 'TypeError', message: 'Workbook.setTableStyle style.elements[1].type is required' },
      );
      assert.equal(wb.listTableStyles().length, before);
      assert.equal(wb.getTableStyle('Untyped'), null);
    } finally {
      wb.dispose();
    }
  });
});
