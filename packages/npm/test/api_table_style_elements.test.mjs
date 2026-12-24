// Table style elements: every element names its type, and a refused style leaves the workbook without it.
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
