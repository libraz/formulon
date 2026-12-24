// Shape adjustValues key enumeration: own keys only, `undefined` skipped, `null` per mode, on the public entry.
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

function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0));
  } finally {
    wb.dispose();
  }
}

const expectTypeError = (fn) => assert.throws(fn, (e) => e instanceof TypeError, 'expected a TypeError');
const box = { fromRow: 1, fromCol: 1, toRow: 5, toCol: 4 };
const callout = (ws, extra = {}) => ws.addShape({ anchor: box, presetGeometry: 'wedgeRectCallout', ...extra });
const withInherited = (inherited, own) => Object.assign(Object.create(inherited), own);

describe('shape adjustValues key handling', () => {
  it('add applies own keys only, not keys inherited from the prototype', () => {
    withSheet((ws) => {
      const shape = callout(ws, { adjustValues: withInherited({ adj9: 1 }, { adj1: 1000 }) });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 1000 });
    });
  });

  it('update applies own keys only, not keys inherited from the prototype', () => {
    withSheet((ws) => {
      const shape = callout(ws, { adjustValues: { adj1: 1000, adj2: 2000 } });
      shape.update({ adjustValues: withInherited({ adj9: 1, adj2: null }, { adj1: 5000 }) });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 5000, adj2: 2000 });
    });
  });

  it('add skips a key whose value is undefined', () => {
    withSheet((ws) => {
      const shape = callout(ws, { adjustValues: { adj1: 1000, adj2: undefined } });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 1000 });
    });
  });

  it('update keeps a guide whose key value is undefined', () => {
    withSheet((ws) => {
      const shape = callout(ws, { adjustValues: { adj1: 1000, adj2: 2000 } });
      shape.update({ adjustValues: { adj1: undefined, adj2: 3000 } });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 1000, adj2: 3000 });
    });
  });

  it('null clears the guide in update and is a TypeError in add', () => {
    withSheet((ws) => {
      const shape = callout(ws, { adjustValues: { adj1: 1000, adj2: 2000 } });
      shape.update({ adjustValues: { adj2: null } });
      assert.deepEqual(shape.getProperties().adjustValues, { adj1: 1000 });
      expectTypeError(() => callout(ws, { adjustValues: { adj1: null } }));
    });
  });
});
