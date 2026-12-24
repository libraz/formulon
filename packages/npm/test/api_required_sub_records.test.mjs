// A required sub-record left out of an input is a TypeError at its path, the same in every binding: the
// thresholds and fill of a data bar, and the result range of a data table. FORMULON_NPM_ENTRY selects the staged
// subpath: "." (default) or "./threads".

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

/** Runs `body(ws)` on a fresh default workbook and disposes it. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb.sheet(0));
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const dataBar = () => ({
  min: { type: f.CfValueObjectType.Min },
  max: { type: f.CfValueObjectType.Max },
  fill: '#0000FF',
});

describe('a data bar without a required key', () => {
  it('accepts a data bar that gives every required key', () => {
    withSheet((ws) => {
      ws.addCfRule({ type: f.CfRuleType.DataBar, ranges: 'A1:A3', dataBar: dataBar() });
      assert.equal(ws.listCfRules().length, 1);
    });
  });

  for (const key of ['min', 'max', 'fill']) {
    it(`refuses a data bar without ${key} and adds no rule`, () => {
      withSheet((ws) => {
        const bar = dataBar();
        delete bar[key];
        assert.throws(
          () => ws.addCfRule({ type: f.CfRuleType.DataBar, ranges: 'A1:A3', dataBar: bar }),
          (e) => e instanceof TypeError && new RegExp(`dataBar\\.${key} is required`).test(e.message),
        );
        assert.equal(ws.listCfRules().length, 0);
      });
    });
  }
});

describe('a data table without its result range', () => {
  it('names the range by its public key', () => {
    withSheet((ws) => {
      assert.throws(
        () => ws.addDataTable({ range: {}, columnInput: 'A1' }),
        (e) => e instanceof TypeError && /range\.firstRow is required/.test(e.message) && !/rect/.test(e.message),
      );
    });
  });
});
