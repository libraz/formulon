// A null element of an array of records is a TypeError naming the element, and the refused call changes nothing
// (tools/api/null_element_cases.json). FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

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

const repoRoot = path.resolve(pkgRoot, '..', '..');
const NULL_ELEMENT_CASES = JSON.parse(
  await readFile(path.join(repoRoot, 'tools', 'api', 'null_element_cases.json'), 'utf8'),
);

const f = await (await loadPackage()).createFormulon();

const max = { type: f.CfValueObjectType.Max };
const pct = (value) => ({ type: f.CfValueObjectType.Percent, value });
const colors = (first) => [first, ...Array.from({ length: 11 }, () => ({ kind: f.ColorKind.Rgb, argb: 0xff000000 }))];

// Each key of the case table places a null at index 0 of the array its case names.
const CALLS = {
  addFill: (wb) => wb.ooxml.addFill({ gradient: { stops: [null] } }),
  setFill: (wb) => wb.ooxml.setFill(0, { gradient: { stops: [null] } }),
  addDxf: (wb) => wb.ooxml.addDxf({ fill: { gradient: { stops: [null] } } }),
  setTableStyle: (wb) => wb.setTableStyle({ name: 'Style1', elements: [null] }),
  setThemeColors: (wb) => wb.setThemeColors({ colors: colors(null) }),
  setCellPhoneticRuns: (_wb, ws) => ws.setCellPhoneticRuns(0, 0, [null]),
  addCfRuleColorScaleThreshold: (_wb, ws) =>
    ws.addCfRule({
      type: f.CfRuleType.ColorScale,
      ranges: 'A1:A5',
      colorScale: { thresholds: [null, max], colors: ['#FF0000', '#00FF00'] },
    }),
  addCfRuleIconSetThreshold: (_wb, ws) =>
    ws.addCfRule({
      type: f.CfRuleType.IconSet,
      ranges: 'A1:A5',
      iconSet: { name: f.IconSetName.ThreeArrows, thresholds: [null, pct('67')] },
    }),
  addCfRuleIconSetIcon: (_wb, ws) =>
    ws.addCfRule({
      type: f.CfRuleType.IconSet,
      ranges: 'A1:A5',
      iconSet: { name: f.IconSetName.ThreeArrows, thresholds: [pct('33'), pct('67')], icons: [null] },
    }),
};

/** Runs `body(wb, ws)` on a fresh default workbook and disposes it. */
function withWorkbook(body) {
  const wb = f.Workbook.createDefault();
  try {
    return body(wb, wb.sheet(0));
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

describe('a null element of an array of records is a TypeError at the element', () => {
  assert.ok(NULL_ELEMENT_CASES.cases.length > 0, 'the table is empty');
  for (const c of NULL_ELEMENT_CASES.cases) {
    it(`${c.id}: ${c.message}`, () => {
      const call = CALLS[c.call];
      assert.ok(call, `${c.id}: no call for ${c.call}`);
      assert.ok(c.message.endsWith(`${c.array}[0] must not be null`), `${c.id}: message does not name ${c.array}[0]`);
      withWorkbook((wb, ws) => {
        assert.throws(
          () => call(wb, ws),
          (e) => {
            assert.ok(e instanceof TypeError, `expected TypeError, got ${e?.name}: ${e?.message}`);
            // The class half of the label differs between the WASM and native facades; the method and path do not.
            assert.equal(e.message.replace(/^\w+\./, ''), c.message.replace(/^\w+\./, ''));
            return true;
          },
        );
      });
    });
  }
});
