// A refusal is led by the public class that owns the method (tools/api/label_owner_cases.json). FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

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
const LABEL_OWNER_CASES = JSON.parse(
  await readFile(path.join(repoRoot, 'tools', 'api', 'label_owner_cases.json'), 'utf8'),
);

const f = await (await loadPackage()).createFormulon();

/** Revives the `{ "$map": [] }` and `{ "$bytes": <base64> }` argument forms of the case table. */
function revive(arg) {
  if (arg === null || typeof arg !== 'object') return arg;
  if ('$map' in arg) return new Map(arg.$map);
  if ('$bytes' in arg) return Buffer.from(arg.$bytes, 'base64');
  return arg;
}

/** The object a case's `target` names, on a workbook that has one of every handle kind. */
function targets(wb) {
  const ws = wb.sheet(0);
  ws.setText(0, 0, 'Product');
  ws.setNumber(1, 1, 5);
  const table = ws.addTable({ range: 'A1:B2', name: 'Tbl' });
  return {
    workbook: wb,
    sheet: ws,
    'workbook.ooxml': wb.ooxml,
    'sheet.ooxml': ws.ooxml,
    picture: ws.addPicture(
      Buffer.from(
        'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==',
        'base64',
      ),
    ),
    chart: ws.addChart({ type: f.ChartPlotType.Bar, range: 'Sheet1!$A$1:$B$2', legend: f.ChartLegendPosition.Right }),
    shape: ws.addShape({
      presetGeometry: 'rect',
      anchor: { kind: f.AnchorKind.OneCell, fromRow: 2, widthEmu: 914400, heightEmu: 457200 },
    }),
    slicer: ws.addSlicer(table, 0, { anchor: { fromRow: 20, fromCol: 3, toRow: 30, toCol: 5 } }),
  };
}

describe('a refusal is led by the public class that owns the method', () => {
  assert.ok(LABEL_OWNER_CASES.cases.length > 0, 'the table is empty');
  for (const c of LABEL_OWNER_CASES.cases) {
    it(`${c.id}`, () => {
      const wb = f.Workbook.createDefault();
      try {
        const object = targets(wb)[c.target];
        assert.ok(object, `${c.id}: no target ${c.target}`);
        assert.throws(
          () => object[c.call](...c.args.map(revive)),
          (e) => {
            assert.ok(e instanceof TypeError, `expected TypeError, got ${e?.name}: ${e?.message}`);
            assert.ok(e.message.startsWith(`${c.label} `), `expected "${c.label} ..." but got: ${e.message}`);
            return true;
          },
        );
      } finally {
        if (!wb.disposed) wb.dispose();
      }
    });
  }
});
