// A conditional-format rule added with an inline `format`: the format is stored with the rule in one call, so a
// refused rule leaves no differential format or number format behind. FORMULON_NPM_ENTRY selects the staged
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

const HELD_ID = '{3B4F1C22-0000-4000-8000-0123456789AB}';

/** Runs `body(ws, wb)` on a fresh default workbook holding one rule with `HELD_ID`, and disposes it. */
function withSheet(body) {
  const wb = f.Workbook.createDefault();
  try {
    const ws = wb.sheet(0);
    ws.addCfRule({ type: f.CfRuleType.Expression, ranges: 'A1', formula1: 'TRUE', id: HELD_ID });
    return body(ws, wb);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const counts = (ws, wb) => ({
  rules: ws.listCfRules().length,
  dxfs: wb.ooxml.listDxfs().length,
  numberFormats: wb.ooxml.listNumberFormats().length,
});

let serial = 0;
/** A format no table holds yet: a new number-format code over a solid fill. */
const freshFormat = () => ({
  fill: { pattern: f.FillPattern.Solid, foreground: '#102030' },
  numberFormat: `0"fresh${serial++}"`,
});

const rule = (extra) => ({ type: f.CfRuleType.Expression, ranges: 'B2:C3', formula1: 'TRUE', ...extra });

const refusals = [
  ['empty ranges', () => rule({ ranges: [], format: freshFormat() })],
  [
    'inverted range',
    () => rule({ ranges: [{ firstRow: 5, firstCol: 1, lastRow: 2, lastCol: 1 }], format: freshFormat() }),
  ],
  ['unknown type', () => rule({ type: 99, format: freshFormat() })],
  ['held id', () => rule({ id: HELD_ID, format: freshFormat() }), f.StatusCode.AlreadyExists],
  ['bad id', () => rule({ id: 'sales-rule', format: freshFormat() }), f.StatusCode.InvalidArgument],
  ['formula that does not parse', () => rule({ formula1: '1+', format: freshFormat() })],
  ['format with dxfIndex', () => rule({ dxfIndex: 0, format: freshFormat() }), 'TypeError'],
  ['font size 500', () => rule({ format: { ...freshFormat(), font: { sizePt: 500 } } }), f.StatusCode.InvalidArgument],
  [
    'bad font enum',
    () => rule({ format: { ...freshFormat(), font: { underline: 99 } } }),
    f.StatusCode.InvalidArgument,
  ],
  ['refused number-format code', () => rule({ format: { numberFormat: '0d' } }), f.StatusCode.InvalidArgument],
];

describe('Sheet.addCfRule with an inline format', () => {
  for (const [name, input, expected] of refusals) {
    it(`a refused rule leaves no format behind: ${name}`, () => {
      withSheet((ws, wb) => {
        wb.ooxml.addDxf({ numberFormat: '0"held"' });
        const before = counts(ws, wb);
        assert.throws(
          () => ws.addCfRule(input()),
          (e) => {
            if (expected === 'TypeError') assert.equal(e.name, 'TypeError');
            else if (expected !== undefined) assert.equal(e.code, expected, `code ${e.code}: ${e.message}`);
            return true;
          },
        );
        assert.deepEqual(counts(ws, wb), before);
      });
    });
  }

  it('a full number-format table refuses the rule and keeps every table', () => {
    withSheet((ws, wb) => {
      for (let i = 0; i < 206; i += 1) wb.ooxml.addNumberFormat(`0"c${i}"`);
      const before = counts(ws, wb);
      assert.throws(() => ws.addCfRule(rule({ format: { numberFormat: '0"new"' } })), {
        code: f.StatusCode.PreconditionFailed,
      });
      assert.deepEqual(counts(ws, wb), before);
    });
  });

  it('reports a bad format key under the rule format path', () => {
    withSheet((ws) => {
      assert.throws(() => ws.addCfRule(rule({ format: { font: { sizePt: 'large' } } })), {
        name: 'TypeError',
        message: /rule\.format\.font\.sizePt/,
      });
    });
  });

  it('stores the format and the rule applies it', () => {
    withSheet((ws, wb) => {
      const before = counts(ws, wb);
      const id = ws.addCfRule(rule({ format: { font: { bold: true }, numberFormat: '0.000"u"' } }));
      const after = counts(ws, wb);
      assert.equal(after.rules, before.rules + 1);
      assert.equal(after.dxfs, before.dxfs + 1);
      const added = ws.listCfRules().find((r) => r.id === id);
      assert.equal(added.dxfIndex, before.dxfs);
      const stored = wb.ooxml.getDxf(added.dxfIndex);
      assert.equal(stored.font?.bold, true);
      assert.equal(stored.numberFormat, '0.000"u"');
    });
  });

  it('reuses an identical stored format', () => {
    withSheet((ws, wb) => {
      const format = { numberFormat: '0"g"' };
      const existing = wb.ooxml.addDxf(format);
      const before = counts(ws, wb);
      const id = ws.addCfRule(rule({ format }));
      assert.equal(counts(ws, wb).dxfs, before.dxfs);
      assert.equal(ws.listCfRules().find((r) => r.id === id).dxfIndex, existing);
    });
  });
});
