// A required field of a whole input record given null or left out is a TypeError `<Class>.<method> <path> is
// required` (tools/api/required_field_cases.json, built from tools/api/required_field_baselines.json). Each baseline
// call succeeds, or is refused as its path's `outcome` states. A row of
// tools/api/required_field_pending.json for this binding expects the refusal not to happen yet, and fails once it
// does. FORMULON_NPM_ENTRY selects the staged subpath: "." (default) or "./threads".

import assert from 'node:assert/strict';
import { existsSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import path from 'node:path';
import { describe, it } from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';

const BINDING = 'wasm';

const pkgRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const entry = process.env.FORMULON_NPM_ENTRY ?? '.';

async function loadPackage() {
  const pkg = JSON.parse(await readFile(path.join(pkgRoot, 'package.json'), 'utf8'));
  const target = pkg.exports?.[entry]?.import;
  if (!target) throw new Error(`package.json "exports" has no import target for ${entry}`);
  return import(pathToFileURL(path.resolve(pkgRoot, target)).href);
}

const apiDir = path.resolve(pkgRoot, '..', '..', 'tools', 'api');
const readJson = async (name) => JSON.parse(await readFile(path.join(apiDir, name), 'utf8'));
const CASES = (await readJson('required_field_cases.json')).cases;
const BASELINES = await readJson('required_field_baselines.json');
const PENDING = new Set(
  existsSync(path.join(apiDir, 'required_field_pending.json'))
    ? (await readJson('required_field_pending.json')).pending.map((r) => `${r.case}\u0000${r.binding}`)
    : [],
);

const f = await (await loadPackage()).createFormulon();

/** The objects and values a call's `target` and a `$target` name, on a workbook holding one of each handle. */
function fixture(wb) {
  const ws = wb.sheet(0);
  ws.setText(0, 0, 'Product');
  ws.setNumber(1, 1, 5);
  ws.setText(0, 12, 'Name');
  ws.setText(0, 13, 'Qty');
  const table = ws.addTable({ range: 'M1:N2', name: 'Tbl' });
  const pivotCache = wb.addPivotCache();
  pivotCache.addField('Region');
  pivotCache.addField('Amount');
  pivotCache.addField('Date');
  for (const [region, amount, date] of [
    ['East', 10, new Date(2024, 0, 1)],
    ['West', 30, new Date(2024, 1, 1)],
  ]) {
    const record = pivotCache.addRecord();
    pivotCache.setRecordValue(record, 0, region);
    pivotCache.setRecordValue(record, 1, amount);
    pivotCache.setRecordValue(record, 2, date);
  }
  const pivot = ws.addPivot({ name: 'P', cacheId: pivotCache.cacheId, anchor: 'E1' });
  pivot.setFieldAxis('Region', f.PivotAxis.Row);
  pivot.setFieldAxis('Amount', f.PivotAxis.Value);
  pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 1, aggregation: f.PivotAggregation.Sum });
  const personId = wb.addPerson({ displayName: 'Bob' });
  return {
    workbook: wb,
    sheet: ws,
    'workbook.ooxml': wb.ooxml,
    'sheet.ooxml': ws.ooxml,
    table,
    chart: ws.addChart({ type: f.ChartPlotType.Bar, range: 'Sheet1!$A$1:$B$2' }),
    pivot,
    pivotCache,
    cacheId: pivotCache.cacheId,
    personId,
    threadedCommentId: ws.addThreadedComment({ cell: 'Z9', personId, text: 'hi' }),
    shape: ws.addShape({ presetGeometry: 'rect', anchor: { fromRow: 1, fromCol: 1, toRow: 5, toCol: 4 } }),
    dxfIndex: wb.ooxml.addDxf({ font: { bold: true } }),
  };
}

/** Revives the `$enum`, `$bytes`, `$map`, `$fn` and `$target` forms of the tables. */
function revive(value, fx) {
  if (value === null || typeof value !== 'object') return value;
  if (Array.isArray(value)) return value.map((v) => revive(v, fx));
  if ('$enum' in value) {
    const [type, member] = value.$enum.split('.');
    return f[type][member];
  }
  if ('$bytes' in value) return Buffer.from(value.$bytes, 'base64');
  if ('$map' in value) return new Map(value.$map.map((pair) => revive(pair, fx)));
  if ('$fn' in value) return () => value.$fn;
  if ('$target' in value) return fx[value.$target];
  return Object.fromEntries(Object.entries(value).map(([k, v]) => [k, revive(v, fx)]));
}

/** `root` with `value` installed at the key path `at`, containers made on the way. */
function install(root, at, value) {
  if (at.length === 0) return value;
  const top = root ?? (typeof at[0] === 'number' ? [] : {});
  let node = top;
  for (let i = 0; i < at.length - 1; i += 1) {
    if (node[at[i]] == null || typeof node[at[i]] !== 'object') node[at[i]] = typeof at[i + 1] === 'number' ? [] : {};
    node = node[at[i]];
  }
  node[at[at.length - 1]] = value;
  return top;
}

/** The `paths` section of the case's call for the path of its innermost record, if the call has one. */
const section = (c) => BASELINES.calls[c.call]?.paths?.[c.records[c.records.length - 1].at.join('.')];

/** The argument of a case: each record's baseline (the path's own, else the call's, where one names it) installed at
 *  its `at`, then `keys` nulled or deleted. */
function argument(c, variant) {
  let arg;
  for (const { at, record } of c.records) {
    const baseline =
      section(c)?.records?.[record] ?? BASELINES.calls[c.call]?.records?.[record] ?? BASELINES.records[record];
    assert.ok(baseline, `no baseline for ${record}`);
    arg = install(arg, at, structuredClone(baseline.js));
  }
  if (variant === null) return arg;
  let node = arg;
  for (const key of c.keys.slice(0, -1)) node = node[key];
  const last = c.keys[c.keys.length - 1];
  if (variant === 'null') node[last] = null;
  else delete node[last];
  return arg;
}

/** Calls `c.call` on a fresh workbook with the case's argument; returns the thrown value, or undefined. */
function attempt(c, variant) {
  const wb = f.Workbook.createDefault();
  try {
    const fx = fixture(wb);
    const call = BASELINES.calls[c.call];
    assert.ok(call, `no call baseline for ${c.call}`);
    for (const step of [...(call.before ?? []), ...(section(c)?.before ?? [])]) {
      fx[step.target][step.method](...revive(step.args, fx));
    }
    const args = structuredClone(call.args);
    args[c.position] = argument(c, variant);
    const target = fx[call.target];
    assert.ok(target, `no target ${call.target}`);
    try {
      target[c.call.split('.')[1]](...revive(args, fx));
    } catch (e) {
      return e;
    }
    return undefined;
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const refused = (c, e) => e instanceof TypeError && e.message === c.message;
const describeError = (e) => (e === undefined ? 'no error' : `${e?.name}: ${e?.message}`);

/** What differs between `e` and the outcome `stated` (no error when none is stated), or undefined when nothing does. */
function outcomeMismatch(stated, e) {
  if (stated === undefined) return e === undefined ? undefined : `expected no error, got ${describeError(e)}`;
  if (e?.constructor?.name === stated.type && e.message === stated.message) return undefined;
  return `expected ${stated.type} "${stated.message}", got ${describeError(e)}`;
}

describe('each baseline has its stated outcome', () => {
  it('the outcome check tells a stated refusal from any other outcome', () => {
    const stated = { type: 'RangeError', message: 'refused' };
    assert.equal(outcomeMismatch(stated, new RangeError('refused')), undefined);
    assert.ok(outcomeMismatch(stated, new RangeError('other')));
    assert.ok(outcomeMismatch(stated, new TypeError('refused')));
    assert.ok(outcomeMismatch(stated, undefined));
    assert.equal(outcomeMismatch(undefined, undefined), undefined);
    assert.ok(outcomeMismatch(undefined, new TypeError('refused')));
  });
  const seen = new Set();
  for (const c of CASES) {
    const key = `${c.call} ${JSON.stringify(c.records)}`;
    if (seen.has(key)) continue;
    seen.add(key);
    it(key, () => {
      const mismatch = outcomeMismatch(section(c)?.outcome?.js, attempt(c, null));
      assert.equal(mismatch, undefined, mismatch);
    });
  }
});

describe('a required field given null or left out is required', () => {
  assert.ok(CASES.length > 0, 'the table is empty');
  for (const c of CASES) {
    const pending = PENDING.has(`${c.id}\u0000${BINDING}`);
    it(`${c.id}${pending ? ' (pending)' : ''}`, () => {
      const e = attempt(c, c.case);
      if (pending) {
        assert.ok(!refused(c, e), `${c.id} is refused on ${BINDING}; remove it from required_field_pending.json`);
        return;
      }
      assert.ok(refused(c, e), `${c.case}: expected TypeError "${c.message}", got ${describeError(e)}`);
    });
  }
});
