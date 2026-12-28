// Contract of the raw native addon (no JS facade): record-carrying calls,
// formula syntax errors with their position, colour specs and tab colours.

import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

const testDir = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(testDir, '..', '..', '..');
const addonPath =
  process.env.FORMULON_NODE_ADDON ??
  [
    path.resolve(repoRoot, 'build', 'bin', 'formulon.node'),
    path.resolve(testDir, '..', 'dist', 'prebuilds', `${process.platform}-${process.arch}`, 'formulon.node'),
    path.resolve(testDir, '..', 'dist', 'formulon.node'),
  ].find((candidate) => existsSync(candidate));
assert.ok(addonPath, 'native addon not found; set FORMULON_NODE_ADDON or run `make node-native`');
const addon = createRequire(import.meta.url)(addonPath);

/** Records exactly the arguments the addon constructs its error with. */
class RawError extends Error {
  constructor(code, message, context, parseError) {
    super(message);
    this.code = code;
    this.context = context;
    this.parseError = parseError;
  }
}
addon.__setErrorClass(RawError);

const kColorNone = 0;
const kColorRgb = 1;
const kColorTheme = 2;

/** `FM_PARSE_ERROR_CODE_<UPPER_SNAKE>` values keyed by their PascalCase name. */
function parseErrorCodes() {
  const header = readFileSync(path.join(repoRoot, 'src', 'c_api', 'formulon_c.h'), 'utf8');
  const codes = new Map();
  for (const m of header.matchAll(/^\s*FM_PARSE_ERROR_CODE_(\w+) = (\d+),?/gm)) {
    const pascal = m[1]
      .toLowerCase()
      .split('_')
      .map((w) => w[0].toUpperCase() + w.slice(1))
      .join('');
    codes.set(pascal, Number(m[2]));
  }
  return codes;
}

/** Measured syntax-error rows with a pinned position for the cell entries. */
function positionedCases() {
  const table = JSON.parse(readFileSync(path.join(repoRoot, 'tools', 'api', 'parse_error_cases.json'), 'utf8'));
  return table.cases.filter(
    (c) => (c.entry === 'set_formula' || c.entry === 'evaluate_formula') && c.start !== null && c.formula !== undefined,
  );
}

function withWorkbook(body) {
  const wb = addon.Workbook.createDefault();
  try {
    body(wb);
  } finally {
    wb.dispose();
  }
}

function thrown(call) {
  try {
    call();
  } catch (error) {
    return error;
  }
  assert.fail('expected the call to throw');
}

test('record-carrying calls round-trip through struct_size-bearing records', () => {
  withWorkbook((wb) => {
    wb.updateIterative({ enabled: true, maxIterations: 37, maxChange: 0.25 });
    assert.deepEqual(wb.getIterative(), { enabled: true, maxIterations: 37, maxChange: 0.25 });

    const person = {
      id: '{0A1B2C3D-0000-4000-8000-000000000001}',
      displayName: 'Alice',
      userId: 'alice@example.com',
      providerId: 'AD',
    };
    wb.addPerson(person);
    assert.deepEqual(wb.listPeople(), [person]);
  });
});

test('a formula syntax error carries its code and UTF-16 position', () => {
  const codes = parseErrorCodes();
  const cases = positionedCases();
  assert.ok(cases.length > 0);
  withWorkbook((wb) => {
    for (const c of cases) {
      const error = thrown(() =>
        c.entry === 'set_formula' ? wb.setFormula(0, 0, 0, c.formula) : wb.evaluateFormulaArray(0, 0, 0, c.formula),
      );
      assert.ok(error instanceof RawError, `${c.id}: ${error}`);
      assert.equal(error.code, c.status, c.id);
      const { code, ...position } = error.parseError ?? {};
      assert.ok(c.codes.map((name) => codes.get(name)).includes(code), `${c.id}: code ${code}`);
      assert.deepEqual(position, { start: c.start, end: c.end, line: c.line, column: c.column }, c.id);
    }
  });
});

test('a failure that is not a syntax error carries no parseError', () => {
  withWorkbook((wb) => {
    const error = thrown(() => wb.getValue(99, 0, 0));
    assert.ok(error instanceof RawError);
    assert.equal(error.parseError, undefined);
  });
});

test('a CF rule formula syntax error names its field', () => {
  withWorkbook((wb) => {
    const error = thrown(() =>
      wb.addCfRule(0, {
        type: 0,
        ranges: [{ firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 }],
        formula1: '=1+\u30002',
      }),
    );
    assert.ok(error instanceof RawError);
    assert.ok(error.parseError);
    assert.match(error.context, /field=rule\.formula1/);
  });
});

test('the module evaluateFormula returns the whole result', () => {
  assert.deepEqual(addon.evaluateFormula('=SUM(1,2,3)'), { rows: 1, cols: 1, cells: [[{ kind: 1, number: 6 }]] });
  const grid = addon.evaluateFormula('={1,2;3,4}');
  assert.equal(grid.rows, 2);
  assert.equal(grid.cols, 2);
  assert.deepEqual(
    grid.cells.map((row) => row.map((v) => v.number)),
    [
      [1, 2],
      [3, 4],
    ],
  );
});

test('the raw statics and module functions refuse their arguments with the call label', () => {
  for (const absent of [undefined, null]) {
    assert.throws(() => addon.Workbook.load(absent), { name: 'TypeError', message: 'Workbook.load bytes is required' });
  }
  assert.throws(() => addon.Workbook.load(5), {
    name: 'TypeError',
    message: 'Workbook.load bytes must be a Uint8Array',
  });
  assert.throws(() => addon.evaluateFormula(5), {
    name: 'TypeError',
    message: 'Formulon.evaluateFormula formula must be a string',
  });
  assert.throws(() => addon.evaluateFormula(), {
    name: 'TypeError',
    message: 'Formulon.evaluateFormula formula is required',
  });
  assert.throws(() => addon.setLogSink(5), {
    name: 'TypeError',
    message: 'Formulon.setLogSink sink must be a function or null',
  });
});

test('a raw array position is required and refuses every non-array', () => {
  withWorkbook((wb) => {
    const rows = [
      ['Pivot.setRowFieldOrder fields', (value) => wb.setPivotRowFieldOrder(0, 0, value)],
      ['Pivot.setColumnFieldOrder fields', (value) => wb.setPivotColumnFieldOrder(0, 0, value)],
      ['Formulon.getCollationClasses values', (value) => addon.getCollationClasses(value, 1, 'mac-365-en_US')],
    ];
    for (const [label, call] of rows) {
      for (const absent of [undefined, null]) {
        assert.throws(() => call(absent), { name: 'TypeError', message: `${label} is required` });
      }
      for (const other of [7, {}, new Uint8Array(1)]) {
        assert.throws(() => call(other), { name: 'TypeError', message: `${label} must be an array` });
      }
    }
  });
});

test('a raw bytes position is required and refuses everything but a Uint8Array', () => {
  withWorkbook((wb) => {
    const rows = [
      ['Workbook.load bytes', (value) => addon.Workbook.load(value)],
      ['Workbook.applyTheme bytes', (value) => wb.applyTheme(value)],
      ['Formulon.getImageInfo bytes', (value) => addon.getImageInfo(value)],
      ['Sheet.restoreDrawing bytes', (value) => wb.restoreDrawing(0, value)],
      ['SheetOoxml.restoreRangeXfs bytes', (value) => wb.restoreRangeXfs(0, value)],
    ];
    for (const [label, call] of rows) {
      for (const absent of [undefined, null]) {
        assert.throws(() => call(absent), { name: 'TypeError', message: `${label} is required` });
      }
      for (const other of [7, {}, [], new Uint16Array(1), new ArrayBuffer(1)]) {
        assert.throws(() => call(other), { name: 'TypeError', message: `${label} must be a Uint8Array` });
      }
    }
  });
});

test('the raw range-xf calls name the positions the facade splits a record argument into', () => {
  withWorkbook((wb) => {
    const calls = [
      [
        'SheetOoxml.getRangeXfBasesExcluding',
        'excludedRows',
        'excludedCols',
        (...a) => wb.getRangeXfBasesExcluding(...a),
      ],
      ['SheetOoxml.remapRangeXfs', 'fromXfs', 'toXfs', (...a) => wb.remapRangeXfs(...a)],
    ];
    for (const [label, first, second, call] of calls) {
      const refuses = (args, message) =>
        assert.throws(() => call(...args), { name: 'TypeError', message: `${label} ${message}` });
      refuses([0, null, [], []], 'range is required');
      refuses([0, {}, [], []], 'range.firstRow is required');
      refuses([0, { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, null, []], `${first} is required`);
      refuses([0, { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, [], null], `${second} is required`);
      refuses(
        [0, { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }, {}, []],
        `${first} and ${second} must be an array`,
      );
    }
  });
});

test('a raw bytes position takes every Uint8Array and refuses the look-alikes', () => {
  class ByteView extends Uint8Array {}
  const label = 'Formulon.getImageInfo bytes';
  // Junk bytes are an engine refusal (not a TypeError), so reaching the engine is what shows the argument passed.
  for (const accepted of [Buffer.alloc(0), Buffer.from([1, 2]), new Uint8Array(0), new ByteView(2)]) {
    assert.throws(
      () => addon.getImageInfo(accepted),
      (error) => !(error instanceof TypeError),
    );
  }
  for (const other of [new Uint8ClampedArray(1), new DataView(new ArrayBuffer(1)), new Proxy(new Uint8Array(1), {})]) {
    assert.throws(() => addon.getImageInfo(other), { name: 'TypeError', message: `${label} must be a Uint8Array` });
  }
});

test('CF colours are colour specs', () => {
  withWorkbook((wb) => {
    const colors = [
      { kind: kColorRgb, argb: 0xff112233, theme: 0, tint: 0, indexed: 0 },
      { kind: kColorRgb, argb: 0xff445566, theme: 0, tint: 0, indexed: 0 },
    ];
    wb.addCfRule(0, {
      type: 2,
      ranges: [{ firstRow: 0, firstCol: 0, lastRow: 9, lastCol: 0 }],
      colorScale: { thresholds: [{ type: 3 }, { type: 4 }], colors },
    });
    assert.deepEqual(wb.getCfRule(0, 0).colorScale.colors, colors);
  });
});

test('tab colour round-trips and clears', () => {
  withWorkbook((wb) => {
    assert.equal(wb.getTabColor(0), null);
    const rgb = { kind: kColorRgb, argb: 0xffff0000, theme: 0, tint: 0, indexed: 0 };
    wb.setTabColor(0, rgb);
    assert.deepEqual(wb.getTabColor(0), rgb);
    const theme = { kind: kColorTheme, argb: 0, theme: 4, tint: 0.5, indexed: 0 };
    wb.setTabColor(0, theme);
    // A spreadsheet tint is held as trunc(tint * 32767) / 32767.
    assert.deepEqual(wb.getTabColor(0), { ...theme, tint: 16383 / 32767 });
    wb.setTabColor(0, null);
    assert.equal(wb.getTabColor(0), null);
    wb.setTabColor(0, { kind: kColorNone });
    assert.equal(wb.getTabColor(0), null);
    for (const color of [{ argb: 0xffff0000 }, { kind: null, argb: 0xffff0000 }]) {
      assert.throws(() => wb.setTabColor(0, color), { name: 'TypeError', message: /color\.kind is required$/ });
    }
    assert.equal(wb.getTabColor(0), null);
    assert.throws(() => wb.setTabColor(0), TypeError);
    assert.throws(() => wb.setTabColor(0, 'red'), TypeError);
  });
});

test('a scheme colour is an RGB colour with a kind, or the scheme is left as it was', () => {
  withWorkbook((wb) => {
    const before = wb.getThemeColors().colors;
    const scheme = (at, color) =>
      Array.from({ length: 12 }, (_, i) =>
        i === at ? color : { kind: kColorRgb, argb: 0xff000000, theme: 0, tint: 0, indexed: 0 },
      );
    for (const color of [{ argb: 0xffff0000 }, { kind: null, argb: 0xffff0000 }]) {
      assert.throws(() => wb.setThemeColors(scheme(0, color)), {
        name: 'TypeError',
        message: /colors\[0\]\.kind is required$/,
      });
    }
    assert.throws(() => wb.setThemeColors(scheme(4, { kind: kColorTheme, theme: 3 })), {
      name: 'TypeError',
      message: /colors\[4\] must be an RGB colour$/,
    });
    assert.throws(() => wb.setThemeColors(scheme(0, null).slice(1)), {
      name: 'TypeError',
      message: /colors must be an array of 12 RGB colours$/,
    });
    for (const absent of [null, undefined]) {
      assert.throws(() => wb.setThemeColors(absent), { name: 'TypeError', message: /colors is required$/ });
    }
    assert.deepEqual(wb.getThemeColors().colors, before);
  });
});

test('the profile id accessors use the profile name', () => {
  withWorkbook((wb) => {
    assert.equal(wb.getProfileId(), 'win-365-en_US');
    wb.setProfileId('mac-365-ja_JP');
    assert.equal(wb.getProfileId(), 'mac-365-ja_JP');
    assert.equal(wb.getExcelProfileId, undefined);
  });
});

test('a positional CellRect that is not an object is a TypeError naming the parameter', () => {
  withWorkbook((wb) => {
    for (const call of [() => wb.listShowPhoneticCells(0, 5), () => wb.setArrayFormula(0, 5, '=1')]) {
      const error = thrown(call);
      assert.ok(error instanceof TypeError, String(error));
      assert.match(error.message, / must be an object$/);
    }
    const missing = thrown(() => wb.listShowPhoneticCells(0, {}));
    assert.ok(missing instanceof TypeError, String(missing));
    assert.match(missing.message, /range\.firstRow is required$/);
  });
});

test('a raw hyperlink write without link.range is a TypeError naming the field', () => {
  withWorkbook((wb) => {
    for (const range of [undefined, null]) {
      for (const call of [
        () => wb.setHyperlink(0, { target: 'https://example.com/', range }),
        () => wb.insertHyperlinkAt(0, 0, { target: 'https://example.com/', range }),
      ]) {
        const error = thrown(call);
        assert.ok(error instanceof TypeError, String(error));
        assert.match(error.message, / link\.range is required$/);
      }
    }
  });
});

test('a raw addChart reads type before source, as the WASM reader does', () => {
  withWorkbook((wb) => {
    assert.throws(() => wb.addChart(0, { source: 5 }), {
      name: 'TypeError',
      message: 'Sheet.addChart input.type is required',
    });
    assert.equal(wb.listDrawingObjects(0).length, 0);
  });
});
