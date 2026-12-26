import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { StatusCode } from '../../packages/npm/common.mjs';
import { expectFailure } from './smoke_support.mjs';

// Every raw method that takes a `_patch_t`: tools/api/raw_patch_ops.json, which the positional-kinds check holds to
// the C header and the registrations. `before` is the kind of placeholder each position ahead of the patch needs.
const PATCH_OPS = JSON.parse(readFileSync(new URL('../../tools/api/raw_patch_ops.json', import.meta.url), 'utf8')).ops;
const PLACEHOLDERS = {
  number: () => 0,
  object: () => ({}),
  string: () => '',
  array: () => [],
  bytes: () => new Uint8Array(0),
};

const RANGE = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };

function expectRangeError(fn) {
  assert.throws(fn, RangeError);
}

// A negative value for an unsigned position is an InvalidArgument FormulonError, not a RangeError.
function expectNegativeRefused(fn) {
  expectFailure(fn, StatusCode.InvalidArgument);
}

function expectTypeError(fn) {
  assert.throws(fn, TypeError);
}

function deleteAfterLifecycleProbe(wb, lifecycle) {
  if (wb.isDeleted()) return;
  try {
    wb.delete();
  } catch (error) {
    // Older artifacts can leave deleteLater scheduled after the getter
    // returns; there is no synchronous flush API. The fixed guard leaves the
    // workbook normally deletable here.
    if (lifecycle !== 'deleteLater') throw error;
  }
}

export function registerPositional(Module, test, hookProbe) {
  if (hookProbe !== undefined) {
    test('WASM positional guards install before factory hooks', () => {
      // The runner supplies these observations from onRuntimeInitialized and
      // postRun. Keeping this assertion in the shared smoke suite protects
      // direct factories and npm shims from reordering the installation.
      assert.deepEqual(hookProbe.runtimeInitial, { threw: true, a1: 42 });
      assert.deepEqual(hookProbe.runtimeReplacement, { threw: true, a1: 42 });
      assert.deepEqual(hookProbe.postInitial, { threw: true, a1: 42 });
      assert.deepEqual(hookProbe.postReplacement, { threw: true, a1: 42 });
    });
  }

  test('WASM uint32 positions reject coercion and preserve the cell', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 42);
      for (const value of [2 ** 32, 1.5, Number.NaN, Number.POSITIVE_INFINITY]) {
        expectRangeError(() => wb.setNumber(value, 0, 0, 7));
        assert.equal(wb.getValue(0, 0, 0).number, 42);
      }
      expectNegativeRefused(() => wb.setNumber(-1, 0, 0, 7));
      assert.equal(wb.getValue(0, 0, 0).number, 42);
      expectTypeError(() => wb.setNumber(Symbol('sheet'), 0, 0, 7));
      assert.equal(wb.getValue(0, 0, 0).number, 42);

      // A valid but out-of-range sheet remains a native status failure. This
      // distinguishes the guard from the engine's own sheet lookup.
      expectFailure(() => wb.setNumber(1, 0, 0, 7));
      assert.equal(wb.getValue(0, 0, 0).number, 42);
    } finally {
      wb.delete();
    }
  });

  test('WASM signed and string positions reject symbols and out-of-range values', () => {
    const wb = Module.Workbook.createDefault();
    try {
      for (const value of [2 ** 31, -(2 ** 31) - 1, 1.5, Number.NaN, Number.POSITIVE_INFINITY]) {
        expectRangeError(() => wb.setError(0, 0, 0, value));
      }
      expectTypeError(() => wb.setError(0, 0, 0, Symbol('error')));
      expectTypeError(() => wb.setText(0, 0, 0, Symbol('text')));
      wb.setText(0, 0, 0, 'valid');

      expectFailure(() => wb.setError(1, 0, 0, -1), StatusCode.SheetIndexOutOfRange);
      assert.equal(Module.getStatusName, undefined);
      assert.equal(Module.getErrorDisplayName, undefined);
      expectFailure(() => Module.setLogMinLevel(-1), StatusCode.InvalidArgument);
      expectTypeError(() => Module.setLogMinLevel(Symbol('level')));
    } finally {
      wb.delete();
    }
  });

  test('WASM guard messages name the facade method and count its arguments', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.throws(() => wb.setNumber('x', 0, 0, 1), {
        name: 'TypeError',
        message: 'Sheet.setNumber must be a number',
      });
      assert.throws(() => wb.setNumber(0, -1, 0, 1), {
        name: 'FormulonError',
        code: StatusCode.InvalidArgument,
        message: 'Sheet.setNumber row must not be negative',
      });
      assert.throws(() => wb.setNumber(0, 2 ** 32, 0, 1), {
        name: 'RangeError',
        message: 'Sheet.setNumber row is too large',
      });
      assert.throws(() => wb.setNumber(0, 0, 0, 'x'), {
        name: 'TypeError',
        message: 'Sheet.setNumber value must be a number',
      });
      assert.throws(() => wb.renameSheet(0, 1), {
        name: 'TypeError',
        message: 'Sheet.rename newName must be a string',
      });
      for (const absent of [undefined, null]) {
        assert.throws(() => wb.renameSheet(0, absent), {
          name: 'TypeError',
          message: 'Sheet.rename newName is required',
        });
      }
      assert.throws(() => wb.setPrintTitles(0), {
        name: 'TypeError',
        message: 'Sheet.setPrintTitles titles is required',
      });
    } finally {
      wb.delete();
    }
    assert.throws(() => Module.Workbook.createForProfile(1), {
      name: 'TypeError',
      message: 'Workbook.createForProfile profileId must be a string',
    });
    assert.throws(() => Module.evaluateFormula(1), {
      name: 'TypeError',
      message: 'Formulon.evaluateFormula formula must be a string',
    });
    assert.throws(() => Module.Workbook.createForProfile(null), {
      name: 'TypeError',
      message: 'Workbook.createForProfile profileId is required',
    });
    assert.throws(() => Module.evaluateFormula(null), {
      name: 'TypeError',
      message: 'Formulon.evaluateFormula formula is required',
    });
    for (const absent of [undefined, null]) {
      assert.throws(() => Module.Workbook.load(absent), {
        name: 'TypeError',
        message: 'Workbook.load bytes is required',
      });
    }
    assert.throws(() => Module.Workbook.load(5), {
      name: 'TypeError',
      message: 'Workbook.load bytes must be a Uint8Array',
    });
  });

  test('WASM string free function is primitive-only', () => {
    expectTypeError(() => Module.evaluateFormula(Symbol('formula')));
    expectTypeError(() =>
      Module.evaluateFormula({
        toString() {
          throw new Error('toString');
        },
      }),
    );
    const result = Module.evaluateFormula('=1+1');
    assert.equal(result.cells[0][0].number, 2);
  });

  test('WASM paging positions reject invalid cursors and retain nullish defaults', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 42);
      for (const value of [1.5, Number.NaN, Number.POSITIVE_INFINITY, 2 ** 53, 2 ** 64]) {
        expectRangeError(() => wb.getCellsInRange(0, RANGE, value, 1));
        expectRangeError(() => wb.getCellsInRange(0, RANGE, 0, value));
        expectRangeError(() => wb.getInvalidCells(0, value, 1));
        expectRangeError(() => wb.getInvalidCells(0, 0, value));
      }
      expectNegativeRefused(() => wb.getCellsInRange(0, RANGE, -1, 1));
      expectNegativeRefused(() => wb.getCellsInRange(0, RANGE, 0, -1));
      expectNegativeRefused(() => wb.getInvalidCells(0, -1, 1));
      expectNegativeRefused(() => wb.getInvalidCells(0, 0, -1));
      expectTypeError(() => wb.getCellsInRange(0, RANGE, Symbol('cursor'), 1));
      expectTypeError(() => wb.getInvalidCells(0, Symbol('cursor'), 1));

      wb.getCellsInRange(0, RANGE, null, null);
      wb.getCellsInRange(0, RANGE, undefined, undefined);
      wb.getInvalidCells(0, null, null);
      wb.getInvalidCells(0, undefined, undefined);
      assert.equal(wb.getValue(0, 0, 0).number, 42);
    } finally {
      wb.delete();
    }
  });

  test('WASM-only table and auto-filter positions are guarded', () => {
    const wb = Module.Workbook.createDefault();
    try {
      for (const method of [
        'removeTable',
        'updateTable',
        'getTable',
        'getTableCount',
        'getTableStyleOptions',
        'getAutoFilterXml',
      ]) {
        expectRangeError(() => wb[method](2 ** 32, {}));
      }
      expectRangeError(() => wb.setAutoFilterXml(2 ** 32, ''));
      expectTypeError(() => wb.setAutoFilterXml(0, Symbol('xml')));

      assert.equal(wb.getAutoFilterXml(0), null);
      wb.setAutoFilterXml(0, null);
    } finally {
      wb.delete();
    }
  });

  test('WASM guard preserves embind descriptors and receiver errors', () => {
    const descriptor = Object.getOwnPropertyDescriptor(Module.Workbook.prototype, 'setNumber');
    assert.equal(descriptor.enumerable, true);
    assert.equal(descriptor.writable, true);
    assert.equal(descriptor.configurable, true);
    const wb = Module.Workbook.createDefault();
    try {
      const detached = wb.setNumber;
      assert.throws(() => detached(0, 0, 0, 7));
      const forged = Object.create(Module.Workbook.prototype);
      assert.throws(() => forged.setNumber(0, 0, 0, 7));
      wb.setNumber.call(wb, 0, 0, 0, 42);
      assert.equal(wb.getValue(0, 0, 0).number, 42);
    } finally {
      wb.delete();
    }
  });

  test('WASM overload leaves validate positions and track active Workbook calls', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 42);
      const leaf = (name, argCount) => {
        const table = Module.Workbook.prototype[name].overloadTable;
        assert.ok(Array.isArray(table), `${name} overload table missing`);
        const entry = table.find((candidate) => candidate?.argCount === argCount);
        assert.equal(typeof entry, 'function', `${name} overload leaf missing`);
        return entry;
      };
      const getCellsLeaf = leaf('getCellsInRange', 4);
      const listInvalidLeaf = leaf('getInvalidCells', 3);
      const insertImageLeaf = leaf('addImage', 3);

      expectRangeError(() => getCellsLeaf.call(wb, 0, RANGE, 2 ** 64, 1));
      expectNegativeRefused(() => listInvalidLeaf.call(wb, 0, -1, 1));
      expectRangeError(() => insertImageLeaf.call(wb, 2 ** 32, new Uint8Array(), {}));
      assert.equal(wb.getValue(0, 0, 0).number, 42);

      wb.getCellsInRange(0, RANGE, 0, 1);
      wb.getInvalidCells(0, 0, 1);
      expectFailure(() => wb.addImage(0, new Uint8Array(), {}), StatusCode.BindingNullPointer);

      const nestedRange = {};
      Object.defineProperties(nestedRange, {
        firstRow: {
          get() {
            wb.delete();
            return 0;
          },
        },
        firstCol: { value: 0 },
        lastRow: { value: 0 },
        lastCol: { value: 0 },
      });
      assert.throws(() => getCellsLeaf.call(wb, 0, nestedRange, 0, 1), {
        name: 'FormulonError',
        code: 4005,
        message: /cannot dispose Workbook during an active method call/,
      });
      assert.equal(wb.isDeleted(), false);
      assert.equal(wb.getValue(0, 0, 0).number, 42);
    } finally {
      if (!wb.isDeleted()) wb.delete();
    }
  });

  test('WASM guards reject reentrant Workbook deletion during nested reads', () => {
    for (const lifecycle of ['delete', 'deleteLater', Symbol.dispose]) {
      const wb = Module.Workbook.createDefault();
      try {
        const before = wb.getCellXfCount();
        const spec = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0, alignment: {} };
        Object.defineProperty(spec.alignment, 'horizontal', {
          get() {
            wb[lifecycle]();
            return 1;
          },
        });
        assert.throws(
          () => wb.addCellXf(spec),
          /cannot dispose Workbook during an active method call/,
          `${String(lifecycle)} unexpectedly succeeded`,
        );
        assert.equal(wb.getCellXfCount(), before);
        assert.equal(wb.isDeleted(), false);
      } finally {
        deleteAfterLifecycleProbe(wb, lifecycle);
      }
    }
  });

  test('WASM lifecycle guards cover inherited descriptor calls during nested reads', () => {
    for (const lifecycle of ['delete', 'deleteLater', Symbol.dispose]) {
      const wb = Module.Workbook.createDefault();
      const inherited = Object.getPrototypeOf(Object.getPrototypeOf(wb));
      const descriptor = Object.getOwnPropertyDescriptor(inherited, lifecycle);
      assert.equal(typeof descriptor?.value, 'function', `${String(lifecycle)} descriptor missing`);
      try {
        const before = wb.getCellXfCount();
        const spec = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0, alignment: {} };
        Object.defineProperty(spec.alignment, 'horizontal', {
          get() {
            descriptor.value.call(wb);
            return 1;
          },
        });
        assert.throws(
          () => wb.addCellXf(spec),
          /cannot dispose Workbook during an active method call/,
          `${String(lifecycle)} inherited call unexpectedly succeeded`,
        );
        assert.equal(wb.getCellXfCount(), before);
        assert.equal(wb.isDeleted(), false);
      } finally {
        deleteAfterLifecycleProbe(wb, lifecycle);
      }
    }
  });

  test('WASM Workbook [Symbol.dispose] is dispose(): the handle goes, the wrapper stays', () => {
    const wb = Module.Workbook.createDefault();
    assert.equal(wb[Symbol.dispose], wb.dispose);
    wb[Symbol.dispose]();
    wb[Symbol.dispose]();
    assert.equal(wb.disposed, true);
    assert.equal(wb.isDeleted(), false);
    expectFailure(() => wb.getSheetCount(), StatusCode.BindingInvalidHandle);
    wb.delete();
  });

  test('WASM lifecycle depth follows empty Proxy Workbook receivers', () => {
    const wb = Module.Workbook.createDefault();
    const proxy = new Proxy(wb, {});
    try {
      proxy.setNumber(0, 0, 0, 42);

      let originalDeleteError;
      const originalDeleteSpec = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0, alignment: {} };
      Object.defineProperty(originalDeleteSpec.alignment, 'horizontal', {
        get() {
          try {
            wb.delete();
          } catch (error) {
            originalDeleteError = error;
          }
          return 1;
        },
      });
      proxy.addCellXf(originalDeleteSpec);
      assert.equal(originalDeleteError?.code, 4005);
      assert.equal(proxy.isDeleted(), false);

      let proxyDeleteError;
      const proxyDeleteSpec = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0, alignment: {} };
      Object.defineProperty(proxyDeleteSpec.alignment, 'horizontal', {
        get() {
          try {
            proxy.delete();
          } catch (error) {
            proxyDeleteError = error;
          }
          return 1;
        },
      });
      proxy.addCellXf(proxyDeleteSpec);
      assert.equal(proxyDeleteError?.code, 4005);
      assert.equal(wb.isDeleted(), false);
    } finally {
      if (!wb.isDeleted()) wb.delete();
    }
  });

  test('WASM lifecycle guard permits a getter to catch its deletion error', () => {
    const wb = Module.Workbook.createDefault();
    try {
      let caught;
      const spec = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0, alignment: {} };
      Object.defineProperty(spec.alignment, 'horizontal', {
        get() {
          try {
            wb.delete();
          } catch (error) {
            caught = error;
          }
          return 1;
        },
      });
      wb.addCellXf(spec);
      assert.equal(caught?.code, 4005);
      assert.equal(wb.isDeleted(), false);
    } finally {
      if (!wb.isDeleted()) wb.delete();
    }
  });

  test('WASM array positions are required and refuse every non-array', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const rows = [
        ['Pivot.setRowFieldOrder fields', (value) => wb.setPivotRowFieldOrder(0, 0, value)],
        ['Pivot.setColumnFieldOrder fields', (value) => wb.setPivotColumnFieldOrder(0, 0, value)],
        ['Formulon.getCollationClasses values', (value) => Module.getCollationClasses(value, 1, 'mac-365-en_US')],
      ];
      for (const [label, call] of rows) {
        for (const absent of [undefined, null]) {
          assert.throws(() => call(absent), { name: 'TypeError', message: `${label} is required` });
        }
        for (const other of [7, {}, new Uint8Array(1)]) {
          assert.throws(() => call(other), { name: 'TypeError', message: `${label} must be an array` });
        }
      }
    } finally {
      wb.delete();
    }
  });

  test('WASM bytes positions are required and refuse everything but a Uint8Array', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const rows = [
        ['Workbook.load bytes', (value) => Module.Workbook.load(value)],
        ['Workbook.applyTheme bytes', (value) => wb.applyTheme(value)],
        ['Formulon.getImageInfo bytes', (value) => Module.getImageInfo(value)],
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
    } finally {
      wb.delete();
    }
  });

  test('WASM raw range-xf calls name the positions the facade splits a record argument into', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const rect = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };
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
        refuses([0, rect, null, []], `${first} is required`);
        refuses([0, rect, [], null], `${second} is required`);
        // A non-array object passes the position guard; the engine binding words its own refusal.
        refuses([0, rect, {}, []], `${first} and ${second} must be arrays of numbers`);
      }
    } finally {
      wb.delete();
    }
  });

  test('WASM bytes positions take every Uint8Array and refuse the look-alikes', () => {
    class ByteView extends Uint8Array {}
    const label = 'Formulon.getImageInfo bytes';
    // Junk bytes are an engine refusal (not a TypeError), so reaching the engine is what shows the argument passed.
    for (const accepted of [Buffer.alloc(0), Buffer.from([1, 2]), new Uint8Array(0), new ByteView(2)]) {
      assert.throws(
        () => Module.getImageInfo(accepted),
        (error) => !(error instanceof TypeError),
      );
    }
    for (const other of [
      new Uint8ClampedArray(1),
      new DataView(new ArrayBuffer(1)),
      new Proxy(new Uint8Array(1), {}),
    ]) {
      assert.throws(() => Module.getImageInfo(other), { name: 'TypeError', message: `${label} must be a Uint8Array` });
    }
  });

  test('WASM a missing patch to a raw patch op is required', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.ok(PATCH_OPS.length > 0);
      for (const op of PATCH_OPS) {
        for (const absent of [null, undefined]) {
          const args = [...op.before.map((kind) => PLACEHOLDERS[kind]()), absent];
          assert.throws(
            () => wb[op.raw](...args),
            (e) => {
              assert.ok(e instanceof TypeError, `${op.raw}(${absent}): expected a TypeError, got ${e}`);
              assert.equal(e.message, `${op.call} ${op.param} is required`);
              return true;
            },
          );
        }
      }
    } finally {
      if (!wb.isDeleted()) wb.delete();
    }
  });

  test('WASM nullish required records are required and null array elements must not be null', () => {
    const wb = Module.Workbook.createDefault();
    const thrownBy = (fn, pattern) =>
      assert.throws(fn, (e) => {
        assert.ok(e instanceof TypeError, `expected a TypeError, got ${e}`);
        assert.match(e.message, pattern);
        return true;
      });
    try {
      for (const absent of [null, undefined]) {
        thrownBy(() => wb.resolveColor(absent, 0), /^Workbook\.resolveColor spec is required$/);
      }
      thrownBy(() => wb.setAutoFilter(0, undefined), /^Sheet\.setAutoFilter filter is required$/);
      thrownBy(() => wb.setAutoFilter(0, 5), /^Sheet\.setAutoFilter filter must be an object$/);
      thrownBy(
        () => wb.addHostFunction({ name: 'HOSTNULL', params: [null], mode: 0 }, () => 0),
        /^Workbook\.addHostFunction input\.params\[0\] must not be null$/,
      );
      thrownBy(
        () => Module.getCollationClasses([null], 1, 'mac-365-en_US'),
        /^Formulon\.getCollationClasses values\[0\] must not be null$/,
      );
      thrownBy(
        () => wb.addHostFunction({ name: 'HOSTNAME', params: [{ name: 5 }], mode: 0 }, () => 0),
        /^Workbook\.addHostFunction input\.params\[0\]\.name must be a string$/,
      );
      const rect = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };
      thrownBy(() => wb.setHyperlink(0, undefined), /^Sheet\.setHyperlink link is required$/);
      thrownBy(() => wb.updateCellFormat(0, rect, undefined), / is required$/);
      const shape = wb.addShape(0, { anchor: { fromRow: 1, fromCol: 1, toRow: 4, toCol: 4 }, presetGeometry: 'rect' });
      const color = { base: { kind: 1, argb: 0xff123456 }, transforms: [null] };
      thrownBy(() => wb.updateShape(0, shape, { fill: { color } }), /\.transforms\[0\] must not be null$/);
      // A positional value is a required record to the argument guard, as in the native addon.
      thrownBy(() => wb.formatValue(null, '0'), /^Workbook\.formatValue value is required$/);
      // An optional sub-record given as null is the same as leaving it out.
      wb.addCfRule(0, { ranges: [rect], type: 1, operator: 6, formula1: '10', format: null, stopIfTrue: false });
      assert.equal(wb.getCfRuleCount(0), 1);
    } finally {
      if (!wb.isDeleted()) wb.delete();
    }
  });
}
