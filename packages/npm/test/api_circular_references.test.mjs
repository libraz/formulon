// Sheet.listCircularReferences: the unresolved cycle members on a sheet, row-major.

import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath, pathToFileURL } from 'node:url';
import v8 from 'node:v8';
import vm from 'node:vm';

import { getModule, pkgRoot } from './smoke_support.mjs';

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..', '..');
const chartsheetFixture = path.join(
  repoRoot,
  'tests',
  'fixtures',
  'excel',
  'chartsheet_twins',
  'tab_color_rgb_red.xlsx',
);

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

test('listCircularReferences names the cycle members and empties once the cycle is broken', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    assert.deepEqual(ws.listCircularReferences(), []);
    ws.setFormula('A1', '=B1');
    ws.setFormula('B1', '=A1');
    wb.recalc();
    assert.deepEqual(
      ws.listCircularReferences().map((c) => ({ row: c.row, col: c.col })),
      [
        { row: 0, col: 0 },
        { row: 0, col: 1 },
      ],
    );
    ws.setValue('B1', 1);
    wb.recalc();
    assert.deepEqual(ws.listCircularReferences(), []);
  });
});

test('listCircularReferences orders members row-major and recalculates first under automatic calculation', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    ws.setFormula('C2', '=A1');
    ws.setFormula('A1', '=B3');
    ws.setFormula('B3', '=C2');
    ws.setFormula('D1', '=A1+1');
    assert.deepEqual(
      ws.listCircularReferences().map((c) => ({ row: c.row, col: c.col })),
      [
        { row: 0, col: 0 },
        { row: 1, col: 2 },
        { row: 2, col: 1 },
      ],
    );
  });
});

test('listCircularReferences lists nothing under iterative calculation', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    ws.setFormula('A1', '=B1+1');
    ws.setFormula('B1', '=A1/2');
    wb.recalc();
    assert.equal(ws.listCircularReferences().length, 2);
    wb.updateIterative({ enabled: true });
    wb.recalc();
    assert.deepEqual(ws.listCircularReferences(), []);
  });
});

function setupIterativeCycle(wb, ws, f, mode = f.CalcMode.Auto) {
  wb.setCalcMode(f.CalcMode.Manual);
  wb.updateIterative({ enabled: true, maxIterations: 1, maxChange: 0 });
  ws.setFormula('A1', '=A1+1');
  wb.setCalcMode(mode);
  wb.recalc();
  return ws.getTypedValue('A1').number;
}

function expectFormulonError(fn, code, contextFields = []) {
  let caught;
  assert.throws(fn, (error) => {
    assert.equal(error.name, 'FormulonError');
    assert.equal(error.code, code);
    caught = error;
    return true;
  });
  for (const field of contextFields) {
    assert.ok(caught.context.split(/\s+/).includes(field), `missing ${field} in ${caught.context}`);
  }
  return caught;
}

function expectSameThrownValue(fn, expected) {
  let threw = false;
  let caught;
  try {
    fn();
  } catch (error) {
    threw = true;
    caught = error;
  }
  assert.ok(threw, 'expected the iterative progress callback to throw');
  assert.strictEqual(caught, expected);
}

function assertAppliedError(error, f, publicCall) {
  assert.equal(error.name, 'FormulonError');
  assert.equal(error.code, f.StatusCode.GraphScheduleFailed);
  assert.equal(error.message, `${publicCall} injected calculation failure`);
  assert.equal(error.context, 'edit=applied');
}

async function withRawFacade(fn) {
  const native = path.basename(pkgRoot) === 'npm-native';
  const sharedPath = path.join(pkgRoot, 'dist', native ? 'common.mjs' : 'common.js');
  const shared = await import(pathToFileURL(sharedPath).href);
  let raw;
  let previousErrorClass;
  let wb;
  try {
    if (native) {
      previousErrorClass = (await getModule()).FormulonError;
      const nativeRoot = process.env.FORMULON_NATIVE_ROOT || path.join(pkgRoot, 'dist');
      const addonPath =
        process.env.FORMULON_NODE_ADDON ??
        [
          path.join(nativeRoot, 'prebuilds', `${process.platform}-${process.arch}`, 'formulon.node'),
          path.join(nativeRoot, 'formulon.node'),
          path.join(pkgRoot, 'formulon.node'),
        ].find((candidate) => existsSync(candidate));
      assert.ok(addonPath, 'native addon not found; stage the package or set FORMULON_NODE_ADDON');
      raw = createRequire(import.meta.url)(addonPath);
      raw.__setErrorClass(shared.FormulonError);
    } else {
      const threaded = (process.env.FORMULON_NPM_ENTRY ?? '.') === './threads';
      const gluePath = path.join(pkgRoot, 'dist', threaded ? 'formulon_threads_core.js' : 'formulon_core.js');
      const { default: createRaw } = await import(pathToFileURL(gluePath).href);
      raw = await createRaw({ FormulonError: shared.FormulonError });
    }

    const registry = native ? undefined : new FinalizationRegistry((workbook) => workbook.delete());
    // The facade is built over a subclass whose createDefault keeps the raw workbook it returns.
    const RawWorkbook = raw.Workbook;
    let rawWorkbook;
    raw.Workbook = class extends RawWorkbook {
      static createDefault() {
        rawWorkbook = super.createDefault();
        return rawWorkbook;
      }
    };
    let f;
    try {
      f = shared.buildFormulon(raw, shared, registry);
    } finally {
      raw.Workbook = RawWorkbook;
    }
    wb = f.Workbook.createDefault();
    return await fn(wb, f, rawWorkbook);
  } finally {
    if (wb !== undefined && !wb.disposed) wb.dispose();
    if (native && raw !== undefined && previousErrorClass !== undefined) {
      raw.__setErrorClass(previousErrorClass);
    }
  }
}

// Native raw methods are non-writable, non-configurable prototype properties, so a test shadows one with an own
// property of the raw workbook and deletes it afterwards.
function shadowRawMethod(rawWorkbook, method, replace) {
  const original = rawWorkbook[method];
  Object.defineProperty(rawWorkbook, method, { value: replace(original), writable: true, configurable: true });
  return () => {
    delete rawWorkbook[method];
  };
}

function patchAfterRawSuccess(rawWorkbook, method, matches, error) {
  let calls = 0;
  const restore = shadowRawMethod(
    rawWorkbook,
    method,
    (original) =>
      function (...args) {
        const result = Reflect.apply(original, this, args);
        if (matches(args)) {
          calls += 1;
          throw error;
        }
        return result;
      },
  );
  return { calls: () => calls, restore };
}

// Records the raw edit-batch calls; `fail` names the call that throws after it runs.
function recordEditBatch(rawWorkbook, f, fail) {
  const calls = [];
  const restores = ['beginEditBatch', 'endEditBatch'].map((method) =>
    shadowRawMethod(
      rawWorkbook,
      method,
      (original) =>
        function (...args) {
          calls.push(method);
          const result = Reflect.apply(original, this, args);
          if (method === fail) throw new f.FormulonError(f.StatusCode.GraphScheduleFailed, 'injected', '');
          return result;
        },
    ),
  );
  return {
    calls,
    restore: () => {
      for (const restore of restores) restore();
    },
  };
}

function assertSheetOrder(wb, names, sheets) {
  assert.deepEqual(
    wb.listSheets().map((sheet) => sheet.name),
    names,
  );
  assert.equal(wb.sheetCount, sheets.length);
  sheets.forEach((sheet, index) => {
    assert.equal(wb.listSheets()[index], sheet);
    assert.equal(sheet.index, index);
    assert.equal(wb.sheet(index), sheet);
    assert.equal(wb.sheet(names[index]), sheet);
  });
}

test('edit calc writes a 3x3 grid with one iterative pass', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    const before = setupIterativeCycle(wb, ws, f);
    const grid = [
      [1, 2, 3],
      [4, 5, 6],
      [7, 8, 9],
    ];
    ws.setValues('D1', grid);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.deepEqual(
      [0, 1, 2].map((row) => [0, 1, 2].map((col) => ws.getTypedValue(row, col + 3).number)),
      grid,
    );
    assert.equal(ws.getTypedValue('A1').number, before + 1);
  });
});

test('edit calc preserves each calculation mode and calculates only in automatic modes', async () => {
  const f = await getModule();
  for (const [mode, passes] of [
    [f.CalcMode.Auto, 1],
    [f.CalcMode.AutoNoTable, 1],
    [f.CalcMode.Manual, 0],
  ]) {
    await withWorkbook((wb, module) => {
      const ws = wb.sheet(0);
      const before = setupIterativeCycle(wb, ws, module, mode);
      ws.setValues('D1', [[7]]);
      assert.equal(wb.getCalcMode(), mode);
      assert.equal(ws.getTypedValue('A1').number, before + passes);
    });
  }
});

test('edit calc leaves an empty grid without an edit or a calculation', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    const before = setupIterativeCycle(wb, ws, f);
    const batch = recordEditBatch(rawWorkbook, f);
    try {
      ws.setValues('D1', []);
      ws.setValues('D1', [[]]);
    } finally {
      batch.restore();
    }
    assert.deepEqual(batch.calls, []);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getTypedValue('A1').number, before);
  });
});

test('edit calc rejects an invalid grid before the edit', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    const before = setupIterativeCycle(wb, ws, f);
    const batch = recordEditBatch(rawWorkbook, f);
    try {
      expectFormulonError(() => ws.setValues('D1', [[1], [2, 3]]), f.StatusCode.InvalidArgument, [
        'values[1]=[]',
        'count=2',
      ]);
      expectFormulonError(() => ws.setValues(-1, 0, [[1]]), f.StatusCode.InvalidArgument);
      expectFormulonError(() => ws.setValues(0, -1, [[1]]), f.StatusCode.InvalidArgument);
    } finally {
      batch.restore();
    }
    assert.deepEqual(batch.calls, []);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getValue('D1'), null);
    assert.equal(ws.getFormula('D1'), null);
    assert.equal(ws.getTypedValue('A1').number, before);
  });
});

test('edit calc rejects a chartsheet without writing', async () => {
  const f = await getModule();
  const wb = f.Workbook.load(new Uint8Array(readFileSync(chartsheetFixture)));
  try {
    const mode = wb.getCalcMode();
    const chartsheet = wb.sheet(1);
    expectFormulonError(() => chartsheet.setValues('A1', [[1]]), f.StatusCode.InvalidArgument);
    assert.equal(wb.getCalcMode(), mode);
    // The refusal leaves no edit open: a worksheet write still calculates.
    wb.sheet(0).setValues('A1', [[1]]);
  } finally {
    wb.dispose();
  }
});

test('edit calc ends the edit after an array-child refusal, writes nothing and keeps cell coordinates', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    setupIterativeCycle(wb, ws, f);
    ws.setArrayFormula({ range: 'E2:E3', formula: '=SEQUENCE(2)' });
    const before = ws.getTypedValue('A1').number;
    const error = expectFormulonError(() => ws.setValues('D3', [[33, 44]]), f.StatusCode.PreconditionFailed, [
      'row=2',
      'col=4',
    ]);
    assert.equal(error.code, f.StatusCode.PreconditionFailed);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getValue('D3'), null);
    assert.equal(ws.getTypedValue('E3').number, 2);
    assert.equal(ws.getTypedValue('A1').number, before + 1);
  });
});

test('edit calc ends the edit and runs a pass after a first-cell array-child refusal', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    setupIterativeCycle(wb, ws, f);
    ws.setArrayFormula({ range: 'E2:E3', formula: '=SEQUENCE(2)' });
    const before = ws.getTypedValue('A1').number;
    expectFormulonError(() => ws.setValues('E3', [[44]]), f.StatusCode.PreconditionFailed, ['row=2', 'col=4']);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getTypedValue('E3').number, 2);
    assert.equal(ws.getTypedValue('A1').number, before + 1);
  });
});

test('edit calc writes three iteration-off formulas together as zeroes', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    // Excel measured: a Range write of the row is one edit, 0, 0, 0 with the circular reference reported.
    ws.setValues('D5', [['=E5+1', '=F5+1', '=D5+1']]);
    assert.deepEqual(
      ['D5', 'E5', 'F5'].map((cell) => ws.getTypedValue(cell).number),
      [0, 0, 0],
    );
    assert.ok(ws.listCircularReferences().length > 0);
  });
});

test('manual setValues cycle row reads 1, 1, 2', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    // Excel measured: under manual calculation a Range write lands every cell, then evaluates the formulas
    // in write order, 1, 1, 2.
    wb.setCalcMode(f.CalcMode.Manual);
    ws.setValues('D5', [['=E5+1', '=F5+1', '=D5+1']]);
    assert.deepEqual(
      ['D5', 'E5', 'F5'].map((cell) => ws.getTypedValue(cell).number),
      [1, 1, 2],
    );
  });
});

test('manual setValues chain row reads 1, 6, 5 with the volatile cell held, then 7, 6, 5 after recalc', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    // Excel measured: 1, 6, 5 after the write with RAND() held, 7, 6, 5 after Calculate.
    wb.setCalcMode(f.CalcMode.Manual);
    ws.setFormula('H1', '=RAND()');
    const volatile = ws.getTypedValue('H1').number;
    ws.setValues('A1', [['=B1+1', '=C1+1', 5]]);
    assert.deepEqual(
      ['A1', 'B1', 'C1'].map((cell) => ws.getTypedValue(cell).number),
      [1, 6, 5],
    );
    assert.equal(ws.getTypedValue('H1').number, volatile);
    wb.recalc();
    assert.deepEqual(
      ['A1', 'B1', 'C1'].map((cell) => ws.getTypedValue(cell).number),
      [7, 6, 5],
    );
  });
});

test('edit calc leaves an acyclic workbook dirty', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    ws.setValues('A1', [['=1+1']]);
    assert.equal(wb.hasDirtyCells(), true);
  });
});

test('edit calc reports a failure at the end of a successful write', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    const batch = recordEditBatch(rawWorkbook, f, 'endEditBatch');
    try {
      expectFormulonError(() => ws.setValues('A1', [[8]]), f.StatusCode.GraphScheduleFailed);
    } finally {
      batch.restore();
    }
    assert.deepEqual(batch.calls, ['beginEditBatch', 'endEditBatch']);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getTypedValue('A1').number, 8);
  });
});

test('edit calc keeps the cell refusal when ending the edit also fails', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    setupIterativeCycle(wb, ws, f);
    ws.setArrayFormula({ range: 'E2:E3', formula: '=SEQUENCE(2)' });
    const batch = recordEditBatch(rawWorkbook, f, 'endEditBatch');
    try {
      expectFormulonError(() => ws.setValues('D3', [[33, 44]]), f.StatusCode.PreconditionFailed, ['row=2', 'col=4']);
    } finally {
      batch.restore();
    }
    assert.deepEqual(batch.calls, ['beginEditBatch', 'endEditBatch']);
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getValue('D3'), null);
    ws.setValues('D4', [[1]]);
  });
});

test('edit calc writes nothing after a progress-callback reentry refusal', async () => {
  const f = await getModule();
  const owner = f.Workbook.createDefault();
  const target = f.Workbook.createDefault();
  try {
    const ownerSheet = owner.sheet(0);
    const targetSheet = target.sheet(0);
    owner.setCalcMode(f.CalcMode.Manual);
    owner.updateIterative({ enabled: true, maxIterations: 1, maxChange: 0 });
    ownerSheet.setFormula('A1', '=A1+1');
    owner.setCalcMode(f.CalcMode.Auto);

    let caught;
    owner.setIterativeProgress(() => {
      if (caught !== undefined) return;
      try {
        targetSheet.setValues('A1', [[1]]);
      } catch (error) {
        caught = error;
      }
    });
    try {
      owner.recalc();
    } finally {
      owner.setIterativeProgress(null);
    }

    assert.equal(caught?.name, 'FormulonError');
    assert.equal(caught?.code, f.StatusCode.GraphRecalcReentrant);
    assert.equal(target.getCalcMode(), f.CalcMode.Auto);
    assert.equal(targetSheet.getValue('A1'), null);
    assert.equal(targetSheet.getFormula('A1'), null);
    // The refused start leaves no edit open.
    targetSheet.setValues('A1', [[1]]);
    assert.equal(targetSheet.getTypedValue('A1').number, 1);
  } finally {
    if (!owner.disposed) owner.dispose();
    if (!target.disposed) target.dispose();
  }
});

test('edit calc keeps edit-applied context from the block write', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(rawWorkbook, 'setCellBlock', () => true, injected);
    let error;
    try {
      error = expectFormulonError(() => ws.setValues('A1', [[8]]), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }
    assert.equal(error.context, 'edit=applied');
    assert.equal(wb.getCalcMode(), f.CalcMode.Auto);
    assert.equal(ws.getTypedValue('A1').number, 8);
  });
});

test('edit calc tracks a sheet added before an existing sheet after an applied error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const first = wb.sheet(0);
    const second = wb.addSheet('Second');
    const third = wb.addSheet('Third');

    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'addSheet',
      ([name, position]) => name === 'Inserted' && position === 1,
      injected,
    );
    let error;
    try {
      error = expectFormulonError(
        () => wb.addSheet('Inserted', { insertBefore: second }),
        f.StatusCode.GraphScheduleFailed,
      );
    } finally {
      patch.restore();
    }

    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Workbook.addSheet');
    const inserted = wb.sheet('Inserted');
    assertSheetOrder(wb, ['Sheet1', 'Inserted', 'Second', 'Third'], [first, inserted, second, third]);
  });
});

test('edit calc tracks a sheet moved after an applied error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const first = wb.sheet(0);
    const second = wb.addSheet('Second');
    const third = wb.addSheet('Third');
    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'moveSheet',
      ([from, insertBefore]) => from === 2 && insertBefore === 0,
      injected,
    );
    let error;
    try {
      error = expectFormulonError(() => third.move(first), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }

    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Sheet.move');
    assertSheetOrder(wb, ['Third', 'Sheet1', 'Second'], [third, first, second]);
  });
});

test('edit calc keeps progress callback throws and tracks added removed and moved sheets', async () => {
  const f = await getModule();
  const addFailure = new f.FormulonError(f.StatusCode.InvalidArgument, 'user callback failure', 'edit=applied');
  const cases = [
    {
      thrown: addFailure,
      prepare: (wb) => ({ first: wb.sheet(0) }),
      edit: (wb) => wb.addSheet('Added'),
      verify: (wb, handles) => {
        const added = wb.sheet('Added');
        assertSheetOrder(wb, ['Sheet1', 'Added'], [handles.first, added]);
      },
    },
    {
      thrown: 'progress callback stop',
      prepare: (wb) => {
        const first = wb.sheet(0);
        const removed = wb.addSheet('Removed');
        const third = wb.addSheet('Third');
        return { first, removed, third };
      },
      edit: (wb, handles) => wb.removeSheet(handles.removed),
      verify: (wb, handles) => {
        assertSheetOrder(wb, ['Sheet1', 'Third'], [handles.first, handles.third]);
        expectFormulonError(() => handles.removed.index, f.StatusCode.NotFound);
      },
    },
    {
      thrown: undefined,
      prepare: (wb) => {
        const first = wb.sheet(0);
        const second = wb.addSheet('Second');
        const third = wb.addSheet('Third');
        return { first, second, third };
      },
      edit: (_wb, handles) => handles.third.move(handles.first),
      verify: (wb, handles) => {
        assertSheetOrder(wb, ['Third', 'Sheet1', 'Second'], [handles.third, handles.first, handles.second]);
      },
    },
    {
      thrown: 'progress callback stop',
      prepare: (wb) => ({ dates: wb.addSheet('Dates') }),
      edit: (_wb, handles) => handles.dates.setValue('B2', new Date(2024, 2, 1, 12)),
      verify: (_wb, handles) => {
        // The applied serial carries the date format a General cell takes, as a call that did not throw leaves it.
        assert.equal(handles.dates.getValue('B2'), 45352.5);
        assert.equal(handles.dates.getCellFormat('B2').numberFormat, 'm/d/yy h:mm');
      },
    },
  ];

  for (const scenario of cases) {
    await withWorkbook((wb, module) => {
      const cycleSheet = wb.sheet(0);
      setupIterativeCycle(wb, cycleSheet, module);
      const handles = scenario.prepare(wb);
      let callbackCalls = 0;
      wb.setIterativeProgress(() => {
        callbackCalls += 1;
        throw scenario.thrown;
      });
      try {
        expectSameThrownValue(() => scenario.edit(wb, handles), scenario.thrown);
      } finally {
        wb.setIterativeProgress(null);
      }
      assert.ok(callbackCalls > 0);
      scenario.verify(wb, handles);
    });
  }
});

test('edit calc tracks a default-named sheet after an applied error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const first = wb.sheet(0);
    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'addSheet',
      ([name, position]) => name === null && position === 1,
      injected,
    );
    let error;
    try {
      error = expectFormulonError(() => wb.addSheet(), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }
    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Workbook.addSheet');
    const added = wb.sheet('Sheet2');
    assertSheetOrder(wb, ['Sheet1', 'Sheet2'], [first, added]);
  });
});

test('edit calc tracks a copied sheet without a new name after an applied error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const first = wb.sheet(0);
    const second = wb.addSheet('Second');
    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'copySheet',
      ([source, position, name]) => source === 0 && position === 2 && name === null,
      injected,
    );
    let error;
    try {
      error = expectFormulonError(() => wb.copySheet(first), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }
    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Workbook.copySheet');
    const copied = wb.sheet('Sheet1 (2)');
    assertSheetOrder(wb, ['Sheet1', 'Second', 'Sheet1 (2)'], [first, second, copied]);

    const namedFailure = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const namedPatch = patchAfterRawSuccess(
      rawWorkbook,
      'copySheet',
      ([source, position, name]) => source === 0 && position === 1 && name === 'Named',
      namedFailure,
    );
    let namedError;
    try {
      namedError = expectFormulonError(
        () => wb.copySheet(first, { insertBefore: second, newName: 'Named' }),
        f.StatusCode.GraphScheduleFailed,
      );
    } finally {
      namedPatch.restore();
    }
    assert.equal(namedPatch.calls(), 1);
    assertAppliedError(namedError, f, 'Workbook.copySheet');
    const named = wb.sheet('Named');
    assertSheetOrder(wb, ['Sheet1', 'Named', 'Second', 'Sheet1 (2)'], [first, named, second, copied]);
  });
});

test('edit calc tracks a removed sheet after an applied error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const first = wb.sheet(0);
    const removed = wb.addSheet('Removed');
    const third = wb.addSheet('Third');
    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(rawWorkbook, 'removeSheet', ([index]) => index === 1, injected);
    let error;
    try {
      error = expectFormulonError(() => wb.removeSheet(removed), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }
    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Workbook.removeSheet');
    assertSheetOrder(wb, ['Sheet1', 'Third'], [first, third]);
    expectFormulonError(() => removed.index, f.StatusCode.NotFound);
  });
});

test('edit calc tracks a renamed sheet after an applied error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const sheet = wb.sheet(0);
    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'renameSheet',
      ([index, name]) => index === 0 && name === 'Renamed',
      injected,
    );
    let error;
    try {
      error = expectFormulonError(() => sheet.rename('Renamed'), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }
    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Sheet.rename');
    assert.equal(sheet.name, 'Renamed');
    assert.equal(wb.sheet('Renamed'), sheet);
    assert.equal(wb.hasSheet('Sheet1'), false);
  });
});

test('edit calc tracks a table added after an applied error and rejects a marker-like table name', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    const before = ws.listTables();
    const invalid = expectFormulonError(
      () => ws.addTable({ range: 'G1:H2', name: 'x edit=applied', columns: ['X', 'Y'] }),
      f.StatusCode.InvalidArgument,
    );
    assert.equal(invalid.message, 'Sheet.addTable input.name is not a valid table name');
    assert.equal(invalid.context, 'input.name="x edit=applied" display_name="x edit=applied"');
    assert.deepEqual(ws.listTables(), before);

    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'addTable',
      ([sheet, input]) => sheet === 0 && input?.name === 'Added',
      injected,
    );
    // Table handles are created on first lookup, so the call itself must look up the added table.
    const lookups = [];
    const restoreLookup = shadowRawMethod(
      rawWorkbook,
      'getTableRuntimeId',
      (original) =>
        function (...args) {
          lookups.push(args);
          return Reflect.apply(original, this, args);
        },
    );
    let error;
    try {
      error = expectFormulonError(
        () => ws.addTable({ range: 'D1:E2', name: 'Added', columns: ['X', 'Y'] }),
        f.StatusCode.GraphScheduleFailed,
      );
    } finally {
      restoreLookup();
      patch.restore();
    }
    assert.equal(patch.calls(), 1);
    assert.deepEqual(lookups, [[0, 0]]);
    assertAppliedError(error, f, 'Sheet.addTable');
    const table = ws.table('Added');
    assert.equal(table.name, 'Added');
    assert.equal(table.index, 0);
    assert.equal(ws.listTables()[0], table);
  });
});

function addPivotCacheForEditTest(ws, wb) {
  ws.setValues('A1', [
    ['Region', 'Amount'],
    ['East', 10],
    ['West', 30],
  ]);
  const cache = wb.addPivotCache();
  cache.setWorksheetSource({ range: 'A1:B3', sheet: 'Sheet1' });
  cache.addField('Region');
  cache.addField('Amount');
  cache.addFieldSharedItem(0, 'East');
  cache.addFieldSharedItem(0, 'West');
  for (const [region, amount] of [
    ['East', 10],
    ['West', 30],
  ]) {
    const record = cache.addRecord();
    cache.setRecordValue(record, 0, region);
    cache.setRecordValue(record, 1, amount);
  }
  return cache;
}

test('edit calc keeps a host registration whose add a progress callback throw interrupts', async () => {
  v8.setFlagsFromString('--expose-gc');
  const gc = vm.runInNewContext('gc');
  await withWorkbook(async (wb, f) => {
    const ws = wb.sheet(0);
    setupIterativeCycle(wb, ws, f);
    ws.setFormula('B1', '=HOSTTEST()');
    const stop = new Error('progress callback stop');
    let progressCalls = 0;
    let calls = 0;
    let collected = false;
    const callbacks = new FinalizationRegistry(() => {
      collected = true;
    });
    wb.setIterativeProgress(() => {
      progressCalls += 1;
      throw stop;
    });
    try {
      expectSameThrownValue(() => {
        const callback = () => ++calls;
        callbacks.register(callback, 'HOSTTEST');
        wb.addHostFunction({ name: 'HOSTTEST', recalcAlways: true }, callback);
      }, stop);
    } finally {
      wb.setIterativeProgress(null);
    }
    assert.ok(progressCalls > 0);
    assert.equal(wb.getHostFunction('HOSTTEST').name, 'HOSTTEST');

    // The registration alone keeps the callback alive across jobs.
    for (let round = 0; round < 10; round += 1) {
      gc();
      await new Promise((resolve) => setImmediate(resolve));
    }
    assert.equal(collected, false);
    const beforeRecalc = calls;
    wb.recalcFull();
    assert.ok(calls > beforeRecalc);
    assert.equal(ws.getTypedValue('B1').number, calls);

    wb.removeHostFunction('HOSTTEST');
    assert.equal(wb.getHostFunction('HOSTTEST'), null);
    const afterRemove = calls;
    wb.recalcFull();
    assert.equal(calls, afterRemove);
    for (let round = 0; round < 100 && !collected; round += 1) {
      gc();
      await new Promise((resolve) => setImmediate(resolve));
    }
    assert.equal(collected, true, 'removing the function releases its callback');
  });
});

test('edit calc tracks the detail sheet after an applied show-details error', async () => {
  await withRawFacade((wb, f, rawWorkbook) => {
    const ws = wb.sheet(0);
    const cache = addPivotCacheForEditTest(ws, wb);
    const pivot = ws.addPivot({ name: 'Pivot1', cacheId: cache.cacheId, anchor: 'E1' });
    pivot.setFieldAxis('Region', f.PivotAxis.Row);
    pivot.setFieldAxis('Amount', f.PivotAxis.Value);
    pivot.addDataField({ name: 'Sum of Amount', fieldIndex: 'Amount', aggregation: f.PivotAggregation.Sum });
    const cell = pivot
      .getLayout()
      .cells.find((item) => item.kind === f.PivotCellKind.GrandTotal && typeof item.value === 'number');
    assert.ok(cell);

    const injected = new f.FormulonError(
      f.StatusCode.GraphScheduleFailed,
      'injected calculation failure',
      'edit=applied',
    );
    const patch = patchAfterRawSuccess(
      rawWorkbook,
      'showPivotDetails',
      ([sheet, pivotIndex]) => sheet === 0 && pivotIndex === 0,
      injected,
    );
    let error;
    try {
      error = expectFormulonError(() => pivot.showDetails(cell.row, cell.col), f.StatusCode.GraphScheduleFailed);
    } finally {
      patch.restore();
    }

    assert.equal(patch.calls(), 1);
    assertAppliedError(error, f, 'Pivot.showDetails');
    assert.equal(wb.sheetCount, 2);
    assert.notEqual(wb.sheet(0), ws);
    assert.equal(ws.index, 1);
    assert.equal(wb.sheet(1), ws);
    assert.equal(ws.listPivots()[0], pivot);
  });
});
