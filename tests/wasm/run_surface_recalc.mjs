import assert from 'node:assert/strict';
import { StatusCode } from '../../packages/npm/common.mjs';
import { expectFailure, readZipEntryText, VAL, zipNames, zipStore } from './smoke_support.mjs';

/** The single cell of a 1 x 1 module `evaluateFormula` result. */
function scalar(result) {
  assert.equal(result.rows, 1);
  assert.equal(result.cols, 1);
  return result.cells[0][0];
}

/** Replaces the one occurrence of `from` in `text`. */
function replaceOnce(text, from, to) {
  assert.equal(text.split(from).length, 2, from);
  return text.replace(from, to);
}

/**
 * A1 = 1, B1 = A1+1 and C1 = "a"&" " in an automatic workbook with the current calcId, B1 storing 99 and C1
 * storing "a"; `fullCalcOnLoad` asks for a recalculation on open.
 */
function staleCacheBook(Module, fullCalcOnLoad) {
  const wb = Module.Workbook.createDefault();
  let bytes;
  try {
    wb.setNumber(0, 0, 0, 1);
    wb.setFormula(0, 0, 1, '=A1+1');
    wb.setFormula(0, 0, 2, '="a"&" "');
    wb.recalc();
    bytes = wb.save();
  } finally {
    wb.delete();
  }
  const calcPr = fullCalcOnLoad ? '<calcPr calcId="191029" fullCalcOnLoad="1"/>' : '<calcPr calcId="191029"/>';
  const parts = zipNames(bytes).map((name) => {
    let body = readZipEntryText(bytes, name);
    if (name === 'xl/workbook.xml') {
      body = replaceOnce(body, '<calcPr calcId="191029"/>', calcPr);
    }
    if (name === 'xl/worksheets/sheet1.xml') {
      body = replaceOnce(
        replaceOnce(body, '<v>2</v>', '<v>99</v>'),
        '<v xml:space="preserve">a </v>',
        '<v xml:space="preserve">a</v>',
      );
    }
    return [name, body];
  });
  return Module.Workbook.load(zipStore(parts));
}

export function registerSurfaceRecalc(Module, test, threadsBuild) {
  test('every tabulated power of ten is the correctly rounded value', () => {
    for (let n = 0; n <= 308; ++n) {
      assert.equal(scalar(Module.evaluateFormula(`=10^${n}`)).number, Number(`1e${n}`), `10^${n}`);
    }
  });

  test('every factorial is the product taken from its argument down', () => {
    for (let n = 0; n <= 170; ++n) {
      let product = 1;
      for (let i = n; i >= 1; --i) {
        product *= i;
      }
      assert.equal(scalar(Module.evaluateFormula(`=FACT(${n})`)).number, product, `FACT(${n})`);
    }
  });

  test('a workbook saved under the current calculation engine opens with its stored values until recalcFull', () => {
    // 0 is automatic calculation, 1 manual.
    for (const mode of [0, 1]) {
      const wb = staleCacheBook(Module, false);
      try {
        wb.setCalcMode(mode);
        assert.equal(wb.hasDirtyCells(), false);
        assert.equal(wb.getValue(0, 0, 1).number, 99);
        assert.equal(wb.getValue(0, 0, 2).text, 'a');
        wb.recalcFull();
        assert.equal(wb.getValue(0, 0, 1).number, 2);
        assert.equal(wb.getValue(0, 0, 2).text, 'a ');
        assert.equal(wb.hasDirtyCells(), false);
      } finally {
        wb.delete();
      }
    }
    const asked = staleCacheBook(Module, true);
    try {
      assert.equal(asked.hasDirtyCells(), true);
      asked.recalc();
      assert.equal(asked.getValue(0, 0, 1).number, 2);
      assert.equal(asked.getValue(0, 0, 2).text, 'a ');
    } finally {
      asked.delete();
    }
  });

  test('Workbook.recalcFullParallel recomputes every formula and refuses before marking anything', () => {
    const wb = staleCacheBook(Module, false);
    try {
      expectFailure(() => wb.recalcFullParallel(9), StatusCode.SecurityResourceLimit);
      expectFailure(() => wb.recalcFullParallel(-1), StatusCode.InvalidArgument);
      assert.throws(() => wb.recalcFullParallel(1.5), RangeError);
      assert.throws(() => wb.recalcFullParallel(undefined), TypeError);
      assert.equal(wb.hasDirtyCells(), false);
      assert.equal(wb.getValue(0, 0, 1).number, 99);
      const stats = wb.recalcFullParallel(1);
      assert.equal(stats.cellsEvaluated, 2);
      assert.equal(stats.workerThreadsStarted, 0);
      assert.equal(wb.getValue(0, 0, 1).number, 2);
      assert.equal(wb.getValue(0, 0, 2).text, 'a ');
    } finally {
      wb.delete();
    }
  });

  test('getVersion is non-empty', () => {
    const v = Module.getVersion();
    assert.equal(typeof v, 'string');
    assert.ok(v.length > 0, `expected non-empty version, got ${JSON.stringify(v)}`);
  });

  test('getSpill and getArrayFormula read null outside a spill or block', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 1);
      wb.recalc();
      assert.equal(wb.getSpill(0, 25, 25), null);
      assert.equal(wb.getArrayFormula(0, 25, 25), null);
    } finally {
      wb.delete();
    }
  });

  test('the status name is no longer a module function', () => {
    assert.equal(Module.getStatusName, undefined);
  });

  test('the display name of an error is no longer a module function', () => {
    assert.equal(Module.getErrorDisplayName, undefined);
  });

  test('evaluateFormula(=SUM(1,2,3)) returns NUMBER 6', () => {
    const r = scalar(Module.evaluateFormula('=SUM(1,2,3)'));
    assert.equal(r.kind, VAL.NUMBER);
    assert.equal(r.number, 6);
  });

  test('evaluateFormula(=IF(TRUE,1,2)) returns NUMBER 1', () => {
    const r = scalar(Module.evaluateFormula('=IF(TRUE,1,2)'));
    assert.equal(r.kind, VAL.NUMBER);
    assert.equal(r.number, 1);
  });

  test('evaluateFormula evaluates intersection read-only and returns #NULL!', () => {
    const r = scalar(Module.evaluateFormula('=A1 B1'));
    assert.equal(r.kind, VAL.ERROR);
    assert.equal(r.errorCode, 0); // ErrorCode::Null / #NULL!
  });

  test('evaluateFormula(=CONCAT) returns TEXT "hello world"', () => {
    const r = scalar(Module.evaluateFormula('=CONCAT("hello"," ","world")'));
    assert.equal(r.kind, VAL.TEXT);
    assert.equal(r.text, 'hello world');
  });

  test('evaluateFormula returns the whole array result', () => {
    const r = Module.evaluateFormula('={1,2;3,4}');
    assert.equal(r.rows, 2);
    assert.equal(r.cols, 2);
    assert.deepEqual(
      r.cells.map((row) => row.map((v) => v.number)),
      [
        [1, 2],
        [3, 4],
      ],
    );
  });

  test('numeric comparisons share the 15-digit bucket without fuzzy exact lookups', () => {
    const operators = [
      ['=', true],
      ['<>', false],
      ['<', false],
      ['<=', true],
      ['>', false],
      ['>=', true],
    ];
    for (const [operator, expected] of operators) {
      const r = scalar(Module.evaluateFormula(`=7.1${operator}7.1000000000000005`));
      assert.equal(r.kind, VAL.BOOL, `operator=${operator}`);
      assert.equal(r.boolean, expected, `operator=${operator}`);
    }

    // MATCH and XLOOKUP exact modes intentionally retain literal IEEE equality;
    // the formula comparison bucket must not make their exact guards fuzzy.
    // Populate the two worksheet values through setNumber so the parser's
    // decimal-literal canonicalisation cannot collapse the adjacent doubles.
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 7.1);
      wb.setNumber(0, 1, 0, 7.1000000000000005);
      wb.setFormula(0, 2, 0, '=MATCH(A2,A1:A1,0)');
      wb.setFormula(0, 3, 0, '=XLOOKUP(A2,A1:A1,A1:A1,"MISS",0)');
      wb.recalc();

      const match = wb.getValue(0, 2, 0);
      assert.equal(match.kind, VAL.ERROR);
      assert.equal(match.errorCode, 6); // ErrorCode::NA / #N/A.

      const xlookup = wb.getValue(0, 3, 0);
      assert.equal(xlookup.kind, VAL.TEXT);
      assert.equal(xlookup.text, 'MISS');
    } finally {
      wb.delete();
    }
  });

  test('Workbook construction + setNumber + recalc + getValue', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.equal(wb.disposed, false);
      assert.equal(wb.getSheetCount(), 1);
      const nameRes = wb.getSheetName(0);
      assert.equal(nameRes, 'Sheet1');

      wb.setNumber(0, 0, 0, 42);
      wb.setFormula(0, 1, 0, '=A1*2');
      wb.recalc();

      const a1 = wb.getValue(0, 0, 0);
      assert.equal(a1.kind, VAL.NUMBER);
      assert.equal(a1.number, 42);

      const b1 = wb.getValue(0, 1, 0);
      assert.equal(b1.kind, VAL.NUMBER);
      assert.equal(b1.number, 84);

      // addSheet should grow sheetCount.
      wb.addSheet('Second', wb.getSheetCount());
      assert.equal(wb.getSheetCount(), 2);
    } finally {
      wb.delete();
    }
  });

  test('hasDirtyCells tracks changes since the last full recalculation', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.equal(wb.hasDirtyCells(), false);
      wb.setNumber(0, 0, 0, 1);
      wb.setFormula(0, 1, 0, '=A1+1');
      // Z100 depends on A1 but lies outside the viewport recalculated below.
      wb.setFormula(0, 99, 25, '=A1*2');
      assert.equal(wb.hasDirtyCells(), true);
      wb.recalc();
      assert.equal(wb.hasDirtyCells(), false);
      wb.setNumber(0, 0, 0, 2);
      assert.equal(wb.hasDirtyCells(), true);
      // A viewport recalculation leaves dirty the cells outside what it computes.
      wb.recalcViewport(0, { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 });
      assert.equal(wb.hasDirtyCells(), true);
      wb.recalc();
      assert.equal(wb.hasDirtyCells(), false);
      // A workbook Formulon created reloads with its cached values.
      const loaded = Module.Workbook.load(wb.save());
      try {
        assert.equal(loaded.hasDirtyCells(), false);
      } finally {
        loaded.delete();
      }
    } finally {
      wb.delete();
    }
  });

  test('Workbook.recalcParallel gives an INDIRECT the value a later chain ends on', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setFormula(0, 0, 0, '=INDIRECT(B1)');
      wb.setFormula(0, 0, 1, '="C"&1');
      wb.setFormula(0, 0, 2, '=D1+1');
      wb.setFormula(0, 0, 3, '=E1+1');
      wb.setFormula(0, 0, 4, '=F1+1');
      wb.setNumber(0, 0, 5, 5);
      wb.recalcParallel(2);
      assert.equal(wb.getValue(0, 0, 2).number, 8);
      assert.equal(wb.getValue(0, 0, 0).number, 8);
    } finally {
      wb.delete();
    }
  });

  test('Workbook.recalcParallel evaluates a wide DAG and reports bounded telemetry', () => {
    const wb = Module.Workbook.createDefault();
    const branchCount = 32;
    try {
      wb.setNumber(0, 0, 0, 1);
      for (let i = 0; i < branchCount; i += 1) {
        const row = i + 1;
        wb.setFormula(0, row, 1, `=A1+${i + 2}`);
        wb.setFormula(0, row, 2, `=B${row + 1}*2`);
      }

      const parallel = wb.recalcParallel(4);
      assert.equal(typeof parallel.cellsEvaluated, 'number');
      assert.equal(typeof parallel.sccsProcessed, 'number');
      assert.equal(typeof parallel.parallelSteps, 'number');
      assert.ok(parallel.cellsEvaluated > 0);
      assert.ok(parallel.sccsProcessed > 0);
      if (!threadsBuild) {
        // Without pthreads every launch is refused, so the pass runs serially.
        assert.equal(parallel.workerThreadsStarted, 0);
      }
      if (parallel.workerThreadsStarted <= 1) {
        // OS launch refusal or a partial launch of one worker is a documented
        // successful serial degradation.
        assert.equal(parallel.workerThreadsUsed, 0);
        assert.equal(parallel.parallelSteps, 0);
        assert.ok(parallel.serialFallbackSteps > 0, `stats=${JSON.stringify(parallel)}`);
      } else {
        assert.ok(parallel.parallelSteps > 0, `stats=${JSON.stringify(parallel)}`);
        assert.ok(parallel.workerThreadsStarted >= 2);
        assert.ok(parallel.workerThreadsStarted <= 4);
        assert.ok(parallel.workerThreadsUsed > 0);
        assert.ok(parallel.workerThreadsUsed <= parallel.workerThreadsStarted);
      }

      const first = wb.getValue(0, 1, 1);
      const last = wb.getValue(0, branchCount, 2);
      assert.equal(first.kind, VAL.NUMBER);
      assert.equal(last.kind, VAL.NUMBER);
      assert.equal(first.number, 3);
      assert.equal(last.number, (1 + branchCount + 1) * 2);

      wb.setNumber(0, 0, 0, 5);
      const callerOnly = wb.recalcParallel(1);
      assert.equal(callerOnly.parallelSteps, 0);
      assert.ok(callerOnly.serialFallbackSteps > 0);
      assert.equal(callerOnly.workerThreadsStarted, 0);
      assert.equal(callerOnly.workerThreadsUsed, 0);
      assert.equal(wb.getValue(0, branchCount, 2).number, (5 + branchCount + 1) * 2);

      expectFailure(() => wb.recalcParallel(9), StatusCode.SecurityResourceLimit);
      expectFailure(() => wb.recalcParallel(-1), StatusCode.InvalidArgument);
      assert.throws(() => wb.recalcParallel(2 ** 32 + 1), RangeError);

      for (const invalidThreadCount of [
        -0.5,
        1.5,
        Number.NaN,
        Number.POSITIVE_INFINITY,
        Number.NEGATIVE_INFINITY,
        null,
        undefined,
      ]) {
        const expected = invalidThreadCount === null || invalidThreadCount === undefined ? TypeError : RangeError;
        assert.throws(() => wb.recalcParallel(invalidThreadCount), expected, String(invalidThreadCount));
      }
    } finally {
      wb.delete();
    }
  });

  test('paginate exposes page geometry', () => {
    const wb = Module.Workbook.createDefault();
    try {
      // Asserts the result's shape, not the page geometry: how many rows
      // fit a page is the print engine's business and is pinned by the
      // native print suite against Excel. Row 400 is far enough down to
      // force a break under any plausible body height.
      wb.setNumber(0, 0, 0, 1);
      wb.setNumber(0, 400, 0, 2);
      const result = wb.getPagination(0);
      assert.ok(result.pageCount >= 2, `pageCount=${result.pageCount}`);
      assert.deepEqual(result.printArea, []);
      assert.ok(result.rowBreaks.length > 0);
      assert.deepEqual(
        result.rowBreaks,
        [...new Set(result.rowBreaks)].sort((a, b) => a - b),
      );
      assert.deepEqual(result.columnBreaks, []);
    } finally {
      wb.delete();
    }
  });

  test('setPinnedNow / getPinnedNow drive the clock seam, and setPinnedNow(null) releases the pin', () => {
    const wb = Module.Workbook.createDefault();
    try {
      // Unpinned by default: the workbook follows the host clock.
      assert.equal(wb.getPinnedNow(), null);

      wb.setPinnedNow(2026, 4, 23, 15, 30, 45);
      assert.deepEqual(wb.getPinnedNow(), {
        year: 2026,
        month: 4,
        day: 23,
        hour: 15,
        minute: 30,
        second: 45,
      });

      // 2026-04-23 is serial 46135 under the 1900 date system.
      wb.setFormula(0, 0, 0, '=TODAY()');
      wb.recalc();
      const a1 = wb.getValue(0, 0, 0);
      assert.equal(a1.kind, VAL.NUMBER);
      assert.equal(a1.number, 46135);

      // The pin is a calendar instant, not a normalising constructor.
      expectFailure(() => wb.setPinnedNow(2026, 13, 1, 0, 0, 0));
      expectFailure(() => wb.setPinnedNow(2025, 2, 29, 0, 0, 0));

      wb.setPinnedNow(null);
      assert.equal(wb.getPinnedNow(), null);
      // Releasing an unpinned workbook is a no-op; a lone non-null argument is refused.
      wb.setPinnedNow(null);
      assert.throws(() => wb.setPinnedNow(5), TypeError);
    } finally {
      wb.delete();
    }
  });

  test('a disposed workbook reports BindingInvalidHandle before any argument error', () => {
    const wb = Module.Workbook.createDefault();
    wb.dispose();
    try {
      expectFailure(() => wb.setPinnedNow(5), StatusCode.BindingInvalidHandle);
      expectFailure(() => wb.addMerge(0, 'not a range'), StatusCode.BindingInvalidHandle);
      expectFailure(() => wb.updatePivotOptions(0, 0, undefined), StatusCode.BindingInvalidHandle);
    } finally {
      wb.delete();
    }
  });
}
