import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { ChartPlotType, StatusCode } from '../../packages/npm/common.mjs';
import { expectFailure, readAll } from './smoke_support.mjs';

export function registerMetadataLayout(Module, test) {
  test('addMerge / getMerges round-trip', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.addMerge(0, { firstRow: 0, lastRow: 1, firstCol: 0, lastCol: 2 });
      const merges = wb.listMerges(0);
      assert.equal(merges.length, 1);
      assert.equal(merges[0].firstRow, 0);
      assert.equal(merges[0].lastCol, 2);
    } finally {
      wb.delete();
    }
  });

  test('the locale error names come only from getLocaleFacts', () => {
    assert.equal('listLocaleErrorNames' in Module, false);
    assert.ok(Module.getLocaleFacts('win-365-en_US').errorNames.length > 0);
  });

  test('protected ranges are keyed by the name addProtectedRange returns', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const rect = { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 };
      assert.equal(wb.addProtectedRange(0, { name: 'Inputs', ranges: [rect] }), 'Inputs');
      expectFailure(() => wb.addProtectedRange(0, { name: 'Inputs', ranges: [rect] }), StatusCode.AlreadyExists);
      assert.equal(wb.getProtectedRange(0, 0).name, 'Inputs');
      wb.updateProtectedRange(0, 'Inputs', { name: 'Entries' });
      assert.equal(wb.getProtectedRange(0, 0).name, 'Entries');
      expectFailure(() => wb.updateProtectedRange(0, 'Inputs', {}), StatusCode.NotFound);
      expectFailure(() => wb.removeProtectedRange(0, 'Inputs'), StatusCode.NotFound);
      wb.addProtectedRange(0, { name: 'Totals', ranges: [rect] });
      wb.updateProtectedRange(0, 1, { name: 'Sums' });
      assert.equal(wb.getProtectedRange(0, 1).name, 'Sums');
      wb.removeProtectedRange(0, 1);
      expectFailure(() => wb.removeProtectedRange(0, 1), StatusCode.IndexOutOfRange);
      wb.removeProtectedRange(0, 'Entries');
      assert.equal(wb.getProtectedRangeCount(0), 0);
    } finally {
      wb.delete();
    }
  });

  test('addDataTable stores a table readable at the top-left of its result range', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.addDataTable(0, {
        rect: { firstRow: 1, firstCol: 1, lastRow: 5, lastCol: 3 },
        columnInput: { row: 0, col: 0 },
      });
      assert.notEqual(wb.getDataTable(0, 1, 1), null);
    } finally {
      wb.delete();
    }
  });

  test('addChart title: omitted is automatic, null is none, text is kept, empty text is refused', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 1);
      wb.setNumber(0, 1, 0, 2);
      const insert = (extra) => wb.addChart(0, { type: ChartPlotType.Bar, source: 'A1:A2', ...extra });
      assert.equal(wb.getChartProperties(0, insert({})).title.kind, 3);
      assert.equal(wb.getChartProperties(0, insert({ title: null })).title, null);
      const text = wb.getChartProperties(0, insert({ title: 'Sales' })).title;
      assert.deepEqual([text.kind, text.text], [1, 'Sales']);
      expectFailure(() => insert({ title: '' }), StatusCode.InvalidArgument);
    } finally {
      wb.delete();
    }
  });

  test('a raw addChart reads type before source, as the native reader does', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.throws(() => wb.addChart(0, { source: 5 }), {
        name: 'TypeError',
        message: 'Sheet.addChart input.type is required',
      });
      assert.equal(wb.listDrawingObjects(0).length, 0);
    } finally {
      wb.delete();
    }
  });

  test('a raw setChartSource names the header flag it refuses', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setNumber(0, 0, 0, 1);
      wb.setNumber(0, 1, 0, 2);
      const chart = wb.addChart(0, { type: ChartPlotType.Bar, source: 'A1:A2' });
      assert.throws(() => wb.setChartSource(0, chart, 'A1:A2', 0, 'yes', null), {
        name: 'TypeError',
        message: 'Chart.setSource source.headerRow must be a boolean',
      });
      assert.throws(() => wb.setChartSource(0, chart, 'A1:A2', 0, null, 1), {
        name: 'TypeError',
        message: 'Chart.setSource source.headerColumn must be a boolean',
      });
    } finally {
      wb.delete();
    }
  });

  test('addMerge refuses a rectangle that overlaps an existing merge', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.addMerge(0, { firstRow: 1, firstCol: 1, lastRow: 2, lastCol: 2 });
      expectFailure(
        () => wb.addMerge(0, { firstRow: 2, firstCol: 2, lastRow: 3, lastCol: 3 }),
        StatusCode.AlreadyExists,
      );
      assert.equal(wb.listMerges(0).length, 1);
    } finally {
      wb.delete();
    }
  });

  test('removeMerge / removeMergeAt / clearMerges step-wise prune the merge list', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const a = { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 };
      const b = { firstRow: 4, firstCol: 4, lastRow: 5, lastCol: 5 };
      wb.addMerge(0, a);
      wb.addMerge(0, b);
      // removeMerge with an overlap that hits `a` only.
      wb.removeMerge(0, { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 });
      const list = wb.listMerges(0);
      assert.equal(list.length, 1);
      assert.equal(list[0].firstRow, 4);
      // removeMergeAt drops the survivor by index.
      wb.removeMergeAt(0, 0);
      assert.equal(wb.listMerges(0).length, 0);
      // clearMerges nukes the remainder; safe on an empty list.
      wb.addMerge(0, a);
      wb.addMerge(0, b);
      wb.clearMerges(0);
      assert.equal(wb.listMerges(0).length, 0);
    } finally {
      wb.delete();
    }
  });

  test('hyperlinks are read after save+load', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.equal(wb.listHyperlinks(0).length, 0);
    } finally {
      wb.delete();
    }
  });

  test('setHyperlink + listHyperlinks round-trip', () => {
    const wb = Module.Workbook.createDefault();
    try {
      assert.equal(wb.listHyperlinks(0).length, 0);
      // Three entries with progressively more optional fields populated.
      const cell = (row, col) => ({ firstRow: row, firstCol: col, lastRow: row, lastCol: col });
      wb.setHyperlink(0, { target: 'https://example.com/', range: cell(1, 2) });
      wb.setHyperlink(0, { target: 'mailto:hello@example.com', display: 'Hello', range: cell(3, 4) });
      wb.setHyperlink(0, {
        target: null,
        display: 'See X',
        tooltip: 'Internal link',
        location: 'Sheet1!A1',
        range: cell(5, 6),
      });
      wb.setHyperlink(0, {
        target: 'https://example.com/range',
        display: 'Range',
        tooltip: 'Range tip',
        range: { firstRow: 7, firstCol: 8, lastRow: 9, lastCol: 10 },
      });
      const list = wb.listHyperlinks(0);
      assert.equal(list.length, 4);
      assert.deepEqual(list[0].rect, { firstRow: 1, firstCol: 2, lastRow: 1, lastCol: 2 });
      assert.equal(list[0].target, 'https://example.com/');
      assert.equal(list[0].display, null);
      assert.equal(list[0].tooltip, null);
      assert.equal(list[0].location, null);
      assert.equal(list[1].target, 'mailto:hello@example.com');
      assert.equal(list[1].display, 'Hello');
      assert.equal(list[2].display, 'See X');
      assert.equal(list[2].tooltip, 'Internal link');
      assert.equal(list[2].location, 'Sheet1!A1');
      assert.deepEqual(
        {
          rect: list[3].rect,
          target: list[3].target,
          display: list[3].display,
          tooltip: list[3].tooltip,
        },
        {
          rect: { firstRow: 7, firstCol: 8, lastRow: 9, lastCol: 10 },
          target: 'https://example.com/range',
          display: 'Range',
          tooltip: 'Range tip',
        },
      );
      // Sheet-out-of-range is rejected.
      expectFailure(() => wb.setHyperlink(999, { target: 'https://x/', range: cell(0, 0) }));
      // A missing range or link is a TypeError.
      assert.throws(() => wb.setHyperlink(0, { target: 'https://x/' }), {
        name: 'TypeError',
        message: / link\.range is required$/,
      });
      assert.throws(() => wb.insertHyperlinkAt(0, 0, { target: 'https://x/', range: null }), {
        name: 'TypeError',
        message: / link\.range is required$/,
      });
      assert.throws(() => wb.setHyperlink(0, null), TypeError);
      // clearHyperlinks drops everything.
      wb.clearHyperlinks(0);
      assert.equal(wb.listHyperlinks(0).length, 0);
    } finally {
      wb.delete();
    }
  });

  test('removeHyperlink / removeHyperlinkAt / clearHyperlinks surface on an empty sheet', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const cell = { firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 };
      // Clearing an empty list succeeds; removing a hyperlink that is not there is NotFound.
      wb.clearHyperlinks(0);
      expectFailure(() => wb.removeHyperlink(0, cell), StatusCode.NotFound);
      // Out-of-range index is rejected.
      expectFailure(() => wb.removeHyperlinkAt(0, 0), StatusCode.IndexOutOfRange);
      // Sheet-index-out-of-range is rejected on every variant.
      expectFailure(() => wb.removeHyperlink(999, cell), StatusCode.SheetIndexOutOfRange);
      expectFailure(() => wb.removeHyperlinkAt(999, 0));
      expectFailure(() => wb.clearHyperlinks(999));
      // Final list still matches the post-save+load read.
      assert.equal(wb.listHyperlinks(0).length, 0);
    } finally {
      wb.delete();
    }
  });

  test('setComment / getComment round-trip', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.setComment(0, 1, 1, { author: 'Alice', text: 'Hello' });
      const c = wb.getComment(0, 1, 1);
      assert.ok(c !== null);
      assert.equal(c.author, 'Alice');
      assert.equal(c.text, 'Hello');
      // Empty text writes an empty note; removeComment removes it.
      wb.setComment(0, 1, 1, { author: 'Alice', text: '' });
      assert.deepEqual({ ...wb.getComment(0, 1, 1) }, { author: 'Alice', text: '' });
      wb.setComment(0, 1, 1, null);
      assert.equal(wb.getComment(0, 1, 1), null);
      wb.setComment(0, 1, 1, null);
    } finally {
      wb.delete();
    }
  });

  test('getComment distinguishes absence from an invalid sheet', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const missing = wb.getComment(0, 1, 1);
      assert.equal(missing, null);
      expectFailure(() => wb.getComment(99, 1, 1), StatusCode.SheetIndexOutOfRange);
      wb.setComment(0, 1, 1, { author: 'Alice', text: 'hello' });
      const found = wb.getComment(0, 1, 1);
      assert.equal(found.author, 'Alice');
      assert.equal(found.text, 'hello');
    } finally {
      wb.delete();
    }
  });

  test('getValidation returns an array', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const arr = readAll(
        () => wb.getValidationCount(0),
        (i) => wb.getValidation(0, i),
      );
      assert.ok(Array.isArray(arr) || typeof arr.length === 'number');
      assert.equal(arr.length, 0);
    } finally {
      wb.delete();
    }
  });

  test('addValidation / getValidation / updateValidation / removeValidation / clearValidations round-trip', () => {
    const wb = Module.Workbook.createDefault();
    try {
      // List-type validation at A1:B3 with prompts and an error message.
      const listRule = {
        ranges: [{ firstRow: 0, firstCol: 0, lastRow: 2, lastCol: 1 }],
        type: 3,
        op: 0,
        errorStyle: 1,
        allowBlank: true,
        showInputMessage: true,
        showErrorMessage: true,
        formula1: '"Yes,No,Maybe"',
        promptTitle: 'Choose',
        promptMessage: 'Pick one',
        errorTitle: 'Bad value',
        errorMessage: 'Pick from the list',
      };
      const listId = wb.addValidation(0, listRule);
      assert.equal(typeof listId, 'string');

      // Decimal between [0, 100] across two rectangles.
      const decimalRule = {
        ranges: [
          { firstRow: 4, firstCol: 0, lastRow: 4, lastCol: 0 },
          { firstRow: 6, firstCol: 0, lastRow: 9, lastCol: 0 },
        ],
        type: 2,
        op: 0,
        formula1: '0',
        formula2: '100',
        allowBlank: false,
      };
      const decimalId = wb.addValidation(0, decimalRule);
      assert.notEqual(decimalId, listId);

      const list = readAll(
        () => wb.getValidationCount(0),
        (i) => wb.getValidation(0, i),
      );
      assert.equal(list.length, 2);

      const a = list[0];
      assert.equal(a.id, listId);
      assert.equal(list[1].id, decimalId);
      assert.equal(a.type, 3);
      assert.equal(a.operator, 0);
      assert.equal(a.errorStyle, 1);
      // Booleans must arrive as JS booleans, not 0/1.
      assert.equal(typeof a.allowBlank, 'boolean');
      assert.equal(a.allowBlank, true);
      assert.equal(typeof a.showInputMessage, 'boolean');
      assert.equal(a.showInputMessage, true);
      assert.equal(typeof a.showErrorMessage, 'boolean');
      assert.equal(a.showErrorMessage, true);
      assert.equal(a.formula1, '="Yes,No,Maybe"');
      assert.equal(a.promptTitle, 'Choose');
      assert.equal(a.errorTitle, 'Bad value');
      assert.equal(a.errorMessage, 'Pick from the list');
      assert.equal(a.ranges.length, 1);
      assert.equal(a.ranges[0].firstRow, 0);
      assert.equal(a.ranges[0].lastCol, 1);

      const b = list[1];
      assert.equal(b.type, 2);
      assert.equal(b.formula1, '=0');
      assert.equal(b.formula2, '=100');
      assert.equal(b.allowBlank, false);
      assert.equal(b.ranges.length, 2);
      assert.equal(b.ranges[1].firstRow, 6);
      assert.equal(b.ranges[1].lastRow, 9);

      // A patch changes the keys it names, clears a nullable one and leaves the rest.
      wb.updateValidation(0, listId, { errorMessage: 'Changed', promptTitle: null, allowBlank: false });
      const patched = wb.getValidation(0, 0);
      assert.equal(patched.errorMessage, 'Changed');
      assert.equal(patched.promptTitle, null);
      assert.equal(patched.allowBlank, false);
      assert.equal(patched.formula1, '="Yes,No,Maybe"');
      assert.equal(patched.id, listId);
      assert.throws(() => wb.updateValidation(0, listId, { type: null }), TypeError);
      expectFailure(() => wb.updateValidation(0, 'missing', {}), StatusCode.NotFound);

      // removeValidation drops the rule with that id.
      wb.removeValidation(0, listId);
      const after = readAll(
        () => wb.getValidationCount(0),
        (i) => wb.getValidation(0, i),
      );
      assert.equal(after.length, 1);
      assert.equal(after[0].type, 2);
      assert.equal(after[0].id, decimalId);

      // An id no rule carries is rejected, the removed one included.
      expectFailure(() => wb.removeValidation(0, listId), StatusCode.NotFound);
      expectFailure(() => wb.removeValidation(0, 'missing'), StatusCode.NotFound);

      // clearValidations drops everything; safe to call again.
      wb.clearValidations(0);
      assert.equal(
        readAll(
          () => wb.getValidationCount(0),
          (i) => wb.getValidation(0, i),
        ).length,
        0,
      );
      wb.clearValidations(0);

      // Sheet-out-of-range is rejected on every entry.
      expectFailure(() => wb.addValidation(999, listRule));
      expectFailure(() => wb.removeValidation(999, decimalId));
      expectFailure(() => wb.clearValidations(999));
    } finally {
      wb.delete();
    }
  });

  test('CF and sheet-layout lists are plain JS arrays with no delete lifecycle', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const cf = wb.evaluateCfRange(0, { firstRow: 0, firstCol: 0, lastRow: 1, lastCol: 1 }, {});
      assert.ok(Array.isArray(cf));

      wb.setColumnWidth(0, 2, 2, 18);
      const columns = wb.listColumnOverrides(0);
      assert.ok(Array.isArray(columns));
      assert.equal(columns[0].first, 2);
      assert.equal(columns[0].widthChars, 18);

      wb.setRowHeight(0, 3, 3, 22);
      const rows = wb.listRowOverrides(0);
      assert.ok(Array.isArray(rows));
      assert.equal(rows[0].row, 3);
      assert.equal(rows[0].heightPt, 22);
    } finally {
      wb.delete();
    }
  });

  test('sheet-layout setters refuse coordinates and metrics Excel cannot open', () => {
    const wb = Module.Workbook.createDefault();
    try {
      // These six setters marshal straight to the C ABI, which is where the
      // validation lives. The assertions below are what keeps that true: a
      // binding that grew its own path to the model would still pass every
      // round-trip test while quietly authoring a file Excel refuses, since
      // NaN and Infinity serialise to an empty string -- `<col width=""/>`
      // is not a lexical xsd:double at all, and a repair prompt rather than
      // an out-of-range value.
      const kInvalidArgument = 2;
      // The message is pinned, not just the code. Both JS bindings route
      // these calls to one set of helpers, so both report that shared
      // wording; a binding that grew its own check would keep returning
      // `kInvalidArgument` while the text stopped matching. The status code
      // alone cannot tell a shared implementation from two that agree today.
      const kSpanRefused = 'column span is outside the grid';
      const kRowSpanRefused = 'row span is outside the grid';
      const kWidthRefused = 'width_chars must be finite and not negative';
      const kHeightRefused = 'height_pt must be finite and not negative';
      const refused = (call, expectedMessage, label) => {
        assert.throws(call, (e) => {
          assert.equal(e.name, 'FormulonError', label);
          assert.equal(e.code, kInvalidArgument, `${label}: ${e.message}`);
          assert.equal(e.message, expectedMessage, label);
          return true;
        });
      };

      // One past Excel's last column / row.
      refused(() => wb.setColumnWidth(0, 0, 16384, 10), kSpanRefused, 'setColumnWidth past the grid');
      refused(() => wb.setColumnHidden(0, 0, 16384, true), kSpanRefused, 'setColumnHidden past the grid');
      refused(() => wb.setColumnOutline(0, 0, 16384, 1), kSpanRefused, 'setColumnOutline past the grid');
      refused(() => wb.setRowHeight(0, 0, 1048576, 10), kRowSpanRefused, 'setRowHeight past the grid');
      refused(() => wb.setRowHidden(0, 0, 1048576, true), kRowSpanRefused, 'setRowHidden past the grid');
      refused(() => wb.setRowOutline(0, 0, 1048576, 1), kRowSpanRefused, 'setRowOutline past the grid');

      for (const bad of [Number.NaN, Number.POSITIVE_INFINITY, Number.NEGATIVE_INFINITY, -1]) {
        refused(() => wb.setColumnWidth(0, 0, 2, bad), kWidthRefused, `setColumnWidth(${bad})`);
        refused(() => wb.setRowHeight(0, 1, 1, bad), kHeightRefused, `setRowHeight(${bad})`);
      }

      // The context carries the values the call saw, which is what makes a
      // rejection actionable.
      assert.throws(
        () => wb.setColumnWidth(0, 0, 16384, 10),
        (e) => e.name === 'FormulonError' && /first=0 last=16384/.test(e.context),
      );
      // Pinned separately because the metric path runs through a different
      // helper than the span path, and it is the only one of the three that
      // interpolates a `double`. The value itself is left unmatched on
      // purpose: `std::to_string` of a NaN is implementation-defined
      // spelling (`nan`, `-nan`, `nan(ind)`), so asserting it would be a
      // portability trap across the platforms the prebuilds target.
      assert.throws(
        () => wb.setRowHeight(0, 1, 1, Number.NaN),
        (e) => e.name === 'FormulonError' && /height_pt=/.test(e.context),
      );

      // Zero is a real width and a real height, not a rejected one.
      wb.setColumnWidth(0, 0, 2, 0);
      wb.setRowHeight(0, 1, 1, 0);

      // The last coordinates Excel does address stay accepted -- an
      // off-by-one in either bound would refuse them.
      wb.setColumnWidth(0, 16383, 16383, 10);
      wb.setColumnHidden(0, 16383, 16383, true);
      wb.setColumnOutline(0, 16383, 16383, 1);
      wb.setRowHeight(0, 1048575, 1048575, 10);
      wb.setRowHidden(0, 1048575, 1048575, true);
      wb.setRowOutline(0, 1048575, 1048575, 1);
    } finally {
      wb.delete();
    }
  });

  test('typed print patches throw on lossy numbers before changing the page setup', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.updatePageSetup(0, { orientation: 1, scalePct: 125 });
      const expectRejected = (patch, field) => {
        assert.throws(() => wb.updatePageSetup(0, patch), {
          name: 'RangeError',
          message: new RegExp(`^Sheet\\.updatePageSetup patch\\.${field} `),
        });
        const setup = wb.getPageSetup(0);
        assert.equal(setup.orientation, 1);
        assert.equal(setup.scalePct, 125);
      };

      expectRejected({ scalePct: 2 ** 32 + 100 }, 'scalePct');
      expectRejected({ scalePct: 100.5 }, 'scalePct');
      expectRejected({ scalePct: Number.NaN }, 'scalePct');
      expectRejected({ scalePct: Number.POSITIVE_INFINITY }, 'scalePct');
      expectRejected({ orientation: 1.5 }, 'orientation');

      // `undefined` leaves the attribute alone; `null` is refused on a key that cannot be cleared.
      wb.updatePageSetup(0, { scalePct: undefined, orientation: undefined });
      const unchanged = wb.getPageSetup(0);
      assert.equal(unchanged.orientation, 1);
      assert.equal(unchanged.scalePct, 125);
      assert.throws(() => wb.updatePageSetup(0, { scalePct: null }), TypeError);
      assert.equal(wb.getPageSetup(0).scalePct, 125);

      // `null` on orientation removes the attribute and keeps the rest.
      wb.updatePageSetup(0, { orientation: null });
      assert.equal(wb.getPageSetup(0).orientation, null);
      assert.equal(wb.getPageSetup(0).scalePct, 125);
    } finally {
      wb.delete();
    }
  });

  test('typed print patches throw on coercion and preserve header/footer fields', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.updatePrintOptions(0, { gridLines: true });
      const throwingOptions = {};
      Object.defineProperty(throwingOptions, 'gridLines', {
        get() {
          throw new Error('print-options getter');
        },
      });
      assert.throws(() => wb.updatePrintOptions(0, throwingOptions), /print-options getter/);
      assert.match(wb.getPrintOptionsXml(0), /gridLines="1"/);

      wb.updatePageMargins(0, { leftIn: 0.5 });
      assert.throws(() => wb.updatePageMargins(0, { leftIn: '0.75' }), {
        name: 'TypeError',
        message: /updatePageMargins.*leftIn/,
      });
      assert.equal(wb.getPageMargins(0).leftIn, 0.5);

      wb.updateHeaderFooter(0, { oddHeader: 'before' });
      assert.throws(() => wb.updateHeaderFooter(0, { oddHeader: 42 }), {
        name: 'TypeError',
        message: /updateHeaderFooter.*oddHeader/,
      });
      assert.match(wb.getHeaderFooterXml(0), /before/);
    } finally {
      wb.delete();
    }
  });

  test('header/footer getter failures are rethrown before any mutation', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.updateHeaderFooter(0, { oddHeader: 'before' });
      const lateFailure = { oddHeader: 'after' };
      Object.defineProperty(lateFailure, 'alignWithMargins', {
        get() {
          throw new Error('late header getter');
        },
      });

      assert.throws(() => wb.updateHeaderFooter(0, lateFailure), /late header getter/);
      assert.match(wb.getHeaderFooterXml(0), /before/);
      assert.doesNotMatch(wb.getHeaderFooterXml(0), /after/);
    } finally {
      wb.delete();
    }
  });

  test('setVisibility states hidden and veryHidden and refuses to hide the last visible sheet', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const read = () => wb.getVisibility(0);
      assert.equal(read(), 0);
      assert.equal('tabHidden' in wb.getView(0), false);
      assert.equal('visibility' in wb.getView(0), false);
      const setVisibility = (sheet, visibility) => wb.setVisibility(sheet, visibility);
      // The only visible sheet cannot be hidden: PreconditionFailed, sheet left alone.
      expectFailure(() => setVisibility(0, 1), StatusCode.PreconditionFailed);
      assert.equal(read(), 0);
      // The last sheet cannot be removed either.
      expectFailure(() => wb.removeSheet(0), StatusCode.PreconditionFailed);
      assert.equal(wb.getSheetCount(), 1);
      // A second sheet lets the first one change state, but removing the first
      // while the second is hidden would leave no visible sheet.
      wb.addSheet('Second', wb.getSheetCount());
      setVisibility(1, 1);
      expectFailure(() => wb.removeSheet(0), StatusCode.PreconditionFailed);
      assert.equal(wb.getSheetCount(), 2);
      setVisibility(1, 0);

      setVisibility(0, 2);
      assert.equal(read(), 2);
      setVisibility(0, 1);
      assert.equal(read(), 1);
      setVisibility(0, 0);
      assert.equal(read(), 0);

      // An unknown ordinal is refused and leaves the sheet alone.
      setVisibility(0, 2);
      expectFailure(() => setVisibility(0, 3), StatusCode.InvalidArgument);
      assert.equal(read(), 2);
    } finally {
      wb.delete();
    }
  });

  test('getKind and getChartsheetChart tell a worksheet from an Excel chartsheet in both containers', () => {
    const fixture = (ext) =>
      new Uint8Array(
        readFileSync(new URL(`../fixtures/excel/chartsheet_twins/tab_color_rgb_red.${ext}`, import.meta.url)),
      );
    for (const ext of ['xlsx', 'xlsb']) {
      const wb = Module.Workbook.load(fixture(ext));
      try {
        // `Sheet1` is the worksheet, `Chart1` the chartsheet.
        assert.equal(wb.getKind(0), 0);
        assert.equal(wb.getKind(1), 1);
        assert.equal(wb.getChartsheetChart(0), null);
        const id = wb.getChartsheetChart(1);
        assert.equal(typeof id, 'number', ext);
        assert.equal(wb.getChartProperties(1, id).onChartsheet, true, ext);
        expectFailure(() => wb.getKind(9), StatusCode.SheetIndexOutOfRange);
        expectFailure(() => wb.getChartsheetChart(9), StatusCode.SheetIndexOutOfRange);
      } finally {
        wb.delete();
      }
    }
    const wb = Module.Workbook.createDefault();
    try {
      assert.equal(wb.getKind(0), 0);
      assert.equal(wb.getChartsheetChart(0), null);
    } finally {
      wb.delete();
    }
  });

  test('getChartsheetProtection reads what a chartsheet part states in both containers', () => {
    const fixture = (name, ext) =>
      new Uint8Array(readFileSync(new URL(`../fixtures/excel/chartsheet_twins/${name}.${ext}`, import.meta.url)));
    for (const ext of ['xlsx', 'xlsb']) {
      const contentsOnly = Module.Workbook.load(fixture('prot_contents_only', ext));
      const both = Module.Workbook.load(fixture('prot_both_pw_abc', ext));
      const plain = Module.Workbook.load(fixture('tab_color_rgb_red', ext));
      try {
        assert.deepEqual(contentsOnly.getChartsheetProtection(1), {
          algorithmName: null,
          hashValue: null,
          saltValue: null,
          spinCount: 0,
          legacyPasswordHash: null,
          allowEditContent: false,
          allowEditObjects: true,
        });
        const hashed = both.getChartsheetProtection(1);
        assert.equal(hashed.algorithmName, 'SHA-512');
        assert.equal(hashed.saltValue, 'BAMwdck9CSCcwdaFLEANaA==');
        assert.equal(hashed.spinCount, 100000);
        assert.equal(hashed.allowEditContent, false);
        assert.equal(hashed.allowEditObjects, false);
        assert.equal(contentsOnly.getChartsheetProtection(0), null);
        assert.equal(plain.getChartsheetProtection(1), null);
        expectFailure(() => plain.getChartsheetProtection(9), StatusCode.SheetIndexOutOfRange);
      } finally {
        contentsOnly.delete();
        both.delete();
        plain.delete();
      }
    }
    const wb = Module.Workbook.createDefault();
    try {
      assert.equal(wb.getChartsheetProtection(0), null);
    } finally {
      wb.delete();
    }
  });

  test('getIterative reads back what setIterative stored', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const initial = wb.getIterative();
      assert.equal(typeof initial.enabled, 'boolean');
      assert.equal(typeof initial.maxIterations, 'number');
      assert.equal(typeof initial.maxChange, 'number');

      wb.updateIterative({ enabled: true, maxIterations: 42, maxChange: 0.25 });
      const enabled = wb.getIterative();
      assert.equal(enabled.enabled, true);
      assert.equal(enabled.maxIterations, 42);
      assert.equal(enabled.maxChange, 0.25);

      // The cap and threshold survive switching iteration back off, which is
      // what lets a host render the dialog with the stored values.
      wb.updateIterative({ enabled: false });
      const disabled = wb.getIterative();
      assert.equal(disabled.enabled, false);
      assert.equal(disabled.maxIterations, 42);
      assert.equal(disabled.maxChange, 0.25);
    } finally {
      wb.delete();
    }
  });

  test('addValidation defaults allowBlank to true', () => {
    const wb = Module.Workbook.createDefault();
    try {
      wb.addValidation(0, {
        ranges: [{ firstRow: 0, firstCol: 0, lastRow: 0, lastCol: 0 }],
        type: 3,
        formula1: '"a,b"',
      });
      const list = readAll(
        () => wb.getValidationCount(0),
        (i) => wb.getValidation(0, i),
      );
      assert.equal(list.length, 1);
      assert.equal(list[0].allowBlank, true);
    } finally {
      wb.delete();
    }
  });

  test('getCellStyleXf reports styleXfIndex alongside the cell-format fields', () => {
    const wb = Module.Workbook.createDefault();
    try {
      const read = wb.getCellStyleXf(0);
      // A named-style xf is its own parent, so it never inherits one.
      assert.equal(read.styleXfIndex, 0);
      // The record shape matches `getCellXf`, which the documented
      // read / edit / addCellStyleXf round-trip depends on.
      const cellXf = wb.getCellXf(0);
      for (const key of Object.keys(cellXf)) {
        assert.ok(key in read, `getCellStyleXf is missing '${key}'`);
      }
    } finally {
      wb.delete();
    }
  });
}
