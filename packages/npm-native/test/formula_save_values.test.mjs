// Values at the public entry: signs inside array constants, the kinds a save names when it defers a feature, and
// table columns read by the conditional aggregates. The deferred kinds reach a host only through the log records.

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import path from 'node:path';
import test from 'node:test';
import { fileURLToPath } from 'node:url';

import { getModule } from './smoke_support.mjs';
import { rewritePackage } from './zip_rewrite.mjs';

const repoRoot = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..', '..');
const childrenDir = path.join(repoRoot, 'tests', 'fixtures', 'excel', 'retained_children_edit');

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

/** Saves the workbook read from `bytes` as `format`; resolves once the `event` records satisfy `delivered`. */
async function saveWithRecords(f, bytes, format, event, delivered) {
  const wb = f.Workbook.load(bytes);
  const records = [];
  f.setLogSink((record) => records.push(record));
  f.setLogMinLevel(f.LogLevel.Warn);
  try {
    const saved = wb.saveWithDiagnostics(format);
    const matching = () => records.filter((r) => r.event === event);
    const deadline = Date.now() + 1000;
    while (!delivered(matching()) && Date.now() < deadline) {
      await new Promise((resolve) => setTimeout(resolve, 5));
    }
    return { saved, records: matching() };
  } finally {
    f.setLogMinLevel(f.LogLevel.Off);
    f.setLogSink(null);
    wb.dispose();
  }
}

test('a sign on a logical or error element of an array constant is a syntax error', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    for (const [formula, start, end] of [
      ['={-TRUE}', 3, 7],
      ['={+#N/A}', 3, 7],
      ['=SUM({-TRUE,2})', 7, 11],
    ]) {
      assert.throws(
        () => ws.setFormula('A1', formula),
        (e) => {
          assert.equal(e.name, 'FormulonError', formula);
          assert.equal(e.code, f.StatusCode.ParserUnexpectedToken, formula);
          assert.equal(e.message, 'Sheet.setFormula expected expression', formula);
          assert.equal(e.parseError.code, f.ParseErrorCode.ExpectedExpression, formula);
          assert.equal(e.parseError.start, start, formula);
          assert.equal(e.parseError.end, end, formula);
          return true;
        },
      );
      assert.equal(ws.getFormula('A1'), null, formula);
    }
    ws.setFormula('A1', '={-1}');
    assert.equal(ws.getFormula('A1'), '={-1}');
    ws.setFormula('A2', '={+1}');
    assert.equal(ws.getFormula('A2'), '={1}');
  });
});

test('an xlsb save names each deferred kind', async () => {
  const f = await getModule();
  const source = f.Workbook.createDefault();
  let plain;
  try {
    source.sheet(0).setValue('A1', 1);
    plain = source.save(f.WorkbookFormat.Xlsx);
  } finally {
    source.dispose();
  }
  const lossy = rewritePackage(plain, {
    'xl/worksheets/sheet1.xml': (xml) =>
      xml.replace(
        '</sheetData>',
        '</sheetData><scenarios unknownAttr="1"><scenario name="a"><inputCells r="A1" val="1"/></scenario>' +
          '<scenario name="b"><inputCells r="A1" val="2"/></scenario></scenarios>' +
          '<dataConsolidate function="median"/><oleObjects/>' +
          '<webPublishItems><webPublishItem id="1" divId="a" sourceType="query" destinationFile="b"/>' +
          '</webPublishItems>' +
          '<cellWatches><cellWatch r="A1:B2"/></cellWatches>' +
          '<ignoredErrors><ignoredError sqref="C3"/></ignoredErrors>',
      ),
    'xl/styles.xml': (xml) =>
      xml.replace('</styleSheet>', '<colors><mruColors><color rgb="FF112233"/></mruColors></colors></styleSheet>'),
  });

  const event = 'xlsb.writer.deferred';
  const base = await saveWithRecords(f, plain, f.WorkbookFormat.Xlsb, event, () => true);
  const { saved, records } = await saveWithRecords(f, lossy, f.WorkbookFormat.Xlsb, event, (r) => r.length >= 7);
  assert.equal(saved.deferredFeatureCount, base.saved.deferredFeatureCount + 8);
  for (const [kind, count] of [
    ['cell_watches', 1],
    ['ignored_errors', 1],
    ['scenarios', 2],
    ['data_consolidation', 1],
    ['web_publish_items', 1],
    ['worksheet_children', 1],
    ['styles', 1],
  ]) {
    assert.deepEqual(
      records.filter((r) => r.kind === kind).map((r) => r.count),
      [count],
      kind,
    );
  }
});

test('an xlsb save defers retained worksheet children and an xlsx save retained record blocks', async () => {
  const f = await getModule();
  const xlsx = new Uint8Array(readFileSync(path.join(childrenDir, 'ole_move_0_base.xlsx')));
  const toXlsb = await saveWithRecords(f, xlsx, f.WorkbookFormat.Xlsb, 'xlsb.writer.deferred', (r) =>
    r.some((record) => record.kind === 'worksheet_children'),
  );
  assert.deepEqual(
    toXlsb.records.filter((r) => r.kind === 'worksheet_children').map((r) => r.count),
    [1],
  );

  const xlsb = new Uint8Array(readFileSync(path.join(childrenDir, 'ole_move_0_base.xlsb')));
  const toXlsx = await saveWithRecords(
    f,
    xlsb,
    f.WorkbookFormat.Xlsx,
    'ooxml_writer.tail_records_left_out',
    (r) => r.length > 0,
  );
  assert.equal(toXlsx.saved.deferredFeatureCount, 1);
  assert.deepEqual(
    toXlsx.records.map((r) => r.blocks),
    [1],
  );
});

test('a table column is read as its area by the conditional aggregates', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    // Qty over A2:A5 holds 1, 2, a blank and 5.
    ws.setValue('A1', 'Qty');
    ws.setValue('A2', 1);
    ws.setValue('A3', 2);
    ws.setValue('A5', 5);
    ws.addTable({ range: 'A1:A5', name: 'Table1' });
    // The criteria column G ends at G1, above the last value rows of H.
    ws.setValue('G1', 'k');
    ws.setValue('H1', 1);
    ws.setValue('H8', 7);
    ws.setValue('H9', 9);
    const cases = [
      ['=COUNTIF(Table1[Qty],">1")', 2],
      ['=SUMIF(Table1[Qty],">1")', 7],
      ['=SUMPRODUCT(Table1[Qty])', 8],
      ['=COUNTBLANK(Table1[Qty])', 1],
      ['=SUMIF(G:G,"",H1)', 16],
      ['=AVERAGEIF(G:G,"",H1)', 8],
    ];
    cases.forEach(([formula], i) => {
      ws.setFormula(`D${i + 1}`, formula);
    });
    wb.recalc();
    cases.forEach(([formula, expected], i) => {
      assert.equal(ws.getValue(`D${i + 1}`), expected, formula);
    });
  });
});
