// A negative table index in a record is `IndexOutOfRange` at its path; one past 32 bits stays a `RangeError`.

import test from 'node:test';
import { assert, getModule } from './smoke_support.mjs';

const RANGE = 'A1:B3';
const XF = { fontIndex: 0, fillIndex: 0, borderIndex: 0, numFmtId: 0 };
const element = (dxfIndex) => ({ name: 'S', elements: [{ type: 0, dxfIndex }] });
const rule = (dxfIndex) => ({ type: 0, formula1: 'TRUE', ranges: 'A1', dxfIndex });
const column = (dxfIndex) => ({ range: RANGE, columns: [{ columnOffset: 0, dxfIndex }] });
const sorted = (dxfIndex) => ({ range: RANGE, sort: { range: 'A2:B3', conditions: [{ range: 'A2:A3', dxfIndex }] } });

// [call, path, run(wb, ws, value)]
const CASES = [
  ...['fontIndex', 'fillIndex', 'borderIndex', 'styleXfIndex'].flatMap((key) => [
    ['WorkbookOoxml.addCellXf', `record.${key}`, (wb, _ws, v) => wb.ooxml.addCellXf({ ...XF, [key]: v })],
    ['WorkbookOoxml.setCellXf', `record.${key}`, (wb, _ws, v) => wb.ooxml.setCellXf(0, { ...XF, [key]: v })],
    ['WorkbookOoxml.addCellStyleXf', `record.${key}`, (wb, _ws, v) => wb.ooxml.addCellStyleXf({ ...XF, [key]: v })],
    ['WorkbookOoxml.setCellStyleXf', `record.${key}`, (wb, _ws, v) => wb.ooxml.setCellStyleXf(0, { ...XF, [key]: v })],
  ]),
  ['Workbook.setCellStyle', 'record.styleXfIndex', (wb, _ws, v) => wb.setCellStyle({ name: 'S', styleXfIndex: v })],
  ['Workbook.setTableStyle', 'style.elements[0].dxfIndex', (wb, _ws, v) => wb.setTableStyle(element(v))],
  ['Sheet.addCfRule', 'rule.dxfIndex', (_wb, ws, v) => ws.addCfRule(rule(v))],
  ['Sheet.updateCfRule', 'patch.dxfIndex', (_wb, ws, v) => ws.updateCfRule(ws.addCfRule(rule()), { dxfIndex: v })],
  ['Sheet.setAutoFilter', 'filter.columns[0].dxfIndex', (_wb, ws, v) => ws.setAutoFilter(column(v))],
  ['Sheet.setAutoFilter', 'filter.sort.conditions[0].dxfIndex', (_wb, ws, v) => ws.setAutoFilter(sorted(v))],
];

for (const [call, path, run] of CASES) {
  test(`${call} ${path} refuses -1 as IndexOutOfRange`, async () => {
    const mod = await getModule();
    const wb = mod.Workbook.createDefault();
    try {
      const ws = wb.sheet(0);
      assert.throws(
        () => run(wb, ws, -1),
        (e) => {
          assert.equal(e.name, 'FormulonError', e.message);
          assert.equal(e.code, mod.StatusCode.IndexOutOfRange, e.message);
          assert.equal(e.message, `${call} ${path} -1 is out of range`);
          assert.equal(e.context, `${path}=-1`);
          return true;
        },
      );
      assert.throws(() => run(wb, ws, 2 ** 32), { name: 'RangeError', message: `${call} ${path} is too large` });
    } finally {
      wb.dispose();
    }
  });
}
