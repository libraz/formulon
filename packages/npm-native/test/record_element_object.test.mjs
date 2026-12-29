// A non-object element of an array of records is a TypeError naming the element, not one of its members.
import test from 'node:test';
import { assert, getModule } from './smoke_support.mjs';

const stops = { stops: [5] };
const CASES = [
  ['Workbook.setTableStyle style.elements[0]', (wb) => wb.setTableStyle({ name: 'S', elements: [5] })],
  ['WorkbookOoxml.addFill record.gradient.stops[0]', (wb) => wb.ooxml.addFill({ gradient: stops })],
  ['WorkbookOoxml.setFill record.gradient.stops[0]', (wb) => wb.ooxml.setFill(0, { gradient: stops })],
  ['WorkbookOoxml.addDxf input.fill.gradient.stops[0]', (wb) => wb.ooxml.addDxf({ fill: { gradient: stops } })],
];

for (const [path, run] of CASES) {
  test(`${path} must be an object`, async () => {
    const mod = await getModule();
    const wb = mod.Workbook.createDefault();
    try {
      assert.throws(() => run(wb), { name: 'TypeError', message: `${path} must be an object` });
    } finally {
      wb.dispose();
    }
  });
}
