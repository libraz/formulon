// Namespace spelling of the raw sheet-XML setters: SpreadsheetML under a prefix is stored, and read back, in
// Excel's unprefixed spelling, and a root in another namespace is refused.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

const MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';

async function withSheet(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb.sheet(0), f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

const XML_SETTERS = [
  [
    'AutoFilterXml',
    '<autoFilter ref="A1:C10"><filterColumn colId="1"><filters><filter val="x"/></filters></filterColumn></autoFilter>',
  ],
  ['PageSetupXml', '<pageSetup paperSize="9" orientation="landscape"/>'],
  ['PageMarginsXml', '<pageMargins left="1" right="1" top="1" bottom="1" header="0.5" footer="0.5"/>'],
  ['PrintOptionsXml', '<printOptions gridLines="1"/>'],
  ['HeaderFooterXml', '<headerFooter><oddHeader>&amp;CTitle</oddHeader></headerFooter>'],
  ['SheetPrXml', '<sheetPr><outlinePr summaryBelow="0"/></sheetPr>'],
];

// `xml` with every element under `s:`, declared on the root.
function prefixed(xml) {
  const root = /^<([A-Za-z]+)/.exec(xml)[1];
  return xml.replace(/<(\/?)([A-Za-z])/g, '<$1s:$2').replace(`<s:${root}`, `<s:${root} xmlns:s="${MAIN}"`);
}

for (const [name, fragment] of XML_SETTERS) {
  test(`set${name}: SpreadsheetML under a prefix reads back in Excel's spelling`, async () => {
    await withSheet((ws) => {
      ws.ooxml[`set${name}`](fragment);
      const excel = ws.ooxml[`get${name}`]();
      ws.ooxml[`set${name}`](prefixed(fragment));
      const root = /^<([A-Za-z]+)/.exec(fragment)[1];
      // The respelled declaration stays on the root: as text for the print-settings group, and after the modelled
      // attributes for the AutoFilter.
      const expected =
        name === 'AutoFilterXml'
          ? excel.replace('<autoFilter ref="A1:C10"', `<autoFilter ref="A1:C10" xmlns="${MAIN}"`)
          : excel.replace(`<${root}`, `<${root} xmlns="${MAIN}"`);
      assert.equal(ws.ooxml[`get${name}`](), expected);
    });
  });

  test(`set${name}: a root in another namespace is refused and changes nothing`, async () => {
    await withSheet((ws, { StatusCode }) => {
      ws.ooxml[`set${name}`](fragment);
      const before = ws.ooxml[`get${name}`]();
      const root = /^<([A-Za-z]+)/.exec(fragment)[1];
      assert.throws(
        () => ws.ooxml[`set${name}`](fragment.replace(`<${root}`, `<${root} xmlns="urn:foreign"`)),
        (e) => e.name === 'FormulonError' && e.code === StatusCode.InvalidArgument,
      );
      assert.equal(ws.ooxml[`get${name}`](), before);
    });
  });
}
