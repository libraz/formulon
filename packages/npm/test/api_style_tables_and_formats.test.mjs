// Style tables, number formats, table style defaults, save formats and enum spellings through the public entry.

import assert from 'node:assert/strict';
import test from 'node:test';

import { getModule } from './smoke_support.mjs';

async function withWorkbook(fn) {
  const f = await getModule();
  const wb = f.Workbook.createDefault();
  try {
    return await fn(wb, f);
  } finally {
    if (!wb.disposed) wb.dispose();
  }
}

test('ooxml.setCellStyleXf replaces a cell-style xf and keeps its index', async () => {
  await withWorkbook((wb, f) => {
    const { ooxml } = wb;
    const font = ooxml.addFont({ ...ooxml.getFont(0), bold: true });
    const before = ooxml.getCellStyleXf(0);
    ooxml.setCellStyleXf(0, { ...before, fontIndex: font, applyFont: true });
    assert.equal(ooxml.getCellStyleXf(0).fontIndex, font);
    assert.throws(
      () => ooxml.setCellStyleXf(1000000, before),
      (e) => e.name === 'FormulonError' && e.code === f.StatusCode.IndexOutOfRange,
    );
  });
});

test('ooxml.listNumberFormats lists declared formats in id order', async () => {
  await withWorkbook((wb) => {
    const a = wb.ooxml.addNumberFormat('0.000');
    const b = wb.ooxml.addNumberFormat('0.0000');
    const listed = wb.ooxml.listNumberFormats();
    const ids = listed.map((n) => n.numFmtId);
    assert.deepEqual(
      ids,
      [...ids].sort((x, y) => x - y),
    );
    assert.deepEqual(
      listed.find((n) => n.numFmtId === a),
      { numFmtId: a, numberFormat: '0.000' },
    );
    assert.deepEqual(
      listed.find((n) => n.numFmtId === b),
      { numFmtId: b, numberFormat: '0.0000' },
    );
  });
});

test('ooxml.addNumberFormat reads the code as typed in the profile locale', async () => {
  await withWorkbook((wb) => {
    wb.setProfileId('mac-365-ja_JP');
    const comma = wb.ooxml.addNumberFormat('0\u3001');
    assert.equal(wb.ooxml.getNumberFormat(comma), '0,');
    assert.equal(wb.ooxml.addNumberFormat('0,'), comma);
    assert.equal(wb.ooxml.addNumberFormat('0\uFF05'), 9);
    const ws = wb.sheet(0);
    ws.updateCellFormat('A1', { numberFormat: '0\u3002' });
    assert.equal(ws.getCellFormat('A1').numberFormat, '0.');
    assert.equal(wb.ooxml.getDxf(wb.ooxml.addDxf({ numberFormat: '0\uFF05' })).numberFormat, '0%');
  });
});

test('ooxml.addNumberFormat refuses a new code past the custom cap', async () => {
  await withWorkbook((wb, f) => {
    const { ooxml } = wb;
    for (let i = 0; i < 206; i += 1) ooxml.addNumberFormat(`0"c${i}"`);
    const refused = (e) => e.name === 'FormulonError' && e.code === f.StatusCode.PreconditionFailed;
    assert.throws(() => ooxml.addNumberFormat('0"new"'), refused);
    assert.throws(() => ooxml.addDxf({ numberFormat: '0"new"' }), refused);
    assert.ok(ooxml.addNumberFormat('0"c0"') >= 164);
    assert.equal(ooxml.addNumberFormat('0.00'), 2);
  });
});

test('a new number format code Excel refuses fails with InvalidArgument from every setter', async () => {
  await withWorkbook((wb, f) => {
    const { ooxml } = wb;
    const refused = (e) => e.name === 'FormulonError' && e.code === f.StatusCode.InvalidArgument;
    assert.throws(() => ooxml.addNumberFormat('0d'), refused);
    assert.throws(() => ooxml.addDxf({ numberFormat: 'General0' }), refused);
    assert.throws(() => wb.sheet(0).updateCellFormat('A1', { numberFormat: '@0' }), refused);
    assert.equal(ooxml.addNumberFormat('0"x"'), 164);
  });
});

test('setCellStyle takes outlineLevel and defaults styleXfIndex', async () => {
  await withWorkbook((wb) => {
    // Only the RowLevel_n / ColLevel_n built-ins (builtinId 1 and 2) carry an outline level.
    wb.setCellStyle({ name: 'RowLevel_3', builtinId: 1, outlineLevel: 2 });
    const style = wb.getCellStyle('RowLevel_3');
    assert.equal(style.outlineLevel, 2);
    assert.equal(style.styleXfIndex, 0);
    assert.equal('iLevel' in style, false);
    wb.setCellStyle({ name: 'Plain' });
    assert.equal(wb.getCellStyle('Plain').outlineLevel, 0);
    wb.setCellStyle(style);
    assert.equal(wb.getCellStyle('RowLevel_3').outlineLevel, 2);
  });
});

test('WorkbookFormat is Xlsx 0 and Xlsb 1', async () => {
  await withWorkbook((wb, f) => {
    assert.deepEqual({ ...f.WorkbookFormat }, { Xlsx: 0, Xlsb: 1 });
    const xlsx = wb.save(f.WorkbookFormat.Xlsx);
    assert.equal(xlsx[0], 0x50);
    assert.deepEqual(wb.save(), xlsx);
    assert.ok(wb.save(f.WorkbookFormat.Xlsb).length > 0);
    assert.throws(
      () => wb.save(2),
      (e) => e.name === 'FormulonError' && e.code === f.StatusCode.InvalidArgument,
    );
  });
});

test('CF match icon reads iconSet and iconIndex', async () => {
  await withWorkbook((wb, f) => {
    const ws = wb.sheet(0);
    ws.setValues('A1', [[1], [2], [3]]);
    ws.addCfRule({
      type: f.CfRuleType.IconSet,
      ranges: 'A1:A3',
      iconSet: {
        name: f.IconSetName.ThreeArrows,
        thresholds: [
          { type: f.CfValueObjectType.Percent, value: '33' },
          { type: f.CfValueObjectType.Percent, value: '67' },
        ],
      },
    });
    const icons = ws
      .evaluateCfRange('A1:A3')
      .flatMap((cell) => cell.matches)
      .filter((m) => m.kind === f.CfMatchKind.IconSet);
    assert.ok(icons.length > 0);
    for (const m of icons) {
      assert.equal(m.icon.iconSet, f.IconSetName.ThreeArrows);
      assert.equal(typeof m.icon.iconIndex, 'number');
      assert.equal('setName' in m.icon, false);
      assert.equal('index' in m.icon, false);
    }
  });
});

test('table style defaults use tableStyleName and pivotStyleName', async () => {
  await withWorkbook((wb) => {
    wb.updateTableStyleDefaults({ tableStyleName: 'TableStyleMedium2', pivotStyleName: 'PivotStyleLight16' });
    const read = wb.getTableStyleDefaults();
    assert.equal(read.tableStyleName, 'TableStyleMedium2');
    assert.equal(read.pivotStyleName, 'PivotStyleLight16');
    assert.equal('tableStyle' in read, false);
    assert.equal('pivotStyle' in read, false);
    wb.updateTableStyleDefaults({ tableStyleName: null });
    assert.equal(wb.getTableStyleDefaults().tableStyleName, null);
    assert.equal(wb.getTableStyleDefaults().pivotStyleName, 'PivotStyleLight16');
  });
});

test('PivotCellKind spells Column out', async () => {
  await withWorkbook((wb, f) => {
    assert.equal(f.PivotCellKind.ColumnLabel, 2);
    assert.equal(f.PivotCellKind.ColumnSubtotal, 5);
    assert.equal('ColLabel' in f.PivotCellKind, false);
    assert.equal('ColSubtotal' in f.PivotCellKind, false);
  });
});

test('a cell font cleared of its size or name takes the Normal font, and of its colour has none', async () => {
  await withWorkbook((wb, f) => {
    wb.setDefaultFont({ name: 'Arial', sizePt: 14 });
    assert.equal(wb.ooxml.getFont(0).sizePt, 14);
    const ws = wb.sheet(0);
    ws.updateCellFormat('B2', { font: { name: 'Courier New', sizePt: 20, color: '#FF0000' } });
    assert.equal(ws.getCellFormat('B2').font.sizePt, 20);

    ws.updateCellFormat('B2', { font: { name: null, sizePt: null, color: null } });
    const font = ws.getCellFormat('B2').font;
    assert.equal(font.sizePt, 14);
    assert.equal(font.name, 'Arial');
    assert.equal(font.color.kind, f.ColorKind.None);

    const added = wb.ooxml.addFont({ name: 'Courier New' });
    assert.equal(wb.ooxml.getFont(added).sizePt, 14);
    const unnamed = wb.ooxml.addFont({ sizePt: 9 });
    assert.equal(wb.ooxml.getFont(unnamed).name, 'Arial');

    wb.setDefaultFont({ name: 'Calibri' });
    assert.equal(wb.ooxml.getFont(0).sizePt, 14);
  });
});

test('a font charset outside 0..255 is InvalidArgument; 0 reads back absent and 255 as stated', async () => {
  await withWorkbook((wb, f) => {
    const isInvalid = (e) => e.name === 'FormulonError' && e.code === f.StatusCode.InvalidArgument;
    const before = wb.ooxml.listFonts().length;
    for (const charset of [-1, 256]) {
      assert.throws(() => wb.ooxml.addFont({ name: 'Arial', charset }), isInvalid, `charset ${charset}`);
      assert.throws(() => wb.ooxml.addDxf({ font: { name: 'Arial', charset } }), isInvalid, `dxf charset ${charset}`);
    }
    assert.equal(wb.ooxml.listFonts().length, before);
    for (const [charset, expected] of [
      [0, null],
      [255, 255],
    ]) {
      assert.equal(wb.ooxml.getFont(wb.ooxml.addFont({ name: 'Arial', charset })).charset, expected);
      assert.equal(wb.ooxml.getDxf(wb.ooxml.addDxf({ font: { name: 'Arial', charset } })).font.charset, expected);
    }
  });
});

test('a font patch stating a name unlinks it from the theme; a size-only patch keeps the link', async () => {
  await withWorkbook((wb0, f) => {
    const wb = f.Workbook.createForProfile('mac-365-ja_JP');
    try {
      const ws = wb.sheet(0);
      assert.equal(ws.getCellFormat('B2').font.scheme, f.FontScheme.Minor);
      ws.updateCellFormat('B2', { font: { sizePt: 14 } });
      assert.equal(ws.getCellFormat('B2').font.scheme, f.FontScheme.Minor);
      ws.updateCellFormat('B2', { font: { name: ws.getCellFormat('B2').font.name } });
      assert.equal(ws.getCellFormat('B2').font.scheme, f.FontScheme.None);
      ws.updateCellFormat('B2', { font: { name: 'Arial' } });
      const font = ws.getCellFormat('B2').font;
      assert.equal(font.name, 'Arial');
      assert.equal(font.scheme, f.FontScheme.None);
      assert.equal(font.family, f.FontFamily.Swiss);
      assert.equal(font.charset, null);
      ws.updateCellFormat('C3', { font: { name: 'Arial', scheme: f.FontScheme.Major } });
      assert.equal(ws.getCellFormat('C3').font.scheme, f.FontScheme.Major);
    } finally {
      wb.dispose();
    }
  });
});

// The family and charset Excel gives a renamed cell font, per profile; none of the renamed fonts keeps a scheme.
const RENAME_FACES = [
  ['mac-365-ja_JP', '\u6e38\u30b4\u30b7\u30c3\u30af', 2, 128],
  ['mac-365-ja_JP', 'Aptos Narrow', null, null],
  ['mac-365-ja_JP', '\u6e38\u660e\u671d', 1, 128],
  ['mac-365-ja_JP', 'Calibri', 2, null],
  ['mac-365-en_US', '\u6e38\u30b4\u30b7\u30c3\u30af', null, 128],
  ['mac-365-en_US', 'Aptos Narrow', 2, null],
];

for (const [profile, face, family, charset] of RENAME_FACES) {
  test(`renaming a cell font to ${face} in ${profile} states family ${family} and charset ${charset}`, async () => {
    await withWorkbook((wb0, f) => {
      const wb = f.Workbook.createForProfile(profile);
      try {
        const ws = wb.sheet(0);
        ws.updateCellFormat('B2', { font: { name: face } });
        wb.save();
        const font = ws.getCellFormat('B2').font;
        assert.equal(font.name, face);
        assert.equal(font.scheme, f.FontScheme.None);
        assert.equal(font.family, family);
        assert.equal(font.charset, charset);
      } finally {
        wb.dispose();
      }
    });
  });
}

test('a format patch whose groups state nothing changes nothing', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    const before = ws.getCellFormat('B2');
    const xf = wb.ooxml.getCellXf(ws.ooxml.getEffectiveStyle('B2').xfIndex);
    ws.updateCellFormat('B2', { font: {}, fill: {}, border: {}, alignment: {}, protection: {} });
    assert.deepEqual(ws.getCellFormat('B2'), before);
    assert.deepEqual(wb.ooxml.getCellXf(ws.ooxml.getEffectiveStyle('B2').xfIndex), xf);
  });
});

test('a formula entered into a General cell takes the number format its text gives', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    const numFmt = (a1) => wb.ooxml.getCellXf(ws.ooxml.getEffectiveStyle(a1).xfIndex).numFmtId;
    ws.updateCellFormat('A1', { numberFormat: '0.00' });
    ws.setFormula('B1', '=TODAY()');
    ws.setFormula('C1', '=SUM(A1)+1');
    ws.setFormula('D1', '=A1/2');
    ws.setArrayFormula({ range: 'E1', formula: '=NOW()' });
    ws.updateCellFormat('F1', { numberFormat: '0%' });
    const percent = numFmt('F1');
    ws.setFormula('F1', '=NOW()');
    assert.equal(numFmt('B1'), 14);
    assert.equal(numFmt('C1'), numFmt('A1'));
    assert.equal(numFmt('D1'), 0);
    assert.equal(numFmt('E1'), 0);
    assert.equal(numFmt('F1'), percent);
  });
});

test('a formula entered into a text-formatted cell is stored as its text', async () => {
  await withWorkbook((wb) => {
    const ws = wb.sheet(0);
    ws.updateCellFormat('A1:A3', { numberFormat: '@' });
    ws.setFormula('A1', '=1+1');
    ws.setValue('A2', '=1+');
    ws.setArrayFormula({ range: 'A3:A4', formula: '=1+1' });
    ws.updateCellFormat('B1', { numberFormat: '0;-0;0;@' });
    ws.setFormula('B1', '=1+1');
    assert.equal(ws.getValue('A1'), '=1+1');
    assert.equal(ws.getFormula('A1'), null);
    assert.equal(ws.getValue('A2'), '=1+');
    assert.equal(ws.getValue('A3'), '=1+1');
    assert.equal(ws.getValue('A4'), '=1+1');
    assert.equal(ws.getFormula('B1'), '=1+1');
  });
});
