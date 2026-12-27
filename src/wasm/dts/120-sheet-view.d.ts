/** Sheet tab visibility, mirroring OOXML `<sheet state>`.
 *
 *  `VeryHidden` differs from `Hidden` in that Excel leaves such a sheet
 *  out of its "Unhide" dialog, which is how a workbook keeps a settings
 *  or lookup sheet out of a user's reach. */
export const SheetVisibility: Readonly<{
  Visible: 0;
  Hidden: 1;
  VeryHidden: 2;
}>;
/** Union of the {@link SheetVisibility} ordinals. */
export type SheetVisibility = 0 | 1 | 2;

/** The type of a sheet: the part its workbook entry points at. Only a `Worksheet` has cells. */
export const SheetKind: Readonly<{
  Worksheet: 0;
  Chartsheet: 1;
  Dialogsheet: 2;
  Macrosheet: 3;
  Other: 4;
}>;
/** Union of the {@link SheetKind} ordinals. */
export type SheetKind = 0 | 1 | 2 | 3 | 4;

/** The `<sheetView view>` mode of a sheet. */
export const SheetViewMode: Readonly<{
  Normal: 0;
  PageBreakPreview: 1;
  PageLayout: 2;
}>;
/** Union of the {@link SheetViewMode} ordinals. */
export type SheetViewMode = 0 | 1 | 2;

/** Per-sheet view, mirrored from OOXML `<sheetView>`. */
export interface SheetView {
  /** The zoom as a percentage, 10 to 400; 100 is 100%. */
  readonly zoomPct: number;
  /** The number of frozen rows at the top; 0 means no frozen rows. */
  readonly freezeRows: number;
  /** The number of frozen columns at the left; 0 means no frozen columns. */
  readonly freezeCols: number;
  /** `true` when the cell gridlines are shown; the default is `true`. */
  readonly showGridLines: boolean;
  /** `true` when the row and column headers are shown; the default is `true`. */
  readonly showRowColumnHeaders: boolean;
  /** `true` when cells holding zero show the 0; the default is `true`. */
  readonly showZeros: boolean;
  /** `true` when the sheet is laid out right to left; the default is `false`. */
  readonly rightToLeft: boolean;
  /** `true` when the sheet's tab is selected: `false` when a loaded file leaves it unset and on an added sheet, `true`
   *  on the first sheet of a new workbook. Plain metadata: it does not by itself make the sheet the active one. */
  readonly tabSelected: boolean;
  /** The view mode (normal, page break preview or page layout); the normal view when the attribute is absent. */
  readonly viewMode: SheetViewMode;
  /** The scroll origin of the sheet view (the first visible cell, `topLeftCell`); A1 by default. */
  readonly topLeft: CellAddress;
  /** The first visible cell of a frozen or split view's lower-right pane (`<pane topLeftCell>`): the first cell past
   *  the frozen rows and columns until a host scrolls it. A1 without panes. */
  readonly paneTopLeft: CellAddress;
  /** The horizontal position of an unfrozen split in twips; 0 means no split on that axis, and it is always 0 while the
   *  view is frozen. */
  readonly splitXTwips: number;
  /** The vertical position of an unfrozen split in twips; 0 means no split on that axis, and it is always 0 while the
   *  view is frozen. */
  readonly splitYTwips: number;
  /** `true` when cells show their formula text instead of the value; the default is `false`. */
  readonly showFormulas: boolean;
  /** `true` when the outline gutter's group symbols are shown; the default is `true`. */
  readonly showOutlineSymbols: boolean;
  /** `true` when a chartsheet's chart is sized to the window (`zoomToFit`); always `false` on a worksheet. Read-only:
   *  setting a chartsheet's `zoomPct` to a new value ends it. */
  readonly zoomToFit: boolean;
}

/** Argument of `Sheet.updateView`. No key has a cleared form. `topLeft` and `paneTopLeft` take a
 *  {@link CellAddress} or an A1 cell (`'C5'`). */
export type SheetViewPatch = Patch<Omit<SheetView, 'topLeft' | 'paneTopLeft' | 'zoomToFit'>> & {
  /** The scroll origin (the first visible cell) to set, as a cell address or an A1 cell such as `'C5'`; omitted keeps
   *  it, and there is no cleared form. */
  topLeft?: CellAddress | string;
  /** The first visible cell of a frozen or split view's lower-right pane, as a cell address or an A1 cell; omitted
   *  keeps it, and there is no cleared form. */
  paneTopLeft?: CellAddress | string;
};

/** The active pane's selection: the active cell and the selected ranges. Input of `Sheet.setSelection`. */
export interface SheetSelectionInput {
  /** The active cell, as a cell address or an A1 string. */
  active: CellAddress | string;
  /** The selected ranges, as rectangles or A1 strings, or one A1 string; empty or omitted selects the active cell
   *  alone. */
  ranges?: readonly (CellRect | string)[] | string;
}

/** Return type of `Sheet.getSelection(sheet)`, read as it is saved:
 *  a pane that stores no selection reports A1 with the single range A1 (the
 *  pane's top-left cell for a frozen or split view's active pane), and an
 *  active cell outside every range moves to the first range's top-left. */
export interface SheetSelection {
  /** The active cell. */
  readonly active: CellAddress;
  /** The selected ranges. */
  readonly ranges: readonly CellRect[];
}

/**
 * Protection of one sheet (`<sheetProtection>`, ECMA-376 §18.3.1.85), as `Sheet.getSheetProtection()` returns
 * it; that getter returns `null` for an unprotected sheet, so the record's presence is the protection. A stored
 * `<sheetProtection>` that does not lock the sheet (no `sheet="1"`) reads as `null` and is saved back unchanged.
 *
 * Round-trip metadata only: the engine does not enforce locks at evaluation time. The `allow*` flags follow the
 * "Protect Sheet" dialog; the host computes the hash fields.
 */
export interface SheetProtection {
  /** The name of the hash algorithm that produced `hashValue`; `null` when the sheet states none. */
  readonly algorithmName: string | null;
  /** The password hash, stored as given; `null` when the sheet states none. */
  readonly hashValue: string | null;
  /** The salt the password hash was computed with, stored as given; `null` when the sheet states none. */
  readonly saltValue: string | null;
  /** The number of hash iterations; 0 when the sheet states none. */
  readonly spinCount: number;
  /** The legacy 16-bit password hash, as the hex text Excel writes; `null` when the sheet states none. */
  readonly legacyPasswordHash: string | null;
  /** `true` when users may edit objects (shapes, charts, pictures) on the protected sheet; Excel's default `false`. */
  readonly allowEditObjects: boolean;
  /** `true` when users may edit scenarios on the protected sheet; Excel's default `false`. */
  readonly allowEditScenarios: boolean;
  /** `true` when users may format cells on the protected sheet; Excel's default `false`. */
  readonly allowFormatCells: boolean;
  /** `true` when users may format columns on the protected sheet; Excel's default `false`. */
  readonly allowFormatColumns: boolean;
  /** `true` when users may format rows on the protected sheet; Excel's default `false`. */
  readonly allowFormatRows: boolean;
  /** `true` when users may insert columns on the protected sheet; Excel's default `false`. */
  readonly allowInsertColumns: boolean;
  /** `true` when users may insert rows on the protected sheet; Excel's default `false`. */
  readonly allowInsertRows: boolean;
  /** `true` when users may insert hyperlinks on the protected sheet; Excel's default `false`. */
  readonly allowInsertHyperlinks: boolean;
  /** `true` when users may delete columns on the protected sheet; Excel's default `false`. */
  readonly allowDeleteColumns: boolean;
  /** `true` when users may delete rows on the protected sheet; Excel's default `false`. */
  readonly allowDeleteRows: boolean;
  /** `true` when users may select locked cells on the protected sheet; Excel's default `true`. */
  readonly allowSelectLockedCells: boolean;
  /** `true` when users may select unlocked cells on the protected sheet; Excel's default `true`. */
  readonly allowSelectUnlockedCells: boolean;
  /** `true` when users may sort on the protected sheet; Excel's default `false`. */
  readonly allowSort: boolean;
  /** `true` when users may use AutoFilter on the protected sheet; Excel's default `false`. */
  readonly allowAutoFilter: boolean;
  /** `true` when users may use PivotTables on the protected sheet; Excel's default `false`. */
  readonly allowPivotTables: boolean;
}

/**
 * Protection a chartsheet's part states (`<sheetProtection>` of a `<chartsheet>`, ECMA-376 §18.3.1.85), as
 * `Sheet.getChartsheetProtection()` returns it and `Sheet.setChartsheetProtection()` takes it back. An `.xlsx` part
 * states one when it has a `<sheetProtection>`, even a bare one; an `.xlsb` part when its stored flags are not all
 * zero or it carries a hash, so a bare element read from `.xlsx` reads `null` after an `.xlsb` save. The values are
 * those the part stores.
 */
export interface ChartsheetProtection {
  /** The name of the hash algorithm that produced `hashValue`; `null` when the part states none. */
  readonly algorithmName: string | null;
  /** The password hash as base64 text, as stored; `null` when the part states none. */
  readonly hashValue: string | null;
  /** The salt the password hash was computed with, as base64 text, as stored; `null` when the part states none. */
  readonly saltValue: string | null;
  /** The number of hash iterations; 0 when the part states none. */
  readonly spinCount: number;
  /** The legacy 16-bit password hash as four hex digits; `null` when the part states none. */
  readonly legacyPasswordHash: string | null;
  /** `true` when users may edit the chart sheet's content; `false` when the protection locks it. */
  readonly allowEditContent: boolean;
  /** `true` when users may edit the chart sheet's objects; `false` when the protection locks them. */
  readonly allowEditObjects: boolean;
}

/** Argument of `Sheet.setChartsheetProtection`: the whole protection of a chartsheet. Every key is optional; an
 *  omitted `allowEditContent` or `allowEditObjects` takes Excel's dialog default `false`. The record
 *  `Sheet.getChartsheetProtection()` returns is accepted as is. A hash, salt or algorithm string that is omitted or
 *  `null` is absent; an empty one fails with `StatusCode.InvalidArgument`. */
export interface ChartsheetProtectionInput {
  /** The name of the hash algorithm that produced `hashValue`; omitted or `null` is absent. */
  algorithmName?: string | null;
  /** The password hash, stored as given; omitted or `null` is absent. */
  hashValue?: string | null;
  /** The salt the password hash was computed with, stored as given; omitted or `null` is absent. */
  saltValue?: string | null;
  /** The number of hash iterations; omitted is 0, which is absent. */
  spinCount?: number;
  /** The legacy 16-bit password hash, as the hex text Excel writes; omitted or `null` is absent. */
  legacyPasswordHash?: string | null;
  /** `true` when users may edit the chart sheet's content; default `false`. */
  allowEditContent?: boolean;
  /** `true` when users may edit the chart sheet's objects; default `false`. */
  allowEditObjects?: boolean;
}

/** Argument of `Sheet.setSheetProtection`: the whole protection of a protected sheet. Every key is optional and an
 *  omitted `allow*` flag takes Excel's dialog default. The record `Sheet.getSheetProtection()` returns is accepted as
 *  is. A hash, salt or algorithm string that is omitted or `null` is absent; an empty one fails with
 *  `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
export interface SheetProtectionInput {
  /** The name of the hash algorithm that produced `hashValue`; omitted or `null` is absent. */
  algorithmName?: string | null;
  /** The password hash, stored as given; omitted or `null` is absent. */
  hashValue?: string | null;
  /** The salt the password hash was computed with, stored as given; omitted or `null` is absent. */
  saltValue?: string | null;
  /** The number of hash iterations; omitted is 0, which is absent. */
  spinCount?: number;
  /** The legacy 16-bit password hash, as the hex text Excel writes; omitted or `null` is absent. */
  legacyPasswordHash?: string | null;
  /** `true` when users may edit objects (shapes, charts, pictures) on the protected sheet; default `false`. */
  allowEditObjects?: boolean;
  /** `true` when users may edit scenarios on the protected sheet; default `false`. */
  allowEditScenarios?: boolean;
  /** `true` when users may format cells on the protected sheet; default `false`. */
  allowFormatCells?: boolean;
  /** `true` when users may format columns on the protected sheet; default `false`. */
  allowFormatColumns?: boolean;
  /** `true` when users may format rows on the protected sheet; default `false`. */
  allowFormatRows?: boolean;
  /** `true` when users may insert columns on the protected sheet; default `false`. */
  allowInsertColumns?: boolean;
  /** `true` when users may insert rows on the protected sheet; default `false`. */
  allowInsertRows?: boolean;
  /** `true` when users may insert hyperlinks on the protected sheet; default `false`. */
  allowInsertHyperlinks?: boolean;
  /** `true` when users may delete columns on the protected sheet; default `false`. */
  allowDeleteColumns?: boolean;
  /** `true` when users may delete rows on the protected sheet; default `false`. */
  allowDeleteRows?: boolean;
  /** `true` when users may select locked cells on the protected sheet; default `true`. */
  allowSelectLockedCells?: boolean;
  /** `true` when users may select unlocked cells on the protected sheet; default `true`. */
  allowSelectUnlockedCells?: boolean;
  /** `true` when users may sort on the protected sheet; default `false`. */
  allowSort?: boolean;
  /** `true` when users may use AutoFilter on the protected sheet; default `false`. */
  allowAutoFilter?: boolean;
  /** `true` when users may use PivotTables on the protected sheet; default `false`. */
  allowPivotTables?: boolean;
}

/** Argument of `Sheet.updateSheetProtection`. `null` clears a string or `spinCount`, and an empty string fails with
 *  `StatusCode.InvalidArgument`; an `allow*` flag has no cleared form (`TypeError`). On an unprotected sheet the patch applies to the {@link SheetProtectionInput}
 *  defaults and protects the sheet, unless every key is omitted. */
export type SheetProtectionPatch = Patch<
  SheetProtectionInput,
  'algorithmName' | 'hashValue' | 'saltValue' | 'legacyPasswordHash' | 'spinCount'
>;

/** Per-column-range layout override. Inclusive `[first, last]` columns
 *  carry the same width / hidden / outline level. */
export interface ColumnLayout {
  /** 0-based index of the first column of the span. */
  readonly first: number;
  /** 0-based index of the last column of the span, inclusive. */
  readonly last: number;
  /** The explicit width in characters of the Normal font (raw presence or a non-zero legacy width); `null` when the
   *  span states none, and an explicit zero stays distinguishable from an absent width. */
  readonly widthChars: number | null;
  /** `true` when the columns of the span are hidden. */
  readonly hidden: boolean;
  /** The outline level of the span; 0 means not grouped. */
  readonly outlineLevel: number;
  /** `true` when the outline group this span summarises is collapsed (the `collapsed` attribute). */
  readonly collapsed: boolean;
}

/** Per-row layout override. */
export interface RowLayout {
  /** 0-based index of the row. */
  readonly row: number;
  /** The stored height in points; `null` when the row stores none. */
  readonly heightPt: number | null;
  /** `true` when the row is hidden. */
  readonly hidden: boolean;
  /** The outline level of the row; 0 means not grouped. */
  readonly outlineLevel: number;
  /** `true` when the outline group this row summarises is collapsed (the `collapsed` attribute). */
  readonly collapsed: boolean;
  /** `true` when the height is an explicit override (`customHeight="1"`) rather than an auto height that Excel
   *  recomputes on its own. It may be `true` while `heightPt` is `null` (a row that states `customHeight` and no
   *  height); a save then writes the sheet's default row height. */
  readonly customHeight: boolean;
}

/** Direction `Sheet.insertCells` / `Sheet.deleteCells` move the neighbouring cells: `Down` / `Right` insert,
 *  `Up` / `Left` delete. */
export const CellShift: Readonly<{
  Down: 0;
  Right: 1;
  Up: 2;
  Left: 3;
}>;
/** Union of the {@link CellShift} ordinals. */
export type CellShift = 0 | 1 | 2 | 3;

/** How a registered function receives a formula argument. */
export const HostParamKind: Readonly<{
  Value: 0;
  Array: 1;
  Reference: 2;
}>;
/** Union of the {@link HostParamKind} ordinals. */
export type HostParamKind = 0 | 1 | 2;

/** How a registered function handles each formula evaluation. */
export const HostFunctionMode: Readonly<{
  Sync: 0;
  Async: 1;
  Stream: 2;
}>;
/** Union of the {@link HostFunctionMode} ordinals. */
export type HostFunctionMode = 0 | 1 | 2;
