/** A legacy array (CSE) formula: the block it fills and its stored text. The top-left cell of `range`
 *  holds the formula; every cell of the block reports the same value. */
export interface ArrayFormula {
  /** The block the formula fills; its top-left cell holds the formula. */
  readonly range: CellRect;
  /** The formula text, with a leading `=`; the `=` is optional on input. */
  readonly formula: string;
}

/** Argument of `Sheet.setArrayFormula`: the block as a {@link CellRect} or an A1 range on the receiving sheet,
 *  and the formula text (the leading `=` is optional). The {@link ArrayFormula} a read returns passes as is. */
export interface ArrayFormulaInput {
  /** The block, as a rectangle or an A1 range on the receiving sheet. */
  range: CellRect | string;
  /** The formula text; the leading `=` is optional. */
  formula: string;
}

/** What keeps a spill or a PivotTable report from being drawn, a {@link Spill}'s `cause`. `Occupied` covers every
 *  obstruction other than a merge. A range running past the sheet edge is `BeyondEdge` whatever lies inside the
 *  grid; otherwise the first obstruction in row-major order decides. */
export const SpillCause: Readonly<{
  Occupied: 0;
  Merged: 1;
  BeyondEdge: 2;
}>;
/** Union of the {@link SpillCause} ordinals. */
export type SpillCause = 0 | 1 | 2;

/** Spill region info returned by `Sheet.getSpill(row, col)`, which returns `null` when the cell is neither
 *  part of a spill, a blocked anchor nor a PivotTable report's anchor, and by `Pivot.getSpill()`. */
export interface Spill {
  /** The cell holding the dynamic-array formula, or the PivotTable's anchor cell (below the page-field rows that
   *  `range` includes). */
  readonly anchor: CellAddress;
  /** `true` when the cell is the anchor of a spill refused with `#SPILL!`, or of a blocked PivotTable report; the
   *  region is then the rectangle it attempted. `false` for a drawn spill or report. */
  readonly blocked: boolean;
  /** What blocks the region; `null` when `blocked` is `false`. */
  readonly cause: SpillCause | null;
  /** The region including its anchor, whose top-left cell holds the dynamic-array formula or is a PivotTable's
   *  anchor; a report's region also takes the page-field rows above its anchor. A blocked region running past the
   *  sheet edge is clipped to the grid. */
  readonly range: CellRect;
}

/** A parsed reference: the rectangle `range`, with a whole column or row expanded to the grid edge.
 *  `sheetName` is the unquoted local qualifier (a text qualifier, not a workbook sheet), `null` when none. */
export interface ParsedReference {
  /** The unquoted sheet qualifier; `null` when the text has none. */
  readonly sheetName: string | null;
  /** The 0-based inclusive rectangle, with a whole column or row expanded to the grid edge. */
  readonly range: CellRect;
}

/** Options for `parseReference`, `localizeFormula` and `canonicalizeFormula`. `baseRow` and `baseCol` anchor R1C1
 *  relative axes and are given together. A1 does not use them, but a base outside the grid is refused in either
 *  notation. */
export interface ReferenceNotationOptions {
  /** Reads (`parseReference`) or spells (`localizeFormula`, `canonicalizeFormula`) references in R1C1, with the
   *  profile's row / column letters and brackets (de `Z(-1)S(1)`, es `F[-1]C[1]`), when `true`; omitted uses A1. */
  r1c1?: boolean;
  /** The 0-based row that R1C1 relative axes are measured from; given together with `baseCol`. */
  baseRow?: number;
  /** The 0-based column that R1C1 relative axes are measured from; given together with `baseRow`. */
  baseCol?: number;
}

/** Options for `Workbook.load`. */
export interface LoadOptions {
  /** The Excel profile the loaded workbook is given, as `setProfileId` would after the load, but without making any
   *  formula dirty: under `CalcMode.Manual` the workbook holds dirty exactly the formulas it holds under the default
   *  profile. Sheet names are validated under the load's default host. Omitted (or `null`) keeps the profile the load
   *  assigns; an unknown or empty id fails with `StatusCode.InvalidArgument`. Its locale is the load's: a defined name
   *  stored without `_xlnm.` but spelled as that locale's built-in (de `Druckbereich`) loads as the built-in, and the
   *  formulas naming it follow, unless that built-in is already visible from the name's scope. */
  profileId?: ProfileId;
}

/** Options for `formatReference`. */
export interface FormatReferenceOptions {
  /** The qualifier to write; it overrides the sheet name of a parsed reference. Omitted keeps a parsed
   *  reference's qualifier and `null` writes none; an empty string is refused with `StatusCode.InvalidArgument`
   *  (api-conventions §5 rule 30). */
  sheetName?: string | null;
  /** `true` prefixes every component with `$`; default `false`. */
  absolute?: boolean | null;
}
