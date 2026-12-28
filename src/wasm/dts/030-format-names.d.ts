/** Container format of a workbook, as `save` writes it. */
export const WorkbookFormat: Readonly<{
  Xlsx: 0;
  Xlsb: 1;
}>;
/** Union of the {@link WorkbookFormat} ordinals. */
export type WorkbookFormat = 0 | 1;

/** A defined name, as `Workbook.getDefinedName` and `Workbook.listDefinedNames` return it. */
export interface DefinedName {
  /** The name as stored; a built-in name reads as `_xlnm.Print_Area` (see `Workbook.setDefinedName` for the letter
   *  case), and an ordinary name spelled as some locale's built-in reads as stored. */
  readonly name: string;
  /** The formula text, spelled as the sheet formula getter spells formulas. In the body of a sheet-local name, a
   *  reference to a workbook-scope name that a same-name local name of that sheet hides reads as `[0]!Name`;
   *  entering that text binds the workbook-scope name again. A workbook-scope name's body reads the bare name. */
  readonly formula: string;
  /** `null` for workbook scope; otherwise the 0-based index of the sheet the name is local to. A built-in can be
   *  workbook-scoped: a chartsheet's, or one read from a file. */
  readonly scope: number | null;
  /** The note Excel shows in the Name Manager; `null` when none. */
  readonly comment: string | null;
  /** `true` when the name is hidden from the Name Manager. */
  readonly hidden: boolean;
}

/** Argument of `Workbook.setDefinedName`: the whole defined name. */
export interface DefinedNameInput {
  /** The name to define. */
  name: string;
  /** The formula text; a leading `=` is optional. A relative reference in it is written as seen from `A1` and read
   *  shifted by the cell using the name (`Sheet1!A1` read from `C3` is `Sheet1!C3`); `INDIRECT` of the name's
   *  text reads it as seen from `A1`. */
  formula: string;
  /** The sheet the name is local to; omitted or `null` makes it workbook scope, except that a new built-in
   *  `Print_Area` / `Print_Titles` goes to the active worksheet (see `setDefinedName`). */
  scope?: SheetRef | null;
  /** The Name Manager note; omitted, `null` or an empty string means no comment. */
  comment?: string | null;
  /** `true` hides the name from the Name Manager; omitted means visible. */
  hidden?: boolean;
}

/** Where `Workbook.setDefinedName` stores a defined name: the key `getDefinedName` and `removeDefinedName` take. */
export interface DefinedNameKey {
  /** The stored spelling; a built-in name reads as `_xlnm.Print_Area` (see `Workbook.setDefinedName` for the letter case),
   *  and an ordinary name spelled as some locale's built-in reads as stored. */
  readonly name: string;
  /** `null` for workbook scope; otherwise the 0-based index of the sheet the name is local to. */
  readonly scope: number | null;
}
