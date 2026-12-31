/** A blank cell or argument. */
export interface BlankValue {
  /** Always `ValueKind.Blank`. */
  readonly kind: typeof ValueKind.Blank;
}
/** A number. */
export interface NumberValue {
  /** Always `ValueKind.Number`. */
  readonly kind: typeof ValueKind.Number;
  /** The numeric value. */
  readonly number: number;
}
/** A logical value. */
export interface BoolValue {
  /** Always `ValueKind.Bool`. */
  readonly kind: typeof ValueKind.Bool;
  /** The logical value. */
  readonly boolean: boolean;
}
/** A text value. */
export interface TextValue {
  /** Always `ValueKind.Text`. */
  readonly kind: typeof ValueKind.Text;
  /** The text. */
  readonly text: string;
}
/** An Excel error value such as `#DIV/0!`. */
export interface ErrorValue {
  /** Always `ValueKind.Error`. */
  readonly kind: typeof ValueKind.Error;
  /** The error, as an `ErrorCode` value. */
  readonly errorCode: ErrorCode;
}
/** An array result: `rows` x `cols` elements in row-major order (`cells[r * cols + c]`), each a scalar
 *  value. */
export interface ArrayValue {
  /** Always `ValueKind.Array`. */
  readonly kind: typeof ValueKind.Array;
  /** The number of rows. */
  readonly rows: number;
  /** The number of columns. */
  readonly cols: number;
  /** The elements in row-major order, each a scalar value; its length is `rows` times `cols`. */
  readonly cells: readonly Value[];
}
/** A reference result; the referenced cells are not carried on this value. */
export interface RefValue {
  /** Always `ValueKind.Ref`. */
  readonly kind: typeof ValueKind.Ref;
}
/** A `LAMBDA` result. */
export interface LambdaValue {
  /** Always `ValueKind.Lambda`. */
  readonly kind: typeof ValueKind.Lambda;
}

/** A picture placed in a cell, or produced by a formula that reads one (`=E2` over a picture cell). */
export interface PictureValue {
  /** Always `ValueKind.Picture`. */
  readonly kind: typeof ValueKind.Picture;
  /** The workbook-scoped id of the picture. `Workbook.getCellPicture(pictureId)` reads the image and alt text, and
   *  `Sheet.setValue` places it. The id means nothing to another workbook and is not kept across save and load. */
  readonly pictureId: number;
}

/** A cell or formula value tagged with its kind, as the `*Typed*` reads return it. Each member carries only
 *  the fields of its kind, so `if (v.kind === ValueKind.Number) v.number`
 *  narrows. A method taking a `Value` reads `kind` (required) and the field
 *  that kind needs, and throws `TypeError` when that field is missing or has
 *  the wrong type; `BoolValue.boolean` must be a `boolean`, not 0 / 1. */
export type Value =
  BlankValue | NumberValue | BoolValue | TextValue | ErrorValue | ArrayValue | RefValue | LambdaValue | PictureValue;

/** A value as plain JS data, as the primary reads return it: `null` for blank, a `number`, a `boolean`, a
 *  `string`, an {@link ExcelError}, an {@link ExcelPicture}, or the rows of an array result. A read that must keep every distinction
 *  (`getTypedValues` before `setValues`) uses the `*Typed*` variant. */
export type NativeValue =
  null | number | boolean | string | ExcelError | ExcelPicture | readonly (readonly NativeValue[])[];

/**
 * Return type of `Workbook.saveWithDiagnostics(format)`.
 *
 * A field means the same thing whichever container was written; where the
 * underlying event exists in only one container, the other simply never
 * raises it. Coverage is partial by design — an all-zero result means
 * none of the losses below occurred, not that nothing was logged.
 *
 * Summing these does NOT give "how many things did I lose":
 * `droppedPartCount` and `droppedRelationshipCount` both rise for one
 * dropped part.
 */
export interface SaveDiagnostics {
  /** The written workbook. */
  readonly bytes: Uint8Array<ArrayBuffer>;
  /** The number of formula cells emitted as cached literals. Always 0 for XLSX. */
  readonly downgradedFormulaCount: number;
  /** The number of features the writer left out or kept only verbatim. XLSB: a sheet feature not lowered to records (AutoFilter criteria, print settings, format defaults, sheet view, drawings, tables, PivotTables and caches, slicers), a workbook setting (protection, properties, book views), a custom table style, and each custom view and each custom sheet view without its workbook view. XLSX: each PivotTable of an XLSB source the reader could not model, each custom view of an XLSB source with no XLSX form (one holding an automatic page break), and each print record family of an XLSB sheet the model cannot state exactly, which is kept for an XLSB save only. Both: each macro or dialog sheet of a source in the other format, written as a worksheet of its stored values; rich values kept as stored, once, when a rich error in the book is saved as a plain error or their metadata part is dropped (otherwise each cell keeps its rich value); each pivot group the reader could not model (its cache, records and the PivotTables drawing from it), left out whole once an edit has moved references or when one of its calculated formulas calls a function the file stores by name (such as `IFS`) or cannot be decoded, unless the save to the other format leaves it out anyway; each drawing adjust guide left out because its preset does not define it or it repeats one (a file Excel refuses to open); a guide of a preset without adjust guides is left out uncounted, as Excel leaves it out. */
  readonly deferredFeatureCount: number;
  /** The number of passthrough parts dropped for colliding with a generated path, for two entries claiming one path, or
   *  because the target format cannot hold them (rich-value metadata kept as stored that does not convert). Applies to
   *  both containers. */
  readonly droppedPartCount: number;
  /** The number of relationships dropped with a part counted in `droppedPartCount`, at package, workbook or (XLSB)
   *  sheet scope. Rises with `droppedPartCount` for one dropped part, so do not add them. */
  readonly droppedRelationshipCount: number;
  /** The number of tables emitted under a writer-assigned id. Always 0 for XLSB. */
  readonly renumberedPartCount: number;
}

/**
 * Return type of `Workbook.getDiagnostics()`. Same contract as
 * `SaveDiagnostics`: one meaning per field across both containers,
 * partial coverage by design.
 */
export interface ReadDiagnostics {
  /** The number of formula cells whose stored formula could not be decoded. XLSB only. */
  readonly undecodedFormulaCount: number;
  /** The number of defined names skipped because their stored formula could not be decoded. XLSB only. */
  readonly undecodedDefinedNameCount: number;
  /** The number of package parts whose content type could not be resolved, so they were not decoded. XLSB only; the
   *  XLSX reader keeps unmodelled parts as passthrough. */
  readonly undecodedPartCount: number;
  /** The number of items dropped or left unmodelled on load. XLSX: one per merge, hyperlink or data validation and
   *  one per conditional-format block with an unusable reference, one per data-table formula whose range does not
   *  parse, one per sparkline group whose location is not one range, and one per defined name whose macro flag is
   *  dropped because the book has no macro sheet. XLSB: one per sparkline group, protected range, sheet view or
   *  sheet format default that cannot be read, one per defined name marked as a function without being a macro,
   *  whose function mark is dropped, one per table part dropped whole because its header slots could not be
   *  cleared, and one each for a file version record and a calculation feature block that cannot be read. Both: one
   *  per table column whose header dxf or header cell style was dropped, which Excel refuses to open, one per
   *  pivot table part or pivot cache left unmodelled (its parts are kept as read), one per note or threaded comment
   *  whose cell is missing or not an A1 cell (XLSB: also a note outside the grid), each reply dropped with its thread
   *  counted too, one per defined name whose name is missing or empty, and one per shared-formula cell whose group has
   *  no readable master (the cell keeps its cached value). */
  readonly skippedFeatureCount: number;
  /** The number of workbook parts whose content type was unrecognised; at most 1. XLSX only. */
  readonly unknownContentTypeCount: number;
}
