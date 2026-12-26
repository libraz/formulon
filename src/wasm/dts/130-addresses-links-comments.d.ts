/** Cell rectangle: 0-based, inclusive corners `(firstRow, firstCol)` through `(lastRow, lastCol)`.
 *  Every rectangle the API returns uses this type. Where a record or an argument takes one, an A1 range
 *  (`'A1:B2'`) is accepted too, and a list of them also takes one A1 range; a space-separated multi-area
 *  string is not. */
export interface CellRect {
  /** The 0-based first row. */
  readonly firstRow: number;
  /** The 0-based first column. */
  readonly firstCol: number;
  /** The 0-based last row, inclusive. */
  readonly lastRow: number;
  /** The 0-based last column, inclusive. */
  readonly lastCol: number;
}

/** One cell: 0-based `row` and `col`. A record field of this type also takes an A1 cell (`'C3'`). */
export interface CellAddress {
  /** The 0-based row. */
  readonly row: number;
  /** The 0-based column. */
  readonly col: number;
}

/** A cell rectangle on sheet index `sheet`. A record field of this type also takes a sheet-qualified A1 range
 *  (`'Sheet1!A1:B2'`); an unqualified one resolves on the record's own sheet, and fails with
 *  `StatusCode.InvalidArgument` where the record has none. */
export interface SheetRect {
  /** The 0-based index of the sheet. */
  readonly sheet: number;
  /** The cell rectangle on that sheet. */
  readonly rect: CellRect;
}

/** Sheet hyperlink entry as returned by `Sheet.listHyperlinks()`. */
export interface Hyperlink {
  /** The cells the hyperlink covers. */
  readonly range: CellRect;
  /** The absolute or relative target (URL, email address, file); `null` for an in-workbook link. */
  readonly target: string | null;
  /** The in-workbook destination; `null` for an external target. */
  readonly location: string | null;
  /** The display text override; `null` when the hyperlink has none. */
  readonly display: string | null;
  /** The tooltip text; `null` when the hyperlink has none. */
  readonly tooltip: string | null;
}

/** Argument of `Sheet.setHyperlink` and `Sheet.insertHyperlinkAt`. A `null` `display` or `tooltip` is the same as
 *  omitting it, so a read `Hyperlink` can be passed back. An empty `target` or `location` fails with
 *  `StatusCode.InvalidArgument` (api-conventions §5 rule 30); an empty `display` or `tooltip` is none. */
export interface HyperlinkInput {
  /** The absolute or relative target (URL, email address, file); `null` makes an in-workbook link, which needs
   *  `location`. Required: omitted is a `TypeError`. */
  target: string | null;
  /** The in-workbook destination as an A1 reference; omitted or `null` for an external target. */
  location?: string | null;
  /** The display text override; omitted or `null` is none. */
  display?: string | null;
  /** The tooltip text; omitted or `null` is none. */
  tooltip?: string | null;
  /** The cells the link covers, a `CellRect` or an A1 range (`'B2'` for one cell). Required: it is the key
   *  `Sheet.setHyperlink` replaces on; omitted or `null` is a `TypeError`. */
  range: CellRect | string;
}

/** Cell comment entry returned by `Sheet.getComment(row, col)`. */
export interface Comment {
  /** The comment's author; `null` when none. */
  readonly author: string | null;
  /** The comment's text. */
  readonly text: string;
}

/** Argument of `Sheet.setComment`. An omitted, `null` or empty `author` means none. The {@link Comment} a read
 *  returns passes as is. */
export interface CommentInput {
  /** The comment's text; an empty string writes a note with no text (api-conventions §5 rule 30). */
  text: string;
  /** The comment's author; omitted, `null` or an empty string means none. */
  author?: string | null;
}

/** A picture placed in a cell, as `Sheet.getCellPicture(row, col)` reads it: the image file as stored (PNG or JPEG),
 *  its format and pixel size, and its alt text. */
export interface CellPicture extends ImageProperties {
  /** The picture's alt text; `null` when it has none. */
  readonly altText: string | null;
}

/** Argument of `Sheet.setCellPicture`. The {@link CellPicture} a read returns passes as is; its `format`, `widthPx`
 *  and `heightPx` are ignored, as they are read from `bytes`. */
export interface CellPictureInput {
  /** The image file, PNG or JPEG; it is stored as given. */
  bytes: BytesInput;
  /** The picture's alt text, stored as given (spaces included); omitted, `null` and `''` all mean none (api-conventions §5 rule 30). */
  altText?: string | null;
}
