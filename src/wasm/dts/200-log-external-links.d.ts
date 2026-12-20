/** Minimum severity for the engine's structured log stream. `Off` discards every record and is the default: an
 *  embedded library must not write to the host's stderr unless asked. */
export const LogLevel: Readonly<{
  Debug: 0;
  Info: 1;
  Warn: 2;
  Error: 3;
  Off: 4;
}>;
/** Union of the {@link LogLevel} ordinals. */
export type LogLevel = 0 | 1 | 2 | 3 | 4;

/** One engine log event, as `Formulon.setLogSink` delivers it: `level` and `event` plus the event's own fields. */
export interface LogEvent {
  /** The severity, a `LogLevel` value. */
  readonly level: LogLevel;
  /** The event name. */
  readonly event: string;
  /** An event-specific field, keyed by its name; its value is a string, a number, a boolean or `null`. */
  readonly [field: string]: string | number | boolean | null;
}

/** Kind of an external link (OOXML `<externalLink>` body): the `kind` of an {@link ExternalLink}. */
export const ExternalLinkKind: Readonly<{
  Unknown: 0;
  ExternalBook: 1;
  Ole: 2;
  Dde: 3;
}>;
/** Union of the {@link ExternalLinkKind} ordinals. */
export type ExternalLinkKind = 0 | 1 | 2 | 3;

/** One element of `Workbook.listExternalLinks()`: an external link of the workbook. The body part itself is not
 *  exposed (it round-trips through the OOXML passthrough mechanism);
 *  this surface only enumerates the cross-workbook references and
 *  their resolved target URLs. */
export interface ExternalLink {
  /** The 1-based position in the link list: the `[n]` of formula text, as in `=[1]Sheet1!A1`. A loaded workbook numbers
   *  its links by first use (defined names, then cell formulas from the active sheet, then from the other sheets in tab
   *  order, row by row), not by the file's part names; unused links come last. The active sheet is the first workbook
   *  view's active tab, or the first sheet when there is none. A link named by a holder that cannot follow a
   *  renumbering keeps its number, as does every lower one: conditional-format and validation formulas, table formulas,
   *  extension lists and raw parts, OLE and DDE links, retained tails of an xlsb file, and links with no target. */
  readonly bookNumber: number;
  /** The id of the link in the workbook relationships, such as "rId3". After a load this names the loaded part; the
   *  next save writes each part at its current number (`externalLink<n>.xml` in xlsx, by position in xlsb). */
  readonly relId: string;
  /** The resolved package-relative path of the body part, such as `xl/externalLinks/externalLink1.xml`. After a load
   *  this names the loaded part; a save writes it at its current number, as for `relId`. */
  readonly partPath: string;
  /** Remote workbook URL (e.g. `file:///path/book.xlsx`,
   *  `https://example/sheet.xlsx`); `null` when the per-link rels file
   *  was missing or unparseable. A link to a source file Excel could not
   *  locate holds the bare name it was referenced by, such as `Nope`. The
   *  target is the relationship's string as written in the file,
   *  percent-encoded, so a space reads as `%20`. */
  readonly target: string | null;
  /** Whether the per-link rels relationship was emitted with
   *  `TargetMode="External"` (the common case). */
  readonly targetExternal: boolean;
  /** One of `ExternalLinkKind.*`. */
  readonly kind: ExternalLinkKind;
}

/** The record `listCellStyles` and `getCellStyle` return. */
export interface CellStyle {
  /** The display name of the style. */
  readonly name: string;
  /** Index into the `<cellStyleXfs>` table of the format the style applies. */
  readonly styleXfIndex: number;
  /** The built-in style ordinal (0..53, or a higher one a file stores); `null` for a custom style. */
  readonly builtinId: number | null;
  /** The outline level (0..6) of the RowLevel_n / ColLevel_n styles; 0 for other styles, unless a file stores
   *  another. */
  readonly outlineLevel: number;
  /** Whether the style is hidden from the style gallery. */
  readonly hidden: boolean;
  /** Whether this is a built-in style the workbook has changed; `setCellStyleXf` sets it on every built-in style
   *  naming the edited slot. */
  readonly customBuiltin: boolean;
}

/** Argument of `Workbook.setCellStyle`. Only `name` is required. The {@link CellStyle} a read returns passes as
 *  is. */
export interface CellStyleInput {
  /** The display name of the style. */
  readonly name: string;
  /** Index into the `<cellStyleXfs>` table of the format the style applies; defaults to 0. */
  readonly styleXfIndex?: number;
  /** The built-in style ordinal (0..53, or the higher one the style the name resolves to holds); omitted or `null`
   *  is a custom style. */
  readonly builtinId?: number | null;
  /** The outline level (0..6) of the RowLevel_n / ColLevel_n styles, or the other one the style the name resolves
   *  to holds; defaults to 0. */
  readonly outlineLevel?: number;
  /** Whether the style is hidden from the style gallery; defaults to `false`. */
  readonly hidden?: boolean;
  /** Whether this is a built-in style the workbook has changed; defaults to `false`. */
  readonly customBuiltin?: boolean;
}
