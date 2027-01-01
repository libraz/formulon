/** Static factories on the Workbook class, the only way to create one. Each returns a new workbook or throws
 *  `FormulonError`. */
export interface WorkbookCtor {
  /** Workbook with a single default sheet (`"Sheet1"`). Font 0 is a fixed Calibri 11 with no theme link, so the
   *  Normal font does not follow the theme; `createForProfile` builds the workbook Excel creates for a profile.
   *
   *  @example
   *  ```ts
   *  const wb = formulon.Workbook.createDefault();
   *  wb.sheet(0).setNumber('A1', 1);
   *  wb.dispose();
   *  ``` */
  createDefault(): Workbook;
  /** Workbook with no sheets. */
  createEmpty(): Workbook;
  /** Workbook with the new-workbook defaults of an Excel profile id such as
   *  `"mac-365-ja_JP"`: font 0 (name, charset, theme-minor scheme), the
   *  phonetic font (font 1, CJK locales), the Normal style name, the sheet
   *  name, `phoneticPr`, page margins and, on `mac-*`, the row height and base
   *  column width follow the locale. The workbook's Excel profile is set to
   *  the id. No theme part is written (Excel treats that as the Office theme).
   *  Only `mac-*` values are measured; `win-*` ids are estimates (the Mac
   *  table with an 11 pt body font and that font's Windows row height, measured
   *  for ja-JP's 游ゴシック 11, otherwise Calibri 11's; the base column width is
   *  the engine default).
   *  `setDefaultFont` afterwards leaves font 1 unchanged. `createDefault`
   *  still seeds Calibri 11. An unknown id fails with `StatusCode.InvalidArgument`. */
  createForProfile(profileId: ProfileId): Workbook;
  /** Loads from an in-memory workbook byte buffer, auto-detecting
   *  `.xlsx` vs `.xlsb` from the package contents (there is no filename
   *  to route on). Empty input fails with `StatusCode.InvalidArgument`, a damaged archive with one of
   *  the `StatusCode.Io*` codes (`StatusCode.IoZipCorrupt` for bytes that are not a ZIP archive), and a
   *  value that is not a `Uint8Array`, an `ArrayBuffer` or an `ArrayBufferView` (a string, `null`) throws
   *  `TypeError`, as does every other method that takes bytes; read a `Blob` with
   *  `await blob.arrayBuffer()`. A workbook that is not manual-calculation and either sets `<calcPr fullCalcOnLoad>` or
   *  does not carry the current calculation engine's `<calcPr calcId>` loads with every formula dirty, so under
   *  `CalcMode.Auto` the first value read or save computes them. Any other workbook (an automatic one with the
   *  current `<calcPr calcId>`, or a manual one) opens with its stored values; only the formulas the file marks for
   *  recalculation and those without a cached value are dirty. `recalcFull()` recomputes every formula.
   *
   *  `options.profileId` gives the workbook an Excel profile as part of the load. Calling `setProfileId` after the
   *  load would make every formula dirty, whereas the profile of the load leaves the dirty set of a
   *  manual-calculation workbook as it is under the default profile. It applies once the file is read, so sheet
   *  names are validated under the load's default host. An `options` that is not an object, an unknown key and a
   *  `profileId` that is not a string throw `TypeError`.
   *
   *  Names that collide only under the full comparison of name identity (see {@link Workbook}) load and stay as
   *  they are; only letter case makes a loaded sheet name a duplicate. A threaded-comment stamp is normalised on
   *  load: a trailing `Z` is dropped, and a stamp with a numeric UTC offset or any other shape reads as no stamp
   *  (`created` is `null`) and is not written back. A file past an engine ceiling fails with
   *  `StatusCode.SecurityResourceLimit`; the error context's `part=` names the ceiling. When memory runs out while
   *  the file is unpacked or its XML is parsed, the load fails with `StatusCode.OutOfMemory`.
   *
   *  @example
   *  ```ts
   *  const wb = formulon.Workbook.load(await (await fetch('book.xlsx')).arrayBuffer());
   *  console.log(wb.sheet(0).getDisplayText('A1').text);
   *  wb.dispose();
   *  ``` */
  load(bytes: BytesInput, options?: LoadOptions): Workbook;
}

/** Options for {@link createFormulon}. Any other key, or a key of the wrong type, rejects with a `TypeError`; a
 *  key set to `null` is omitted.
 *
 *  `@libraz/formulon` (WASM) passes them to the module loader. `@libraz/formulon-native` validates them, then
 *  does not use them: the addon loads no files at run time and writes nothing to stdout or stderr. */
export interface FormulonOptions {
  /** WASM: maps a file the module loads (`formulon.wasm`) and the directory it would load it from to the URL or path to
   *  use instead. */
  locateFile?: (path: string, prefix: string) => string;
  /** WASM: receives each line the runtime writes to stdout, instead of `console.log`. */
  print?: (msg: string) => void;
  /** WASM: receives each line the runtime writes to stderr, instead of `console.error`. */
  printErr?: (msg: string) => void;
  /** WASM: the module to run, for hosts that cannot fetch or locate `formulon.wasm` (a Worker, an edge runtime, a
   *  bundler that inlines assets). A `BufferSource` holds the module bytes and is compiled here; a `WebAssembly.Module`
   *  is instantiated as is, which lets one compiled module serve several instances. An empty `BufferSource`, or a value
   *  that is neither, fails with a `TypeError`. */
  wasm?: BufferSource | WebAssembly.Module;
}

/** The engine surface {@link createFormulon} resolves to: a frozen object with the same members on both
 *  packages. */
export interface Formulon {
  /** The `Workbook` class: its static factories create workbooks. A new class per `createFormulon()` result. */
  Workbook: WorkbookCtor;
  /** The error class this package throws; the same class as the named export. */
  FormulonError: typeof FormulonError;
  /** The cell-error class native reads return; the same class as the named export. */
  ExcelError: typeof ExcelError;
  /** The in-cell picture class native reads return; the same class as the named export. */
  ExcelPicture: typeof ExcelPicture;

  /** The `ValueKind` enum. */
  ValueKind: typeof ValueKind;
  /** The `StatusCode` enum. */
  StatusCode: typeof StatusCode;
  /** The `ParseErrorCode` enum. */
  ParseErrorCode: typeof ParseErrorCode;
  /** The `WorkbookFormat` enum. */
  WorkbookFormat: typeof WorkbookFormat;
  /** The `CellShift` enum. */
  CellShift: typeof CellShift;
  /** The `HostParamKind` enum. */
  HostParamKind: typeof HostParamKind;
  /** The `HostFunctionMode` enum. */
  HostFunctionMode: typeof HostFunctionMode;
  /** The `SpillCause` enum. */
  SpillCause: typeof SpillCause;
  /** The `PivotCellKind` enum. */
  PivotCellKind: typeof PivotCellKind;
  /** The `PivotCellExpansion` enum. */
  PivotCellExpansion: typeof PivotCellExpansion;
  /** The `PivotAxis` enum. */
  PivotAxis: typeof PivotAxis;
  /** The `PivotAggregation` enum. */
  PivotAggregation: typeof PivotAggregation;
  /** The `PivotShowValuesAs` enum. */
  PivotShowValuesAs: typeof PivotShowValuesAs;
  /** The `PivotFilterKind` enum. */
  PivotFilterKind: typeof PivotFilterKind;
  /** The `PivotDatePeriod` enum. */
  PivotDatePeriod: typeof PivotDatePeriod;
  /** The `PivotCalendar` enum. */
  PivotCalendar: typeof PivotCalendar;
  /** The `PivotSortOrder` enum. */
  PivotSortOrder: typeof PivotSortOrder;
  /** The `PivotReportLayout` enum. */
  PivotReportLayout: typeof PivotReportLayout;
  /** The `CfMatchKind` enum. */
  CfMatchKind: typeof CfMatchKind;
  /** The `CfRuleType` enum. */
  CfRuleType: typeof CfRuleType;
  /** The `DatePeriod` enum. */
  DatePeriod: typeof DatePeriod;
  /** The `CfValueObjectType` enum. */
  CfValueObjectType: typeof CfValueObjectType;
  /** The `IconSetName` enum. */
  IconSetName: typeof IconSetName;
  /** The `ErrorCode` enum. */
  ErrorCode: typeof ErrorCode;
  /** The `ErrorDisplayName` enum. */
  ErrorDisplayName: typeof ErrorDisplayName;
  /** The `CalcMode` enum. */
  CalcMode: typeof CalcMode;
  /** The `CompatibilityVersion` enum. */
  CompatibilityVersion: typeof CompatibilityVersion;
  /** The `RefMode` enum. */
  RefMode: typeof RefMode;
  /** The `CollationStrength` enum. */
  CollationStrength: typeof CollationStrength;
  /** The `GeometryMode` enum. */
  GeometryMode: typeof GeometryMode;
  /** The `DisplayStatus` enum. */
  DisplayStatus: typeof DisplayStatus;
  /** The `SheetVisibility` enum. */
  SheetVisibility: typeof SheetVisibility;
  /** The `SheetKind` enum. */
  SheetKind: typeof SheetKind;
  /** The `LogLevel` enum. */
  LogLevel: typeof LogLevel;
  /** The `ExternalLinkKind` enum. */
  ExternalLinkKind: typeof ExternalLinkKind;
  /** The `FilterKind` enum. */
  FilterKind: typeof FilterKind;
  /** The `ComparisonOperator` enum. */
  ComparisonOperator: typeof ComparisonOperator;
  /** The `DynamicFilterType` enum. */
  DynamicFilterType: typeof DynamicFilterType;
  /** The `SortBy` enum. */
  SortBy: typeof SortBy;
  /** The `SortMethod` enum. */
  SortMethod: typeof SortMethod;
  /** The `DateTimeGrouping` enum. */
  DateTimeGrouping: typeof DateTimeGrouping;
  /** The `ValidationErrorStyle` enum. */
  ValidationErrorStyle: typeof ValidationErrorStyle;
  /** The `ValidationType` enum. */
  ValidationType: typeof ValidationType;
  /** The `ColorContext` enum. */
  ColorContext: typeof ColorContext;
  /** The `ImageFormat` enum. */
  ImageFormat: typeof ImageFormat;
  /** The `DrawingObjectKind` enum. */
  DrawingObjectKind: typeof DrawingObjectKind;
  /** The `ShapeTextVert` enum. */
  ShapeTextVert: typeof ShapeTextVert;
  /** The `ShapeTextAnchor` enum. */
  ShapeTextAnchor: typeof ShapeTextAnchor;
  /** The `ShapeTextAlign` enum. */
  ShapeTextAlign: typeof ShapeTextAlign;
  /** The `AnchorKind` enum. */
  AnchorKind: typeof AnchorKind;
  /** The `AnchorEditAs` enum. */
  AnchorEditAs: typeof AnchorEditAs;
  /** The `SlicerSortOrder` enum. */
  SlicerSortOrder: typeof SlicerSortOrder;
  /** The `SlicerCrossFilter` enum. */
  SlicerCrossFilter: typeof SlicerCrossFilter;
  /** The `SparklineType` enum. */
  SparklineType: typeof SparklineType;
  /** The `SparklineAxisType` enum. */
  SparklineAxisType: typeof SparklineAxisType;
  /** The `ChartPlotType` enum. */
  ChartPlotType: typeof ChartPlotType;
  /** The `ChartExtendedLayout` enum. */
  ChartExtendedLayout: typeof ChartExtendedLayout;
  /** The `ChartGrouping` enum. */
  ChartGrouping: typeof ChartGrouping;
  /** The `BlanksAs` enum. */
  BlanksAs: typeof BlanksAs;
  /** The `PhoneticType` enum. */
  PhoneticType: typeof PhoneticType;
  /** The `PhoneticAlignment` enum. */
  PhoneticAlignment: typeof PhoneticAlignment;
  /** The `PageOrder` enum. */
  PageOrder: typeof PageOrder;
  /** The `PaperSize` enum. */
  PaperSize: typeof PaperSize;
  /** The `TableTotalsRowFunction` enum. */
  TableTotalsRowFunction: typeof TableTotalsRowFunction;
  /** The `TableStyleElementType` enum. */
  TableStyleElementType: typeof TableStyleElementType;
  /** The `ChartTickLabelPosition` enum. */
  ChartTickLabelPosition: typeof ChartTickLabelPosition;
  /** The `ChartDomain` enum. */
  ChartDomain: typeof ChartDomain;
  /** The `WidthPlatform` enum. */
  WidthPlatform: typeof WidthPlatform;
  /** The `ChartPointState` enum. */
  ChartPointState: typeof ChartPointState;
  /** The `ChartAxisKind` enum. */
  ChartAxisKind: typeof ChartAxisKind;
  /** The `ChartAxisCrosses` enum. */
  ChartAxisCrosses: typeof ChartAxisCrosses;
  /** The `ChartTitleKind` enum. */
  ChartTitleKind: typeof ChartTitleKind;
  /** The `ChartSeriesDirection` enum. */
  ChartSeriesDirection: typeof ChartSeriesDirection;
  /** The `ChartSourceKind` enum. */
  ChartSourceKind: typeof ChartSourceKind;
  /** The `ChartRole` enum. */
  ChartRole: typeof ChartRole;
  /** The `ChartLegendPosition` enum. */
  ChartLegendPosition: typeof ChartLegendPosition;
  /** The `ChartLineDash` enum. */
  ChartLineDash: typeof ChartLineDash;
  /** The `ChartLineEndType` enum. */
  ChartLineEndType: typeof ChartLineEndType;
  /** The `ChartLineEndSize` enum. */
  ChartLineEndSize: typeof ChartLineEndSize;
  /** The `ChartMarkerSymbol` enum. */
  ChartMarkerSymbol: typeof ChartMarkerSymbol;
  /** The `ChartLabelPosition` enum. */
  ChartLabelPosition: typeof ChartLabelPosition;
  /** The `ColorResolution` enum. */
  ColorResolution: typeof ColorResolution;
  /** The `ThemeSource` enum. */
  ThemeSource: typeof ThemeSource;
  /** The `EffectiveStyleSource` enum. */
  EffectiveStyleSource: typeof EffectiveStyleSource;
  /** The `PageOrientation` enum. */
  PageOrientation: typeof PageOrientation;
  /** The `SheetViewMode` enum. */
  SheetViewMode: typeof SheetViewMode;
  /** The `ChartBarDirection` enum. */
  ChartBarDirection: typeof ChartBarDirection;
  /** The `ChartAxisPosition` enum. */
  ChartAxisPosition: typeof ChartAxisPosition;
  /** The `LocaleDateOrder` enum. */
  LocaleDateOrder: typeof LocaleDateOrder;
  /** The `CfDataBarDirection` enum. */
  CfDataBarDirection: typeof CfDataBarDirection;
  /** The `CfDataBarAxisPosition` enum. */
  CfDataBarAxisPosition: typeof CfDataBarAxisPosition;
  /** The `ColorKind` enum. */
  ColorKind: typeof ColorKind;
  /** The `HorizontalAlign` enum. */
  HorizontalAlign: typeof HorizontalAlign;
  /** The `VerticalAlign` enum. */
  VerticalAlign: typeof VerticalAlign;
  /** The `ReadingOrder` enum. */
  ReadingOrder: typeof ReadingOrder;
  /** The `UnderlineStyle` enum. */
  UnderlineStyle: typeof UnderlineStyle;
  /** The `FontVerticalAlign` enum. */
  FontVerticalAlign: typeof FontVerticalAlign;
  /** The `FontScheme` enum. */
  FontScheme: typeof FontScheme;
  /** The `FontFamily` enum. */
  FontFamily: typeof FontFamily;
  /** The `FillPattern` enum. */
  FillPattern: typeof FillPattern;
  /** The `GradientType` enum. */
  GradientType: typeof GradientType;
  /** The `BorderStyle` enum. */
  BorderStyle: typeof BorderStyle;
  /** The `FunctionAvailability` enum. */
  FunctionAvailability: typeof FunctionAvailability;
  /** The `PivotShowAsBase` enum. */
  PivotShowAsBase: typeof PivotShowAsBase;
  /** The pivot field id of the Σ Values level in the row and column field order lists. */
  PIVOT_VALUES_FIELD: typeof PIVOT_VALUES_FIELD;
  /** The helper that merges host metadata into a function metadata record. */
  mergeFunctionMetadata: typeof mergeFunctionMetadata;
  /** The helper that maps a `Value` to its native JS value. */
  toNative: typeof toNative;
  /** The helper that returns the key an ordinal has in an enum table. */
  enumName: typeof enumName;

  /** Convenience: evaluates `formula` read-only against a fresh
   *  single-sheet workbook, anchored at `Sheet1!A1`, and returns the result as native data: a scalar for a
   *  1x1 result, the rows of the array otherwise. Nothing is written, so an anchor-referencing formula such as
   *  `=A1` or `=COUNTA(A1)` reads the blank anchor rather than becoming a self-reference. A formula that does
   *  not parse fails with its parser status and `FormulonError.parseError`.
   *
   *  @example
   *  ```ts
   *  formulon.evaluateFormula('=SUM(1,2,3)'); // 6
   *  ``` */
  evaluateFormula(formula: string): NativeValue;
  /** `evaluateFormula` with the result tagged: an array result is an {@link ArrayValue}. */
  evaluateTypedFormula(formula: string): Value;

  /** Converts a civil date and time to a serial number, as `=DATE(y,m,d)+TIME(h,mi,s)` computes it; an omitted
   *  `hour`, `minute` or `second` is 0. `options.date1904` (default `false`) selects the 1904 date system. No field is normalized: `year` must be
   *  1900-9999 (1904-9999 in the 1904 system), `month` 1-12, `day` within the month, `hour` 0-23, `minute` and
   *  `second` 0-59. The one exception is 1900-02-29, which the 1900 system accepts as serial 60. A non-integer
   *  or out-of-`int32` field throws `RangeError`, a non-object `civil`, a non-object `options`, an unknown option
   *  or a non-boolean `date1904` throws `TypeError`, and any other invalid date fails with `StatusCode.InvalidArgument`.
   *
   *  ```ts
   *  formulon.convertCivilToSerial({ year: 2024, month: 3, day: 1, hour: 12, minute: 0, second: 0 }); // 45352.5
   *  formulon.convertCivilToSerial({ year: 1904, month: 1, day: 2 }, { date1904: true }); // 1
   *  ``` */
  convertCivilToSerial(date: DateInput, options?: DateSystemOptions): number;
  /** Converts a serial number to civil fields, as `YEAR` ... `SECOND` read it. The fraction is rounded to the
   *  nearest whole second, carrying into the next day. `serial` must be finite, at least 1 (0 in the 1904
   *  system) and below the last serial of the date system plus one; otherwise the call fails with
   *  `StatusCode.InvalidArgument` (a non-finite number throws `RangeError`, a non-number `TypeError`). In the
   *  1900 system serial 60 is Excel's 1900-02-29. `options.date1904` defaults to `false`; a bare boolean in its
   *  place throws `TypeError`.
   *
   *  ```ts
   *  formulon.convertSerialToCivil(45352.5); // { year: 2024, month: 3, day: 1, hour: 12, minute: 0, second: 0 }
   *  ``` */
  convertSerialToCivil(serial: number, options?: DateSystemOptions): CivilTime;

  /** Library version string (UTF-8). */
  getVersion(): string;

  /** Returns metadata for the function `name` (case-insensitive) as the host of `profileId` offers it; `null` when no
   *  function the host offers matches (`FILTERXML`, `WEBSERVICE` and `ENCODEURL` are absent for a `mac-365-*`
   *  profile). The result depends on the profile's host and not on its locale: the description / signature fields are
   *  null until mergeFunctionMetadata (see {@link FunctionMetadata}). Fails with `StatusCode.InvalidArgument` when
   *  `profileId` is unknown. */
  getFunctionMetadata(name: string, profileId: ProfileId): FunctionMetadata | null;
  /** Returns the canonical name of every function the host of `profileId` offers, in ascending sort order. Fails with
   *  `StatusCode.InvalidArgument` when `profileId` is unknown. */
  listFunctionNames(profileId: ProfileId): readonly string[];

  /** Returns the localized display name for the canonical function
   *  `canonicalName` under `profileId`. `de_DE`, `fr_FR`, `es_ES`, `es_MX`,
   *  `pt_BR`, `ru_RU`, `it_IT` and `nl_NL` profiles return Excel's function
   *  names for that locale; `en_US`, `zh_CN`, `ko_KR` and `th_TH` return the
   *  canonical name unchanged. `ja_JP` renames only `DOLLAR`, `USDOLLAR` and
   *  `DBCS`; `zh_TW` renames only `DBCS`. A function the profile's host lacks is an unknown name: it has no localized
   *  or canonical form. Fails with `StatusCode.InvalidArgument`
   *  when `profileId` is unknown and `StatusCode.NotFound` when the name does not match a function the
   *  profile's host offers. */
  localizeFunctionName(canonicalName: string, profileId: ProfileId): string;
  /** Inverse of `localizeFunctionName`: returns the canonical English
   *  name for the localized function `localizedName` under `profileId`.
   *  A function the profile's host lacks is an unknown name: it has no localized or canonical form.
   *  Fails with `StatusCode.InvalidArgument` when
   *  `profileId` is unknown and `StatusCode.NotFound` when no function matches. */
  canonicalizeFunctionName(localizedName: string, profileId: ProfileId): string;
  /** Returns the spelling Excel's Name Manager shows for the stored defined name `name` under `profileId`: a known
   *  built-in drops `_xlnm.` and takes the locale spelling (`_xlnm.Print_Area` is de `Druckbereich`), a locale without
   *  its own spelling keeps the stored letters (en-US `_xlnm.print_area` is `print_area`), and any other name is
   *  returned unchanged. The sheet qualifier is not included. Fails with `StatusCode.InvalidArgument` when `name` is
   *  empty or `profileId` is unknown. */
  localizeDefinedName(name: string, profileId: ProfileId): string;
  /** Inverse of `localizeDefinedName`: the spelling `Workbook.setDefinedName` stores for `localizedName` typed under
   *  `profileId` (de `druckbereich` is `_xlnm.Print_Area`; en-US keeps the letter case typed). Any other name is
   *  returned unchanged. Fails with `StatusCode.InvalidArgument` when `localizedName` is empty or `profileId` is
   *  unknown. */
  canonicalizeDefinedName(localizedName: string, profileId: ProfileId): string;
  /** Rewrites stored (en-invariant) formula text into `profileId`'s Excel
   *  spelling: function names, list / array separators, decimal points,
   *  booleans, error names and built-in defined names (`_xlnm.Print_Area` is
   *  de `Druckbereich`); sheet qualifiers are requoted by the profile's
   *  display rule. Strings, external qualifiers and structured-reference
   *  brackets are kept verbatim. With `options.r1c1` every reference is
   *  written in R1C1 with the profile's letters and brackets, relative
   *  references measured from `baseRow` / `baseCol`; a relative reference
   *  with no base fails with `StatusCode.ParserInvalidReference` over that
   *  reference. The canonical `formula` must parse: a syntax error fails with
   *  a parser status and `FormulonError.parseError`, whose offsets (UTF-16)
   *  index into `formula`.
   *  @throws FormulonError with `StatusCode.InvalidArgument` when `profileId` is not a
   *  documented profile or the base is outside the grid; a parser status with
   *  `FormulonError.parseError` when `formula` does not parse;
   *  `StatusCode.ParserInvalidReference` when an R1C1 relative reference has no base.
   *  @throws TypeError when `options.r1c1` is not a boolean or only one of
   *  `baseRow` / `baseCol` is given.
   *  @example
   *  formulon.localizeFormula('=SUM(C3,$B$2)', 'mac-365-de_DE', { r1c1: true, baseRow: 4, baseCol: 4 });
   *  // '=SUMME(Z(-2)S(-2);Z2S2)' */
  localizeFormula(formula: string, profileId: ProfileId, options?: ReferenceNotationOptions): string;
  /** Inverse of `localizeFormula`: rewrites `profileId`-spelled formula text
   *  into the en-invariant form, reading R1C1 references back into A1 with
   *  `options.r1c1`. A syntax error fails with a parser status and
   *  `FormulonError.parseError`, whose offsets (UTF-16) index into the localized
   *  `formula` as passed.
   *  @throws FormulonError with `StatusCode.InvalidArgument` when `profileId` is not a
   *  documented profile or the base is outside the grid; a parser status with
   *  `FormulonError.parseError` when the formula does not parse;
   *  `StatusCode.ParserInvalidReference` when an R1C1 reference is malformed or
   *  relative with no base.
   *  @throws TypeError when `options.r1c1` is not a boolean or only one of
   *  `baseRow` / `baseCol` is given. */
  canonicalizeFormula(formula: string, profileId: ProfileId, options?: ReferenceNotationOptions): string;
  /** Returns the locale facts (separators, boolean names, date order,
   *  currency, error names) of `profileId`. */
  getLocaleFacts(profileId: ProfileId): LocaleFacts;
  /** Compares two texts under `profileId` and returns the sign of the
   *  result (-1, 0 or 1). `strength` picks the fold (see
   *  {@link CollationStrength}); it is a text comparison, not Excel's `=`
   *  on two cells. An unknown `profileId` fails with `StatusCode.InvalidArgument`. */
  compareText(a: string, b: string, strength: CollationStrength, profileId: ProfileId): number;
  /** Classifies `values` into collation-ordered equivalence classes under
   *  `profileId`. `classIds[i]` is the class of `values[i]`: two values share
   *  an id exactly when they have the same kind and compare equal (texts by
   *  the `strength` fold, numbers by value with -0 equal to 0, booleans and
   *  errors by value, blanks always equal), and ids ascend in SORT order
   *  (numbers < texts < booleans < errors < blanks), dense from 0.
   *  Ids are meaningful only within one call; never store or compare them
   *  across calls. Every element must be a `Value`; anything else, a
   *  missing `kind` included, throws `TypeError` naming its index (it is not
   *  read as a blank).
   *
   *  Typical use:
   *  - Dedupe or checklist order: take the first position of each id and
   *    order by id.
   *  - Sort: stable-sort by id; reverse for descending, keeping blanks last.
   *  - Re-applying a saved selection: keep it as typed `Value`s, classify
   *    `[...saved, ...columnValues]` in one call and select the ids that match.
   *  - Multi-column dedupe: call once per column and compare the per-row id
   *    tuples.
   *  - Feed it kind-preserving values (`getTypedValue`, `getTypedValues`);
   *    `evaluateTypedFormulaArray` returns range blanks as 0, losing the
   *    blank/zero distinction.
   *
   *  @example
   *  ```ts
   *  // Kind-preserving values keep a blank distinct from 0.
   *  const column = ws.getTypedValues('A2:A100').flat();
   *  const { classIds } = formulon.getCollationClasses(column, formulon.CollationStrength.Dynamic, 'win-365-en_US');
   *  const seen = new Set();
   *  const distinct = column.filter((_, i) => !seen.has(classIds[i]) && seen.add(classIds[i]));
   *  ``` */
  getCollationClasses(values: readonly Value[], strength: CollationStrength, profileId: ProfileId): CollationClasses;

  /** Every {@link ProfileId} the engine knows, in a fixed order. */
  listProfileIds(): readonly ProfileId[];

  /** Sniffs the format and pixel size of PNG, JPEG, GIF or BMP bytes. */
  getImageInfo(bytes: BytesInput): ImageInfo;

  /** Sets the engine's minimum structured-log severity. This is **process-wide** state, not per
   *  `Workbook`. The default is `LogLevel.Off`, under which the engine writes nothing to
   *  stderr and invokes no sink. */
  setLogMinLevel(level: LogLevel): void;

  /** Routes structured-log records to `sink`, or restores the (silent at
   *  the default threshold) stderr fallback when `sink` is `null`.
   *  **Process-wide** state, not per `Workbook`.
   *
   *  `sink` receives one {@link LogEvent} per event: a fresh object the sink owns. `level` is the
   *  {@link LogLevel} ordinal; the other keys are the event's fields as the engine writes them.
   *
   *  A sink that throws has its exception dropped and the record lost;
   *  the call that emitted it is unaffected. Records come from arbitrary
   *  depth inside the engine, so there is nowhere to report it.
   *
   *  Delivery is synchronous in the WASM package. In the native package a
   *  record raised on an engine thread reaches `sink` asynchronously, after
   *  the native call that produced it returns. A value that is neither a
   *  function nor `null` throws `TypeError` and leaves
   *  the installed sink in place. */
  setLogSink(sink: ((record: LogEvent) => void) | null): void;
}

/**
 * Loads the engine and resolves to its {@link Formulon} surface. The native package resolves at once.
 *
 * Usage (Node, ESM):
 * ```ts
 * import createFormulon from '@libraz/formulon';
 * const formulon = await createFormulon();
 * console.log(formulon.evaluateFormula('=SUM(1,2,3)')); // 6
 * ```
 *
 * The result has no teardown: its memory and workers are released with the JS realm; dispose workbooks
 * individually.
 */
export function createFormulon(options?: FormulonOptions): Promise<Formulon>;
export default createFormulon;
