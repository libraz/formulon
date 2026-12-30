// Value constants and pure-JS members declared in formulon.d.ts, shared by the
// `@libraz/formulon` and `@libraz/formulon/threads` entry shims and copied
// into `@libraz/formulon-native` by its staging script. Each package therefore
// has its own `FormulonError` class.

export const ValueKind = Object.freeze({
  Blank: 0,
  Number: 1,
  Bool: 2,
  Text: 3,
  Error: 4,
  Array: 5,
  Ref: 6,
  Lambda: 7,
  Picture: 8,
});
export const WorkbookFormat = Object.freeze({ Xlsx: 0, Xlsb: 1 });
export const CellShift = Object.freeze({ Down: 0, Right: 1, Up: 2, Left: 3 });
export const HostParamKind = Object.freeze({ Value: 0, Array: 1, Reference: 2 });
export const HostFunctionMode = Object.freeze({ Sync: 0, Async: 1, Stream: 2 });
export const SpillCause = Object.freeze({ Occupied: 0, Merged: 1, BeyondEdge: 2 });
export const TableTotalsRowFunction = Object.freeze({
  None: 0,
  Sum: 1,
  Min: 2,
  Max: 3,
  Average: 4,
  Count: 5,
  CountNumbers: 6,
  StdDev: 7,
  Var: 8,
  Custom: 9,
});
export const TableStyleElementType = Object.freeze({
  WholeTable: 0,
  HeaderRow: 1,
  TotalRow: 2,
  FirstColumn: 3,
  LastColumn: 4,
  FirstRowStripe: 5,
  SecondRowStripe: 6,
  FirstColumnStripe: 7,
  SecondColumnStripe: 8,
  FirstHeaderCell: 9,
  LastHeaderCell: 10,
  FirstTotalCell: 11,
  LastTotalCell: 12,
  FirstSubtotalColumn: 13,
  SecondSubtotalColumn: 14,
  ThirdSubtotalColumn: 15,
  FirstSubtotalRow: 16,
  SecondSubtotalRow: 17,
  ThirdSubtotalRow: 18,
  BlankRow: 19,
  FirstColumnSubheading: 20,
  SecondColumnSubheading: 21,
  ThirdColumnSubheading: 22,
  FirstRowSubheading: 23,
  SecondRowSubheading: 24,
  ThirdRowSubheading: 25,
  PageFieldLabels: 26,
  PageFieldValues: 27,
});
export const PhoneticType = Object.freeze({
  HalfwidthKatakana: 0,
  FullwidthKatakana: 1,
  Hiragana: 2,
  NoConversion: 3,
});
export const PhoneticAlignment = Object.freeze({
  NoControl: 0,
  Left: 1,
  Center: 2,
  Distributed: 3,
});
export const PageOrder = Object.freeze({
  DownThenOver: 0,
  OverThenDown: 1,
});
export const PaperSize = Object.freeze({
  Letter: 1,
  Legal: 5,
  A3: 8,
  A4: 9,
  A5: 11,
  B4: 12,
  B5: 13,
  A6: 70,
});
export const WidthPlatform = Object.freeze({
  Win: 0,
  Mac: 1,
});
export const ChartTickLabelPosition = Object.freeze({
  NextTo: 0,
  High: 1,
  Low: 2,
  None: 3,
});
export const ChartDomain = Object.freeze({
  Category: 0,
  Xy: 1,
});
export const PivotCellKind = Object.freeze({
  Header: 0,
  RowLabel: 1,
  ColumnLabel: 2,
  Data: 3,
  RowSubtotal: 4,
  ColumnSubtotal: 5,
  GrandTotal: 6,
  Blank: 7,
});
export const PivotCellExpansion = Object.freeze({ Expanded: 0, Collapsed: 1 });
export const PivotAxis = Object.freeze({ Row: 0, Column: 1, Value: 2, Page: 3 });
export const PivotAggregation = Object.freeze({
  Sum: 0,
  Count: 1,
  Average: 2,
  Max: 3,
  Min: 4,
  Product: 5,
  CountNumbers: 6,
  StdDev: 7,
  StdDevP: 8,
  Var: 9,
  VarP: 10,
});
export const PivotShowValuesAs = Object.freeze({
  Normal: 0,
  PercentOfRow: 1,
  PercentOfColumn: 2,
  PercentOfTotal: 3,
  RunningTotalInRow: 4,
  RunningTotalInColumn: 5,
  Index: 6,
  DifferenceFrom: 7,
  PercentDifferenceFrom: 8,
  PercentOfParentRow: 9,
  PercentOfParentColumn: 10,
  PercentOfParent: 11,
  PercentOf: 12,
  PercentOfRunningTotal: 13,
  RankAscending: 14,
  RankDescending: 15,
});
export const PivotShowAsBase = Object.freeze({
  Previous: 1048828,
  Next: 1048829,
});
export const PIVOT_VALUES_FIELD = -2;
export const PivotFilterKind = Object.freeze({
  ValueTopCount: 0,
  ValueGreaterThan: 1,
  ValueBetween: 2,
  LabelContains: 3,
  LabelBeginsWith: 4,
  DateBetween: 5,
  ValueEqual: 6,
  ValueNotEqual: 7,
  ValueGreaterThanOrEqual: 8,
  ValueLessThan: 9,
  ValueLessThanOrEqual: 10,
  ValueNotBetween: 11,
  LabelEqual: 12,
  LabelNotEqual: 13,
  LabelNotBeginsWith: 14,
  LabelEndsWith: 15,
  LabelNotEndsWith: 16,
  LabelNotContains: 17,
  LabelGreaterThan: 18,
  LabelGreaterThanOrEqual: 19,
  LabelLessThan: 20,
  LabelLessThanOrEqual: 21,
  LabelBetween: 22,
  LabelNotBetween: 23,
  ValueBottomCount: 24,
  ValueTopPercent: 25,
  ValueBottomPercent: 26,
  ValueTopSum: 27,
  ValueBottomSum: 28,
  DateEqual: 29,
  DateNotEqual: 30,
  DateOlderThan: 31,
  DateOlderThanOrEqual: 32,
  DateNewerThan: 33,
  DateNewerThanOrEqual: 34,
  DateNotBetween: 35,
  Tomorrow: 36,
  Today: 37,
  Yesterday: 38,
  NextWeek: 39,
  ThisWeek: 40,
  LastWeek: 41,
  NextMonth: 42,
  ThisMonth: 43,
  LastMonth: 44,
  NextQuarter: 45,
  ThisQuarter: 46,
  LastQuarter: 47,
  NextYear: 48,
  ThisYear: 49,
  LastYear: 50,
  YearToDate: 51,
  Q1: 52,
  Q2: 53,
  Q3: 54,
  Q4: 55,
  M1: 56,
  M2: 57,
  M3: 58,
  M4: 59,
  M5: 60,
  M6: 61,
  M7: 62,
  M8: 63,
  M9: 64,
  M10: 65,
  M11: 66,
  M12: 67,
});
export const PivotDatePeriod = Object.freeze({
  Seconds: 1,
  Minutes: 2,
  Hours: 4,
  Days: 8,
  Months: 16,
  Quarters: 32,
  Years: 64,
});
export const PivotCalendar = Object.freeze({ Gregorian: 0, Japanese: 1 });
export const PivotSortOrder = Object.freeze({
  Manual: 0,
  Ascending: 1,
  Descending: 2,
});
export const PivotReportLayout = Object.freeze({ Compact: 0, Tabular: 1, Outline: 2 });
export const CfMatchKind = Object.freeze({ DifferentialFormat: 0, ColorScale: 1, DataBar: 2, IconSet: 3 });
export const CfDataBarDirection = Object.freeze({ Context: 0, LeftToRight: 1, RightToLeft: 2 });
export const CfDataBarAxisPosition = Object.freeze({ Automatic: 0, Middle: 1, None: 2 });
export const CfRuleType = Object.freeze({
  Expression: 0,
  CellIs: 1,
  ColorScale: 2,
  DataBar: 3,
  IconSet: 4,
  Top10: 5,
  AboveAverage: 6,
  ContainsText: 7,
  NotContainsText: 8,
  BeginsWith: 9,
  EndsWith: 10,
  ContainsBlanks: 11,
  NotContainsBlanks: 12,
  ContainsErrors: 13,
  NotContainsErrors: 14,
  TimePeriod: 15,
  DuplicateValues: 16,
  UniqueValues: 17,
});
export const DatePeriod = Object.freeze({
  Today: 0,
  Yesterday: 1,
  Tomorrow: 2,
  Last7Days: 3,
  ThisMonth: 4,
  LastMonth: 5,
  NextMonth: 6,
  ThisWeek: 7,
  LastWeek: 8,
  NextWeek: 9,
});
export const CfValueObjectType = Object.freeze({
  Number: 0,
  Percent: 1,
  Percentile: 2,
  Min: 3,
  Max: 4,
  Formula: 5,
  AutoMin: 6,
  AutoMax: 7,
});
export const IconSetName = Object.freeze({
  ThreeArrows: 0,
  ThreeArrowsGray: 1,
  ThreeFlags: 2,
  ThreeTrafficLights1: 3,
  ThreeTrafficLights2: 4,
  ThreeSigns: 5,
  ThreeSymbols: 6,
  ThreeSymbols2: 7,
  FourArrows: 8,
  FourArrowsGray: 9,
  FourRedToBlack: 10,
  FourRating: 11,
  FourTrafficLights: 12,
  FiveArrows: 13,
  FiveArrowsGray: 14,
  FiveRating: 15,
  FiveQuarters: 16,
  ThreeStars: 17,
  ThreeTriangles: 18,
  FiveBoxes: 19,
  NoIcons: 20,
});
export const ValidationType = Object.freeze({
  None: 0,
  Whole: 1,
  Decimal: 2,
  List: 3,
  Date: 4,
  Time: 5,
  TextLength: 6,
  Custom: 7,
});
export const ParseErrorCode = Object.freeze({
  LexerInvalidCharacter: 0,
  LexerUnterminatedString: 1,
  LexerUnterminatedSheetQuote: 2,
  LexerInvalidNumberLiteral: 3,
  LexerInvalidErrorLiteral: 4,
  LexerInvalidEscape: 5,
  LexerInvalidReference: 6,
  LexerExcessiveLength: 7,
  UnexpectedToken: 8,
  UnexpectedEof: 9,
  ExpectedExpression: 10,
  ExpectedCloseParen: 11,
  UnbalancedBraces: 12,
  ArrayRowMismatch: 13,
  ExpectedRparenOrComma: 14,
  ExpectedCommaOrSemiInArray: 15,
  InvalidReference: 16,
  UnsupportedConstruct: 17,
  ExpectedOpenParen: 18,
  ExpectedComma: 19,
  UnbalancedBrackets: 20,
  InvalidRange: 21,
  NestedFormulaTooDeep: 22,
  TooManyErrors: 23,
  LetInvalidName: 24,
  LetWrongArity: 25,
  LambdaInvalidParam: 26,
  LambdaEmpty: 27,
  LambdaDuplicateParam: 28,
  EntryWrongArity: 29,
  EntryReferenceRequired: 30,
  EntryQualifiedBuiltin: 31,
  EntryRefusedWhitespace: 32,
  EntryParamShapedName: 33,
  EntryDoubleEquals: 34,
  EntryBomNotSupported: 35,
  StructuredRefInvalid: 36,
  EntryAnchorArrayCall: 37,
  EntryMacroCall: 38,
  EntryLambdaInRule: 39,
});
export const ErrorCode = Object.freeze({
  Null: 0,
  Div0: 1,
  Value: 2,
  Ref: 3,
  Name: 4,
  Num: 5,
  NA: 6,
  GettingData: 7,
  Spill: 8,
  Calc: 9,
  Field: 10,
  Blocked: 11,
  Connect: 12,
  External: 13,
  Busy: 14,
  Python: 15,
  Unknown: 16,
});
// <error-display-names:begin> generated by tools/codegen/gen_error_display_names.py; do not edit
export const ErrorDisplayName = Object.freeze({
  [ErrorCode.Null]: '#NULL!',
  [ErrorCode.Div0]: '#DIV/0!',
  [ErrorCode.Value]: '#VALUE!',
  [ErrorCode.Ref]: '#REF!',
  [ErrorCode.Name]: '#NAME?',
  [ErrorCode.Num]: '#NUM!',
  [ErrorCode.NA]: '#N/A',
  [ErrorCode.GettingData]: '#GETTING_DATA',
  [ErrorCode.Spill]: '#SPILL!',
  [ErrorCode.Calc]: '#CALC!',
  [ErrorCode.Field]: '#FIELD!',
  [ErrorCode.Blocked]: '#BLOCKED!',
  [ErrorCode.Connect]: '#CONNECT!',
  [ErrorCode.External]: '#EXTERNAL!',
  [ErrorCode.Busy]: '#BUSY!',
  [ErrorCode.Python]: '#PYTHON!',
  [ErrorCode.Unknown]: '#UNKNOWN!',
});
// <error-display-names:end>
export const CalcMode = Object.freeze({ Auto: 0, Manual: 1, AutoNoTable: 2 });
export const CompatibilityVersion = Object.freeze({ Version1: 1, Version2: 2, Version3: 3 });
export const RefMode = Object.freeze({ A1: 0, R1C1: 1 });
export const CollationStrength = Object.freeze({ Compare: 0, Dynamic: 1, ClassicExact: 2 });
export const SheetVisibility = Object.freeze({ Visible: 0, Hidden: 1, VeryHidden: 2 });
export const SheetKind = Object.freeze({ Worksheet: 0, Chartsheet: 1, Dialogsheet: 2, Macrosheet: 3, Other: 4 });
export const SheetViewMode = Object.freeze({ Normal: 0, PageBreakPreview: 1, PageLayout: 2 });
export const PageOrientation = Object.freeze({ Portrait: 0, Landscape: 1 });
export const LocaleDateOrder = Object.freeze({ Mdy: 0, Ymd: 1, Dmy: 2 });
export const GeometryMode = Object.freeze({ Display: 0, Print: 1 });
export const FilterKind = Object.freeze({ None: 0, Values: 1, Custom: 2, Top10: 3, Dynamic: 4, Color: 5, Icon: 6 });
export const ComparisonOperator = Object.freeze({
  Between: 0,
  NotBetween: 1,
  Equal: 2,
  NotEqual: 3,
  LessThan: 4,
  LessThanOrEqual: 5,
  GreaterThan: 6,
  GreaterThanOrEqual: 7,
});
export const DynamicFilterType = Object.freeze({
  Null: 0,
  AboveAverage: 1,
  BelowAverage: 2,
  Tomorrow: 3,
  Today: 4,
  Yesterday: 5,
  NextWeek: 6,
  ThisWeek: 7,
  LastWeek: 8,
  NextMonth: 9,
  ThisMonth: 10,
  LastMonth: 11,
  NextQuarter: 12,
  ThisQuarter: 13,
  LastQuarter: 14,
  NextYear: 15,
  ThisYear: 16,
  LastYear: 17,
  YearToDate: 18,
  Q1: 19,
  Q2: 20,
  Q3: 21,
  Q4: 22,
  M1: 23,
  M2: 24,
  M3: 25,
  M4: 26,
  M5: 27,
  M6: 28,
  M7: 29,
  M8: 30,
  M9: 31,
  M10: 32,
  M11: 33,
  M12: 34,
});
export const SortBy = Object.freeze({ Value: 0, CellColor: 1, FontColor: 2, Icon: 3 });
export const SortMethod = Object.freeze({ None: 0, PinYin: 1, Stroke: 2 });
export const DateTimeGrouping = Object.freeze({ Year: 0, Month: 1, Day: 2, Hour: 3, Minute: 4, Second: 5 });
export const ValidationErrorStyle = Object.freeze({ Stop: 0, Warning: 1, Information: 2 });
export const ColorContext = Object.freeze({ Font: 0, FillForeground: 1, FillBackground: 2, Border: 3 });
export const ColorResolution = Object.freeze({
  Exact: 0,
  DefaultTheme: 1,
  IndexOutOfRange: 2,
  ThemeUnparseable: 3,
  AutoContext: 4,
});
export const ImageFormat = Object.freeze({ Unknown: 0, Png: 1, Jpeg: 2, Gif: 3, Bmp: 4 });
export const ColorKind = Object.freeze({ None: 0, Rgb: 1, Theme: 2, Indexed: 3, Auto: 4 });
export const HorizontalAlign = Object.freeze({
  General: 0,
  Left: 1,
  Center: 2,
  Right: 3,
  Fill: 4,
  Justify: 5,
  CenterContinuous: 6,
  Distributed: 7,
});
export const VerticalAlign = Object.freeze({ Top: 0, Center: 1, Bottom: 2, Justify: 3, Distributed: 4 });
export const ReadingOrder = Object.freeze({ Context: 0, LeftToRight: 1, RightToLeft: 2 });
export const UnderlineStyle = Object.freeze({
  None: 0,
  Single: 1,
  Double: 2,
  SingleAccounting: 3,
  DoubleAccounting: 4,
});
export const FontVerticalAlign = Object.freeze({ Baseline: 0, Superscript: 1, Subscript: 2 });
export const FontScheme = Object.freeze({ None: 0, Major: 1, Minor: 2 });
export const FontFamily = Object.freeze({
  NotApplicable: 0,
  Roman: 1,
  Swiss: 2,
  Modern: 3,
  Script: 4,
  Decorative: 5,
});
export const FillPattern = Object.freeze({
  None: 0,
  Solid: 1,
  MediumGray: 2,
  DarkGray: 3,
  LightGray: 4,
  DarkHorizontal: 5,
  DarkVertical: 6,
  DarkDown: 7,
  DarkUp: 8,
  DarkGrid: 9,
  DarkTrellis: 10,
  LightHorizontal: 11,
  LightVertical: 12,
  LightDown: 13,
  LightUp: 14,
  LightGrid: 15,
  LightTrellis: 16,
  Gray125: 17,
  Gray0625: 18,
});
export const GradientType = Object.freeze({ Linear: 0, Path: 1 });
export const BorderStyle = Object.freeze({
  None: 0,
  Thin: 1,
  Medium: 2,
  Dashed: 3,
  Dotted: 4,
  Thick: 5,
  Double: 6,
  Hair: 7,
  MediumDashed: 8,
  DashDot: 9,
  MediumDashDot: 10,
  DashDotDot: 11,
  MediumDashDotDot: 12,
  SlantDashDot: 13,
});
export const FunctionAvailability = Object.freeze({
  Implemented: 0,
  ImplementedUnverified: 1,
  EnvironmentBound: 2,
  UnavailableStub: 3,
});
export const DrawingObjectKind = Object.freeze({
  Picture: 0,
  Shape: 1,
  Chart: 2,
  Group: 3,
  Connector: 4,
  GraphicFrame: 5,
  Other: 6,
});
export const ShapeTextVert = Object.freeze({
  Horz: 0,
  Vert: 1,
  Vert270: 2,
  EaVert: 3,
  WordArtVert: 4,
  WordArtVertRtl: 5,
  MongolianVert: 6,
});
export const ShapeTextAnchor = Object.freeze({ Top: 0, Center: 1, Bottom: 2, Justify: 3, Distributed: 4 });
export const ShapeTextAlign = Object.freeze({
  Left: 0,
  Center: 1,
  Right: 2,
  Justify: 3,
  Distributed: 4,
  JustifyLow: 5,
  ThaiDistributed: 6,
});
export const AnchorKind = Object.freeze({ Default: 0, OneCell: 1, TwoCell: 2, Absolute: 3 });
export const AnchorEditAs = Object.freeze({ Default: 0, OneCell: 1, TwoCell: 2, Absolute: 3 });
export const SlicerSortOrder = Object.freeze({
  Ascending: 0,
  Descending: 1,
});
export const SlicerCrossFilter = Object.freeze({ ShowItemsWithDataAtTop: 0, ShowItemsWithNoData: 1, None: 2 });
export const SparklineType = Object.freeze({ Line: 0, Column: 1, Stacked: 2 });
export const SparklineAxisType = Object.freeze({ Individual: 0, Group: 1, Custom: 2 });
export const ChartPlotType = Object.freeze({
  Bar: 0,
  Bar3D: 1,
  Line: 2,
  Line3D: 3,
  Area: 4,
  Area3D: 5,
  Pie: 6,
  Pie3D: 7,
  Doughnut: 8,
  OfPie: 9,
  Scatter: 10,
  Bubble: 11,
  Radar: 12,
  Stock: 13,
  Surface: 14,
  Surface3D: 15,
  Extended: 16,
});
export const ChartExtendedLayout = Object.freeze({
  BoxWhisker: 0,
  ClusteredColumn: 1,
  Funnel: 2,
  ParetoLine: 3,
  RegionMap: 4,
  Sunburst: 5,
  Treemap: 6,
  Waterfall: 7,
});
export const ChartRole = Object.freeze({
  Name: 0,
  Categories: 1,
  Values: 2,
  X: 3,
  Y: 4,
  Size: 5,
  Title: 6,
  AxisTitle: 7,
});
export const ChartGrouping = Object.freeze({ Clustered: 0, Stacked: 1, PercentStacked: 2, Standard: 3 });
export const BlanksAs = Object.freeze({
  Zero: 0,
  Gap: 1,
  Span: 2,
});
export const ChartPointState = Object.freeze({ Value: 0, Gap: 1, Connect: 2 });
export const ChartAxisKind = Object.freeze({ Category: 0, Value: 1, Date: 2, Series: 3 });
export const ChartAxisCrosses = Object.freeze({ AutoZero: 0, Min: 1, Max: 2, At: 3 });
export const ChartTitleKind = Object.freeze({ Text: 1, Ref: 2, Auto: 3 });
export const ChartSeriesDirection = Object.freeze({ Auto: 0, Columns: 1, Rows: 2 });
export const ChartSourceKind = Object.freeze({ None: 0, Ref: 1, Literal: 2 });
export const ChartLegendPosition = Object.freeze({
  Right: 0,
  Bottom: 1,
  TopRight: 2,
  Left: 3,
  Top: 4,
});
export const ChartAxisPosition = Object.freeze({ Bottom: 0, Top: 1, Left: 2, Right: 3 });
export const ChartBarDirection = Object.freeze({ Column: 0, Bar: 1 });
export const ChartLineDash = Object.freeze({
  Solid: 0,
  Dash: 1,
  Dot: 2,
  DashDot: 3,
  Other: 4,
  SysDot: 5,
  SysDash: 6,
  LgDash: 7,
  LgDashDot: 8,
  LgDashDotDot: 9,
  SysDashDot: 10,
  SysDashDotDot: 11,
});
export const ChartLineEndType = Object.freeze({ None: 0, Triangle: 1, Stealth: 2, Diamond: 3, Oval: 4, Arrow: 5 });
export const ChartLineEndSize = Object.freeze({ Medium: 0, Small: 1, Large: 2 });
export const ChartMarkerSymbol = Object.freeze({
  None: 0,
  Auto: 1,
  Circle: 2,
  Square: 3,
  Diamond: 4,
  Triangle: 5,
  X: 6,
  Star: 7,
  Plus: 8,
  Dot: 9,
  Dash: 10,
  Picture: 11,
});
export const ChartLabelPosition = Object.freeze({
  BestFit: 0,
  Center: 1,
  InsideBase: 2,
  InsideEnd: 3,
  OutsideEnd: 4,
  Above: 5,
  Below: 6,
  Left: 7,
  Right: 8,
});
export const ThemeSource = Object.freeze({ Part: 0, Default: 1, Unparseable: 2 });
export const EffectiveStyleSource = Object.freeze({ Cell: 0, Row: 1, Column: 2, Default: 3 });
export const DisplayStatus = Object.freeze({ Ok: 0, Overflow: 1, InvalidFormat: 2 });
export const ExternalLinkKind = Object.freeze({ Unknown: 0, ExternalBook: 1, Ole: 2, Dde: 3 });
export const LogLevel = Object.freeze({ Debug: 0, Info: 1, Warn: 2, Error: 3, Off: 4 });
// <status-codes:begin> generated by tools/codegen/gen_status_codes.py; do not edit
export const StatusCode = Object.freeze({
  Ok: 0,
  InvalidArgument: 2,
  NotImplemented: 3,
  OutOfMemory: 4,
  NotFound: 6,
  AlreadyExists: 7,
  InternalError: 8,
  PreconditionFailed: 9,
  SheetIndexOutOfRange: 10,
  InvalidSheetName: 11,
  IndexOutOfRange: 13,
  ParserUnexpectedToken: 1000,
  ParserUnterminatedString: 1001,
  ParserInvalidNumber: 1003,
  ParserInvalidReference: 1004,
  ParserInvalidSheetName: 1005,
  ParserMismatchedBrackets: 1006,
  ParserExcessiveNesting: 1007,
  ParserInvalidArrayLiteral: 1009,
  ParserInvalidStructRef: 1010,
  ParserBomNotSupported: 1013,
  ParserTooManyErrors: 1014,
  EvalPivotMissing: 2009,
  EvalPivotInvalid: 2010,
  FunctionOverflow: 3004,
  GraphScheduleFailed: 4003,
  GraphRecalcReentrant: 4005,
  IoFileNotFound: 5000,
  IoZipCorrupt: 5003,
  IoZipEncrypted: 5004,
  IoZipBomb: 5005,
  IoZipSlip: 5006,
  IoXmlParse: 5007,
  IoRelationshipBroken: 5010,
  IoContentTypeInvalid: 5011,
  IoSheetCorrupt: 5012,
  IoXlsbRecordCorrupt: 5014,
  IoWriteFailed: 5016,
  IoXlsbRecordTruncated: 5018,
  IoXlsbUnknownRecord: 5019,
  IoXlsbUnsupportedPtg: 5020,
  IoXlsbCorrupt: 5021,
  IoXlsbRetainedPartStale: 5022,
  IoImageUnsupported: 5023,
  IoDrawingUnparseable: 5024,
  IoChartUnparseable: 5025,
  IoChartInvalidReference: 5026,
  IoChartUnsupportedKind: 5027,
  IoFeatureNotWritable: 5028,
  SecurityResourceLimit: 6005,
  BindingInvalidHandle: 7000,
  BindingNullPointer: 7001,
  BindingUtf8EncodingError: 7002,
  BindingCallbackException: 7003,
  DataTableInvalid: 8005,
  AutoFilterInvalid: 8006,
});
// <status-codes:end>

/**
 * Merge a host-supplied metadata entry over the engine's structural
 * `getFunctionMetadata()` result.
 *
 * This is a pure, side-effect-free helper: it does not touch the engine.
 * The engine returns `signature` / `description` as
 * `undefined`; a host injects display metadata (see
 * `docs/function-metadata-schema.md`) and merges it here at display time.
 * The metadata is display-only and never affects formula parsing or
 * evaluation.
 *
 * Field precedence (first non-nullish wins):
 *   - signature: `entry.localized[locale].signature` ->
 *     `entry.signature` -> `base.signature`
 *   - description: `entry.localized[locale].description` ->
 *     `entry.description` -> `base.description`
 *   - localizedName: `entry.aliases[locale]` -> `base.name`
 *
 * @param {object} base A `FunctionMetadata`, as `getFunctionMetadata()` returns it.
 * @param {object|undefined} entry The provider's `functions[NAME]` entry, or
 *   `undefined`/`null` for none (signature/description stay `undefined`, and
 *   `localizedName` is `base.name`).
 * @param {string} locale A BCP-47 display locale tag (e.g. `"fr-FR"`),
 *   matching the keys in `aliases` / `localized`. Independent of the profile id
 *   passed to the engine locale calls.
 * @returns {object} The merged metadata (a new object).
 */
export function mergeFunctionMetadata(base, entry, locale) {
  if (entry === undefined || entry === null) {
    return { ...base, localizedName: base.name };
  }
  const localized = (entry.localized && entry.localized[locale]) || {};
  const signature = localized.signature ?? entry.signature ?? base.signature;
  const description = localized.description ?? entry.description ?? base.description;
  const aliasName = entry.aliases && entry.aliases[locale];
  const localizedName = aliasName ?? base.name;
  return { ...base, signature, description, localizedName };
}

/**
 * An Excel cell error such as `#DIV/0!`, as the native reads return it. `code` is an `ErrorCode`; `toString()`
 * spells it as `ErrorDisplayName` does.
 */
export class ExcelError {
  /** @param {number} code An `ErrorCode`. */
  constructor(code) {
    if (typeof code !== 'number') throw new TypeError('ExcelError code must be an ErrorCode');
    if (ErrorDisplayName[code] === undefined) throw new RangeError('ExcelError code must be an ErrorCode');
    this.code = code;
    Object.freeze(this);
  }

  toString() {
    return ErrorDisplayName[this.code];
  }
}

/**
 * The throw-or-return check of a picture id: a number that is an integer in `[0, 2^32)`. A non-number is a
 * `TypeError`, a NaN, an infinity, a fraction or an id of 2^32 and above a `RangeError`, a negative id an
 * `InvalidArgument` `FormulonError`; `-0` is 0.
 */
function checkedPictureId(where, path, id) {
  const label = path === '' ? where : `${where}${where.includes(' ') ? '.' : ' '}${path}`;
  return requireIndex(id, label, 'quantity') + 0;
}

/**
 * An in-cell picture as the native reads return it. `pictureId` is the workbook-scoped id of the picture;
 * `toString()` is `'[picture]'`.
 */
export class ExcelPicture {
  /** @param {number} pictureId A non-negative integer below 2^32. */
  constructor(pictureId) {
    this.pictureId = checkedPictureId('ExcelPicture', 'pictureId', pictureId);
    Object.freeze(this);
  }

  toString() {
    return '[picture]';
  }
}

/**
 * The key `value` has in the ordinal table `enumType`; `null` when no key has it.
 *
 * @param {object} enumType A frozen ordinal table such as `CfRuleType`.
 * @param {number} value The ordinal.
 * @returns {string | null}
 */
export function enumName(enumType, value) {
  if (!isObject(enumType)) throw new TypeError('Formulon.enumName enumType must be an object');
  for (const [key, ordinal] of Object.entries(enumType)) if (ordinal === value) return key;
  return null;
}

/**
 * Maps a `Value` to its native JS value: Blank to `null`, Number to a number, Bool to a boolean, Text to a
 * string, Error to an `ExcelError`, Picture to an `ExcelPicture` and an `ArrayValue` to its rows. A `RefValue`
 * or `LambdaValue`, which no read returns, and anything that is not a `Value` throw `TypeError`.
 *
 * @param {object} value A `Value`.
 * @returns {null | number | boolean | string | ExcelError | ExcelPicture | Array} The native value.
 */
export function toNative(value) {
  return nativeOfValue(requireValue(value, 'Formulon.toNative value'));
}

/** `toNative` of a value `requireValue` accepted. */
function nativeOfValue(value) {
  switch (value.kind) {
    case ValueKind.Blank:
      return null;
    case ValueKind.Array: {
      const { rows, cols, cells } = value;
      return Array.from({ length: rows }, (_, r) => cells.slice(r * cols, (r + 1) * cols).map(nativeOfValue));
    }
  }
  if (value.kind === ValueKind.Error) return new ExcelError(value.errorCode);
  if (value.kind === ValueKind.Picture) return new ExcelPicture(value.pictureId);
  return value[SCALAR_VALUE_FIELDS[value.kind][0]];
}

/**
 * `value` when it is a `Value` of a kind a read returns, its payload of the kind's type (an `ArrayValue` with
 * `rows * cols` such cells); otherwise a `TypeError` "`<label> must be a Value`".
 */
function requireValue(value, label) {
  if (!isObject(value)) throw new TypeError(`${label} must be a Value`);
  if (value.kind === ValueKind.Blank) return value;
  if (value.kind === ValueKind.Array) {
    const { rows, cols, cells } = value;
    if (!Number.isInteger(rows) || !Number.isInteger(cols) || !Array.isArray(cells) || cells.length !== rows * cols) {
      throw new TypeError(`${label} must be a Value`);
    }
    for (const [i, cell] of cells.entries()) requireValue(cell, `${label}.cells[${i}]`);
    return value;
  }
  const [field, type] = SCALAR_VALUE_FIELDS[value.kind] ?? [];
  if (field === undefined || typeof value[field] !== type) throw new TypeError(`${label} must be a Value`);
  return value;
}

/**
 * The error every host-side failure throws: an engine call that did not
 * complete, or a call on a disposed workbook. Failures are told apart by
 * `code`, a `StatusCode`; there are no subclasses. A formula that does not
 * parse carries where in `parseError`.
 *
 * `instanceof` holds only for the class of the package that threw, so code
 * handling errors from both packages tests `e.name === 'FormulonError'`.
 */
export class FormulonError extends Error {
  /**
   * @param {number} code A `StatusCode`.
   * @param {string} message What went wrong, in English.
   * @param {string} [context] Structured `key=value` detail; `''` when none.
   * @param {object} [parseError] `{code, start, end, line, column}` of a formula syntax error.
   */
  constructor(code, message, context = '', parseError = undefined) {
    super(message);
    this.name = 'FormulonError';
    this.code = code;
    this.context = context;
    this.parseError = parseError === undefined || parseError === null ? undefined : Object.freeze({ ...parseError });
  }

  toString() {
    return `FormulonError [${enumName(StatusCode, this.code) ?? this.code}]: ${this.message}`;
  }
}

/**
 * Member names of the frozen object `createFormulon()` resolves to, the same
 * on both packages.
 */
export const FORMULON_MEMBERS = Object.freeze([
  'Workbook',
  'FormulonError',
  'ExcelError',
  'ExcelPicture',
  'ValueKind',
  'StatusCode',
  'ParseErrorCode',
  'WorkbookFormat',
  'CellShift',
  'HostParamKind',
  'HostFunctionMode',
  'SpillCause',
  'PivotCellKind',
  'PivotCellExpansion',
  'PivotAxis',
  'PivotAggregation',
  'PivotShowAsBase',
  'PivotShowValuesAs',
  'PivotFilterKind',
  'PivotDatePeriod',
  'PivotCalendar',
  'PivotSortOrder',
  'PivotReportLayout',
  'CfMatchKind',
  'CfRuleType',
  'DatePeriod',
  'CfValueObjectType',
  'IconSetName',
  'ErrorCode',
  'ErrorDisplayName',
  'CalcMode',
  'CompatibilityVersion',
  'RefMode',
  'CollationStrength',
  'GeometryMode',
  'DisplayStatus',
  'SheetVisibility',
  'SheetKind',
  'LogLevel',
  'ExternalLinkKind',
  'FilterKind',
  'ComparisonOperator',
  'DynamicFilterType',
  'SortBy',
  'SortMethod',
  'DateTimeGrouping',
  'ValidationErrorStyle',
  'ValidationType',
  'ColorContext',
  'ImageFormat',
  'DrawingObjectKind',
  'ShapeTextVert',
  'ShapeTextAnchor',
  'ShapeTextAlign',
  'AnchorKind',
  'AnchorEditAs',
  'SlicerSortOrder',
  'SlicerCrossFilter',
  'SparklineType',
  'SparklineAxisType',
  'ChartPlotType',
  'ChartExtendedLayout',
  'ChartRole',
  'ChartGrouping',
  'BlanksAs',
  'PhoneticType',
  'PhoneticAlignment',
  'PageOrder',
  'PaperSize',
  'TableTotalsRowFunction',
  'TableStyleElementType',
  'ChartTickLabelPosition',
  'ChartDomain',
  'WidthPlatform',
  'ChartPointState',
  'ChartAxisKind',
  'ChartAxisCrosses',
  'ChartTitleKind',
  'ChartSeriesDirection',
  'ChartSourceKind',
  'ChartLegendPosition',
  'ChartLineDash',
  'ChartLineEndType',
  'ChartLineEndSize',
  'ChartMarkerSymbol',
  'ChartLabelPosition',
  'ColorResolution',
  'ThemeSource',
  'EffectiveStyleSource',
  'PageOrientation',
  'SheetViewMode',
  'ChartBarDirection',
  'ChartAxisPosition',
  'LocaleDateOrder',
  'CfDataBarDirection',
  'CfDataBarAxisPosition',
  'ColorKind',
  'HorizontalAlign',
  'VerticalAlign',
  'ReadingOrder',
  'UnderlineStyle',
  'FontVerticalAlign',
  'FontScheme',
  'FontFamily',
  'FillPattern',
  'GradientType',
  'BorderStyle',
  'FunctionAvailability',
  'PIVOT_VALUES_FIELD',
  'mergeFunctionMetadata',
  'toNative',
  'enumName',
  'evaluateFormula',
  'evaluateTypedFormula',
  'convertCivilToSerial',
  'convertSerialToCivil',
  'getVersion',
  'getFunctionMetadata',
  'listFunctionNames',
  'localizeFunctionName',
  'canonicalizeFunctionName',
  'localizeDefinedName',
  'canonicalizeDefinedName',
  'localizeFormula',
  'canonicalizeFormula',
  'getLocaleFacts',
  'listProfileIds',
  'compareText',
  'getCollationClasses',
  'getImageInfo',
  'setLogMinLevel',
  'setLogSink',
]);

// Members the engine runtime (Emscripten module or addon) provides; every
// other member comes from this module. The runtime's raw `Workbook` class is
// not one of them: `buildFormulon` wraps it with `makeFacade`.
const RUNTIME_MEMBERS = new Set([
  'getVersion',
  'setLogMinLevel',
  'getFunctionMetadata',
  'listFunctionNames',
  'localizeFunctionName',
  'canonicalizeFunctionName',
  'localizeDefinedName',
  'canonicalizeDefinedName',
  'getLocaleFacts',
  'listProfileIds',
  'compareText',
  'getImageInfo',
]);

const FORWARDED_OPTIONS = ['locateFile', 'print', 'printErr'];
const FORMULON_OPTION_KEYS = Object.freeze([...FORWARDED_OPTIONS, 'wasm']);

function dateSystem(options, where) {
  if (options === undefined || options === null) return false;
  const label = argLabel(where, 1);
  requireObject(options, label);
  return options.date1904 == null ? false : requireBoolean(options.date1904, `${label}.date1904`);
}

const CIVIL_FIELDS = Object.freeze(['year', 'month', 'day', 'hour', 'minute', 'second']);
const CIVIL_DATE_FIELDS = Object.freeze(['year', 'month', 'day']);

/** The tagged form of a raw `{rows, cols, cells}` result (`cells` as rows): a 1x1 result is its one value. */
function typedResult(result) {
  if (result.rows === 1 && result.cols === 1) return result.cells[0][0];
  return { kind: ValueKind.Array, rows: result.rows, cols: result.cols, cells: result.cells.flat() };
}

/** A string formula argument; anything else is a `TypeError` naming `label`. */
function formulaText(formula, label) {
  return requireString(formula, label);
}

const LOG_LEVELS = Object.freeze({
  debug: LogLevel.Debug,
  info: LogLevel.Info,
  warn: LogLevel.Warn,
  error: LogLevel.Error,
});
const RUNTIME_LOG_SETTINGS = new WeakMap();

/** The `LogEvent` a log line of the engine's JSON carries: `level` as its `LogLevel` ordinal. */
function logRecord(bytes) {
  const record = JSON.parse(new TextDecoder().decode(bytes));
  return { ...record, level: LOG_LEVELS[record.level] ?? record.level };
}

// Members built over a runtime function, keyed by member name: [the runtime function, the wrapper factory]. The
// civil-date wrappers default `date1904` and the time of day and refuse what the fields cannot represent; the
// engine judges the calendar. The evaluation wrappers fold the raw `{rows, cols, cells}` result. The formula-text
// wrappers always pass the optional options argument, which the runtime reads.
const RUNTIME_WRAPPERS = Object.freeze({
  canonicalizeFormula: [
    'canonicalizeFormula',
    (canonicalize) =>
      function canonicalizeFormula(formula, profileId, options) {
        return canonicalize(formula, profileId, options);
      },
  ],
  localizeFormula: [
    'localizeFormula',
    (localize) =>
      function localizeFormula(formula, profileId, options) {
        return localize(formula, profileId, options);
      },
  ],
  convertCivilToSerial: [
    'convertCivilToSerial',
    (convert) =>
      function convertCivilToSerial(date, options) {
        const where = 'Formulon.convertCivilToSerial';
        const civil = toCivil(date, where, argumentPath(where, 0));
        return convert(civil, dateSystem(options, where));
      },
  ],
  getCollationClasses: [
    'getCollationClasses',
    (classify) =>
      function getCollationClasses(values, strength, profileId) {
        const label = argLabel('Formulon.getCollationClasses', 0);
        requireArray(values, label);
        for (const [i, value] of values.entries()) requireValue(value, `${label}[${i}]`);
        return classify(values, strength, profileId);
      },
  ],
  getImageInfo: [
    'getImageInfo',
    (info) =>
      function getImageInfo(bytes) {
        return info(requireBytes(bytes, 'Formulon.getImageInfo', 'bytes'));
      },
  ],
  convertSerialToCivil: [
    'convertSerialToCivil',
    (convert) =>
      function convertSerialToCivil(serial, options) {
        const where = 'Formulon.convertSerialToCivil';
        const label = argLabel(where, 0);
        requireNumber(serial, label);
        if (!Number.isFinite(serial)) throw new RangeError(`${label} must be finite`);
        return convert(serial, dateSystem(options, where));
      },
  ],
  evaluateFormula: [
    'evaluateFormula',
    (evaluate) =>
      function evaluateFormula(formula) {
        return toNative(typedResult(evaluate(formulaText(formula, argLabel('Formulon.evaluateFormula', 0)))));
      },
  ],
  evaluateTypedFormula: [
    'evaluateFormula',
    (evaluate) =>
      function evaluateTypedFormula(formula) {
        return typedResult(evaluate(formulaText(formula, argLabel('Formulon.evaluateTypedFormula', 0))));
      },
  ],
  setLogMinLevel: [
    'setLogMinLevel',
    (setLevel, settings) =>
      function setLogMinLevel(level) {
        setLevel(level);
        settings.level = level;
      },
  ],
  setLogSink: [
    'setLogSink',
    (setSink, settings) =>
      function setLogSink(sink) {
        if (sink !== null && typeof sink !== 'function') {
          throw new TypeError(argumentMessage('Formulon.setLogSink', 'sink', 'must be a function'));
        }
        setSink(sink === null ? null : recordThrown((bytes) => sink(logRecord(bytes))));
        settings.sink = sink;
      },
  ],
});

/**
 * Builds the frozen `Formulon` object from an engine runtime.
 *
 * @param {object} runtime The Emscripten module or the native addon.
 * @param {object} shared This module's namespace object.
 * @param {FinalizationRegistry} [registry] Where each workbook registers its raw object; `dispose()`
 *   unregisters it and deletes the raw object, so only a runtime whose raw objects have `delete()` passes one.
 * @returns {object} The object `createFormulon()` resolves to.
 */
export function buildFormulon(runtime, shared, registry) {
  const formulon = {};
  let logSettings = RUNTIME_LOG_SETTINGS.get(runtime);
  if (logSettings === undefined) {
    const fallback = typeof runtime.printErr === 'function' ? runtime.printErr : console.error;
    logSettings = { level: LogLevel.Off, sink: null, fallback };
    RUNTIME_LOG_SETTINGS.set(runtime, logSettings);
  }
  for (const name of FORMULON_MEMBERS) {
    let value;
    if (name === 'Workbook') {
      value = runtime.Workbook === undefined ? undefined : makeFacade(runtime.Workbook, registry, runtime, logSettings);
    } else if (Object.hasOwn(RUNTIME_WRAPPERS, name)) {
      const [source, wrap] = RUNTIME_WRAPPERS[name];
      value = typeof runtime[source] === 'function' ? wrap(runtime[source], logSettings) : undefined;
    } else {
      value = RUNTIME_MEMBERS.has(name) ? runtime[name] : shared[name];
    }
    if (value === undefined) {
      throw new TypeError(`formulon: the engine runtime does not provide ${name}`);
    }
    formulon[name] = value;
  }
  installInputGuards(formulon, 'Formulon');
  installArityGuards(formulon, 'Formulon');
  installErrorLabels(formulon, 'Formulon', (name) => Object.hasOwn(METHOD_ARITY, `Formulon.${name}`));
  return Object.freeze(formulon);
}

function isBufferSource(value) {
  return ArrayBuffer.isView(value) || value instanceof ArrayBuffer;
}

/**
 * Refuses a `createFormulon` options bag the factory cannot take: not an object, a key outside `locateFile`,
 * `print`, `printErr` and `wasm`, a callback that is not a function, or a `wasm` that is not a `BufferSource` or
 * a `WebAssembly.Module`. `null` and `undefined` stand for no options, and a `null` value for an omitted key.
 *
 * @param {unknown} options What `createFormulon` was called with.
 */
export function checkFormulonOptions(options) {
  const where = 'createFormulon';
  if (options === undefined || options === null) return;
  if (!isObject(options)) throw new TypeError(argumentMessage(where, 'options', 'must be an object'));
  for (const [key, value] of Object.entries(options)) {
    if (!FORMULON_OPTION_KEYS.includes(key)) {
      throw new TypeError(argumentMessage(where, 'options', `has no field ${key}`));
    }
    if (value === undefined || value === null) continue;
    const path = `options.${key}`;
    if (key !== 'wasm') {
      if (typeof value !== 'function') throw new TypeError(argumentMessage(where, path, 'must be a function'));
    } else if (!(typeof WebAssembly === 'object' && value instanceof WebAssembly.Module)) {
      if (!isBufferSource(value)) {
        throw new TypeError(argumentMessage(where, path, 'must be a BufferSource or a WebAssembly.Module'));
      }
      if (value.byteLength === 0) throw new TypeError(argumentMessage(where, path, 'must not be empty'));
    }
  }
}

/**
 * The factory options `FormulonOptions.wasm` adds: a `BufferSource` as `wasmBinary`, a `WebAssembly.Module`
 * as an `instantiateWasm` that instantiates it, whose failure `fail` reports. `wasm` was checked by
 * `checkFormulonOptions`.
 */
function wasmOptions(wasm, fail) {
  if (wasm === undefined || wasm === null) return {};
  if (typeof WebAssembly === 'object' && wasm instanceof WebAssembly.Module) {
    return {
      instantiateWasm(imports, receive) {
        WebAssembly.instantiate(wasm, imports).then((instance) => receive(instance, wasm), fail);
        return {};
      },
    };
  }
  return { wasmBinary: wasm };
}

/**
 * Instantiates an Emscripten module factory and builds the `Formulon` object.
 * Only `locateFile`, `print`, `printErr` and `wasm` reach the factory.
 *
 * @param {Function} factory The Emscripten module factory.
 * @param {object} [options] `FormulonOptions`.
 * @param {object} shared This module's namespace object.
 * @param {FinalizationRegistry} [registry] See `buildFormulon`.
 * @returns {Promise<object>} The `Formulon` object.
 */
export async function loadFormulon(factory, options, shared, registry) {
  checkFormulonOptions(options);
  const moduleOptions = { FormulonError };
  // The glue awaits `instantiateWasm` without a rejection path, so a failed instantiation settles here.
  let fail;
  const failed = new Promise((_resolve, reject) => {
    fail = reject;
  });
  if (options !== undefined && options !== null) {
    for (const key of FORWARDED_OPTIONS) {
      if (options[key] !== undefined && options[key] !== null) {
        moduleOptions[key] = key === 'locateFile' ? options[key] : recordThrown(options[key]);
      }
    }
    Object.assign(moduleOptions, wasmOptions(options.wasm, fail));
  }
  const module = await Promise.race([factory(moduleOptions), failed]);
  return buildFormulon(module, shared, registry);
}

// <facade-tables>
const WORKBOOK_METHODS = Object.freeze([
  '[Symbol.iterator]',
  'activeSheet',
  'addHostFunction',
  'addPerson',
  'addPivotCache',
  'addSheet',
  'applyTheme',
  'clearHostFunctions',
  'copySheet',
  'dispose',
  'disposed',
  'formatReference',
  'formatValue',
  'getCalcMode',
  'getCalcOnSave',
  'getCellPicture',
  'getCellStyle',
  'getCompatibilityVersion',
  'getDate1904',
  'getDefaultFont',
  'getDefinedName',
  'getDiagnostics',
  'getFullPrecision',
  'getHostFunction',
  'getIterative',
  'getLocation',
  'getMemoryUsage',
  'getPerson',
  'getPinnedNow',
  'getProfileId',
  'getRefMode',
  'getTableStyle',
  'getTableStyleDefaults',
  'getThemeColors',
  'getThemeFonts',
  'getThemeScriptFont',
  'getWorkbookProtection',
  'hasDirtyCells',
  'hasPendingHostCalls',
  'hasSheet',
  'listCellStyles',
  'listDefinedNames',
  'listExternalLinks',
  'listHostFunctions',
  'listPeople',
  'listPivotCaches',
  'listSheets',
  'listTableStyles',
  'listThemeScriptFonts',
  'ooxml',
  'parseReference',
  'pivotCache',
  'recalc',
  'recalcDataTables',
  'recalcFull',
  'recalcFullParallel',
  'recalcParallel',
  'removeCellStyle',
  'removeDefinedName',
  'removeHostFunction',
  'removePerson',
  'removePivotCache',
  'removeSheet',
  'removeTableStyle',
  'resetTheme',
  'resolveColor',
  'resolveDefinedNameKey',
  'save',
  'saveTheme',
  'saveWithDiagnostics',
  'setActiveSheet',
  'setCalcMode',
  'setCalcOnSave',
  'setCellStyle',
  'setCompatibilityVersion',
  'setDate1904',
  'setDefaultFont',
  'setDefinedName',
  'setFullPrecision',
  'setHostResultListener',
  'setIterativeProgress',
  'setLocation',
  'setPinnedNow',
  'setProfileId',
  'setRefMode',
  'setTableStyle',
  'setThemeColors',
  'setThemeFonts',
  'setThemeScriptFont',
  'setWorkbookProtection',
  'sheet',
  'sheetCount',
  'table',
  'updateIterative',
  'updateTableStyleDefaults',
]);
const SHEET_METHODS = Object.freeze([
  'addCfRule',
  'addChart',
  'addDataTable',
  'addMerge',
  'addPicture',
  'addPivot',
  'addProtectedRange',
  'addShape',
  'addSlicer',
  'addSparklineGroup',
  'addTable',
  'addThreadedComment',
  'addValidation',
  'applyAutoFilter',
  'chart',
  'clearAutoFilterCriteria',
  'clearBreaks',
  'clearCfRules',
  'clearHyperlinks',
  'clearMerges',
  'clearValidations',
  'convertColumnCharsToPt',
  'convertColumnPtToChars',
  'deleteCells',
  'deleteColumns',
  'deleteRows',
  'drawing',
  'evaluateAutoFilter',
  'evaluateCfFormula',
  'evaluateCfRange',
  'evaluateFormula',
  'evaluateFormulaArray',
  'evaluateTypedFormula',
  'evaluateTypedFormulaArray',
  'getArrayFormula',
  'getAutoFilter',
  'getCellFormat',
  'getCellPhonetic',
  'getCellPhoneticProperties',
  'getCellPhoneticRuns',
  'getCellPicture',
  'getCellRectPt',
  'getCellShowPhonetic',
  'getCellsInRange',
  'getCfRule',
  'getChart',
  'getChartsheetProtection',
  'getColumnWidthPt',
  'getComment',
  'getCommentVisible',
  'getDataTable',
  'getDate',
  'getDependents',
  'getDisplayText',
  'getFormatDefaults',
  'getFormula',
  'getFormulaR1C1',
  'getHeaderFooter',
  'getHyperlink',
  'getInvalidCells',
  'getLambdaText',
  'getMergesInRange',
  'getPageMargins',
  'getPageSetup',
  'getPagination',
  'getPrecedents',
  'getPrintArea',
  'getPrintOptions',
  'getPrintTitles',
  'getProtectedRange',
  'getRowHeightPt',
  'getSelection',
  'getSheetProtection',
  'getSparklineGroup',
  'getSpill',
  'getTabColor',
  'getThreadedComment',
  'getTypedValue',
  'getTypedValues',
  'getUsedRange',
  'getValidation',
  'getValue',
  'getValues',
  'getView',
  'getVisibility',
  'getWidthModel',
  'insertCells',
  'insertColumns',
  'insertHyperlinkAt',
  'insertRows',
  'isCellStale',
  'iterRows',
  'kind',
  'listCells',
  'listCfRules',
  'listCharts',
  'listCircularReferences',
  'listColumnBreaks',
  'listColumnOverrides',
  'listComments',
  'listDrawings',
  'listHyperlinks',
  'listMerges',
  'listPictures',
  'listPivots',
  'listProtectedRanges',
  'listRowBreaks',
  'listRowOverrides',
  'listShapes',
  'listShowPhoneticCells',
  'listSlicers',
  'listSparklineGroups',
  'listTables',
  'listThreadedComments',
  'listValidations',
  'picture',
  'pivot',
  'recalcViewport',
  'removeCfRule',
  'removeDataTable',
  'removeDrawing',
  'removeHyperlink',
  'removeHyperlinkAt',
  'removeMerge',
  'removePivot',
  'removeProtectedRange',
  'removeSparklineGroup',
  'removeTable',
  'removeThreadedComment',
  'removeValidation',
  'resetColumnWidth',
  'resetRowHeight',
  'restoreDrawing',
  'setArrayFormula',
  'setAutoFilter',
  'setBlank',
  'setBool',
  'setCellPhonetic',
  'setCellPhoneticProperties',
  'setCellPhoneticRuns',
  'setCellPicture',
  'setCellShowPhonetic',
  'setCfRulePriority',
  'setChartsheetProtection',
  'setColumnBreak',
  'setColumnCollapsed',
  'setColumnHidden',
  'setColumnOutline',
  'setColumnWidth',
  'setComment',
  'setCommentVisible',
  'setError',
  'setFormula',
  'setHyperlink',
  'setNumber',
  'setPrintArea',
  'setPrintTitles',
  'setRowAutoHeight',
  'setRowBreak',
  'setRowCollapsed',
  'setRowHeight',
  'setRowHidden',
  'setRowOutline',
  'setSelection',
  'setSheetProtection',
  'setTabColor',
  'setText',
  'setValue',
  'setValues',
  'setVisibility',
  'shape',
  'slicer',
  'table',
  'updateCellFormat',
  'updateCfRule',
  'updateFormatDefaults',
  'updateHeaderFooter',
  'updatePageMargins',
  'updatePageSetup',
  'updatePrintOptions',
  'updateProtectedRange',
  'updateSheetProtection',
  'updateSparklineGroup',
  'updateThreadedComment',
  'updateValidation',
  'updateView',
  'validateValue',
]);
const OOXML_WORKBOOK_METHODS = Object.freeze([
  'addBorder',
  'addCellStyleXf',
  'addCellXf',
  'addDxf',
  'addFill',
  'addFont',
  'addNumberFormat',
  'getBorder',
  'getCellStyleXf',
  'getCellXf',
  'getDxf',
  'getFill',
  'getFont',
  'getNumberFormat',
  'hasPassthrough',
  'listBorders',
  'listCellStyleXfs',
  'listCellXfs',
  'listDxfs',
  'listFills',
  'listFonts',
  'listNumberFormats',
  'listPassthroughs',
  'setBorder',
  'setCellStyleXf',
  'setCellXf',
  'setDxf',
  'setFill',
  'setFont',
]);
const OOXML_SHEET_METHODS = Object.freeze([
  'getAutoFilterXml',
  'getCellXfIndex',
  'getColumnXfIndex',
  'getEffectiveStyle',
  'getHeaderFooterXml',
  'getPageMarginsXml',
  'getPageSetupXml',
  'getPrintOptionsXml',
  'getRangeXfBases',
  'getRangeXfBasesExcluding',
  'getRowXfIndex',
  'getSheetPrXml',
  'listCellXfIndices',
  'remapRangeXfs',
  'resetCellXfIndex',
  'resetColumnXfIndex',
  'resetRowXfIndex',
  'restoreRangeXfs',
  'setAutoFilterXml',
  'setCellXfIndex',
  'setColumnXfIndex',
  'setHeaderFooterXml',
  'setPageMarginsXml',
  'setPageSetupXml',
  'setPrintOptionsXml',
  'setRangeXfIndex',
  'setRowXfIndex',
  'setSheetPrXml',
  'snapshotRangeXfs',
]);
const SHEET_STRUCTURE_OPS = Object.freeze([
  'Pivot.showDetails',
  'Sheet.move',
  'Sheet.rename',
  'Workbook.addSheet',
  'Workbook.copySheet',
  'Workbook.removeSheet',
]);
const LIST_FAMILIES = Object.freeze({
  'Pivot.listDataFields': ['getPivotDataFieldCount', 'getPivotDataField'],
  'Pivot.listFieldItems': ['getPivotFieldItemCount', 'getPivotFieldItem'],
  'Pivot.listFields': ['getPivotFieldCount', 'getPivotField'],
  'Pivot.listFilters': ['getPivotFilterCount', 'getPivotFilter'],
  'PivotCache.listCalculatedItems': ['getPivotCacheCalculatedItemCount', 'getPivotCacheCalculatedItem'],
  'Sheet.listCfRules': ['getCfRuleCount', 'getCfRule'],
  'Sheet.listProtectedRanges': ['getProtectedRangeCount', 'getProtectedRange'],
  'Sheet.listSparklineGroups': ['getSparklineGroupCount', 'getSparklineGroup'],
  'Sheet.listValidations': ['getValidationCount', 'getValidation'],
  'Workbook.listExternalLinks': ['getExternalLinkCount', 'getExternalLink'],
  'WorkbookOoxml.listBorders': ['getBorderCount', 'getBorder'],
  'WorkbookOoxml.listCellStyleXfs': ['getCellStyleXfCount', 'getCellStyleXf'],
  'WorkbookOoxml.listCellXfs': ['getCellXfCount', 'getCellXf'],
  'WorkbookOoxml.listDxfs': ['getDxfCount', 'getDxf'],
  'WorkbookOoxml.listFills': ['getFillCount', 'getFill'],
  'WorkbookOoxml.listFonts': ['getFontCount', 'getFont'],
});
const HANDWRITTEN = Object.freeze([
  '[Symbol.iterator]',
  'activeSheet',
  'addCfRule',
  'addDataTable',
  'addPicture',
  'addSheet',
  'chart',
  'copySheet',
  'drawing',
  'evaluateFormula',
  'evaluateTypedFormula',
  'evaluateTypedFormulaArray',
  'formatReference',
  'getCellFormat',
  'getCellPhoneticRuns',
  'getCellsInRange',
  'getChart',
  'getColumnXfIndex',
  'getDate',
  'getDefaultFont',
  'getFormula',
  'getInvalidCells',
  'getRangeXfBasesExcluding',
  'getRowXfIndex',
  'getThemeColors',
  'getThemeFonts',
  'getTypedValue',
  'getTypedValues',
  'getUsedRange',
  'getValues',
  'hasSheet',
  'insertHyperlinkAt',
  'iterRows',
  'kind',
  'listCells',
  'listCharts',
  'listDrawings',
  'listPictures',
  'listPivotCaches',
  'listPivots',
  'listShapes',
  'listSheets',
  'listSlicers',
  'listTables',
  'listThreadedComments',
  'picture',
  'pivot',
  'pivotCache',
  'remapRangeXfs',
  'removeDrawing',
  'removeSheet',
  'setActiveSheet',
  'setArrayFormula',
  'setCellPicture',
  'setComment',
  'setFormula',
  'setHostResultListener',
  'setHyperlink',
  'setPinnedNow',
  'setThemeColors',
  'setThemeScriptFont',
  'setValue',
  'setValues',
  'shape',
  'slicer',
  'table',
  'updateCellFormat',
  'updateCfRule',
  'updateProtectedRange',
  'updateSparklineGroup',
  'updateThreadedComment',
  'updateValidation',
  'updateView',
]);
const HANDLE_FORWARDERS = Object.freeze({
  'Chart.addSeries': 'addChartSeries',
  'Chart.getData': 'getChartData',
  'Chart.getPreview': 'getChartPreview',
  'Chart.getProperties': 'getChartProperties',
  'Chart.removeSeries': 'removeChartSeries',
  'Chart.setFilter': 'setChartFilter',
  'Chart.setLegend': 'setChartLegend',
  'Chart.setPoint': null,
  'Chart.setSource': null,
  'Chart.setTitle': 'setChartTitle',
  'Chart.setType': 'setChartType',
  'Chart.setZOrder': 'setDrawingZOrder',
  'Chart.snapshot': 'snapshotDrawing',
  'Chart.updateAxis': 'updateChartAxis',
  'Chart.updateDisplay': 'updateChartDisplay',
  'Chart.updateLegend': 'updateChartLegend',
  'Chart.updatePlot': 'updateChartPlot',
  'Chart.updatePoint': 'updateChartPoint',
  'Chart.updateSeries': 'updateChartSeries',
  'Drawing.getDrawingProperties': 'getDrawingObject',
  'Drawing.update': null,
  'Picture.getProperties': 'getPicture',
  'Picture.setZOrder': 'setDrawingZOrder',
  'Picture.snapshot': 'snapshotDrawing',
  'Picture.update': null,
  'Pivot.addDataField': 'addPivotDataField',
  'Pivot.addFieldItem': 'addPivotFieldItem',
  'Pivot.addFilter': 'addPivotFilter',
  'Pivot.cache': 'getPivotCacheId',
  'Pivot.clearDataFields': 'clearPivotDataFields',
  'Pivot.clearFieldItems': 'clearPivotFieldItems',
  'Pivot.clearFields': 'clearPivotFields',
  'Pivot.clearFilters': 'clearPivotFilters',
  'Pivot.getColumnFieldOrder': 'getPivotColumnFieldOrder',
  'Pivot.getDataField': 'getPivotDataField',
  'Pivot.getDataFieldDefaultName': 'getPivotDataFieldDefaultName',
  'Pivot.getField': 'getPivotField',
  'Pivot.getFieldDateGroup': null,
  'Pivot.getFieldItem': 'getPivotFieldItem',
  'Pivot.getFieldNumericGroup': 'getPivotFieldNumericGroup',
  'Pivot.getFilter': 'getPivotFilter',
  'Pivot.getGrandTotals': 'getPivotGrandTotals',
  'Pivot.getLayout': 'getPivotLayout',
  'Pivot.getOptions': 'getPivotOptions',
  'Pivot.getPageFieldOrder': 'getPivotPageFieldOrder',
  'Pivot.getProperties': null,
  'Pivot.getReportLayout': 'getPivotReportLayout',
  'Pivot.getRowFieldOrder': 'getPivotRowFieldOrder',
  'Pivot.getSpill': 'getPivotSpill',
  'Pivot.getStyleOptions': 'getPivotStyleOptions',
  'Pivot.isProjectionPending': 'isPivotProjectionPending',
  'Pivot.listDataFields': null,
  'Pivot.listFieldItems': null,
  'Pivot.listFields': null,
  'Pivot.listFilters': null,
  'Pivot.project': 'projectPivot',
  'Pivot.removeFilter': 'removePivotFilter',
  'Pivot.rename': 'renamePivot',
  'Pivot.setAnchor': 'setPivotAnchor',
  'Pivot.setColumnFieldOrder': 'setPivotColumnFieldOrder',
  'Pivot.setDataField': 'setPivotDataField',
  'Pivot.setFieldAxis': 'setPivotFieldAxis',
  'Pivot.setFieldDateGroup': null,
  'Pivot.setFieldNumericGroup': null,
  'Pivot.setFieldSubtotalFunctions': 'setPivotFieldSubtotalFunctions',
  'Pivot.setPageFieldOrder': 'setPivotPageFieldOrder',
  'Pivot.setReportLayout': 'setPivotReportLayout',
  'Pivot.setRowFieldOrder': 'setPivotRowFieldOrder',
  'Pivot.showDetails': null,
  'Pivot.updateField': null,
  'Pivot.updateFieldItem': null,
  'Pivot.updateGrandTotals': null,
  'Pivot.updateOptions': 'updatePivotOptions',
  'Pivot.updateStyleOptions': 'updatePivotStyleOptions',
  'PivotCache.addCalculatedField': 'addPivotCacheCalculatedField',
  'PivotCache.addCalculatedItem': 'addPivotCacheCalculatedItem',
  'PivotCache.addField': 'addPivotCacheField',
  'PivotCache.addFieldSharedItem': null,
  'PivotCache.addRecord': 'addPivotCacheRecord',
  'PivotCache.clearFieldSharedItems': 'clearPivotCacheFieldSharedItems',
  'PivotCache.clearFields': 'clearPivotCacheFields',
  'PivotCache.clearRecords': 'clearPivotCacheRecords',
  'PivotCache.getOptions': 'getPivotCacheOptions',
  'PivotCache.getRecordCount': 'getPivotCacheRecordCount',
  'PivotCache.getRecordValue': 'getPivotCacheRecordValue',
  'PivotCache.getWorksheetSource': 'getPivotCacheWorksheetSource',
  'PivotCache.getWorksheetSourceRange': 'getPivotCacheWorksheetSourceRange',
  'PivotCache.listCalculatedItems': null,
  'PivotCache.listFieldSharedItems': null,
  'PivotCache.listFields': null,
  'PivotCache.moveCalculatedItem': 'movePivotCacheCalculatedItem',
  'PivotCache.refresh': 'refreshPivotCache',
  'PivotCache.removeCalculatedField': 'removePivotCacheCalculatedField',
  'PivotCache.removeCalculatedItem': 'removePivotCacheCalculatedItem',
  'PivotCache.setCalculatedFieldFormula': 'setPivotCacheCalculatedFieldFormula',
  'PivotCache.setCalculatedItemFormula': 'setPivotCacheCalculatedItemFormula',
  'PivotCache.setRecordValue': null,
  'PivotCache.setWorksheetSource': null,
  'PivotCache.updateOptions': 'updatePivotCacheOptions',
  'Shape.getEffectiveStyle': 'getShapeEffectiveStyle',
  'Shape.getProperties': 'getShape',
  'Shape.setZOrder': 'setDrawingZOrder',
  'Shape.snapshot': 'snapshotDrawing',
  'Shape.update': null,
  'Sheet.move': null,
  'Sheet.rename': null,
  'Slicer.getProperties': 'getSlicer',
  'Slicer.setZOrder': 'setDrawingZOrder',
  'Slicer.update': null,
  'Table.applyAutoFilter': 'applyTableAutoFilter',
  'Table.clearAutoFilterCriteria': 'clearTableAutoFilterCriteria',
  'Table.evaluateAutoFilter': 'evaluateTableAutoFilter',
  'Table.getAutoFilter': 'getTableAutoFilter',
  'Table.getProperties': 'getTable',
  'Table.getStyleOptions': 'getTableStyleOptions',
  'Table.insertColumns': null,
  'Table.insertRows': null,
  'Table.rename': null,
  'Table.renameColumn': 'renameTableColumn',
  'Table.setAutoFilter': 'setTableAutoFilter',
  'Table.update': null,
  'Table.updateStyleOptions': 'updateTableStyleOptions',
});
const HANDLE_PROPERTIES = Object.freeze({
  'Pivot.name': 'getPivotName',
});
const CELL_ARGS = Object.freeze({
  'Pivot.showDetails': [[0, 1]],
  'Sheet.evaluateCfFormula': [
    [0, 1],
    [2, 3],
  ],
  'Sheet.evaluateFormula': [[0, 1]],
  'Sheet.evaluateFormulaArray': [[0, 1]],
  'Sheet.evaluateTypedFormula': [[0, 1]],
  'Sheet.evaluateTypedFormulaArray': [[0, 1]],
  'Sheet.getArrayFormula': [[0, 1]],
  'Sheet.getCellFormat': [[0, 1]],
  'Sheet.getCellPhonetic': [[0, 1]],
  'Sheet.getCellPhoneticProperties': [[0, 1]],
  'Sheet.getCellPhoneticRuns': [[0, 1]],
  'Sheet.getCellPicture': [[0, 1]],
  'Sheet.getCellShowPhonetic': [[0, 1]],
  'Sheet.getComment': [[0, 1]],
  'Sheet.getCommentVisible': [[0, 1]],
  'Sheet.getDataTable': [[0, 1]],
  'Sheet.getDate': [[0, 1]],
  'Sheet.getDependents': [[0, 1]],
  'Sheet.getDisplayText': [[0, 1]],
  'Sheet.getFormula': [[0, 1]],
  'Sheet.getFormulaR1C1': [[0, 1]],
  'Sheet.getHyperlink': [[0, 1]],
  'Sheet.getLambdaText': [[0, 1]],
  'Sheet.getPrecedents': [[0, 1]],
  'Sheet.getSpill': [[0, 1]],
  'Sheet.getTypedValue': [[0, 1]],
  'Sheet.getValue': [[0, 1]],
  'Sheet.isCellStale': [[0, 1]],
  'Sheet.removeDataTable': [[0, 1]],
  'Sheet.setBlank': [[0, 1]],
  'Sheet.setBool': [[0, 1]],
  'Sheet.setCellPhonetic': [[0, 1]],
  'Sheet.setCellPhoneticProperties': [[0, 1]],
  'Sheet.setCellPhoneticRuns': [[0, 1]],
  'Sheet.setCellPicture': [[0, 1]],
  'Sheet.setCellShowPhonetic': [[0, 1]],
  'Sheet.setComment': [[0, 1]],
  'Sheet.setCommentVisible': [[0, 1]],
  'Sheet.setError': [[0, 1]],
  'Sheet.setFormula': [[0, 1]],
  'Sheet.setNumber': [[0, 1]],
  'Sheet.setText': [[0, 1]],
  'Sheet.setValue': [[0, 1]],
  'Sheet.setValues': [[0, 1]],
  'Sheet.validateValue': [[0, 1]],
  'SheetOoxml.getCellXfIndex': [[0, 1]],
  'SheetOoxml.getEffectiveStyle': [[0, 1]],
  'SheetOoxml.resetCellXfIndex': [[0, 1]],
  'SheetOoxml.setCellXfIndex': [[0, 1]],
});
const RECT_ARGS = Object.freeze({
  'Sheet.addMerge': [0],
  'Sheet.deleteCells': [0],
  'Sheet.evaluateCfRange': [0],
  'Sheet.getCellRectPt': [0],
  'Sheet.getCellsInRange': [0],
  'Sheet.getMergesInRange': [0],
  'Sheet.getTypedValues': [0],
  'Sheet.getValues': [0],
  'Sheet.insertCells': [0],
  'Sheet.iterRows': [0],
  'Sheet.listCells': [0],
  'Sheet.listShowPhoneticCells': [0],
  'Sheet.recalcViewport': [0],
  'Sheet.removeHyperlink': [0],
  'Sheet.removeMerge': [0],
  'Sheet.setPrintArea': [0],
  'Sheet.updateCellFormat': [0],
  'SheetOoxml.getRangeXfBases': [0],
  'SheetOoxml.getRangeXfBasesExcluding': [0],
  'SheetOoxml.listCellXfIndices': [0],
  'SheetOoxml.remapRangeXfs': [0],
  'SheetOoxml.setRangeXfIndex': [0],
  'SheetOoxml.snapshotRangeXfs': [0],
  'Workbook.formatReference': [0],
});
const SPAN_ARGS = Object.freeze({
  'Sheet.deleteColumns': [[0, 'col', 'span']],
  'Sheet.deleteRows': [[0, 'row', 'span']],
  'Sheet.getColumnWidthPt': [[0, 'col', 'single']],
  'Sheet.getRowHeightPt': [[0, 'row', 'single']],
  'Sheet.insertColumns': [[0, 'col', 'span']],
  'Sheet.insertRows': [[0, 'row', 'span']],
  'Sheet.resetColumnWidth': [[0, 'col', 'span']],
  'Sheet.resetRowHeight': [[0, 'row', 'span']],
  'Sheet.setColumnCollapsed': [[0, 'col', 'span']],
  'Sheet.setColumnHidden': [[0, 'col', 'span']],
  'Sheet.setColumnOutline': [[0, 'col', 'span']],
  'Sheet.setColumnWidth': [[0, 'col', 'span']],
  'Sheet.setRowAutoHeight': [[0, 'row', 'span']],
  'Sheet.setRowCollapsed': [[0, 'row', 'span']],
  'Sheet.setRowHeight': [[0, 'row', 'span']],
  'Sheet.setRowHidden': [[0, 'row', 'span']],
  'Sheet.setRowOutline': [[0, 'row', 'span']],
  'SheetOoxml.getColumnXfIndex': [[0, 'col', 'single']],
  'SheetOoxml.getRowXfIndex': [[0, 'row', 'single']],
  'SheetOoxml.resetColumnXfIndex': [[0, 'col', 'span']],
  'SheetOoxml.resetRowXfIndex': [[0, 'row', 'span']],
  'SheetOoxml.setColumnXfIndex': [[0, 'col', 'span']],
  'SheetOoxml.setRowXfIndex': [[0, 'row', 'span']],
});
const REF_ARGS = Object.freeze({
  'Sheet.getCfRule': [0, 'cfRule'],
  'Sheet.getProtectedRange': [0, 'protectedRange'],
  'Sheet.getSparklineGroup': [0, 'sparklineGroup'],
  'Sheet.getValidation': [0, 'validation'],
  'Sheet.pivot': [0, 'pivot'],
  'Sheet.removeCfRule': [0, 'cfRule'],
  'Sheet.removePivot': [0, 'pivot'],
  'Sheet.removeProtectedRange': [0, 'protectedRange'],
  'Sheet.removeSparklineGroup': [0, 'sparklineGroup'],
  'Sheet.removeTable': [0, 'table'],
  'Sheet.removeValidation': [0, 'validation'],
  'Sheet.setCfRulePriority': [0, 'cfRule'],
  'Sheet.table': [0, 'table'],
  'Sheet.updateCfRule': [0, 'cfRule'],
  'Sheet.updateProtectedRange': [0, 'protectedRange'],
  'Sheet.updateSparklineGroup': [0, 'sparklineGroup'],
  'Sheet.updateValidation': [0, 'validation'],
  'Workbook.pivotCache': [0, 'pivotCache'],
  'Workbook.removePivotCache': [0, 'pivotCache'],
});
const PATCH_KEYS = Object.freeze({
  'Chart.updateAxis': [
    1,
    [
      'crossAxis',
      'crosses',
      'crossesAt',
      'id',
      'kind',
      'logBase',
      'majorGridlines',
      'majorUnit',
      'max',
      'min',
      'minorGridlines',
      'minorUnit',
      'numberFormat',
      'position',
      'reversed',
      'sourceLinked',
      'tickLabelPosition',
      'title',
      'visible',
    ],
  ],
  'Chart.updateDisplay': [
    0,
    [
      'autoTitleDeleted',
      'axes',
      'blanksAs',
      'chartArea',
      'filter',
      'isExtended',
      'isPivotChart',
      'legend',
      'naAsBlank',
      'objectId',
      'onChartsheet',
      'plotArea',
      'plotVisibleOnly',
      'plots',
      'source',
      'style',
      'title',
    ],
  ],
  'Chart.updateLegend': [0, ['hiddenEntries', 'overlay', 'position']],
  'Chart.updatePlot': [
    1,
    [
      'axisIds',
      'barDirection',
      'extendedLayout',
      'firstSliceAngleDeg',
      'gapWidthPct',
      'grouping',
      'holeSizePct',
      'overlapPct',
      'series',
      'type',
      'varyColors',
    ],
  ],
  'Chart.updatePoint': [3, ['fill', 'index', 'line', 'marker']],
  'Chart.updateSeries': [
    2,
    [
      'categories',
      'fill',
      'filtered',
      'labels',
      'line',
      'marker',
      'name',
      'order',
      'points',
      'seriesId',
      'size',
      'smooth',
      'values',
      'x',
      'y',
    ],
  ],
  'Drawing.update': [0, ['anchor', 'description', 'hidden', 'kind', 'name', 'objectId']],
  'Picture.update': [
    0,
    [
      'anchor',
      'bytes',
      'description',
      'flipH',
      'flipV',
      'format',
      'heightPx',
      'hidden',
      'kind',
      'name',
      'objectId',
      'rotationDeg',
      'widthPx',
    ],
  ],
  'Pivot.updateField': [
    1,
    [
      'axis',
      'cacheFieldIndex',
      'customName',
      'defaultSubtotal',
      'fillDownLabels',
      'groupBaseIndex',
      'insertBlankRow',
      'numberFormat',
      'showAll',
      'showDetail',
      'sortByField',
      'sortOrder',
      'sourceName',
      'subtotalFunctions',
      'subtotalTop',
    ],
  ],
  'Pivot.updateFieldItem': [2, ['cacheIndex', 'caption', 'name', 'showDetail', 'visible']],
  'Pivot.updateGrandTotals': [0, ['columns', 'rows']],
  'Pivot.updateOptions': [
    0,
    [
      'altText',
      'altTextSummary',
      'autoFormatting',
      'customListSort',
      'enableDrill',
      'errorCaption',
      'fieldPrintTitles',
      'grandTotalCaption',
      'gridDropZones',
      'indent',
      'itemPrintTitles',
      'mergeItem',
      'missingCaption',
      'multipleFieldFilters',
      'pageOverThenDown',
      'pageWrap',
      'preserveFormatting',
      'printDrill',
      'showDataDropDown',
      'showDataTips',
      'showDrill',
      'showEmptyColumn',
      'showEmptyRow',
      'showError',
      'showHeaders',
      'showMissing',
    ],
  ],
  'Pivot.updateStyleOptions': [
    0,
    ['showColumnHeaders', 'showColumnStripes', 'showLastColumn', 'showRowHeaders', 'showRowStripes', 'styleName'],
  ],
  'PivotCache.updateOptions': [0, ['missingItemsLimit', 'refreshOnLoad', 'saveData']],
  'Shape.update': [
    0,
    [
      'adjustValues',
      'anchor',
      'description',
      'endConnection',
      'fill',
      'flipH',
      'flipV',
      'fontColor',
      'fontSizePt',
      'hidden',
      'kind',
      'line',
      'name',
      'objectId',
      'presetGeometry',
      'rotationDeg',
      'startConnection',
      'text',
      'textAlign',
      'textAnchor',
      'textBox',
      'textInsetBottomPt',
      'textInsetLeftPt',
      'textInsetRightPt',
      'textInsetTopPt',
      'textVert',
    ],
  ],
  'Sheet.updateCellFormat': [1, ['alignment', 'border', 'fill', 'font', 'numberFormat', 'protection', 'source']],
  'Sheet.updateCfRule': [
    1,
    [
      'aboveAverage',
      'bottom',
      'colorScale',
      'dataBar',
      'dxfIndex',
      'equalAverage',
      'formula1',
      'formula2',
      'iconSet',
      'id',
      'operator',
      'percent',
      'priority',
      'ranges',
      'rank',
      'stdDev',
      'stopIfTrue',
      'text',
      'timePeriod',
      'type',
    ],
  ],
  'Sheet.updateFormatDefaults': [
    0,
    [
      'baseColumnWidthChars',
      'customHeight',
      'defaultColumnWidthChars',
      'defaultRowHeightPt',
      'effectiveDefaultColumnWidthChars',
      'effectiveDefaultRowHeightPt',
      'effectiveVisibleRowHeightPt',
      'zeroHeight',
    ],
  ],
  'Sheet.updateHeaderFooter': [
    0,
    [
      'alignWithMargins',
      'alignWithMarginsStated',
      'differentFirst',
      'differentFirstStated',
      'differentOddEven',
      'differentOddEvenStated',
      'evenFooter',
      'evenHeader',
      'firstFooter',
      'firstHeader',
      'oddFooter',
      'oddHeader',
      'scaleWithDoc',
      'scaleWithDocStated',
    ],
  ],
  'Sheet.updatePageMargins': [
    0,
    [
      'bottomIn',
      'bottomInStated',
      'footerIn',
      'footerInStated',
      'headerIn',
      'headerInStated',
      'leftIn',
      'leftInStated',
      'rightIn',
      'rightInStated',
      'topIn',
      'topInStated',
    ],
  ],
  'Sheet.updatePageSetup': [
    0,
    [
      'fitToHeight',
      'fitToHeightStated',
      'fitToPage',
      'fitToPageStated',
      'fitToWidth',
      'fitToWidthStated',
      'orientation',
      'paperSize',
      'paperSizeStated',
      'scalePct',
      'scalePctStated',
    ],
  ],
  'Sheet.updatePrintOptions': [
    0,
    [
      'gridLines',
      'gridLinesStated',
      'headings',
      'headingsStated',
      'horizontalCentered',
      'horizontalCenteredStated',
      'verticalCentered',
      'verticalCenteredStated',
    ],
  ],
  'Sheet.updateProtectedRange': [
    1,
    [
      'algorithmName',
      'hashValue',
      'legacyPasswordHash',
      'name',
      'ranges',
      'saltValue',
      'securityDescriptor',
      'spinCount',
    ],
  ],
  'Sheet.updateSheetProtection': [
    0,
    [
      'algorithmName',
      'allowAutoFilter',
      'allowDeleteColumns',
      'allowDeleteRows',
      'allowEditObjects',
      'allowEditScenarios',
      'allowFormatCells',
      'allowFormatColumns',
      'allowFormatRows',
      'allowInsertColumns',
      'allowInsertHyperlinks',
      'allowInsertRows',
      'allowPivotTables',
      'allowSelectLockedCells',
      'allowSelectUnlockedCells',
      'allowSort',
      'hashValue',
      'legacyPasswordHash',
      'saltValue',
      'spinCount',
    ],
  ],
  'Sheet.updateSparklineGroup': [
    1,
    [
      'colorAxis',
      'colorFirst',
      'colorHigh',
      'colorLast',
      'colorLow',
      'colorMarkers',
      'colorNegative',
      'colorSeries',
      'dateAxis',
      'dateAxisRange',
      'displayHidden',
      'displayXAxis',
      'emptyCellsAs',
      'first',
      'high',
      'id',
      'last',
      'lineWidthPt',
      'low',
      'manualMax',
      'manualMin',
      'markers',
      'maxAxisType',
      'minAxisType',
      'negative',
      'rightToLeft',
      'sparklines',
      'type',
    ],
  ],
  'Sheet.updateThreadedComment': [1, ['cell', 'created', 'done', 'id', 'mentions', 'parentId', 'personId', 'text']],
  'Sheet.updateValidation': [
    1,
    [
      'allowBlank',
      'errorMessage',
      'errorStyle',
      'errorTitle',
      'formula1',
      'formula2',
      'id',
      'operator',
      'promptMessage',
      'promptTitle',
      'ranges',
      'showErrorMessage',
      'showInCellDropdown',
      'showInputMessage',
      'type',
    ],
  ],
  'Sheet.updateView': [
    0,
    [
      'freezeCols',
      'freezeRows',
      'paneTopLeft',
      'rightToLeft',
      'showFormulas',
      'showGridLines',
      'showOutlineSymbols',
      'showRowColumnHeaders',
      'showZeros',
      'splitXTwips',
      'splitYTwips',
      'tabSelected',
      'topLeft',
      'viewMode',
      'zoomPct',
      'zoomToFit',
    ],
  ],
  'Slicer.update': [
    0,
    [
      'anchor',
      'cacheName',
      'caption',
      'columnCount',
      'columnName',
      'crossFilter',
      'description',
      'hidden',
      'kind',
      'objectId',
      'rowHeightPt',
      'sortOrder',
      'styleName',
      'tableName',
    ],
  ],
  'Table.update': [0, ['columns', 'headerRow', 'name', 'range', 'totalsRow']],
  'Table.updateStyleOptions': [
    0,
    ['showColumnStripes', 'showFirstColumn', 'showLastColumn', 'showRowStripes', 'styleName'],
  ],
  'Workbook.updateIterative': [0, ['enabled', 'maxChange', 'maxIterations']],
  'Workbook.updateTableStyleDefaults': [0, ['pivotStyleName', 'tableStyleName']],
});
const PATCH_NESTED_KEYS = Object.freeze({
  'Chart.updateDisplay': {
    chartArea: ['fill', 'line'],
    'chartArea.fill': ['color', 'none', 'other', 'transparencyPct'],
    'chartArea.line': ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'chartArea.line.headEnd': ['length', 'type', 'width'],
    'chartArea.line.tailEnd': ['length', 'type', 'width'],
    plotArea: ['fill', 'line'],
    'plotArea.fill': ['color', 'none', 'other', 'transparencyPct'],
    'plotArea.line': ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'plotArea.line.headEnd': ['length', 'type', 'width'],
    'plotArea.line.tailEnd': ['length', 'type', 'width'],
  },
  'Chart.updatePoint': {
    fill: ['color', 'none', 'other', 'transparencyPct'],
    line: ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'line.headEnd': ['length', 'type', 'width'],
    'line.tailEnd': ['length', 'type', 'width'],
    marker: ['fill', 'line', 'sizePt', 'symbol'],
    'marker.fill': ['color', 'none', 'other', 'transparencyPct'],
    'marker.line': ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'marker.line.headEnd': ['length', 'type', 'width'],
    'marker.line.tailEnd': ['length', 'type', 'width'],
  },
  'Chart.updateSeries': {
    fill: ['color', 'none', 'other', 'transparencyPct'],
    labels: [
      'deleted',
      'fontColor',
      'fontSizePt',
      'numberFormat',
      'position',
      'separator',
      'showCategory',
      'showLegendKey',
      'showPercent',
      'showSeries',
      'showValue',
      'sourceLinked',
    ],
    line: ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'line.headEnd': ['length', 'type', 'width'],
    'line.tailEnd': ['length', 'type', 'width'],
    marker: ['fill', 'line', 'sizePt', 'symbol'],
    'marker.fill': ['color', 'none', 'other', 'transparencyPct'],
    'marker.line': ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'marker.line.headEnd': ['length', 'type', 'width'],
    'marker.line.tailEnd': ['length', 'type', 'width'],
  },
  'Shape.update': {
    fill: ['color', 'none', 'other', 'transparencyPct'],
    line: ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'line.headEnd': ['length', 'type', 'width'],
    'line.tailEnd': ['length', 'type', 'width'],
  },
  'Sheet.updateCellFormat': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    border: ['bottom', 'diagonal', 'diagonalDown', 'diagonalUp', 'left', 'right', 'top'],
    'border.bottom': ['color', 'style'],
    'border.diagonal': ['color', 'style'],
    'border.left': ['color', 'style'],
    'border.right': ['color', 'style'],
    'border.top': ['color', 'style'],
    fill: ['background', 'foreground', 'gradient', 'pattern'],
    font: [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
    protection: ['hidden', 'locked'],
  },
  'Sheet.updateCfRule': {
    colorScale: ['colors', 'thresholds'],
    'colorScale.thresholds[]': ['gte', 'type', 'value'],
    dataBar: [
      'axisColor',
      'axisPosition',
      'border',
      'direction',
      'fill',
      'gradient',
      'max',
      'maxLengthPct',
      'min',
      'minLengthPct',
      'negativeBorder',
      'negativeFill',
      'showValue',
    ],
    'dataBar.max': ['gte', 'type', 'value'],
    'dataBar.min': ['gte', 'type', 'value'],
    iconSet: ['floor', 'icons', 'name', 'percent', 'reverse', 'showValue', 'thresholds'],
    'iconSet.floor': ['gte', 'type', 'value'],
    'iconSet.icons[]': ['iconIndex', 'iconSet'],
    'iconSet.thresholds[]': ['gte', 'type', 'value'],
  },
  'Table.update': {
    'columns[]': ['calculatedFormula', 'name', 'totalsRowFormula', 'totalsRowFunction', 'totalsRowLabel'],
  },
});
// </facade-tables>
// <record-range-fields> generated by tools/codegen/gen_facade_tables.py; do not edit
const RECORD_RANGE_FIELDS = Object.freeze({
  ArrayFormulaInput: { range: 'CellRect' },
  AutoFilterInput: { range: 'CellRect', sort: 'AutoFilterSortStateInput' },
  AutoFilterSortCondition: { range: 'CellRect' },
  AutoFilterSortConditionInput: { range: 'CellRect' },
  AutoFilterSortState: { range: 'CellRect', conditions: 'AutoFilterSortCondition[]' },
  AutoFilterSortStateInput: { range: 'CellRect', conditions: 'AutoFilterSortConditionInput[]' },
  CfAboveAverageRuleInput: { ranges: 'CellRect[]' },
  CfCellIsRuleInput: { ranges: 'CellRect[]' },
  CfColorScaleRuleInput: { ranges: 'CellRect[]' },
  CfDataBarRuleInput: { ranges: 'CellRect[]' },
  CfExpressionRuleInput: { ranges: 'CellRect[]' },
  CfIconSetRuleInput: { ranges: 'CellRect[]' },
  CfPlainRuleInput: { ranges: 'CellRect[]' },
  CfTextRuleInput: { ranges: 'CellRect[]' },
  CfTimePeriodRuleInput: { ranges: 'CellRect[]' },
  CfTop10RuleInput: { ranges: 'CellRect[]' },
  ChartInput: { range: 'SheetRect' },
  ChartPreviewOverridesInput: { range: 'SheetRect' },
  ChartSourceInput: { range: 'SheetRect' },
  ConditionalFormatInput: { ranges: 'CellRect[]' },
  DataTableInput: { range: 'CellRect', rowInput: 'CellAddress', columnInput: 'CellAddress' },
  DataValidationInput: { ranges: 'CellRect[]' },
  HyperlinkInput: { range: 'CellRect' },
  PivotInput: { anchor: 'CellAddress' },
  PivotWorksheetSource: { range: 'SheetRect' },
  PivotWorksheetSourceInput: { range: 'SheetRect' },
  ProtectedRangeInput: { ranges: 'CellRect[]' },
  SheetSelectionInput: { active: 'CellAddress', ranges: 'CellRect[]' },
  SparklineGroupInput: { sparklines: 'SparklineInput[]' },
  SparklineInput: { location: 'CellAddress' },
  TableInput: { range: 'CellRect' },
  ThreadedCommentInput: { cell: 'CellAddress' },
});
// </record-range-fields>
// <input-keys> generated by tools/codegen/gen_facade_tables.py; do not edit
const INPUT_KEYS = Object.freeze({
  'Chart.addSeries': [
    1,
    [
      'categories',
      'fill',
      'filtered',
      'labels',
      'line',
      'marker',
      'name',
      'order',
      'points',
      'seriesId',
      'size',
      'smooth',
      'values',
      'x',
      'y',
    ],
  ],
  'Chart.getPreview': [
    0,
    ['blanksAs', 'direction', 'headerColumn', 'headerRow', 'naAsBlank', 'plotVisibleOnly', 'range'],
  ],
  'Chart.setFilter': [0, ['hiddenCategories', 'hiddenSeries']],
  'Chart.setLegend': [0, ['hiddenEntries', 'overlay', 'position']],
  'Chart.setPoint': [3, ['fill', 'index', 'line', 'marker']],
  'Chart.setSource': [0, ['direction', 'headerColumn', 'headerRow', 'range']],
  'Chart.setTitle': [0, ['formula', 'kind', 'text']],
  'Formulon.canonicalizeFormula': [2, ['baseCol', 'baseRow', 'r1c1']],
  'Formulon.convertCivilToSerial': [1, ['date1904']],
  'Formulon.convertSerialToCivil': [1, ['date1904']],
  'Formulon.localizeFormula': [2, ['baseCol', 'baseRow', 'r1c1']],
  'Pivot.addDataField': [
    0,
    ['aggregation', 'fieldIndex', 'name', 'numberFormat', 'showAs', 'showAsBaseField', 'showAsBaseItem'],
  ],
  'Pivot.addFilter': [0, ['dataFieldIndex', 'fieldIndex', 'kind', 'value', 'valueHigh']],
  'Pivot.setDataField': [
    1,
    ['aggregation', 'fieldIndex', 'name', 'numberFormat', 'showAs', 'showAsBaseField', 'showAsBaseItem'],
  ],
  'Pivot.setFieldDateGroup': [1, ['autoEnd', 'autoStart', 'calendar', 'end', 'intervalDays', 'periods', 'start']],
  'Pivot.setFieldNumericGroup': [1, ['autoEnd', 'autoStart', 'end', 'interval', 'start']],
  'PivotCache.setWorksheetSource': [0, ['name', 'range', 'sheet']],
  'Sheet.addCfRule': [
    0,
    [
      'aboveAverage',
      'bottom',
      'colorScale',
      'dataBar',
      'dxfIndex',
      'equalAverage',
      'format',
      'formula1',
      'formula2',
      'iconSet',
      'id',
      'operator',
      'percent',
      'priority',
      'ranges',
      'rank',
      'stdDev',
      'stopIfTrue',
      'text',
      'timePeriod',
      'type',
    ],
  ],
  'Sheet.addChart': [
    0,
    [
      'anchor',
      'barDirection',
      'description',
      'direction',
      'grouping',
      'headerColumn',
      'headerRow',
      'hidden',
      'legend',
      'name',
      'range',
      'title',
      'type',
    ],
  ],
  'Sheet.addDataTable': [0, ['columnInput', 'range', 'rowInput', 'rowOriented', 'twoDimensional']],
  'Sheet.addPicture': [1, ['anchor', 'description', 'hidden', 'name']],
  'Sheet.addPivot': [0, ['anchor', 'cacheId', 'name']],
  'Sheet.addProtectedRange': [
    0,
    [
      'algorithmName',
      'hashValue',
      'legacyPasswordHash',
      'name',
      'ranges',
      'saltValue',
      'securityDescriptor',
      'spinCount',
    ],
  ],
  'Sheet.addShape': [
    0,
    [
      'adjustValues',
      'anchor',
      'description',
      'endConnection',
      'fill',
      'flipH',
      'flipV',
      'fontColor',
      'fontSizePt',
      'hidden',
      'kind',
      'line',
      'name',
      'objectId',
      'presetGeometry',
      'rotationDeg',
      'startConnection',
      'text',
      'textAlign',
      'textAnchor',
      'textBox',
      'textInsetBottomPt',
      'textInsetLeftPt',
      'textInsetRightPt',
      'textInsetTopPt',
      'textVert',
    ],
  ],
  'Sheet.addSlicer': [
    2,
    [
      'anchor',
      'cacheName',
      'caption',
      'columnCount',
      'columnName',
      'crossFilter',
      'description',
      'hidden',
      'name',
      'objectId',
      'rowHeightPt',
      'sortOrder',
      'styleName',
      'tableName',
    ],
  ],
  'Sheet.addSparklineGroup': [
    0,
    [
      'colorAxis',
      'colorFirst',
      'colorHigh',
      'colorLast',
      'colorLow',
      'colorMarkers',
      'colorNegative',
      'colorSeries',
      'dateAxis',
      'dateAxisRange',
      'displayHidden',
      'displayXAxis',
      'emptyCellsAs',
      'first',
      'high',
      'id',
      'last',
      'lineWidthPt',
      'low',
      'manualMax',
      'manualMin',
      'markers',
      'maxAxisType',
      'minAxisType',
      'negative',
      'rightToLeft',
      'sparklines',
      'type',
    ],
  ],
  'Sheet.addTable': [
    0,
    [
      'columns',
      'headerRow',
      'name',
      'range',
      'showColumnStripes',
      'showFirstColumn',
      'showLastColumn',
      'showRowStripes',
      'styleName',
      'styled',
      'totalsRow',
    ],
  ],
  'Sheet.addThreadedComment': [0, ['cell', 'created', 'done', 'id', 'mentions', 'parentId', 'personId', 'text']],
  'Sheet.addValidation': [
    0,
    [
      'allowBlank',
      'errorMessage',
      'errorStyle',
      'errorTitle',
      'formula1',
      'formula2',
      'id',
      'operator',
      'promptMessage',
      'promptTitle',
      'ranges',
      'showErrorMessage',
      'showInCellDropdown',
      'showInputMessage',
      'type',
    ],
  ],
  'Sheet.evaluateCfRange': [1, ['timePeriodRules', 'today']],
  'Sheet.getCellsInRange': [1, ['cursor', 'limit']],
  'Sheet.getInvalidCells': [0, ['cursor', 'limit']],
  'Sheet.insertHyperlinkAt': [1, ['display', 'location', 'range', 'target', 'tooltip']],
  'Sheet.restoreDrawing': [1, ['assignNewId']],
  'Sheet.setArrayFormula': [0, ['formula', 'range']],
  'Sheet.setAutoFilter': [0, ['columns', 'range', 'sort']],
  'Sheet.setCellPhoneticProperties': [2, ['alignment', 'fontIndex', 'stated', 'type']],
  'Sheet.setCellPicture': [2, ['altText', 'bytes', 'format', 'heightPx', 'widthPx']],
  'Sheet.setChartsheetProtection': [
    0,
    [
      'algorithmName',
      'allowEditContent',
      'allowEditObjects',
      'hashValue',
      'legacyPasswordHash',
      'saltValue',
      'spinCount',
    ],
  ],
  'Sheet.setColumnBreak': [1, ['col', 'first', 'last', 'manual', 'row']],
  'Sheet.setComment': [2, ['author', 'text']],
  'Sheet.setHyperlink': [0, ['display', 'location', 'range', 'target', 'tooltip']],
  'Sheet.setPrintTitles': [0, ['columns', 'rows']],
  'Sheet.setRowBreak': [1, ['col', 'first', 'last', 'manual', 'row']],
  'Sheet.setSelection': [0, ['active', 'ranges']],
  'Sheet.setSheetProtection': [
    0,
    [
      'algorithmName',
      'allowAutoFilter',
      'allowDeleteColumns',
      'allowDeleteRows',
      'allowEditObjects',
      'allowEditScenarios',
      'allowFormatCells',
      'allowFormatColumns',
      'allowFormatRows',
      'allowInsertColumns',
      'allowInsertHyperlinks',
      'allowInsertRows',
      'allowPivotTables',
      'allowSelectLockedCells',
      'allowSelectUnlockedCells',
      'allowSort',
      'hashValue',
      'legacyPasswordHash',
      'saltValue',
      'spinCount',
    ],
  ],
  'Table.setAutoFilter': [0, ['columns', 'range', 'sort']],
  'Workbook.addPerson': [0, ['displayName', 'id', 'providerId', 'userId']],
  'Workbook.addSheet': [1, ['insertBefore']],
  'Workbook.copySheet': [1, ['insertBefore', 'newName']],
  'Workbook.formatReference': [1, ['absolute', 'sheetName']],
  'Workbook.parseReference': [1, ['baseCol', 'baseRow', 'r1c1']],
  'Workbook.resolveColor': [0, ['argb', 'indexed', 'kind', 'theme', 'tint']],
  'Workbook.resolveDefinedNameKey': [0, ['comment', 'formula', 'hidden', 'name', 'scope']],
  'Workbook.setCellStyle': [0, ['builtinId', 'customBuiltin', 'hidden', 'name', 'outlineLevel', 'styleXfIndex']],
  'Workbook.setDefaultFont': [
    0,
    [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
  ],
  'Workbook.setDefinedName': [0, ['comment', 'formula', 'hidden', 'name', 'scope']],
  'Workbook.setLocation': [0, ['directory', 'fileName']],
  'Workbook.setTableStyle': [0, ['elements', 'name', 'pivot', 'table']],
  'Workbook.setThemeColors': [0, ['colors', 'source']],
  'Workbook.setThemeFonts': [0, ['majorEastAsian', 'majorLatin', 'minorEastAsian', 'minorLatin']],
  'Workbook.setThemeScriptFont': [0, ['scheme', 'script', 'typeface']],
  'Workbook.setWorkbookProtection': [
    0,
    [
      'lockRevision',
      'lockStructure',
      'lockWindows',
      'revisionsAlgorithmName',
      'revisionsHashValue',
      'revisionsLegacyPasswordHash',
      'revisionsSaltValue',
      'revisionsSpinCount',
      'workbookAlgorithmName',
      'workbookHashValue',
      'workbookLegacyPasswordHash',
      'workbookSaltValue',
      'workbookSpinCount',
    ],
  ],
  'WorkbookOoxml.addBorder': [0, ['bottom', 'diagonal', 'diagonalDown', 'diagonalUp', 'left', 'right', 'top']],
  'WorkbookOoxml.addCellStyleXf': [
    0,
    [
      'alignment',
      'applyAlignment',
      'applyBorder',
      'applyFill',
      'applyFont',
      'applyNumberFormat',
      'applyProtection',
      'borderIndex',
      'fillIndex',
      'fontIndex',
      'numFmtId',
      'protection',
      'quotePrefix',
      'styleXfIndex',
    ],
  ],
  'WorkbookOoxml.addCellXf': [
    0,
    [
      'alignment',
      'applyAlignment',
      'applyBorder',
      'applyFill',
      'applyFont',
      'applyNumberFormat',
      'applyProtection',
      'borderIndex',
      'fillIndex',
      'fontIndex',
      'numFmtId',
      'protection',
      'quotePrefix',
      'styleXfIndex',
    ],
  ],
  'WorkbookOoxml.addDxf': [0, ['alignment', 'border', 'fill', 'font', 'numberFormat', 'protection']],
  'WorkbookOoxml.addFill': [0, ['background', 'foreground', 'gradient', 'pattern']],
  'WorkbookOoxml.addFont': [
    0,
    [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
  ],
  'WorkbookOoxml.setBorder': [1, ['bottom', 'diagonal', 'diagonalDown', 'diagonalUp', 'left', 'right', 'top']],
  'WorkbookOoxml.setCellStyleXf': [
    1,
    [
      'alignment',
      'applyAlignment',
      'applyBorder',
      'applyFill',
      'applyFont',
      'applyNumberFormat',
      'applyProtection',
      'borderIndex',
      'fillIndex',
      'fontIndex',
      'numFmtId',
      'protection',
      'quotePrefix',
      'styleXfIndex',
    ],
  ],
  'WorkbookOoxml.setCellXf': [
    1,
    [
      'alignment',
      'applyAlignment',
      'applyBorder',
      'applyFill',
      'applyFont',
      'applyNumberFormat',
      'applyProtection',
      'borderIndex',
      'fillIndex',
      'fontIndex',
      'numFmtId',
      'protection',
      'quotePrefix',
      'styleXfIndex',
    ],
  ],
  'WorkbookOoxml.setDxf': [1, ['alignment', 'border', 'fill', 'font', 'numberFormat', 'protection']],
  'WorkbookOoxml.setFill': [1, ['background', 'foreground', 'gradient', 'pattern']],
  'WorkbookOoxml.setFont': [
    1,
    [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
  ],
});
const INPUT_NESTED_KEYS = Object.freeze({
  'Chart.addSeries': {
    fill: ['color', 'none', 'other', 'transparencyPct'],
    labels: [
      'deleted',
      'fontColor',
      'fontSizePt',
      'numberFormat',
      'position',
      'separator',
      'showCategory',
      'showLegendKey',
      'showPercent',
      'showSeries',
      'showValue',
      'sourceLinked',
    ],
    line: ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'line.headEnd': ['length', 'type', 'width'],
    'line.tailEnd': ['length', 'type', 'width'],
    marker: ['fill', 'line', 'sizePt', 'symbol'],
    'marker.fill': ['color', 'none', 'other', 'transparencyPct'],
    'marker.line': ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'marker.line.headEnd': ['length', 'type', 'width'],
    'marker.line.tailEnd': ['length', 'type', 'width'],
  },
  'Chart.setPoint': {
    fill: ['color', 'none', 'other', 'transparencyPct'],
    'fill.color': ['base', 'resolved', 'resolvedTransparencyPct', 'transforms'],
    'fill.color.base': ['argb', 'indexed', 'kind', 'theme', 'tint'],
    'fill.color.resolved': ['argb', 'resolution'],
    'fill.color.transforms[]': ['name', 'value'],
    line: ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'line.color': ['base', 'resolved', 'resolvedTransparencyPct', 'transforms'],
    'line.color.base': ['argb', 'indexed', 'kind', 'theme', 'tint'],
    'line.color.resolved': ['argb', 'resolution'],
    'line.color.transforms[]': ['name', 'value'],
    'line.headEnd': ['length', 'type', 'width'],
    'line.tailEnd': ['length', 'type', 'width'],
    marker: ['fill', 'line', 'sizePt', 'symbol'],
    'marker.fill': ['color', 'none', 'other', 'transparencyPct'],
    'marker.fill.color': ['base', 'resolved', 'resolvedTransparencyPct', 'transforms'],
    'marker.fill.color.base': ['argb', 'indexed', 'kind', 'theme', 'tint'],
    'marker.fill.color.resolved': ['argb', 'resolution'],
    'marker.fill.color.transforms[]': ['name', 'value'],
    'marker.line': ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'marker.line.color': ['base', 'resolved', 'resolvedTransparencyPct', 'transforms'],
    'marker.line.color.base': ['argb', 'indexed', 'kind', 'theme', 'tint'],
    'marker.line.color.resolved': ['argb', 'resolution'],
    'marker.line.color.transforms[]': ['name', 'value'],
    'marker.line.headEnd': ['length', 'type', 'width'],
    'marker.line.tailEnd': ['length', 'type', 'width'],
  },
  'Sheet.addCfRule': {
    colorScale: ['colors', 'thresholds'],
    'colorScale.thresholds[]': ['gte', 'type', 'value'],
    dataBar: [
      'axisColor',
      'axisPosition',
      'border',
      'direction',
      'fill',
      'gradient',
      'max',
      'maxLengthPct',
      'min',
      'minLengthPct',
      'negativeBorder',
      'negativeFill',
      'showValue',
    ],
    'dataBar.max': ['gte', 'type', 'value'],
    'dataBar.min': ['gte', 'type', 'value'],
    format: ['alignment', 'border', 'fill', 'font', 'numberFormat', 'protection'],
    'format.alignment': [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    'format.border': ['bottom', 'diagonal', 'diagonalDown', 'diagonalUp', 'left', 'right', 'top'],
    'format.border.bottom': ['color', 'style'],
    'format.border.diagonal': ['color', 'style'],
    'format.border.left': ['color', 'style'],
    'format.border.right': ['color', 'style'],
    'format.border.top': ['color', 'style'],
    'format.fill': ['background', 'foreground', 'gradient', 'pattern'],
    'format.fill.gradient': ['angleDeg', 'bottom', 'left', 'right', 'stops', 'top', 'type'],
    'format.fill.gradient.stops[]': ['color', 'position'],
    'format.font': [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
    'format.protection': ['hidden', 'locked'],
    iconSet: ['floor', 'icons', 'name', 'percent', 'reverse', 'showValue', 'thresholds'],
    'iconSet.floor': ['gte', 'type', 'value'],
    'iconSet.icons[]': ['iconIndex', 'iconSet'],
    'iconSet.thresholds[]': ['gte', 'type', 'value'],
  },
  'Sheet.addChart': {
    anchor: [
      'editAs',
      'fromCol',
      'fromColOffsetEmu',
      'fromRow',
      'fromRowOffsetEmu',
      'heightEmu',
      'kind',
      'toCol',
      'toColOffsetEmu',
      'toRow',
      'toRowOffsetEmu',
      'widthEmu',
    ],
  },
  'Sheet.addDataTable': {
    columnInput: ['col', 'deleted', 'row'],
    rowInput: ['col', 'deleted', 'row'],
  },
  'Sheet.addPicture': {
    anchor: [
      'editAs',
      'fromCol',
      'fromColOffsetEmu',
      'fromRow',
      'fromRowOffsetEmu',
      'heightEmu',
      'kind',
      'toCol',
      'toColOffsetEmu',
      'toRow',
      'toRowOffsetEmu',
      'widthEmu',
    ],
  },
  'Sheet.addShape': {
    anchor: [
      'editAs',
      'fromCol',
      'fromColOffsetEmu',
      'fromRow',
      'fromRowOffsetEmu',
      'heightEmu',
      'kind',
      'toCol',
      'toColOffsetEmu',
      'toRow',
      'toRowOffsetEmu',
      'widthEmu',
    ],
    fill: ['color', 'none', 'other', 'transparencyPct'],
    line: ['color', 'dash', 'headEnd', 'none', 'other', 'tailEnd', 'transparencyPct', 'widthPt'],
    'line.headEnd': ['length', 'type', 'width'],
    'line.tailEnd': ['length', 'type', 'width'],
  },
  'Sheet.addSlicer': {
    anchor: [
      'editAs',
      'fromCol',
      'fromColOffsetEmu',
      'fromRow',
      'fromRowOffsetEmu',
      'heightEmu',
      'kind',
      'toCol',
      'toColOffsetEmu',
      'toRow',
      'toRowOffsetEmu',
      'widthEmu',
    ],
  },
  'Sheet.addSparklineGroup': {
    'sparklines[]': ['location', 'source'],
  },
  'Sheet.addThreadedComment': {
    'mentions[]': ['end', 'mentionId', 'personId', 'start'],
  },
  'Sheet.setAutoFilter': {
    'columns[]': [
      'cellColor',
      'columnOffset',
      'conditions',
      'customAnd',
      'dateGroups',
      'dxfIndex',
      'dynamicMaxValue',
      'dynamicType',
      'dynamicValue',
      'filterBlank',
      'filterValue',
      'hiddenButton',
      'iconIndex',
      'iconSet',
      'kind',
      'maxValueIso',
      'percent',
      'showButton',
      'top',
      'topValue',
      'valueIso',
      'values',
    ],
    'columns[].conditions[]': ['operator', 'value'],
    'columns[].dateGroups[]': ['day', 'grouping', 'hour', 'minute', 'month', 'second', 'year'],
    sort: ['caseSensitive', 'columnSort', 'conditions', 'range', 'sortMethod'],
    'sort.conditions[]': ['customList', 'descending', 'dxfIndex', 'iconIndex', 'iconSet', 'range', 'sortBy'],
  },
  'Table.setAutoFilter': {
    'columns[]': [
      'cellColor',
      'columnOffset',
      'conditions',
      'customAnd',
      'dateGroups',
      'dxfIndex',
      'dynamicMaxValue',
      'dynamicType',
      'dynamicValue',
      'filterBlank',
      'filterValue',
      'hiddenButton',
      'iconIndex',
      'iconSet',
      'kind',
      'maxValueIso',
      'percent',
      'showButton',
      'top',
      'topValue',
      'valueIso',
      'values',
    ],
    'columns[].conditions[]': ['operator', 'value'],
    'columns[].dateGroups[]': ['day', 'grouping', 'hour', 'minute', 'month', 'second', 'year'],
    sort: ['caseSensitive', 'columnSort', 'conditions', 'range', 'sortMethod'],
    'sort.conditions[]': ['customList', 'descending', 'dxfIndex', 'iconIndex', 'iconSet', 'range', 'sortBy'],
  },
  'Workbook.setTableStyle': {
    'elements[]': ['dxfIndex', 'size', 'type'],
  },
  'WorkbookOoxml.addBorder': {
    bottom: ['color', 'style'],
    diagonal: ['color', 'style'],
    left: ['color', 'style'],
    right: ['color', 'style'],
    top: ['color', 'style'],
  },
  'WorkbookOoxml.addCellStyleXf': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    protection: ['hidden', 'locked'],
  },
  'WorkbookOoxml.addCellXf': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    protection: ['hidden', 'locked'],
  },
  'WorkbookOoxml.addDxf': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    border: ['bottom', 'diagonal', 'diagonalDown', 'diagonalUp', 'left', 'right', 'top'],
    'border.bottom': ['color', 'style'],
    'border.diagonal': ['color', 'style'],
    'border.left': ['color', 'style'],
    'border.right': ['color', 'style'],
    'border.top': ['color', 'style'],
    fill: ['background', 'foreground', 'gradient', 'pattern'],
    'fill.gradient': ['angleDeg', 'bottom', 'left', 'right', 'stops', 'top', 'type'],
    'fill.gradient.stops[]': ['color', 'position'],
    font: [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
    protection: ['hidden', 'locked'],
  },
  'WorkbookOoxml.addFill': {
    gradient: ['angleDeg', 'bottom', 'left', 'right', 'stops', 'top', 'type'],
    'gradient.stops[]': ['color', 'position'],
  },
  'WorkbookOoxml.setBorder': {
    bottom: ['color', 'style'],
    diagonal: ['color', 'style'],
    left: ['color', 'style'],
    right: ['color', 'style'],
    top: ['color', 'style'],
  },
  'WorkbookOoxml.setCellStyleXf': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    protection: ['hidden', 'locked'],
  },
  'WorkbookOoxml.setCellXf': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    protection: ['hidden', 'locked'],
  },
  'WorkbookOoxml.setDxf': {
    alignment: [
      'horizontal',
      'indent',
      'justifyLastLine',
      'readingOrder',
      'relativeIndent',
      'shrinkToFit',
      'textRotation',
      'vertical',
      'wrapText',
    ],
    border: ['bottom', 'diagonal', 'diagonalDown', 'diagonalUp', 'left', 'right', 'top'],
    'border.bottom': ['color', 'style'],
    'border.diagonal': ['color', 'style'],
    'border.left': ['color', 'style'],
    'border.right': ['color', 'style'],
    'border.top': ['color', 'style'],
    fill: ['background', 'foreground', 'gradient', 'pattern'],
    'fill.gradient': ['angleDeg', 'bottom', 'left', 'right', 'stops', 'top', 'type'],
    'fill.gradient.stops[]': ['color', 'position'],
    font: [
      'bold',
      'charset',
      'color',
      'condense',
      'extend',
      'family',
      'italic',
      'name',
      'outline',
      'scheme',
      'shadow',
      'sizePt',
      'strike',
      'underline',
      'vertAlign',
    ],
    protection: ['hidden', 'locked'],
  },
  'WorkbookOoxml.setFill': {
    gradient: ['angleDeg', 'bottom', 'left', 'right', 'stops', 'top', 'type'],
    'gradient.stops[]': ['color', 'position'],
  },
});
const READ_ONLY_KEYS = Object.freeze({
  'Chart.addSeries': ['filtered', 'order', 'points', 'seriesId'],
  'Chart.updateAxis': ['crossAxis', 'id', 'kind'],
  'Chart.updateDisplay': [
    'autoTitleDeleted',
    'axes',
    'filter',
    'isExtended',
    'isPivotChart',
    'legend',
    'objectId',
    'onChartsheet',
    'plots',
    'source',
    'title',
  ],
  'Chart.updatePlot': ['axisIds', 'barDirection', 'extendedLayout', 'grouping', 'series', 'type'],
  'Chart.updatePoint': ['index'],
  'Chart.updateSeries': ['filtered', 'order', 'points', 'seriesId'],
  'Drawing.update': ['kind', 'objectId'],
  'Picture.update': ['bytes', 'format', 'heightPx', 'kind', 'objectId', 'widthPx'],
  'Pivot.updateField': ['axis', 'cacheFieldIndex', 'groupBaseIndex', 'sourceName', 'subtotalFunctions'],
  'Pivot.updateFieldItem': ['cacheIndex', 'name'],
  'Shape.update': ['endConnection', 'kind', 'objectId', 'startConnection'],
  'Sheet.addDataTable': ['columnInput.deleted', 'rowInput.deleted', 'rowOriented', 'twoDimensional'],
  'Sheet.addShape': ['endConnection', 'kind', 'objectId', 'startConnection'],
  'Sheet.addSlicer': ['cacheName', 'columnName', 'objectId', 'tableName'],
  'Sheet.addSparklineGroup': ['id'],
  'Sheet.addValidation': ['id'],
  'Sheet.setCellPhoneticProperties': ['stated'],
  'Sheet.setCellPicture': ['format', 'heightPx', 'widthPx'],
  'Sheet.setColumnBreak': ['col', 'row'],
  'Sheet.setRowBreak': ['col', 'row'],
  'Sheet.updateCellFormat': ['source'],
  'Sheet.updateCfRule': ['id', 'type'],
  'Sheet.updateFormatDefaults': [
    'effectiveDefaultColumnWidthChars',
    'effectiveDefaultRowHeightPt',
    'effectiveVisibleRowHeightPt',
  ],
  'Sheet.updateHeaderFooter': [
    'alignWithMarginsStated',
    'differentFirstStated',
    'differentOddEvenStated',
    'scaleWithDocStated',
  ],
  'Sheet.updatePageMargins': [
    'bottomInStated',
    'footerInStated',
    'headerInStated',
    'leftInStated',
    'rightInStated',
    'topInStated',
  ],
  'Sheet.updatePageSetup': [
    'fitToHeightStated',
    'fitToPageStated',
    'fitToWidthStated',
    'paperSizeStated',
    'scalePctStated',
  ],
  'Sheet.updatePrintOptions': [
    'gridLinesStated',
    'headingsStated',
    'horizontalCenteredStated',
    'verticalCenteredStated',
  ],
  'Sheet.updateSparklineGroup': ['id'],
  'Sheet.updateThreadedComment': ['cell', 'created', 'id', 'parentId', 'personId'],
  'Sheet.updateValidation': ['id'],
  'Sheet.updateView': ['zoomToFit'],
  'Slicer.update': ['cacheName', 'columnName', 'kind', 'objectId', 'tableName'],
  'Table.update': ['name'],
  'Workbook.setThemeColors': ['source'],
});
// </input-keys>
// <patch-nullable> generated by tools/codegen/gen_facade_tables.py; do not edit
const PATCH_NULLABLE = Object.freeze({
  'Chart.updateAxis': {
    logBase: 'number',
    majorUnit: 'number',
    max: 'number',
    min: 'number',
    minorUnit: 'number',
    numberFormat: 'string',
    tickLabelPosition: 'number',
    title: 'object',
  },
  'Chart.updateDisplay': { blanksAs: 'number', naAsBlank: 'boolean', plotVisibleOnly: 'boolean', style: 'number' },
  'Chart.updatePoint': { fill: 'object', line: 'object', marker: 'object' },
  'Chart.updateSeries': {
    categories: 'object',
    fill: 'object',
    labels: 'object',
    line: 'object',
    marker: 'object',
    name: 'object',
    x: 'object',
  },
  'Drawing.update': { description: 'string' },
  'Picture.update': { description: 'string' },
  'Pivot.updateField': { customName: 'string', numberFormat: 'string', sortByField: 'string' },
  'Pivot.updateFieldItem': { caption: 'string' },
  'Pivot.updateOptions': {
    altText: 'string',
    altTextSummary: 'string',
    errorCaption: 'string',
    grandTotalCaption: 'string',
    missingCaption: 'string',
  },
  'Pivot.updateStyleOptions': { styleName: 'string' },
  'PivotCache.updateOptions': { missingItemsLimit: 'number' },
  'Shape.update': {
    description: 'string',
    fill: 'object',
    fontColor: 'object',
    fontSizePt: 'number',
    line: 'object',
    textAlign: 'number',
    textAnchor: 'number',
    textInsetBottomPt: 'number',
    textInsetLeftPt: 'number',
    textInsetRightPt: 'number',
    textInsetTopPt: 'number',
    textVert: 'number',
  },
  'Sheet.updateCfRule': { dxfIndex: 'number', formula1: 'string', formula2: 'string' },
  'Sheet.updateFormatDefaults': { defaultColumnWidthChars: 'number', defaultRowHeightPt: 'number' },
  'Sheet.updateHeaderFooter': {
    evenFooter: 'string',
    evenHeader: 'string',
    firstFooter: 'string',
    firstHeader: 'string',
    oddFooter: 'string',
    oddHeader: 'string',
  },
  'Sheet.updatePageSetup': { orientation: 'number' },
  'Sheet.updateProtectedRange': {
    algorithmName: 'string',
    hashValue: 'string',
    legacyPasswordHash: 'string',
    saltValue: 'string',
    securityDescriptor: 'string',
  },
  'Sheet.updateSheetProtection': {
    algorithmName: 'string',
    hashValue: 'string',
    legacyPasswordHash: 'string',
    saltValue: 'string',
    spinCount: 'number',
  },
  'Sheet.updateSparklineGroup': {
    colorAxis: 'object',
    colorFirst: 'object',
    colorHigh: 'object',
    colorLast: 'object',
    colorLow: 'object',
    colorMarkers: 'object',
    colorNegative: 'object',
    colorSeries: 'object',
    dateAxisRange: 'object',
    manualMax: 'number',
    manualMin: 'number',
  },
  'Sheet.updateValidation': {
    errorMessage: 'string',
    errorTitle: 'string',
    formula1: 'string',
    formula2: 'string',
    promptMessage: 'string',
    promptTitle: 'string',
  },
  'Slicer.update': { description: 'string', styleName: 'string' },
  'Table.updateStyleOptions': { styleName: 'string' },
  'Workbook.updateTableStyleDefaults': { pivotStyleName: 'string', tableStyleName: 'string' },
});
// </patch-nullable>
// <method-signatures> generated by tools/codegen/gen_facade_tables.py; do not edit
const METHOD_ARITY = Object.freeze({
  'Chart.addSeries': 2,
  'Chart.getData': 0,
  'Chart.getDrawingProperties': 0,
  'Chart.getPreview': 1,
  'Chart.getProperties': 0,
  'Chart.removeSeries': 2,
  'Chart.setFilter': 1,
  'Chart.setLegend': 1,
  'Chart.setPoint': 4,
  'Chart.setSource': 1,
  'Chart.setTitle': 1,
  'Chart.setType': 3,
  'Chart.setZOrder': 1,
  'Chart.snapshot': 0,
  'Chart.update': 1,
  'Chart.updateAxis': 2,
  'Chart.updateDisplay': 1,
  'Chart.updateLegend': 1,
  'Chart.updatePlot': 2,
  'Chart.updatePoint': 4,
  'Chart.updateSeries': 3,
  'Drawing.getDrawingProperties': 0,
  'Drawing.update': 1,
  'Formulon.canonicalizeDefinedName': 2,
  'Formulon.canonicalizeFormula': 3,
  'Formulon.canonicalizeFunctionName': 2,
  'Formulon.compareText': 4,
  'Formulon.convertCivilToSerial': 2,
  'Formulon.convertSerialToCivil': 2,
  'Formulon.evaluateFormula': 1,
  'Formulon.evaluateTypedFormula': 1,
  'Formulon.getCollationClasses': 3,
  'Formulon.getFunctionMetadata': 2,
  'Formulon.getImageInfo': 1,
  'Formulon.getLocaleFacts': 1,
  'Formulon.getVersion': 0,
  'Formulon.listFunctionNames': 1,
  'Formulon.listProfileIds': 0,
  'Formulon.localizeDefinedName': 2,
  'Formulon.localizeFormula': 3,
  'Formulon.localizeFunctionName': 2,
  'Formulon.setLogMinLevel': 1,
  'Formulon.setLogSink': 1,
  'Picture.getDrawingProperties': 0,
  'Picture.getProperties': 0,
  'Picture.setZOrder': 1,
  'Picture.snapshot': 0,
  'Picture.update': 1,
  'Pivot.addDataField': 1,
  'Pivot.addFieldItem': 3,
  'Pivot.addFilter': 1,
  'Pivot.cache': 0,
  'Pivot.clearDataFields': 0,
  'Pivot.clearFieldItems': 1,
  'Pivot.clearFields': 0,
  'Pivot.clearFilters': 0,
  'Pivot.getColumnFieldOrder': 0,
  'Pivot.getDataField': 1,
  'Pivot.getDataFieldDefaultName': 3,
  'Pivot.getField': 1,
  'Pivot.getFieldDateGroup': 1,
  'Pivot.getFieldItem': 2,
  'Pivot.getFieldNumericGroup': 1,
  'Pivot.getFilter': 1,
  'Pivot.getGrandTotals': 0,
  'Pivot.getLayout': 0,
  'Pivot.getOptions': 0,
  'Pivot.getPageFieldOrder': 0,
  'Pivot.getProperties': 0,
  'Pivot.getReportLayout': 0,
  'Pivot.getRowFieldOrder': 0,
  'Pivot.getSpill': 0,
  'Pivot.getStyleOptions': 0,
  'Pivot.isProjectionPending': 0,
  'Pivot.listDataFields': 0,
  'Pivot.listFieldItems': 1,
  'Pivot.listFields': 0,
  'Pivot.listFilters': 0,
  'Pivot.project': 0,
  'Pivot.removeFilter': 1,
  'Pivot.rename': 1,
  'Pivot.setAnchor': 1,
  'Pivot.setColumnFieldOrder': 1,
  'Pivot.setDataField': 2,
  'Pivot.setFieldAxis': 2,
  'Pivot.setFieldDateGroup': 2,
  'Pivot.setFieldNumericGroup': 2,
  'Pivot.setFieldSubtotalFunctions': 2,
  'Pivot.setPageFieldOrder': 1,
  'Pivot.setReportLayout': 1,
  'Pivot.setRowFieldOrder': 1,
  'Pivot.showDetails': 2,
  'Pivot.updateField': 2,
  'Pivot.updateFieldItem': 3,
  'Pivot.updateGrandTotals': 1,
  'Pivot.updateOptions': 1,
  'Pivot.updateStyleOptions': 1,
  'PivotCache.addCalculatedField': 2,
  'PivotCache.addCalculatedItem': 3,
  'PivotCache.addField': 1,
  'PivotCache.addFieldSharedItem': 2,
  'PivotCache.addRecord': 0,
  'PivotCache.clearFieldSharedItems': 1,
  'PivotCache.clearFields': 0,
  'PivotCache.clearRecords': 0,
  'PivotCache.getOptions': 0,
  'PivotCache.getRecordCount': 0,
  'PivotCache.getRecordValue': 2,
  'PivotCache.getWorksheetSource': 0,
  'PivotCache.getWorksheetSourceRange': 0,
  'PivotCache.listCalculatedItems': 0,
  'PivotCache.listFieldSharedItems': 1,
  'PivotCache.listFields': 0,
  'PivotCache.moveCalculatedItem': 2,
  'PivotCache.refresh': 0,
  'PivotCache.removeCalculatedField': 1,
  'PivotCache.removeCalculatedItem': 1,
  'PivotCache.setCalculatedFieldFormula': 2,
  'PivotCache.setCalculatedItemFormula': 2,
  'PivotCache.setRecordValue': 3,
  'PivotCache.setWorksheetSource': 1,
  'PivotCache.updateOptions': 1,
  'Shape.getDrawingProperties': 0,
  'Shape.getEffectiveStyle': 0,
  'Shape.getProperties': 0,
  'Shape.setZOrder': 1,
  'Shape.snapshot': 0,
  'Shape.update': 1,
  'Sheet.addCfRule': 1,
  'Sheet.addChart': 1,
  'Sheet.addDataTable': 1,
  'Sheet.addMerge': 1,
  'Sheet.addPicture': 2,
  'Sheet.addPivot': 1,
  'Sheet.addProtectedRange': 1,
  'Sheet.addShape': 1,
  'Sheet.addSlicer': 3,
  'Sheet.addSparklineGroup': 1,
  'Sheet.addTable': 1,
  'Sheet.addThreadedComment': 1,
  'Sheet.addValidation': 1,
  'Sheet.applyAutoFilter': 0,
  'Sheet.chart': 1,
  'Sheet.clearAutoFilterCriteria': 0,
  'Sheet.clearBreaks': 0,
  'Sheet.clearCfRules': 0,
  'Sheet.clearHyperlinks': 0,
  'Sheet.clearMerges': 0,
  'Sheet.clearValidations': 0,
  'Sheet.convertColumnCharsToPt': 2,
  'Sheet.convertColumnPtToChars': 2,
  'Sheet.deleteCells': 2,
  'Sheet.deleteColumns': 2,
  'Sheet.deleteRows': 2,
  'Sheet.drawing': 1,
  'Sheet.evaluateAutoFilter': 0,
  'Sheet.evaluateCfFormula': 5,
  'Sheet.evaluateCfRange': 2,
  'Sheet.evaluateFormula': 3,
  'Sheet.evaluateFormulaArray': 3,
  'Sheet.evaluateTypedFormula': 3,
  'Sheet.evaluateTypedFormulaArray': 3,
  'Sheet.getArrayFormula': 2,
  'Sheet.getAutoFilter': 0,
  'Sheet.getCellFormat': 2,
  'Sheet.getCellPhonetic': 2,
  'Sheet.getCellPhoneticProperties': 2,
  'Sheet.getCellPhoneticRuns': 2,
  'Sheet.getCellPicture': 2,
  'Sheet.getCellRectPt': 2,
  'Sheet.getCellShowPhonetic': 2,
  'Sheet.getCellsInRange': 2,
  'Sheet.getCfRule': 1,
  'Sheet.getChart': 0,
  'Sheet.getChartsheetProtection': 0,
  'Sheet.getColumnWidthPt': 2,
  'Sheet.getComment': 2,
  'Sheet.getCommentVisible': 2,
  'Sheet.getDataTable': 2,
  'Sheet.getDate': 2,
  'Sheet.getDependents': 3,
  'Sheet.getDisplayText': 2,
  'Sheet.getFormatDefaults': 0,
  'Sheet.getFormula': 2,
  'Sheet.getFormulaR1C1': 2,
  'Sheet.getHeaderFooter': 0,
  'Sheet.getHyperlink': 2,
  'Sheet.getInvalidCells': 1,
  'Sheet.getLambdaText': 2,
  'Sheet.getMergesInRange': 1,
  'Sheet.getPageMargins': 0,
  'Sheet.getPageSetup': 0,
  'Sheet.getPagination': 0,
  'Sheet.getPrecedents': 3,
  'Sheet.getPrintArea': 0,
  'Sheet.getPrintOptions': 0,
  'Sheet.getPrintTitles': 0,
  'Sheet.getProtectedRange': 1,
  'Sheet.getRowHeightPt': 1,
  'Sheet.getSelection': 0,
  'Sheet.getSheetProtection': 0,
  'Sheet.getSparklineGroup': 1,
  'Sheet.getSpill': 2,
  'Sheet.getTabColor': 0,
  'Sheet.getThreadedComment': 1,
  'Sheet.getTypedValue': 2,
  'Sheet.getTypedValues': 1,
  'Sheet.getUsedRange': 0,
  'Sheet.getValidation': 1,
  'Sheet.getValue': 2,
  'Sheet.getValues': 1,
  'Sheet.getView': 0,
  'Sheet.getVisibility': 0,
  'Sheet.getWidthModel': 1,
  'Sheet.insertCells': 2,
  'Sheet.insertColumns': 2,
  'Sheet.insertHyperlinkAt': 2,
  'Sheet.insertRows': 2,
  'Sheet.isCellStale': 2,
  'Sheet.iterRows': 1,
  'Sheet.listCells': 1,
  'Sheet.listCfRules': 0,
  'Sheet.listCharts': 0,
  'Sheet.listCircularReferences': 0,
  'Sheet.listColumnBreaks': 0,
  'Sheet.listColumnOverrides': 0,
  'Sheet.listComments': 0,
  'Sheet.listDrawings': 0,
  'Sheet.listHyperlinks': 0,
  'Sheet.listMerges': 0,
  'Sheet.listPictures': 0,
  'Sheet.listPivots': 0,
  'Sheet.listProtectedRanges': 0,
  'Sheet.listRowBreaks': 0,
  'Sheet.listRowOverrides': 0,
  'Sheet.listShapes': 0,
  'Sheet.listShowPhoneticCells': 1,
  'Sheet.listSlicers': 0,
  'Sheet.listSparklineGroups': 0,
  'Sheet.listTables': 0,
  'Sheet.listThreadedComments': 2,
  'Sheet.listValidations': 0,
  'Sheet.move': 1,
  'Sheet.picture': 1,
  'Sheet.pivot': 1,
  'Sheet.recalcViewport': 1,
  'Sheet.removeCfRule': 1,
  'Sheet.removeDataTable': 2,
  'Sheet.removeDrawing': 1,
  'Sheet.removeHyperlink': 1,
  'Sheet.removeHyperlinkAt': 1,
  'Sheet.removeMerge': 1,
  'Sheet.removePivot': 1,
  'Sheet.removeProtectedRange': 1,
  'Sheet.removeSparklineGroup': 1,
  'Sheet.removeTable': 1,
  'Sheet.removeThreadedComment': 1,
  'Sheet.removeValidation': 1,
  'Sheet.rename': 1,
  'Sheet.resetColumnWidth': 2,
  'Sheet.resetRowHeight': 2,
  'Sheet.restoreDrawing': 2,
  'Sheet.setArrayFormula': 1,
  'Sheet.setAutoFilter': 1,
  'Sheet.setBlank': 2,
  'Sheet.setBool': 3,
  'Sheet.setCellPhonetic': 3,
  'Sheet.setCellPhoneticProperties': 3,
  'Sheet.setCellPhoneticRuns': 3,
  'Sheet.setCellPicture': 3,
  'Sheet.setCellShowPhonetic': 3,
  'Sheet.setCfRulePriority': 2,
  'Sheet.setChartsheetProtection': 1,
  'Sheet.setColumnBreak': 2,
  'Sheet.setColumnCollapsed': 3,
  'Sheet.setColumnHidden': 3,
  'Sheet.setColumnOutline': 3,
  'Sheet.setColumnWidth': 3,
  'Sheet.setComment': 3,
  'Sheet.setCommentVisible': 3,
  'Sheet.setError': 3,
  'Sheet.setFormula': 3,
  'Sheet.setHyperlink': 1,
  'Sheet.setNumber': 3,
  'Sheet.setPrintArea': 1,
  'Sheet.setPrintTitles': 1,
  'Sheet.setRowAutoHeight': 3,
  'Sheet.setRowBreak': 2,
  'Sheet.setRowCollapsed': 3,
  'Sheet.setRowHeight': 3,
  'Sheet.setRowHidden': 3,
  'Sheet.setRowOutline': 3,
  'Sheet.setSelection': 1,
  'Sheet.setSheetProtection': 1,
  'Sheet.setTabColor': 1,
  'Sheet.setText': 3,
  'Sheet.setValue': 3,
  'Sheet.setValues': 3,
  'Sheet.setVisibility': 1,
  'Sheet.shape': 1,
  'Sheet.slicer': 1,
  'Sheet.table': 1,
  'Sheet.updateCellFormat': 2,
  'Sheet.updateCfRule': 2,
  'Sheet.updateFormatDefaults': 1,
  'Sheet.updateHeaderFooter': 1,
  'Sheet.updatePageMargins': 1,
  'Sheet.updatePageSetup': 1,
  'Sheet.updatePrintOptions': 1,
  'Sheet.updateProtectedRange': 2,
  'Sheet.updateSheetProtection': 1,
  'Sheet.updateSparklineGroup': 2,
  'Sheet.updateThreadedComment': 2,
  'Sheet.updateValidation': 2,
  'Sheet.updateView': 1,
  'Sheet.validateValue': 3,
  'SheetOoxml.getAutoFilterXml': 0,
  'SheetOoxml.getCellXfIndex': 2,
  'SheetOoxml.getColumnXfIndex': 1,
  'SheetOoxml.getEffectiveStyle': 2,
  'SheetOoxml.getHeaderFooterXml': 0,
  'SheetOoxml.getPageMarginsXml': 0,
  'SheetOoxml.getPageSetupXml': 0,
  'SheetOoxml.getPrintOptionsXml': 0,
  'SheetOoxml.getRangeXfBases': 1,
  'SheetOoxml.getRangeXfBasesExcluding': 2,
  'SheetOoxml.getRowXfIndex': 1,
  'SheetOoxml.getSheetPrXml': 0,
  'SheetOoxml.listCellXfIndices': 1,
  'SheetOoxml.remapRangeXfs': 2,
  'SheetOoxml.resetCellXfIndex': 2,
  'SheetOoxml.resetColumnXfIndex': 2,
  'SheetOoxml.resetRowXfIndex': 2,
  'SheetOoxml.restoreRangeXfs': 1,
  'SheetOoxml.setAutoFilterXml': 1,
  'SheetOoxml.setCellXfIndex': 3,
  'SheetOoxml.setColumnXfIndex': 3,
  'SheetOoxml.setHeaderFooterXml': 1,
  'SheetOoxml.setPageMarginsXml': 1,
  'SheetOoxml.setPageSetupXml': 1,
  'SheetOoxml.setPrintOptionsXml': 1,
  'SheetOoxml.setRangeXfIndex': 2,
  'SheetOoxml.setRowXfIndex': 3,
  'SheetOoxml.setSheetPrXml': 1,
  'SheetOoxml.snapshotRangeXfs': 1,
  'Slicer.getDrawingProperties': 0,
  'Slicer.getProperties': 0,
  'Slicer.setZOrder': 1,
  'Slicer.update': 1,
  'Table.applyAutoFilter': 0,
  'Table.clearAutoFilterCriteria': 0,
  'Table.evaluateAutoFilter': 0,
  'Table.getAutoFilter': 0,
  'Table.getProperties': 0,
  'Table.getStyleOptions': 0,
  'Table.insertColumns': 2,
  'Table.insertRows': 2,
  'Table.rename': 1,
  'Table.renameColumn': 2,
  'Table.setAutoFilter': 1,
  'Table.update': 1,
  'Table.updateStyleOptions': 1,
  'Workbook.[Symbol.dispose]': 0,
  'Workbook.[Symbol.iterator]': 0,
  'Workbook.activeSheet': 0,
  'Workbook.addHostFunction': 2,
  'Workbook.addPerson': 1,
  'Workbook.addPivotCache': 1,
  'Workbook.addSheet': 2,
  'Workbook.applyTheme': 1,
  'Workbook.clearHostFunctions': 0,
  'Workbook.copySheet': 2,
  'Workbook.createDefault': 0,
  'Workbook.createEmpty': 0,
  'Workbook.createForProfile': 1,
  'Workbook.dispose': 0,
  'Workbook.formatReference': 2,
  'Workbook.formatValue': 2,
  'Workbook.getCalcMode': 0,
  'Workbook.getCalcOnSave': 0,
  'Workbook.getCellPicture': 1,
  'Workbook.getCellStyle': 1,
  'Workbook.getCompatibilityVersion': 0,
  'Workbook.getDate1904': 0,
  'Workbook.getDefaultFont': 0,
  'Workbook.getDefinedName': 2,
  'Workbook.getDiagnostics': 0,
  'Workbook.getFullPrecision': 0,
  'Workbook.getHostFunction': 1,
  'Workbook.getIterative': 0,
  'Workbook.getLocation': 0,
  'Workbook.getMemoryUsage': 0,
  'Workbook.getPerson': 1,
  'Workbook.getPinnedNow': 0,
  'Workbook.getProfileId': 0,
  'Workbook.getRefMode': 0,
  'Workbook.getTableStyle': 1,
  'Workbook.getTableStyleDefaults': 0,
  'Workbook.getThemeColors': 0,
  'Workbook.getThemeFonts': 0,
  'Workbook.getThemeScriptFont': 1,
  'Workbook.getWorkbookProtection': 0,
  'Workbook.hasDirtyCells': 0,
  'Workbook.hasPendingHostCalls': 0,
  'Workbook.hasSheet': 1,
  'Workbook.listCellStyles': 0,
  'Workbook.listDefinedNames': 0,
  'Workbook.listExternalLinks': 0,
  'Workbook.listHostFunctions': 0,
  'Workbook.listPeople': 0,
  'Workbook.listPivotCaches': 0,
  'Workbook.listSheets': 0,
  'Workbook.listTableStyles': 0,
  'Workbook.listThemeScriptFonts': 1,
  'Workbook.load': 2,
  'Workbook.parseReference': 2,
  'Workbook.pivotCache': 1,
  'Workbook.recalc': 0,
  'Workbook.recalcDataTables': 0,
  'Workbook.recalcFull': 0,
  'Workbook.recalcFullParallel': 1,
  'Workbook.recalcParallel': 1,
  'Workbook.removeCellStyle': 1,
  'Workbook.removeDefinedName': 2,
  'Workbook.removeHostFunction': 1,
  'Workbook.removePerson': 1,
  'Workbook.removePivotCache': 1,
  'Workbook.removeSheet': 1,
  'Workbook.removeTableStyle': 1,
  'Workbook.resetTheme': 0,
  'Workbook.resolveColor': 2,
  'Workbook.resolveDefinedNameKey': 1,
  'Workbook.save': 1,
  'Workbook.saveTheme': 0,
  'Workbook.saveWithDiagnostics': 1,
  'Workbook.setActiveSheet': 1,
  'Workbook.setCalcMode': 1,
  'Workbook.setCalcOnSave': 1,
  'Workbook.setCellStyle': 1,
  'Workbook.setCompatibilityVersion': 1,
  'Workbook.setDate1904': 1,
  'Workbook.setDefaultFont': 1,
  'Workbook.setDefinedName': 1,
  'Workbook.setFullPrecision': 1,
  'Workbook.setHostResultListener': 1,
  'Workbook.setIterativeProgress': 1,
  'Workbook.setLocation': 1,
  'Workbook.setPinnedNow': 1,
  'Workbook.setProfileId': 1,
  'Workbook.setRefMode': 1,
  'Workbook.setTableStyle': 1,
  'Workbook.setThemeColors': 1,
  'Workbook.setThemeFonts': 1,
  'Workbook.setThemeScriptFont': 1,
  'Workbook.setWorkbookProtection': 1,
  'Workbook.sheet': 1,
  'Workbook.table': 1,
  'Workbook.updateIterative': 1,
  'Workbook.updateTableStyleDefaults': 1,
  'WorkbookOoxml.addBorder': 1,
  'WorkbookOoxml.addCellStyleXf': 1,
  'WorkbookOoxml.addCellXf': 1,
  'WorkbookOoxml.addDxf': 1,
  'WorkbookOoxml.addFill': 1,
  'WorkbookOoxml.addFont': 1,
  'WorkbookOoxml.addNumberFormat': 1,
  'WorkbookOoxml.getBorder': 1,
  'WorkbookOoxml.getCellStyleXf': 1,
  'WorkbookOoxml.getCellXf': 1,
  'WorkbookOoxml.getDxf': 1,
  'WorkbookOoxml.getFill': 1,
  'WorkbookOoxml.getFont': 1,
  'WorkbookOoxml.getNumberFormat': 1,
  'WorkbookOoxml.hasPassthrough': 1,
  'WorkbookOoxml.listBorders': 0,
  'WorkbookOoxml.listCellStyleXfs': 0,
  'WorkbookOoxml.listCellXfs': 0,
  'WorkbookOoxml.listDxfs': 0,
  'WorkbookOoxml.listFills': 0,
  'WorkbookOoxml.listFonts': 0,
  'WorkbookOoxml.listNumberFormats': 0,
  'WorkbookOoxml.listPassthroughs': 0,
  'WorkbookOoxml.setBorder': 2,
  'WorkbookOoxml.setCellStyleXf': 2,
  'WorkbookOoxml.setCellXf': 2,
  'WorkbookOoxml.setDxf': 2,
  'WorkbookOoxml.setFill': 2,
  'WorkbookOoxml.setFont': 2,
});
const TYPED_ARGS = Object.freeze({
  'Chart.getPreview': [[0, 'ChartPreviewOverridesInput']],
  'Chart.setSource': [[0, 'ChartSourceInput']],
  'Pivot.setAnchor': [[0, 'CellAddress']],
  'PivotCache.setWorksheetSource': [[0, 'PivotWorksheetSourceInput']],
  'Sheet.addCfRule': [[0, 'ConditionalFormatInput']],
  'Sheet.addChart': [[0, 'ChartInput']],
  'Sheet.addDataTable': [[0, 'DataTableInput']],
  'Sheet.addPivot': [[0, 'PivotInput']],
  'Sheet.addProtectedRange': [[0, 'ProtectedRangeInput']],
  'Sheet.addSparklineGroup': [[0, 'SparklineGroupInput']],
  'Sheet.addTable': [[0, 'TableInput']],
  'Sheet.addThreadedComment': [[0, 'ThreadedCommentInput']],
  'Sheet.addValidation': [[0, 'DataValidationInput']],
  'Sheet.insertHyperlinkAt': [[1, 'HyperlinkInput']],
  'Sheet.setArrayFormula': [[0, 'ArrayFormulaInput']],
  'Sheet.setAutoFilter': [[0, 'AutoFilterInput']],
  'Sheet.setHyperlink': [[0, 'HyperlinkInput']],
  'Sheet.setPrintArea': [[0, 'CellRect[]']],
  'Sheet.setSelection': [[0, 'SheetSelectionInput']],
  'SheetOoxml.getRangeXfBasesExcluding': [[1, 'CellAddress[]']],
  'Table.setAutoFilter': [[0, 'AutoFilterInput']],
});
const DEFAULT_ARGS = Object.freeze({
  'Sheet.getCellsInRange': [[0, null]],
  'Sheet.getDependents': [[2, 1]],
  'Sheet.getPrecedents': [[2, 1]],
  'Sheet.getTypedValues': [[0, null]],
  'Sheet.getValues': [[0, null]],
  'Sheet.iterRows': [[0, null]],
  'Sheet.listCells': [[0, null]],
  'Sheet.listShowPhoneticCells': [[0, null]],
  'Sheet.move': [[0, null]],
  'SheetOoxml.listCellXfIndices': [[0, null]],
  'Table.insertColumns': [
    [0, null],
    [1, null],
  ],
  'Table.insertRows': [
    [0, null],
    [1, null],
  ],
  'Workbook.addSheet': [[0, null]],
  'Workbook.recalcFullParallel': [[0, 0]],
  'Workbook.recalcParallel': [[0, 0]],
});
const ARG_ROLES = Object.freeze({
  'Chart.addSeries': [[0, 'position']],
  'Chart.removeSeries': [
    [0, 'position'],
    [1, 'quantity'],
  ],
  'Chart.setType': [[0, 'position']],
  'Chart.setZOrder': [[0, 'position']],
  'Chart.updatePlot': [[0, 'position']],
  'Chart.updatePoint': [
    [0, 'position'],
    [1, 'quantity'],
    [2, 'position'],
  ],
  'Chart.updateSeries': [
    [0, 'position'],
    [1, 'quantity'],
  ],
  'Picture.setZOrder': [[0, 'position']],
  'Pivot.getDataField': [[0, 'position']],
  'Pivot.getDataFieldDefaultName': [[2, 'quantity']],
  'Pivot.getFieldItem': [[1, 'position']],
  'Pivot.getFilter': [[0, 'position']],
  'Pivot.removeFilter': [[0, 'position']],
  'Pivot.setDataField': [[0, 'position']],
  'PivotCache.getRecordValue': [[0, 'position']],
  'PivotCache.moveCalculatedItem': [[1, 'position']],
  'Shape.setZOrder': [[0, 'position']],
  'Sheet.addSlicer': [[1, 'position']],
  'Sheet.deleteColumns': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.deleteRows': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.evaluateCfFormula': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'coordinate'],
    [3, 'coordinate'],
  ],
  'Sheet.evaluateFormulaArray': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getArrayFormula': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getCellPhonetic': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getCellPhoneticProperties': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getCellPicture': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getCellShowPhonetic': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getColumnWidthPt': [[0, 'coordinate']],
  'Sheet.getComment': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getCommentVisible': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getDataTable': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getDependents': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'quantity'],
  ],
  'Sheet.getDisplayText': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getFormulaR1C1': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getHyperlink': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getLambdaText': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getPrecedents': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'quantity'],
  ],
  'Sheet.getRowHeightPt': [[0, 'coordinate']],
  'Sheet.getSpill': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.getValue': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.insertColumns': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.insertRows': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.isCellStale': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.removeDataTable': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.resetColumnWidth': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.resetRowHeight': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setBlank': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setBool': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setCellPhonetic': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setCellPhoneticProperties': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setCellPhoneticRuns': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setCellShowPhonetic': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setCfRulePriority': [[1, 'quantity']],
  'Sheet.setColumnBreak': [[0, 'coordinate']],
  'Sheet.setColumnCollapsed': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setColumnHidden': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setColumnOutline': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'quantity'],
  ],
  'Sheet.setColumnWidth': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setCommentVisible': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setError': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setNumber': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setRowAutoHeight': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setRowBreak': [[0, 'coordinate']],
  'Sheet.setRowCollapsed': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setRowHeight': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setRowHidden': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.setRowOutline': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'quantity'],
  ],
  'Sheet.setText': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'Sheet.validateValue': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'SheetOoxml.getCellXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'SheetOoxml.getEffectiveStyle': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'SheetOoxml.resetCellXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'SheetOoxml.resetColumnXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'SheetOoxml.resetRowXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
  ],
  'SheetOoxml.setCellXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'position'],
  ],
  'SheetOoxml.setColumnXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'position'],
  ],
  'SheetOoxml.setRangeXfIndex': [[1, 'position']],
  'SheetOoxml.setRowXfIndex': [
    [0, 'coordinate'],
    [1, 'coordinate'],
    [2, 'position'],
  ],
  'Slicer.setZOrder': [[0, 'position']],
  'Table.renameColumn': [[0, 'position']],
  'Workbook.addPivotCache': [[0, 'quantity']],
  'Workbook.getCellPicture': [[0, 'quantity']],
  'Workbook.recalcFullParallel': [[0, 'quantity']],
  'Workbook.recalcParallel': [[0, 'quantity']],
  'WorkbookOoxml.getBorder': [[0, 'position']],
  'WorkbookOoxml.getCellStyleXf': [[0, 'position']],
  'WorkbookOoxml.getCellXf': [[0, 'position']],
  'WorkbookOoxml.getDxf': [[0, 'position']],
  'WorkbookOoxml.getFill': [[0, 'position']],
  'WorkbookOoxml.getFont': [[0, 'position']],
  'WorkbookOoxml.getNumberFormat': [[0, 'quantity']],
  'WorkbookOoxml.setBorder': [[0, 'position']],
  'WorkbookOoxml.setCellStyleXf': [[0, 'position']],
  'WorkbookOoxml.setCellXf': [[0, 'position']],
  'WorkbookOoxml.setDxf': [[0, 'position']],
  'WorkbookOoxml.setFill': [[0, 'position']],
  'WorkbookOoxml.setFont': [[0, 'position']],
});
// </method-signatures>
// <param-names> generated by tools/codegen/gen_facade_tables.py; do not edit
const PARAM_NAMES = Object.freeze({
  'Chart.addSeries': ['plot', 'input'],
  'Chart.getPreview': ['overrides'],
  'Chart.removeSeries': ['plot', 'seriesId'],
  'Chart.setFilter': ['filter'],
  'Chart.setLegend': ['legend'],
  'Chart.setPoint': ['plot', 'seriesId', 'pointIndex', 'point'],
  'Chart.setSource': ['source'],
  'Chart.setTitle': ['title'],
  'Chart.setType': ['plot', 'type', 'options'],
  'Chart.setZOrder': ['zOrderIndex'],
  'Chart.update': ['patch'],
  'Chart.updateAxis': ['axis', 'patch'],
  'Chart.updateDisplay': ['patch'],
  'Chart.updateLegend': ['patch'],
  'Chart.updatePlot': ['plot', 'patch'],
  'Chart.updatePoint': ['plot', 'seriesId', 'pointIndex', 'patch'],
  'Chart.updateSeries': ['plot', 'seriesId', 'patch'],
  'Drawing.update': ['patch'],
  'Formulon.canonicalizeDefinedName': ['localizedName', 'profileId'],
  'Formulon.canonicalizeFormula': ['formula', 'profileId', 'options'],
  'Formulon.canonicalizeFunctionName': ['localizedName', 'profileId'],
  'Formulon.compareText': ['a', 'b', 'strength', 'profileId'],
  'Formulon.convertCivilToSerial': ['date', 'options'],
  'Formulon.convertSerialToCivil': ['serial', 'options'],
  'Formulon.evaluateFormula': ['formula'],
  'Formulon.evaluateTypedFormula': ['formula'],
  'Formulon.getCollationClasses': ['values', 'strength', 'profileId'],
  'Formulon.getFunctionMetadata': ['name', 'profileId'],
  'Formulon.getImageInfo': ['bytes'],
  'Formulon.getLocaleFacts': ['profileId'],
  'Formulon.listFunctionNames': ['profileId'],
  'Formulon.localizeDefinedName': ['name', 'profileId'],
  'Formulon.localizeFormula': ['formula', 'profileId', 'options'],
  'Formulon.localizeFunctionName': ['canonicalName', 'profileId'],
  'Formulon.setLogMinLevel': ['level'],
  'Formulon.setLogSink': ['sink'],
  'Picture.setZOrder': ['zOrderIndex'],
  'Picture.update': ['patch'],
  'Pivot.addDataField': ['spec'],
  'Pivot.addFieldItem': ['fieldIndex', 'item', 'options'],
  'Pivot.addFilter': ['spec'],
  'Pivot.clearFieldItems': ['fieldIndex'],
  'Pivot.getDataField': ['dataFieldIndex'],
  'Pivot.getDataFieldDefaultName': ['fieldIndex', 'aggregation', 'excludeDataField'],
  'Pivot.getField': ['fieldIndex'],
  'Pivot.getFieldDateGroup': ['fieldIndex'],
  'Pivot.getFieldItem': ['fieldIndex', 'itemIndex'],
  'Pivot.getFieldNumericGroup': ['fieldIndex'],
  'Pivot.getFilter': ['filterIndex'],
  'Pivot.listFieldItems': ['fieldIndex'],
  'Pivot.removeFilter': ['filterIndex'],
  'Pivot.rename': ['name'],
  'Pivot.setAnchor': ['cell'],
  'Pivot.setColumnFieldOrder': ['fields'],
  'Pivot.setDataField': ['dataFieldIndex', 'spec'],
  'Pivot.setFieldAxis': ['fieldIndex', 'axis'],
  'Pivot.setFieldDateGroup': ['fieldIndex', 'group'],
  'Pivot.setFieldNumericGroup': ['fieldIndex', 'group'],
  'Pivot.setFieldSubtotalFunctions': ['fieldIndex', 'aggregations'],
  'Pivot.setPageFieldOrder': ['fields'],
  'Pivot.setReportLayout': ['layout'],
  'Pivot.setRowFieldOrder': ['fields'],
  'Pivot.showDetails': ['row', 'col'],
  'Pivot.updateField': ['fieldIndex', 'patch'],
  'Pivot.updateFieldItem': ['fieldIndex', 'itemIndex', 'patch'],
  'Pivot.updateGrandTotals': ['patch'],
  'Pivot.updateOptions': ['patch'],
  'Pivot.updateStyleOptions': ['patch'],
  'PivotCache.addCalculatedField': ['name', 'formula'],
  'PivotCache.addCalculatedItem': ['field', 'name', 'formula'],
  'PivotCache.addField': ['name'],
  'PivotCache.addFieldSharedItem': ['field', 'value'],
  'PivotCache.clearFieldSharedItems': ['field'],
  'PivotCache.getRecordValue': ['recordIndex', 'field'],
  'PivotCache.listFieldSharedItems': ['field'],
  'PivotCache.moveCalculatedItem': ['calculatedItemIndex', 'newIndex'],
  'PivotCache.removeCalculatedField': ['field'],
  'PivotCache.removeCalculatedItem': ['calculatedItemIndex'],
  'PivotCache.setCalculatedFieldFormula': ['field', 'formula'],
  'PivotCache.setCalculatedItemFormula': ['calculatedItemIndex', 'formula'],
  'PivotCache.setRecordValue': ['recordIndex', 'field', 'value'],
  'PivotCache.setWorksheetSource': ['source'],
  'PivotCache.updateOptions': ['patch'],
  'Shape.setZOrder': ['zOrderIndex'],
  'Shape.update': ['patch'],
  'Sheet.addCfRule': ['rule'],
  'Sheet.addChart': ['input'],
  'Sheet.addDataTable': ['spec'],
  'Sheet.addMerge': ['range'],
  'Sheet.addPicture': ['bytes', 'input'],
  'Sheet.addPivot': ['input'],
  'Sheet.addProtectedRange': ['input'],
  'Sheet.addShape': ['spec'],
  'Sheet.addSlicer': ['table', 'column', 'spec'],
  'Sheet.addSparklineGroup': ['spec'],
  'Sheet.addTable': ['input'],
  'Sheet.addThreadedComment': ['comment'],
  'Sheet.addValidation': ['validation'],
  'Sheet.chart': ['objectId'],
  'Sheet.convertColumnCharsToPt': ['chars', 'mode'],
  'Sheet.convertColumnPtToChars': ['pt', 'mode'],
  'Sheet.deleteCells': ['range', 'shift'],
  'Sheet.deleteColumns': ['first', 'last'],
  'Sheet.deleteRows': ['first', 'last'],
  'Sheet.drawing': ['objectId'],
  'Sheet.evaluateCfFormula': ['row', 'col', 'anchorRow', 'anchorCol', 'formula'],
  'Sheet.evaluateCfRange': ['range', 'options'],
  'Sheet.evaluateFormula': ['row', 'col', 'formula'],
  'Sheet.evaluateFormulaArray': ['row', 'col', 'formula'],
  'Sheet.evaluateTypedFormula': ['row', 'col', 'formula'],
  'Sheet.evaluateTypedFormulaArray': ['row', 'col', 'formula'],
  'Sheet.getArrayFormula': ['row', 'col'],
  'Sheet.getCellFormat': ['row', 'col'],
  'Sheet.getCellPhonetic': ['row', 'col'],
  'Sheet.getCellPhoneticProperties': ['row', 'col'],
  'Sheet.getCellPhoneticRuns': ['row', 'col'],
  'Sheet.getCellPicture': ['row', 'col'],
  'Sheet.getCellRectPt': ['range', 'mode'],
  'Sheet.getCellShowPhonetic': ['row', 'col'],
  'Sheet.getCellsInRange': ['range', 'options'],
  'Sheet.getCfRule': ['cfRule'],
  'Sheet.getColumnWidthPt': ['col', 'mode'],
  'Sheet.getComment': ['row', 'col'],
  'Sheet.getCommentVisible': ['row', 'col'],
  'Sheet.getDataTable': ['row', 'col'],
  'Sheet.getDate': ['row', 'col'],
  'Sheet.getDependents': ['row', 'col', 'depth'],
  'Sheet.getDisplayText': ['row', 'col'],
  'Sheet.getFormula': ['row', 'col'],
  'Sheet.getFormulaR1C1': ['row', 'col'],
  'Sheet.getHyperlink': ['row', 'col'],
  'Sheet.getInvalidCells': ['options'],
  'Sheet.getLambdaText': ['row', 'col'],
  'Sheet.getMergesInRange': ['range'],
  'Sheet.getPrecedents': ['row', 'col', 'depth'],
  'Sheet.getProtectedRange': ['protectedRange'],
  'Sheet.getRowHeightPt': ['row'],
  'Sheet.getSparklineGroup': ['sparklineGroup'],
  'Sheet.getSpill': ['row', 'col'],
  'Sheet.getThreadedComment': ['id'],
  'Sheet.getTypedValue': ['row', 'col'],
  'Sheet.getTypedValues': ['range'],
  'Sheet.getValidation': ['validation'],
  'Sheet.getValue': ['row', 'col'],
  'Sheet.getValues': ['range'],
  'Sheet.getWidthModel': ['mode'],
  'Sheet.insertCells': ['range', 'shift'],
  'Sheet.insertColumns': ['first', 'last'],
  'Sheet.insertHyperlinkAt': ['hyperlinkIndex', 'link'],
  'Sheet.insertRows': ['first', 'last'],
  'Sheet.isCellStale': ['row', 'col'],
  'Sheet.iterRows': ['range'],
  'Sheet.listCells': ['range'],
  'Sheet.listShowPhoneticCells': ['range'],
  'Sheet.move': ['insertBefore'],
  'Sheet.picture': ['objectId'],
  'Sheet.pivot': ['pivot'],
  'Sheet.recalcViewport': ['viewport'],
  'Sheet.removeCfRule': ['cfRule'],
  'Sheet.removeDataTable': ['row', 'col'],
  'Sheet.removeDrawing': ['objectId'],
  'Sheet.removeHyperlink': ['range'],
  'Sheet.removeHyperlinkAt': ['hyperlinkIndex'],
  'Sheet.removeMerge': ['range'],
  'Sheet.removePivot': ['pivot'],
  'Sheet.removeProtectedRange': ['protectedRange'],
  'Sheet.removeSparklineGroup': ['sparklineGroup'],
  'Sheet.removeTable': ['table'],
  'Sheet.removeThreadedComment': ['id'],
  'Sheet.removeValidation': ['validation'],
  'Sheet.rename': ['newName'],
  'Sheet.resetColumnWidth': ['first', 'last'],
  'Sheet.resetRowHeight': ['first', 'last'],
  'Sheet.restoreDrawing': ['bytes', 'opts'],
  'Sheet.setArrayFormula': ['arrayFormula'],
  'Sheet.setAutoFilter': ['filter'],
  'Sheet.setBlank': ['row', 'col'],
  'Sheet.setBool': ['row', 'col', 'value'],
  'Sheet.setCellPhonetic': ['row', 'col', 'phonetic'],
  'Sheet.setCellPhoneticProperties': ['row', 'col', 'properties'],
  'Sheet.setCellPhoneticRuns': ['row', 'col', 'runs'],
  'Sheet.setCellPicture': ['row', 'col', 'picture'],
  'Sheet.setCellShowPhonetic': ['row', 'col', 'show'],
  'Sheet.setCfRulePriority': ['cfRule', 'priority'],
  'Sheet.setChartsheetProtection': ['protection'],
  'Sheet.setColumnBreak': ['col', 'input'],
  'Sheet.setColumnCollapsed': ['first', 'last', 'collapsed'],
  'Sheet.setColumnHidden': ['first', 'last', 'hidden'],
  'Sheet.setColumnOutline': ['first', 'last', 'level'],
  'Sheet.setColumnWidth': ['first', 'last', 'widthChars'],
  'Sheet.setComment': ['row', 'col', 'comment'],
  'Sheet.setCommentVisible': ['row', 'col', 'visible'],
  'Sheet.setError': ['row', 'col', 'error'],
  'Sheet.setFormula': ['row', 'col', 'formula'],
  'Sheet.setHyperlink': ['link'],
  'Sheet.setNumber': ['row', 'col', 'value'],
  'Sheet.setPrintArea': ['ranges'],
  'Sheet.setPrintTitles': ['titles'],
  'Sheet.setRowAutoHeight': ['first', 'last', 'heightPt'],
  'Sheet.setRowBreak': ['row', 'input'],
  'Sheet.setRowCollapsed': ['first', 'last', 'collapsed'],
  'Sheet.setRowHeight': ['first', 'last', 'heightPt'],
  'Sheet.setRowHidden': ['first', 'last', 'hidden'],
  'Sheet.setRowOutline': ['first', 'last', 'level'],
  'Sheet.setSelection': ['selection'],
  'Sheet.setSheetProtection': ['protection'],
  'Sheet.setTabColor': ['color'],
  'Sheet.setText': ['row', 'col', 'text'],
  'Sheet.setValue': ['row', 'col', 'value'],
  'Sheet.setValues': ['row', 'col', 'values'],
  'Sheet.setVisibility': ['visibility'],
  'Sheet.shape': ['objectId'],
  'Sheet.slicer': ['objectId'],
  'Sheet.table': ['table'],
  'Sheet.updateCellFormat': ['range', 'patch'],
  'Sheet.updateCfRule': ['cfRule', 'patch'],
  'Sheet.updateFormatDefaults': ['patch'],
  'Sheet.updateHeaderFooter': ['patch'],
  'Sheet.updatePageMargins': ['patch'],
  'Sheet.updatePageSetup': ['patch'],
  'Sheet.updatePrintOptions': ['patch'],
  'Sheet.updateProtectedRange': ['protectedRange', 'patch'],
  'Sheet.updateSheetProtection': ['patch'],
  'Sheet.updateSparklineGroup': ['sparklineGroup', 'patch'],
  'Sheet.updateThreadedComment': ['id', 'patch'],
  'Sheet.updateValidation': ['validation', 'patch'],
  'Sheet.updateView': ['patch'],
  'Sheet.validateValue': ['row', 'col', 'value'],
  'SheetOoxml.getCellXfIndex': ['row', 'col'],
  'SheetOoxml.getColumnXfIndex': ['col'],
  'SheetOoxml.getEffectiveStyle': ['row', 'col'],
  'SheetOoxml.getRangeXfBases': ['range'],
  'SheetOoxml.getRangeXfBasesExcluding': ['range', 'excluded'],
  'SheetOoxml.getRowXfIndex': ['row'],
  'SheetOoxml.listCellXfIndices': ['range'],
  'SheetOoxml.remapRangeXfs': ['range', 'mapping'],
  'SheetOoxml.resetCellXfIndex': ['row', 'col'],
  'SheetOoxml.resetColumnXfIndex': ['first', 'last'],
  'SheetOoxml.resetRowXfIndex': ['first', 'last'],
  'SheetOoxml.restoreRangeXfs': ['bytes'],
  'SheetOoxml.setAutoFilterXml': ['xml'],
  'SheetOoxml.setCellXfIndex': ['row', 'col', 'xfIndex'],
  'SheetOoxml.setColumnXfIndex': ['first', 'last', 'xfIndex'],
  'SheetOoxml.setHeaderFooterXml': ['xml'],
  'SheetOoxml.setPageMarginsXml': ['xml'],
  'SheetOoxml.setPageSetupXml': ['xml'],
  'SheetOoxml.setPrintOptionsXml': ['xml'],
  'SheetOoxml.setRangeXfIndex': ['range', 'xfIndex'],
  'SheetOoxml.setRowXfIndex': ['first', 'last', 'xfIndex'],
  'SheetOoxml.setSheetPrXml': ['xml'],
  'SheetOoxml.snapshotRangeXfs': ['range'],
  'Slicer.setZOrder': ['zOrderIndex'],
  'Slicer.update': ['patch'],
  'Table.insertColumns': ['first', 'last'],
  'Table.insertRows': ['first', 'last'],
  'Table.rename': ['name'],
  'Table.renameColumn': ['column', 'name'],
  'Table.setAutoFilter': ['filter'],
  'Table.update': ['patch'],
  'Table.updateStyleOptions': ['patch'],
  'Workbook.addHostFunction': ['input', 'callback'],
  'Workbook.addPerson': ['person'],
  'Workbook.addPivotCache': ['requestedId'],
  'Workbook.addSheet': ['name', 'options'],
  'Workbook.applyTheme': ['bytes'],
  'Workbook.copySheet': ['source', 'options'],
  'Workbook.createForProfile': ['profileId'],
  'Workbook.formatReference': ['range', 'options'],
  'Workbook.formatValue': ['value', 'numberFormat'],
  'Workbook.getCellPicture': ['pictureId'],
  'Workbook.getCellStyle': ['name'],
  'Workbook.getDefinedName': ['name', 'scope'],
  'Workbook.getHostFunction': ['name'],
  'Workbook.getPerson': ['id'],
  'Workbook.getTableStyle': ['name'],
  'Workbook.getThemeScriptFont': ['key'],
  'Workbook.hasSheet': ['ref'],
  'Workbook.listThemeScriptFonts': ['scheme'],
  'Workbook.load': ['bytes', 'options'],
  'Workbook.parseReference': ['text', 'options'],
  'Workbook.pivotCache': ['cacheId'],
  'Workbook.recalcFullParallel': ['threadCount'],
  'Workbook.recalcParallel': ['threadCount'],
  'Workbook.removeCellStyle': ['name'],
  'Workbook.removeDefinedName': ['name', 'scope'],
  'Workbook.removeHostFunction': ['name'],
  'Workbook.removePerson': ['id'],
  'Workbook.removePivotCache': ['cacheId'],
  'Workbook.removeSheet': ['sheet'],
  'Workbook.removeTableStyle': ['name'],
  'Workbook.resolveColor': ['spec', 'context'],
  'Workbook.resolveDefinedNameKey': ['definedName'],
  'Workbook.save': ['format'],
  'Workbook.saveWithDiagnostics': ['format'],
  'Workbook.setActiveSheet': ['sheet'],
  'Workbook.setCalcMode': ['mode'],
  'Workbook.setCalcOnSave': ['calcOnSave'],
  'Workbook.setCellStyle': ['record'],
  'Workbook.setCompatibilityVersion': ['version'],
  'Workbook.setDate1904': ['date1904'],
  'Workbook.setDefaultFont': ['record'],
  'Workbook.setDefinedName': ['definedName'],
  'Workbook.setFullPrecision': ['fullPrecision'],
  'Workbook.setHostResultListener': ['listener'],
  'Workbook.setIterativeProgress': ['callback'],
  'Workbook.setLocation': ['location'],
  'Workbook.setPinnedNow': ['time'],
  'Workbook.setProfileId': ['profileId'],
  'Workbook.setRefMode': ['mode'],
  'Workbook.setTableStyle': ['style'],
  'Workbook.setThemeColors': ['colors'],
  'Workbook.setThemeFonts': ['fonts'],
  'Workbook.setThemeScriptFont': ['font'],
  'Workbook.setWorkbookProtection': ['protection'],
  'Workbook.sheet': ['key'],
  'Workbook.table': ['name'],
  'Workbook.updateIterative': ['patch'],
  'Workbook.updateTableStyleDefaults': ['patch'],
  'WorkbookOoxml.addBorder': ['record'],
  'WorkbookOoxml.addCellStyleXf': ['record'],
  'WorkbookOoxml.addCellXf': ['record'],
  'WorkbookOoxml.addDxf': ['input'],
  'WorkbookOoxml.addFill': ['record'],
  'WorkbookOoxml.addFont': ['record'],
  'WorkbookOoxml.addNumberFormat': ['numberFormat'],
  'WorkbookOoxml.getBorder': ['borderIndex'],
  'WorkbookOoxml.getCellStyleXf': ['cellStyleXfIndex'],
  'WorkbookOoxml.getCellXf': ['xfIndex'],
  'WorkbookOoxml.getDxf': ['dxfIndex'],
  'WorkbookOoxml.getFill': ['fillIndex'],
  'WorkbookOoxml.getFont': ['fontIndex'],
  'WorkbookOoxml.getNumberFormat': ['numFmtId'],
  'WorkbookOoxml.hasPassthrough': ['path'],
  'WorkbookOoxml.setBorder': ['borderIndex', 'record'],
  'WorkbookOoxml.setCellStyleXf': ['cellStyleXfIndex', 'record'],
  'WorkbookOoxml.setCellXf': ['xfIndex', 'record'],
  'WorkbookOoxml.setDxf': ['dxfIndex', 'input'],
  'WorkbookOoxml.setFill': ['fillIndex', 'record'],
  'WorkbookOoxml.setFont': ['fontIndex', 'record'],
});
// </param-names>
// <boolean-args> generated by tools/codegen/gen_facade_tables.py; do not edit
const BOOLEAN_ARGS = Object.freeze({
  'Sheet.setBool': [2],
  'Sheet.setCellShowPhonetic': [2],
  'Sheet.setColumnCollapsed': [2],
  'Sheet.setColumnHidden': [2],
  'Sheet.setCommentVisible': [2],
  'Sheet.setRowCollapsed': [2],
  'Sheet.setRowHidden': [2],
  'Workbook.setCalcOnSave': [0],
  'Workbook.setDate1904': [0],
  'Workbook.setFullPrecision': [0],
});
// </boolean-args>
// <c-field-names> generated by tools/codegen/gen_facade_tables.py; do not edit
const C_FIELD_NAMES = Object.freeze({
  color_scale_colors: { js: 'colorScale.colors', py: 'color_scale.colors' },
  color_scale_thresholds: { js: 'colorScale.thresholds', py: 'color_scale.thresholds' },
  data_bar_axis_color: { js: 'dataBar.axisColor', py: 'data_bar.axis_color' },
  data_bar_axis_position: { js: 'dataBar.axisPosition', py: 'data_bar.axis_position' },
  data_bar_border: { js: 'dataBar.border', py: 'data_bar.border' },
  data_bar_direction: { js: 'dataBar.direction', py: 'data_bar.direction' },
  data_bar_fill: { js: 'dataBar.fill', py: 'data_bar.fill' },
  data_bar_gradient: { js: 'dataBar.gradient', py: 'data_bar.gradient' },
  data_bar_max: { js: 'dataBar.max', py: 'data_bar.max' },
  data_bar_max_length_pct: { js: 'dataBar.maxLengthPct', py: 'data_bar.max_length_pct' },
  data_bar_min: { js: 'dataBar.min', py: 'data_bar.min' },
  data_bar_min_length_pct: { js: 'dataBar.minLengthPct', py: 'data_bar.min_length_pct' },
  data_bar_negative_border: { js: 'dataBar.negativeBorder', py: 'data_bar.negative_border' },
  data_bar_negative_fill: { js: 'dataBar.negativeFill', py: 'data_bar.negative_fill' },
  data_bar_show_value: { js: 'dataBar.showValue', py: 'data_bar.show_value' },
  date_axis_ref: { js: 'dateAxisRange', py: 'date_axis_range' },
  dyn_max_val: { js: 'dynamicMaxValue', py: 'dynamic_max_value' },
  dyn_val: { js: 'dynamicValue', py: 'dynamic_value' },
  filter_val: { js: 'filterValue', py: 'filter_value' },
  gradient_angle_deg: { js: 'gradient.angleDeg', py: 'gradient.angle_deg' },
  gradient_bottom: { js: 'gradient.bottom', py: 'gradient.bottom' },
  gradient_left: { js: 'gradient.left', py: 'gradient.left' },
  gradient_right: { js: 'gradient.right', py: 'gradient.right' },
  gradient_stops: { js: 'gradient.stops', py: 'gradient.stops' },
  gradient_top: { js: 'gradient.top', py: 'gradient.top' },
  gradient_type: { js: 'gradient.type', py: 'gradient.type' },
  has_bottom_in: { js: 'bottomInStated', py: 'bottom_in_stated' },
  has_footer_in: { js: 'footerInStated', py: 'footer_in_stated' },
  has_header_in: { js: 'headerInStated', py: 'header_in_stated' },
  has_left_in: { js: 'leftInStated', py: 'left_in_stated' },
  has_right_in: { js: 'rightInStated', py: 'right_in_stated' },
  has_scale_pct: { js: 'scalePctStated', py: 'scale_pct_stated' },
  has_top_in: { js: 'topInStated', py: 'top_in_stated' },
  icon_set_floor: { js: 'iconSet.floor', py: 'icon_set.floor' },
  icon_set_icons: { js: 'iconSet.icons', py: 'icon_set.icons' },
  icon_set_percent: { js: 'iconSet.percent', py: 'icon_set.percent' },
  icon_set_reverse: { js: 'iconSet.reverse', py: 'icon_set.reverse' },
  icon_set_show_value: { js: 'iconSet.showValue', py: 'icon_set.show_value' },
  icon_set_thresholds: { js: 'iconSet.thresholds', py: 'icon_set.thresholds' },
  items: { js: 'sparklines', py: 'sparklines' },
  op: { js: 'operator', py: 'operator' },
  top_val: { js: 'topValue', py: 'top_value' },
});
// </c-field-names>
// Arguments the declarations type `T | null` (or optional) where the raw method
// takes the C sentinel: `Class.method` -> [position in the public call,
// sentinel, whether an omitted argument also means absent].
const ABSENT_ARGS = Object.freeze({
  'Sheet.setCellPhonetic': [2, ''],
  'Sheet.setCellPhoneticRuns': [2, []],
  'Sheet.setPrintArea': [0, []],
  'Pivot.setFieldAxis': [1, -1],
});

// Patch setters and the typed non-nullable fields of their patch: `Class.method` ->
// { field: expected type }. `null` on any writable key outside `PATCH_NULLABLE` is a
// TypeError, typed or not; an omitted or `undefined` key keeps the value. The patch's
// position and its keys are `PATCH_KEYS`.
const bools = (...fields) => Object.fromEntries(fields.map((f) => [f, 'boolean']));
const numbers = (...fields) => Object.fromEntries(fields.map((f) => [f, 'number']));
const strings = (...fields) => Object.fromEntries(fields.map((f) => [f, 'string']));
const objects = (...fields) => Object.fromEntries(fields.map((f) => [f, 'object']));
const LEGEND_FIELDS = Object.freeze({ position: 'number', overlay: 'boolean', hiddenEntries: 'array' });
const PATCH_FIELDS = Object.freeze({
  'Workbook.updateIterative': { ...bools('enabled'), ...numbers('maxIterations', 'maxChange') },
  'PivotCache.updateOptions': bools('saveData', 'refreshOnLoad'),
  'Sheet.updateValidation': {
    ...numbers('type', 'operator', 'errorStyle'),
    ...bools('allowBlank', 'showInputMessage', 'showErrorMessage', 'showInCellDropdown'),
  },
  'Sheet.updateCfRule': {
    ...numbers('type', 'priority', 'operator', 'rank', 'stdDev', 'timePeriod'),
    ...bools('stopIfTrue', 'percent', 'bottom', 'aboveAverage', 'equalAverage'),
    ...strings('text'),
    ...objects('colorScale', 'dataBar', 'iconSet'),
  },
  'Sheet.updateView': {
    ...numbers('zoomPct', 'freezeRows', 'freezeCols', 'splitXTwips', 'splitYTwips', 'viewMode'),
    ...bools(
      'showGridLines',
      'showRowColumnHeaders',
      'showZeros',
      'showFormulas',
      'showOutlineSymbols',
      'rightToLeft',
      'tabSelected',
    ),
  },
  'Sheet.updatePrintOptions': bools('gridLines', 'headings', 'horizontalCentered', 'verticalCentered'),
  'Sheet.updateHeaderFooter': bools('differentOddEven', 'differentFirst', 'scaleWithDoc', 'alignWithMargins'),
  'Sheet.updatePageSetup': { ...numbers('paperSize', 'scalePct', 'fitToWidth', 'fitToHeight'), ...bools('fitToPage') },
  'Sheet.updatePageMargins': numbers('leftIn', 'rightIn', 'topIn', 'bottomIn', 'headerIn', 'footerIn'),
  'Sheet.updateFormatDefaults': { ...numbers('baseColumnWidthChars'), ...bools('customHeight', 'zeroHeight') },
  'Sheet.updateSheetProtection': bools(
    'allowEditObjects',
    'allowEditScenarios',
    'allowFormatCells',
    'allowFormatColumns',
    'allowFormatRows',
    'allowInsertColumns',
    'allowInsertRows',
    'allowInsertHyperlinks',
    'allowDeleteColumns',
    'allowDeleteRows',
    'allowSelectLockedCells',
    'allowSelectUnlockedCells',
    'allowSort',
    'allowAutoFilter',
    'allowPivotTables',
  ),
  'Pivot.updateField': {
    ...bools('defaultSubtotal', 'insertBlankRow', 'fillDownLabels', 'showAll', 'subtotalTop', 'showDetail'),
    sortOrder: 'number',
  },
  'Pivot.updateFieldItem': bools('visible', 'showDetail'),
  'Pivot.updateStyleOptions': bools(
    'showRowHeaders',
    'showColumnHeaders',
    'showRowStripes',
    'showColumnStripes',
    'showLastColumn',
  ),
  'Pivot.updateOptions': {
    ...bools(
      'showError',
      'showMissing',
      'showHeaders',
      'showDrill',
      'showDataTips',
      'gridDropZones',
      'showEmptyRow',
      'showEmptyColumn',
      'showDataDropDown',
      'printDrill',
      'fieldPrintTitles',
      'itemPrintTitles',
      'mergeItem',
      'pageOverThenDown',
      'multipleFieldFilters',
      'preserveFormatting',
      'customListSort',
      'autoFormatting',
      'enableDrill',
    ),
    ...numbers('indent', 'pageWrap'),
  },
  'Chart.setLegend': LEGEND_FIELDS,
  'Chart.updateLegend': LEGEND_FIELDS,
  'Chart.updateAxis': { ...bools('minorGridlines', 'sourceLinked'), position: 'number' },
  // A nested key is named by its path; `labels` itself takes `null`, its flags do not.
  'Chart.updateSeries': bools('labels.sourceLinked', 'labels.deleted'),
  // `range` takes a `CellRect`, a `SheetRect` or an A1 string, checked by `tableRange`.
  'Table.update': bools('headerRow', 'totalsRow'),
  'Pivot.updateGrandTotals': bools('rows', 'columns'),
  'Sheet.updateThreadedComment': { ...strings('text'), ...bools('done'), mentions: 'array' },
  'Table.updateStyleOptions': bools('showFirstColumn', 'showLastColumn', 'showRowStripes', 'showColumnStripes'),
  'Shape.update': {
    ...strings('presetGeometry', 'text'),
    ...bools('textBox', 'flipH', 'flipV'),
    rotationDeg: 'number',
    adjustValues: 'object',
  },
  'Picture.update': {
    ...bools('flipH', 'flipV'),
    rotationDeg: 'number',
  },
  'Slicer.update': {
    ...strings('caption'),
    ...numbers('columnCount', 'rowHeightPt', 'sortOrder', 'crossFilter'),
  },
  'Sheet.updateSparklineGroup': {
    ...numbers('type', 'minAxisType', 'maxAxisType', 'lineWidthPt', 'emptyCellsAs'),
    ...objects(
      'colorSeries',
      'colorNegative',
      'colorAxis',
      'colorMarkers',
      'colorFirst',
      'colorLast',
      'colorHigh',
      'colorLow',
    ),
    ...bools(
      'markers',
      'high',
      'low',
      'first',
      'last',
      'negative',
      'displayXAxis',
      'displayHidden',
      'rightToLeft',
      'dateAxis',
    ),
    sparklines: 'array',
  },
  'Sheet.updateProtectedRange': {
    ...strings('name', 'algorithmName', 'hashValue', 'saltValue', 'securityDescriptor'),
    spinCount: 'number',
    ranges: 'array',
  },
});

// The keys of a drawing patch every kind takes, and the keys of its `anchor`.
const DRAWING_PATCH_KEYS = Object.freeze({
  name: 'string',
  description: 'string',
  hidden: 'boolean',
  anchor: 'object',
});
const DRAWING_ANCHOR_KEYS = Object.freeze([
  'kind',
  'editAs',
  'fromRow',
  'fromCol',
  'fromRowOffsetEmu',
  'fromColOffsetEmu',
  'toRow',
  'toCol',
  'toRowOffsetEmu',
  'toColOffsetEmu',
  'widthEmu',
  'heightEmu',
]);

// The keys of a conditional-format patch each rule kind uses, beyond `type` and `id`.
const CF_PATCH_BASE = Object.freeze(['ranges', 'priority', 'stopIfTrue']);
const CF_PATCH_FORMAT = Object.freeze([...CF_PATCH_BASE, 'dxfIndex']);
const CF_PATCH_KEYS = Object.freeze({
  [CfRuleType.Expression]: [...CF_PATCH_FORMAT, 'formula1'],
  [CfRuleType.CellIs]: [...CF_PATCH_FORMAT, 'operator', 'formula1', 'formula2'],
  [CfRuleType.ColorScale]: [...CF_PATCH_BASE, 'colorScale'],
  [CfRuleType.DataBar]: [...CF_PATCH_BASE, 'dataBar'],
  [CfRuleType.IconSet]: [...CF_PATCH_BASE, 'iconSet'],
  [CfRuleType.Top10]: [...CF_PATCH_FORMAT, 'rank', 'percent', 'bottom'],
  [CfRuleType.AboveAverage]: [...CF_PATCH_FORMAT, 'aboveAverage', 'equalAverage', 'stdDev'],
  [CfRuleType.ContainsText]: [...CF_PATCH_FORMAT, 'text', 'formula1'],
  [CfRuleType.NotContainsText]: [...CF_PATCH_FORMAT, 'text', 'formula1'],
  [CfRuleType.BeginsWith]: [...CF_PATCH_FORMAT, 'text', 'formula1'],
  [CfRuleType.EndsWith]: [...CF_PATCH_FORMAT, 'text', 'formula1'],
  [CfRuleType.TimePeriod]: [...CF_PATCH_FORMAT, 'timePeriod', 'formula1'],
  [CfRuleType.ContainsBlanks]: [...CF_PATCH_FORMAT, 'formula1'],
  [CfRuleType.NotContainsBlanks]: [...CF_PATCH_FORMAT, 'formula1'],
  [CfRuleType.ContainsErrors]: [...CF_PATCH_FORMAT, 'formula1'],
  [CfRuleType.NotContainsErrors]: [...CF_PATCH_FORMAT, 'formula1'],
  [CfRuleType.DuplicateValues]: [...CF_PATCH_FORMAT, 'formula1'],
  [CfRuleType.UniqueValues]: [...CF_PATCH_FORMAT, 'formula1'],
});

// Where a sparkline whose source text does not parse keeps that text, so the group it is read in writes it back.
const STORED_SOURCE = Symbol('formulon.sparklineSource');
// The stored date-axis text of a group read back with `dateAxisRange: null` because that text is not one rectangle.
const STORED_DATE_AXIS = Symbol('formulon.sparklineDateAxis');

/** The public `ThreadedComment` of a raw record: its anchor as `cell`, its stamp as a civil time. */
function threadedCommentRead({ row, col, created, ...comment }) {
  return { ...comment, cell: { row, col }, created: stampCivil(created) };
}

// A1 text of the one cell the required `value` (a `CellAddress` with both coordinates, or one-cell A1 text) names.
function cellText(raw, value, label) {
  if (isObject(value)) for (const key of ['row', 'col']) requirePresent(value[key], `${label}.${key}`);
  const { row, col } = addressOf(raw, value, label);
  return raw.formatReference({ rect: { firstRow: row, firstCol: col, lastRow: row, lastCol: col } });
}

/**
 * The reference text of a sparkline source or date range: `sheetRectText`, except that text which is not one rectangle
 * on a sheet of this workbook (a 3-D span, another workbook's range, a defined name, `#REF!`) goes to the engine as
 * written, which accepts or refuses it.
 */
function sparklineRangeText(raw, value, sheet, label) {
  if (typeof value === 'string') {
    const text = value.startsWith('=') ? value.slice(1) : value;
    let ref;
    try {
      ref = text === '' ? null : raw.parseReference(text);
    } catch (e) {
      if (e?.name === 'FormulonError') return value;
      throw e;
    }
    if (ref === null) return value;
    if (ref.sheetName !== null) {
      const at = raw.getSheetIndex(ref.sheetName);
      if (at === null || at === undefined) return value;
    }
  }
  return sheetRectText(raw, value, sheet, label);
}

/**
 * The raw record of a sparkline group (or of the keys of a patch) given as a public `SparklineGroupInput`:
 * each sparkline's `source` and `location`, and `dateAxisRange`, become the reference text the raw layer takes.
 * `sheet` resolves an unqualified source; `storedDateAxis` is the stored date-axis text of the group the caller
 * passed, which a `dateAxisRange: null` writes back (taken before any copy, which drops it).
 */
function encodeSparklineGroup(raw, sheet, group, where, storedDateAxis = null) {
  const { sparklines, dateAxisRange, ...rest } = group;
  const out = { ...rest };
  if (sparklines != null) {
    out.sparklines = requireArray(sparklines, recordLabel(where, ['sparklines'])).map((item, i) => {
      const label = recordLabel(where, [`sparklines[${i}]`]);
      requireElementObject(item, label);
      for (const key of Object.keys(item)) {
        if (item[key] !== undefined && !SPARKLINE_KEYS.includes(key)) {
          throw new TypeError(`${where} has no field sparklines[${i}].${key}`);
        }
      }
      if (item.source === undefined) throw new TypeError(`${label}.source is required`);
      const formula = present(item.source)
        ? sparklineRangeText(raw, item.source, sheet, `${label}.source`)
        : (item[STORED_SOURCE] ?? null);
      return { formula, location: cellText(raw, item.location, `${label}.location`) };
    });
  }
  if (dateAxisRange !== undefined) {
    out.dateAxisRef =
      dateAxisRange === null
        ? storedDateAxis
        : sparklineRangeText(raw, dateAxisRange, sheet, recordLabel(where, ['dateAxisRange']));
  }
  return out;
}

/**
 * The public `SparklineGroup` of a raw group record on `sheet`: sources and the date range as `SheetRect` (unqualified
 * text on `sheet`), locations as cells.
 */
function decodeSparklineGroup(raw, group, sheet) {
  const { dateAxisRef, sparklines, ...rest } = group;
  const withoutEquals = (text) => (typeof text === 'string' && text.startsWith('=') ? text.slice(1) : text);
  const dateAxisRange = parseSheetRectOn(raw, withoutEquals(dateAxisRef), sheet);
  const out = {
    ...rest,
    dateAxisRange,
    sparklines: sparklines.map(({ formula, location }) => {
      const text = withoutEquals(formula);
      const source = parseSheetRectOn(raw, text, sheet);
      const { rect } = raw.parseReference(location);
      const sparkline = { source, location: { row: rect.firstRow, col: rect.firstCol } };
      if (source === null && text !== '') Object.defineProperty(sparkline, STORED_SOURCE, { value: formula });
      return sparkline;
    }),
  };
  if (dateAxisRange === null && typeof dateAxisRef === 'string' && dateAxisRef !== '') {
    Object.defineProperty(out, STORED_DATE_AXIS, { value: dateAxisRef });
  }
  return out;
}

/**
 * Splits a drawing patch of `where` into the keys every kind takes (`DRAWING_PATCH_KEYS`, checked here) and the
 * kind's own keys, `undefined` keys and the read-only keys of `Drawing.update` dropped. `null` is refused except on
 * a key of the `Drawing.update` row of `PATCH_NULLABLE`.
 */
function splitDrawingPatch(where, patch) {
  const label = argLabel(where, 0);
  requireObject(patch, label);
  const common = {};
  const rest = {};
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined) continue;
    if (Object.hasOwn(DRAWING_PATCH_KEYS, key)) {
      const type = DRAWING_PATCH_KEYS[key];
      if (value === null) {
        refuseNullKeys(where, { [key]: value }, tableEntry(PATCH_NULLABLE, 'Drawing.update') ?? {}, 'Drawing.update');
        common[key] = value;
        continue;
      }
      const mismatch = type === 'object' ? !isObject(value) : typeof value !== type;
      if (mismatch) throw new TypeError(`${label}.${key} must be ${typeNoun(type)}`);
      common[key] = value;
    } else if (!READ_ONLY_KEYS['Drawing.update'].includes(key)) {
      rest[key] = value;
    }
  }
  if (common.anchor !== undefined) {
    for (const [key, value] of Object.entries(common.anchor)) {
      if (value === undefined) continue;
      if (!DRAWING_ANCHOR_KEYS.includes(key)) throw new TypeError(`${label}.anchor has no field ${key}`);
      if (typeof value !== 'number') throw new TypeError(`${label}.anchor.${key} must be a number`);
    }
  }
  return [common, rest];
}

/** The raw drawing patch of the common keys `common`: `description: null` is the empty description. */
function rawDrawingPatch(common) {
  return common.description === null ? { ...common, description: '' } : common;
}

/** The axis id a `ChartAxisRef` of chart `id` names: a number is the id, a `{ kind, plot? }` key is looked up. */
function chartAxisId(raw, sheet, id, axis, label) {
  if (typeof axis === 'number') {
    const known = raw.getChartProperties(sheet, id);
    if (known !== null && !known.axes.some((a) => a.id === axis)) {
      throw new FormulonError(
        StatusCode.NotFound,
        `${label} names no axis; address an axis by its kind`,
        memberContext(labelPath(label), axis),
      );
    }
    return axis;
  }
  if (!isObject(axis)) throw new TypeError(`${label} must be a number or an object`);
  for (const key of Object.keys(axis)) {
    if (axis[key] !== undefined && key !== 'kind' && key !== 'plot') {
      throw new TypeError(`${label} has no field ${key}`);
    }
  }
  const kind = requireInteger(requirePresent(axis.kind, `${label}.kind`), `${label}.kind`);
  const plot = axis.plot == null ? 0 : requireIndex(axis.plot, `${label}.plot`, 'position');
  const properties = raw.getChartProperties(sheet, id);
  if (properties === null) {
    throw new FormulonError(StatusCode.NotFound, 'the drawing object has no such part', `object_id=${id}`);
  }
  const group = properties.plots[plot];
  if (group === undefined) {
    throw new FormulonError(
      StatusCode.IndexOutOfRange,
      `${label}.plot ${plot} ${pastCount(properties.plots.length, 'item')}`,
      `${labelPath(label)}.plot=${plot} count=${properties.plots.length}`,
    );
  }
  const found = group.axisIds.find((axisId) => properties.axes.find((a) => a.id === axisId)?.kind === kind);
  if (found === undefined) {
    throw new FormulonError(
      StatusCode.NotFound,
      `${label} names a plot with no axis of that kind`,
      `${labelPath(label)}.plot=${plot} kind=${kind}`,
    );
  }
  return found;
}

const COLOR_KEYS = Object.freeze(['argb', 'indexed', 'kind', 'theme', 'tint']);
const SPARKLINE_KEYS = Object.freeze(['source', 'location']);

/**
 * Refuses an unknown key inside the records a `SparklineGroupPatch` nests: each `Color` and each element of
 * `sparklines`. A patch that is not an object is left to `checkPatch`.
 */
function checkSparklinePatch(where, patch) {
  if (!isObject(patch)) return;
  const refuse = (value, accepted, path) => {
    if (!isObject(value)) return;
    for (const [key, item] of Object.entries(value)) {
      if (item !== undefined && !accepted.includes(key)) {
        throw new TypeError(`${argLabel(where, 1)}.${path} has no field ${key}`);
      }
    }
  };
  for (const [key, value] of Object.entries(patch)) {
    if (PATCH_FIELDS[where][key] === 'object') refuse(value, COLOR_KEYS, key);
  }
  if (Array.isArray(patch.sparklines)) {
    for (const [i, item] of patch.sparklines.entries()) refuse(item, SPARKLINE_KEYS, `sparklines[${i}]`);
  }
}

/** The `[first, last]` of an insert call whose arguments may be omitted: both omitted appends one at `count`. */
function insertSpan(where, first, last, count) {
  const given = (value) => value !== undefined && value !== null;
  if (!given(first)) {
    if (given(last)) {
      throw new TypeError(`${argLabel(where, 1)} needs ${argumentPath(where, 0)}`);
    }
    return [count, count];
  }
  const from = requireIndex(first, argLabel(where, 0), 'position');
  return [from, given(last) ? requireIndex(last, argLabel(where, 1), 'coordinate') : from];
}

/**
 * A `TablePatch.range` as the table's new `CellRect`: an A1 string, unqualified or naming the table's sheet, a
 * `CellRect`, or a `SheetRect` on that sheet. Another sheet is `InvalidArgument`. An object giving `sheet` or `rect`
 * (`null` included) is a `SheetRect`, so a refusal names the key the caller left out.
 */
function tableRange(raw, sheet, range, where) {
  const label = recordLabel(where, ['range']);
  let onSheet;
  let rect;
  if (typeof range === 'string') {
    const ref = raw.parseReference(range);
    onSheet = ref.sheetName === null ? sheet : raw.getSheetIndex(ref.sheetName);
    if (onSheet === null) {
      throw new FormulonError(
        StatusCode.NotFound,
        `${label} names no sheet of this workbook`,
        memberContext(labelPath(label), range),
      );
    }
    rect = ref.rect;
  } else if (isObject(range) && range.sheet === undefined && range.rect === undefined) {
    onSheet = sheet;
    rect = requireRectFields(range, label);
  } else if (isObject(range)) {
    requireSheetRectFields(range, label);
    onSheet = requireIndex(range.sheet, `${label}.sheet`, 'sheet');
    rect = range.rect;
  } else {
    throw new TypeError(`${label} must be a CellRect, a SheetRect or an A1 string`);
  }
  if (onSheet !== sheet) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must be on the table's sheet`,
      `sheet_index=${sheet}`,
    );
  }
  return rect;
}

// How a string key of each `*Ref` kind is matched, the wording of the errors, and the handle class that also
// names an element.
// A `keyed` kind reaches the raw call as its key: a string passes through for the engine to match (an unknown
// one is `NotFound`), a position is read as the key stored there. A keyed kind without `key` takes the position
// itself: the raw call addresses the element there, which a key shared with another element cannot do. `count`,
// when given, refuses a position past the last element first.
// A name kind (no `keyed`) resolves a string through `find(raw, sheet, name)`: the element index, or null.
const REF_KINDS = Object.freeze({
  table: {
    noun: 'table name',
    handle: 'Table',
    find: (raw, sheet, name) => {
      const found = raw.getTableIndex(name);
      return found !== null && found.sheet === sheet ? found.index : null;
    },
  },
  pivot: {
    noun: 'pivot name',
    handle: 'Pivot',
    find: (raw, sheet, name) => raw.getPivotIndex(sheet, name),
  },
  cfRule: {
    keyed: true,
    noun: 'conditional-format rule id',
  },
  protectedRange: {
    keyed: true,
    noun: 'protected range name',
    count: (raw, sheet) => raw.getProtectedRangeCount(sheet),
  },
  validation: {
    keyed: true,
    noun: 'validation id',
    count: (raw, sheet) => raw.getValidationCount(sheet),
    key: (raw, sheet, i) => raw.getValidation(sheet, i).id,
  },
  sparklineGroup: {
    keyed: true,
    noun: 'sparkline group id',
    count: (raw, sheet) => raw.getSparklineGroupCount(sheet),
    key: (raw, sheet, i) => raw.getSparklineGroup(sheet, i).id,
  },
});

const GRID_ROWS = 1048576;
const GRID_COLS = 16384;
// 2^22 cells: the largest range `getValues` reads.
// @limit: engine
const MAX_VALUES_CELLS = 4194304;
const BLANK = Object.freeze({ kind: ValueKind.Blank });
const HOST_FUNCTION_CALLBACK_STATE = { depth: 0 };
// Facade members a host function callback may use; every other member refuses with 4005.
const HOST_CALLBACK_MEMBERS = new Set(['hasPendingHostCalls']);

// Workbooks whose iterative progress callback is running; every member of such a workbook refuses with 4005.
// `resolving` stops the owner lookup, itself a guarded getter on some handles, from re-entering the check.
const PROGRESS_CALLBACK_STATE = { workbooks: new Set(), resolving: false };

function refuseProgressCallbackReentry(self, workbookOf) {
  const state = PROGRESS_CALLBACK_STATE;
  if (state.workbooks.size === 0 || state.resolving) return;
  state.resolving = true;
  let busy;
  try {
    busy = state.workbooks.has(workbookOf(self));
  } finally {
    state.resolving = false;
  }
  if (busy) {
    throw new FormulonError(
      StatusCode.GraphRecalcReentrant,
      'cannot call a Workbook method from its iterative progress callback',
      '',
    );
  }
}

function refuseHostCallbackReentry() {
  if (HOST_FUNCTION_CALLBACK_STATE.depth !== 0) {
    throw new FormulonError(
      StatusCode.GraphRecalcReentrant,
      'cannot call a Workbook method from a host function callback',
      '',
    );
  }
}
const GEOMETRY_MODES = new Set(Object.values(GeometryMode));

function isObject(value) {
  return typeof value === 'object' && value !== null && !Array.isArray(value);
}

/** True when `a` and `b` hold the same value: primitives by `Object.is`, arrays and records element by element. */
function sameValue(a, b) {
  if (Object.is(a, b)) return true;
  if (Array.isArray(a)) {
    return Array.isArray(b) && a.length === b.length && a.every((item, i) => sameValue(item, b[i]));
  }
  if (!isObject(a) || !isObject(b)) return false;
  const keys = Object.keys(a);
  return (
    keys.length === Object.keys(b).length && keys.every((key) => Object.hasOwn(b, key) && sameValue(a[key], b[key]))
  );
}

/** Whether `value` is a record written as a literal: an object whose prototype is `Object.prototype` or `null`. */
function isPlainRecord(value) {
  if (!isObject(value)) return false;
  const proto = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

// ---- Argument messages: `<Class>.<method> <path> <constraint>` ----

/** `<where> <path> <constraint>`; an empty `path` gives `<where> <constraint>`. */
function argumentMessage(where, path, constraint) {
  return path === '' ? `${where} ${constraint}` : `${where} ${path} ${constraint}`;
}

// The handle classes whose methods share their base class's table rows: a lookup that misses falls back to the base.
const KEY_FALLBACKS = Object.freeze({
  Picture: ['Drawing'],
  Chart: ['Drawing'],
  Shape: ['Drawing'],
  Slicer: ['Drawing'],
});

/** The row of `table` for `where` (`Class.method`), or the row its fallback class shares. */
function tableEntry(table, where) {
  if (Object.hasOwn(table, where)) return table[where];
  const dot = where.indexOf('.');
  for (const owner of KEY_FALLBACKS[where.slice(0, dot)] ?? []) {
    const key = `${owner}${where.slice(dot)}`;
    if (Object.hasOwn(table, key)) return table[key];
  }
  return undefined;
}

/**
 * The path of argument `position` of `where`, as the declaration names it, followed by `fields`: a string is a
 * `.field`, a number an `[index]`.
 */
function argumentPath(where, position, ...fields) {
  let path = tableEntry(PARAM_NAMES, where)?.[position] ?? 'value';
  for (const field of fields) path += typeof field === 'number' ? `[${field}]` : `.${field}`;
  return path;
}

/** `<where> <path>` of argument `position`: the label the `require*` checks append a constraint to. */
function argLabel(where, position, ...fields) {
  return `${where} ${argumentPath(where, position, ...fields)}`;
}

/** The argument path of `label` (`<Class.method> <path>`, `<Class> <path>`), the key a context names it by. */
const labelPath = (label) => label.replace(/^(?:[A-Z][A-Za-z0-9]*(?:\.[A-Za-z0-9]+)? |host function callback )/, '');

/** The context naming the member at `path`: caller text is quoted verbatim, a number is bare, `''` is `<path>=`. */
const memberContext = (path, value) => `${path}=${typeof value === 'string' && value !== '' ? `"${value}"` : value}`;

/** `is out of range (<count> <noun>)`, the noun plural unless `count` is 1: the wording every binding uses. */
function pastCount(count, noun) {
  return `is out of range (${count} ${count === 1 ? noun : `${noun}s`})`;
}

/** The label of `fields` of the record (patch or input) argument of `where`; `source` is the row of its keys. */
function recordLabel(where, fields = [], source = where) {
  const position = (tableEntry(PATCH_KEYS, source) ?? tableEntry(INPUT_KEYS, source))?.[0] ?? 0;
  return argLabel(where, position, ...fields);
}

const CALL_TOKEN = /^[A-Z][A-Za-z0-9]*\.[A-Za-z0-9]+(?= )/;
const C_PATH = /^[a-z][a-z0-9_]*(?:\[\d+\])*(?:\.[a-z][a-z0-9_]*(?:\[\d+\])*)*$/;
const camelCase = (snake) => snake.replace(/_([a-z0-9])/g, (_, c) => c.toUpperCase());

/**
 * Whether `cPath` leads with a name `where` takes: one of its parameters (`sheet_index` names `sheet`), a key of
 * its input or patch record, or a C field a record publishes under another name. A message that leads with any
 * other word is prose and keeps its wording.
 */
function namesArgument(where, cPath) {
  const root = cPath.split(/[.[]/)[0];
  if (Object.hasOwn(C_FIELD_NAMES, root)) return true;
  const params = tableEntry(PARAM_NAMES, where) ?? [];
  if ([root, root.replace(/_index$/, '')].some((name) => params.includes(camelCase(name)))) return true;
  const keys = (tableEntry(PATCH_KEYS, where) ?? tableEntry(INPUT_KEYS, where))?.[1] ?? [];
  return keys.includes(camelCase(root));
}

// C record parameters a call may publish under another name.
const C_RECORD_ROOTS = new Set([
  'batch',
  'brk',
  'group',
  'hl',
  'in',
  'merge',
  'name',
  'now',
  'options',
  'opts',
  'overrides',
  'range',
  'record',
  'rect',
  'spec',
  'v',
  'value',
]);

/**
 * `cPath` without the C record parameter it leads with where the call publishes that record under another name.
 * `record.` always goes; another root goes when the member after it is a key of the call's input. The C
 * `placement` nesting is flattened in every input.
 */
function recordRooted(where, cPath) {
  // The C `placement` nesting and value union `u` are not public members.
  const flat = cPath.replace('.placement.', '.').replace('.u.', '.');
  const dot = flat.indexOf('.');
  const root = flat.slice(0, Math.max(dot, 0));
  const input = tableEntry(INPUT_KEYS, where);
  if (!C_RECORD_ROOTS.has(root) || input === undefined) return flat;
  if (tableEntry(PARAM_NAMES, where)?.includes(root)) return flat;
  const rest = flat.slice(dot + 1);
  const first = rest.split(/[.[]/)[0];
  return root === 'record' || input[1].includes((C_FIELD_NAMES[first]?.js ?? camelCase(first)).split('.')[0])
    ? rest
    : flat;
}

/** The public path of an engine body's C path: renamed fields, camelCase, rooted at the parameter it names. */
function publicPath(where, cPath) {
  const segments = cPath.split('.').map((segment) => {
    const [, name, indices] = /^([a-z0-9_]+)((?:\[\d+\])*)$/.exec(segment);
    return (C_FIELD_NAMES[name]?.js ?? camelCase(name)) + indices;
  });
  const params = tableEntry(PARAM_NAMES, where) ?? [];
  const root = cPath.split(/[.[]/)[0];
  const named = [camelCase(root), camelCase(root.replace(/_index$/, ''))].find((name) => params.includes(name));
  if (named !== undefined) return [named + segments[0].replace(/^[^[]*/, ''), ...segments.slice(1)].join('.');
  const position = (tableEntry(PATCH_KEYS, where) ?? tableEntry(INPUT_KEYS, where))?.[0];
  return position === undefined || params[position] === undefined
    ? segments.join('.')
    : [params[position], ...segments].join('.');
}

/** Values a user callback threw: they reach the caller as they were thrown. */
const calledBackErrors = new WeakSet();

/** `fn` as a function that records what it throws, so the error labels leave it alone. */
function recordThrown(fn) {
  if (typeof fn !== 'function') return fn;
  return function (...args) {
    try {
      return fn.apply(this, args);
    } catch (e) {
      if ((typeof e === 'object' && e !== null) || typeof e === 'function') calledBackErrors.add(e);
      throw e;
    }
  };
}

/** `error` as the same class and code with `message`; a `FormulonError` takes `context` when one is given. */
function withMessage(error, message, context = error.context) {
  if (error.name === 'FormulonError') return new FormulonError(error.code, message, context, error.parseError);
  return new error.constructor(message);
}

const countedEditApplied = Symbol.for('formulon.countedEditApplied');

// An applied edit still needs its usual bookkeeping before a calculation error escapes.
function trackCountedEdit(raw, edit, track, appliedResult) {
  let result;
  try {
    result = edit();
  } catch (error) {
    if (raw[countedEditApplied]()) track(appliedResult?.());
    throw error;
  }
  return track(result);
}

// The base classes the raw layer labels shared handle methods with; the concrete class is known only here.
const BASE_CLASSES = new Set(Object.values(KEY_FALLBACKS).flat());

/** The public path of the C path `head`, or `null` when `head` names none of the arguments of `where`. */
function publicArgumentPath(where, head) {
  const cPath = recordRooted(where, head);
  return C_PATH.test(head) && namesArgument(where, cPath) ? publicPath(where, cPath) : null;
}

// The two places an error context holds a C path: a `field=<path>` value and a leading `<path>=<value>` key.
const CONTEXT_FIELD = /^((?:[a-z_]+=[^\s"]+ )*field=)([^\s="]+)/;
const CONTEXT_KEY = /^(?!field=)[^\s="]+(?==)/;
// The C keys of an object id, published under the argument's name by a call that takes the object as its ref.
const CONTEXT_ID_KEY = /^(?:id|group_id)(?==)/;

/** `context` with its C paths spelled as the public paths of `where`; everything else is kept as it is. */
function relabelContext(context, where) {
  if (typeof context !== 'string') return context;
  const ref = tableEntry(REF_ARGS, where);
  if (ref !== undefined && CONTEXT_ID_KEY.test(context)) return context.replace(CONTEXT_ID_KEY, ref[1]);
  const relabel = (path) => publicArgumentPath(where, path) ?? path;
  return context.replace(CONTEXT_FIELD, (_, lead, path) => lead + relabel(path)).replace(CONTEXT_KEY, relabel);
}

/**
 * `error` as the call `where` (`Class.method`) words it: a binding-layer message that leads with a base class's
 * call, or a call of the same class, is rewritten to lead with `where`, and an engine `FormulonError` that leads
 * with no call is labelled with `where`; when its first token is a C path naming one of the call's arguments (`<c_path> <rest>`), that token becomes
 * the public path, as do the C paths in its context. Calculation errors are labelled like other engine errors.
 */
function relabelArgumentError(error, where) {
  if (calledBackErrors.has(error)) return error;
  if (typeof error?.message !== 'string') return error;
  const { message } = error;
  const isFormulon = error.name === 'FormulonError';
  if (!isFormulon && !(error instanceof TypeError) && !(error instanceof RangeError)) return error;
  const call = CALL_TOKEN.exec(message);
  if (call !== null) {
    // Only a base class, or the same class naming its raw method, is the facade's to reword.
    const leading = call[0].slice(0, call[0].indexOf('.'));
    const sameClass = leading === where.slice(0, where.indexOf('.'));
    return (BASE_CLASSES.has(leading) || sameClass) && call[0] !== where
      ? withMessage(error, where + message.slice(call[0].length))
      : error;
  }
  if (!isFormulon) return error;
  const space = message.indexOf(' ');
  const path = space < 0 ? null : publicArgumentPath(where, message.slice(0, space));
  const worded = path === null ? message : `${path}${message.slice(space)}`;
  return withMessage(error, `${where} ${worded}`, relabelContext(error.context, where));
}

/**
 * Wraps every method and accessor `proto` defines itself (`accept(name)` choosing, when given) so that a thrown
 * error is worded as the call the consumer made: `owner` is the class name, or a function of the receiver giving
 * it. An accessor is labelled with its bare property name. Installed outermost, after every guard.
 */
function installErrorLabels(proto, owner, accept = () => true) {
  const classOf = typeof owner === 'function' ? owner : () => owner;
  for (const name of Object.getOwnPropertyNames(proto)) {
    if (name === 'constructor' || !accept(name)) continue;
    const desc = Object.getOwnPropertyDescriptor(proto, name);
    if (desc.get !== undefined || desc.set !== undefined) {
      const { get, set } = desc;
      Object.defineProperty(proto, name, {
        ...desc,
        get:
          get &&
          function () {
            try {
              return get.call(this);
            } catch (e) {
              throw relabelArgumentError(e, `${classOf(this)}.${name}`);
            }
          },
        set:
          set &&
          function (value) {
            try {
              set.call(this, value);
            } catch (e) {
              throw relabelArgumentError(e, `${classOf(this)}.${name}`);
            }
          },
      });
      continue;
    }
    if (typeof desc.value !== 'function') continue;
    const inner = desc.value;
    defineMethod(
      proto,
      name,
      namedFunction(name, function (args) {
        try {
          return inner.apply(this, args);
        } catch (e) {
          throw relabelArgumentError(e, `${classOf(this)}.${name}`);
        }
      }),
    );
  }
}

const typeNoun = (type) => (type === 'array' || type === 'object' ? `an ${type}` : `a ${type}`);

/** `value` unless it is `undefined` or `null`, which is `<label> is required`; its type is left to the caller. */
function requirePresent(value, label) {
  if (value === undefined || value === null) throw new TypeError(`${label} is required`);
  return value;
}

function requireObject(value, label) {
  if (value === undefined || value === null) throw new TypeError(`${label} is required`);
  if (!isObject(value)) throw new TypeError(`${label} must be an object`);
  return value;
}

/** `requireObject` for an array element, where a missing record is a null slot rather than an omitted argument. */
function requireElementObject(value, label) {
  if (value === undefined || value === null) throw new TypeError(`${label} must not be null`);
  return requireObject(value, label);
}

function requireString(value, label) {
  if (value === undefined || value === null) throw new TypeError(`${label} is required`);
  if (typeof value !== 'string') throw new TypeError(`${label} must be a string`);
  return value;
}

/** `value` as a string, or `null` when it is `undefined` or `null` (the absent value). */
function requireOptionalString(value, label) {
  if (value === undefined || value === null) return null;
  if (typeof value !== 'string') throw new TypeError(`${label} must be a string or null`);
  return value;
}

function requireBoolean(value, label) {
  if (typeof value !== 'boolean') throw new TypeError(`${label} must be a boolean`);
  return value;
}

function requireArray(value, label) {
  if (value === undefined || value === null) throw new TypeError(`${label} is required`);
  if (!Array.isArray(value)) throw new TypeError(`${label} must be an array`);
  return value;
}

/** `requireArray` for an element of an array: an absent element is `<label> must not be null`. */
function requireElementArray(value, label) {
  if (value === undefined || value === null) throw new TypeError(`${label} must not be null`);
  return requireArray(value, label);
}

function requireNumber(value, label) {
  if (typeof value !== 'number') throw new TypeError(`${label} must be a number`);
  return value;
}

/** The rectangle of a block read: integer grid coordinates, a negative one `InvalidArgument`, first not past last. */
function blockReadRect(range, where) {
  requireObject(range, argLabel(where, 0));
  const rect = {};
  for (const key of RECT_FIELDS) {
    const label = argLabel(where, 0, key);
    rect[key] = requireIndex(requirePresent(range[key], label), label, 'coordinate');
  }
  if (rect.firstRow > rect.lastRow || rect.firstCol > rect.lastCol) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${argLabel(where, 0)} must not be inverted`,
      `${argumentPath(where, 0)}.firstRow=${rect.firstRow} last_row=${rect.lastRow} first_col=${rect.firstCol} last_col=${rect.lastCol}`,
    );
  }
  return rect;
}

/** A signed 32-bit integer: a non-number is a `TypeError`, a fraction or a value outside int32 a `RangeError`. */
function requireInteger(value, label) {
  requireNumber(value, label);
  if (!Number.isInteger(value)) throw new RangeError(`${label} must be an integer`);
  if (value > INT32_MAX || value < -INT32_MAX - 1) throw new RangeError(`${label} is too large`);
  return value;
}

// An unsigned integer by role. A negative value is `IndexOutOfRange` for a `position`,
// `SheetIndexOutOfRange` for a `sheet`, and `InvalidArgument` for a `coordinate` (also at or above 2^31) and a
// `quantity`; a fraction, NaN or an infinity, and a value beyond 32 bits, is a `RangeError`.
function requireIndex(value, label, role) {
  requireNumber(value, label);
  if (!Number.isInteger(value)) throw new RangeError(`${label} must be an integer`);
  if (value > 0xffffffff) throw new RangeError(`${label} is too large`);
  if (value < 0) {
    switch (role) {
      case 'sheet':
        throw new FormulonError(
          StatusCode.SheetIndexOutOfRange,
          `${label} ${value} is out of range`,
          `${labelPath(label)}=${value}`,
        );
      case 'position':
        throw new FormulonError(
          StatusCode.IndexOutOfRange,
          `${label} ${value} is out of range`,
          `${labelPath(label)}=${value}`,
        );
      case 'coordinate':
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${label} ${value} is outside the grid`,
          `${labelPath(label)}=${value}`,
        );
      default:
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${label} must not be negative`,
          `${labelPath(label)}=${value}`,
        );
    }
  }
  if (role === 'coordinate' && value >= 0x80000000) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} ${value} is outside the grid`,
      `${labelPath(label)}=${value}`,
    );
  }
  return value;
}

// A `coordinate` (`requireIndex`) on an axis of `extent` cells, for a read the facade answers without an engine call.
function requireGridIndex(value, extent, label) {
  requireIndex(value, label, 'coordinate');
  if (value >= extent) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} ${value} is outside the grid`,
      `${labelPath(label)}=${value}`,
    );
  }
  return value;
}

// An enum ordinal: a `quantity` (`requireIndex`) that must also be a member of `members`, else `InvalidArgument`.
function requireOrdinal(value, label, members, typeName) {
  requireIndex(value, label, 'quantity');
  if (!Object.values(members).includes(value)) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      argumentMessage(label, '', `is not a ${typeName}`),
      `${labelPath(label)}=${value}`,
    );
  }
  return value;
}

/** A byte-input argument as a `Uint8Array`: an `ArrayBuffer`, a `Uint8Array` or any `ArrayBufferView`. */
function requireBytes(value, where, param) {
  if (value === undefined || value === null) throw new TypeError(argumentMessage(where, param, 'is required'));
  if (value instanceof Uint8Array) return value;
  if (value instanceof ArrayBuffer) return new Uint8Array(value);
  if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength);
  throw new TypeError(argumentMessage(where, param, 'must be a Uint8Array'));
}

/** A patch field: `undefined` keeps `current`, `null` is refused, anything else must pass `check`. */
function patchField(patch, field, current, check, where) {
  const value = patch[field];
  return value === undefined ? current : check(value, recordLabel(where, [field]));
}

function invalidAddress(a1, label) {
  return new FormulonError(
    StatusCode.InvalidArgument,
    `${label} must name one cell`,
    memberContext(labelPath(label), a1),
  );
}

// The only A1 reader: whatever `parseReference` accepts as one unqualified
// cell is an address; everything else is rejected. `label` is the `<call> <path>` of the argument.
function cellAddress(raw, a1, label) {
  const ref = raw.parseReference(a1);
  if (ref.sheetName !== null && label.startsWith('Sheet.')) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must not name a sheet; call the method on that sheet instead`,
      memberContext(labelPath(label), a1),
    );
  }
  if (ref.sheetName !== null) throw invalidAddress(a1, label);
  const { rect } = ref;
  if (rect.firstRow !== rect.lastRow || rect.firstCol !== rect.lastCol) throw invalidAddress(a1, label);
  return rect;
}

// A range argument: any unqualified A1 reference, a single cell being 1x1.
function rangeAddress(raw, a1, label) {
  const ref = raw.parseReference(a1);
  if (ref.sheetName !== null) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must not name a sheet`,
      memberContext(labelPath(label), a1),
    );
  }
  return ref.rect;
}

// The axis a span argument (`SPAN_ARGS`) runs along: the rectangle it must
// cover whole, and the coordinates that bound it.
const SPAN_AXES = Object.freeze({
  col: {
    noun: 'column',
    whole: (rect) => rect.firstRow === 0 && rect.lastRow === GRID_ROWS - 1,
    first: 'firstCol',
    last: 'lastCol',
  },
  row: {
    noun: 'row',
    whole: (rect) => rect.firstCol === 0 && rect.lastCol === GRID_COLS - 1,
    first: 'firstRow',
    last: 'lastRow',
  },
});

// A span argument: an unqualified A1 reference over whole columns (`B`, `B:D`)
// or whole rows (`3`, `3:5`); the whole sheet is both. `refusal` words what it must name.
function spanAddress(raw, text, axis, label, refusal = `must name whole ${SPAN_AXES[axis].noun}s`) {
  const spec = SPAN_AXES[axis];
  const ref = raw.parseReference(text.includes(':') ? text : `${text}:${text}`);
  if (ref.sheetName !== null) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must not name a sheet`,
      memberContext(labelPath(label), text),
    );
  }
  if (!spec.whole(ref.rect)) {
    throw new FormulonError(StatusCode.InvalidArgument, `${label} ${refusal}`, memberContext(labelPath(label), text));
  }
  return [ref.rect[spec.first], ref.rect[spec.last]];
}

// The one row or column an A1 string of a `single` span argument names.
function singleAxis(raw, where, text, axis) {
  const label = `${where} a1`;
  const refusal = `must name one ${SPAN_AXES[axis].noun}`;
  const [first, last] = spanAddress(raw, text, axis, label, refusal);
  if (first !== last) {
    throw new FormulonError(StatusCode.InvalidArgument, `${label} ${refusal}`, memberContext(labelPath(label), text));
  }
  return first;
}

/**
 * The numeric form of a call whose span arguments (`SPAN_ARGS`) may be one A1
 * span string: `(first, last)`, or the one row or column of a `single` span.
 */
function expandSpans(raw, where, spans, args) {
  let out = args;
  for (const [at, axis, form] of spans) {
    if (typeof out[at] !== 'string') continue;
    if (form === 'single') {
      out = [...out.slice(0, at), singleAxis(raw, where, out[at], axis), ...out.slice(at + 1)];
      continue;
    }
    const [first, last] = spanAddress(raw, out[at], axis, `${where} span`);
    out = [...out.slice(0, at), first, last, ...out.slice(at + 1)];
  }
  return out;
}

/**
 * The coordinate form of a call whose cell pairs (`CELL_ARGS`) may be written
 * as A1 strings. The type at the first pair's position picks the form, and the
 * form holds for every pair of the call.
 */
function expandCells(raw, where, pairs, args) {
  if (typeof args[pairs[0][0]] !== 'string') {
    for (const [i, j] of pairs) {
      if (typeof args[i] === 'string' || typeof args[j] === 'string') {
        throw new TypeError(`${argLabel(where, typeof args[i] === 'string' ? i : j)} must be a number`);
      }
    }
    return args;
  }
  const out = [];
  let from = 0;
  pairs.forEach(([i], k) => {
    const at = i - k;
    out.push(...args.slice(from, at));
    // The A1 form names the first cell `a1` and a later one by its row parameter less `Row` (`anchor`).
    const label = `${where} ${k === 0 ? 'a1' : argumentPath(where, i).replace(/Row$/, '')}`;
    requireString(args[at], label);
    const cell = cellAddress(raw, args[at], label);
    out.push(cell.firstRow, cell.firstCol);
    from = at + 1;
  });
  out.push(...args.slice(from));
  return out;
}

function rangeTypeError(label) {
  throw new TypeError(`${label} must be a CellRect or an A1 string`);
}

// `CellRect` arguments (`RECT_ARGS`) given as A1 ranges, alone or in an array.
function expandRects(raw, where, positions, args) {
  let out = args;
  for (const at of positions) {
    const value = args[at];
    const label = argLabel(where, at);
    const rect = (item) =>
      typeof item === 'string'
        ? rangeAddress(raw, item, label)
        : isObject(item)
          ? checkRangeFields('CellRect', item, label)
          : item === null || item === undefined
            ? item
            : rangeTypeError(label);
    const next = Array.isArray(value) ? value.map(rect) : rect(value);
    if (next !== value) {
      if (out === args) out = [...args];
      out[at] = next;
    }
  }
  return out;
}

// One A1 reference of a record field or typed argument: `[sheet name or null, rect]`.
function parsedRange(raw, value, label, type) {
  if (typeof value !== 'string') throw new TypeError(`${label} must be a ${type} or an A1 string`);
  const ref = raw.parseReference(value);
  return [ref.sheetName, ref.rect];
}

function unqualifiedRect(raw, value, label) {
  const [sheetName, rect] = parsedRange(raw, value, label, 'CellRect');
  if (sheetName !== null) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must not name a sheet`,
      memberContext(labelPath(label), value),
    );
  }
  return rect;
}

const RANGE_KINDS = new Set(['CellRect', 'SheetRect', 'CellAddress']);

// The value of a range-typed field or argument in raw form; `sheet` resolves an unqualified `SheetRect`.
function normalizeAddress(raw, kind, value, sheet, label) {
  if (value === null || value === undefined) return value;
  if (kind.endsWith('[]')) {
    const element = kind.slice(0, -2);
    // Only a list of rectangles also takes one A1 string (`'A1:B2'`); a list of cells is always an array.
    const range = element === 'CellRect';
    if (range && typeof value === 'string') return [normalizeAddress(raw, element, value, sheet, `${label}[0]`)];
    if (!Array.isArray(value)) {
      throw new TypeError(`${label} must be an array${range ? ' or one A1 string' : ''}`);
    }
    return value.map((item, i) => normalizeAddress(raw, element, item, sheet, `${label}[${i}]`));
  }
  if (!RANGE_KINDS.has(kind)) return normalizeRecordRanges(raw, value, kind, sheet, label);
  if (isObject(value)) return checkRangeFields(kind, value, label);
  if (kind === 'CellRect') return unqualifiedRect(raw, value, label);
  if (kind === 'SheetRect') {
    const [sheetName, rect] = parsedRange(raw, value, label, kind);
    if (sheetName !== null) {
      const index = raw.getSheetIndex(sheetName);
      if (index === null || index === undefined) {
        throw new FormulonError(StatusCode.NotFound, `${label} names no sheet`, memberContext(labelPath(label), value));
      }
      return { sheet: index, rect };
    }
    if (sheet === undefined) {
      throw new FormulonError(
        StatusCode.InvalidArgument,
        `${label} must name a sheet`,
        memberContext(labelPath(label), value),
      );
    }
    return { sheet, rect };
  }
  const rect = unqualifiedRect(raw, value, label);
  if (rect.firstRow !== rect.lastRow || rect.firstCol !== rect.lastCol) {
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must name one cell`,
      memberContext(labelPath(label), value),
    );
  }
  return { row: rect.firstRow, col: rect.firstCol };
}

const RECT_FIELDS = ['firstRow', 'firstCol', 'lastRow', 'lastCol'];

/**
 * Checks the coordinate fields of a `CellRect`, `CellAddress` or `SheetRect`: a `null` one is `is required`, an
 * omitted one is left to the call.
 */
function checkRangeFields(kind, value, label) {
  const check = (record, fields, path) => {
    for (const field of fields) {
      if (record[field] !== undefined) {
        requireIndex(requirePresent(record[field], `${path}.${field}`), `${path}.${field}`, 'coordinate');
      }
    }
  };
  if (kind === 'CellAddress') check(value, ['row', 'col'], label);
  else if (kind === 'SheetRect') {
    if (value.sheet !== undefined) {
      requireIndex(requirePresent(value.sheet, `${label}.sheet`), `${label}.sheet`, 'sheet');
    }
    if (isObject(value.rect)) check(value.rect, RECT_FIELDS, `${label}.rect`);
  } else check(value, RECT_FIELDS, label);
  return value;
}

/** The `{ row, col }` of a `CellAddress` or a one-cell A1 string. */
function addressOf(raw, value, label) {
  if (typeof value === 'string') return normalizeAddress(raw, 'CellAddress', value, undefined, label);
  requireObject(value, label);
  for (const field of ['row', 'col']) requirePresent(value[field], `${label}.${field}`);
  return checkRangeFields('CellAddress', value, label);
}

/** `record` with its key `from` named `to`; anything but an object (a `null` read) passes as it is. */
function renamed(record, from, to) {
  if (!isObject(record) || !(from in record)) return record;
  const { [from]: value, ...rest } = record;
  return { ...rest, [to]: value };
}

/** The required `CellRect` `value` (a record, or A1 text resolved on the active sheet) as a record. */
function requireRect(raw, value, label) {
  return requireObject(normalizeAddress(raw, 'CellRect', value, undefined, label), label);
}

/** The required `CellRect` record `value` with every coordinate given and checked. */
function requireRectFields(value, label) {
  requireObject(value, label);
  for (const field of RECT_FIELDS) requirePresent(value[field], `${label}.${field}`);
  return checkRangeFields('CellRect', value, label);
}

/** The required `SheetRect` record `value` with its sheet, rectangle and coordinates given; its sheet is unchecked. */
function requireSheetRectFields(value, label) {
  requireObject(value, label);
  requirePresent(value.sheet, `${label}.sheet`);
  requireRectFields(value.rect, `${label}.rect`);
  return value;
}

/** The text the required `value` (a `SheetRect`, or an A1 string resolved on `sheet`) is as a sheet-qualified reference. */
function sheetRectText(raw, value, sheet, label) {
  if (value === null || value === undefined) throw new TypeError(`${label} is required`);
  if (isObject(value)) requireSheetRectFields(value, label);
  const { sheet: at, rect } = normalizeAddress(raw, 'SheetRect', value, sheet, label);
  return raw.formatReference({ sheetName: raw.getSheetName(at), rect });
}

/** The raw `{ sheetName, rect }` of a stored reference text; `null` when it is empty or does not parse. */
function parseReferenceOrNull(raw, text) {
  if (typeof text !== 'string' || text === '') return null;
  try {
    return raw.parseReference(text);
  } catch (e) {
    if (e?.name === 'FormulonError' && e.parseError !== undefined) return null;
    throw e;
  }
}

/** The `SheetRect` a stored qualified reference text names; `null` when it is empty, unqualified or unparseable. */
function parseSheetRect(raw, text) {
  const ref = parseReferenceOrNull(raw, text);
  if (ref === null || ref.sheetName === null) return null;
  const sheet = raw.getSheetIndex(ref.sheetName);
  return sheet === null || sheet === undefined ? null : { sheet, rect: ref.rect };
}

/** The `SheetRect` a stored reference text names, unqualified text on `sheet`; `null` when it does not resolve. */
function parseSheetRectOn(raw, text, sheet) {
  const ref = parseReferenceOrNull(raw, text);
  if (ref === null) return null;
  if (ref.sheetName === null) return { sheet, rect: ref.rect };
  const at = raw.getSheetIndex(ref.sheetName);
  return at === null || at === undefined ? null : { sheet: at, rect: ref.rect };
}

/**
 * A plain copy of every field the raw layer would read from `record`: it reads through the prototype chain, so
 * a getter or a non-enumerable field counts as well as an own enumerable one. The facade's own symbol marks on a
 * record read back (a stored text that did not parse) go along, still non-enumerable.
 */
function readableCopy(record) {
  const out = {};
  for (let owner = record; owner !== null && owner !== Object.prototype; owner = Object.getPrototypeOf(owner)) {
    for (const key of Object.getOwnPropertyNames(owner)) {
      if (key !== 'constructor' && !Object.hasOwn(out, key)) out[key] = record[key];
    }
  }
  for (const mark of Object.getOwnPropertySymbols(record)) Object.defineProperty(out, mark, { value: record[mark] });
  return out;
}

/**
 * `record` (of input record `type`) in raw form, by `RECORD_RANGE_FIELDS`: a `CellRect` field takes an
 * unqualified A1 range, a `CellRect[]` field an array of them or one string, a `SheetRect` field a qualified
 * range (an unqualified one resolves on `sheet`), a `CellAddress` field one A1 cell (read as `{ row, col }`) and a
 * nested record its own fields. Anything but an object passes as it is.
 * `label` words the errors: a field `f` is `<label>.f`.
 */
function normalizeRecordRanges(raw, record, type, sheet, label) {
  const schema = RECORD_RANGE_FIELDS[type];
  if (schema === undefined || !isObject(record)) return record;
  let out = record;
  for (const [field, kind] of Object.entries(schema)) {
    const value = record[field];
    const next = normalizeAddress(raw, kind, value, sheet, `${label}.${field}`);
    if (next !== value) {
      if (out === record) out = readableCopy(record);
      out[field] = next;
    }
  }
  return out;
}

// The arguments `TYPED_ARGS` lists for `where`, in raw form.
function normalizeTypedArgs(raw, sheet, where, typed, args) {
  let out = args;
  for (const [at, kind] of typed) {
    const value = args[at];
    const next = normalizeAddress(raw, kind, value, sheet, argLabel(where, at));
    if (next !== value) {
      if (out === args) out = [...args];
      out[at] = next;
    }
  }
  return out;
}

// `args` with each omitted `DEFAULT_ARGS` slot filled.
function fillDefaults(defaults, args) {
  let out = args;
  for (const [at, value] of defaults) {
    if (args[at] !== undefined) continue;
    if (out === args) out = [...args];
    out[at] = value;
  }
  return out;
}

// Whether `text` reads as one unqualified A1 cell (`"T2"`), which a table name may not be.
function namesACell(raw, text) {
  let ref;
  try {
    ref = raw.parseReference(text);
  } catch (e) {
    if (e?.name === 'FormulonError' && e.parseError !== undefined) return false;
    throw e;
  }
  if (ref.sheetName !== null) return false;
  const { rect } = ref;
  return rect.firstRow === rect.lastRow && rect.firstCol === rect.lastCol;
}

// The `Pivot` methods whose first argument is a `PivotFieldRef`.
const PIVOT_FIELD_ARGUMENTS = Object.freeze([
  'getField',
  'updateField',
  'setFieldAxis',
  'listFieldItems',
  'getFieldItem',
  'updateFieldItem',
  'addFieldItem',
  'clearFieldItems',
  'setFieldSubtotalFunctions',
  'setFieldDateGroup',
  'getFieldDateGroup',
  'setFieldNumericGroup',
  'getFieldNumericGroup',
  'getDataFieldDefaultName',
]);

// The `PivotCache` methods taking a `PivotFieldRef`, with its argument position.
const PIVOT_CACHE_FIELD_ARGUMENTS = Object.freeze([
  ['setCalculatedFieldFormula', 0],
  ['removeCalculatedField', 0],
  ['addCalculatedItem', 0],
  ['listFieldSharedItems', 0],
  ['addFieldSharedItem', 0],
  ['clearFieldSharedItems', 0],
  ['getRecordValue', 1],
  ['setRecordValue', 1],
]);

/** The field index a `PivotFieldRef` names: a number is the index, a string the source name the engine resolves. */
function pivotFieldIndex(raw, sheet, pivot, ref, label) {
  if (typeof ref === 'number') return requireIndex(ref, label, 'position');
  return cacheFieldIndex(raw, raw.getPivotCacheId(sheet, pivot), ref, label);
}

/** `pivotFieldIndex` against the fields of the cache `cacheId`. */
function cacheFieldIndex(raw, cacheId, ref, label) {
  if (typeof ref === 'number') return requireIndex(ref, label, 'position');
  if (typeof ref !== 'string') throw new TypeError(`${label} must be a field index or a field source name`);
  const index = raw.getPivotCacheFieldIndex(cacheId, ref);
  if (index !== null) return index;
  throw new FormulonError(StatusCode.NotFound, `${label} names no field`, memberContext(labelPath(label), ref));
}

/** `patch` with its `ranges` (A1 text or rectangles) as `CellRect`s. */
function withRanges(raw, where, patch) {
  const label = recordLabel(where, ['ranges']);
  return { ...patch, ranges: normalizeAddress(raw, 'CellRect[]', patch.ranges, undefined, label) };
}

/**
 * The index form of a call whose `*Ref` argument (`REF_ARGS`) may be a string or
 * a handle: a string is the element the engine's name resolver finds for it
 * (`find`), on every call; a handle is its element's current index
 * (`handleIndex`, undefined for a value that is not one). A kind without a `REF_KINDS` entry (a pivot cache, keyed by
 * id) has no name form and is left to the method.
 */
function resolveRef(raw, sheet, where, [at, kind], args, handleIndex) {
  const value = args[at];
  const spec = REF_KINDS[kind];
  if (spec === undefined || (typeof value === 'number' && spec.keyed !== true)) return args;
  const label = argLabel(where, at);
  if (spec.keyed === true) {
    if (typeof value === 'string') return args;
    if (typeof value !== 'number') throw new TypeError(`${label} must be a position or a ${spec.noun}`);
    requireIndex(value, label, 'position');
    if (spec.count === undefined) return args;
    const count = spec.count(raw, sheet);
    if (value >= count) {
      throw new FormulonError(
        StatusCode.IndexOutOfRange,
        `${label} ${value} ${pastCount(count, 'item')}`,
        `${labelPath(label)}=${value} count=${count}`,
      );
    }
    if (spec.key === undefined) return args;
    const out = [...args];
    out[at] = spec.key(raw, sheet, value);
    return out;
  }
  const out = [...args];
  if (typeof value !== 'string') {
    const index = spec.handle === undefined ? undefined : handleIndex(kind, value, label);
    if (index === undefined) {
      const handle = spec.handle === undefined ? '' : ` or a ${spec.handle}`;
      throw new TypeError(`${label} must be an index, a ${spec.noun}${handle}`);
    }
    out[at] = index;
    return out;
  }
  const found = spec.find(raw, sheet, value);
  if (found !== null) {
    out[at] = found;
    return out;
  }
  throw new FormulonError(StatusCode.NotFound, `${label} names no ${kind}`, memberContext(labelPath(label), value));
}

/**
 * `patch` without each flag `x` it passes back beside `xStated: false` at the
 * value the current record (`read()`) reads while `x` is unstated there too, so
 * that `set(get())` leaves an unstated flag unstated.
 */
function withoutUnstated(patch, read) {
  if (!isObject(patch)) return patch;
  const unstated = Object.keys(patch).filter((key) => key.endsWith('Stated') && patch[key] === false);
  if (unstated.length === 0) return patch;
  const current = read();
  const out = { ...patch };
  for (const key of unstated) {
    const field = key.slice(0, -'Stated'.length);
    if (current[key] === false && out[field] === current[field]) delete out[field];
  }
  return out;
}

// The key tables of a patch argument and of an input record argument.
const PATCH_TABLES = Object.freeze({ keys: PATCH_KEYS, nested: PATCH_NESTED_KEYS });
const INPUT_TABLES = Object.freeze({ keys: INPUT_KEYS, nested: INPUT_NESTED_KEYS });

/**
 * Throws `TypeError: <where> <path> has no field <key>` for a key that
 * neither the type of `where` (`Class.method`) nor its getter's record
 * declares (`tables.keys`), and, at each path `tables.nested` lists, for a
 * key of the object there outside its list (a path segment ending in `[]`
 * names each element of an array); `undefined` is ignored. `source` names the table entry when
 * `where` words the error for a method whose record is the entry's twin.
 */
function refuseUnknownKeys(where, patch, source = where, tables = PATCH_TABLES) {
  const [position, keys] = tableEntry(tables.keys, source);
  const nested = tableEntry(tables.nested, source) ?? {};
  const visit = (value, accepted, prefix, trail) => {
    for (const [key, item] of Object.entries(value)) {
      if (item === undefined) continue;
      const path = `${prefix}${key}`;
      if (!accepted.includes(key)) throw new TypeError(`${trail} has no field ${key}`);
      // A plain `Color` is a valid paint colour; only a `DrawingColor`-shaped record has keys to check.
      if (Object.hasOwn(nested, path) && isObject(item) && !(PAINT_COLOR_PATH.test(path) && isPlainColor(item)))
        visit(item, nested[path], `${path}.`, `${trail}.${key}`);
      const each = `${path}[]`;
      if (Object.hasOwn(nested, each) && Array.isArray(item)) {
        for (const [i, element] of item.entries()) {
          if (isObject(element)) visit(element, nested[each], `${each}.`, `${trail}.${key}[${i}]`);
        }
      }
    }
  };
  visit(patch, keys, '', argLabel(where, position));
}

/** Refuses a key outside the input record of `where` (`INPUT_KEYS`) that `value` is; anything but an object passes. */
function refuseUnknownInputKeys(where, value) {
  if (isObject(value)) refuseUnknownKeys(where, value, where, INPUT_TABLES);
}

/**
 * The null rule of a patch of `source`: `null` is refused on every top-level key outside `nullable` (the
 * clearable keys) except a read-only one, which is ignored.
 */
function refuseNullKeys(where, patch, nullable, source = where) {
  const readOnly = tableEntry(READ_ONLY_KEYS, source) ?? [];
  for (const [key, value] of Object.entries(patch)) {
    if (value !== null || readOnly.includes(key) || Object.hasOwn(nullable, key)) continue;
    throw new TypeError(`${recordLabel(where, [key], source)} must not be null`);
  }
}

/**
 * Checks a hand-written patch of `where` (`Class.method`): an object whose keys are in `PATCH_KEYS`, where
 * `null` is refused except on a key of `nullable` (default `PATCH_NULLABLE`), and each typed value has its type.
 */
function checkPatch(where, patch, fields, nullable, source = where) {
  nullable ??= tableEntry(PATCH_NULLABLE, source) ?? {};
  requireObject(patch, argLabel(where, tableEntry(PATCH_KEYS, source)[0]));
  refuseUnknownKeys(where, patch, source);
  refuseNullKeys(where, patch, nullable, source);
  for (const [key, value] of Object.entries(patch)) {
    const type = fields[key] ?? nullable[key];
    if (value === undefined || value === null || type === undefined) continue;
    const mismatch =
      type === 'array' ? !Array.isArray(value) : type === 'object' ? !isObject(value) : typeof value !== type;
    if (mismatch) throw new TypeError(`${recordLabel(where, [key], source)} must be ${typeNoun(type)}`);
  }
  return patch;
}

/** `record` without the keys of `fields` it gives as `null`: a whole-record setter reads `null` there as omitted. */
function withoutNulls(record, fields) {
  if (!isObject(record)) return record;
  return Object.fromEntries(
    Object.entries(record).filter(([key, value]) => value !== null || !Object.hasOwn(fields, key)),
  );
}

/** The keys of `patch` a hand-written setter applies: those of `fields` and `nullable` it gives. */
function appliedFields(patch, fields, nullable = {}) {
  const out = {};
  for (const [key, value] of Object.entries(patch)) {
    if (value !== undefined && (Object.hasOwn(fields, key) || Object.hasOwn(nullable, key))) out[key] = value;
  }
  return out;
}

/**
 * Refuses a key outside `PATCH_KEYS` for `where` (`Class.method`), `null` on a top-level key outside `nullable`
 * and `null` on a dotted nested field of `fields` (`TypeError: <where> <path> must not be null`). A non-object
 * patch is left to the raw method.
 */
function checkForwardedPatch(where, patch, fields = {}, nullable = tableEntry(PATCH_NULLABLE, where) ?? {}) {
  if (!isObject(patch)) return;
  refuseUnknownKeys(where, patch);
  refuseNullKeys(where, patch, nullable);
  for (const field of Object.keys(fields)) {
    const [head, tail] = field.split('.');
    if (tail !== undefined && isObject(patch[head]) && patch[head][tail] === null) {
      throw new TypeError(`${recordLabel(where, [field])} must not be null`);
    }
  }
}

/**
 * The positional `[cursor?, limit?]` the raw paging calls take, from a `PageOptions` argument at `position`: an
 * omitted or `null` key is left to the engine, whose maximum page a limit of 0 asks for.
 */
function pageArguments(where, position, options) {
  if (options === undefined || options === null) return [];
  const label = argLabel(where, position);
  requireObject(options, label);
  refuseOtherKeys(label, options, ['cursor', 'limit']);
  const cursor = options.cursor ?? undefined;
  const limit = options.limit ?? undefined;
  if (cursor !== undefined) {
    requireNumber(cursor, `${label}.cursor`);
    if (!Number.isInteger(cursor)) throw new RangeError(`${label}.cursor must be an integer`);
    if (cursor < 0) {
      throw new FormulonError(
        StatusCode.InvalidArgument,
        `${label}.cursor must not be negative`,
        `${labelPath(label)}.cursor=${cursor}`,
      );
    }
    if (cursor > Number.MAX_SAFE_INTEGER) throw new RangeError(`${label}.cursor is too large`);
  }
  if (limit !== undefined) requireIndex(limit, `${label}.limit`, 'quantity');
  if (limit === undefined) return cursor === undefined ? [] : [cursor];
  return [cursor ?? 0, limit];
}

function geometryMode(mode, where, position) {
  if (mode === undefined) return GeometryMode.Display;
  const label = argLabel(where, position);
  requireNumber(mode, label);
  if (!GEOMETRY_MODES.has(mode)) {
    throw new FormulonError(StatusCode.InvalidArgument, `${label} is not a GeometryMode`, `mode=${mode}`);
  }
  return mode;
}

/** The typed raw suffix and arguments for a pivot-cache value; `dateSerialOf(date)` is a `Date`'s serial. */
function cacheValue(where, position, value, dateSerialOf) {
  if (value === null) return ['Blank', []];
  // A `PivotCacheValue` read back: a date keeps its serial and its date flag.
  if (isObject(value) && typeof value.isDate === 'boolean' && Object.hasOwn(value, 'value')) {
    if (value.isDate && typeof value.value === 'number') return ['Date', [value.value]];
    return cacheValue(where, position, value.value, dateSerialOf);
  }
  if (value instanceof Date) return ['Date', [dateSerialOf(value)]];
  if (value instanceof ExcelError) return ['Error', [value.code]];
  switch (typeof value) {
    case 'number':
      return ['Number', [value]];
    case 'string':
      return ['Text', [value]];
    case 'boolean':
      return ['Bool', [value]];
    case 'object':
      if (value.kind === ValueKind.Error && typeof value.errorCode === 'number') return ['Error', [value.errorCode]];
      break;
  }
  throw new TypeError(`${argLabel(where, position)} must be a pivot cache value`);
}

// The payload field and its type of each scalar `Value` kind but Blank.
const SCALAR_VALUE_FIELDS = Object.freeze({
  [ValueKind.Number]: ['number', 'number'],
  [ValueKind.Bool]: ['boolean', 'boolean'],
  [ValueKind.Text]: ['text', 'string'],
  [ValueKind.Error]: ['errorCode', 'number'],
  [ValueKind.Picture]: ['pictureId', 'number'],
});

/** Throws unless `value` is something `Sheet.setValue` writes as one cell. */
function checkCellValue(value, label) {
  if (value === null || typeof value === 'string' || typeof value === 'boolean') return;
  if (value instanceof ExcelError || value instanceof ExcelPicture) return;
  if (value instanceof Date) {
    if (Number.isNaN(value.getTime())) throw new RangeError(`${label} must be a valid Date`);
    return;
  }
  let number = value;
  if (isObject(value)) {
    if (value.kind === ValueKind.Blank) return;
    const [field, type] = SCALAR_VALUE_FIELDS[value.kind] ?? [];
    if (field === undefined || typeof value[field] !== type) throw new TypeError(`${label} must be a cell value`);
    if (value.kind === ValueKind.Picture) {
      checkedPictureId(label, 'pictureId', value.pictureId);
      return;
    }
    if (value.kind !== ValueKind.Number) return;
    number = value.number;
  } else if (typeof value !== 'number') {
    throw new TypeError(`${label} must be a cell value`);
  }
  if (!Number.isFinite(number)) {
    throw new FormulonError(StatusCode.InvalidArgument, `${label} must be finite`, `${labelPath(label)}=${number}`);
  }
}

/** `error` with the cell `row` / `col` in its context, unless the context already names a row. */
function withCell(error, row, col) {
  if (error?.name !== 'FormulonError' || /(?:^| )row=/.test(error.context)) return error;
  const context = [error.context, `row=${row} col=${col}`].filter((part) => part !== '').join(' ');
  return new FormulonError(error.code, error.message, context, error.parseError);
}

/** The native form of a value a read returned; a reference or `LAMBDA` value never reaches a read. */
function nativeOf(value) {
  if (value.kind === ValueKind.Ref || value.kind === ValueKind.Lambda) {
    throw new Error(`formulon: internal error: a read returned a value of kind ${value.kind}`);
  }
  return toNative(value);
}

/** A `RangeCell` from a raw cell entry. */
function rangeCell({ row, col, formula, value }) {
  return { row, col, formula, value: nativeOf(value), kind: value.kind };
}

const WHOLE_SHEET = Object.freeze({ firstRow: 0, firstCol: 0, lastRow: GRID_ROWS - 1, lastCol: GRID_COLS - 1 });
// The cells one `iterRows` block reads: one `getCellsInRange` page.
const ITER_ROWS_CELLS = 65536;
const MS_PER_DAY = 86400000;
const DATE_FORMAT = 'm/d/yyyy';
const DATE_TIME_FORMAT = 'm/d/yyyy h:mm';
// The built-in number formats the en-US codes above name.
const BUILTIN_NUM_FMT_IDS = Object.freeze({ [DATE_FORMAT]: 14, [DATE_TIME_FORMAT]: 22 });
// The `date_format` values of a block write entry (`fm_cell_date_format_t`) for a date and a date with a time.
const BLOCK_DATE_FORMAT = Object.freeze({ date: 1, dateTime: 2 });

/**
 * A `CivilTime` from a date-time input: a civil record needs `year`, `month` and `day` (`null` is a missing one)
 * and takes 0 for an omitted time of day; a `Date` is read through its local getters, or its UTC getters under
 * `utc` (milliseconds dropped), and an Invalid Date is a `RangeError`. `where` and `param` (the argument's path)
 * word the errors.
 */
function toCivil(input, where, param, { utc = false } = {}) {
  const label = `${where} ${param}`;
  if (input instanceof Date) {
    if (Number.isNaN(input.getTime())) throw new RangeError(`${label} must be a valid Date`);
    return utc
      ? {
          year: input.getUTCFullYear(),
          month: input.getUTCMonth() + 1,
          day: input.getUTCDate(),
          hour: input.getUTCHours(),
          minute: input.getUTCMinutes(),
          second: input.getUTCSeconds(),
        }
      : {
          year: input.getFullYear(),
          month: input.getMonth() + 1,
          day: input.getDate(),
          hour: input.getHours(),
          minute: input.getMinutes(),
          second: input.getSeconds(),
        };
  }
  requireObject(input, label);
  for (const [key, value] of Object.entries(input)) {
    if (value !== undefined && !CIVIL_FIELDS.includes(key)) throw new TypeError(`${label} has no field ${key}`);
  }
  const civil = {};
  for (const field of CIVIL_FIELDS) {
    const value = input[field];
    if (CIVIL_DATE_FIELDS.includes(field)) requirePresent(value, `${label}.${field}`);
    civil[field] = value == null ? 0 : requireInteger(value, `${label}.${field}`);
  }
  return civil;
}

/** The serial of `civil` under the date system `date1904`. */
const civilSerial = (runtime, civil, date1904) => runtime.convertCivilToSerial(civil, date1904);

/** The serial of a date-time input under the date system `date1904`. */
const dateInputSerial = (runtime, input, date1904, where, param) =>
  civilSerial(runtime, toCivil(input, where, param), date1904);

/** The `YYYY-MM-DDTHH:MM:SS.00` stamp of a civil time, as the C threaded comment carries `created`. */
function civilStamp(civil) {
  const pad = (value, width) => String(value).padStart(width, '0');
  const date = `${pad(civil.year, 4)}-${pad(civil.month, 2)}-${pad(civil.day, 2)}`;
  return `${date}T${pad(civil.hour, 2)}:${pad(civil.minute, 2)}:${pad(civil.second, 2)}.00`;
}

/** The `CivilTime` a C threaded-comment stamp names, hundredths dropped; `null` when it names none. */
function stampCivil(text) {
  const match = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})/.exec(text);
  if (match === null) return null;
  const [year, month, day, hour, minute, second] = match.slice(1).map(Number);
  return { year, month, day, hour, minute, second };
}

/** Throws `TypeError: <label> has no field <key>` for a key of `object` outside `accepted`. */
function refuseOtherKeys(label, object, accepted) {
  for (const [key, value] of Object.entries(object)) {
    if (value !== undefined && !accepted.includes(key)) throw new TypeError(`${label} has no field ${key}`);
  }
}

/**
 * The serial of `date`'s local fields under the date system `date1904`, and whether it has a time of day. The
 * engine converts the calendar date; the time of day is added here.
 */
function dateSerial(runtime, date, date1904, where) {
  if (Number.isNaN(date.getTime())) throw new RangeError(`${where} must be a valid Date`);
  const civil = {
    year: date.getFullYear(),
    month: date.getMonth() + 1,
    day: date.getDate(),
    hour: 0,
    minute: 0,
    second: 0,
  };
  const seconds = date.getHours() * 3600 + date.getMinutes() * 60 + date.getSeconds();
  const ms = date.getMilliseconds();
  const serial = runtime.convertCivilToSerial(civil, date1904) + seconds / 86400 + ms / MS_PER_DAY;
  return [serial, seconds !== 0 || ms !== 0];
}

/**
 * The block-write entry `Sheet.setValue` would make of `value`: a string starting with `=` is a formula, a `Date`
 * its serial with the date format a General cell takes, anything else its tagged `Value`.
 */
function blockEntry(runtime, raw, value, label) {
  if (typeof value === 'string' && value.startsWith('=')) return { formula: value };
  if (value instanceof Date) {
    const [serial, timed] = dateSerial(runtime, value, raw.getDate1904(), label);
    return {
      value: { kind: ValueKind.Number, number: serial },
      dateFormat: timed ? BLOCK_DATE_FORMAT.dateTime : BLOCK_DATE_FORMAT.date,
    };
  }
  return { value: valueRecord(runtime, raw, value, label) };
}

/**
 * The tagged `Value` that the cell-value argument `value` (labelled `label`) stands for: a string is always text and
 * a `Date` its serial under the workbook's date system.
 */
function valueRecord(runtime, raw, value, label) {
  checkCellValue(value, label);
  if (value === null) return BLANK;
  if (typeof value === 'number') return { kind: ValueKind.Number, number: value };
  if (typeof value === 'string') return { kind: ValueKind.Text, text: value };
  if (typeof value === 'boolean') return { kind: ValueKind.Bool, boolean: value };
  if (value instanceof ExcelError) return { kind: ValueKind.Error, errorCode: value.code };
  if (value instanceof ExcelPicture) return { kind: ValueKind.Picture, pictureId: value.pictureId };
  if (value instanceof Date) {
    return { kind: ValueKind.Number, number: dateSerial(runtime, value, raw.getDate1904(), label)[0] };
  }
  return value;
}

// @limit: engine
const MAX_HOST_FUNCTION_ARRAY_CELLS = 1 << 24;

function hostFunctionInput(input) {
  const label = argLabel('Workbook.addHostFunction', 0);
  requireObject(input, label);
  refuseOtherKeys(label, input, [
    'name',
    'description',
    'params',
    'repeatingCount',
    'recalcAlways',
    'mode',
    // Read records are valid inputs. These computed fields are ignored on registration.
    'minArity',
    'maxArity',
  ]);
  const name = requireString(input.name, `${label}.name`);
  const description = input.description == null ? null : requireString(input.description, `${label}.description`);
  const paramInputs = input.params == null ? [] : requireArray(input.params, `${label}.params`);
  const params = Array.from(paramInputs, (param, i) => {
    const paramLabel = `${label}.params[${i}]`;
    requireElementObject(param, paramLabel);
    refuseOtherKeys(paramLabel, param, ['name', 'description', 'kind', 'optional']);
    const paramName = requireString(param.name, `${paramLabel}.name`);
    const paramDescription =
      param.description == null ? null : requireString(param.description, `${paramLabel}.description`);
    const kind =
      param.kind == null
        ? HostParamKind.Value
        : requireOrdinal(param.kind, `${paramLabel}.kind`, HostParamKind, 'HostParamKind');
    const optional = param.optional == null ? false : requireBoolean(param.optional, `${paramLabel}.optional`);
    return { name: paramName, description: paramDescription, kind, optional };
  });
  const repeatingCount =
    input.repeatingCount == null ? 0 : requireIndex(input.repeatingCount, `${label}.repeatingCount`, 'quantity');
  const recalcAlways = input.recalcAlways == null ? false : requireBoolean(input.recalcAlways, `${label}.recalcAlways`);
  const mode =
    input.mode == null
      ? HostFunctionMode.Sync
      : requireOrdinal(input.mode, `${label}.mode`, HostFunctionMode, 'HostFunctionMode');
  return { name, description, params, repeatingCount, recalcAlways, mode };
}

/** A scalar tagged value returned by a synchronous host callback. */
function hostFunctionScalarResult(runtime, value, dateReader, label) {
  if (value === undefined || value === null) return BLANK;
  if (typeof value === 'number') {
    if (!Number.isFinite(value)) return { kind: ValueKind.Error, errorCode: ErrorCode.Num };
  }
  if (
    isObject(value) &&
    value.kind === ValueKind.Number &&
    typeof value.number === 'number' &&
    !Number.isFinite(value.number)
  ) {
    return { kind: ValueKind.Error, errorCode: ErrorCode.Num };
  }
  return valueRecord(runtime, dateReader, value, label);
}

/** A rectangular tagged array returned by a callback; checks the complete shape before converting any cell. */
function hostFunctionArrayResult(runtime, rows, dateReader, label) {
  if (!Array.isArray(rows)) throw new TypeError(`${label} must be a rectangular array`);
  const rowCount = rows.length;
  const columnCount = rowCount === 0 ? 0 : Array.isArray(rows[0]) ? rows[0].length : -1;
  for (const row of rows) {
    if (!Array.isArray(row) || row.length !== columnCount) {
      throw new TypeError(`${label} must be a rectangular array`);
    }
  }
  if (rowCount > GRID_ROWS || columnCount > GRID_COLS) {
    throw new FormulonError(StatusCode.InvalidArgument, `${label} exceeds the grid`, '');
  }
  if (rowCount === 0 || columnCount === 0) return Array.from(rows, (row) => Array.from(row));
  if (rowCount * columnCount > MAX_HOST_FUNCTION_ARRAY_CELLS) {
    throw new FormulonError(StatusCode.SecurityResourceLimit, `${label} exceeds the array result limit`, '');
  }
  return Array.from(rows, (row, r) =>
    Array.from(row, (value, c) => hostFunctionScalarResult(runtime, value, dateReader, `${label}[${r}][${c}]`)),
  );
}

/** Public callback result converted to the raw tagged representation. */
function hostFunctionResult(runtime, value, date1904, label) {
  const dateReader = { getDate1904: () => date1904 };
  if (Array.isArray(value)) return hostFunctionArrayResult(runtime, value, dateReader, label);
  return hostFunctionScalarResult(runtime, value, dateReader, label);
}

function hostFunctionRecord(record) {
  return {
    name: record.name,
    description: record.description,
    params: record.params.map(({ name, description, kind, optional }) => ({
      name,
      description,
      kind,
      optional,
    })),
    repeatingCount: record.repeatingCount,
    minArity: record.minArity,
    maxArity: record.maxArity,
    recalcAlways: record.recalcAlways,
    mode: record.mode,
  };
}

function hostFunctionGrid(rows, label) {
  requireArray(rows, label);
  return Array.from(rows, (row, r) => {
    requireElementArray(row, `${label}[${r}]`);
    return Array.from(row, nativeOf);
  });
}

function hostFunctionReference(value, label) {
  requireObject(value, label);
  requireArray(value.areas, `${label}.areas`);
  return {
    areas: value.areas.map((area, i) => {
      const areaLabel = `${label}.areas[${i}]`;
      requireElementObject(area, areaLabel);
      requireObject(area.range, `${areaLabel}.range`);
      requireObject(area.range.rect, `${areaLabel}.range.rect`);
      return {
        range: {
          sheet: area.range.sheet,
          rect: {
            firstRow: area.range.rect.firstRow,
            firstCol: area.range.rect.firstCol,
            lastRow: area.range.rect.lastRow,
            lastCol: area.range.rect.lastCol,
          },
        },
        sheetName: area.sheetName,
        values: hostFunctionGrid(area.values, `${areaLabel}.values`),
      };
    }),
  };
}

function hostFunctionArgument(value, kind, label) {
  if (value === undefined) return undefined;
  if (kind === HostParamKind.Reference) return hostFunctionReference(value, label);
  if (kind === HostParamKind.Array) return hostFunctionGrid(value, label);
  return nativeOf(value);
}

function hostFailureMessage(error) {
  try {
    const message = typeof error === 'string' ? error : error?.message;
    return typeof message === 'string' && message !== '' ? message : null;
  } catch {
    return null;
  }
}

// The log events of failures the facade alone observes, each with the message used when the error carries none.
const HOST_FACADE_FAILURES = Object.freeze({
  'binding.host_result_listener.failed': 'host result listener failed',
  'binding.host_function.cancel_listener_failed': 'host function cancel listener failed',
  'binding.host_function.settlement_failed': 'host function settlement failed',
});

// Logs `event` at warn level; `name` (the host function) is `null` for a failure no host function owns.
function reportHostListenerFailure(settings, event, name, error) {
  const { level, sink, fallback } = settings;
  if (level > LogLevel.Warn) return;
  try {
    const record = {
      level: LogLevel.Warn,
      event,
      ...(name === null ? {} : { function: name }),
      message: hostFailureMessage(error) ?? HOST_FACADE_FAILURES[event],
    };
    const result = sink === null ? fallback(JSON.stringify({ ...record, level: 'warn' })) : sink(record);
    if (isHostThenable(result)) void Promise.resolve(result).catch(() => {});
  } catch {
    // A faulty sink cannot interrupt other deliveries.
  }
}

function runHostListener(listener, logSettings, event, name) {
  try {
    const result = listener();
    if (isHostThenable(result)) {
      void Promise.resolve(result).catch((error) => reportHostListenerFailure(logSettings, event, name, error));
    }
  } catch (error) {
    reportHostListenerFailure(logSettings, event, name, error);
  }
}

function queueHostResultNotification(owner) {
  if (owner.notificationQueued) return;
  owner.notificationQueued = true;
  const ownerRef = new WeakRef(owner);
  queueMicrotask(() => {
    const current = ownerRef.deref();
    if (current === undefined) return;
    current.notificationQueued = false;
    const listener = current.listener;
    if (current.raw !== null && listener !== null) {
      runHostListener(listener, current.logSettings, 'binding.host_result_listener.failed', null);
    }
  });
}

function queueHostCancellation(state) {
  if (state.cancelQueued || state.cancelDelivered) return;
  state.cancelQueued = true;
  queueMicrotask(() => {
    state.cancelQueued = false;
    const listener = state.cancelListener;
    if (listener === null) return;
    state.cancelDelivered = true;
    state.cancelListener = null;
    runHostListener(listener, state.logSettings, 'binding.host_function.cancel_listener_failed', state.name);
  });
}

function isHostThenable(value) {
  return (
    value !== null && (typeof value === 'object' || typeof value === 'function') && typeof value.then === 'function'
  );
}

function finishHostCall(state) {
  state.postable = false;
  state.finished = true;
  state.cancelListener = null;
}

function postHostDelivery(registration, state, value, final, failed = false) {
  if (!state.postable || registration === undefined) return;
  const owner = registration.owner.deref();
  if (owner === undefined || owner.raw === null) return;
  try {
    if (failed) owner.raw.postHostFailure(state.token, value);
    else owner.raw.postHostResult(state.token, value, final);
  } catch (error) {
    if (error instanceof FormulonError && error.code === StatusCode.NotFound) {
      // Native cancellation can be queued already. Keep its route until delivery.
      state.postable = false;
      return;
    }
    throw error;
  }
  if (final) {
    registration.calls.delete(state.token);
    finishHostCall(state);
  }
  queueHostResultNotification(owner);
}

const HOST_FUNCTION_RESULT_LABEL = 'host function callback result';

function settleHostPromise(registrationRef, token, settled, fulfilled) {
  const registration = registrationRef.deref();
  const state = registration?.calls.get(token);
  if (state?.postable !== true) return;
  let failure = settled;
  if (fulfilled) {
    try {
      const value = hostFunctionResult(state.runtime, settled, state.date1904, HOST_FUNCTION_RESULT_LABEL);
      postHostDelivery(registration, state, value, true);
      return;
    } catch (error) {
      failure = error;
    }
  }
  const message = hostFailureMessage(failure);
  try {
    postHostDelivery(registration, state, message, true, true);
  } catch (error) {
    reportHostListenerFailure(state.logSettings, 'binding.host_function.settlement_failed', state.name, error);
    if (message === null) return;
    try {
      // `null` takes the engine's default diagnostic, so a refused message still ends the call.
      postHostDelivery(registration, state, null, true, true);
    } catch (retryError) {
      reportHostListenerFailure(state.logSettings, 'binding.host_function.settlement_failed', state.name, retryError);
    }
  }
}

// Promise handlers retain only the token and weak registration route.
function observeHostPromise(result, registrationRef, token) {
  void Promise.resolve(result).then(
    (value) => settleHostPromise(registrationRef, token, value, true),
    (error) => settleHostPromise(registrationRef, token, error, false),
  );
}

function requireStreamHostCall(mode, where) {
  if (mode !== HostFunctionMode.Stream) {
    throw new FormulonError(StatusCode.PreconditionFailed, argumentMessage(where, '', 'requires a STREAM host call'));
  }
}

function makeHostCall(caller, mode, state, registrationRef) {
  const syncCaller =
    mode === HostFunctionMode.Sync && caller != null
      ? { sheetIndex: caller.sheetIndex, cell: { row: caller.cell.row, col: caller.cell.col } }
      : null;
  return {
    get caller() {
      return syncCaller;
    },
    emit(value) {
      requireStreamHostCall(mode, 'HostCall.emit');
      const converted = hostFunctionResult(state.runtime, value, state.date1904, 'HostCall.emit value');
      postHostDelivery(registrationRef.deref(), state, converted, false);
    },
    end() {
      requireStreamHostCall(mode, 'HostCall.end');
      postHostDelivery(registrationRef.deref(), state, null, true);
    },
    setCancelListener(listener) {
      const where = 'HostCall.setCancelListener';
      if (mode === HostFunctionMode.Sync) {
        throw new FormulonError(
          StatusCode.PreconditionFailed,
          argumentMessage(where, '', 'requires an ASYNC or STREAM host call'),
        );
      }
      if (listener !== null && typeof listener !== 'function') {
        throw new TypeError(argumentMessage(where, 'listener', 'must be a function'));
      }
      if (state.finished || state.cancelDelivered) return;
      state.cancelListener = listener;
      if (state.cancelled) queueHostCancellation(state);
    },
  };
}

function startHostCall(call, registration, state) {
  state.token = call.createToken();
  state.postable = true;
  registration.calls.set(state.token, state);
}

function makeHostRegistration(runtime, callback, input, ownerRef, logSettings) {
  const { mode, name, repeatingCount } = input;
  const paramKinds = input.params.map((param) => param.kind);
  const registration = { owner: ownerRef, calls: new Map() };
  const registrationRef = new WeakRef(registration);
  const invoke = (call, ...args) => {
    HOST_FUNCTION_CALLBACK_STATE.depth++;
    try {
      const count = Math.max(args.length, paramKinds.length);
      const callbackArgs = new Array(count);
      for (let i = 0; i < count; i++) {
        let kind = paramKinds[i];
        if (kind === undefined && repeatingCount > 0) {
          const repeatStart = paramKinds.length - repeatingCount;
          kind = paramKinds[repeatStart + ((i - paramKinds.length) % repeatingCount)];
        }
        callbackArgs[i] = hostFunctionArgument(args[i], kind, `Workbook.addHostFunction callback args[${i}]`);
      }
      const state = {
        runtime,
        name,
        logSettings,
        date1904: call.date1904,
        token: null,
        postable: false,
        finished: false,
        cancelled: false,
        cancelListener: null,
        cancelQueued: false,
        cancelDelivered: false,
      };
      if (mode === HostFunctionMode.Stream) startHostCall(call, registration, state);
      try {
        const result = callback(makeHostCall(call.caller, mode, state, registrationRef), ...callbackArgs);
        const thenable = isHostThenable(result);
        if (mode === HostFunctionMode.Async && thenable) {
          try {
            startHostCall(call, registration, state);
          } catch (error) {
            void Promise.resolve(result).catch(() => {});
            throw error;
          }
          observeHostPromise(result, registrationRef, state.token);
          return undefined;
        }
        if (thenable) void Promise.resolve(result).catch(() => {});
        if (mode === HostFunctionMode.Stream) {
          if (result !== undefined)
            throw new TypeError(`${HOST_FUNCTION_RESULT_LABEL} must be undefined in STREAM mode`);
          return undefined;
        }
        if (thenable) throw new TypeError(`${HOST_FUNCTION_RESULT_LABEL} must not be a Promise in SYNC mode`);
        return hostFunctionResult(runtime, result, state.date1904, HOST_FUNCTION_RESULT_LABEL);
      } finally {
        if (state.token === null) finishHostCall(state);
      }
    } finally {
      HOST_FUNCTION_CALLBACK_STATE.depth--;
    }
  };
  const cancel =
    mode === HostFunctionMode.Sync
      ? null
      : (token) => {
          const state = registration.calls.get(token);
          if (state === undefined) return;
          registration.calls.delete(token);
          state.postable = false;
          state.cancelled = true;
          queueHostCancellation(state);
        };
  return { invoke, cancel };
}

/**
 * The `Date` whose local wall-clock fields equal the civil fields of `serial` under the date system `date1904`,
 * rounded to the millisecond. A local time that does not exist (a DST gap) resolves as `new Date(y, m, d, h, mi, s)`
 * does: it moves forward by the length of the gap; a time that exists is never shifted.
 */
function serialDate(runtime, serial, date1904) {
  let days = Math.floor(serial);
  let ms = Math.round((serial - days) * MS_PER_DAY);
  if (ms === MS_PER_DAY) {
    days += 1;
    ms = 0;
  }
  const { year, month, day } = runtime.convertSerialToCivil(days, date1904);
  // Noon is the base so that setting the day never lands in a gap; the time of day is then set in one call.
  const date = new Date(2000, 0, 1, 12);
  date.setFullYear(year, month - 1, day);
  date.setHours(Math.floor(ms / 3600000), Math.floor(ms / 60000) % 60, Math.floor(ms / 1000) % 60, ms % 1000);
  return date;
}

// Record keys whose value is a `ColorInput`; a colour string there becomes a `Color`.
const CHART_SOURCE_KEYS = new Set(['name', 'categories', 'values', 'x', 'y', 'size']);

/**
 * A `ChartDataSourceFieldsInput` record as the raw layer reads it: the reference text of a `Ref` one, which needs its
 * `formula`; for a `None` one, `undefined` on `addSeries` (whose `null` clears), the record itself on a required
 * `updateSeries` key and `null` elsewhere; the record itself otherwise.
 * A field the kind does not use is not read; `path` names the record in the refusal.
 */
function chartSourceInput(source, path) {
  if (source.kind === ChartSourceKind.Ref) return requireString(source.formula, `${path}.formula`);
  if (source.kind !== ChartSourceKind.None) return source;
  if (path.startsWith('Chart.addSeries ')) return undefined;
  const key = path.slice(path.lastIndexOf('.') + 1);
  const omittable = !path.startsWith('Chart.updateSeries ') || Object.hasOwn(PATCH_NULLABLE['Chart.updateSeries'], key);
  return omittable ? null : source;
}

/**
 * The raw options `{ barDirection?, grouping? }` of a chart type write, `null` entries as omitted; a bar direction
 * on a type other than `Bar` is a `TypeError`.
 */
function chartTypeOptions(where, position, type, options) {
  const out = {};
  if (options === undefined || options === null) return out;
  const label = argLabel(where, position);
  requireObject(options, label);
  refuseOtherKeys(label, options, ['barDirection', 'grouping']);
  for (const key of ['barDirection', 'grouping']) if (present(options[key])) out[key] = options[key];
  if (out.barDirection !== undefined && type !== ChartPlotType.Bar) {
    throw new TypeError(`${label}.barDirection applies to the Bar type only`);
  }
  return out;
}

const COLOR_INPUT_KEYS = new Set([
  'color',
  'foreground',
  'background',
  'colors',
  'fill',
  'negativeFill',
  'border',
  'negativeBorder',
  'axisColor',
  'colorSeries',
  'colorNegative',
  'colorAxis',
  'colorMarkers',
  'colorFirst',
  'colorLast',
  'colorHigh',
  'colorLow',
  'fontColor',
  'base',
]);

// A chart or shape paint colour is a `DrawingColor` below the facade: a plain colour becomes `{ base }`.
const PAINT_PARENT = /\.(?:fill|line)$/;
const PAINT_COLOR_PATH = /(?:^|\.)(?:fill|line)\.color$/;
const isPlainColor = (value) => isObject(value) && !('base' in value) && 'kind' in value;

const asColor = (value, label) => (typeof value === 'string' ? formatColor(value, label) : value);

/** `value` with every colour string at a `COLOR_INPUT_KEYS` key as a `Color`; `value` itself when it has none. */
function colorInputs(value, label) {
  if (Array.isArray(value)) {
    let out = value;
    value.forEach((item, i) => {
      const next = colorInputs(item, `${label}[${i}]`);
      if (next !== item) {
        if (out === value) out = [...value];
        out[i] = next;
      }
    });
    return out;
  }
  if (!isPlainRecord(value)) return value;
  let out = value;
  for (const [key, item] of Object.entries(value)) {
    const path = `${label}.${key}`;
    let next;
    if (key === 'color' && PAINT_PARENT.test(label) && typeof item === 'string') next = { base: asColor(item, path) };
    else if (COLOR_INPUT_KEYS.has(key) && typeof item === 'string') next = formatColor(item, path);
    else if (key === 'colors' && Array.isArray(item)) next = item.map((c, i) => asColor(c, `${path}[${i}]`));
    else if (CHART_SOURCE_KEYS.has(key) && isObject(item) && typeof item.kind === 'number')
      next = chartSourceInput(item, path);
    else next = colorInputs(item, path);
    if (next !== item && !(Array.isArray(next) && next.every((c, i) => c === item[i]))) {
      if (out === value) out = { ...value };
      out[key] = next;
    }
  }
  return out;
}

/** `args` with the colour strings of its record arguments as `Color`s. */
function colorArgs(args, where) {
  let out = args;
  args.forEach((arg, i) => {
    const next = colorInputs(arg, argLabel(where, i));
    if (next !== arg) {
      if (out === args) out = [...args];
      out[i] = next;
    }
  });
  return out;
}

const SHEET_KIND_WORDS = Object.freeze({
  [SheetKind.Chartsheet]: 'chartsheet',
  [SheetKind.Dialogsheet]: 'dialogsheet',
  [SheetKind.Macrosheet]: 'macrosheet',
});

// Refuses a sheet that is not a worksheet in the words of the engine's own sheet-kind check.
function requireWorksheet(raw, sheet) {
  const kind = raw.getKind(sheet);
  if (kind === SheetKind.Worksheet) return;
  const word = SHEET_KIND_WORDS[kind] ?? 'sheet of another type';
  throw new FormulonError(
    StatusCode.InvalidArgument,
    `sheet_index is a ${word}, but this call needs a worksheet`,
    `sheet_index=${sheet} kind=${word}`,
  );
}

// Every populated cell of `rect`, read in pages.
function forEachCellIn(raw, sheet, rect, visit) {
  let page = raw.getCellsInRange(sheet, rect, 0);
  for (;;) {
    for (const cell of page.cells) visit(cell);
    if (page.nextCursor === null) return;
    page = raw.getCellsInRange(sheet, rect, page.nextCursor);
  }
}

function requireValueField(value, field, type, label) {
  if (typeof value[field] !== type) throw new TypeError(`${label}.${field} must be ${typeNoun(type)}`);
  return value[field];
}

// ---------------------------------------------------------------------------
// Cell formats: `Sheet.getCellFormat` / `Sheet.updateCellFormat` over the style
// records. tools/api/cell_format_cases.json pins the behaviour for the JS and
// Python facades alike.
// ---------------------------------------------------------------------------

const enumField = (table, nullable = false) => ({ kind: 'enum', max: Math.max(...Object.values(table)), nullable });
const FORMAT_BOOLEAN = Object.freeze({ kind: 'boolean' });
const FORMAT_FLAG = Object.freeze({ kind: 'boolean', nullable: true });
const FORMAT_COLOR = Object.freeze({ kind: 'color' });
const FORMAT_COLOR_OR_NULL = Object.freeze({ kind: 'color', nullable: true });
const FORMAT_SIDE = Object.freeze({ kind: 'side' });

// How each key of each group of a `CellFormatPatch` is checked; a nullable key
// takes `null` to clear the attribute. The accepted keys are `PATCH_NESTED_KEYS`.
const FORMAT_FIELDS = Object.freeze({
  font: {
    name: { kind: 'string', nullable: true },
    sizePt: { kind: 'size', nullable: true },
    bold: FORMAT_FLAG,
    italic: FORMAT_FLAG,
    strike: FORMAT_FLAG,
    outline: FORMAT_FLAG,
    shadow: FORMAT_FLAG,
    condense: FORMAT_FLAG,
    extend: FORMAT_FLAG,
    underline: enumField(UnderlineStyle),
    vertAlign: enumField(FontVerticalAlign),
    family: enumField(FontFamily, true),
    charset: { kind: 'enum', max: 255, nullable: true },
    scheme: enumField(FontScheme),
    color: FORMAT_COLOR_OR_NULL,
  },
  fill: {
    pattern: enumField(FillPattern),
    foreground: FORMAT_COLOR,
    background: FORMAT_COLOR,
    gradient: { kind: 'object', nullable: true },
  },
  border: {
    left: FORMAT_SIDE,
    right: FORMAT_SIDE,
    top: FORMAT_SIDE,
    bottom: FORMAT_SIDE,
    diagonal: FORMAT_SIDE,
    diagonalUp: FORMAT_BOOLEAN,
    diagonalDown: FORMAT_BOOLEAN,
  },
  side: { style: enumField(BorderStyle), color: FORMAT_COLOR },
  alignment: {
    horizontal: enumField(HorizontalAlign, true),
    vertical: enumField(VerticalAlign, true),
    wrapText: FORMAT_FLAG,
    shrinkToFit: FORMAT_FLAG,
    indent: { kind: 'int32', nullable: true },
    textRotation: { kind: 'int32', nullable: true },
    readingOrder: enumField(ReadingOrder, true),
    justifyLastLine: FORMAT_FLAG,
    relativeIndent: { kind: 'int32', nullable: true },
  },
  protection: { locked: FORMAT_FLAG, hidden: FORMAT_FLAG },
});

const COLOR_TEXT = /^#(?:[0-9a-fA-F]{6}|[0-9a-fA-F]{8})$/;
const INT32_MAX = 0x7fffffff;

function outOfRange(label, value) {
  return new FormulonError(StatusCode.InvalidArgument, `${label} is out of range`, `${labelPath(label)}=${value}`);
}

// A non-negative integer: a fraction or NaN is a RangeError, a negative number `InvalidArgument`.
function formatCount(value, label) {
  requireNumber(value, label);
  if (!Number.isInteger(value)) throw new RangeError(`${label} must be an integer`);
  if (value < 0)
    throw new FormulonError(
      StatusCode.InvalidArgument,
      `${label} must not be negative`,
      `${labelPath(label)}=${value}`,
    );
  return value;
}

const COLOR_FIELDS = Object.freeze(['kind', 'argb', 'theme', 'tint', 'indexed']);
/** The scheme colours of a theme (`a:clrScheme`): dk1, lt1, dk2, lt2, accent1 to accent6, hlink, folHlink. */
const THEME_COLOR_COUNT = 12;

/** A `ColorInput` as a `Color`: `#RRGGBB` (opaque) or `#AARRGGBB`, or a `Color` record. */
function formatColor(value, label) {
  if (typeof value === 'string') {
    if (!COLOR_TEXT.test(value)) throw new TypeError(`${label} must be "#RRGGBB" or "#AARRGGBB"`);
    const hex = value.length === 7 ? `FF${value.slice(1)}` : value.slice(1);
    return { kind: ColorKind.Rgb, argb: Number.parseInt(hex, 16), theme: 0, tint: 0, indexed: 0 };
  }
  if (!isObject(value)) throw new TypeError(`${label} must be a colour string or a Color`);
  for (const [key, item] of Object.entries(value)) {
    if (item !== undefined && !COLOR_FIELDS.includes(key)) throw new TypeError(`${label} has no field ${key}`);
  }
  const kind = formatCount(requirePresent(value.kind, `${label}.kind`), `${label}.kind`);
  if (kind > ColorKind.Auto) throw outOfRange(`${label}.kind`, kind);
  return value;
}

function formatValue(spec, value, label) {
  if (value === null) {
    if (spec.nullable) return null;
    throw new TypeError(`${label} must not be null`);
  }
  switch (spec.kind) {
    case 'string':
      return requireString(value, label);
    case 'boolean':
      return requireBoolean(value, label);
    case 'object':
      return requireObject(value, label);
    case 'color':
      return formatColor(value, label);
    case 'side':
      return formatGroup('side', value, label);
    case 'size':
      return requireNumber(value, label);
    case 'enum':
      if (formatCount(value, label) > spec.max) throw outOfRange(label, value);
      return value;
    case 'int32':
      // A bounded int32 setting: the type is checked here, the range by the engine.
      requireNumber(value, label);
      if (!Number.isInteger(value)) throw new RangeError(`${label} must be an integer`);
      if (value > INT32_MAX) throw new RangeError(`${label} is too large`);
      if (value < -INT32_MAX - 1) throw new RangeError(`${label} is too small`);
      return value;
  }
  return value;
}

// One group of a `CellFormatPatch`, checked: its defined keys, colours as `Color` records. Its keys were
// checked against `PATCH_NESTED_KEYS` with the whole patch.
function formatGroup(group, value, label) {
  requireObject(value, label);
  const fields = FORMAT_FIELDS[group];
  const out = {};
  for (const [key, item] of Object.entries(value)) {
    if (item === undefined) continue;
    out[key] = fields[key] === undefined ? item : formatValue(fields[key], item, `${label}.${key}`);
  }
  return out;
}

/** Checks a whole `CellFormatPatch` before anything is written; the result holds only its given keys. */
function checkCellFormatPatch(patch) {
  const where = 'Sheet.updateCellFormat';
  requireObject(patch, argLabel(where, 1));
  refuseUnknownKeys(where, patch);
  refuseNullKeys(where, patch, tableEntry(PATCH_NULLABLE, where) ?? {});
  const out = {};
  for (const [key, value] of Object.entries(patch)) {
    if (value === undefined || READ_ONLY_KEYS[where].includes(key)) continue;
    if (key === 'numberFormat') {
      const label = recordLabel(where, [key]);
      requireString(value, label);
      if (value === '') {
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${label} must not be empty`,
          `${label.slice(label.indexOf(' ') + 1)}=`,
        );
      }
      out.numberFormat = value;
      continue;
    }
    out[key] = formatGroup(key, value, recordLabel(where, [key]));
  }
  return out;
}

const present = (value) => value !== null && value !== undefined;

/**
 * The `CellXfInput` that rebuilds `xf` as `addCellXf` reads it: an absent attribute or child is `null` or omitted, so
 * the record copies, and an optional one is copied only when the record has it.
 */
function cellXfInput(xf) {
  const input = {
    fontIndex: xf.fontIndex,
    fillIndex: xf.fillIndex,
    borderIndex: xf.borderIndex,
    numFmtId: xf.numFmtId,
    applyNumberFormat: xf.applyNumberFormat,
    applyFont: xf.applyFont,
    applyFill: xf.applyFill,
    applyBorder: xf.applyBorder,
    applyAlignment: xf.applyAlignment,
    applyProtection: xf.applyProtection,
    quotePrefix: xf.quotePrefix,
  };
  if (present(xf.alignment)) input.alignment = xf.alignment;
  if (present(xf.protection)) input.protection = xf.protection;
  if (present(xf.styleXfIndex)) input.styleXfIndex = xf.styleXfIndex;
  return input;
}

/** `xf` with the number format `numFmtId`, as the `CellXfInput` of the new record. */
function numFmtXf(xf, numFmtId) {
  return { ...cellXfInput(xf), applyNumberFormat: true, numFmtId };
}

/** The `CellFormat` of the cell XF record `xf`, the effective XF read from layer `source`. */
function cellFormatOf(raw, xf, source) {
  const code = xf.numFmtId === 0 ? null : raw.getNumberFormat(xf.numFmtId);
  return {
    source,
    numberFormat: code ?? 'General',
    font: raw.getFont(xf.fontIndex),
    fill: raw.getFill(xf.fillIndex),
    border: raw.getBorder(xf.borderIndex),
    alignment: xf.alignment ?? {
      horizontal: null,
      vertical: null,
      wrapText: null,
      shrinkToFit: null,
      indent: null,
      textRotation: null,
      readingOrder: null,
      justifyLastLine: null,
      relativeIndent: null,
    },
    protection: xf.protection ?? { locked: null, hidden: null },
  };
}

function defineMethod(proto, name, fn) {
  Object.defineProperty(proto, name, { value: fn, writable: true, configurable: true });
}

function namedFunction(name, body) {
  return {
    [name](...args) {
      return body.call(this, args);
    },
  }[name];
}

// A raw call that resolves a runtime id, with its `NotFound` reworded as the handle's object being gone.
function resolveRuntimeId(resolve, message) {
  try {
    return resolve();
  } catch (e) {
    if (e?.name === 'FormulonError' && e.code === StatusCode.NotFound) {
      throw new FormulonError(StatusCode.NotFound, message, '');
    }
    throw e;
  }
}

/**
 * Builds the public `Workbook` and `Sheet` classes and the handle classes
 * (`Table`, `Pivot`, `PivotCache`, `Drawing` and its `Picture`, `Chart`,
 * `Shape` and `Slicer` subclasses) over a runtime's raw `Workbook` class. Each
 * call returns new classes, so a workbook of one `createFormulon()` result is
 * not an `instanceof` the `Workbook` of another.
 *
 * `Workbook` holds the workbook-scope ops and `Sheet` the sheet-scope ones; a
 * `Sheet` method calls the raw method with the sheet's current index first. The
 * workbook keeps one `Sheet` per sheet in sheet order and updates that list
 * after every op in `SHEET_STRUCTURE_OPS`, so a handle follows its sheet across
 * inserts, moves and renames, and a removed sheet's handle throws `NotFound`.
 *
 * A handle method calls its raw method with the arguments the handle supplies
 * first. Tables and pivots are named by the engine's runtime id, resolved to the
 * current index on every call; pivot caches and drawing objects by their cache
 * and object ids. The parent keeps one handle per id and never drops it, so
 * every lookup of an object returns the same handle, and a removed object's
 * handle throws `NotFound`.
 *
 * Cell, range, span and `*Ref` arguments also take their string forms (see
 * `installArgumentForms`).
 *
 * @param {Function} Raw The runtime's raw `Workbook` class.
 * @param {FinalizationRegistry} [registry] See `buildFormulon`.
 * @param {object} runtime The runtime, for its civil-date conversions.
 * @param {object} logSettings The runtime's structured-log settings.
 * @returns {Function} The public `Workbook` class.
 */
function makeFacade(Raw, registry, runtime, logSettings) {
  const token = Symbol('formulon.facade');
  let rawOf;
  let liveRaw;
  let isDisposed;
  // Facade calls in flight per workbook; `dispose()` refuses while one runs.
  const activeCalls = new WeakMap();
  let sheetIndex;
  let sheetState;
  let insertSheet;
  let moveSheet;
  let pivotCacheOf;
  let tableState;
  let pivotState;
  let cacheState;
  let drawingState;
  let ooxmlState;

  class Table {
    #sheet;
    #id;

    constructor(key, sheet, id) {
      if (key !== token) throw new TypeError('Table has no public constructor; use Sheet.table or Workbook.table');
      this.#sheet = sheet;
      this.#id = id;
    }

    static {
      tableState = {
        create: (sheet, id) => new Table(token, sheet, id),
        locate: (table) => table.#locate(),
      };
    }

    // The raw workbook, the sheet's current index and the table's current index on it.
    #locate() {
      const sheet = sheetIndex(this.#sheet);
      const raw = rawOf(this.#sheet.workbook);
      const at = resolveRuntimeId(() => raw.resolveTableRuntimeId(this.#id), 'the table was removed');
      return [raw, sheet, at.index];
    }

    get workbook() {
      return this.#sheet.workbook;
    }

    get sheet() {
      return this.#sheet;
    }

    get index() {
      return this.#locate()[2];
    }

    get name() {
      const [raw, sheet, index] = this.#locate();
      return raw.getTable(sheet, index).name;
    }

    // `range` reaches the raw method as its `rect`; the `name` of a read record is ignored.
    update(patch) {
      const where = 'Table.update';
      const fields = PATCH_FIELDS[where];
      checkPatch(where, patch, fields);
      const [raw, sheet, index] = this.#locate();
      const input = appliedFields(patch, fields);
      if (patch.range !== undefined) input.rect = tableRange(raw, sheet, patch.range, where);
      if (patch.columns !== undefined) input.columns = patch.columns;
      raw.updateTable(sheet, index, input);
    }

    rename(name) {
      requireString(name, argLabel('Table.rename', 0));
      const [raw, sheet, index] = this.#locate();
      raw.renameTable(sheet, index, name);
    }

    // Both omitted appends one at the current count; `first` alone is one at `first`.
    insertRows(first, last) {
      const [raw, sheet, index] = this.#locate();
      const table = raw.getTable(sheet, index);
      const { firstRow, lastRow } = table.range.rect;
      const count = lastRow - firstRow + 1 - (table.headerRow ? 1 : 0) - (table.totalsRow ? 1 : 0);
      const span = insertSpan('Table.insertRows', first, last, count);
      raw.insertTableRows(sheet, index, span[0], span[1]);
    }

    insertColumns(first, last) {
      const [raw, sheet, index] = this.#locate();
      const span = insertSpan('Table.insertColumns', first, last, raw.getTable(sheet, index).columns.length);
      raw.insertTableColumns(sheet, index, span[0], span[1]);
    }
  }

  class Pivot {
    #sheet;
    #id;

    constructor(key, sheet, id) {
      if (key !== token) throw new TypeError('Pivot has no public constructor; use Sheet.pivot');
      this.#sheet = sheet;
      this.#id = id;
    }

    static {
      pivotState = {
        create: (sheet, id) => new Pivot(token, sheet, id),
        locate: (pivot) => pivot.#locate(),
      };
    }

    // The raw workbook, the sheet's current index and the pivot's current index on it.
    #locate() {
      const sheet = sheetIndex(this.#sheet);
      const raw = rawOf(this.#sheet.workbook);
      return [raw, sheet, resolveRuntimeId(() => raw.resolvePivotRuntimeId(sheet, this.#id), 'the pivot was removed')];
    }

    get sheet() {
      return this.#sheet;
    }

    get index() {
      return this.#locate()[2];
    }

    getProperties() {
      const [raw, sheet, pivot] = this.#locate();
      return {
        name: raw.getPivotName(sheet, pivot),
        cacheId: raw.getPivotCacheId(sheet, pivot),
        reportLayout: raw.getPivotReportLayout(sheet, pivot),
        grandTotals: raw.getPivotGrandTotals(sheet, pivot),
        styleOptions: raw.getPivotStyleOptions(sheet, pivot),
      };
    }

    cache() {
      const [raw, sheet, pivot] = this.#locate();
      return pivotCacheOf(this.#sheet.workbook, raw.getPivotCacheId(sheet, pivot));
    }

    getLayout() {
      const [raw, sheet, pivot] = this.#locate();
      const layout = raw.getPivotLayout(sheet, pivot);
      const cells = layout.cells.map(({ row, col, value, kind, depth, fieldName, numberFormat, expansion }) => ({
        row,
        col,
        value: toNative(value),
        kind,
        depth,
        fieldName,
        numberFormat,
        expansion,
      }));
      return { range: layout.rect, cells };
    }

    // `value` / `valueHigh` reach the raw method as they are; it maps them onto the C operand union.
    addFilter(spec) {
      const where = 'Pivot.addFilter';
      const label = argLabel(where, 0);
      requireObject(spec, label);
      refuseOtherKeys(label, spec, ['fieldIndex', 'kind', 'dataFieldIndex', 'value', 'valueHigh']);
      const [raw, sheet, pivot] = this.#locate();
      const fieldIndex = pivotFieldIndex(
        raw,
        sheet,
        pivot,
        requirePresent(spec.fieldIndex, `${label}.fieldIndex`),
        `${label}.fieldIndex`,
      );
      return raw.addPivotFilter(sheet, pivot, { ...spec, fieldIndex });
    }

    showDetails(row, col) {
      const [raw, sheet, pivot] = this.#locate();
      const workbook = this.#sheet.workbook;
      return trackCountedEdit(
        raw,
        () => raw.showPivotDetails(sheet, pivot, row, col),
        (index) => insertSheet(workbook, index),
        () => sheet,
      );
    }

    // The whole patch is checked here and applied by one raw call; the record keys it cannot write are dropped.
    updateField(field, patch) {
      const where = 'Pivot.updateField';
      const fields = PATCH_FIELDS[where];
      const nullable = PATCH_NULLABLE[where];
      checkPatch(where, patch, fields, nullable);
      const [raw, sheet, pivot] = this.#locate();
      raw.updatePivotField(sheet, pivot, field, appliedFields(patch, fields, nullable));
    }

    updateFieldItem(field, item, patch) {
      const where = 'Pivot.updateFieldItem';
      const fields = PATCH_FIELDS[where];
      const nullable = PATCH_NULLABLE[where];
      checkPatch(where, patch, fields, nullable);
      const [raw, sheet, pivot] = this.#locate();
      raw.updatePivotFieldItem(sheet, pivot, field, item, appliedFields(patch, fields, nullable));
    }

    updateStyleOptions(patch) {
      const where = 'Pivot.updateStyleOptions';
      const fields = PATCH_FIELDS[where];
      const nullable = PATCH_NULLABLE[where];
      checkPatch(where, patch, fields, nullable);
      const [raw, sheet, pivot] = this.#locate();
      raw.updatePivotStyleOptions(sheet, pivot, appliedFields(patch, fields, nullable));
    }

    // `item` is a new item's name, or `{ cacheIndex }` to bring in the cache's shared item at that position.
    addFieldItem(field, item, options) {
      const where = 'Pivot.addFieldItem';
      // The item and the options are records the checks below read before the call does.
      item = readGettersOnce(item);
      options = readGettersOnce(options);
      let visible = true;
      if (options !== undefined && options !== null) {
        const label = argLabel(where, 2);
        requireObject(options, label);
        refuseOtherKeys(label, options, ['visible']);
        if (present(options.visible)) visible = requireBoolean(options.visible, `${label}.visible`);
      }
      if (typeof item !== 'string') {
        const label = argLabel(where, 1);
        requireObject(item, label);
        refuseOtherKeys(label, item, ['cacheIndex']);
        requireIndex(requirePresent(item.cacheIndex, `${label}.cacheIndex`), `${label}.cacheIndex`, 'position');
        item = { cacheIndex: item.cacheIndex };
      }
      const [raw, sheet, pivot] = this.#locate();
      return raw.addPivotFieldItem(sheet, pivot, field, item, visible);
    }

    updateGrandTotals(patch) {
      const where = 'Pivot.updateGrandTotals';
      checkPatch(where, patch, PATCH_FIELDS[where]);
      const [raw, sheet, pivot] = this.#locate();
      const current =
        patch.rows === undefined || patch.columns === undefined ? raw.getPivotGrandTotals(sheet, pivot) : {};
      const rows = patchField(patch, 'rows', current.rows, requireBoolean, where);
      const columns = patchField(patch, 'columns', current.columns, requireBoolean, where);
      raw.updatePivotGrandTotals(sheet, pivot, rows, columns);
    }

    setFieldDateGroup(field, group) {
      const where = 'Pivot.setFieldDateGroup';
      const [raw, sheet, pivot] = this.#locate();
      if (group === null) {
        raw.setPivotFieldDateGroup(sheet, pivot, field, null);
        return;
      }
      const label = argLabel(where, 1);
      requireObject(group, label);
      const periods = requireInteger(requirePresent(group.periods, `${label}.periods`), `${label}.periods`);
      const calendar =
        group.calendar == null ? PivotCalendar.Gregorian : requireInteger(group.calendar, `${label}.calendar`);
      const intervalDays =
        group.intervalDays == null ? 1 : requireIndex(group.intervalDays, `${label}.intervalDays`, 'quantity');
      const date1904 = raw.getDate1904();
      // A bound follows the data when its `auto` flag is true or it is omitted; such a bound is not read.
      const bound = (key, autoKey) => {
        if (present(group[autoKey])) requireBoolean(group[autoKey], `${label}.${autoKey}`);
        if (group[autoKey] === true) return undefined;
        if (!present(group[key])) {
          if (group[autoKey] === false)
            throw new TypeError(argumentMessage(where, argumentPath(where, 1, key), 'is required'));
          return undefined;
        }
        return dateInputSerial(runtime, group[key], date1904, where, `${argumentPath(where, 1)}.${key}`);
      };
      const start = bound('start', 'autoStart');
      const end = bound('end', 'autoEnd');
      raw.setPivotFieldDateGroup(
        sheet,
        pivot,
        field,
        periods,
        calendar,
        intervalDays,
        start === undefined,
        start ?? 0,
        end === undefined,
        end ?? 0,
      );
    }

    // The stored bounds read back as `CivilTime`s, so a read group can be written back through `setFieldDateGroup`.
    getFieldDateGroup(field) {
      const [raw, sheet, pivot] = this.#locate();
      const group = raw.getPivotFieldDateGroup(sheet, pivot, field);
      if (group === null) return null;
      const date1904 = raw.getDate1904();
      return {
        ...group,
        start: runtime.convertSerialToCivil(group.start, date1904),
        end: runtime.convertSerialToCivil(group.end, date1904),
      };
    }

    setFieldNumericGroup(field, group) {
      const where = 'Pivot.setFieldNumericGroup';
      const [raw, sheet, pivot] = this.#locate();
      if (group === null) {
        raw.setPivotFieldNumericGroup(sheet, pivot, field, null);
        return;
      }
      const label = argLabel(where, 1);
      requireObject(group, label);
      const finite = (key) => {
        const value = requireNumber(group[key], `${label}.${key}`);
        if (!Number.isFinite(value)) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            argumentMessage(where, argumentPath(where, 1, key), 'must be finite'),
            `${argumentPath(where, 1, key)}=${value}`,
          );
        }
        return value;
      };
      requirePresent(group.interval, `${label}.interval`);
      const interval = finite('interval');
      // A bound follows the data when its `auto` flag is true or it is omitted; such a bound is not read.
      const bound = (key, autoKey) => {
        if (present(group[autoKey])) requireBoolean(group[autoKey], `${label}.${autoKey}`);
        if (group[autoKey] === true) return undefined;
        if (!present(group[key])) {
          if (group[autoKey] === false)
            throw new TypeError(argumentMessage(where, argumentPath(where, 1, key), 'is required'));
          return undefined;
        }
        return finite(key);
      };
      const start = bound('start', 'autoStart');
      const end = bound('end', 'autoEnd');
      raw.setPivotFieldNumericGroup(
        sheet,
        pivot,
        field,
        interval,
        start === undefined,
        start ?? 0,
        end === undefined,
        end ?? 0,
      );
    }
  }

  class PivotCache {
    #workbook;
    #cacheId;

    constructor(key, workbook, cacheId) {
      if (key !== token) throw new TypeError('PivotCache has no public constructor; use Workbook.pivotCache');
      this.#workbook = workbook;
      this.#cacheId = cacheId;
    }

    static {
      cacheState = {
        create: (workbook, cacheId) => new PivotCache(token, workbook, cacheId),
        raw: (cache) => cache.#raw(),
      };
    }

    #raw() {
      return liveRaw(this.#workbook);
    }

    get workbook() {
      return this.#workbook;
    }

    get cacheId() {
      return this.#cacheId;
    }

    listFields() {
      const raw = this.#raw();
      const id = this.#cacheId;
      const n = raw.getPivotCacheFieldCount(id);
      const fields = [];
      for (let i = 0; i < n; i++) {
        fields.push({
          name: raw.getPivotCacheFieldName(id, i),
          formula: raw.getPivotCacheFieldFormula(id, i),
          ...raw.getPivotCacheFieldTypes(id, i),
        });
      }
      return fields;
    }

    listFieldSharedItems(field) {
      const raw = this.#raw();
      const id = this.#cacheId;
      const n = raw.getPivotCacheFieldSharedItemCount(id, field);
      const items = [];
      for (let i = 0; i < n; i++) {
        items.push({
          value: toNative(raw.getPivotCacheFieldSharedItemValue(id, field, i)),
          isDate: raw.isPivotCacheFieldSharedItemDate(id, field, i),
        });
      }
      return items;
    }

    addFieldSharedItem(field, value) {
      const where = 'PivotCache.addFieldSharedItem';
      const raw = this.#raw();
      const [kind, args] = cacheValue(where, 1, value, (date) =>
        dateInputSerial(runtime, date, raw.getDate1904(), where, argumentPath(where, 1)),
      );
      return raw[`addPivotCacheFieldSharedItem${kind}`](this.#cacheId, field, ...args);
    }

    setRecordValue(record, field, value) {
      const where = 'PivotCache.setRecordValue';
      requireIndex(record, argLabel(where, 0), 'position');
      requireIndex(field, argLabel(where, 1), 'position');
      const raw = this.#raw();
      const [kind, args] = cacheValue(where, 2, value, (date) =>
        dateInputSerial(runtime, date, raw.getDate1904(), where, argumentPath(where, 2)),
      );
      raw[`setPivotCacheRecord${kind}`](this.#cacheId, record, field, ...args);
    }

    // The read record folds the source's sheet and reference into one `SheetRect`, the reference's own sheet winning;
    // it is `null` for a source without an A1 reference or one on a sheet the workbook does not have.
    getWorksheetSource() {
      const raw = this.#raw();
      const source = raw.getPivotCacheWorksheetSource(this.#cacheId);
      if (source === null || source === undefined) return null;
      let range = null;
      const ref = parseReferenceOrNull(raw, source.ref);
      const sheetName = ref?.sheetName ?? source.sheet;
      if (ref !== null && typeof sheetName === 'string') {
        const sheet = raw.getSheetIndex(sheetName);
        if (sheet !== null && sheet !== undefined) range = { sheet, rect: ref.rect };
      }
      return { range, name: source.name ?? null };
    }

    // `null` removes the source; an object writes one with the attributes it gives (`null` is one left off).
    // `sheet` qualifies an unqualified `range`, and may not disagree with a qualified one.
    setWorksheetSource(source) {
      const where = 'PivotCache.setWorksheetSource';
      const raw = this.#raw();
      if (source === null) return raw.setPivotCacheWorksheetSource(this.#cacheId, null);
      const label = argLabel(where, 0);
      requireObject(source, label);
      refuseOtherKeys(label, source, ['range', 'sheet', 'name']);
      const input = {};
      let sheet = present(source.sheet) ? sourceSheet(raw, this.#workbook, source.sheet, `${label}.sheet`) : undefined;
      if (present(source.range)) {
        let rect;
        let qualified;
        if (typeof source.range === 'string') {
          const [sheetName, parsed] = parsedRange(raw, source.range, `${label}.range`, 'SheetRect');
          rect = parsed;
          qualified = sheetName === null ? undefined : sourceSheet(raw, this.#workbook, sheetName, `${label}.range`);
        } else {
          ({ rect } = requireSheetRectFields(source.range, `${label}.range`));
          qualified = sourceSheet(raw, this.#workbook, source.range.sheet, `${label}.range.sheet`);
        }
        if (qualified !== undefined && sheet !== undefined && !sameSourceSheet(qualified, sheet)) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${label}.sheet must match the sheet of range`,
            memberContext(`${labelPath(label)}.sheet`, source.sheet instanceof Sheet ? sheet.name : source.sheet),
          );
        }
        sheet ??= qualified;
        if (sheet === undefined) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${label}.range must name a sheet`,
            memberContext(`${labelPath(label)}.range`, source.range),
          );
        }
        input.ref = raw.formatReference({ rect });
      }
      if (sheet !== undefined) input.sheet = sheet.name;
      if (present(source.name)) input.name = requireString(source.name, `${label}.name`);
      raw.setPivotCacheWorksheetSource(this.#cacheId, input);
    }
  }

  class Drawing {
    #sheet;
    #objectId;
    #kind;

    constructor(key, sheet, objectId, kind) {
      if (key !== token) throw new TypeError('Drawing has no public constructor; use Sheet.drawing');
      this.#sheet = sheet;
      this.#objectId = objectId;
      this.#kind = kind;
    }

    static {
      drawingState = {
        create: (cls, sheet, objectId, kind) => new cls(token, sheet, objectId, kind),
        locate: (drawing) => drawing.#locate(),
      };
    }

    #locate() {
      return [rawOf(this.#sheet.workbook), sheetIndex(this.#sheet), this.#objectId];
    }

    get sheet() {
      return this.#sheet;
    }

    get objectId() {
      return this.#objectId;
    }

    get kind() {
      return this.#kind;
    }

    // Read from the sheet's drawing on each access.
    get name() {
      const [raw, sheet, id] = this.#locate();
      const record = raw.getDrawingObject(sheet, id);
      if (record === null) {
        throw new FormulonError(StatusCode.NotFound, "the sheet's drawing has no such object", `object_id=${id}`);
      }
      return record.name;
    }

    // The keys every kind takes; the kind-specific handles accept their own keys beside them.
    update(patch) {
      const [common, rest] = splitDrawingPatch('Drawing.update', patch);
      const [stray] = Object.keys(rest);
      if (stray !== undefined) throw new TypeError(`${argLabel('Drawing.update', 0)} has no field ${stray}`);
      const [raw, sheet, id] = this.#locate();
      raw.updateDrawing(sheet, id, rawDrawingPatch(common));
    }
  }

  // As `Shape.update`: the common keys and the transform keys are checked, then applied by one raw call.
  class Picture extends Drawing {
    update(patch) {
      const where = 'Picture.update';
      const [common, rest] = splitDrawingPatch(where, patch);
      checkPatch(where, rest, PATCH_FIELDS[where], PATCH_NULLABLE[where]);
      const input = appliedFields(rest, PATCH_FIELDS[where], PATCH_NULLABLE[where]);
      const [raw, sheet, id] = drawingState.locate(this);
      raw.updatePicture(sheet, id, { ...rawDrawingPatch(common), ...input });
    }
  }

  class Chart extends Drawing {
    // The record replaces the legend, an omitted `hiddenEntries` hiding none; `null` removes the legend.
    setLegend(legend) {
      const where = 'Chart.setLegend';
      const [raw, sheet, id] = drawingState.locate(this);
      if (legend === null) return raw.setChartLegend(sheet, id, null);
      checkPatch(where, withoutNulls(legend, LEGEND_FIELDS), PATCH_FIELDS[where], undefined, 'Chart.updateLegend');
      raw.setChartLegend(sheet, id, {
        position: legend.position,
        overlay: legend.overlay,
        hiddenEntries: legend.hiddenEntries ?? [],
      });
    }

    // The record replaces the point's formatting (its `index` is ignored); `null` removes the formatting.
    setPoint(plot, seriesIndex, pointIndex, point) {
      const where = 'Chart.setPoint';
      const [raw, sheet, id] = drawingState.locate(this);
      if (point === null) return raw.setChartPoint(sheet, id, plot, seriesIndex, pointIndex, null);
      const label = argLabel(where, 3);
      requireObject(point, label);
      refuseOtherKeys(label, point, ['index', 'fill', 'line', 'marker']);
      if (isObject(point.marker) && (point.marker.symbol === undefined || point.marker.symbol === null))
        throw new TypeError(`${label}.marker.symbol is required`);
      raw.setChartPoint(sheet, id, plot, seriesIndex, pointIndex, colorInputs(point, label));
    }

    // `range` is a `SheetRect` or an A1 string (an unqualified one is on the chart's sheet); the raw call takes
    // the qualified text.
    setSource(source) {
      const where = 'Chart.setSource';
      const label = argLabel(where, 0);
      requireObject(source, label);
      refuseOtherKeys(label, source, ['range', 'direction', 'headerRow', 'headerColumn']);
      const [raw, sheet, id] = drawingState.locate(this);
      const flag = (field) =>
        source[field] === undefined || source[field] === null
          ? undefined
          : requireBoolean(source[field], `${label}.${field}`);
      const args = [
        sheetRectText(raw, source.range, sheet, `${label}.range`),
        source.direction == null ? ChartSeriesDirection.Auto : requireInteger(source.direction, `${label}.direction`),
      ];
      const headerRow = flag('headerRow');
      const headerColumn = flag('headerColumn');
      if (headerRow !== undefined || headerColumn !== undefined) args.push(headerRow, headerColumn);
      raw.setChartSource(sheet, id, ...args);
    }

    // A bar direction belongs to the `Bar` type alone, and only an explicit one is refused elsewhere.
    setType(plot, type, options) {
      const where = 'Chart.setType';
      const checked = chartTypeOptions(where, 2, type, options);
      const [raw, sheet, id] = drawingState.locate(this);
      raw.setChartType(sheet, id, plot, type, checked);
    }

    // The record names the series and categories the filter hides; a key it leaves out hides none.
    setFilter(filter) {
      const where = 'Chart.setFilter';
      const label = argLabel(where, 0);
      requireObject(filter, label);
      refuseOtherKeys(label, filter, ['hiddenSeries', 'hiddenCategories']);
      const indices = (key) => requireArray(filter[key] ?? [], `${label}.${key}`);
      const [raw, sheet, id] = drawingState.locate(this);
      raw.setChartFilter(sheet, id, indices('hiddenSeries'), indices('hiddenCategories'));
    }

    // `axis` is an axis id or the axis of a kind in a plot group (`plot` 0 by default).
    updateAxis(axis, patch) {
      const where = 'Chart.updateAxis';
      const [raw, sheet, id] = drawingState.locate(this);
      checkForwardedPatch(where, patch, PATCH_FIELDS[where]);
      raw.updateChartAxis(sheet, id, chartAxisId(raw, sheet, id, axis, argLabel(where, 0)), patch);
    }

    // The raw source carries qualified reference text, which reads as a `SheetRect` here.
    getProperties() {
      const [raw, sheet, id] = drawingState.locate(this);
      const properties = raw.getChartProperties(sheet, id);
      if (properties === null) {
        throw new FormulonError(StatusCode.NotFound, 'the drawing object has no such part', `object_id=${id}`);
      }
      const { source } = properties;
      if (source === null || source === undefined) return properties;
      const range = parseSheetRect(raw, source.range);
      return { ...properties, source: range === null ? null : { ...source, range } };
    }

    // `overrides.range` is `source` text on the raw call; `null` reads as omitted.
    getPreview(overrides) {
      const where = 'Chart.getPreview';
      const label = argLabel(where, 0);
      requireObject(overrides, label);
      if (overrides.source !== undefined) throw new TypeError(`${label} has no field source`);
      const [raw, sheet, id] = drawingState.locate(this);
      const { range, ...rest } = colorInputs(overrides, label);
      const source = range == null ? undefined : sheetRectText(raw, range, sheet, `${label}.range`);
      const input = source === undefined ? rest : { ...rest, source };
      return raw.getChartPreview(sheet, id, input);
    }
  }

  // The common keys and the shape's own keys are checked, then applied by one raw call. `fill: null` /
  // `line: null` restore the paint the shape's style gives.
  class Shape extends Drawing {
    update(patch) {
      const where = 'Shape.update';
      patch = colorInputs(patch, argLabel(where, 0));
      const [common, rest] = splitDrawingPatch(where, patch);
      checkPatch(where, rest, PATCH_FIELDS[where], PATCH_NULLABLE[where]);
      const input = appliedFields(rest, PATCH_FIELDS[where], PATCH_NULLABLE[where]);
      const [raw, sheet, id] = drawingState.locate(this);
      raw.updateShape(sheet, id, { ...rawDrawingPatch(common), ...input });
    }
  }

  // As `Shape.update`, without `name`: the slicer part is keyed by it.
  class Slicer extends Drawing {
    update(patch) {
      const where = 'Slicer.update';
      const label = argLabel(where, 0);
      requireObject(patch, label);
      if (patch.name !== undefined) throw new TypeError(`${label} has no field name`);
      const [common, rest] = splitDrawingPatch(where, patch);
      checkPatch(where, rest, PATCH_FIELDS[where], PATCH_NULLABLE[where]);
      const input = appliedFields(rest, PATCH_FIELDS[where], PATCH_NULLABLE[where]);
      const [raw, sheet, id] = drawingState.locate(this);
      raw.updateSlicer(sheet, id, { ...rawDrawingPatch(common), ...input });
    }
  }

  // The handle class of a drawing object, from its `DrawingProperties` record.
  function drawingClass(raw, sheet, record) {
    switch (record.kind) {
      case DrawingObjectKind.Picture:
        return Picture;
      case DrawingObjectKind.Chart:
        return Chart;
      case DrawingObjectKind.Shape:
      case DrawingObjectKind.Connector:
      case DrawingObjectKind.Group:
        return Shape;
    }
    return raw.getSlicer(sheet, record.objectId) === null ? Drawing : Slicer;
  }

  // The index a non-string `SheetRef` of `workbook` names (`sourceSheet` takes names); `label` words the errors.
  function sheetRefIndex(workbook, ref, label) {
    if (ref instanceof Sheet) {
      if (ref.workbook !== workbook) {
        throw new FormulonError(StatusCode.InvalidArgument, `${label} must be a Sheet of this workbook`, '');
      }
      return sheetIndex(ref);
    }
    if (typeof ref === 'number') return requireIndex(ref, label, 'sheet');
    throw new TypeError(`${label} must be a sheet name, a sheet index or a Sheet`);
  }

  // A source sheet as `{ index, name }`: a name the workbook resolves is written in its stored spelling, one it
  // does not stays verbatim with a null index (the source may name a sheet the workbook lacks).
  function sourceSheet(raw, workbook, ref, label) {
    if (typeof ref === 'string') {
      const index = raw.getSheetIndex(ref);
      return index === null || index === undefined
        ? { index: null, name: ref }
        : { index, name: raw.getSheetName(index) };
    }
    const index = sheetRefIndex(workbook, ref, label);
    return { index, name: raw.getSheetName(index) };
  }

  // Two source sheets agree when they resolve to the same sheet, or neither resolves and the spellings are equal.
  function sameSourceSheet(a, b) {
    return a.index === null && b.index === null ? a.name === b.name : a.index === b.index;
  }

  // The current index of a `TableRef` / `PivotRef` handle `value` passed to a method of the sheet `self`;
  // undefined for anything else.
  function handleIndex(self, kind, value, label) {
    if (kind === 'table' && value instanceof Table) {
      if (value.sheet !== self) {
        throw new FormulonError(StatusCode.InvalidArgument, `${label} must be a Table of this sheet`, '');
      }
      return value.index;
    }
    if (kind === 'pivot' && value instanceof Pivot) {
      if (value.sheet !== self) {
        throw new FormulonError(StatusCode.InvalidArgument, `${label} must be a Pivot of this sheet`, '');
      }
      return value.index;
    }
    return undefined;
  }

  class Sheet {
    #workbook;
    #position;
    #name;
    #pivots = new Map();
    #tables = new Map();
    #drawings = new Map();
    #ooxml;

    constructor(key, workbook, position, name) {
      if (key !== token) throw new TypeError('Sheet has no public constructor; use Workbook.sheet');
      this.#workbook = workbook;
      this.#position = position;
      this.#name = name;
    }

    #current() {
      if (isDisposed(this.#workbook)) {
        throw new FormulonError(StatusCode.BindingInvalidHandle, 'the workbook is disposed', '');
      }
      if (this.#position < 0) {
        throw new FormulonError(StatusCode.NotFound, 'the sheet was removed', memberContext('sheet_name', this.#name));
      }
      return this.#position;
    }

    static {
      sheetIndex = (sheet) => sheet.#current();
      sheetState = {
        create: (workbook, position, name) => new Sheet(token, workbook, position, name),
        place: (sheet, position) => {
          sheet.#position = position;
        },
        tableHandleAt: (sheet, index) => sheet.#tableAt(rawOf(sheet.#workbook), sheet.#current(), index),
      };
    }

    get workbook() {
      return this.#workbook;
    }

    get index() {
      return this.#current();
    }

    get name() {
      this.#current();
      return this.#name;
    }

    get kind() {
      return rawOf(this.#workbook).getKind(this.#current());
    }

    rename(newName) {
      const raw = rawOf(this.#workbook);
      const index = this.#current();
      trackCountedEdit(
        raw,
        () => raw.renameSheet(index, newName),
        () => {
          this.#name = raw.getSheetName(index);
        },
      );
    }

    // `insertBefore` is the sheet the move lands before (a `SheetRef`), or `null` to append.
    move(insertBefore) {
      moveSheet(this.#workbook, this.#current(), insertBefore);
    }

    get ooxml() {
      this.#current();
      this.#ooxml ??= ooxmlState.sheet(this);
      return this.#ooxml;
    }

    getFormula(row, col) {
      return rawOf(this.#workbook).getFormula(this.#current(), row, col);
    }

    setFormula(row, col, formula) {
      return rawOf(this.#workbook).setFormula(this.#current(), row, col, formula);
    }

    getValue(row, col) {
      return nativeOf(rawOf(this.#workbook).getValue(this.#current(), row, col));
    }

    getTypedValue(row, col) {
      return rawOf(this.#workbook).getValue(this.#current(), row, col);
    }

    getValues(range) {
      return this.#typedGrid(range, 'Sheet.getValues').map((line) => line.map(nativeOf));
    }

    getTypedValues(range) {
      return this.#typedGrid(range, 'Sheet.getTypedValues');
    }

    // The tagged values of `range` (the used range when it is omitted or `null`) as rows, a blank cell `BLANK`.
    #typedGrid(range, where) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      requireWorksheet(raw, sheet);
      if (range === undefined || range === null) range = this.getUsedRange();
      if (range === null) return [];
      range = blockReadRect(range, where);
      const rows = range.lastRow - range.firstRow + 1;
      const cols = range.lastCol - range.firstCol + 1;
      if (rows * cols > MAX_VALUES_CELLS) {
        throw new FormulonError(
          StatusCode.SecurityResourceLimit,
          `${argLabel(where, 0)} must name at most ${MAX_VALUES_CELLS} cells`,
          `part=values_range requested=${rows * cols} limit=${MAX_VALUES_CELLS}`,
        );
      }
      // Allocated once the engine has accepted the rectangle.
      const blank = () => Array.from({ length: rows }, () => new Array(cols).fill(BLANK));
      let values = null;
      forEachCellIn(raw, sheet, range, (cell) => {
        values ??= blank();
        values[cell.row - range.firstRow][cell.col - range.firstCol] = cell.value;
      });
      return values ?? blank();
    }

    // The cells of `range` (the used range when it is omitted or `null`), one page at a time.
    getCellsInRange(range, options) {
      const paging = pageArguments('Sheet.getCellsInRange', 1, options);
      const rect = range ?? this.getUsedRange();
      if (rect === null) return { cells: [], nextCursor: null };
      const page = rawOf(this.#workbook).getCellsInRange(this.#current(), rect, ...paging);
      return { cells: page.cells.map(rangeCell), nextCursor: page.nextCursor };
    }

    getInvalidCells(options) {
      const paging = pageArguments('Sheet.getInvalidCells', 0, options);
      const page = rawOf(this.#workbook).getInvalidCells(this.#current(), ...paging);
      return { cells: page.cells.map(rangeCell), nextCursor: page.nextCursor };
    }

    listCells(range) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const rect = range ?? this.getUsedRange();
      if (rect === null) return [];
      const cells = [];
      forEachCellIn(raw, sheet, rect, (cell) => cells.push(rangeCell(cell)));
      return cells;
    }

    getUsedRange() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      let used = null;
      forEachCellIn(raw, sheet, WHOLE_SHEET, ({ row, col }) => {
        if (used === null) {
          used = { firstRow: row, firstCol: col, lastRow: row, lastCol: col };
          return;
        }
        // Cells arrive row-major, so only the columns and the last row can widen.
        used.firstCol = Math.min(used.firstCol, col);
        used.lastCol = Math.max(used.lastCol, col);
        used.lastRow = row;
      });
      return used;
    }

    // Reads the range in blocks of whole rows, each within one `getCellsInRange` page. The checks run on the call,
    // not on the first `next()`.
    iterRows(range) {
      requireWorksheet(rawOf(this.#workbook), this.#current());
      const rect = range === undefined || range === null ? this.getUsedRange() : range;
      return this.#iterRows(rect === null ? null : blockReadRect(rect, 'Sheet.iterRows'));
    }

    *#iterRows(rect) {
      if (rect === null) return;
      const cols = rect.lastCol - rect.firstCol + 1;
      const block = Math.max(1, Math.floor(ITER_ROWS_CELLS / cols));
      for (let first = rect.firstRow; first <= rect.lastRow; first += block) {
        const last = Math.min(rect.lastRow, first + block - 1);
        const grid = this.#typedGrid({ ...rect, firstRow: first, lastRow: last }, 'Sheet.iterRows');
        for (const line of grid) yield line.map(nativeOf);
      }
    }

    getDate(row, col) {
      const raw = rawOf(this.#workbook);
      const value = raw.getValue(this.#current(), row, col);
      if (value.kind === ValueKind.Blank) return null;
      if (value.kind !== ValueKind.Number) {
        throw new FormulonError(
          StatusCode.InvalidArgument,
          'Sheet.getDate reads a cell that holds no number',
          `row=${row} col=${col}`,
        );
      }
      return serialDate(runtime, value.number, raw.getDate1904());
    }

    evaluateFormula(row, col, formula) {
      return toNative(typedResult(this.#evaluate(row, col, formula)));
    }

    evaluateTypedFormula(row, col, formula) {
      return typedResult(this.#evaluate(row, col, formula));
    }

    evaluateFormulaArray(row, col, formula) {
      return this.#evaluate(row, col, formula).cells.map((line) => line.map(nativeOf));
    }

    evaluateTypedFormulaArray(row, col, formula) {
      return this.#evaluate(row, col, formula).cells;
    }

    #evaluate(row, col, formula) {
      return rawOf(this.#workbook).evaluateFormulaArray(this.#current(), row, col, formula);
    }

    getTabColor() {
      return rawOf(this.#workbook).getTabColor(this.#current());
    }

    setTabColor(color) {
      const label = argLabel('Sheet.setTabColor', 0);
      const value = color === null || color === undefined ? color : formatColor(color, label);
      rawOf(this.#workbook).setTabColor(this.#current(), value);
    }

    listColumnOverrides() {
      return rawOf(this.#workbook)
        .listColumnOverrides(this.#current())
        .map(({ xfIndex, ...layout }) => layout);
    }

    listRowOverrides() {
      return rawOf(this.#workbook)
        .listRowOverrides(this.#current())
        .map(({ xfIndex, ...layout }) => layout);
    }

    // The block is atomic: a refused cell leaves the sheet unchanged, and its error context names the cell.
    setValues(row, col, values) {
      const where = 'Sheet.setValues';
      requireGridIndex(row, GRID_ROWS, argLabel(where, 0));
      requireGridIndex(col, GRID_COLS, argLabel(where, 1));
      const label = argLabel(where, 2);
      requireArray(values, label);
      const grid = [];
      let width;
      for (const [i, line] of values.entries()) {
        requireElementArray(line, `${label}[${i}]`);
        width ??= line.length;
        if (line.length !== width) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${label}[${i}] must have ${width} elements`,
            `${argumentPath(where, 2)}[${i}]=[] count=${line.length}`,
          );
        }
        const cells = [];
        for (let j = 0; j < width; j++) {
          const value = j in line ? line[j] : undefined;
          if (value === undefined) throw new TypeError(`${label}[${i}][${j}] is required`);
          checkCellValue(value, `${label}[${i}][${j}]`);
          cells.push(value);
        }
        grid.push(cells);
      }
      if (!width) return;
      if (row + grid.length > GRID_ROWS || col + width > GRID_COLS) {
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${label} reaches past the last row or column`,
          `${argumentPath(where, 2)}=[] row=${row} col=${col} rows=${grid.length} cols=${width}`,
        );
      }
      const raw = rawOf(this.#workbook);
      requireWorksheet(raw, this.#current());
      const cells = grid.flatMap((line, i) =>
        line.map((value, j) => {
          try {
            return blockEntry(runtime, raw, value, `${label}[${i}][${j}]`);
          } catch (e) {
            throw withCell(e, row + i, col + j);
          }
        }),
      );
      // The cells are one edit: an automatic mode calculates once, after the last cell.
      raw.beginEditBatch();
      try {
        raw.setCellBlock(
          this.#current(),
          { firstRow: row, firstCol: col, lastRow: row + grid.length - 1, lastCol: col + width - 1 },
          cells,
        );
      } catch (error) {
        try {
          raw.endEditBatch();
        } catch {
          // Keep the failed write's error when ending the edit also fails.
        }
        throw error;
      }
      raw.endEditBatch();
    }

    getCellFormat(row, col) {
      const raw = rawOf(this.#workbook);
      const { xfIndex, source } = raw.getEffectiveStyle(this.#current(), row, col);
      return cellFormatOf(raw, raw.getCellXf(xfIndex), source);
    }

    // One raw call: the C layer merges the patch with each XF of the range and refuses the whole patch together.
    updateCellFormat(range, patch) {
      const checked = checkCellFormatPatch(patch);
      rawOf(this.#workbook).updateCellFormat(this.#current(), range, checked);
    }

    // The handle of the table at sheet-local `index` on the sheet `sheet` is.
    #tableAt(raw, sheet, index) {
      const id = raw.getTableRuntimeId(sheet, index);
      let table = this.#tables.get(id);
      if (table === undefined) {
        table = tableState.create(this, id);
        this.#tables.set(id, table);
      }
      return table;
    }

    listTables() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const n = raw.getTableCount(sheet);
      const tables = [];
      for (let i = 0; i < n; i++) tables.push(this.#tableAt(raw, sheet, i));
      return tables;
    }

    // A position, a name resolved among this sheet's tables, or the sheet's own handle.
    table(ref) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const named = (kind, value, label) => handleIndex(this, kind, value, label);
      const [index] = resolveRef(raw, sheet, 'Sheet.table', [0, 'table'], [ref], named);
      requireIndex(index, argLabel('Sheet.table', 0), 'position');
      const count = raw.getTableCount(sheet);
      if (index >= count) {
        throw new FormulonError(
          StatusCode.IndexOutOfRange,
          `${argLabel('Sheet.table', 0)} ${index} ${pastCount(count, 'item')}`,
          `table=${index} count=${count}`,
        );
      }
      return this.#tableAt(raw, sheet, index);
    }

    // Omitted `columns` reach the raw method empty, which takes the names from the header cells.
    addTable(input) {
      requireObject(input, argLabel('Sheet.addTable', 0));
      const nameLabel = argLabel('Sheet.addTable', 0, 'name');
      if (input.name === null || input.name === undefined) throw new TypeError(`${nameLabel} is required`);
      if (typeof input.name !== 'string') throw new TypeError(`${nameLabel} must be a string`);
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      if (namesACell(raw, input.name)) {
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${nameLabel} must not be a cell address`,
          `input.name="${input.name}"`,
        );
      }
      const spec = input.columns == null ? { ...input, columns: [] } : input;
      return trackCountedEdit(
        raw,
        () => raw.addTable(sheet, spec),
        (index) => this.#tableAt(raw, sheet, index),
        () => raw.getTableCount(sheet) - 1,
      );
    }

    // An inline `format` is added with the rule in one call, so a refused rule leaves no differential format behind.
    addCfRule(input) {
      const where = 'Sheet.addCfRule';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const label = argLabel(where, 0);
      input = colorInputs(input, label);
      if (isObject(input) && present(input.format)) {
        if (present(input.dxfIndex)) throw new TypeError(`${label}.format must not be given with dxfIndex`);
        const format = requireObject(input.format, `${label}.format`);
        refuseOtherKeys(`${label}.format`, format, DXF_INPUT_KEYS);
      }
      return raw.addCfRule(sheet, input);
    }

    // Before anything is applied, the engine refuses a key the rule's kind does not use and the patch check a key
    // the patch lacks, `format` included (a patch sets `dxfIndex`).
    updateCfRule(cfRule, patch) {
      const where = 'Sheet.updateCfRule';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      patch = colorInputs(patch, argLabel(where, 1));
      const [ref] = resolveRef(raw, sheet, where, [0, 'cfRule'], [cfRule, patch]);
      if (isObject(patch)) {
        const current = this.#cfRuleByRef(raw, sheet, ref, where);
        const { type } = current;
        const used = CF_PATCH_KEYS[type] ?? [];
        // `null` on a key the rule's type does not use is "not specified", and a key equal to the rule's current
        // value changes nothing, so a read record passes back.
        const specified = {};
        for (const [key, value] of Object.entries(patch)) {
          if (value === undefined || (value === null && !used.includes(key))) continue;
          if (sameValue(value, current[key])) continue;
          specified[key] = value;
        }
        patch = specified;
        if (typeof patch.type === 'number' && patch.type !== type) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${argLabel(where, 1, 'type')} must equal the type of the rule; remove the rule and add one`,
            `${argumentPath(where, 1, 'type')}=${patch.type}`,
          );
        }
        if (present(patch.ranges)) {
          patch = withRanges(raw, where, patch);
        }
      }
      this.#patch(where, patch, (raw, sheet, given) => raw.updateCfRule(sheet, ref, given), undefined, ['ranges']);
    }

    // The rule `ref` names, a position or an id matched as ids are matched everywhere; an unknown id is `NotFound`.
    #cfRuleByRef(raw, sheet, ref, where) {
      const rule = raw.getCfRule(sheet, ref);
      if (rule !== null && rule !== undefined) return rule;
      throw new FormulonError(
        StatusCode.NotFound,
        `${argLabel(where, 0)} names no conditional-format rule`,
        memberContext(argumentPath(where, 0), ref),
      );
    }

    // The raw call addresses a keyed element by its key: a position names the key read there.
    #idOf(ref, where, kind) {
      if (typeof ref === 'string') return ref;
      if (typeof ref !== 'number') {
        throw new TypeError(`${argLabel(where, 0)} must be a position or a ${REF_KINDS[kind].noun}`);
      }
      requireIndex(ref, argLabel(where, 0), 'position');
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const count = REF_KINDS[kind].count(raw, sheet);
      if (ref >= count) {
        throw new FormulonError(
          StatusCode.IndexOutOfRange,
          `${argLabel(where, 0)} ${ref} ${pastCount(count, 'item')}`,
          `${argumentPath(where, 0)}=${ref} count=${count}`,
        );
      }
      return REF_KINDS[kind].key(raw, sheet, ref);
    }

    listValidations() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const n = raw.getValidationCount(sheet);
      const out = [];
      for (let i = 0; i < n; i++) out.push(raw.getValidation(sheet, i));
      return out;
    }

    // A position reads the element there and a key the element it names; an unknown key reads `null`.
    getValidation(validation) {
      const id = this.#idOf(validation, 'Sheet.getValidation', 'validation');
      return rawOf(this.#workbook).getValidation(this.#current(), id);
    }

    getCfRule(cfRule) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const [ref] = resolveRef(raw, sheet, 'Sheet.getCfRule', [0, 'cfRule'], [cfRule]);
      return raw.getCfRule(sheet, ref);
    }

    getProtectedRange(protectedRange) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const [ref] = resolveRef(raw, sheet, 'Sheet.getProtectedRange', [0, 'protectedRange'], [protectedRange]);
      return raw.getProtectedRange(sheet, ref);
    }

    removeValidation(validation) {
      const id = this.#idOf(validation, 'Sheet.removeValidation', 'validation');
      rawOf(this.#workbook).removeValidation(this.#current(), id);
    }

    // `ranges` is an array of `CellRect` / A1 text, or one A1 string; `null` clears the formulas and texts the type
    // allows.
    updateValidation(validation, patch) {
      const where = 'Sheet.updateValidation';
      const raw = rawOf(this.#workbook);
      if (isObject(patch) && present(patch.ranges)) {
        patch = withRanges(raw, where, patch);
      }
      this.#patch(
        where,
        patch,
        (raw, sheet, given) => raw.updateValidation(sheet, this.#idOf(validation, where, 'validation'), given),
        undefined,
        ['ranges'],
      );
    }

    // The handle of the pivot at `index` on the sheet `sheet` is.
    #pivotAt(raw, sheet, index) {
      const id = raw.getPivotRuntimeId(sheet, index);
      let pivot = this.#pivots.get(id);
      if (pivot === undefined) {
        pivot = pivotState.create(this, id);
        this.#pivots.set(id, pivot);
      }
      return pivot;
    }

    listPivots() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const n = raw.getPivotCount(sheet);
      const pivots = [];
      for (let i = 0; i < n; i++) pivots.push(this.#pivotAt(raw, sheet, i));
      return pivots;
    }

    pivot(index) {
      requireIndex(index, argLabel('Sheet.pivot', 0), 'position');
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const count = raw.getPivotCount(sheet);
      if (index >= count) {
        throw new FormulonError(
          StatusCode.IndexOutOfRange,
          `${argLabel('Sheet.pivot', 0)} ${index} ${pastCount(count, 'item')}`,
          `pivot=${index} count=${count}`,
        );
      }
      return this.#pivotAt(raw, sheet, index);
    }

    addPivot(input) {
      const where = 'Sheet.addPivot';
      requireObject(input, argLabel(where, 0));
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const label = argLabel(where, 0);
      const anchor = addressOf(raw, input.anchor, `${label}.anchor`);
      let { cacheId } = input;
      if (cacheId instanceof PivotCache) {
        if (cacheId.workbook !== this.#workbook) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${label}.cacheId must be a PivotCache of this workbook`,
            '',
          );
        }
        cacheId = cacheId.cacheId;
      }
      const index = raw.addPivot(
        sheet,
        requireString(input.name, `${label}.name`),
        requireNumber(requirePresent(cacheId, `${label}.cacheId`), `${label}.cacheId`),
        requireNumber(requirePresent(anchor.row, `${label}.anchor.row`), `${label}.anchor.row`),
        requireNumber(requirePresent(anchor.col, `${label}.anchor.col`), `${label}.anchor.col`),
      );
      return this.#pivotAt(raw, sheet, index);
    }

    // The handle of drawing object `objectId`, whose `DrawingProperties` is `record`.
    #drawingFor(raw, sheet, objectId, record) {
      let drawing = this.#drawings.get(objectId);
      if (drawing === undefined) {
        drawing = drawingState.create(drawingClass(raw, sheet, record), this, objectId, record.kind);
        this.#drawings.set(objectId, drawing);
      }
      return drawing;
    }

    // The object id a `number | Drawing` argument names.
    #drawingId(ref, where) {
      if (ref instanceof Drawing) {
        if (ref.sheet !== this) {
          throw new FormulonError(StatusCode.InvalidArgument, `${where} must be a Drawing of this sheet`, '');
        }
        return ref.objectId;
      }
      if (typeof ref !== 'number') throw new TypeError(`${where} must be a number or a Drawing`);
      return requireIndex(ref, where, 'quantity');
    }

    // The `DrawingProperties` of `objectId`; `NotFound` when the sheet's drawing has no such object.
    #drawingRecord(raw, sheet, objectId, key = 'object_id') {
      const record = raw.getDrawingObject(sheet, objectId);
      if (record === null) {
        throw new FormulonError(StatusCode.NotFound, "the sheet's drawing has no such object", `${key}=${objectId}`);
      }
      return record;
    }

    #lookupDrawing(ref, method) {
      const id = this.#drawingId(ref, argLabel(`Sheet.${method}`, 0));
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const key = argumentPath(`Sheet.${method}`, 0);
      return this.#drawingFor(raw, sheet, id, this.#drawingRecord(raw, sheet, id, key));
    }

    #typedDrawing(ref, cls, method) {
      const drawing = this.#lookupDrawing(ref, method);
      if (!(drawing instanceof cls)) {
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${argLabel(`Sheet.${method}`, 0)} is not a ${cls.name}`,
          `${argumentPath(`Sheet.${method}`, 0)}=${drawing.objectId}`,
        );
      }
      return drawing;
    }

    // The handle of an object just added with id `objectId`.
    #added(raw, sheet, objectId) {
      return this.#drawingFor(raw, sheet, objectId, this.#drawingRecord(raw, sheet, objectId));
    }

    drawing(objectId) {
      return this.#lookupDrawing(objectId, 'drawing');
    }

    picture(objectId) {
      return this.#typedDrawing(objectId, Picture, 'picture');
    }

    chart(objectId) {
      return this.#typedDrawing(objectId, Chart, 'chart');
    }

    getChart() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const objectId = raw.getChartsheetChart(sheet);
      return objectId === null ? null : this.chart(objectId);
    }

    shape(objectId) {
      return this.#typedDrawing(objectId, Shape, 'shape');
    }

    slicer(objectId) {
      return this.#typedDrawing(objectId, Slicer, 'slicer');
    }

    listDrawings() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      return raw.listDrawingObjects(sheet).map((record) => this.#drawingFor(raw, sheet, record.objectId, record));
    }

    listPictures() {
      return this.listDrawings().filter((drawing) => drawing instanceof Picture);
    }

    listCharts() {
      return this.listDrawings().filter((drawing) => drawing instanceof Chart);
    }

    listShapes() {
      return this.listDrawings().filter((drawing) => drawing instanceof Shape);
    }

    listSlicers() {
      return this.listDrawings().filter((drawing) => drawing instanceof Slicer);
    }

    addPicture(bytes, input) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const id = input === undefined ? raw.addImage(sheet, bytes) : raw.addImage(sheet, bytes, input);
      return this.#added(raw, sheet, id);
    }

    // `range` is a `SheetRect` or an A1 string (an unqualified one is on this sheet); the raw call takes the
    // qualified text as `source`.
    addChart(options) {
      const where = 'Sheet.addChart';
      const label = argLabel(where, 0);
      requireObject(options, label);
      if (options.source !== undefined) throw new TypeError(`${label} has no field source`);
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      if (options.title === '') {
        throw new FormulonError(
          StatusCode.InvalidArgument,
          `${label}.title must not be empty`,
          `${labelPath(label)}.title=`,
        );
      }
      const { range, ...rest } = colorInputs(options, label);
      if (present(rest.barDirection)) {
        chartTypeOptions(where, 0, rest.type, { barDirection: rest.barDirection });
      }
      const source = sheetRectText(raw, range, sheet, `${label}.range`);
      return this.#added(raw, sheet, raw.addChart(sheet, { ...rest, source }));
    }

    addShape(spec) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      spec = colorInputs(spec, argLabel('Sheet.addShape', 0));
      return this.#added(raw, sheet, raw.addShape(sheet, spec));
    }

    // The table may live on another sheet, so the raw call takes its sheet and its sheet-local index. A string
    // `column` is the table's column name, resolved as sheet names are.
    addSlicer(table, column, spec) {
      const where = 'Sheet.addSlicer';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      let tableSheet;
      let tableIndex;
      if (typeof table === 'string') {
        const found = raw.getTableIndex(table);
        if (found === null) {
          throw new FormulonError(
            StatusCode.NotFound,
            `${argLabel(where, 0)} names no table`,
            memberContext(argumentPath(where, 0), table),
          );
        }
        ({ sheet: tableSheet, index: tableIndex } = found);
      } else if (table instanceof Table) {
        if (table.workbook !== this.#workbook) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${argLabel(where, 0)} must be a Table of this workbook`,
            '',
          );
        }
        [, tableSheet, tableIndex] = tableState.locate(table);
      } else {
        throw new TypeError(`${argLabel(where, 0)} must be a table name or a Table`);
      }
      if (typeof column === 'string') {
        const at = raw.getTableColumnIndex(tableSheet, tableIndex, column);
        if (at === null) {
          throw new FormulonError(
            StatusCode.NotFound,
            `${argLabel(where, 1)} names no column`,
            memberContext(argumentPath(where, 1), column),
          );
        }
        column = at;
      }
      return this.#added(raw, sheet, raw.addSlicer(sheet, tableSheet, tableIndex, column, spec));
    }

    restoreDrawing(bytes, opts) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const id = opts === undefined ? raw.restoreDrawing(sheet, bytes) : raw.restoreDrawing(sheet, bytes, opts);
      return this.#added(raw, sheet, id);
    }

    // One raw remover takes an object of any kind.
    removeDrawing(objectId) {
      const drawing = this.#lookupDrawing(objectId, 'removeDrawing');
      return rawOf(this.#workbook).removeDrawingObject(this.#current(), drawing.objectId);
    }

    // The scroll origin and the pane origin read as cell addresses.
    getView() {
      const { topLeftRow, topLeftCol, paneTopLeftRow, paneTopLeftCol, ...view } = rawOf(this.#workbook).getView(
        this.#current(),
      );
      return {
        ...view,
        topLeft: { row: topLeftRow, col: topLeftCol },
        paneTopLeft: { row: paneTopLeftRow, col: paneTopLeftCol },
      };
    }

    // One raw call: the C layer merges the patch with the current view and refuses the whole patch together.
    updateView(patch) {
      const where = 'Sheet.updateView';
      const fields = PATCH_FIELDS[where];
      checkPatch(where, patch, fields);
      const raw = rawOf(this.#workbook);
      // `topLeft` and `paneTopLeft` reach the raw layer as their row / column pairs; a read-only key stays here.
      patch = { ...patch };
      for (const read of READ_ONLY_KEYS[where]) delete patch[read];
      for (const [key, rowKey, colKey] of [
        ['topLeft', 'topLeftRow', 'topLeftCol'],
        ['paneTopLeft', 'paneTopLeftRow', 'paneTopLeftCol'],
      ]) {
        const value = patch[key];
        delete patch[key];
        if (value === undefined) continue;
        const label = recordLabel(where, [key]);
        const cell = addressOf(raw, value, label);
        patch[rowKey] = requireIndex(cell.row, `${label}.row`, 'coordinate');
        patch[colKey] = requireIndex(cell.col, `${label}.col`, 'coordinate');
      }
      raw.updateView(this.#current(), patch);
    }

    updatePrintOptions(patch) {
      const where = 'Sheet.updatePrintOptions';
      checkPatch(where, patch, PATCH_FIELDS[where]);
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      raw.updatePrintOptions(
        sheet,
        withoutUnstated(patch, () => raw.getPrintOptions(sheet)),
      );
    }

    // `null` and `''` both clear a section.
    updateHeaderFooter(patch) {
      const where = 'Sheet.updateHeaderFooter';
      checkPatch(where, patch, PATCH_FIELDS[where]);
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      raw.updateHeaderFooter(
        sheet,
        withoutUnstated(patch, () => raw.getHeaderFooter(sheet)),
      );
    }

    getPrintArea() {
      const areas = rawOf(this.#workbook).getPrintArea(this.#current());
      return areas.length === 0 ? null : areas;
    }

    getColumnWidthPt(col, mode) {
      mode = geometryMode(mode, 'Sheet.getColumnWidthPt', 1);
      return rawOf(this.#workbook).getColumnWidthPt(this.#current(), col, mode);
    }

    convertColumnCharsToPt(chars, mode) {
      mode = geometryMode(mode, 'Sheet.convertColumnCharsToPt', 1);
      return rawOf(this.#workbook).convertColumnCharsToPt(this.#current(), mode, chars);
    }

    convertColumnPtToChars(pt, mode) {
      mode = geometryMode(mode, 'Sheet.convertColumnPtToChars', 1);
      return rawOf(this.#workbook).convertColumnPtToChars(this.#current(), mode, pt);
    }

    getCellRectPt(range, mode) {
      mode = geometryMode(mode, 'Sheet.getCellRectPt', 1);
      return rawOf(this.#workbook).getCellRectPt(this.#current(), range, mode);
    }

    getWidthModel(mode) {
      mode = geometryMode(mode, 'Sheet.getWidthModel', 0);
      return rawOf(this.#workbook).getWidthModel(this.#current(), mode);
    }

    addSparklineGroup(spec) {
      const where = 'Sheet.addSparklineGroup';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const stored = isObject(spec) ? (spec[STORED_DATE_AXIS] ?? null) : null;
      spec = colorInputs(spec, argLabel(where, 0));
      requireObject(spec, argLabel(where, 0));
      return raw.addSparklineGroup(sheet, encodeSparklineGroup(raw, sheet, spec, where, stored));
    }

    listSparklineGroups() {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const n = raw.getSparklineGroupCount(sheet);
      const groups = [];
      for (let i = 0; i < n; i++) groups.push(decodeSparklineGroup(raw, raw.getSparklineGroup(sheet, i), sheet));
      return groups;
    }

    getSparklineGroup(sparklineGroup) {
      const raw = rawOf(this.#workbook);
      const id = this.#idOf(sparklineGroup, 'Sheet.getSparklineGroup', 'sparklineGroup');
      const sheet = this.#current();
      const group = raw.getSparklineGroup(sheet, id);
      return group === null ? null : decodeSparklineGroup(raw, group, sheet);
    }

    removeSparklineGroup(sparklineGroup) {
      const id = this.#idOf(sparklineGroup, 'Sheet.removeSparklineGroup', 'sparklineGroup');
      rawOf(this.#workbook).removeSparklineGroup(this.#current(), id);
    }

    // The raw update merges the patch with the stored group; without `sparklines` it keeps the group's own.
    updateSparklineGroup(sparklineGroup, patch) {
      const where = 'Sheet.updateSparklineGroup';
      const stored = isObject(patch) ? (patch[STORED_DATE_AXIS] ?? null) : null;
      patch = colorInputs(patch, argLabel(where, 1));
      checkSparklinePatch(where, patch);
      // `dateAxisRange` takes a record or text, which the one type word of the table cannot say.
      const range = isObject(patch) ? patch.dateAxisRange : undefined;
      if (range !== undefined && range !== null && typeof range !== 'string' && !isObject(range)) {
        throw new TypeError(`${argLabel(where, 1, 'dateAxisRange')} must be a SheetRect, an A1 string or null`);
      }
      this.#patch(
        where,
        patch,
        (raw, sheet, given) =>
          raw.updateSparklineGroup(sheet, this.#idOf(sparklineGroup, where, 'sparklineGroup'), given),
        (raw, sheet, given) => encodeSparklineGroup(raw, sheet, given, where, stored),
        ['dateAxisRange'],
      );
    }

    // As `updateSparklineGroup`; without `ranges` the raw call keeps the stored ranges, unparsed ones included.
    // `ranges` is an array of `CellRect` / A1 text, or one A1 string.
    updateProtectedRange(protectedRange, patch) {
      const where = 'Sheet.updateProtectedRange';
      const raw = rawOf(this.#workbook);
      if (isObject(patch) && present(patch.ranges)) {
        patch = withRanges(raw, where, patch);
      }
      this.#patch(where, patch, (raw, sheet, given) => raw.updateProtectedRange(sheet, protectedRange, given));
    }

    // Checks the patch of `where` and hands its given keys to `write`; the raw call merges them with the stored
    // record. `encode` turns the given keys into the raw record's; `loose` names keys the caller has typed, which
    // `checkPatch` leaves alone.
    #patch(where, patch, write, encode = (_raw, _sheet, given) => given, loose = []) {
      const fields = PATCH_FIELDS[where];
      const nullable = PATCH_NULLABLE[where];
      // A loose key's value is the caller's to check; its `null` still meets the null rule.
      const untyped = Object.fromEntries(
        loose.map((key) => [key, isObject(patch) && patch[key] === null ? null : undefined]),
      );
      checkPatch(where, isObject(patch) ? { ...patch, ...untyped } : patch, fields, nullable);
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const typed = { ...nullable, ...Object.fromEntries(loose.map((key) => [key, 'object'])) };
      write(raw, sheet, encode(raw, sheet, appliedFields(patch, fields, typed)));
    }

    // `range` and an input cell are `CellRect` / `CellAddress` or A1 text; the raw call takes `rect`.
    addDataTable(input) {
      const where = 'Sheet.addDataTable';
      const label = argLabel(where, 0);
      requireObject(input, label);
      const raw = rawOf(this.#workbook);
      const spec = { rect: requireRect(raw, input.range, `${label}.range`) };
      for (const key of ['rowInput', 'columnInput']) {
        if (!present(input[key])) continue;
        const { row, col } = addressOf(raw, input[key], `${label}.${key}`);
        spec[key] = { row, col };
      }
      return raw.addDataTable(this.#current(), spec);
    }

    // `range` is a `CellRect` or A1 text (expanded before this runs); the merged range comes back as stored.
    addMerge(range) {
      return rawOf(this.#workbook).addMerge(this.#current(), range);
    }

    setValue(row, col, value) {
      const valueLabel = argLabel('Sheet.setValue', 2);
      if (value === null) return this.setBlank(row, col);
      switch (typeof value) {
        case 'number':
          return this.setNumber(row, col, value);
        case 'string':
          return value.startsWith('=') ? this.setFormula(row, col, value) : this.setText(row, col, value);
        case 'boolean':
          return this.setBool(row, col, value);
        case 'object':
          if (value instanceof ExcelError) return this.setError(row, col, value.code);
          if (value instanceof ExcelPicture) return this.#setPicture(row, col, value.pictureId);
          if (value instanceof Date) return this.#setDate(row, col, value);
          if (Array.isArray(value)) break;
          switch (value.kind) {
            case ValueKind.Blank:
              return this.setBlank(row, col);
            case ValueKind.Number:
              return this.setNumber(row, col, requireValueField(value, 'number', 'number', valueLabel));
            case ValueKind.Bool:
              return this.setBool(row, col, requireValueField(value, 'boolean', 'boolean', valueLabel));
            case ValueKind.Text:
              return this.setText(row, col, requireValueField(value, 'text', 'string', valueLabel));
            case ValueKind.Error:
              return this.setError(row, col, requireValueField(value, 'errorCode', 'number', valueLabel));
            case ValueKind.Picture:
              return this.#setPicture(
                row,
                col,
                checkedPictureId(valueLabel, 'pictureId', requireValueField(value, 'pictureId', 'number', valueLabel)),
              );
          }
          break;
      }
      throw new TypeError(`${valueLabel} must be a cell value`);
    }

    // Places the picture `pictureId` names; an id the workbook has no picture for is `NotFound`.
    #setPicture(row, col, pictureId) {
      rawOf(this.#workbook).setPictureValue(this.#current(), row, col, pictureId);
    }

    // The serial of the date's local fields; a General cell also gets the built-in date format.
    #setDate(row, col, date) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const [serial, timed] = dateSerial(runtime, date, raw.getDate1904(), argLabel('Sheet.setValue', 2));
      // The format follows a serial the write applied, also when the calculation after it threw.
      const formatAsDate = () => {
        const { xfIndex } = raw.getEffectiveStyle(sheet, row, col);
        if (raw.getCellXf(xfIndex).numFmtId !== 0) return;
        const rect = { firstRow: row, firstCol: col, lastRow: row, lastCol: col };
        const numFmtId = BUILTIN_NUM_FMT_IDS[timed ? DATE_TIME_FORMAT : DATE_FORMAT];
        const bases = raw.getRangeXfBases(sheet, rect);
        const xfs = bases.map((base) => raw.addCellXf(numFmtXf(raw.getCellXf(base), numFmtId)));
        raw.remapRangeXfs(sheet, rect, bases, xfs);
      };
      trackCountedEdit(raw, () => this.setNumber(row, col, serial), formatAsDate);
    }

    // An omitted or `null` `author` means none; `null` removes the comment and does nothing when there is none.
    setComment(row, col, comment) {
      const where = 'Sheet.setComment';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      if (comment === null) return raw.setComment(sheet, row, col, null);
      const label = argLabel(where, 2);
      requireObject(comment, label);
      const author = comment.author == null ? '' : requireString(comment.author, `${label}.author`);
      const text = requireString(comment.text, `${label}.text`);
      raw.setComment(sheet, row, col, { author, text });
    }

    // `null` removes the picture and does nothing when there is none; an omitted or `null` `altText` means none.
    setCellPicture(row, col, picture) {
      const where = 'Sheet.setCellPicture';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      if (picture === null) return raw.setCellPicture(sheet, row, col, null);
      const label = argLabel(where, 2);
      requireObject(picture, label);
      const bytes = requireBytes(picture.bytes, where, argumentPath(where, 2, 'bytes'));
      const altText = picture.altText == null ? null : requireString(picture.altText, `${label}.altText`);
      raw.setCellPicture(sheet, row, col, { bytes, altText });
    }

    setHyperlink(link) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      raw.setHyperlink(sheet, hyperlinkInput(raw, link, 'Sheet.setHyperlink', 0));
    }

    // Replaces nothing; `link.range` is required.
    insertHyperlinkAt(index, link) {
      const where = 'Sheet.insertHyperlinkAt';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const at = requireIndex(index, argLabel(where, 0), 'position');
      raw.insertHyperlinkAt(sheet, at, hyperlinkInput(raw, link, where, 1));
    }

    insertCells(range, shift) {
      this.#editCells('Sheet.insertCells', 'insertCells', range, shift);
    }

    deleteCells(range, shift) {
      this.#editCells('Sheet.deleteCells', 'deleteCells', range, shift);
    }

    #editCells(where, rawName, range, shift) {
      const raw = rawOf(this.#workbook);
      const rect = requireRect(raw, range, argLabel(where, 0));
      requireInteger(shift, argLabel(where, 1));
      raw[rawName](this.#current(), rect, shift);
    }

    setRowBreak(row, input) {
      this.#setBreak('Sheet.setRowBreak', 'setRowBreak', row, input);
    }

    setColumnBreak(col, input) {
      this.#setBreak('Sheet.setColumnBreak', 'setColumnBreak', col, input);
    }

    // `input` is a `PageBreakInput` or the `RowBreak` / `ColumnBreak` read back, whose `row` / `col` is ignored;
    // `null` removes the break.
    #setBreak(where, rawName, position, input) {
      let record = null;
      if (input !== null) {
        const label = argLabel(where, 1);
        requireObject(input, label);
        refuseOtherKeys(label, input, [...READ_ONLY_KEYS[where], 'first', 'last', 'manual']);
        record = { ...input };
        for (const read of READ_ONLY_KEYS[where]) delete record[read];
      }
      rawOf(this.#workbook)[rawName](this.#current(), position, record);
    }

    // `null` removes the protection; a record sets the whole protection, a `null` flag or spin count being omitted.
    setSheetProtection(protection) {
      const where = 'Sheet.setSheetProtection';
      const source = 'Sheet.updateSheetProtection';
      if (protection !== null) {
        const fields = { ...PATCH_FIELDS[source], spinCount: 'number' };
        const nullable = strings('algorithmName', 'hashValue', 'saltValue', 'legacyPasswordHash');
        protection = withoutNulls(protection, fields);
        checkPatch(where, protection, fields, nullable, source);
      }
      rawOf(this.#workbook).setSheetProtection(this.#current(), protection);
    }

    // `cell` is a `CellAddress` or A1 text, `created` a `DateInput` or `null`; the raw record carries the row and
    // column and the C stamp.
    addThreadedComment(comment) {
      const where = 'Sheet.addThreadedComment';
      requireObject(comment, argLabel(where, 0));
      const { cell, created, ...rest } = comment;
      const input = { ...rest };
      if (present(cell)) {
        const { row, col } = addressOf(rawOf(this.#workbook), cell, argLabel(where, 0, 'cell'));
        input.row = row;
        input.col = col;
      }
      if (present(created)) {
        input.created = civilStamp(toCivil(created, where, argumentPath(where, 0, 'created'), { utc: true }));
      }
      return rawOf(this.#workbook).addThreadedComment(this.#current(), input);
    }

    // With a cell (A1 text, or `row` and `col`) only the threads anchored there: the opener and its replies.
    listThreadedComments(...cell) {
      const where = 'Sheet.listThreadedComments';
      const raw = rawOf(this.#workbook);
      const comments = raw.listThreadedComments(this.#current()).map(threadedCommentRead);
      if (cell.length === 0 || cell[0] === undefined) return comments;
      const at =
        typeof cell[0] === 'string'
          ? cellAddress(raw, cell[0], `${where} a1`)
          : {
              firstRow: requireGridIndex(cell[0], GRID_ROWS, `${where} row`),
              firstCol: requireGridIndex(cell[1], GRID_COLS, `${where} col`),
            };
      const ids = new Set();
      return comments.filter((comment) => {
        const reply = present(comment.parentId) && comment.parentId !== '';
        const kept = reply
          ? ids.has(comment.parentId)
          : comment.cell.row === at.firstRow && comment.cell.col === at.firstCol;
        if (kept) ids.add(comment.id);
        return kept;
      });
    }

    getThreadedComment(id) {
      const comment = rawOf(this.#workbook).getThreadedComment(this.#current(), id);
      return comment === null ? null : threadedCommentRead(comment);
    }

    // `today` is a `DateInput`; omitted, the engine measures from the pinned clock, else the current date.
    evaluateCfRange(range, options) {
      const where = 'Sheet.evaluateCfRange';
      const raw = rawOf(this.#workbook);
      const input = {};
      let timePeriodRules = true;
      if (options !== undefined && options !== null) {
        const label = argLabel(where, 1);
        requireObject(options, label);
        refuseOtherKeys(label, options, ['today', 'timePeriodRules']);
        if (present(options.timePeriodRules)) {
          timePeriodRules = requireBoolean(options.timePeriodRules, `${label}.timePeriodRules`);
        }
        if (present(options.today)) {
          // Validated either way; `today` is ignored when time-period rules are off.
          const today = toCivil(options.today, where, argumentPath(where, 1, 'today'));
          if (timePeriodRules) {
            const civil = { ...today, hour: 0, minute: 0, second: 0 };
            input.todaySerial = civilSerial(runtime, civil, raw.getDate1904());
          }
        }
      }
      input.timePeriodRules = timePeriodRules;
      return raw.evaluateCfRange(this.#current(), range, input);
    }

    // An `ExcelError` names its `ErrorCode`.
    setError(row, col, error) {
      const code = error instanceof ExcelError ? error.code : error;
      rawOf(this.#workbook).setError(this.#current(), row, col, code);
    }

    // The candidate is coerced as `setValue` coerces a value, except that a string is always text.
    validateValue(row, col, value) {
      const where = 'Sheet.validateValue';
      const raw = rawOf(this.#workbook);
      const proposed = valueRecord(runtime, raw, value, argLabel(where, 2));
      return raw.validateValue(this.#current(), row, col, proposed);
    }

    // Only the keys the patch gives reach the engine; a record's other fields are ignored.
    updateThreadedComment(id, patch) {
      const where = 'Sheet.updateThreadedComment';
      const fields = PATCH_FIELDS[where];
      checkPatch(where, patch, fields);
      rawOf(this.#workbook).updateThreadedComment(this.#current(), id, appliedFields(patch, fields));
    }

    // `range` is a `CellRect` or an A1 range of this sheet.
    setArrayFormula(arrayFormula) {
      const where = 'Sheet.setArrayFormula';
      const label = argLabel(where, 0);
      requireObject(arrayFormula, label);
      const raw = rawOf(this.#workbook);
      const rect = requireRect(raw, arrayFormula.range, `${label}.range`);
      const formula = requireString(arrayFormula.formula, `${label}.formula`);
      raw.setArrayFormula(this.#current(), rect, formula);
    }

    // Each axis is a `Span` or an A1 span (`'1:2'`, `'$3'`, `'B'`, `'A:B'`), or `null` for none.
    setPrintTitles(titles) {
      const where = 'Sheet.setPrintTitles';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      if (titles === null) return raw.setPrintTitles(sheet, null);
      requireObject(titles, argLabel(where, 0));
      const span = (axis, key) => {
        const value = titles[key];
        if (typeof value !== 'string') return value;
        const [first, last] = spanAddress(raw, value, axis, argLabel(where, 0, key));
        return { first, last };
      };
      raw.setPrintTitles(sheet, { ...titles, rows: span('row', 'rows'), columns: span('col', 'columns') });
    }

    updatePageSetup(setup) {
      const where = 'Sheet.updatePageSetup';
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      checkForwardedPatch(where, setup, PATCH_FIELDS[where]);
      raw.updatePageSetup(
        sheet,
        withoutUnstated(setup, () => raw.getPageSetup(sheet)),
      );
    }

    // `runs` is an array of `{ start, end, text }` records, all three keys required, or `null` for none.
    setCellPhoneticRuns(row, col, runs) {
      const where = 'Sheet.setCellPhoneticRuns';
      const label = argLabel(where, 2);
      const given = runs === null ? [] : requireArray(runs, label);
      const checked = given.map((run, i) => {
        const runLabel = `${label}[${i}]`;
        requireElementObject(run, runLabel);
        refuseOtherKeys(runLabel, run, ['start', 'end', 'text']);
        for (const key of ['start', 'end', 'text']) {
          if (run[key] === undefined || run[key] === null) throw new TypeError(`${runLabel}.${key} is required`);
        }
        return {
          start: requireInteger(run.start, `${runLabel}.start`),
          end: requireInteger(run.end, `${runLabel}.end`),
          text: requireString(run.text, `${runLabel}.text`),
        };
      });
      rawOf(this.#workbook).setCellPhoneticRuns(this.#current(), row, col, checked);
    }

    getCellPhoneticRuns(row, col) {
      const raw = rawOf(this.#workbook);
      const sheet = this.#current();
      const count = raw.getCellPhoneticRunCount(sheet, row, col);
      const runs = [];
      for (let i = 0; i < count; i++) runs.push(raw.getCellPhoneticRun(sheet, row, col, i));
      return runs;
    }
  }

  // The raw record of a hyperlink: the text fields checked, an A1 `range` (required) as a `CellRect`.
  function hyperlinkInput(raw, link, where, position) {
    const label = argLabel(where, position);
    requireObject(link, label);
    // `target` is required, `null` included: `null` is a link without an external target.
    if (link.target === undefined) throw new TypeError(`${label}.target is required`);
    for (const field of ['target', 'location', 'display', 'tooltip']) {
      if (present(link[field])) requireString(link[field], `${label}.${field}`);
    }
    return { ...link, range: requireRect(raw, link.range, `${label}.range`) };
  }

  class Workbook {
    #handle;
    #sheets;
    #pivotCaches = new Map();
    #disposed = false;
    #deleted = false;
    #ooxml;
    #hostFunctionHolders;
    #hostResults;
    // The registry's unregister token: an object of its own, so whoever sees the token cannot reach the workbook.
    #registration = {};

    constructor(key, raw) {
      if (key !== token) {
        throw new TypeError(
          'Workbook has no public constructor; use Workbook.load, createDefault, createEmpty or createForProfile',
        );
      }
      this.#handle = raw;
      this.#sheets = [];
      this.#hostResults = { raw, logSettings, listener: null, notificationQueued: false };
      if (registry !== undefined) this.#hostFunctionHolders = new Set();
      registry?.register(this, raw, this.#registration);
      const count = raw.getSheetCount();
      for (let i = 0; i < count; i++) this.#sheets.push(sheetState.create(this, i, raw.getSheetName(i)));
    }

    static {
      rawOf = (workbook) => workbook.#raw;
      liveRaw = (workbook) => {
        workbook.#alive();
        return workbook.#raw;
      };
      isDisposed = (workbook) => workbook.#disposed;
      insertSheet = (workbook, position) => workbook.#insert(position);
      moveSheet = (workbook, from, insertBefore) => workbook.#move(from, insertBefore);
      pivotCacheOf = (workbook, cacheId) => workbook.#cacheHandle(cacheId);
    }

    static load(bytes, options) {
      refuseHostCallbackReentry();
      const data = requireBytes(bytes, 'Workbook.load', 'bytes');
      if (Array.isArray(options)) throw new TypeError(argumentMessage('Workbook.load', 'options', 'must be an object'));
      if (isObject(options)) refuseOtherKeys(argLabel('Workbook.load', 1), options, ['profileId']);
      return new Workbook(token, Raw.load(data, options));
    }

    static createDefault() {
      refuseHostCallbackReentry();
      return new Workbook(token, Raw.createDefault());
    }

    static createEmpty() {
      refuseHostCallbackReentry();
      return new Workbook(token, Raw.createEmpty());
    }

    static createForProfile(profileId) {
      refuseHostCallbackReentry();
      return new Workbook(token, Raw.createForProfile(profileId));
    }

    get disposed() {
      return this.#disposed;
    }

    get ooxml() {
      this.#alive();
      this.#ooxml ??= ooxmlState.workbook(this);
      return this.#ooxml;
    }

    *[Symbol.iterator]() {
      yield* this.listSheets();
    }

    // With a registry (the WASM entries), the raw object is deleted here as a collection would delete it.
    dispose() {
      if (this.#disposed) return;
      if (activeCalls.get(this) > 0) {
        throw new FormulonError(
          StatusCode.GraphRecalcReentrant,
          'cannot dispose Workbook during an active method call',
          '',
        );
      }
      this.#handle.dispose();
      this.#disposed = true;
      this.#hostResults.raw = null;
      this.#hostResults.listener = null;
      if (registry !== undefined) {
        registry.unregister(this.#registration);
        this.#handle.delete();
        this.#deleted = true;
      }
    }

    // The raw workbook. Once `dispose()` has deleted it, every access throws `BindingInvalidHandle`; a raw
    // object that survives its disposal answers for itself.
    get #raw() {
      if (this.#deleted) this.#alive();
      return this.#handle;
    }

    #alive() {
      if (this.#disposed) throw new FormulonError(StatusCode.BindingInvalidHandle, 'the workbook is disposed', '');
    }

    #renumber() {
      for (const [i, sheet] of this.#sheets.entries()) sheetState.place(sheet, i);
    }

    #insert(position) {
      const sheet = sheetState.create(this, position, this.#raw.getSheetName(position));
      this.#sheets.splice(position, 0, sheet);
      this.#renumber();
      return sheet;
    }

    // `insertBefore` is a `SheetRef` of the list before the move, or `null` for the end.
    #move(from, insertBefore) {
      const before =
        insertBefore === null
          ? this.#sheets.length
          : this.#insertBefore(insertBefore, 'move', argumentPath('Sheet.move', 0), 'Sheet');
      const to = before > from ? before - 1 : before;
      trackCountedEdit(
        this.#raw,
        () => this.#raw.moveSheet(from, before),
        () => {
          if (to === from) return;
          const [moved] = this.#sheets.splice(from, 1);
          this.#sheets.splice(to, 0, moved);
          this.#renumber();
        },
      );
    }

    // The position an `insertBefore` option names: a `SheetRef`, or `null` / omitted for the end.
    #insertPosition(options, method, position) {
      const where = `Workbook.${method}`;
      if (options === undefined || options === null) return this.#sheets.length;
      const label = argLabel(where, position);
      requireObject(options, label);
      refuseOtherKeys(label, options, method === 'addSheet' ? ['insertBefore'] : ['insertBefore', 'newName']);
      const { insertBefore } = options;
      return insertBefore === undefined || insertBefore === null
        ? this.#sheets.length
        : this.#insertBefore(insertBefore, method, argumentPath(where, position, 'insertBefore'));
    }

    // A `SheetRef` the sheet lands before, where the sheet count (one past the last index) appends.
    #insertBefore(ref, method, path, owner = 'Workbook') {
      if (typeof ref === 'number' && ref === this.#sheets.length) {
        this.#alive();
        return ref;
      }
      return this.#resolve(ref, method, path, owner);
    }

    // Resolves a `SheetRef` the way `sheet(key)` does; `owner`, `method` and `path` (that of the argument or record
    // field holding `ref`) word the errors.
    #resolve(ref, method, path, owner = 'Workbook') {
      const where = `${owner}.${method} ${path}`;
      if (ref instanceof Sheet) {
        if (ref.workbook !== this) {
          throw new FormulonError(StatusCode.InvalidArgument, `${where} must be a Sheet of this workbook`, '');
        }
        return ref.index;
      }
      if (typeof ref === 'string') {
        this.#alive();
        const index = this.#raw.getSheetIndex(ref);
        if (index === null) {
          throw new FormulonError(StatusCode.NotFound, `${where} names no sheet`, memberContext(path, ref));
        }
        return index;
      }
      if (typeof ref === 'number') {
        requireIndex(ref, where, 'sheet');
        this.#alive();
        if (ref >= this.#sheets.length) {
          throw new FormulonError(
            StatusCode.SheetIndexOutOfRange,
            `${where} ${ref} ${pastCount(this.#sheets.length, 'sheet')}`,
            `${path}=${ref} sheet_count=${this.#sheets.length}`,
          );
        }
        return ref;
      }
      throw new TypeError(`${where} must be a sheet name, a sheet index or a Sheet`);
    }

    sheet(key) {
      return this.#sheets[this.#resolve(key, 'sheet', argumentPath('Workbook.sheet', 0))];
    }

    listSheets() {
      this.#alive();
      return [...this.#sheets];
    }

    get sheetCount() {
      this.#alive();
      return this.#sheets.length;
    }

    // A well-typed `SheetRef` that names no sheet of this workbook is `false`; any other argument is a `TypeError`.
    hasSheet(ref) {
      this.#alive();
      if (ref instanceof Sheet) return this.#sheets.includes(ref);
      if (typeof ref === 'string') return this.#raw.getSheetIndex(ref) !== null;
      if (typeof ref === 'number') {
        if (!Number.isInteger(ref)) throw new RangeError(`${argLabel('Workbook.hasSheet', 0)} must be an integer`);
        return ref >= 0 && ref < this.#sheets.length;
      }
      throw new TypeError(`${argLabel('Workbook.hasSheet', 0)} must be a sheet name, a sheet index or a Sheet`);
    }

    addHostFunction(input, callback) {
      const where = 'Workbook.addHostFunction';
      if (typeof callback !== 'function') {
        throw new TypeError(argumentMessage(where, argumentPath(where, 1), 'must be a function'));
      }
      const record = hostFunctionInput(input);
      const raw = this.#raw;
      const carrier = makeHostRegistration(runtime, callback, record, new WeakRef(this.#hostResults), logSettings);
      // A finalization registry comes exactly with the runtimes whose raw it releases; those hold the holder weakly.
      if (registry === undefined) return raw.addHostFunction(record, carrier);

      const holders = this.#hostFunctionHolders;
      const holder = { ...carrier, release: () => holders.delete(holder) };
      const registrationToken = new WeakRef(holder);
      holders.add(holder);
      let retained = false;
      try {
        return trackCountedEdit(
          raw,
          () => raw.addHostFunction(record, registrationToken),
          (name) => {
            retained = true;
            return name;
          },
        );
      } finally {
        if (!retained) holder.release();
      }
    }

    removeHostFunction(name) {
      return this.#raw.removeHostFunction(requireString(name, argLabel('Workbook.removeHostFunction', 0)));
    }

    clearHostFunctions() {
      return this.#raw.clearHostFunctions();
    }

    getHostFunction(name) {
      const record = this.#raw.getHostFunction(requireString(name, argLabel('Workbook.getHostFunction', 0)));
      return record == null ? null : hostFunctionRecord(record);
    }

    listHostFunctions() {
      return this.#raw.listHostFunctions().map(hostFunctionRecord);
    }

    setHostResultListener(listener) {
      if (listener !== null && typeof listener !== 'function') {
        throw new TypeError(argumentMessage('Workbook.setHostResultListener', 'listener', 'must be a function'));
      }
      this.#hostResults.listener = listener;
    }

    activeSheet() {
      this.#alive();
      return this.#sheets[this.#raw.activeSheet()];
    }

    setActiveSheet(sheet) {
      this.#raw.setActiveSheet(this.#resolve(sheet, 'setActiveSheet', argumentPath('Workbook.setActiveSheet', 0)));
    }

    // An omitted or `null` name takes the profile's next default sheet name.
    addSheet(name, options) {
      const where = 'Workbook.addSheet';
      const given = requireOptionalString(name, argLabel(where, 0));
      const before = this.#insertPosition(options, 'addSheet', 1);
      return trackCountedEdit(
        this.#raw,
        () => this.#raw.addSheet(given, before),
        (position) => this.#insert(position),
        () => before,
      );
    }

    // An omitted or `null` new name names the copy as Excel does (`Src (2)`).
    copySheet(source, options) {
      const index = this.#resolve(source, 'copySheet', argumentPath('Workbook.copySheet', 0));
      const before = this.#insertPosition(options, 'copySheet', 1);
      const newName = requireOptionalString(options?.newName, argLabel('Workbook.copySheet', 1, 'newName'));
      return trackCountedEdit(
        this.#raw,
        () => this.#raw.copySheet(index, before, newName),
        (position) => this.#insert(position),
        () => before,
      );
    }

    removeSheet(sheet) {
      const index = this.#resolve(sheet, 'removeSheet', argumentPath('Workbook.removeSheet', 0));
      trackCountedEdit(
        this.#raw,
        () => this.#raw.removeSheet(index),
        () => {
          const [removed] = this.#sheets.splice(index, 1);
          sheetState.place(removed, -1);
          this.#renumber();
        },
      );
    }

    // The one workbook-wide table lookup: tables are added, listed and removed on their `Sheet`.
    table(name) {
      requireString(name, argLabel('Workbook.table', 0));
      this.#alive();
      const found = this.#raw.getTableIndex(name);
      if (found === null) {
        throw new FormulonError(
          StatusCode.NotFound,
          `${argLabel('Workbook.table', 0)} names no table`,
          memberContext(argumentPath('Workbook.table', 0), name),
        );
      }
      return sheetState.tableHandleAt(this.#sheets[found.sheet], found.index);
    }

    // The handle of the pivot cache `cacheId`, whether or not the workbook has it now.
    #cacheHandle(cacheId) {
      let cache = this.#pivotCaches.get(cacheId);
      if (cache === undefined) {
        cache = cacheState.create(this, cacheId);
        this.#pivotCaches.set(cacheId, cache);
      }
      return cache;
    }

    // The cache id a `number | PivotCache` argument names.
    #cacheId(ref, where) {
      if (ref instanceof PivotCache) {
        if (ref.workbook !== this) {
          throw new FormulonError(StatusCode.InvalidArgument, `${where} must be a PivotCache of this workbook`, '');
        }
        return ref.cacheId;
      }
      if (typeof ref !== 'number') throw new TypeError(`${where} must be a number or a PivotCache`);
      return requireIndex(ref, where, 'quantity');
    }

    listPivotCaches() {
      this.#alive();
      return this.#raw.listPivotCaches().map((cacheId) => this.#cacheHandle(cacheId));
    }

    pivotCache(cacheId) {
      const id = this.#cacheId(cacheId, argLabel('Workbook.pivotCache', 0));
      this.#alive();
      if (!this.#raw.listPivotCaches().includes(id)) {
        throw new FormulonError(
          StatusCode.NotFound,
          `${argLabel('Workbook.pivotCache', 0)} names no pivot cache`,
          `${argumentPath('Workbook.pivotCache', 0)}=${id}`,
        );
      }
      return this.#cacheHandle(id);
    }

    addPivotCache(requestedId) {
      let requested = 0;
      if (requestedId !== undefined && requestedId !== null) {
        requireNumber(requestedId, argLabel('Workbook.addPivotCache', 0));
        if (requestedId === 0) {
          throw new FormulonError(
            StatusCode.InvalidArgument,
            `${argLabel('Workbook.addPivotCache', 0)} must not be 0; omit it to assign an id`,
            `${argumentPath('Workbook.addPivotCache', 0)}=0`,
          );
        }
        requested = requestedId;
      }
      return this.#cacheHandle(this.#raw.addPivotCache(requested));
    }

    removePivotCache(cacheId) {
      this.#raw.removePivotCache(this.#cacheId(cacheId, argLabel('Workbook.removePivotCache', 0)));
    }

    setPinnedNow(time) {
      if (time === null) return this.#raw.setPinnedNow(null);
      const where = 'Workbook.setPinnedNow';
      const civil = toCivil(time, where, argumentPath(where, 0));
      return this.#raw.setPinnedNow(...CIVIL_FIELDS.map((field) => civil[field]));
    }

    // The value is coerced as `Sheet.setValue` coerces one (a string is always text), a `Date` read under this
    // workbook's date system.
    formatValue(value, numberFormat) {
      const raw = this.#raw;
      const label = argLabel('Workbook.formatValue', 0);
      if (value === undefined || Array.isArray(value)) throw new TypeError(`${label} must be a cell value`);
      return raw.formatValue(valueRecord(runtime, raw, value, label), numberFormat);
    }

    // `range` is an A1 range, a `CellRect` or a `ParsedReference`, whose sheet name `options.sheetName` replaces.
    formatReference(range, options) {
      const where = 'Workbook.formatReference';
      const raw = this.#raw;
      const label = argLabel(where, 0);
      let rect = range;
      let rectLabel = label;
      let sheetName = null;
      if (isObject(range) && Object.hasOwn(range, 'range')) {
        rect = range.range;
        rectLabel = `${label}.range`;
        // `null` or omitted is an unqualified reference, as `parseReference` returns one.
        sheetName = present(range.sheetName) ? requireString(range.sheetName, `${label}.sheetName`) : null;
      }
      if (typeof rect === 'string') rect = rangeAddress(raw, rect, `${label}.range`);
      requireRectFields(rect, rectLabel);
      let absolute = false;
      if (options !== undefined && options !== null) {
        const optionsLabel = argLabel(where, 1);
        requireObject(options, optionsLabel);
        refuseOtherKeys(optionsLabel, options, ['sheetName', 'absolute']);
        if (present(options.absolute)) absolute = requireBoolean(options.absolute, `${optionsLabel}.absolute`);
        if (options.sheetName !== undefined) {
          sheetName = options.sheetName === null ? null : requireString(options.sheetName, `${optionsLabel}.sheetName`);
        }
      }
      const reference = sheetName === null ? { rect } : { sheetName, rect };
      return absolute ? raw.formatReference(reference, { absolute }) : raw.formatReference(reference);
    }

    getThemeFonts() {
      return this.#raw.getThemeFonts();
    }

    getThemeColors() {
      return this.#raw.getThemeColors();
    }

    setThemeColors(colors) {
      const where = 'Workbook.setThemeColors';
      requireObject(colors, argLabel(where, 0));
      const listLabel = argLabel(where, 0, 'colors');
      const list = requireArray(colors.colors, listLabel);
      if (list.length !== THEME_COLOR_COUNT) {
        throw new TypeError(`${listLabel} must be an array of ${THEME_COLOR_COUNT} RGB colours`);
      }
      const values = list.map((color, i) => {
        const label = `${listLabel}[${i}]`;
        if (color === undefined || color === null) throw new TypeError(`${label} must not be null`);
        const value = formatColor(color, label);
        if (value.kind !== ColorKind.Rgb) throw new TypeError(`${label} must be an RGB colour`);
        return value;
      });
      this.#raw.setThemeColors(values);
    }

    getDefaultFont() {
      return this.#raw.getDefaultFont();
    }

    setThemeScriptFont(font) {
      const where = 'Workbook.setThemeScriptFont';
      const label = argLabel(where, 0);
      requireObject(font, label);
      refuseOtherKeys(label, font, ['scheme', 'script', 'typeface']);
      this.#raw.setThemeScriptFont(
        requireInteger(requirePresent(font.scheme, `${label}.scheme`), `${label}.scheme`),
        requireString(font.script, `${label}.script`),
        requireString(font.typeface, `${label}.typeface`),
      );
    }

    getThemeScriptFont(key) {
      const where = 'Workbook.getThemeScriptFont';
      const label = argLabel(where, 0);
      requireObject(key, label);
      refuseOtherKeys(label, key, ['scheme', 'script']);
      return this.#raw.getThemeScriptFont(
        requireInteger(requirePresent(key.scheme, `${label}.scheme`), `${label}.scheme`),
        requireString(key.script, `${label}.script`),
      );
    }

    // A `null` or omitted scope is workbook scope; the raw sentinel is -1.
    #scope(scope, method) {
      return scope === undefined || scope === null
        ? -1
        : this.#resolve(scope, method, argumentPath(`Workbook.${method}`, 1));
    }

    getDefinedName(name, scope) {
      return this.#raw.getDefinedName(name, this.#scope(scope, 'getDefinedName'));
    }

    removeDefinedName(name, scope) {
      return this.#raw.removeDefinedName(name, this.#scope(scope, 'removeDefinedName'));
    }

    setDefinedName(definedName) {
      requireObject(definedName, argLabel('Workbook.setDefinedName', 0));
      const { scope, ...fields } = definedName;
      if (scope === undefined || scope === null) return this.#raw.setDefinedName(fields);
      const path = argumentPath('Workbook.setDefinedName', 0, 'scope');
      return this.#raw.setDefinedName({ ...fields, scope: this.#resolve(scope, 'setDefinedName', path) });
    }

    resolveDefinedNameKey(definedName) {
      requireObject(definedName, argLabel('Workbook.resolveDefinedNameKey', 0));
      const { scope, ...fields } = definedName;
      if (scope === undefined || scope === null) return this.#raw.resolveDefinedNameKey(fields);
      const path = argumentPath('Workbook.resolveDefinedNameKey', 0, 'scope');
      return this.#raw.resolveDefinedNameKey({ ...fields, scope: this.#resolve(scope, 'resolveDefinedNameKey', path) });
    }

    getCellPicture(pictureId) {
      return this.#raw.getCellPictureById(checkedPictureId('Workbook.getCellPicture', 'pictureId', pictureId));
    }

    updateIterative(patch) {
      const where = 'Workbook.updateIterative';
      checkForwardedPatch(where, patch, PATCH_FIELDS[where]);
      this.#raw.updateIterative(patch);
    }
  }

  const DXF_INPUT_KEYS = Object.freeze(['font', 'fill', 'border', 'numberFormat', 'alignment', 'protection']);

  class WorkbookOoxml {
    #workbook;

    constructor(key, workbook) {
      if (key !== token) throw new TypeError('WorkbookOoxml has no public constructor; use Workbook.ooxml');
      this.#workbook = workbook;
    }

    addDxf(input) {
      const where = 'WorkbookOoxml.addDxf';
      const label = argLabel(where, 0);
      requireObject(input, label);
      refuseOtherKeys(label, input, DXF_INPUT_KEYS);
      return rawOf(this.#workbook).addDxf(colorInputs(input, label));
    }

    static {
      ooxmlState = { ...ooxmlState, workbookOf: (ooxml) => ooxml.#workbook };
    }
  }

  // The row and column XF indices are read from the layout overrides, whose facade records leave them out.
  class SheetOoxml {
    #sheet;

    constructor(key, sheet) {
      if (key !== token) throw new TypeError('SheetOoxml has no public constructor; use Sheet.ooxml');
      this.#sheet = sheet;
    }

    static {
      ooxmlState = { ...ooxmlState, sheetOf: (ooxml) => ooxml.#sheet };
    }

    getColumnXfIndex(col) {
      requireGridIndex(col, GRID_COLS, argLabel('SheetOoxml.getColumnXfIndex', 0));
      const raw = rawOf(this.#sheet.workbook);
      const span = raw.listColumnOverrides(sheetIndex(this.#sheet)).find((c) => c.first <= col && col <= c.last);
      return span?.xfIndex ?? null;
    }

    getRowXfIndex(row) {
      requireGridIndex(row, GRID_ROWS, argLabel('SheetOoxml.getRowXfIndex', 0));
      const raw = rawOf(this.#sheet.workbook);
      const override = raw.listRowOverrides(sheetIndex(this.#sheet)).find((r) => r.row === row);
      return override?.xfIndex ?? null;
    }

    // The raw call takes the excluded cells as parallel row and column arrays.
    getRangeXfBasesExcluding(range, excluded) {
      const where = 'SheetOoxml.getRangeXfBasesExcluding';
      const raw = rawOf(this.#sheet.workbook);
      requireArray(excluded, argLabel(where, 1));
      const rows = [];
      const cols = [];
      for (const [i, cell] of excluded.entries()) {
        const { row, col } = addressOf(raw, cell, argLabel(where, 1, i));
        rows.push(requireIndex(row, argLabel(where, 1, i, 'row'), 'coordinate'));
        cols.push(requireIndex(col, argLabel(where, 1, i, 'col'), 'coordinate'));
      }
      return raw.getRangeXfBasesExcluding(sheetIndex(this.#sheet), range, rows, cols);
    }

    // The raw call takes the mapping as parallel base and target arrays.
    remapRangeXfs(range, mapping) {
      const where = 'SheetOoxml.remapRangeXfs';
      const label = argLabel(where, 1);
      if (!(mapping instanceof Map)) throw new TypeError(`${label} must be a Map`);
      const from = [];
      const to = [];
      // Each entry is checked as `setRangeXfIndex` checks its XF index, labelled as `[key, value]` pair `i`.
      for (const [i, [base, target]] of [...mapping].entries()) {
        from.push(requireIndex(base, argLabel(where, 1, i, 0), 'position'));
        to.push(requireIndex(target, argLabel(where, 1, i, 1), 'position'));
      }
      rawOf(this.#sheet.workbook).remapRangeXfs(sheetIndex(this.#sheet), range, from, to);
    }
  }

  ooxmlState = {
    ...ooxmlState,
    workbook: (workbook) => new WorkbookOoxml(token, workbook),
    sheet: (sheet) => new SheetOoxml(token, sheet),
  };

  const sheetCall = (self, name, args) => rawOf(self.workbook)[name](sheetIndex(self), ...args);
  const tableCall = (self, name, args) => {
    const [raw, sheet, index] = tableState.locate(self);
    return raw[name](sheet, index, ...args);
  };
  const pivotCall = (self, name, args) => {
    const [raw, sheet, index] = pivotState.locate(self);
    return raw[name](sheet, index, ...args);
  };
  const cacheCall = (self, name, args) => cacheState.raw(self)[name](self.cacheId, ...args);
  // A drawing read the raw method answers with `null` for an object without that part (a picture's media,
  // a chart that is gone).
  const drawingRead =
    /^(?:(?:Drawing|Picture|Chart|Shape|Slicer)\.get(?:Drawing)?Properties|Chart\.get(?:Data|Preview))$/;
  const drawingReads = new Set(
    Object.entries(HANDLE_FORWARDERS)
      .filter(([key, raw]) => raw !== null && drawingRead.test(key))
      .map(([, raw]) => raw),
  );
  const drawingCall = (self, name, args) => {
    const [raw, sheet, id] = drawingState.locate(self);
    const out = raw[name](sheet, id, ...args);
    if (out === null && drawingReads.has(name)) {
      throw new FormulonError(StatusCode.NotFound, 'the drawing object has no such part', `object_id=${id}`);
    }
    return out;
  };

  const workbookCall = (self, name, args) => rawOf(self)[name](...args);
  const facadeClasses = [
    ['Workbook', Workbook, workbookCall, WORKBOOK_METHODS],
    ['Sheet', Sheet, sheetCall, SHEET_METHODS],
    [
      'WorkbookOoxml',
      WorkbookOoxml,
      (self, name, args) => workbookCall(ooxmlState.workbookOf(self), name, args),
      OOXML_WORKBOOK_METHODS,
    ],
    [
      'SheetOoxml',
      SheetOoxml,
      (self, name, args) => sheetCall(ooxmlState.sheetOf(self), name, args),
      OOXML_SHEET_METHODS,
    ],
  ];
  for (const [owner, cls, call, names] of facadeClasses) {
    installForwarders(
      cls.prototype,
      owner,
      names.map((name) => [name, name]),
      Raw,
      call,
    );
  }
  // The callback runs with its workbook marked, so the call guards refuse the members the facade answers itself.
  const setProgress = Workbook.prototype.setIterativeProgress;
  defineMethod(
    Workbook.prototype,
    'setIterativeProgress',
    namedFunction('setIterativeProgress', function (args) {
      const [callback] = args;
      if (typeof callback !== 'function') return setProgress.apply(this, args);
      const workbook = this;
      return setProgress.call(this, function (...progress) {
        PROGRESS_CALLBACK_STATE.workbooks.add(workbook);
        try {
          return callback.apply(this, progress);
        } finally {
          PROGRESS_CALLBACK_STATE.workbooks.delete(workbook);
        }
      });
    }),
  );
  const handleClasses = [
    ['Sheet', Sheet, sheetCall],
    ['Table', Table, tableCall],
    ['Pivot', Pivot, pivotCall],
    ['PivotCache', PivotCache, cacheCall],
    ['Drawing', Drawing, drawingCall],
    ['Picture', Picture, drawingCall],
    ['Chart', Chart, drawingCall],
    ['Shape', Shape, drawingCall],
    ['Slicer', Slicer, drawingCall],
  ];
  for (const [owner, cls, call] of handleClasses) {
    const prefix = `${owner}.`;
    const entries = Object.entries(HANDLE_FORWARDERS)
      .filter(([key]) => key.startsWith(prefix))
      .map(([key, raw]) => [key.slice(prefix.length), raw]);
    installForwarders(cls.prototype, owner, entries, Raw, call);
    for (const [key, getter] of Object.entries(HANDLE_PROPERTIES)) {
      if (!key.startsWith(prefix)) continue;
      Object.defineProperty(cls.prototype, key.slice(prefix.length), {
        get() {
          return call(this, getter, []);
        },
        configurable: true,
      });
    }
  }

  // A `PivotFieldRef` argument or spec key of a `Pivot` method reaches the raw call as the field index.
  const fieldArgument = (name) => (self, args) => {
    if (typeof args[0] === 'number') {
      return [requireIndex(args[0], argLabel(`Pivot.${name}`, 0), 'position'), ...args.slice(1)];
    }
    if (typeof args[0] !== 'string') return args;
    const [raw, sheet, pivot] = pivotState.locate(self);
    return [pivotFieldIndex(raw, sheet, pivot, args[0], argLabel(`Pivot.${name}`, 0)), ...args.slice(1)];
  };
  // `fieldIndex` and `showAsBaseField` of a data field spec.
  const dataFieldSpec = (name, at) => (self, args) => {
    const spec = args[at];
    if (!isObject(spec)) return args;
    const keys = ['fieldIndex', 'showAsBaseField'].filter((key) => typeof spec[key] === 'string');
    if (keys.length === 0) return args;
    const [raw, sheet, pivot] = pivotState.locate(self);
    const resolved = { ...spec };
    for (const key of keys) {
      resolved[key] = pivotFieldIndex(raw, sheet, pivot, spec[key], argLabel(`Pivot.${name}`, at, key));
    }
    return args.map((arg, i) => (i === at ? resolved : arg));
  };
  // An axis order: each name becomes its field index; a number (`PIVOT_VALUES_FIELD` included) is left to the call.
  const fieldOrder = (name) => (self, args) => {
    if (!Array.isArray(args[0]) || !args[0].some((ref) => typeof ref === 'string')) return args;
    const [raw, sheet, pivot] = pivotState.locate(self);
    const fields = args[0].map((ref, i) =>
      typeof ref === 'string' ? pivotFieldIndex(raw, sheet, pivot, ref, argLabel(`Pivot.${name}`, 0, i)) : ref,
    );
    return [fields, ...args.slice(1)];
  };
  const pivotFieldRefs = [
    ...PIVOT_FIELD_ARGUMENTS.map((name) => [name, fieldArgument(name)]),
    ['addDataField', dataFieldSpec('addDataField', 0)],
    ['setDataField', dataFieldSpec('setDataField', 1)],
    ...['setRowFieldOrder', 'setColumnFieldOrder', 'setPageFieldOrder'].map((name) => [name, fieldOrder(name)]),
  ];
  for (const [name, convert] of pivotFieldRefs) {
    const inner = Pivot.prototype[name];
    if (typeof inner !== 'function') continue;
    defineMethod(
      Pivot.prototype,
      name,
      namedFunction(name, function (args) {
        return inner.apply(this, convert(this, args));
      }),
    );
  }

  // A `PivotFieldRef` argument of a `PivotCache` method reaches the raw call as the cache field index; a negative
  // index is `IndexOutOfRange`, as on `Pivot`.
  for (const [name, at] of PIVOT_CACHE_FIELD_ARGUMENTS) {
    const inner = PivotCache.prototype[name];
    if (typeof inner !== 'function') continue;
    defineMethod(
      PivotCache.prototype,
      name,
      namedFunction(name, function (args) {
        if (typeof args[at] !== 'string' && typeof args[at] !== 'number') return inner.apply(this, args);
        const label = argLabel(`PivotCache.${name}`, at);
        const out = [...args];
        out[at] = cacheFieldIndex(cacheState.raw(this), this.cacheId, args[at], label);
        return inner.apply(this, out);
      }),
    );
  }

  const argumentForms = [
    ['Workbook', Workbook, rawOf, () => undefined],
    ['WorkbookOoxml', WorkbookOoxml, (self) => rawOf(ooxmlState.workbookOf(self)), () => undefined],
    ['Sheet', Sheet, (self) => rawOf(self.workbook), sheetIndex],
    ['Pivot', Pivot, (self) => rawOf(self.sheet.workbook), (self) => sheetIndex(self.sheet)],
    ['Table', Table, (self) => tableState.locate(self)[0], (self) => tableState.locate(self)[1]],
    ...['Drawing', 'Picture', 'Chart', 'Shape', 'Slicer'].map((owner) => [
      owner,
      { Drawing, Picture, Chart, Shape, Slicer }[owner],
      (self) => rawOf(self.sheet.workbook),
      (self) => sheetIndex(self.sheet),
    ]),
    [
      'SheetOoxml',
      SheetOoxml,
      (self) => rawOf(ooxmlState.sheetOf(self).workbook),
      (self) => sheetIndex(ooxmlState.sheetOf(self)),
    ],
  ];
  for (const [owner, cls, rawFor, sheetFor] of argumentForms) {
    installArgumentForms(cls.prototype, owner, rawFor, sheetFor, handleIndex);
  }
  // A pivot cache's methods resolve their own record arguments; only the roles of their integer arguments apply.
  for (const [where, roles] of Object.entries(ARG_ROLES)) {
    const name = where.startsWith('PivotCache.') ? where.slice('PivotCache.'.length) : undefined;
    if (name === undefined || !Object.hasOwn(PivotCache.prototype, name)) continue;
    const inner = PivotCache.prototype[name];
    defineMethod(
      PivotCache.prototype,
      name,
      namedFunction(name, function (args) {
        checkArgumentRoles(where, roles, args);
        return inner.apply(this, args);
      }),
    );
  }
  // Under the arity guard: the handle is checked before a call reads or validates its input, and the workbook
  // cannot be disposed from inside the call.
  const workbookOfSheet = (sheet) => sheet.workbook;
  const guardedClasses = [
    [Workbook, (self) => self],
    [Sheet, workbookOfSheet],
    [Table, (self) => self.workbook],
    [PivotCache, workbookOfSheet],
    [Pivot, (self) => self.sheet.workbook],
    [Drawing, (self) => self.sheet.workbook],
    [Picture, (self) => self.sheet.workbook],
    [Chart, (self) => self.sheet.workbook],
    [Shape, (self) => self.sheet.workbook],
    [Slicer, (self) => self.sheet.workbook],
    [WorkbookOoxml, (self) => ooxmlState.workbookOf(self)],
    [SheetOoxml, (self) => ooxmlState.sheetOf(self).workbook],
  ];
  const guarded = [
    ['Workbook', Workbook],
    ['WorkbookOoxml', WorkbookOoxml],
    ['SheetOoxml', SheetOoxml],
    ...handleClasses,
  ];
  for (const [owner, cls] of guarded) installInputGuards(cls.prototype, owner);
  for (const [cls, workbookOf] of guardedClasses) installCallGuards(cls.prototype, workbookOf, liveRaw, activeCalls);
  for (const [owner, cls] of guarded) installArityGuards(cls.prototype, owner);
  // The static factories take their arguments from the same table.
  installArityGuards(Workbook, 'Workbook');
  // Outermost: an argument error reads as the call the consumer made, on the class of the receiver.
  const drawingClassName = (self) => {
    for (const [name, cls] of [
      ['Picture', Picture],
      ['Chart', Chart],
      ['Shape', Shape],
      ['Slicer', Slicer],
    ]) {
      if (self instanceof cls) return name;
    }
    return 'Drawing';
  };
  for (const [owner, cls] of [
    ['Workbook', Workbook],
    ['Sheet', Sheet],
    ['Table', Table],
    ['Pivot', Pivot],
    ['PivotCache', PivotCache],
    ['WorkbookOoxml', WorkbookOoxml],
    ['SheetOoxml', SheetOoxml],
  ]) {
    installErrorLabels(cls.prototype, owner);
  }
  for (const cls of [Drawing, Picture, Chart, Shape, Slicer]) installErrorLabels(cls.prototype, drawingClassName);
  installErrorLabels(Workbook, 'Workbook');
  // `using` calls the same function as `dispose()`.
  Object.defineProperty(Workbook.prototype, Symbol.dispose, {
    value: Workbook.prototype.dispose,
    writable: true,
    configurable: true,
  });
  return Workbook;
}

/**
 * Wraps every defined method of `owner` listed in `CELL_ARGS`, `RECT_ARGS`,
 * `SPAN_ARGS`, `REF_ARGS`, `TYPED_ARGS` or `DEFAULT_ARGS` so that A1 addresses, A1
 * ranges, A1 spans, `*Ref` strings, `*Ref` handles and the A1 text of record fields
 * (`normalizeRecordRanges`) reach it in coordinate, index and raw form, with an
 * omitted trailing argument given its ledger default. `rawOf(self)` and
 * `sheetOf(self)` give the raw workbook and the sheet index a string key is
 * resolved against; `handleIndex(self, kind, value, label)` the index a handle
 * names.
 */
function installArgumentForms(proto, owner, rawOf, sheetOf, handleIndex) {
  const prefix = `${owner}.`;
  const tables = [
    CELL_ARGS,
    RECT_ARGS,
    SPAN_ARGS,
    REF_ARGS,
    TYPED_ARGS,
    DEFAULT_ARGS,
    ARG_ROLES,
    ARG_TYPES,
    BOOLEAN_ARGS,
  ];
  const keys = new Set(tables.flatMap((table) => Object.keys(table)));
  for (const where of keys) {
    if (!where.startsWith(prefix)) continue;
    const name = where.slice(prefix.length);
    if (!Object.hasOwn(proto, name)) continue;
    const inner = proto[name];
    const pairs = CELL_ARGS[where];
    const rects = RECT_ARGS[where];
    const spans = SPAN_ARGS[where];
    const ref = REF_ARGS[where];
    const typed = TYPED_ARGS[where];
    const defaults = DEFAULT_ARGS[where];
    const roles = ARG_ROLES[where];
    const types = ARG_TYPES[where];
    const booleans = BOOLEAN_ARGS[where];
    defineMethod(
      proto,
      name,
      namedFunction(name, function (args) {
        if (spans !== undefined) args = expandSpans(rawOf(this), where, spans, args);
        if (pairs !== undefined) args = expandCells(rawOf(this), where, pairs, args);
        if (defaults !== undefined) args = fillDefaults(defaults, args);
        if (typed !== undefined) args = normalizeTypedArgs(rawOf(this), sheetOf(this), where, typed, args);
        if (rects !== undefined) args = expandRects(rawOf(this), where, rects, args);
        if (ref !== undefined && (typeof args[ref[0]] !== 'number' || REF_KINDS[ref[1]]?.keyed === true)) {
          const named = (kind, value, label) => handleIndex(this, kind, value, label);
          args = resolveRef(rawOf(this), sheetOf(this), where, ref, args, named);
        }
        if (types !== undefined || booleans !== undefined) args = checkArgumentTypes(where, types, args, booleans);
        if (roles !== undefined) checkArgumentRoles(where, roles, args);
        return inner.apply(this, args);
      }),
    );
  }
}

/**
 * Normalises the `bytes` arguments of `types` and refuses a `value` argument that is not a record, and a
 * `boolean` argument (the positions of `booleans`) that is not a boolean; an omitted argument is left to the call.
 */
function checkArgumentTypes(where, types, args, booleans) {
  let out = args;
  for (const [position, type] of types ?? []) {
    const value = out[position];
    if (value === undefined) continue;
    if (type === 'bytes') {
      const bytes = requireBytes(value, where, argumentPath(where, position));
      if (bytes !== value) {
        out = [...out];
        out[position] = bytes;
      }
    } else if (!isObject(value)) {
      throw new TypeError(`${argLabel(where, position)} must be an object`);
    }
  }
  for (const position of booleans ?? []) {
    if (out[position] !== undefined) requireBoolean(out[position], argLabel(where, position));
  }
  return out;
}

/**
 * Checks each number at a position of `roles` (`ARG_ROLES`, positions of the coordinate form) by its role; other
 * types are left to the call.
 */
function checkArgumentRoles(where, roles, args) {
  for (const [position, role] of roles) {
    const value = args[position];
    if (typeof value === 'number') requireIndex(value, argLabel(where, position), role);
  }
}

/**
 * Wraps every defined method of `owner` listed in `METHOD_ARITY` so that a call
 * with more positional arguments than the declarations allow throws
 * `TypeError: <owner>.<method> takes at most N arguments`. A call in the string
 * form (an A1 cell for each `CELL_ARGS` pair, an A1 span for a `SPAN_ARGS` one that
 * is not `single`) takes one argument fewer per string. `[Symbol.dispose]` is an alias
 * defined afterwards.
 */
function installArityGuards(proto, owner) {
  const prefix = `${owner}.`;
  for (const [where, most] of Object.entries(METHOD_ARITY)) {
    if (!where.startsWith(prefix)) continue;
    const name = where.slice(prefix.length);
    if (name === '[Symbol.dispose]') continue;
    const key = name === '[Symbol.iterator]' ? Symbol.iterator : name;
    if (!Object.hasOwn(proto, key)) continue;
    const inner = proto[key];
    const pairs = CELL_ARGS[where];
    const spans = SPAN_ARGS[where];
    defineMethod(
      proto,
      key,
      namedFunction(name, function (args) {
        let limit = most;
        if (pairs !== undefined && typeof args[pairs[0][0]] === 'string') limit -= pairs.length;
        for (const [at, , form] of spans ?? []) if (form !== 'single' && typeof args[at] === 'string') limit -= 1;
        if (args.length > limit) {
          throw new TypeError(`${where} takes at most ${limit} argument${limit === 1 ? '' : 's'}`);
        }
        return inner.apply(this, args);
      }),
    );
  }
}

/**
 * `value` with every plain object that has a getter, at any depth, replaced by a copy holding each own property
 * (enumerable or not; a spread would drop a non-enumerable getter) read once; `value` itself when it has none.
 */
function readGettersOnce(value) {
  if (Array.isArray(value)) {
    let out = value;
    value.forEach((item, i) => {
      const next = readGettersOnce(item);
      if (next !== item) {
        if (out === value) out = [...value];
        out[i] = next;
      }
    });
    return out;
  }
  if (!isPlainRecord(value)) return value;
  const descriptors = Object.getOwnPropertyDescriptors(value);
  let changed = false;
  const copy = {};
  for (const key of Object.getOwnPropertyNames(value)) {
    const { get, value: stored } = descriptors[key];
    const item = get !== undefined ? value[key] : stored;
    copy[key] = readGettersOnce(item);
    changed ||= get !== undefined || copy[key] !== item;
  }
  return changed ? copy : value;
}

/**
 * The position in `args` of the record argument the `where` table row puts at `at`. The table position is that of
 * the A1-free form: a call in the string form of a cell pair (`CELL_ARGS`) or a span (`SPAN_ARGS`) has the record
 * that many arguments earlier.
 */
function recordPosition(where, at, args) {
  let position = at;
  const pairs = CELL_ARGS[where];
  if (pairs !== undefined && typeof args[pairs[0][0]] === 'string') position -= pairs.length;
  for (const [span, , form] of SPAN_ARGS[where] ?? []) {
    if (form !== 'single' && typeof args[span] === 'string') position -= 1;
  }
  return position;
}

/** `args` with the record at `position` read through `readGettersOnce`; `args` itself when it has no getter. */
function withGettersRead(args, position) {
  const record = readGettersOnce(args[position]);
  if (record === args[position]) return args;
  const out = [...args];
  out[position] = record;
  return out;
}

/**
 * Wraps every defined method of `owner` that takes a record argument, an input (`INPUT_KEYS`) or a patch
 * (`PATCH_KEYS`), so that a record with getters, at any depth, is copied once and the checks and the call read each
 * getter a single time. A key of an input record outside the record (and the getter record it passes back) is then
 * a `TypeError` before the call reads anything else.
 */
function installInputGuards(proto, owner) {
  const prefix = `${owner}.`;
  for (const [where, [at]] of Object.entries(INPUT_KEYS)) {
    if (!where.startsWith(prefix)) continue;
    const name = where.slice(prefix.length);
    if (!Object.hasOwn(proto, name)) continue;
    const inner = proto[name];
    defineMethod(
      proto,
      name,
      namedFunction(name, function (args) {
        const position = recordPosition(where, at, args);
        args = withGettersRead(args, position);
        refuseUnknownInputKeys(where, args[position]);
        return inner.apply(this, args);
      }),
    );
  }
  for (const [where, [at]] of Object.entries(PATCH_KEYS)) {
    if (!where.startsWith(prefix) || Object.hasOwn(INPUT_KEYS, where)) continue;
    const name = where.slice(prefix.length);
    if (!Object.hasOwn(proto, name)) continue;
    const inner = proto[name];
    defineMethod(
      proto,
      name,
      namedFunction(name, function (args) {
        return inner.apply(this, withGettersRead(args, recordPosition(where, at, args)));
      }),
    );
  }
}

/**
 * Wraps every method `proto` defines itself (not `dispose`) so that the workbook's handle is checked before the
 * call reads or validates its arguments, and so that the workbook counts the call as active until it returns.
 * Every member, `dispose` and getters included, refuses inside a host function callback unless it is in
 * `HOST_CALLBACK_MEMBERS`. Every member but `dispose` refuses inside its workbook's iterative progress callback;
 * `dispose` refuses there as during any other active call.
 */
function installCallGuards(proto, workbookOf, liveRaw, activeCalls) {
  for (const name of Object.getOwnPropertyNames(proto)) {
    if (name === 'constructor') continue;
    const desc = Object.getOwnPropertyDescriptor(proto, name);
    const allowed = HOST_CALLBACK_MEMBERS.has(name);
    if (desc.get !== undefined) {
      const get = desc.get;
      Object.defineProperty(proto, name, {
        ...desc,
        get() {
          if (!allowed) refuseHostCallbackReentry();
          refuseProgressCallbackReentry(this, workbookOf);
          return get.call(this);
        },
      });
      continue;
    }
    if (typeof desc.value !== 'function') continue;
    const inner = desc.value;
    if (name === 'dispose') {
      defineMethod(
        proto,
        name,
        namedFunction(name, function (args) {
          refuseHostCallbackReentry();
          return inner.apply(this, args);
        }),
      );
      continue;
    }
    defineMethod(
      proto,
      name,
      namedFunction(name, function (args) {
        if (!allowed) refuseHostCallbackReentry();
        refuseProgressCallbackReentry(this, workbookOf);
        const workbook = workbookOf(this);
        liveRaw(workbook);
        activeCalls.set(workbook, (activeCalls.get(workbook) ?? 0) + 1);
        try {
          return inner.apply(this, args);
        } finally {
          activeCalls.set(workbook, activeCalls.get(workbook) - 1);
        }
      }),
    );
  }
}

const rangeKey = (record) => renamed(record, 'rect', 'range');

// Arguments the generated forwarders pass on whole: `Class.method` -> [position in the public call, type]. A
// `bytes` argument is normalised to a `Uint8Array`; a `value` argument must be a tagged `Value` record.
const ARG_TYPES = Object.freeze({
  'Sheet.addPicture': [[0, 'bytes']],
  'Sheet.restoreDrawing': [[0, 'bytes']],
  'SheetOoxml.restoreRangeXfs': [[0, 'bytes']],
  'Workbook.applyTheme': [[0, 'bytes']],
});

// Reads whose raw record names a key other than the public one, by `Class.method`: the result as the public record.
const READ_ADAPTERS = Object.freeze({
  'Sheet.getArrayFormula': rangeKey,
  'Sheet.getDataTable': rangeKey,
  'Sheet.getHyperlink': rangeKey,
  'Sheet.getPagination': (pagination) => ({ ...pagination, pages: pagination.pages.map(rangeKey) }),
  'Sheet.getSpill': rangeKey,
  'Sheet.listHyperlinks': (links) => links.map(rangeKey),
  'Pivot.getSpill': rangeKey,
  'PivotCache.getRecordValue': (record) => ({ value: nativeOf(record.value), isDate: record.isDate }),
  'Workbook.parseReference': rangeKey,
});

/**
 * Defines the generated forwarders on a facade prototype: each `[name, rawName]`
 * of `entries` the prototype does not define by hand calls `call(this, rawName,
 * args)`. An op the ledger marks hand-written (a `Workbook` / `Sheet` name in
 * `HANDWRITTEN`, a handle method whose raw name is null), or one that changes the
 * sheet list, must already be defined by hand. A list family loops over the raw
 * count and element getter. An `ABSENT_ARGS` entry maps `null` (and, for an
 * optional argument, `undefined`) at its position to the raw sentinel, and
 * refuses a negative number where that sentinel is negative; a patch op
 * (`PATCH_KEYS`) refuses a key outside its table and `null` on a key outside
 * `PATCH_NULLABLE`. `owner` words the errors. A method the raw class does
 * not register (a member only the other package has) is skipped.
 */
function installForwarders(proto, owner, entries, Raw, call) {
  const facade = ['Workbook', 'Sheet', 'WorkbookOoxml', 'SheetOoxml'].includes(owner);
  for (const [name, rawName] of entries) {
    if (Object.hasOwn(proto, name === '[Symbol.iterator]' ? Symbol.iterator : name)) continue;
    const where = `${owner}.${name}`;
    const family = LIST_FAMILIES[where];
    const adaptRead = READ_ADAPTERS[where] ?? ((result) => result);
    const adaptArgs = (args) => args.map(recordThrown);
    if (family !== undefined) {
      const [count, element] = family;
      defineMethod(
        proto,
        name,
        namedFunction(name, function (args) {
          args = colorArgs(args, where);
          const n = call(this, count, args);
          const out = [];
          for (let i = 0; i < n; i++) out.push(call(this, element, [...args, i]));
          return adaptRead(out);
        }),
      );
      continue;
    }
    if (rawName === null || (facade && HANDWRITTEN.includes(name)) || SHEET_STRUCTURE_OPS.includes(where)) {
      throw new TypeError(`formulon: the facade does not implement the hand-written ${where}`);
    }
    if (typeof Raw.prototype[rawName] !== 'function') continue;
    if (PATCH_KEYS[where] !== undefined) {
      const [position, keys] = PATCH_KEYS[where];
      const fields = PATCH_FIELDS[where];
      // A patch that carries `*Stated` keys passes back the record its `get*` twin reads.
      const stated = keys.some((key) => key.endsWith('Stated'));
      const reader = rawName.replace(/^(?:set|update)/, 'get');
      defineMethod(
        proto,
        name,
        namedFunction(name, function (args) {
          args = colorArgs(args, where);
          checkForwardedPatch(where, args[position], fields);
          if (stated) {
            args = [...args];
            args[position] = withoutUnstated(args[position], () => call(this, reader, args.slice(0, position)));
          }
          return adaptRead(call(this, rawName, adaptArgs(args)));
        }),
      );
      continue;
    }
    const absent = ABSENT_ARGS[where];
    defineMethod(
      proto,
      name,
      absent === undefined
        ? namedFunction(name, function (args) {
            return adaptRead(call(this, rawName, adaptArgs(colorArgs(args, where))));
          })
        : namedFunction(name, function (args) {
            args = colorArgs(args, where);
            const [position, sentinel, optional = false] = absent;
            const value = args[position];
            if (value === null || (optional && value === undefined)) {
              args = [...args];
              args[position] = sentinel;
            } else if (typeof sentinel === 'number' && sentinel < 0 && typeof value === 'number' && value < 0) {
              // The C sentinel is not a public value; absence is spelled `null`.
              throw new FormulonError(
                StatusCode.InvalidArgument,
                `${argLabel(where, position)} must not be negative; pass null for none`,
                `${argumentPath(where, position)}=${value}`,
              );
            }
            return adaptRead(call(this, rawName, adaptArgs(args)));
          }),
    );
  }
}
