/** What a data-validation rule checks (`ST_DataValidationType`). */
export const ValidationType: Readonly<{
  None: 0;
  Whole: 1;
  Decimal: 2;
  List: 3;
  Date: 4;
  Time: 5;
  TextLength: 6;
  Custom: 7;
}>;
/** Union of the {@link ValidationType} ordinals. */
export type ValidationType = 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7;

/** One sheet `<dataValidation>` block as returned by `Sheet.listValidations()` (OOXML `dataValidations.xsd`). */
export interface DataValidation {
  /** The rule's id: stable while the workbook is open, across structural edits; assigned again on load and not saved.
   *  A session handle valid only in its workbook, it is ignored on add. */
  readonly id: ValidationId;
  /** The cell ranges the rule applies to. */
  readonly ranges: readonly CellRect[];
  /** The kind of value the rule allows. */
  readonly type: ValidationType;
  /** The comparison the rule applies between the entered value and its formulas. */
  readonly operator: ComparisonOperator;
  /** How an invalid entry is reported: stop, warning or information. */
  readonly errorStyle: ValidationErrorStyle;
  /** A blank cell passes the rule. */
  readonly allowBlank: boolean;
  /** The prompt (`promptTitle` and `promptMessage`) shows when the cell is selected. */
  readonly showInputMessage: boolean;
  /** The error alert (`errorTitle` and `errorMessage`) shows on an invalid entry. */
  readonly showErrorMessage: boolean;
  /** The in-cell dropdown arrow is shown (`list` rules only). */
  readonly showInCellDropdown: boolean;
  /** The first formula or value of the rule, leading `=` included; `null` when the rule states none. */
  readonly formula1: string | null;
  /** The second formula or value of the rule (the upper bound of a between rule), leading `=` included; `null` when the
   *  rule states none. */
  readonly formula2: string | null;
  /** The title of the error alert; `null` when the rule has none. */
  readonly errorTitle: string | null;
  /** The text of the error alert; `null` when the rule has none. */
  readonly errorMessage: string | null;
  /** The title of the input prompt; `null` when the rule has none. */
  readonly promptTitle: string | null;
  /** The text of the input prompt; `null` when the rule has none. */
  readonly promptMessage: string | null;
}

/** Argument of `Sheet.addValidation(validation)`. Every field except `ranges` and `type` is optional and takes
 *  Excel's dialog default when omitted. A formula that does not parse fails with its parser status and
 *  `FormulonError.parseError`. A read record's `id`, a session handle valid only in its workbook, is ignored on
 *  add. */
export interface DataValidationInput {
  /** The cell ranges the rule applies to: rectangles, unqualified A1 ranges, or one A1 string; at least one is
   *  required. */
  ranges: readonly (CellRect | string)[] | string;
  /** The kind of value the rule allows. */
  type: ValidationType;
  /** The comparison the rule applies between the entered value and its formulas; default is between. */
  operator?: ComparisonOperator;
  /** How an invalid entry is reported; default is stop. */
  errorStyle?: ValidationErrorStyle;
  /** A blank cell passes the rule; default `true`. */
  allowBlank?: boolean;
  /** Show the prompt when the cell is selected; default `true`. */
  showInputMessage?: boolean;
  /** Show the error alert on an invalid entry; default `true`. */
  showErrorMessage?: boolean;
  /** Show the in-cell dropdown arrow (`list` rules only); default `true`. */
  showInCellDropdown?: boolean;
  /** The first formula or value of the rule; the leading `=` is optional; omitted or `null` is none, and an empty
   *  string fails with `StatusCode.InvalidArgument` (api-conventions §5 rule 30). */
  formula1?: string | null;
  /** The second formula or value of the rule (the upper bound of a between rule); the leading `=` is optional; omitted
   *  or `null` is none, and an empty string fails with `StatusCode.InvalidArgument`. */
  formula2?: string | null;
  /** The title of the error alert; omitted, `null` or an empty string is none. */
  errorTitle?: string | null;
  /** The text of the error alert; omitted, `null` or an empty string is none. */
  errorMessage?: string | null;
  /** The title of the input prompt; omitted, `null` or an empty string is none. */
  promptTitle?: string | null;
  /** The text of the input prompt; omitted, `null` or an empty string is none. */
  promptMessage?: string | null;
}

/** Argument of `Sheet.updateValidation`: every {@link DataValidationInput} key, each optional. A key left out is
 *  unchanged; the two formulas and the four texts accept `null` to clear them and no other key does (a `TypeError`).
 *  `ranges` must hold at least one rectangle (`StatusCode.InvalidArgument`). A `DataValidation` read back passes as
 *  is; any unknown key fails with a `TypeError`. */
export type DataValidationPatch = Patch<
  DataValidationInput,
  'formula1' | 'formula2' | 'errorTitle' | 'errorMessage' | 'promptTitle' | 'promptMessage'
>;
