//
// Implementation of the lazy-dispatch table seam. See
// `tree_walker_lazy_table.h` for rationale and contract.
//
// This TU exists to absorb the per-family `#include` fan-out so adding a
// new lazy function only rebuilds this file plus the family TU. The
// main evaluator (`tree_walker.cpp`) does NOT include any per-family
// lazy header; it reaches the table through `find_lazy_impl`.

#include "eval/tree_walker_lazy_table.h"

#include <cstddef>

#include "eval/aggregate_lazy.h"
#include "eval/areas_lazy.h"
#include "eval/builtins/aggregate.h"
#include "eval/cell_lazy.h"
#include "eval/conditional_aggregates.h"
#include "eval/database_lazy.h"
#include "eval/datetime_lazy.h"
#include "eval/dynamic_array/anchor.h"
#include "eval/dynamic_array/filtering.h"
#include "eval/dynamic_array/indexing.h"
#include "eval/dynamic_array/layout.h"
#include "eval/dynamic_array/reshape.h"
#include "eval/financial_lazy.h"
#include "eval/forecast_ets_lazy.h"
#include "eval/function_registry.h"
#include "eval/getpivotdata_lazy.h"
#include "eval/groupby_pivotby/groupby.h"
#include "eval/groupby_pivotby/pivotby.h"
#include "eval/hypothesis_lazy.h"
#include "eval/info_lazy.h"
#include "eval/lambda_helpers_lazy.h"
#include "eval/linest_lazy.h"
#include "eval/lookups/classic.h"
#include "eval/lookups/xlookup.h"
#include "eval/matrix_ops_lazy.h"
#include "eval/phonetic_lazy.h"
#include "eval/rank_lazy.h"
#include "eval/reference/indirect.h"  // INDIRECT lazy impl
#include "eval/reference/offset.h"    // OFFSET lazy impl
#include "eval/regex_lazy.h"
#include "eval/regression_lazy.h"
#include "eval/series_sum_lazy.h"
#include "eval/shape_ops_lazy.h"
#include "eval/special_forms_lazy.h"
#include "eval/text_before_after_lazy.h"
#include "eval/textjoin_lazy.h"
#include "eval/textsplit_lazy.h"
#include "eval/trimrange_lazy.h"
#include "eval/value_text_lazy.h"
#include "eval/workdays_lazy.h"
#include "utils/strings.h"

namespace formulon {
namespace eval {
namespace {

// The single source of truth for lazy-form routing. Sorted alphabetically
// by canonical UPPERCASE name so a quick visual diff catches accidental
// duplicates. Comments preserved verbatim from the prior in-place table.
// `entry` with `params` under the lone-value policy `answer`.
constexpr LazyEntry lone_value(LazyEntry entry, ParamSet params, ScalarArg answer) {
  entry.scalar_params = params;
  entry.scalar_error = answer;
  return entry;
}

// `entry` reading a grid in each of `params` by `cls`.
constexpr LazyEntry reads_grid(LazyEntry entry, ParamSet params, GridArg cls) {
  entry.grid_params = params;
  entry.grid_sel = cls;
  return entry;
}

// `entry` reading a grid in each of its reference-only parameters one element at a time.
constexpr LazyEntry per_ref(LazyEntry entry) {
  return reads_grid(entry, entry.ref_params, GridArg::kPerRef);
}

// `entry` with the value parameters `params` joining the lift.
constexpr LazyEntry lifting(LazyEntry entry, ParamSet params) {
  entry.lift_params = params;
  return entry;
}

// `entry` passing the error elements of an array argument in each of `params` into its result unstamped.
constexpr LazyEntry passing(LazyEntry entry, ParamSet params) {
  entry.pass_params = params;
  return entry;
}

// `entry` answering a lifted call with `value_array_refusal` when one of `params` holds an array no reference produced.
constexpr LazyEntry refusing_value_array(LazyEntry entry, ParamSet params) {
  entry.value_array_refused = params;
  return entry;
}

// `entry` whose impl lifts the call over an array argument in each of `params`.
constexpr LazyEntry value_lifting(LazyEntry entry, ParamSet params) {
  entry.value_lifts = params;
  return entry;
}

// `entry` whose value arguments in `params` follow the Analysis-ToolPak rule (`LazyEntry::atp_params`).
constexpr LazyEntry analysis_toolpak(LazyEntry entry, ParamSet params = ParamSet::kAll) {
  entry.atp_params = params;
  return entry;
}

// `entry` pairing a reference of several cells with an array literal across `params` (`LazyEntry::paired_params`).
constexpr LazyEntry paired(LazyEntry entry, ParamSet params) {
  entry.paired_params = params;
  return entry;
}

constexpr LazyEntry kLazyDispatch[] = {
    // The trim-reference operators `.:`, `:.`, `.:.` (see
    // `parser::trim_ref_function_name`); `_` sorts first under the lookup's
    // lower-case folding.
    {"_TRO_ALL", &eval_trim_ref_lazy, LazyResultShape::kArray, 1U, 1U, RefResult::kTrimmed, ParamSet::kNone},
    {"_TRO_LEADING", &eval_trim_ref_lazy, LazyResultShape::kArray, 1U, 1U, RefResult::kTrimmed, ParamSet::kNone},
    {"_TRO_TRAILING", &eval_trim_ref_lazy, LazyResultShape::kArray, 1U, 1U, RefResult::kTrimmed, ParamSet::kNone},
    // Financial date1904-sensitive family: shares one lazy impl
    // (`eval_financial_date_lazy`) the same way the calendar family shares
    // `eval_datetime_lazy` -- see `eval/financial_lazy.h`.
    analysis_toolpak({"ACCRINT", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 6U, 8U}),
    paired(analysis_toolpak({"ACCRINTM", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 4U, 5U}),
           ParamSet::kAll),
    // The reference form reads a grid from ref2 on one element at a time; the array form reads its grids itself.
    lifting(reads_grid({"AGGREGATE", &eval_aggregate_lazy, LazyResultShape::kReduce, 3U, kLazyVariadic},
                       ParamSet::kFourthOnByForm, GridArg::kPerRef),
            ParamSet::kFirstAndSecond),
    paired(analysis_toolpak({"AMORDEGRC", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 6U, 7U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"AMORLINC", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 6U, 7U}),
           ParamSet::kAll),
    // ANCHORARRAY is the OOXML internal encoding of the postfix `#`
    // spill operator. The xlsx-only `_xlfn.` prefix is stripped by
    // `strip_future_prefix`, so callers register the canonical bare name.
    // See `eval_anchorarray_lazy`.
    {"ANCHORARRAY", &eval_anchorarray_lazy, LazyResultShape::kArray, 1U, 1U},
    reads_grid({"AND", &eval_and_lazy, LazyResultShape::kReduce, 1U, kLazyVariadic}, ParamSet::kAll, GridArg::kWholeNA),
    per_ref({"AREAS", &eval_areas_lazy, LazyResultShape::kReduce, 1U, 1U, RefResult::kNone, ParamSet::kFirst}),
    lifting({"ARRAYTOTEXT", &eval_arraytotext_lazy, LazyResultShape::kScalar, 1U, 2U}, ParamSet::kSecond),
    value_lifting(per_ref({"AVERAGEIF", &eval_averageif_lazy, LazyResultShape::kReduce, 2U, 3U, RefResult::kNone,
                           ParamSet::kFirstAndThird}),
                  ParamSet::kSecond),
    value_lifting(per_ref({"AVERAGEIFS", &eval_averageifs_lazy, LazyResultShape::kReduce, 3U, kLazyVariadic,
                           RefResult::kNone, ParamSet::kFirstAndOdd}),
                  ParamSet::kEvenFromThird),
    reads_grid({"BYCOL", &eval_bycol_lazy, LazyResultShape::kArray, 1U, 2U}, ParamSet::kFirst, GridArg::kLambdaElement),
    reads_grid({"BYROW", &eval_byrow_lazy, LazyResultShape::kArray, 1U, 2U}, ParamSet::kFirst, GridArg::kLambdaElement),
    lifting(per_ref({"CELL", &eval_cell_lazy, LazyResultShape::kArray, 1U, 2U, RefResult::kNone, ParamSet::kSecond}),
            ParamSet::kFirst),
    // CHITEST is the pre-2010 legacy spelling of CHISQ.TEST; same impl.
    {"CHISQ.TEST", &eval_chisq_test_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"CHITEST", &eval_chisq_test_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"CHOOSE", &eval_choose_lazy, LazyResultShape::kBroadcast, 2U, kLazyVariadic, RefResult::kChooseValue,
     ParamSet::kNone},
    {"CHOOSECOLS", &eval_choosecols_lazy, LazyResultShape::kArray, 2U, kLazyVariadic},
    {"CHOOSEROWS", &eval_chooserows_lazy, LazyResultShape::kArray, 2U, kLazyVariadic},
    {"CODE", &eval_code_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    per_ref({"COLUMN", &eval_column_lazy, LazyResultShape::kBroadcast, 0U, 1U, RefResult::kNone, ParamSet::kFirst}),
    {"COLUMNS", &eval_columns_lazy, LazyResultShape::kReduce, 1U, 1U},
    {"CORREL", &eval_correl_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"COUNT", &eval_count_lazy, LazyResultShape::kReduce, 1U, kLazyVariadic},
    per_ref(
        {"COUNTBLANK", &eval_countblank_lazy, LazyResultShape::kReduce, 1U, 1U, RefResult::kNone, ParamSet::kFirst}),
    // Criteria join the dispatcher's lift, so a grid range and an array criteria broadcast together.
    lifting(refusing_value_array(per_ref({"COUNTIF", &eval_countif_lazy, LazyResultShape::kReduce, 2U, 2U,
                                          RefResult::kNone, ParamSet::kFirst}),
                                 ParamSet::kFirst),
            ParamSet::kSecond),
    value_lifting(per_ref({"COUNTIFS", &eval_countifs_lazy, LazyResultShape::kReduce, 2U, kLazyVariadic,
                           RefResult::kNone, ParamSet::kEven}),
                  ParamSet::kOdd),
    paired(analysis_toolpak({"COUPDAYBS", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 4U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"COUPDAYS", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 4U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"COUPDAYSNC", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 4U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"COUPNCD", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 4U}),
           ParamSet::kAll),
    analysis_toolpak({"COUPNUM", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 4U}),
    paired(analysis_toolpak({"COUPPCD", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 4U}),
           ParamSet::kAll),
    // COVAR is the pre-2010 legacy spelling of COVARIANCE.P; both compute
    // the population covariance with identical semantics.
    {"COVAR", &eval_covariance_p_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"COVARIANCE.P", &eval_covariance_p_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"COVARIANCE.S", &eval_covariance_s_lazy, LazyResultShape::kReduce, 2U, 2U},
    // Calendar family: date1904-sensitive functions share one lazy impl
    // (`eval_datetime_lazy`) so the workbook epoch reaches the calendar math.
    // WEEKNUM is served by `eval_weeknum_lazy` and is registered separately
    // below.
    {"DATE", &eval_datetime_lazy, LazyResultShape::kBroadcast, 3U, 3U},
    {"DATEDIF", &eval_datetime_lazy, LazyResultShape::kBroadcast, 3U, 3U},
    {"DATESTRING", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    {"DATEVALUE", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    value_lifting(per_ref({"DAVERAGE", &eval_daverage_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone,
                           ParamSet::kFirst}),
                  ParamSet::kSecond),
    {"DAY", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    {"DAYS", &eval_datetime_lazy, LazyResultShape::kBroadcast, 2U, 2U},
    {"DAYS360", &eval_datetime_lazy, LazyResultShape::kBroadcast, 2U, 3U},
    value_lifting(
        per_ref({"DCOUNT", &eval_dcount_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(
        per_ref({"DCOUNTA", &eval_dcounta_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(
        per_ref({"DGET", &eval_dget_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    paired(analysis_toolpak({"DISC", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 4U, 5U}), ParamSet::kAll),
    value_lifting(
        per_ref({"DMAX", &eval_dmax_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(
        per_ref({"DMIN", &eval_dmin_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(per_ref({"DPRODUCT", &eval_dproduct_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone,
                           ParamSet::kFirst}),
                  ParamSet::kSecond),
    reads_grid({"DROP", &eval_drop_lazy, LazyResultShape::kArray, 2U, 3U, RefResult::kArg0, ParamSet::kNone},
               ParamSet::kFirst, GridArg::kReshape),
    value_lifting(
        per_ref({"DSTDEV", &eval_dstdev_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(
        per_ref({"DSTDEVP", &eval_dstdevp_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(
        per_ref({"DSUM", &eval_dsum_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    paired(analysis_toolpak({"DURATION", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 5U, 6U}),
           ParamSet::kAll),
    value_lifting(
        per_ref({"DVAR", &eval_dvar_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    value_lifting(
        per_ref({"DVARP", &eval_dvarp_lazy, LazyResultShape::kReduce, 3U, 3U, RefResult::kNone, ParamSet::kFirst}),
        ParamSet::kSecond),
    paired(analysis_toolpak(reads_grid({"EDATE", &eval_datetime_lazy, LazyResultShape::kBroadcast, 2U, 2U},
                                       ParamSet::kFirst, GridArg::kPerValue)),
           ParamSet::kAll),
    paired(analysis_toolpak(reads_grid({"EOMONTH", &eval_datetime_lazy, LazyResultShape::kBroadcast, 2U, 2U},
                                       ParamSet::kFirst, GridArg::kPerValue)),
           ParamSet::kAll),
    lifting(reads_grid({"EXPAND", &eval_expand_lazy, LazyResultShape::kArray, 2U, 4U}, ParamSet::kFirst,
                       GridArg::kReshapeValue),
            ParamSet::kSecondAndThird),
    // T.TEST / F.TEST / Z.TEST read a lone value as a one-element sample (`F.TEST(1,A1:A3)` is #DIV/0!).
    {"F.TEST", &eval_f_test_lazy, LazyResultShape::kReduce, 2U, 2U},
    reads_grid({"FILTER", &eval_filter_lazy, LazyResultShape::kArray, 2U, 3U}, ParamSet::kFirst, GridArg::kReshape),
    // FORECAST is the legacy spelling kept by Excel for back-compat;
    // its impl and arity are identical to FORECAST.LINEAR.
    {"FORECAST", &eval_forecast_linear_lazy, LazyResultShape::kBroadcast, 3U, 3U},
    // The FORECAST.ETS family rides the lazy seam because both the
    // values and timeline arguments may be Range refs that must reach
    // the impl with their (rows, cols) shape preserved for pairing. The
    // impl maps the target date element by element.
    value_lifting(
        lifting({"FORECAST.ETS", &eval_forecast_ets_lazy, LazyResultShape::kBroadcast, 3U, 6U}, ParamSet::kFourthOn),
        ParamSet::kFirst),
    value_lifting(
        lifting({"FORECAST.ETS.CONFINT", &eval_forecast_ets_confint_lazy, LazyResultShape::kBroadcast, 3U, 7U},
                ParamSet::kFourthOn),
        ParamSet::kFirst),
    lifting({"FORECAST.ETS.SEASONALITY", &eval_forecast_ets_seasonality_lazy, LazyResultShape::kScalar, 2U, 4U},
            ParamSet::kThirdOn),
    lifting({"FORECAST.ETS.STAT", &eval_forecast_ets_stat_lazy, LazyResultShape::kScalar, 3U, 6U}, ParamSet::kThirdOn),
    {"FORECAST.LINEAR", &eval_forecast_linear_lazy, LazyResultShape::kBroadcast, 3U, 3U},
    // FORMULATEXT returns the source text of the referenced cell's formula,
    // so it must inspect the un-evaluated Ref AST and the bound Sheet's
    // `formula_text` directly — the eager path would flatten the argument
    // to a Value before we could see the reference.
    per_ref({"FORMULATEXT", &eval_formulatext_lazy, LazyResultShape::kBroadcast, 1U, 1U, RefResult::kNone,
             ParamSet::kFirst}),
    {"FREQUENCY", &eval_frequency_lazy, LazyResultShape::kArray, 2U, 2U},
    // FTEST is the pre-2010 legacy spelling of F.TEST; same impl.
    {"FTEST", &eval_f_test_lazy, LazyResultShape::kReduce, 2U, 2U},
    // GETPIVOTDATA recovers the (sheet, row, col) anchor of its second
    // argument from the un-evaluated Reference AST and reads the
    // freshest `PivotResult` off the bound Workbook on EvalContext;
    // the eager dispatcher would flatten the anchor to a Value before
    // the impl could see the reference.
    lifting({"GETPIVOTDATA", &eval_getpivotdata_lazy, LazyResultShape::kScalar, 2U, kLazyVariadic}, ParamSet::kThirdOn),
    lifting({"GROUPBY", &eval_groupby_lazy, LazyResultShape::kArray, 3U, 8U}, ParamSet::kFourthFifthAndEighth),
    {"GROWTH", &eval_growth_lazy, LazyResultShape::kArray, 1U, 4U},
    value_lifting({"HLOOKUP", &eval_hlookup_lazy, LazyResultShape::kArray, 3U, 4U}, ParamSet::kFourthOn),
    {"HOUR", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    reads_grid({"HSTACK", &eval_hstack_lazy, LazyResultShape::kArray, 1U, kLazyVariadic}, ParamSet::kAll,
               GridArg::kReshape),
    passing({"IF", &eval_if_lazy, LazyResultShape::kBroadcast, 2U, 3U, RefResult::kIfBranch, ParamSet::kNone},
            ParamSet::kFirst),
    {"IFERROR", &eval_iferror_lazy, LazyResultShape::kBroadcast, 2U, 2U},
    {"IFNA", &eval_ifna_lazy, LazyResultShape::kBroadcast, 2U, 2U},
    {"IFS", &eval_ifs_lazy, LazyResultShape::kBroadcast, 2U, kLazyVariadic, RefResult::kIfsValue, ParamSet::kNone},
    value_lifting({"INDEX", &eval_index_lazy, LazyResultShape::kArray, 2U, 4U, RefResult::kArg0, ParamSet::kNone},
                  ParamSet::kFourthOn),
    lifting({"INDIRECT", &eval_indirect_lazy, LazyResultShape::kArray, 1U, 2U, RefResult::kBuilds, ParamSet::kNone},
            ParamSet::kAll),
    value_lifting({"INFO", &eval_info_lazy, LazyResultShape::kScalar, 1U, 1U}, ParamSet::kFirst),
    {"INTERCEPT", &eval_intercept_lazy, LazyResultShape::kScalar, 2U, 2U},
    paired(analysis_toolpak({"INTRATE", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 4U, 5U}),
           ParamSet::kAll),
    // ISFORMULA / ISREF inspect the un-evaluated AST of their argument;
    // they cannot ride the eager path because it flattens references to
    // `Value` before the impl runs.
    value_lifting({"IRR", &eval_irr_lazy, LazyResultShape::kScalar, 1U, 2U}, ParamSet::kSecond),
    per_ref(
        {"ISFORMULA", &eval_isformula_lazy, LazyResultShape::kBroadcast, 1U, 1U, RefResult::kNone, ParamSet::kFirst}),
    {"ISOMITTED", &eval_isomitted_lazy, LazyResultShape::kScalar, 1U, 1U},
    {"ISOWEEKNUM", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    {"ISREF", &eval_isref_lazy, LazyResultShape::kScalar, 1U, 1U},
    {"LENB", &eval_lenb_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    {"LINEST", &eval_linest_lazy, LazyResultShape::kArray, 1U, 4U},
    {"LOGEST", &eval_logest_lazy, LazyResultShape::kArray, 1U, 4U},
    value_lifting({"LOOKUP", &eval_lookup_lazy, LazyResultShape::kScalar, 2U, 3U}, ParamSet::kFirst),
    lifting({"MAKEARRAY", &eval_makearray_lazy, LazyResultShape::kArray, 3U, 3U}, ParamSet::kFirstAndSecond),
    reads_grid({"MAP", &eval_map_lazy, LazyResultShape::kArray, 2U, kLazyVariadic}, ParamSet::kAll,
               GridArg::kLambdaElement),
    value_lifting(lone_value({"MATCH", &eval_match_lazy, LazyResultShape::kArray, 2U, 3U}, ParamSet::kSecond,
                             ScalarArg::kDeferNAOrTextValue),
                  ParamSet::kThird),
    value_lifting(per_ref({"MAXIFS", &eval_maxifs_lazy, LazyResultShape::kReduce, 3U, kLazyVariadic, RefResult::kNone,
                           ParamSet::kFirstAndOdd}),
                  ParamSet::kEvenFromThird),
    {"MDETERM", &eval_mdeterm_lazy, LazyResultShape::kScalar, 1U, 1U},
    paired(analysis_toolpak({"MDURATION", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 5U, 6U}),
           ParamSet::kAll),
    value_lifting(per_ref({"MINIFS", &eval_minifs_lazy, LazyResultShape::kReduce, 3U, kLazyVariadic, RefResult::kNone,
                           ParamSet::kFirstAndOdd}),
                  ParamSet::kEvenFromThird),
    {"MINUTE", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    {"MINVERSE", &eval_minverse_lazy, LazyResultShape::kArray, 1U, 1U},
    value_lifting({"MIRR", &eval_mirr_lazy, LazyResultShape::kScalar, 3U, 3U}, ParamSet::kSecondAndThird),
    {"MMULT", &eval_mmult_lazy, LazyResultShape::kArray, 2U, 2U},
    {"MONTH", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    reads_grid({"N", &eval_n_lazy, LazyResultShape::kBroadcast, 1U, 1U}, ParamSet::kFirst, GridArg::kPerRef),
    paired(value_lifting({"NETWORKDAYS", &eval_networkdays_lazy, LazyResultShape::kScalar, 2U, 3U},
                         ParamSet::kFirstAndSecond),
           ParamSet::kFirstAndSecond),
    paired(value_lifting({"NETWORKDAYS.INTL", &eval_networkdays_intl_lazy, LazyResultShape::kScalar, 2U, 4U},
                         ParamSet::kFirstThree),
           ParamSet::kFirstAndSecond),
    {"NOW", &eval_datetime_lazy, LazyResultShape::kScalar, 0U, 0U},
    {"NUMBERVALUE", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 3U},
    paired(analysis_toolpak({"ODDFPRICE", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 8U, 9U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"ODDFYIELD", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 8U, 9U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"ODDLPRICE", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 7U, 8U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"ODDLYIELD", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 7U, 8U}),
           ParamSet::kAll),
    lifting(
        per_ref({"OFFSET", &eval_offset_lazy, LazyResultShape::kArray, 3U, 5U, RefResult::kBuilds, ParamSet::kFirst}),
        ParamSet::kAllButFirst),
    reads_grid({"OR", &eval_or_lazy, LazyResultShape::kReduce, 1U, kLazyVariadic}, ParamSet::kAll, GridArg::kWholeNA),
    // PEARSON is mathematically identical to CORREL (Pearson product-moment
    // correlation coefficient); Excel keeps both names for back-compat.
    {"PEARSON", &eval_correl_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"PERCENTOF", &eval_percentof_lazy, LazyResultShape::kScalar, 2U, 2U},
    value_lifting({"PERCENTRANK", &eval_percentrank_inc_lazy, LazyResultShape::kScalar, 2U, 3U},
                  ParamSet::kSecondAndThird),
    value_lifting({"PERCENTRANK.EXC", &eval_percentrank_exc_lazy, LazyResultShape::kScalar, 2U, 3U},
                  ParamSet::kSecondAndThird),
    value_lifting({"PERCENTRANK.INC", &eval_percentrank_inc_lazy, LazyResultShape::kScalar, 2U, 3U},
                  ParamSet::kSecondAndThird),
    // PHONETIC reads the cell's <rPh> annotation off the un-evaluated
    // Ref AST; the eager dispatcher would flatten the argument to a
    // Value before the impl could consult `Cell::phonetic_text`.
    per_ref({"PHONETIC", &eval_phonetic_lazy, LazyResultShape::kScalar, 1U, 1U, RefResult::kNone, ParamSet::kFirst}),
    lifting({"PIVOTBY", &eval_pivotby_lazy, LazyResultShape::kArray, 4U, 11U}, ParamSet::kFifthSixthEighthAndEleventh),
    paired(analysis_toolpak({"PRICE", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 6U, 7U}), ParamSet::kAll),
    paired(analysis_toolpak({"PRICEDISC", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 4U, 5U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"PRICEMAT", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 5U, 6U}),
           ParamSet::kAll),
    lifting({"PROB", &eval_prob_lazy, LazyResultShape::kScalar, 3U, 4U}, ParamSet::kThirdOn),
    lifting(per_ref(lone_value(
                {"RANK", &eval_rank_eq_lazy, LazyResultShape::kScalar, 2U, 3U, RefResult::kNone, ParamSet::kSecond},
                ParamSet::kSecond, ScalarArg::kRejectValue)),
            ParamSet::kFirstAndThird),
    lifting(per_ref(lone_value({"RANK.AVG", &eval_rank_avg_lazy, LazyResultShape::kScalar, 2U, 3U, RefResult::kNone,
                                ParamSet::kSecond},
                               ParamSet::kSecond, ScalarArg::kRejectValue)),
            ParamSet::kFirstAndThird),
    lifting(per_ref(lone_value(
                {"RANK.EQ", &eval_rank_eq_lazy, LazyResultShape::kScalar, 2U, 3U, RefResult::kNone, ParamSet::kSecond},
                ParamSet::kSecond, ScalarArg::kRejectValue)),
            ParamSet::kFirstAndThird),
    paired(analysis_toolpak({"RECEIVED", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 4U, 5U}),
           ParamSet::kAll),
    reads_grid({"REDUCE", &eval_reduce_lazy, LazyResultShape::kArray, 3U, 3U}, ParamSet::kSecond,
               GridArg::kLambdaElement),
    value_lifting(
        lifting({"REGEXEXTRACT", &eval_regexextract_lazy, LazyResultShape::kArray, 2U, 4U}, ParamSet::kAllButFirst),
        ParamSet::kFirst),
    value_lifting(
        lifting({"REGEXREPLACE", &eval_regexreplace_lazy, LazyResultShape::kBroadcast, 3U, 5U}, ParamSet::kAllButFirst),
        ParamSet::kFirst),
    value_lifting(
        lifting({"REGEXTEST", &eval_regextest_lazy, LazyResultShape::kBroadcast, 2U, 3U}, ParamSet::kAllButFirst),
        ParamSet::kFirst),
    per_ref({"ROW", &eval_row_lazy, LazyResultShape::kBroadcast, 0U, 1U, RefResult::kNone, ParamSet::kFirst}),
    {"ROWS", &eval_rows_lazy, LazyResultShape::kReduce, 1U, 1U},
    {"RSQ", &eval_rsq_lazy, LazyResultShape::kScalar, 2U, 2U},
    reads_grid({"SCAN", &eval_scan_lazy, LazyResultShape::kArray, 3U, 3U}, ParamSet::kSecond, GridArg::kLambdaElement),
    {"SECOND", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    paired(analysis_toolpak(value_lifting({"SERIESSUM", &eval_series_sum_lazy, LazyResultShape::kScalar, 4U, 4U},
                                          ParamSet::kFirstThree),
                            ParamSet::kFirstThree),
           ParamSet::kFirstThree),
    // SHEET / SHEETS consult the bound Workbook + current Sheet on the
    // EvalContext; AST introspection of an optional reference argument
    // tells them which sheet to answer for.
    {"SHEET", &eval_sheet_lazy, LazyResultShape::kScalar, 0U, 1U},
    {"SHEETS", &eval_sheets_lazy, LazyResultShape::kReduce, 0U, 1U},
    // SINGLE is the explicit-name form of the `@` implicit-intersection
    // operator; xlsx serialises `@range` as `_xlfn.SINGLE(range)` (the
    // `_xlfn.` prefix is stripped by `strip_future_prefix`). Routes to a
    // lazy impl so the un-evaluated RangeOp AST can be projected onto the
    // formula cell's row / column via `EvalContext::formula_row` /
    // `formula_col` — the same logic the `@` operator uses.
    {"SINGLE", &eval_single_lazy, LazyResultShape::kScalar, 1U, 1U, RefResult::kProjected, ParamSet::kNone},
    {"SLOPE", &eval_slope_lazy, LazyResultShape::kScalar, 2U, 2U},
    lifting(reads_grid({"SORT", &eval_sort_lazy, LazyResultShape::kArray, 1U, 4U}, ParamSet::kFirst, GridArg::kKeepRef),
            ParamSet::kFourthOn),
    lifting(reads_grid({"SORTBY", &eval_sortby_lazy, LazyResultShape::kArray, 2U, kLazyVariadic}, ParamSet::kFirst,
                       GridArg::kReshapeValue),
            ParamSet::kEvenFromThird),
    {"STEYX", &eval_steyx_lazy, LazyResultShape::kScalar, 2U, 2U},
    // SUBTOTAL is lazy so codes 101..111 can read row visibility off the
    // sheet. See `eval_subtotal_lazy`.
    lifting(per_ref({"SUBTOTAL", &eval_subtotal_lazy, LazyResultShape::kReduce, 2U, kLazyVariadic, RefResult::kNone,
                     ParamSet::kAllButFirst}),
            ParamSet::kFirst),
    value_lifting(per_ref({"SUMIF", &eval_sumif_lazy, LazyResultShape::kReduce, 2U, 3U, RefResult::kNone,
                           ParamSet::kFirstAndThird}),
                  ParamSet::kSecond),
    value_lifting(per_ref({"SUMIFS", &eval_sumifs_lazy, LazyResultShape::kReduce, 3U, kLazyVariadic, RefResult::kNone,
                           ParamSet::kFirstAndOdd}),
                  ParamSet::kEvenFromThird),
    reads_grid({"SUMPRODUCT", &eval_sumproduct_lazy, LazyResultShape::kReduce, 1U, kLazyVariadic}, ParamSet::kAll,
               GridArg::kOpaque),
    {"SUMX2MY2", &eval_sumx2my2_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"SUMX2PY2", &eval_sumx2py2_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"SUMXMY2", &eval_sumxmy2_lazy, LazyResultShape::kReduce, 2U, 2U},
    {"SWITCH", &eval_switch_lazy, LazyResultShape::kBroadcast, 3U, kLazyVariadic, RefResult::kSwitchResult,
     ParamSet::kNone},
    reads_grid({"T", &eval_t_lazy, LazyResultShape::kBroadcast, 1U, 1U}, ParamSet::kFirst, GridArg::kPerRef),
    lifting({"T.TEST", &eval_t_test_lazy, LazyResultShape::kReduce, 4U, 4U}, ParamSet::kThirdOn),
    reads_grid({"TAKE", &eval_take_lazy, LazyResultShape::kArray, 2U, 3U, RefResult::kArg0, ParamSet::kNone},
               ParamSet::kFirst, GridArg::kReshape),
    analysis_toolpak({"TBILLEQ", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 3U}),
    analysis_toolpak({"TBILLPRICE", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 3U}),
    analysis_toolpak({"TBILLYIELD", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 3U, 3U}),
    {"TEXT", &eval_text_lazy, LazyResultShape::kBroadcast, 2U, 2U},
    lifting({"TEXTAFTER", &eval_textafter_lazy, LazyResultShape::kScalar, 2U, 6U}, ParamSet::kAllButSecond),
    lifting({"TEXTBEFORE", &eval_textbefore_lazy, LazyResultShape::kScalar, 2U, 6U}, ParamSet::kAllButSecond),
    lifting({"TEXTJOIN", &eval_textjoin_lazy, LazyResultShape::kScalar, 3U, kLazyVariadic}, ParamSet::kSecond),
    lifting(passing({"TEXTSPLIT", &eval_textsplit_lazy, LazyResultShape::kArray, 2U, 6U}, ParamSet::kSecondAndThird),
            ParamSet::kFirstFourthAndFifth),
    lifting(
        reads_grid({"TOCOL", &eval_tocol_lazy, LazyResultShape::kArray, 1U, 3U}, ParamSet::kFirst, GridArg::kReshape),
        ParamSet::kSecondAndThird),
    {"TODAY", &eval_datetime_lazy, LazyResultShape::kScalar, 0U, 0U},
    lifting(
        reads_grid({"TOROW", &eval_torow_lazy, LazyResultShape::kArray, 1U, 3U}, ParamSet::kFirst, GridArg::kReshape),
        ParamSet::kSecondAndThird),
    reads_grid({"TRANSPOSE", &eval_transpose_lazy, LazyResultShape::kArray, 1U, 1U}, ParamSet::kFirst,
               GridArg::kReshapeValue),
    {"TREND", &eval_trend_lazy, LazyResultShape::kArray, 1U, 4U},
    lifting({"TRIMRANGE", &eval_trimrange_lazy, LazyResultShape::kArray, 1U, 3U, RefResult::kTrimmed, ParamSet::kNone},
            ParamSet::kSecondAndThird),
    // TTEST is the pre-2010 legacy spelling of T.TEST; same impl.
    lifting({"TTEST", &eval_t_test_lazy, LazyResultShape::kReduce, 4U, 4U}, ParamSet::kThirdOn),
    {"TYPE", &eval_type_lazy, LazyResultShape::kScalar, 1U, 1U},
    lifting(
        reads_grid({"UNIQUE", &eval_unique_lazy, LazyResultShape::kArray, 1U, 3U}, ParamSet::kFirst, GridArg::kKeepRef),
        ParamSet::kSecondAndThird),
    {"VALUE", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    lifting({"VALUETOTEXT", &eval_valuetotext_lazy, LazyResultShape::kScalar, 1U, 2U}, ParamSet::kFirstAndSecond),
    value_lifting({"VLOOKUP", &eval_vlookup_lazy, LazyResultShape::kArray, 3U, 4U}, ParamSet::kFourthOn),
    reads_grid({"VSTACK", &eval_vstack_lazy, LazyResultShape::kArray, 1U, kLazyVariadic}, ParamSet::kAll,
               GridArg::kReshape),
    {"WEEKDAY", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 2U},
    paired(analysis_toolpak({"WEEKNUM", &eval_weeknum_lazy, LazyResultShape::kBroadcast, 1U, 2U}), ParamSet::kAll),
    paired(value_lifting({"WORKDAY", &eval_workday_lazy, LazyResultShape::kScalar, 2U, 3U}, ParamSet::kFirstAndSecond),
           ParamSet::kFirstAndSecond),
    paired(value_lifting({"WORKDAY.INTL", &eval_workday_intl_lazy, LazyResultShape::kScalar, 2U, 4U},
                         ParamSet::kFirstThree),
           ParamSet::kFirstAndSecond),
    lifting(passing({"WRAPCOLS", &eval_wrapcols_lazy, LazyResultShape::kArray, 2U, 3U}, ParamSet::kFirst),
            ParamSet::kSecondAndThird),
    lifting(passing({"WRAPROWS", &eval_wraprows_lazy, LazyResultShape::kArray, 2U, 3U}, ParamSet::kFirst),
            ParamSet::kSecondAndThird),
    // XIRR / XNPV read a lone number as a one-flow series (`XNPV(0.1,5,45000)` is 5).
    analysis_toolpak(value_lifting(lone_value({"XIRR", &eval_xirr_lazy, LazyResultShape::kScalar, 2U, 3U},
                                              ParamSet::kFirstAndSecond, ScalarArg::kRejectTextValue),
                                   ParamSet::kThird),
                     ParamSet::kThird),
    lifting(
        {"XLOOKUP", &eval_xlookup_lazy, LazyResultShape::kArray, 3U, 6U, RefResult::kXlookupResult, ParamSet::kNone},
        ParamSet::kFifthOn),
    lifting({"XMATCH", &eval_xmatch_lazy, LazyResultShape::kArray, 2U, 4U}, ParamSet::kThirdOn),
    analysis_toolpak(value_lifting(lone_value({"XNPV", &eval_xnpv_lazy, LazyResultShape::kScalar, 3U, 3U},
                                              ParamSet::kAllButFirst, ScalarArg::kRejectTextValue),
                                   ParamSet::kFirst),
                     ParamSet::kFirst),
    {"YEAR", &eval_datetime_lazy, LazyResultShape::kBroadcast, 1U, 1U},
    paired(analysis_toolpak({"YEARFRAC", &eval_datetime_lazy, LazyResultShape::kBroadcast, 2U, 3U}), ParamSet::kAll),
    paired(analysis_toolpak({"YIELD", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 6U, 7U}), ParamSet::kAll),
    paired(analysis_toolpak({"YIELDDISC", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 4U, 5U}),
           ParamSet::kAll),
    paired(analysis_toolpak({"YIELDMAT", &eval_financial_date_lazy, LazyResultShape::kBroadcast, 5U, 6U}),
           ParamSet::kAll),
    lifting(lone_value({"Z.TEST", &eval_z_test_lazy, LazyResultShape::kReduce, 2U, 3U}, ParamSet::kFirst,
                       ScalarArg::kRejectTextValue),
            ParamSet::kSecondAndThird),
    // ZTEST is the pre-2010 legacy spelling of Z.TEST; same impl.
    lifting(lone_value({"ZTEST", &eval_z_test_lazy, LazyResultShape::kReduce, 2U, 3U}, ParamSet::kFirst,
                       ScalarArg::kRejectTextValue),
            ParamSet::kSecondAndThird),
};

constexpr std::size_t kLazyDispatchCount = sizeof(kLazyDispatch) / sizeof(kLazyDispatch[0]);

constexpr bool lazy_dispatch_is_strictly_sorted() {
  for (std::size_t i = 1; i < kLazyDispatchCount; ++i) {
    if (strings::case_insensitive_compare(kLazyDispatch[i - 1].name, kLazyDispatch[i].name) >= 0) {
      return false;
    }
  }
  return true;
}

static_assert(lazy_dispatch_is_strictly_sorted(), "kLazyDispatch must stay in canonical-name order");

// Whether every position of `set` is among the first eight.
constexpr bool within_first_eight(ParamSet set) {
  const ParamMask& mask = kParamSets[static_cast<std::uint8_t>(set)];
  return mask.tail == TailRule::kNone && (mask.prefix >> 8U) == 0U;
}

// Whether every position that reads a one-element argument as a value is among the first eight, the per-call mask's
// width.
constexpr bool value_read_positions_fit_a_byte() {
  for (std::size_t i = 0; i < kLazyDispatchCount; ++i) {
    const LazyEntry& entry = kLazyDispatch[i];
    const bool grid_reads_value = entry.grid_sel == GridArg::kKeepRef || entry.grid_sel == GridArg::kReshapeValue;
    if ((grid_reads_value && !within_first_eight(entry.grid_params)) || !within_first_eight(entry.pass_params)) {
      return false;
    }
  }
  return true;
}

static_assert(value_read_positions_fit_a_byte(), "a value-read position must be among the first eight");

}  // namespace

// Binary search over the canonical-name-ordered table; nullptr when absent.
const LazyEntry* find_lazy_entry(std::string_view name) noexcept {
  std::size_t first = 0;
  std::size_t last = kLazyDispatchCount;
  while (first < last) {
    const std::size_t middle = first + (last - first) / 2;
    const int cmp = strings::case_insensitive_compare(name, kLazyDispatch[middle].name);
    if (cmp == 0) {
      return &kLazyDispatch[middle];
    }
    if (cmp < 0) {
      last = middle;
    } else {
      first = middle + 1;
    }
  }
  return nullptr;
}

bool lifts_array_at(const LazyEntry& entry, std::uint32_t index) noexcept {
  return entry.shape == LazyResultShape::kBroadcast || param_in_set(entry.lift_params, index) ||
         param_in_set(entry.value_lifts, index);
}

bool joins_lift(const LazyEntry& entry, std::uint32_t index) noexcept {
  // Named one by one: the entry has no room for a field, and other impls map an array without pairing it.
  return index == 0U &&
         (entry.impl == &eval_xlookup_lazy || entry.impl == &eval_xmatch_lazy || entry.impl == &eval_regextest_lazy ||
          entry.impl == &eval_regexextract_lazy || entry.impl == &eval_regexreplace_lazy ||
          entry.impl == &eval_forecast_ets_lazy || entry.impl == &eval_forecast_ets_confint_lazy);
}

LiftAnswer lift_answer(const LazyEntry& entry) noexcept {
  if (entry.impl == &eval_sort_lazy) {
    return LiftAnswer::kFirstElseValue;
  }
  const bool first_only = entry.impl == &eval_sortby_lazy || entry.impl == &eval_unique_lazy;
  return first_only ? LiftAnswer::kFirstOnly : LiftAnswer::kEach;
}

bool passes_error_elements(const LazyEntry& entry, std::uint32_t index) noexcept {
  const GridArg cls = param_in_set(entry.grid_params, index) ? entry.grid_sel : GridArg::kElementError;
  return cls == GridArg::kKeepRef || reshapes(cls) || param_in_set(entry.pass_params, index);
}

bool reads_one_element_as_value(const LazyEntry& entry, std::uint32_t index) noexcept {
  const GridArg cls = param_in_set(entry.grid_params, index) ? entry.grid_sel : GridArg::kElementError;
  return cls == GridArg::kKeepRef || cls == GridArg::kReshapeValue || param_in_set(entry.pass_params, index);
}

LazyImpl find_lazy_impl(std::string_view name) noexcept {
  const LazyEntry* entry = find_lazy_entry(name);
  return entry != nullptr ? entry->impl : nullptr;
}

bool find_lazy_arity(std::string_view name, std::uint32_t* min_arity, std::uint32_t* max_arity) noexcept {
  const LazyEntry* entry = find_lazy_entry(name);
  if (entry == nullptr) {
    return false;
  }
  *min_arity = entry->min_arity;
  *max_arity = entry->max_arity == kLazyVariadic ? kVariadic : entry->max_arity;
  return true;
}

std::string_view find_lazy_canonical_name(std::string_view name) noexcept {
  const LazyEntry* entry = find_lazy_entry(name);
  return entry != nullptr ? std::string_view(entry->name) : std::string_view();
}

const char* const* lazy_table_names() {
  // Storage has static duration and is initialized exactly once
  // (C++11 magic statics); the lambda builds the nullptr-terminated view
  // from the adjacent dispatch table. No allocation, no ordering concerns.
  static const char* const* kTable = [] {
    static const char* storage[kLazyDispatchCount + 1] = {};
    for (std::size_t i = 0; i < kLazyDispatchCount; ++i) {
      storage[i] = kLazyDispatch[i].name;
    }
    storage[kLazyDispatchCount] = nullptr;
    return static_cast<const char* const*>(storage);
  }();
  return kTable;
}

}  // namespace eval
}  // namespace formulon
