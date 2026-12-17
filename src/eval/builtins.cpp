//
// Thin registrar that stitches together the per-family builtin catalogs.
// Each family lives in its own translation unit under `src/eval/builtins/`
// and publishes a single `register_<family>_builtins(FunctionRegistry&)`
// entry point. `register_builtins` simply invokes each in turn, keeping
// the public surface in `eval/builtins.h` stable.
//
// `IF`, `IFERROR`, and `IFNA` are intentionally absent: they short-circuit
// and are special-cased in the tree walker before the registry is consulted.
// The date1904-sensitive calendar family (DATE / YEAR / ... / TEXT) and the
// financial functions that decompose a date serial (COUPPCD..COUPDAYS,
// ACCRINT[M], DISC/INTRATE/RECEIVED/TBILL*, PRICE*/YIELD*, DURATION/
// MDURATION, ODDF*/ODDL*, AMORDEGRC/AMORLINC) are also absent: the eager
// calling convention here cannot carry `EvalContext::date1904()`, so they
// route through the lazy dispatch table instead (`eval/datetime_lazy.h`,
// `eval/financial_lazy.h`).

#include "eval/builtins.h"

#include "eval/builtins/aggregate.h"
#include "eval/builtins/complex_num.h"
#include "eval/builtins/complex_num_trig.h"
#include "eval/builtins/cube.h"
#include "eval/builtins/datetime.h"
#include "eval/builtins/distributions.h"
#include "eval/builtins/dynamic_array.h"
#include "eval/builtins/engineering.h"
#include "eval/builtins/engineering_convert.h"
#include "eval/builtins/engineering_special.h"
#include "eval/builtins/financial.h"
#include "eval/builtins/info.h"
#include "eval/builtins/logical.h"
#include "eval/builtins/math.h"
#include "eval/builtins/math_combinatorics.h"
#include "eval/builtins/math_rng.h"
#include "eval/builtins/math_trig.h"
#include "eval/builtins/references.h"
#include "eval/builtins/service_stubs.h"
#include "eval/builtins/stats.h"
#include "eval/builtins/subtotal.h"
#include "eval/builtins/text.h"
#include "eval/builtins/text_bahttext.h"
#include "eval/builtins/text_format.h"
#include "eval/builtins/text_width.h"
#include "eval/builtins/web.h"
#include "eval/function_registry.h"

namespace formulon {
namespace eval {

void register_builtins(FunctionRegistry& registry) {
  register_aggregate_builtins(registry);
  register_logical_builtins(registry);
  register_math_builtins(registry);
  register_math_combinatorics_builtins(registry);
  register_math_rng_builtins(registry);
  register_math_trig_builtins(registry);
  register_stats_builtins(registry);
  register_subtotal_builtins(registry);
  register_text_builtins(registry);
  register_bahttext_builtin(registry);
  register_numberstring_builtin(registry);
  register_text_format_builtins(registry);
  register_text_width_builtins(registry);
  register_info_builtins(registry);
  register_datetime_builtins(registry);
  register_dynamic_array_builtins(registry);
  register_financial_builtins(registry);
  register_distribution_builtins(registry);
  register_engineering_builtins(registry);
  register_engineering_convert_builtins(registry);
  register_engineering_special_builtins(registry);
  register_complex_num_builtins(registry);
  register_complex_num_trig_builtins(registry);
  register_reference_builtins(registry);
  register_web_builtins(registry);
  register_service_stub_builtins(registry);
  register_cube_builtins(registry);
}

}  // namespace eval
}  // namespace formulon
