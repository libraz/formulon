#include "io/pivot_projection.h"

#include <memory>
#include <utility>

#include "io/pivot_line_items_writer.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_layout.h"
#include "pivot/pivot_locale.h"
#include "pivot/show_values_as.h"

namespace formulon::io {

namespace {

// A data field whose base its writers can place only from the report's leaf counts: none without them,
// one with every axis showing several leaves.
bool reads_base_by_leaves(const pivot::PivotTable& table) {
  constexpr pivot::PivotLeafCounts kMany{2U, 2U};
  for (const pivot::PivotDataField& df : table.data_fields()) {
    if (!pivot::show_as_base(table, df, std::nullopt).has_value() &&
        pivot::show_as_base(table, df, kMany).has_value()) {
      return true;
    }
  }
  return false;
}

}  // namespace

ProjectedPivot project_pivot(const Workbook& wb, const pivot::PivotTable& table, const PivotCacheWritePlan* plan) {
  ProjectedPivot out;
  // A table built in memory has no items read with it; an edited one has stale ones.
  out.needs_items = table.layout_dirty() || table.definition_source() == pivot::PivotDefinitionSource::kBuilt;
  // Neither writer reads the span of a table that is blocked or still holds the span read from the file.
  const bool wants_span = out.needs_items || !(table.has_authored_span() || table.blocked().has_value());
  if (!wants_span && !reads_base_by_leaves(table)) {
    return out;
  }
  const pivot::PivotLayoutOptions options = pivot::pivot_layout_options_for(wb.excel_profile(), wb.text_index_unit());
  const pivot::PivotCache* cache = wb.find_pivot_cache(table.pivot_cache_id());
  // Reuse the result a host evaluation left behind; otherwise evaluate
  // without memoising, since this path has no formula host.
  std::shared_ptr<const pivot::PivotResult> result = table.last_result();
  if (!result) {
    if (cache == nullptr) {
      return out;
    }
    auto eval_or =
        pivot::evaluate(table, *cache, options, pivot::PivotFilterEnv{wb.pinned_now(), wb.date1904(), &wb.styles()});
    if (!eval_or) {
      return out;
    }
    result = std::make_shared<const pivot::PivotResult>(std::move(eval_or.value()));
  }
  out.leaves = pivot::PivotLeafCounts{result->values.size(), result->values.empty() ? 0U : result->values[0].size()};
  if (!wants_span) {
    return out;
  }
  const bool generate = out.needs_items && cache != nullptr && !table.projection_pending();
  pivot::PivotLineItems lines;
  auto layout_or = pivot::layout(table, *result, options, generate ? &lines : nullptr);
  if (!layout_or) {
    return out;
  }
  const pivot::PivotCells& cells = layout_or.value();
  // A withheld report is saved as its anchor alone.
  if (!table.blocked().has_value()) {
    out.span = PivotRenderedSpan{cells.body_rows, cells.body_cols, cells.body_top};
  }
  if (generate) {
    out.items = write_pivot_line_items(table, *cache, plan, lines);
  }
  return out;
}

}  // namespace formulon::io
