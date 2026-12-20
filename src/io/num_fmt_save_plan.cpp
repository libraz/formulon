#include "io/num_fmt_save_plan.h"

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string_view>
#include <vector>

#include "cell_style_save_plan.h"
#include "io/styles_vocab.h"
#include "num_fmt_locale.h"
#include "styles.h"

namespace formulon {
namespace io {
namespace {

constexpr std::uint16_t kSharedOrder[] = {5, 6, 7, 8, 42, 41, 44, 43};
constexpr std::uint16_t kEastAsianOrder[] = {23, 24, 25, 26};
constexpr std::uint16_t kThaiOrder[] = {63, 64, 65, 66};

std::vector<std::uint16_t> TableOrder(ExcelLocale locale) {
  std::vector<std::uint16_t> order(std::begin(kSharedOrder), std::end(kSharedOrder));
  if (locale == ExcelLocale::kJaJP || locale == ExcelLocale::kKoKR || locale == ExcelLocale::kZhCN ||
      locale == ExcelLocale::kZhTW) {
    order.insert(order.end(), std::begin(kEastAsianOrder), std::end(kEastAsianOrder));
  } else if (locale == ExcelLocale::kThTH) {
    order.insert(order.end(), std::begin(kThaiOrder), std::end(kThaiOrder));
  }
  return order;
}

std::string_view LoadedCode(const StylesTable& table, const NumFmtRecord& record) {
  return record.format_string_index < table.num_fmt_strings.size()
             ? std::string_view(table.num_fmt_strings[record.format_string_index])
             : std::string_view{};
}

}  // namespace

NumFmtSavePlan NumFmtSavePlan::loaded(const StylesTable& table) {
  NumFmtSavePlan plan;
  for (const NumFmtRecord& record : table.num_fmts) {
    if (is_declared_num_fmt_id(record.id)) {
      plan.records_.push_back({record.id, LoadedCode(table, record)});
    }
  }
  return plan;
}

NumFmtSavePlan::NumFmtSavePlan(const StylesTable& table, ExcelProfile profile, const CellStyleSavePlan* style_plan)
    : profile_(profile) {
  std::vector<bool> used(kFirstCustomNumFmtId, false);
  const auto use = [&](const CellXf& xf) {
    const std::uint16_t id = cell_xf_id(xf.num_fmt_id);
    if (id < kFirstCustomNumFmtId) {
      used[id] = true;
    }
  };
  if (style_plan != nullptr) {
    for (const std::uint32_t index : style_plan->cell_xf_order()) {
      use(table.cell_xfs[index]);
    }
  } else {
    for (const CellXf& xf : table.cell_xfs) {
      use(xf);
    }
  }
  std::vector<bool> taken(table.num_fmts.size(), false);
  for (const std::uint16_t id : TableOrder(profile.locale)) {
    bool loaded = false;
    for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
      if (!taken[i] && table.num_fmts[i].id == id) {
        records_.push_back({id, LoadedCode(table, table.num_fmts[i])});
        taken[i] = true;
        loaded = true;
        break;
      }
    }
    if (!loaded && used[id]) {
      records_.push_back({id, localized_builtin_num_fmt(id, profile)});
    }
  }
  // Loaded built-in records outside the locale's table, then the custom codes, each in load order. A record on any
  // other built-in id is kept when its code is not the locale's, since the cell shows that code.
  for (const bool custom : {false, true}) {
    for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
      const NumFmtRecord& record = table.num_fmts[i];
      const bool kept = is_declared_num_fmt_id(record.id) ||
                        LoadedCode(table, record) != localized_builtin_num_fmt(record.id, profile);
      if (!taken[i] && kept && (record.id >= kFirstCustomNumFmtId) == custom) {
        records_.push_back({record.id, LoadedCode(table, record)});
      }
    }
  }
}

std::uint16_t NumFmtSavePlan::cell_xf_id(std::uint16_t id) const noexcept {
  // Measured under ja-JP only: the Thai-digit id 63 is saved as its Latin counterpart.
  if (profile_.has_value() && profile_->locale == ExcelLocale::kJaJP && id == 63U) {
    return 5U;
  }
  return id;
}

}  // namespace io
}  // namespace formulon
