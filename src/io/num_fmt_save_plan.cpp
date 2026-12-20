#include "io/num_fmt_save_plan.h"

#include <cstddef>
#include <cstdint>
#include <iterator>
#include <map>
#include <set>
#include <string>
#include <string_view>
#include <unordered_map>
#include <unordered_set>
#include <vector>

#include "cell_style_save_plan.h"
#include "io/styles_vocab.h"
#include "num_fmt_locale.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "styles.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

constexpr std::uint16_t kSharedOrder[] = {5, 6, 7, 8, 42, 41, 44, 43};
constexpr std::uint16_t kEastAsianOrder[] = {23, 24, 25, 26};
constexpr std::uint16_t kThaiOrder[] = {63, 64, 65, 66};

bool EastAsian(ExcelLocale locale) {
  return locale == ExcelLocale::kJaJP || locale == ExcelLocale::kKoKR || locale == ExcelLocale::kZhCN ||
         locale == ExcelLocale::kZhTW;
}

std::vector<std::uint16_t> TableOrder(ExcelLocale locale) {
  std::vector<std::uint16_t> order(std::begin(kSharedOrder), std::end(kSharedOrder));
  if (EastAsian(locale)) {
    order.insert(order.end(), std::begin(kEastAsianOrder), std::end(kEastAsianOrder));
  } else if (locale == ExcelLocale::kThTH) {
    order.insert(order.end(), std::begin(kThaiOrder), std::end(kThaiOrder));
  }
  return order;
}

// The first id Excel gives a custom code, per locale.
std::uint16_t CustomBase(ExcelLocale locale) {
  if (EastAsian(locale)) {
    return 176U;
  }
  return locale == ExcelLocale::kThTH ? 187U : 164U;
}

// Ids whose locale-rendered code is not yet known to absorb an equal custom on save.
bool FoldExcluded(std::uint16_t id) {
  return (id >= 5U && id <= 8U) || (id >= 41U && id <= 44U);
}

std::string_view LoadedCode(const StylesTable& table, const NumFmtRecord& record) {
  return record.format_string_index < table.num_fmt_strings.size()
             ? std::string_view(table.num_fmt_strings[record.format_string_index])
             : std::string_view{};
}

bool Contains(const std::vector<std::uint8_t>& bytes, std::string_view needle) {
  return std::string_view(reinterpret_cast<const char*>(bytes.data()), bytes.size()).find(needle) !=
         std::string_view::npos;
}

// True when a part the model does not rewrite may name a format id: renumbering would leave it pointing elsewhere.
bool MayNameFormatIds(const Workbook& workbook) {
  if (!workbook.pivot_caches().empty() || !workbook.unmodelled_pivot_caches().empty()) {
    return true;
  }
  for (const PassthroughPart& part : workbook.passthrough_parts()) {
    if (part.path.find("pivot") != std::string::npos || Contains(part.bytes, "numFmtId")) {
      return true;
    }
  }
  for (std::size_t i = 0; i < workbook.sheet_count(); ++i) {
    const Sheet& sheet = workbook.sheet(i);
    if (!sheet.pivot_tables().empty()) {
      return true;
    }
    for (const WorksheetRawChild& child : sheet.raw_extensions()) {
      if (child.xml.find("numFmtId") != std::string::npos) {
        return true;
      }
    }
  }
  return false;
}

// Whether `section` holds a date or time token outside quoted text, brackets and escaped pairs.
bool SectionIsDateTime(std::string_view section) {
  for (std::size_t i = 0; i < section.size(); ++i) {
    const char c = section[i];
    if (c == '"') {
      const std::size_t close = section.find('"', i + 1U);
      i = close == std::string_view::npos ? section.size() : close;
    } else if (c == '[') {
      const std::size_t close = section.find(']', i + 1U);
      i = close == std::string_view::npos ? section.size() : close;
    } else if (c == '\\' || c == '!' || c == '_' || c == '*') {
      ++i;
    } else if (section.substr(i, 7U) == "General") {
      i += 6U;
    } else if (std::string_view("yYmMdDhHsSgG").find(c) != std::string_view::npos) {
      return true;
    } else if (c == 'e' && (i + 1U >= section.size() || (section[i + 1U] != '+' && section[i + 1U] != '-'))) {
      return true;
    }
  }
  return false;
}

void EscapeSection(std::string_view section, std::string& out) {
  const bool date_time = SectionIsDateTime(section);
  for (std::size_t i = 0; i < section.size(); ++i) {
    const char c = section[i];
    if (c == '"') {
      const std::size_t close = section.find('"', i + 1U);
      const std::size_t end = close == std::string_view::npos ? section.size() : close + 1U;
      out.append(section.substr(i, end - i));
      i = end - 1U;
    } else if (c == '[') {
      const std::size_t close = section.find(']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? section.size() : close + 1U;
      out.append(section.substr(i, end - i));
      i = end - 1U;
    } else if (c == '\\' || c == '!' || c == '_' || c == '*') {
      out.append(section.substr(i, 2U));
      ++i;
    } else {
      const bool exponent_sign = c == '-' && i > 0U && (section[i - 1U] == 'E' || section[i - 1U] == 'e');
      if ((c == '-' && !exponent_sign) || c == ' ' || c == '(' || c == ')' || (c == '.' && date_time)) {
        out.push_back('\\');
      }
      out.push_back(c);
    }
  }
}

// The built-in id whose code, as the locale renders it, a loaded code equals once escaped; 0xFFFF when none does.
std::uint16_t FoldTarget(std::string_view escaped, ExcelProfile profile) {
  constexpr std::uint16_t kNone = 0xFFFFU;
  for (std::uint16_t id = 0; id < kFirstCustomNumFmtId; ++id) {
    if (FoldExcluded(id)) {
      continue;
    }
    const std::string_view localized = localized_builtin_num_fmt(id, profile);
    if (!localized.empty() && escape_num_fmt_literals(localized) == escaped) {
      return id;
    }
  }
  return kNone;
}

}  // namespace

std::string escape_num_fmt_literals(std::string_view code) {
  std::string out;
  out.reserve(code.size() + 8U);
  std::size_t start = 0;
  for (std::size_t i = 0; i <= code.size(); ++i) {
    if (i == code.size() || code[i] == ';') {
      EscapeSection(code.substr(start, i - start), out);
      if (i < code.size()) {
        out.push_back(';');
      }
      start = i + 1U;
    } else if (code[i] == '"') {
      const std::size_t close = code.find('"', i + 1U);
      i = close == std::string_view::npos ? code.size() - 1U : close;
    } else if (code[i] == '[') {
      const std::size_t close = code.find(']', i + 1U);
      i = close == std::string_view::npos ? code.size() - 1U : close;
    } else if (code[i] == '\\' || code[i] == '!' || code[i] == '_' || code[i] == '*') {
      ++i;
    }
  }
  return out;
}

NumFmtSavePlan NumFmtSavePlan::loaded(const StylesTable& table) {
  NumFmtSavePlan plan;
  for (const NumFmtRecord& record : table.num_fmts) {
    if (is_declared_num_fmt_id(record.id)) {
      plan.records_.push_back({record.id, std::string(LoadedCode(table, record))});
    }
  }
  return plan;
}

NumFmtSavePlan::NumFmtSavePlan(const Workbook& workbook, const CellStyleSavePlan* style_plan)
    : profile_(workbook.excel_profile()) {
  const StylesTable& table = workbook.styles();
  const ExcelProfile profile = *profile_;
  const bool keep_all = MayNameFormatIds(workbook);

  // Cell and named-style xf ids in saved order, before any record moves.
  std::vector<std::uint16_t> cell_ids;
  const auto add_cell = [&](const CellXf& xf) { cell_ids.push_back(xf_num_fmt_id(xf.num_fmt_id)); };
  if (style_plan != nullptr) {
    for (const std::uint32_t index : style_plan->cell_xf_order()) {
      add_cell(table.cell_xfs[index]);
    }
  } else {
    for (const CellXf& xf : table.cell_xfs) {
      add_cell(xf);
    }
  }
  // Named-style xfs use a format as cell xfs do.
  if (style_plan != nullptr) {
    for (const std::uint32_t index : style_plan->style_xf_order()) {
      add_cell(cell_style_xf_or_default(table, index));
    }
  } else {
    for (const CellXf& xf : table.cell_style_xfs) {
      add_cell(xf);
    }
  }

  // A built-in id a named style uses keeps its record.
  std::unordered_set<std::uint16_t> style_builtins;
  for (const CellXf& xf : table.cell_style_xfs) {
    if (xf.num_fmt_id < kFirstCustomNumFmtId) {
      style_builtins.insert(xf.num_fmt_id);
    }
  }

  // The first record of each id; a record is rewritten only when it was read from a file, no part the model does not
  // rewrite may name it, and it is not a built-in id a named style uses.
  std::unordered_map<std::uint16_t, std::size_t> first;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    first.emplace(table.num_fmts[i].id, i);
  }
  const auto rewritten = [&](std::size_t i) {
    return !keep_all && table.num_fmts[i].loaded && first.at(table.num_fmts[i].id) == i &&
           style_builtins.count(table.num_fmts[i].id) == 0U;
  };
  const auto locale_code = [&](const NumFmtRecord& record) {
    return record.id < kFirstCustomNumFmtId &&
           LoadedCode(table, record) == localized_builtin_num_fmt(record.id, profile);
  };

  // Fold; the records that stay customs keep their load order.
  std::vector<std::size_t> custom_order;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    const NumFmtRecord& record = table.num_fmts[i];
    if (!rewritten(i) || locale_code(record)) {
      continue;
    }
    const std::uint16_t target = FoldTarget(escape_num_fmt_literals(LoadedCode(table, record)), profile);
    if (target != 0xFFFFU) {
      if (target != record.id) {
        moved_.emplace(record.id, target);
      }
    } else {
      custom_order.push_back(i);
    }
  }

  // Kept customs hold their ids; the others take the next free id from the base in load order, equal codes sharing
  // one, and an unused one takes its id without being saved.
  std::set<std::uint16_t> taken;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    if (!rewritten(i) && table.num_fmts[i].id >= kFirstCustomNumFmtId) {
      taken.insert(table.num_fmts[i].id);
    }
  }
  std::unordered_map<std::string, std::uint16_t> by_code;
  std::map<std::uint16_t, std::string> renumbered;
  std::uint16_t next = CustomBase(profile.locale);
  for (const std::size_t i : custom_order) {
    std::string code = escape_num_fmt_literals(LoadedCode(table, table.num_fmts[i]));
    std::uint16_t id = 0;
    if (const auto it = by_code.find(code); it != by_code.end()) {
      id = it->second;
    } else {
      while (taken.count(next) != 0U) {
        ++next;
      }
      id = next++;
      by_code.emplace(code, id);
      renumbered.emplace(id, std::move(code));
    }
    if (id != table.num_fmts[i].id) {
      moved_.emplace(table.num_fmts[i].id, id);
    }
  }

  // A dxf number format read from a file on an id no record names takes the next id after the customs, in dxf order,
  // its literals escaped; one on a record's id with that record's code follows the record.
  for (std::size_t d = 0; !keep_all && d < table.dxfs.size(); ++d) {
    const DifferentialFormat& dxf = table.dxfs[d];
    if (!dxf.has_num_fmt || dxf.num_fmt_id < kFirstCustomNumFmtId) {
      continue;
    }
    if (const auto record = first.find(dxf.num_fmt_id); record != first.end()) {
      if (LoadedCode(table, table.num_fmts[record->second]) == dxf.num_fmt_code) {
        dxf_num_fmts_.emplace(
            d, Record{xf_num_fmt_id(dxf.num_fmt_id),
                      rewritten(record->second) ? escape_num_fmt_literals(dxf.num_fmt_code) : dxf.num_fmt_code});
        continue;
      }
    }
    if (!dxf.num_fmt_loaded) {
      continue;
    }
    while (taken.count(next) != 0U) {
      ++next;
    }
    dxf_num_fmts_.emplace(d, Record{next++, escape_num_fmt_literals(dxf.num_fmt_code)});
  }

  std::unordered_set<std::uint16_t> used;
  for (const std::uint16_t id : cell_ids) {
    used.insert(xf_num_fmt_id(id));
  }
  std::map<std::uint16_t, std::string> customs;
  for (auto& [id, code] : renumbered) {
    if (used.count(id) != 0U) {
      customs.emplace(id, std::move(code));
    }
  }

  // Built-ins in the locale's table order: a kept record as loaded, a rewritten one only when used.
  std::vector<bool> emitted(table.num_fmts.size(), false);
  for (const std::uint16_t id : TableOrder(profile.locale)) {
    const auto it = first.find(id);
    if (it != first.end() && !rewritten(it->second)) {
      records_.push_back({id, std::string(LoadedCode(table, table.num_fmts[it->second]))});
      emitted[it->second] = true;
    } else if (used.count(id) != 0U) {
      records_.push_back({id, std::string(localized_builtin_num_fmt(id, profile))});
    }
  }
  // Other kept built-in records whose cells show their code.
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    const NumFmtRecord& record = table.num_fmts[i];
    if (!emitted[i] && !rewritten(i) && record.id < kFirstCustomNumFmtId &&
        (is_declared_num_fmt_id(record.id) || !locale_code(record))) {
      records_.push_back({record.id, std::string(LoadedCode(table, record))});
    }
  }
  // Custom codes: in load order when nothing is renumbered, else by id.
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    if (!rewritten(i) && table.num_fmts[i].id >= kFirstCustomNumFmtId) {
      if (keep_all) {
        records_.push_back({table.num_fmts[i].id, std::string(LoadedCode(table, table.num_fmts[i]))});
      } else {
        customs.emplace(table.num_fmts[i].id, std::string(LoadedCode(table, table.num_fmts[i])));
      }
    }
  }
  for (auto& [id, code] : customs) {
    records_.push_back({id, std::move(code)});
  }
}

NumFmtSavePlan::Record NumFmtSavePlan::dxf_num_fmt(std::size_t index, const DifferentialFormat& dxf) const {
  const auto it = dxf_num_fmts_.find(index);
  return it == dxf_num_fmts_.end() ? Record{dxf.num_fmt_id, dxf.num_fmt_code} : it->second;
}

std::uint16_t NumFmtSavePlan::xf_num_fmt_id(std::uint16_t id) const noexcept {
  // Measured under ja-JP only: the Thai-digit id 63 is saved as its Latin counterpart.
  if (profile_.has_value() && profile_->locale == ExcelLocale::kJaJP && id == 63U) {
    id = 5U;
  }
  const auto it = moved_.find(id);
  return it == moved_.end() ? id : it->second;
}

}  // namespace io
}  // namespace formulon
