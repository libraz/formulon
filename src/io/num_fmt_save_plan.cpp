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

constexpr std::uint32_t kSharedOrder[] = {5, 6, 7, 8, 42, 41, 44, 43};
constexpr std::uint32_t kEastAsianOrder[] = {5, 6, 7, 8, 42, 41, 44, 43, 23, 24, 25, 26};
constexpr std::uint32_t kThaiOrder[] = {5, 6, 7, 8, 42, 41, 44, 43, 63, 64, 65, 66};
constexpr std::uint32_t kNoFold = 0xFFFFFFFFU;

bool EastAsian(ExcelLocale locale) {
  return locale == ExcelLocale::kJaJP || locale == ExcelLocale::kKoKR || locale == ExcelLocale::kZhCN ||
         locale == ExcelLocale::kZhTW;
}

struct IdList {
  const std::uint32_t* first;
  const std::uint32_t* last;
  const std::uint32_t* begin() const noexcept { return first; }
  const std::uint32_t* end() const noexcept { return last; }
};

IdList TableOrder(ExcelLocale locale) {
  if (EastAsian(locale)) {
    return {std::begin(kEastAsianOrder), std::end(kEastAsianOrder)};
  }
  if (locale == ExcelLocale::kThTH) {
    return {std::begin(kThaiOrder), std::end(kThaiOrder)};
  }
  return {std::begin(kSharedOrder), std::end(kSharedOrder)};
}

// The first id Excel gives a custom code, per locale.
std::uint32_t CustomBase(ExcelLocale locale) {
  if (EastAsian(locale)) {
    return 176U;
  }
  return locale == ExcelLocale::kThTH ? 187U : 164U;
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

// The first record of each id, by record index.
std::unordered_map<std::uint32_t, std::uint32_t> FirstRecords(const StylesTable& table) {
  std::unordered_map<std::uint32_t, std::uint32_t> first;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    first.emplace(table.num_fmts[i].id, static_cast<std::uint32_t>(i));
  }
  return first;
}

// Whether record `i` is rewritten: read from a file, the first of its id, in a book no unrewritten part may name a
// format id of.
bool Rewritten(const StylesTable& table, const std::unordered_map<std::uint32_t, std::uint32_t>& first, bool keep_all,
               std::size_t i) {
  return !keep_all && table.num_fmts[i].loaded && first.at(table.num_fmts[i].id) == i;
}

// Whether a built-in id's record carries the code the locale renders it with.
bool LocaleCode(const StylesTable& table, const NumFmtRecord& record, ExcelProfile profile) {
  return record.id < kFirstCustomNumFmtId && LoadedCode(table, record) == localized_builtin_num_fmt(record.id, profile);
}

// The byte length of the UTF-8 sequence `lead` starts.
std::size_t SequenceLength(unsigned char lead) {
  if (lead >= 0xF0U) {
    return 4U;
  }
  if (lead >= 0xE0U) {
    return 3U;
  }
  return lead >= 0xC0U ? 2U : 1U;
}

// The non-ASCII currency signs Excel's save escapes in a number section.
bool CurrencySign(std::string_view character) {
  return character == "\xC2\xA3" || character == "\xC2\xA5" || character == "\xE2\x82\xAC";
}

bool AsciiLetter(char c) {
  return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');
}

// Whether the General keyword, in any case, starts at `i`.
bool GeneralAt(std::string_view section, std::size_t i) {
  constexpr std::string_view kGeneral = "general";
  if (section.size() - i < kGeneral.size()) {
    return false;
  }
  for (std::size_t k = 0; k < kGeneral.size(); ++k) {
    const char c = section[i + k];
    if ((c >= 'A' && c <= 'Z' ? static_cast<char>(c - 'A' + 'a') : c) != kGeneral[k]) {
      return false;
    }
  }
  return true;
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
    } else if (GeneralAt(section, i)) {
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
  // The character at `at`, whole: one byte or a UTF-8 sequence.
  const auto character = [section](std::size_t at) {
    return at >= section.size() ? std::string_view{}
                                : section.substr(at, SequenceLength(static_cast<unsigned char>(section[at])));
  };
  for (std::size_t i = 0; i < section.size(); ++i) {
    const char c = section[i];
    if (c == '"' || c == '[') {
      const std::size_t close = section.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? section.size() : close + 1U;
      out.append(section.substr(i, end - i));
      i = end - 1U;
    } else if (c == '\\' || c == '!' || c == '_' || c == '*') {
      const std::string_view next = character(i + 1U);
      out.push_back(c);
      out.append(next);
      i += next.size();
    } else if (!date_time && GeneralAt(section, i)) {
      out.append(section.substr(i, 7U));
      i += 6U;
    } else {
      const std::string_view whole = character(i);
      const bool after_exponent = i > 0U && (section[i - 1U] == 'E' || section[i - 1U] == 'e');
      const bool sign = (c == '-' || c == '+') && !after_exponent;
      const bool number_literal = !date_time && ((AsciiLetter(c) && c != 'E' && c != 'e') || CurrencySign(whole));
      if (sign || c == ' ' || c == '(' || c == ')' || c == '$' || c == '~' || (c == '.' && date_time) ||
          number_literal) {
        out.push_back('\\');
      }
      out.append(whole);
      i += whole.size() - 1U;
    }
  }
}

// The built-in id whose code, as the locale renders it, a code equals once escaped; kNoFold when none does.
std::uint32_t FoldTarget(std::string_view escaped, ExcelProfile profile) {
  for (std::uint16_t id = 0; id < kFirstCustomNumFmtId; ++id) {
    const std::string_view localized = localized_builtin_num_fmt(id, profile);
    if (!localized.empty() && escape_num_fmt_literals(localized) == escaped) {
      return id;
    }
  }
  return kNoFold;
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

NumFmtSavePlan::NumFmtSavePlan(const Workbook& workbook)
    : keep_all_(MayNameFormatIds(workbook)), profile_(workbook.excel_profile()) {
  const StylesTable& table = workbook.styles();
  const ExcelProfile profile = *profile_;
  const std::unordered_map<std::uint32_t, std::uint32_t> first = FirstRecords(table);
  const auto rewritten = [&](std::size_t i) { return Rewritten(table, first, keep_all_, i); };

  // Fold; the records that stay customs keep their load order.
  std::vector<std::size_t> custom_order;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    const NumFmtRecord& record = table.num_fmts[i];
    if (!rewritten(i) || LocaleCode(table, record, profile)) {
      continue;
    }
    const std::uint32_t target = FoldTarget(escape_num_fmt_literals(LoadedCode(table, record)), profile);
    if (target == kNoFold) {
      custom_order.push_back(i);
    } else if (target != record.id) {
      moved_.emplace(record.id, target);
    }
  }

  // Kept customs hold their ids; the others take the next free id from the base in load order, equal codes sharing
  // one, and an unused one takes its id without being saved.
  std::set<std::uint32_t> taken;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    if (!rewritten(i) && table.num_fmts[i].id >= kFirstCustomNumFmtId) {
      taken.insert(table.num_fmts[i].id);
    }
  }
  std::unordered_map<std::string, std::uint32_t> by_code;
  std::uint32_t next = CustomBase(profile.locale);
  const auto next_free = [&taken, &next]() {
    while (taken.count(next) != 0U) {
      ++next;
    }
    return next++;
  };
  for (const std::size_t i : custom_order) {
    std::string code = escape_num_fmt_literals(LoadedCode(table, table.num_fmts[i]));
    std::uint32_t id = 0;
    if (const auto it = by_code.find(code); it != by_code.end()) {
      id = it->second;
    } else {
      id = next_free();
      by_code.emplace(code, id);
      renumbered_.emplace(id, std::move(code));
    }
    if (id != table.num_fmts[i].id) {
      moved_.emplace(table.num_fmts[i].id, id);
    }
  }
  // Measured under ja-JP only: the Thai-digit id 63 is saved as its Latin counterpart.
  if (profile.locale == ExcelLocale::kJaJP) {
    const auto five = moved_.find(5U);
    moved_[63U] = five == moved_.end() ? 5U : five->second;
  }

  // A dxf number format on a record's id with that record's code follows the record. One read from a file joins the
  // table: a custom's code takes its id, any other code the next id, in dxf order.
  dxf_num_fmts_.resize(table.dxfs.size());
  for (std::size_t d = 0; !keep_all_ && d < table.dxfs.size(); ++d) {
    const DifferentialFormat& dxf = table.dxfs[d];
    if (!dxf.has_num_fmt || dxf.num_fmt_id < kFirstCustomNumFmtId) {
      continue;
    }
    if (const auto record = first.find(dxf.num_fmt_id); record != first.end()) {
      if (LoadedCode(table, table.num_fmts[record->second]) == dxf.num_fmt_code) {
        dxf_num_fmts_[d] =
            Record{xf_num_fmt_id(dxf.num_fmt_id),
                   rewritten(record->second) ? escape_num_fmt_literals(dxf.num_fmt_code) : dxf.num_fmt_code};
        continue;
      }
    }
    if (!dxf.num_fmt_loaded) {
      continue;
    }
    std::string code = escape_num_fmt_literals(dxf.num_fmt_code);
    const auto [it, added] = by_code.emplace(std::move(code), 0U);
    if (added) {
      it->second = next_free();
    }
    dxf_num_fmts_[d] = Record{static_cast<std::uint16_t>(it->second), it->first};
  }
}

void NumFmtSavePlan::declare_records(const Workbook& workbook, const CellStyleSavePlan* style_plan) {
  const StylesTable& table = workbook.styles();
  const ExcelProfile profile = *profile_;
  const std::unordered_map<std::uint32_t, std::uint32_t> first = FirstRecords(table);
  const auto rewritten = [&](std::size_t i) { return Rewritten(table, first, keep_all_, i); };

  // Ids the written cell and named-style xfs are saved with.
  std::unordered_set<std::uint32_t> used;
  const auto add = [&](const CellXf& xf) { used.insert(xf_num_fmt_id(xf.num_fmt_id)); };
  if (style_plan != nullptr) {
    for (const std::uint32_t index : style_plan->cell_xf_order()) {
      add(table.cell_xfs[index]);
    }
    for (const std::uint32_t index : style_plan->style_xf_order()) {
      add(cell_style_xf_or_default(table, index));
    }
  } else {
    for (const CellXf& xf : table.cell_xfs) {
      add(xf);
    }
    for (const CellXf& xf : table.cell_style_xfs) {
      add(xf);
    }
  }

  std::map<std::uint32_t, std::string> customs;
  for (const auto& [id, code] : renumbered_) {
    if (used.count(id) != 0U) {
      customs.emplace(id, code);
    }
  }

  // Built-ins in the locale's table order: a kept record as loaded, a rewritten one only when used.
  std::vector<bool> emitted(table.num_fmts.size(), false);
  for (const std::uint32_t id : TableOrder(profile.locale)) {
    const auto it = first.find(id);
    const auto builtin = static_cast<std::uint16_t>(id);
    if (it != first.end() && !rewritten(it->second)) {
      records_.push_back({builtin, std::string(LoadedCode(table, table.num_fmts[it->second]))});
      emitted[it->second] = true;
    } else if (used.count(id) != 0U) {
      records_.push_back({builtin, std::string(localized_builtin_num_fmt(builtin, profile))});
    }
  }
  // Other kept built-in records whose cells show their code.
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    const NumFmtRecord& record = table.num_fmts[i];
    if (!emitted[i] && !rewritten(i) && record.id < kFirstCustomNumFmtId &&
        (is_declared_num_fmt_id(record.id) || !LocaleCode(table, record, profile))) {
      records_.push_back({record.id, std::string(LoadedCode(table, record))});
    }
  }
  // Custom codes: in load order when nothing is renumbered, else by id.
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    if (!rewritten(i) && table.num_fmts[i].id >= kFirstCustomNumFmtId) {
      if (keep_all_) {
        records_.push_back({table.num_fmts[i].id, std::string(LoadedCode(table, table.num_fmts[i]))});
      } else {
        customs.emplace(table.num_fmts[i].id, std::string(LoadedCode(table, table.num_fmts[i])));
      }
    }
  }
  for (auto& [id, code] : customs) {
    records_.push_back({static_cast<std::uint16_t>(id), std::move(code)});
  }
}

NumFmtSavePlan::Record NumFmtSavePlan::dxf_num_fmt(std::size_t index, const DifferentialFormat& dxf) const {
  if (index < dxf_num_fmts_.size() && dxf_num_fmts_[index].has_value()) {
    return *dxf_num_fmts_[index];
  }
  return Record{dxf.num_fmt_id, dxf.num_fmt_code};
}

std::uint16_t NumFmtSavePlan::xf_num_fmt_id(std::uint16_t id) const noexcept {
  const auto it = moved_.find(id);
  return it == moved_.end() ? id : static_cast<std::uint16_t>(it->second);
}

}  // namespace io
}  // namespace formulon
