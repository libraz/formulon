//
// C ABI - the number-format registry declared in common.h: id lookup and custom-code
// registration for cell formats, dxfs and pivot fields.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>

#include "c_api/formulon_c.h"
#include "c_api/parts/common.h"
#include "eval/eval_profile_scope.h"
#include "eval/text_format/number_format.h"
#include "io/num_fmt_narrow.h"
#include "io/num_fmt_save_plan.h"
#include "num_fmt_locale.h"
#include "pivot/pivot_cache.h"
#include "pivot/pivot_evaluator.h"
#include "pivot/pivot_table.h"
#include "sheet.h"
#include "styles.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "workbook.h"

namespace formulon {
namespace c_api {
namespace parts {

bool num_fmt_id_known(const formulon::StylesTable& styles, std::uint32_t id) {
  if (id > std::numeric_limits<std::uint16_t>::max()) {
    return false;
  }
  if (formulon::is_builtin_num_fmt_id(static_cast<std::uint16_t>(id))) {
    return true;
  }
  for (const formulon::NumFmtRecord& record : styles.num_fmts) {
    if (record.id == id) {
      return true;
    }
  }
  return false;
}

std::optional<std::uint16_t> builtin_num_fmt_id_for_code(const formulon::StylesTable& styles,
                                                         formulon::ExcelProfile profile, std::string_view code) {
  const std::optional<std::uint16_t> id = formulon::builtin_num_fmt_id_for_entry(code, profile);
  if (!id.has_value()) {
    return std::nullopt;
  }
  // A record on the id replaces the code Excel reads for it, unless Excel reads that record as the id.
  const formulon::NumFmtRecord* record = formulon::custom_num_fmt_record(styles, *id);
  if (record != nullptr && !formulon::num_fmt_record_reads_as_builtin(styles, *record, profile)) {
    return std::nullopt;
  }
  return id;
}

std::uint32_t largest_num_fmt_id_in_use(const formulon::Workbook& wb, const formulon::StylesTable& styles) {
  std::uint32_t largest = kLastBuiltinNumFmtId;
  const auto note = [&largest](std::uint32_t id) { largest = std::max(largest, id); };
  const auto note_text = [&note](const std::string& text) {
    if (const std::optional<std::uint16_t> id = formulon::pivot::parse_num_fmt_id(text)) {
      note(*id);
    }
  };
  for (const formulon::NumFmtRecord& n : styles.num_fmts) {
    note(n.id);
  }
  for (const formulon::CellXf& xf : styles.cell_xfs) {
    note(xf.num_fmt_id);
  }
  for (const formulon::CellXf& xf : styles.cell_style_xfs) {
    note(xf.num_fmt_id);
  }
  for (const formulon::DifferentialFormat& dxf : styles.dxfs) {
    if (dxf.has_num_fmt) {
      note(dxf.num_fmt_id);
    }
  }
  for (std::size_t i = 0; i < wb.sheet_count(); ++i) {
    for (const auto& table : wb.sheet(i).pivot_tables()) {
      if (table == nullptr) {
        continue;
      }
      for (const formulon::pivot::PivotField& field : table->fields()) {
        note_text(field.number_format);
      }
      for (const formulon::pivot::PivotDataField& field : table->data_fields()) {
        note_text(field.number_format);
      }
    }
  }
  for (const auto& cache : wb.pivot_caches()) {
    if (cache == nullptr) {
      continue;
    }
    for (const formulon::pivot::PivotCacheField& field : cache->fields()) {
      if (field.num_fmt_id.has_value() && *field.num_fmt_id <= formulon::kMaxNumFmtId) {
        note(*field.num_fmt_id);
      }
    }
  }
  return largest;
}

namespace {

// kPreconditionFailed when `styles` has no room for a custom number format after `next_id`.
fm_status_t check_custom_num_fmt_room(const formulon::StylesTable& styles, std::uint32_t next_id) {
  const auto customs =
      std::count_if(styles.num_fmts.begin(), styles.num_fmts.end(),
                    [](const formulon::NumFmtRecord& r) { return r.id >= formulon::kFirstCustomNumFmtId; });
  if (static_cast<std::size_t>(customs) >= formulon::kMaxCustomNumFmts) {
    return precondition_failed("the workbook already holds 206 custom number formats");
  }
  if (next_id >= std::numeric_limits<std::uint16_t>::max()) {
    return precondition_failed("custom numFmtId space exhausted",
                               "max_num_fmt_id=" + std::to_string(std::numeric_limits<std::uint16_t>::max()));
  }
  return 0;
}

}  // namespace

fm_status_t append_custom_num_fmt(formulon::StylesTable& styles, const TypedNumFmtCode& code, std::uint32_t& next_id,
                                  std::uint16_t* out_id) {
  if (auto rc = check_custom_num_fmt_room(styles, next_id); rc != 0) {
    return rc;
  }
  ++next_id;
  formulon::NumFmtRecord rec;
  rec.id = static_cast<std::uint16_t>(next_id);
  rec.format_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  styles.num_fmt_strings.push_back(code.effective);
  if (code.entered != code.effective) {
    rec.entered_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
    styles.num_fmt_strings.push_back(code.entered);
  }
  styles.num_fmts.push_back(rec);
  formulon::num_fmt_spell_read_back(styles, styles.num_fmts.size() - 1U);
  *out_id = rec.id;
  return 0;
}

bool entry_accepts_num_fmt(const formulon::Workbook& wb, const std::string& code) {
  const formulon::eval::ScopedEvalProfile profile_scope(wb.excel_profile(), wb.text_index_unit());
  return formulon::text_format::entry_accepts_format(code);
}

TypedNumFmtCode typed_num_fmt_code(const formulon::Workbook& wb, std::string_view code) {
  const formulon::ExcelProfile profile = wb.excel_profile();
  const std::string narrowed =
      formulon::io::narrow_num_fmt_literals(formulon::text_format::entry_quote_reading(code, profile.locale),
                                            profile.locale, formulon::io::NumFmtReading::kEntry);
  formulon::text_format::EntryCurrencyReading reading =
      formulon::text_format::entry_currency_reading(narrowed, profile);
  return TypedNumFmtCode{std::move(reading.entered), std::move(reading.effective)};
}

namespace {

// Whether two codes may save alike: a save only inserts `\` and `"` and drops a trailing `;General`, so codes that
// differ once those are set aside never do. Rejects most records without escaping them.
bool MaySaveAlike(std::string_view a, std::string_view b) {
  constexpr std::string_view kGeneralSection = ";General";
  for (std::string_view* code : {&a, &b}) {
    if (code->size() >= kGeneralSection.size() &&
        code->substr(code->size() - kGeneralSection.size()) == kGeneralSection) {
      code->remove_suffix(kGeneralSection.size());
    }
  }
  std::size_t i = 0;
  std::size_t j = 0;
  for (;;) {
    while (i < a.size() && (a[i] == '\\' || a[i] == '"')) {
      ++i;
    }
    while (j < b.size() && (b[j] == '\\' || b[j] == '"')) {
      ++j;
    }
    if (i == a.size() || j == b.size()) {
      return i == a.size() && j == b.size();
    }
    if (a[i++] != b[j++]) {
      return false;
    }
  }
}

// Whether `held` equals `typed` or saves alike with it, `saved` being `typed` as a save writes it.
bool SavesAlike(std::string_view typed, const std::string& saved, std::string_view held, formulon::ExcelLocale locale) {
  return typed == held || (MaySaveAlike(typed, held) && saved == formulon::io::escape_num_fmt_literals(held, locale));
}

}  // namespace

std::optional<std::uint16_t> find_num_fmt_id(const formulon::Workbook& wb, const formulon::StylesTable& styles,
                                             const TypedNumFmtCode& typed) {
  const formulon::ExcelProfile profile = wb.excel_profile();
  // The built-in id the entered code selects; the locale's rendering of a built-in never selects it.
  if (const std::optional<std::uint16_t> builtin = builtin_num_fmt_id_for_code(styles, profile, typed.entered)) {
    return builtin;
  }
  // A held record, one read from a file included (a save maps every use of its id), that its id resolves to: a
  // shadowed duplicate is skipped. Both views must agree: a currency `$0` and a held `"¥"0` or `\$0` are distinct.
  const std::string entered_saved = formulon::io::escape_num_fmt_literals(typed.entered, profile.locale);
  const std::string effective_saved = typed.effective == typed.entered
                                          ? entered_saved
                                          : formulon::io::escape_num_fmt_literals(typed.effective, profile.locale);
  for (const formulon::NumFmtRecord& n : styles.num_fmts) {
    std::optional<std::string_view> effective = formulon::num_fmt_record_code(styles, n);
    std::optional<std::string_view> read_back = formulon::num_fmt_record_reading(styles, n, profile);
    const bool own_code = effective.has_value();
    if (!own_code) {
      // A record with no code resolves as its id does.
      effective = effective_num_fmt(styles, n.id);
      read_back = formulon::read_back_num_fmt(styles, n.id, profile);
    }
    if (effective.has_value() && read_back.has_value() &&
        SavesAlike(typed.entered, entered_saved, *read_back, profile.locale) &&
        SavesAlike(typed.effective, effective_saved, *effective, profile.locale) &&
        (!own_code || formulon::custom_num_fmt_record(styles, n.id) == &n)) {
      return n.id;
    }
  }
  return std::nullopt;
}

fm_status_t prepare_num_fmt_code(const formulon::Workbook& wb, const std::string& given, const std::string& path,
                                 PreparedNumFmt* out) {
  out->code = typed_num_fmt_code(wb, given);
  out->id = find_num_fmt_id(wb, wb.styles(), out->code);
  if (out->id.has_value()) {
    return 0;
  }
  // A new custom entry one past every id in use.
  if (!entry_accepts_num_fmt(wb, out->code.entered)) {
    return invalid_argument((path + " is not a number format code Excel accepts").c_str(), "field=" + path);
  }
  return check_custom_num_fmt_room(wb.styles(), largest_num_fmt_id_in_use(wb, wb.styles()));
}

fm_status_t register_num_fmt_code(formulon::Workbook& wb, const PreparedNumFmt& prepared, std::uint32_t* out_id) {
  if (prepared.id.has_value()) {
    *out_id = *prepared.id;
    return 0;
  }
  formulon::StylesTable& styles = wb.mutable_styles();
  std::uint32_t next_id = largest_num_fmt_id_in_use(wb, styles);
  std::uint16_t id = 0;
  if (auto rc = append_custom_num_fmt(styles, prepared.code, next_id, &id); rc != 0) {
    return rc;
  }
  *out_id = id;
  return 0;
}

fm_status_t add_num_fmt_code(formulon::Workbook& wb, const std::string& given, const std::string& path,
                             std::uint32_t* out_id) {
  PreparedNumFmt prepared;
  if (auto rc = prepare_num_fmt_code(wb, given, path, &prepared); rc != 0) {
    return rc;
  }
  return register_num_fmt_code(wb, prepared, out_id);
}

fm_status_t pivot_num_fmt_id_text(formulon::Workbook& wb, const char* code, const std::string& path, std::string* out) {
  out->clear();
  if (code == nullptr || code[0] == '\0') {
    return 0;
  }
  if (auto rc = check_utf8(code, "field", path); rc != 0) {
    return rc;
  }
  const std::string_view text(code);
  std::uint32_t id = 0;
  if (auto rc = add_num_fmt_code(wb, std::string(text), path, &id); rc != 0) {
    return rc;
  }
  *out = std::to_string(id);
  return 0;
}

std::optional<std::string_view> resolve_num_fmt_code(const formulon::Workbook& wb, std::uint16_t id) {
  return formulon::read_back_num_fmt(wb.styles(), id, wb.excel_profile());
}

const char* pivot_num_fmt_code(const formulon::Workbook& wb, std::string_view id_text) {
  if (id_text.empty()) {
    return nullptr;
  }
  std::uint32_t id = 0;
  for (const char c : id_text) {
    if (!strings::is_ascii_digit(c)) {
      return nullptr;
    }
    id = id * 10U + static_cast<std::uint32_t>(c - '0');
    if (id > std::numeric_limits<std::uint16_t>::max()) {
      return nullptr;
    }
  }
  const std::optional<std::string_view> resolved = resolve_num_fmt_code(wb, static_cast<std::uint16_t>(id));
  return resolved.has_value() ? resolved->data() : nullptr;
}

}  // namespace parts
}  // namespace c_api
}  // namespace formulon
