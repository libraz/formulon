//
// The single owning copy of the built-in number-format table.
// `builtin_num_fmt(id)` is declared in `styles.h` so the styles reader and
// writer share one `.rodata` definition; duplicating the table across
// translation units would inflate the WASM binary unnecessarily.

#include "styles.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "builtin_style_names.h"
#include "num_fmt_locale.h"
#include "sheet_name.h"
#include "utils/strings.h"

namespace formulon {
namespace {

/// Copies the alignment attributes (and their presence bits) from `from`.
void copy_alignment(CellXf& to, const CellXf& from) {
  to.horizontal_align = from.horizontal_align;
  to.vertical_align = from.vertical_align;
  to.wrap_text = from.wrap_text;
  to.justify_last_line = from.justify_last_line;
  to.has_alignment = from.has_alignment;
  to.has_horizontal_align = from.has_horizontal_align;
  to.has_vertical_align = from.has_vertical_align;
  to.has_wrap_text = from.has_wrap_text;
  to.has_justify_last_line = from.has_justify_last_line;
  to.has_text_rotation = from.has_text_rotation;
  to.text_rotation = from.text_rotation;
  to.has_indent = from.has_indent;
  to.indent = from.indent;
  to.has_relative_indent = from.has_relative_indent;
  to.relative_indent = from.relative_indent;
  to.has_shrink_to_fit = from.has_shrink_to_fit;
  to.shrink_to_fit = from.shrink_to_fit;
  to.has_reading_order = from.has_reading_order;
  to.reading_order = from.reading_order;
}

std::optional<std::string_view> custom_num_fmt(const StylesTable& styles, std::uint16_t id) {
  if (const NumFmtRecord* record = custom_num_fmt_record(styles, id)) {
    return num_fmt_record_code(styles, *record);
  }
  return std::nullopt;
}

// Built-in Excel number-format ids. The id space is sparse (Excel only
// defines a subset of 0..163; the remaining slots are reserved). Empty
// strings indicate "not a documented built-in" and behave the same way
// as an out-of-range id.
//
// Source: ECMA-376 Part 1, §18.8.30 (numFmt) and §18.8.31 (numFmts).
constexpr std::array<const char*, kFirstCustomNumFmtId> kBuiltinNumFmts = {
    /*  0 */ "General",
    /*  1 */ "0",
    /*  2 */ "0.00",
    /*  3 */ "#,##0",
    /*  4 */ "#,##0.00",
    /*  5 */ "",
    /*  6 */ "",
    /*  7 */ "",
    /*  8 */ "",
    /*  9 */ "0%",
    /* 10 */ "0.00%",
    /* 11 */ "0.00E+00",
    /* 12 */ "# ?/?",
    /* 13 */ "# ?\?/?\?",
    /* 14 */ "mm-dd-yy",
    /* 15 */ "d-mmm-yy",
    /* 16 */ "d-mmm",
    /* 17 */ "mmm-yy",
    /* 18 */ "h:mm AM/PM",
    /* 19 */ "h:mm:ss AM/PM",
    /* 20 */ "h:mm",
    /* 21 */ "h:mm:ss",
    /* 22 */ "m/d/yy h:mm",
    /* 23 */ "",
    /* 24 */ "",
    /* 25 */ "",
    /* 26 */ "",
    /* 27 */ "",
    /* 28 */ "",
    /* 29 */ "",
    /* 30 */ "",
    /* 31 */ "",
    /* 32 */ "",
    /* 33 */ "",
    /* 34 */ "",
    /* 35 */ "",
    /* 36 */ "",
    /* 37 */ "#,##0 ;(#,##0)",
    /* 38 */ "#,##0 ;[Red](#,##0)",
    /* 39 */ "#,##0.00;(#,##0.00)",
    /* 40 */ "#,##0.00;[Red](#,##0.00)",
    /* 41 */ "",
    /* 42 */ "",
    /* 43 */ "",
    /* 44 */ "",
    /* 45 */ "mm:ss",
    /* 46 */ "[h]:mm:ss",
    /* 47 */ "mmss.0",
    /* 48 */ "##0.0E+0",
    /* 49 */ "@",
    /* 50 */ "",
    /* 51 */ "",
    /* 52 */ "",
    /* 53 */ "",
    /* 54 */ "",
    /* 55 */ "",
    /* 56 */ "",
    /* 57 */ "",
    /* 58 */ "",
    /* 59 */ "",
    /* 60 */ "",
    /* 61 */ "",
    /* 62 */ "",
    /* 63 */ "",
    /* 64 */ "",
    /* 65 */ "",
    /* 66 */ "",
    /* 67 */ "",
    /* 68 */ "",
    /* 69 */ "",
    /* 70 */ "",
    /* 71 */ "",
    /* 72 */ "",
    /* 73 */ "",
    /* 74 */ "",
    /* 75 */ "",
    /* 76 */ "",
    /* 77 */ "",
    /* 78 */ "",
    /* 79 */ "",
    /* 80 */ "",
    /* 81 */ "",
    /* 82 */ "",
    /* 83 */ "",
    /* 84 */ "",
    /* 85 */ "",
    /* 86 */ "",
    /* 87 */ "",
    /* 88 */ "",
    /* 89 */ "",
    /* 90 */ "",
    /* 91 */ "",
    /* 92 */ "",
    /* 93 */ "",
    /* 94 */ "",
    /* 95 */ "",
    /* 96 */ "",
    /* 97 */ "",
    /* 98 */ "",
    /* 99 */ "",
    /*100 */ "",
    /*101 */ "",
    /*102 */ "",
    /*103 */ "",
    /*104 */ "",
    /*105 */ "",
    /*106 */ "",
    /*107 */ "",
    /*108 */ "",
    /*109 */ "",
    /*110 */ "",
    /*111 */ "",
    /*112 */ "",
    /*113 */ "",
    /*114 */ "",
    /*115 */ "",
    /*116 */ "",
    /*117 */ "",
    /*118 */ "",
    /*119 */ "",
    /*120 */ "",
    /*121 */ "",
    /*122 */ "",
    /*123 */ "",
    /*124 */ "",
    /*125 */ "",
    /*126 */ "",
    /*127 */ "",
    /*128 */ "",
    /*129 */ "",
    /*130 */ "",
    /*131 */ "",
    /*132 */ "",
    /*133 */ "",
    /*134 */ "",
    /*135 */ "",
    /*136 */ "",
    /*137 */ "",
    /*138 */ "",
    /*139 */ "",
    /*140 */ "",
    /*141 */ "",
    /*142 */ "",
    /*143 */ "",
    /*144 */ "",
    /*145 */ "",
    /*146 */ "",
    /*147 */ "",
    /*148 */ "",
    /*149 */ "",
    /*150 */ "",
    /*151 */ "",
    /*152 */ "",
    /*153 */ "",
    /*154 */ "",
    /*155 */ "",
    /*156 */ "",
    /*157 */ "",
    /*158 */ "",
    /*159 */ "",
    /*160 */ "",
    /*161 */ "",
    /*162 */ "",
    /*163 */ ""};

}  // namespace

std::size_t resolve_cell_style(const StylesTable& styles, std::string_view name, ExcelProfile profile) {
  struct Query {
    const std::vector<CellStyleRecord>* styles;
    std::string_view name;
    ExcelLocale locale;
  };
  const Query query{&styles.cell_styles, name, profile.locale};
  return sheet_names::resolve_by(
      styles.cell_styles.size(),
      [](const void* context, std::size_t index, sheet_names::Fold fold) {
        const Query& q = *static_cast<const Query*>(context);
        const CellStyleRecord& record = (*q.styles)[index];
        if (sheet_names::same(record.name, q.name, fold)) {
          return true;
        }
        return record.builtin_id != CellStyleRecord::kBuiltinIdNone &&
               sheet_names::same(builtin_style_name(record.builtin_id, record.i_level, q.locale), q.name, fold);
      },
      &query);
}

Expected<void, Error> remove_cell_style(StylesTable& styles, std::string_view name, ExcelProfile profile) {
  const std::size_t pos = resolve_cell_style(styles, name, profile);
  if (pos == sheet_names::kNotFound) {
    return make_error(FormulonErrorCode::kNotFound, "name names no cell style", "name=\"" + std::string(name) + "\"");
  }
  if (styles.cell_styles[pos].builtin_id == 0U) {
    return make_error(FormulonErrorCode::kInvalidArgument, "Normal style cannot be removed",
                      "name=\"" + std::string(name) + "\"");
  }
  const std::uint32_t removed_xf = styles.cell_styles[pos].xf_id;
  styles.cell_styles.erase(styles.cell_styles.begin() + static_cast<std::ptrdiff_t>(pos));
  if (removed_xf == 0U) {
    return Expected<void, Error>::Ok();
  }
  for (const CellStyleRecord& other : styles.cell_styles) {
    if (other.xf_id == removed_xf) {
      return Expected<void, Error>::Ok();
    }
  }
  const CellXf& normal = cell_style_xf_or_default(styles, 0U);
  for (CellXf& xf : styles.cell_xfs) {
    if (xf.xf_id != removed_xf) {
      continue;
    }
    xf.xf_id = 0U;
    if (!xf.apply_number_format) {
      xf.num_fmt_id = normal.num_fmt_id;
    }
    if (!xf.apply_font) {
      xf.font_index = normal.font_index;
    }
    if (!xf.apply_fill) {
      xf.fill_index = normal.fill_index;
    }
    if (!xf.apply_border) {
      xf.border_index = normal.border_index;
    }
    if (!xf.apply_alignment) {
      copy_alignment(xf, normal);
    }
    if (!xf.apply_protection) {
      xf.has_protection = normal.has_protection;
      xf.has_locked = normal.has_locked;
      xf.has_hidden = normal.has_hidden;
      xf.locked = normal.locked;
      xf.hidden = normal.hidden;
    }
  }
  return Expected<void, Error>::Ok();
}

Expected<void, Error> set_cell_style_xf(StylesTable& styles, std::uint32_t index, const CellXf& record) {
  if (index >= styles.cell_style_xfs.size()) {
    return make_error(FormulonErrorCode::kIndexOutOfRange, "cell_style_xf_index is past the table",
                      "index=" + std::to_string(index));
  }
  if (record.font_index >= styles.fonts.size() || record.fill_index >= styles.fills.size() ||
      record.border_index >= styles.borders.size()) {
    return make_error(FormulonErrorCode::kInvalidArgument, "record names a missing font, fill or border", "");
  }
  const std::string before = cell_xf_key(styles.cell_style_xfs[index]);
  styles.cell_style_xfs[index] = record;
  // A `<cellStyleXfs>` record has no parent style.
  styles.cell_style_xfs[index].xf_id = 0U;
  if (cell_xf_key(styles.cell_style_xfs[index]) == before) {
    return Expected<void, Error>::Ok();
  }
  // Excel marks a built-in style whose format was edited.
  for (CellStyleRecord& style : styles.cell_styles) {
    if (style.builtin_id != CellStyleRecord::kBuiltinIdNone && style.xf_id == index) {
      style.custom_builtin = true;
    }
  }
  return Expected<void, Error>::Ok();
}

const NumFmtRecord* custom_num_fmt_record(const StylesTable& styles, std::uint16_t id) {
  for (const NumFmtRecord& record : styles.num_fmts) {
    if (record.id == id && record.format_string_index < styles.num_fmt_strings.size()) {
      return &record;
    }
  }
  return nullptr;
}

std::optional<std::string_view> num_fmt_record_code(const StylesTable& styles, const NumFmtRecord& record) {
  if (record.format_string_index >= styles.num_fmt_strings.size()) {
    return std::nullopt;
  }
  return styles.num_fmt_strings[record.format_string_index];
}

bool num_fmt_record_reads_as_builtin(const StylesTable& styles, const NumFmtRecord& record, ExcelProfile profile) {
  if (!record.loaded || record.id >= kFirstCustomNumFmtId ||
      record.entered_string_index < styles.num_fmt_strings.size() ||
      builtin_num_fmt_reading(record.id, profile).empty()) {
    return false;
  }
  const std::optional<std::string_view> code = num_fmt_record_code(styles, record);
  return code.has_value() && *code == localized_builtin_num_fmt(record.id, profile);
}

std::optional<std::string_view> num_fmt_record_reading(const StylesTable& styles, const NumFmtRecord& record,
                                                       ExcelProfile profile) {
  if (record.entered_string_index < styles.num_fmt_strings.size()) {
    return styles.num_fmt_strings[record.entered_string_index];
  }
  if (num_fmt_record_reads_as_builtin(styles, record, profile)) {
    return builtin_num_fmt_reading(record.id, profile);
  }
  return num_fmt_record_code(styles, record);
}

std::optional<std::string_view> num_fmt_record_read_back(const StylesTable& styles, const NumFmtRecord& record,
                                                         ExcelProfile profile) {
  if (record.read_back_string_index < styles.num_fmt_strings.size() &&
      !num_fmt_record_reads_as_builtin(styles, record, profile)) {
    return styles.num_fmt_strings[record.read_back_string_index];
  }
  return num_fmt_record_reading(styles, record, profile);
}

namespace {

// Characters before which Excel's NumberFormat reads a custom code without its `\`, outside quoted text and brackets.
constexpr std::string_view kReadBackBareAfterEscape = "TJQcfx+-() <=>'^&{|}";

// `code` as Excel's NumberFormat spells it; a sign after a bare `E` or `e` keeps its `\`, which stops it reading as an
// exponent.
std::string spell_read_back(std::string_view code) {
  std::string out;
  out.reserve(code.size());
  bool after_exponent_letter = false;
  for (std::size_t i = 0; i < code.size();) {
    const char c = code[i];
    if (c == '"' || c == '[') {
      const std::size_t close = code.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? code.size() : close + 1U;
      out.append(code.substr(i, end - i));
      i = end;
      after_exponent_letter = false;
    } else if ((c == '\\' || c == '_' || c == '*') && i + 1U < code.size()) {
      const char next = code[i + 1U];
      const bool bare = c == '\\' && kReadBackBareAfterEscape.find(next) != std::string_view::npos &&
                        !((next == '+' || next == '-') && after_exponent_letter);
      if (!bare) {
        out.push_back(c);
      }
      out.push_back(next);
      i += 2U;
      after_exponent_letter = false;
    } else {
      out.push_back(c);
      after_exponent_letter = c == 'E' || c == 'e';
      ++i;
    }
  }
  return out;
}

}  // namespace

void num_fmt_spell_read_back(StylesTable& styles, std::size_t index) {
  NumFmtRecord& record = styles.num_fmts[index];
  record.read_back_string_index = kNoNumFmtString;
  const std::uint32_t source = record.entered_string_index < styles.num_fmt_strings.size() ? record.entered_string_index
                                                                                           : record.format_string_index;
  if (source >= styles.num_fmt_strings.size()) {
    return;
  }
  std::string spelled = spell_read_back(styles.num_fmt_strings[source]);
  if (spelled == styles.num_fmt_strings[source]) {
    return;
  }
  record.read_back_string_index = static_cast<std::uint32_t>(styles.num_fmt_strings.size());
  styles.num_fmt_strings.push_back(std::move(spelled));
}

const char* builtin_num_fmt(std::uint16_t id) {
  if (id >= kBuiltinNumFmts.size()) {
    return "";
  }
  return kBuiltinNumFmts[id];
}

namespace {

std::optional<std::string_view> builtin_num_fmt_view(std::uint16_t id) {
  const char* builtin = builtin_num_fmt(id);
  if (builtin[0] == '\0') {
    return std::nullopt;
  }
  return std::string_view(builtin);
}

}  // namespace

std::optional<std::string_view> effective_num_fmt(const formulon::StylesTable& styles, std::uint16_t id) {
  if (const std::optional<std::string_view> custom = custom_num_fmt(styles, id)) {
    return custom;
  }
  return builtin_num_fmt_view(id);
}

std::optional<std::string_view> effective_num_fmt(const formulon::StylesTable& styles, std::uint16_t id,
                                                  ExcelProfile profile) {
  if (const std::optional<std::string_view> custom = custom_num_fmt(styles, id)) {
    return custom;
  }
  const std::string_view localized = localized_builtin_num_fmt(id, profile);
  if (localized.empty()) {
    return std::nullopt;
  }
  return localized;
}

std::optional<std::string_view> read_back_num_fmt(const formulon::StylesTable& styles, std::uint16_t id,
                                                  ExcelProfile profile) {
  if (const NumFmtRecord* record = custom_num_fmt_record(styles, id)) {
    return num_fmt_record_read_back(styles, *record, profile);
  }
  const std::string_view reading = builtin_num_fmt_reading(id, profile);
  if (reading.empty()) {
    return std::nullopt;
  }
  return reading;
}

namespace {

template <typename T>
void append_key_scalar(std::string& out, const T& value) {
  out.append(reinterpret_cast<const char*>(&value), sizeof(value));
}

}  // namespace

namespace {

void append_alignment_key(std::string& out, const formulon::CellXf& value) {
  const bool has_alignment = formulon::HasAlignment(value);
  append_key_scalar(out, has_alignment);
  const bool has_horizontal_align = formulon::HasHorizontalAlign(value);
  append_key_scalar(out, has_horizontal_align);
  if (has_horizontal_align) {
    append_key_scalar(out, value.horizontal_align);
  }
  const bool has_vertical_align = formulon::HasVerticalAlign(value);
  append_key_scalar(out, has_vertical_align);
  if (has_vertical_align) {
    append_key_scalar(out, value.vertical_align);
  }
  const bool has_wrap_text = formulon::HasWrapText(value);
  append_key_scalar(out, has_wrap_text);
  if (has_wrap_text) {
    append_key_scalar(out, value.wrap_text);
  }
  const bool has_justify_last_line = formulon::HasJustifyLastLine(value);
  append_key_scalar(out, has_justify_last_line);
  if (has_justify_last_line) {
    append_key_scalar(out, value.justify_last_line);
  }
  append_key_scalar(out, value.has_text_rotation);
  if (value.has_text_rotation) {
    append_key_scalar(out, value.text_rotation);
  }
  append_key_scalar(out, value.has_indent);
  if (value.has_indent) {
    append_key_scalar(out, value.indent);
  }
  append_key_scalar(out, value.has_relative_indent);
  if (value.has_relative_indent) {
    append_key_scalar(out, value.relative_indent);
  }
  append_key_scalar(out, value.has_shrink_to_fit);
  if (value.has_shrink_to_fit) {
    append_key_scalar(out, value.shrink_to_fit);
  }
  append_key_scalar(out, value.has_reading_order);
  if (value.has_reading_order) {
    append_key_scalar(out, value.reading_order);
  }
}

void append_protection_key(std::string& out, const formulon::CellXf& value) {
  append_key_scalar(out, value.has_protection);
  if (value.has_protection) {
    const bool has_locked = formulon::HasLocked(value);
    append_key_scalar(out, has_locked);
    if (has_locked) {
      append_key_scalar(out, value.locked);
    }
    const bool has_hidden = formulon::HasHidden(value);
    append_key_scalar(out, has_hidden);
    if (has_hidden) {
      append_key_scalar(out, value.hidden);
    }
  }
}

// `flags` replaces the stored apply flags in the key when given.
std::string build_cell_xf_key(const formulon::CellXf& value, const formulon::CellXfApplyFlags* flags) {
  std::string out;
  append_key_scalar(out, value.font_index);
  append_key_scalar(out, value.fill_index);
  append_key_scalar(out, value.border_index);
  append_key_scalar(out, value.num_fmt_id);
  append_key_scalar(out, value.xf_id);
  append_key_scalar(out, flags != nullptr ? flags->number_format : value.apply_number_format);
  append_key_scalar(out, flags != nullptr ? flags->font : value.apply_font);
  append_key_scalar(out, flags != nullptr ? flags->fill : value.apply_fill);
  append_key_scalar(out, flags != nullptr ? flags->border : value.apply_border);
  append_key_scalar(out, flags != nullptr ? flags->alignment : value.apply_alignment);
  append_key_scalar(out, flags != nullptr ? flags->protection : value.apply_protection);
  append_key_scalar(out, value.quote_prefix);
  append_alignment_key(out, value);
  append_protection_key(out, value);
  // Unmodelled attributes (`pivotButton`, ...) distinguish records too.
  out.append(value.extra_attrs);
  return out;
}

bool equal_alignment(const formulon::CellXf& a, const formulon::CellXf& b) {
  std::string ka;
  std::string kb;
  append_alignment_key(ka, a);
  append_alignment_key(kb, b);
  return ka == kb;
}

}  // namespace

std::string cell_xf_key(const formulon::CellXf& value) {
  return build_cell_xf_key(value, nullptr);
}

formulon::CellXfApplyFlags effective_apply_flags(const formulon::CellXf& xf, const formulon::CellXf& parent) {
  formulon::CellXfApplyFlags out;
  out.number_format = xf.num_fmt_id != parent.num_fmt_id;
  out.font = xf.font_index != parent.font_index;
  out.alignment = !equal_alignment(xf, parent);
  out.border = xf.border_index != parent.border_index;
  out.fill = xf.fill_index != parent.fill_index;
  // An absent <protection> is locked and not hidden.
  const bool locked = !xf.has_protection || xf.locked;
  const bool parent_locked = !parent.has_protection || parent.locked;
  const bool hidden = xf.has_protection && xf.hidden;
  const bool parent_hidden = parent.has_protection && parent.hidden;
  out.protection = locked != parent_locked || hidden != parent_hidden;
  return out;
}

std::string cell_xf_save_key(const formulon::CellXf& xf, const formulon::CellXf& parent) {
  const formulon::CellXfApplyFlags flags = effective_apply_flags(xf, parent);
  return build_cell_xf_key(xf, &flags);
}

const formulon::CellXf& cell_style_xf_or_default(const formulon::StylesTable& styles, std::uint32_t index) {
  static const formulon::CellXf kDefault = [] {
    formulon::CellXf xf;
    include_all_style_groups(xf);
    return xf;
  }();
  return index < styles.cell_style_xfs.size() ? styles.cell_style_xfs[index] : kDefault;
}

void include_all_style_groups(formulon::CellXf& xf) {
  xf.apply_number_format = true;
  xf.apply_font = true;
  xf.apply_fill = true;
  xf.apply_border = true;
  xf.apply_alignment = true;
  xf.apply_protection = true;
}

std::uint32_t intern_cell_xf(StylesTable& styles, CellXf candidate) {
  const std::string candidate_key = cell_xf_key(candidate);
  for (std::size_t i = 0; i < styles.cell_xfs.size(); ++i) {
    if (cell_xf_key(styles.cell_xfs[i]) == candidate_key) {
      return static_cast<std::uint32_t>(i);
    }
  }
  styles.cell_xfs.push_back(std::move(candidate));
  return static_cast<std::uint32_t>(styles.cell_xfs.size() - 1U);
}

BuiltinStyleFamily builtin_style_family(std::string_view name) noexcept {
  struct Family {
    std::string_view prefix;
    unsigned count;
    BuiltinStyleFamily family;
  };
  constexpr Family kFamilies[] = {
      {"TableStyleLight", 21U, BuiltinStyleFamily::kTable},  {"TableStyleMedium", 28U, BuiltinStyleFamily::kTable},
      {"TableStyleDark", 11U, BuiltinStyleFamily::kTable},   {"PivotStyleLight", 28U, BuiltinStyleFamily::kPivot},
      {"PivotStyleMedium", 28U, BuiltinStyleFamily::kPivot}, {"PivotStyleDark", 28U, BuiltinStyleFamily::kPivot},
      {"SlicerStyleLight", 6U, BuiltinStyleFamily::kSlicer}, {"SlicerStyleOther", 2U, BuiltinStyleFamily::kSlicer},
      {"SlicerStyleDark", 6U, BuiltinStyleFamily::kSlicer},
  };
  for (const Family& family : kFamilies) {
    if (name.size() <= family.prefix.size() ||
        !strings::case_insensitive_eq(name.substr(0, family.prefix.size()), family.prefix)) {
      continue;
    }
    const std::string_view digits = name.substr(family.prefix.size());
    if (digits.size() > 2U || digits.front() == '0') {
      continue;
    }
    unsigned value = 0;
    bool numeric = true;
    for (const char ch : digits) {
      if (ch < '0' || ch > '9') {
        numeric = false;
        break;
      }
      value = value * 10U + static_cast<unsigned>(ch - '0');
    }
    if (numeric && value >= 1U && value <= family.count) {
      return family.family;
    }
  }
  return BuiltinStyleFamily::kNone;
}

}  // namespace formulon
