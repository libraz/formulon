//
// Implementation of cell_run_fonts.h.

#include "cell_run_fonts.h"

#include <cstddef>
#include <cstring>
#include <string>
#include <utility>

#include "cell.h"
#include "font_completion.h"
#include "row_cells.h"
#include "sheet.h"
#include "style_capture_bytes.h"
#include "styles.h"
#include "utils/index_sort.h"

namespace formulon {
namespace {

// Every field of a font. `visit` returns false to stop.
template <typename Font, typename Visit>
bool visit_font(Font& font, Visit&& visit) {
  return visit(font.name) && visit(font.size) && visit(font.has_size) && visit(font.has_bold) && visit(font.bold) &&
         visit(font.has_italic) && visit(font.italic) && visit(font.has_strike) && visit(font.strike) &&
         visit(font.has_outline) && visit(font.outline) && visit(font.has_shadow) && visit(font.shadow) &&
         visit(font.has_condense) && visit(font.condense) && visit(font.has_extend) && visit(font.extend) &&
         visit(font.has_underline) && visit(font.underline) && visit(font.has_vert_align) && visit(font.vert_align) &&
         visit(font.has_family) && visit(font.family) && visit(font.has_charset) && visit(font.charset) &&
         visit(font.scheme) && visit(font.color_argb) && visit(font.color.kind) && visit(font.color.rgb) &&
         visit(font.color.theme) && visit(font.color.tint) && visit(font.color.indexed);
}

void append_text(std::vector<std::uint8_t>& out, const std::string& text) {
  append_u32(out, static_cast<std::uint32_t>(text.size()));
  out.insert(out.end(), text.begin(), text.end());
}

struct FieldWriter {
  std::vector<std::uint8_t>& out;

  bool operator()(const std::string& value) const {
    append_text(out, value);
    return true;
  }
  bool operator()(const double& value) const {
    std::uint64_t bits = 0;
    std::memcpy(&bits, &value, sizeof(bits));
    append_u32(out, static_cast<std::uint32_t>(bits));
    append_u32(out, static_cast<std::uint32_t>(bits >> 32U));
    return true;
  }
  bool operator()(const std::uint32_t& value) const {
    append_u32(out, value);
    return true;
  }
  bool operator()(const std::uint8_t& value) const {
    out.push_back(value);
    return true;
  }
  bool operator()(const bool& value) const { return (*this)(static_cast<std::uint8_t>(value ? 1U : 0U)); }
  bool operator()(const ColorSpec::Kind& value) const { return (*this)(static_cast<std::uint8_t>(value)); }
};

std::vector<std::uint8_t> font_bytes(const FontRecord& font) {
  std::vector<std::uint8_t> out;
  (void)visit_font(font, FieldWriter{out});
  return out;
}

bool same_color(const FontRecord& a, const FontRecord& b) {
  return a.color_argb == b.color_argb && a.color.kind == b.color.kind && a.color.rgb == b.color.rgb &&
         a.color.theme == b.color.theme && a.color.tint == b.color.tint && a.color.indexed == b.color.indexed;
}

// Writes into `font` each property that differs between `before` and `after`. A face goes with its family, charset and
// theme link.
void copy_changed_properties(const FontRecord& before, const FontRecord& after, FontRecord& font) {
  const auto toggle = [&](bool FontRecord::*has, bool FontRecord::*on) {
    if (before.*on != after.*on) {
      font.*has = after.*has;
      font.*on = after.*on;
    }
  };
  toggle(&FontRecord::has_bold, &FontRecord::bold);
  toggle(&FontRecord::has_italic, &FontRecord::italic);
  toggle(&FontRecord::has_strike, &FontRecord::strike);
  toggle(&FontRecord::has_outline, &FontRecord::outline);
  toggle(&FontRecord::has_shadow, &FontRecord::shadow);
  toggle(&FontRecord::has_condense, &FontRecord::condense);
  toggle(&FontRecord::has_extend, &FontRecord::extend);
  const bool face = before.name != after.name || before.scheme != after.scheme;
  const auto number = [&](bool FontRecord::*has, std::uint8_t FontRecord::*value, bool always) {
    if (always || before.*has != after.*has || before.*value != after.*value) {
      font.*has = after.*has;
      font.*value = after.*value;
    }
  };
  number(&FontRecord::has_underline, &FontRecord::underline, false);
  number(&FontRecord::has_vert_align, &FontRecord::vert_align, false);
  number(&FontRecord::has_family, &FontRecord::family, face);
  number(&FontRecord::has_charset, &FontRecord::charset, face);
  if (face) {
    font.name = after.name;
    font.scheme = after.scheme;
  }
  if (before.size != after.size) {
    font.size = after.size;
    font.has_size = after.has_size;
  }
  if (!same_color(before, after)) {
    font.color = after.color;
    font.color_argb = after.color_argb;
  }
}

// The font a named style gives the runs: the style's own, a theme-linked one with the family of its face under
// `locale`.
FontRecord style_run_font(const FontRecord& style, ExcelLocale locale) {
  FontRecord out = style;
  const FontCompletion* face = out.scheme != 0U ? find_font_completion(out.name) : nullptr;
  if (face != nullptr) {
    out.family = completion_family(*face, locale);
    out.has_family = out.family != 0U;
  }
  return out;
}

std::vector<TextRun> joined_equal_neighbours(std::vector<TextRun> runs) {
  std::vector<TextRun> out;
  std::vector<std::uint8_t> last;
  for (TextRun& run : runs) {
    std::vector<std::uint8_t> font = run.font ? font_bytes(*run.font) : std::vector<std::uint8_t>();
    if (!out.empty() && font == last) {
      out.back().text += run.text;
      continue;
    }
    last = std::move(font);
    out.push_back(std::move(run));
  }
  return out;
}

const CellXf* cell_xf_at(const StylesTable& styles, std::uint32_t index) {
  return index < styles.cell_xfs.size() ? &styles.cell_xfs[index] : nullptr;
}

// The cells of `rect` with formatted runs, row-major. A walk over the rows of the shorter side: the rectangle's or the
// sheet's.
std::vector<StyleCell> cells_with_runs(const Sheet& sheet, const StyleRect& rect) {
  std::vector<StyleCell> out;
  if (!sheet.may_have_format_runs()) {
    return out;
  }
  const auto visit_row = [&](std::uint32_t row, const RowCells& cells) {
    for (const auto& [col, cell] : cells.entries_in(rect.first_col, static_cast<std::uint64_t>(rect.last_col) + 1U)) {
      if (!cell.format_runs().empty()) {
        out.push_back(StyleCell{row, col});
      }
    }
  };
  const auto& rows = sheet.rows();
  if (rect.last_row - rect.first_row < rows.size()) {
    for (std::uint32_t row = rect.first_row; row <= rect.last_row; ++row) {
      if (const auto it = rows.find(row); it != rows.end()) {
        visit_row(row, it->second);
      }
    }
    return out;
  }
  for (const auto& [row, cells] : rows) {
    if (row >= rect.first_row && row <= rect.last_row) {
      visit_row(row, cells);
    }
  }
  sort_by_index(out,
                [](const StyleCell& a, const StyleCell& b) { return a.row != b.row ? a.row < b.row : a.col < b.col; });
  return out;
}

}  // namespace

CellRunFontEdit::CellRunFontEdit(Sheet& sheet, const StylesTable& styles, const StyleRect& rect)
    : sheet_(sheet), styles_(styles) {
  for (const StyleCell& at : cells_with_runs(sheet, rect)) {
    cells_.push_back(EditedCell{at, sheet.cell_at(at.row, at.col)->xf_index});
  }
}

void CellRunFontEdit::apply(ExcelLocale locale) const {
  for (const EditedCell& edited : cells_) {
    const Cell* cell = sheet_.cell_at(edited.at.row, edited.at.col);
    if (cell == nullptr || cell->xf_index == edited.xf_before) {
      continue;
    }
    const CellXf* before = cell_xf_at(styles_, edited.xf_before);
    const CellXf* after = cell_xf_at(styles_, cell->xf_index);
    if (before == nullptr || after == nullptr || before->font_index >= styles_.fonts.size() ||
        after->font_index >= styles_.fonts.size()) {
      continue;
    }
    const bool named = before->xf_id != after->xf_id && cell_style_xf_or_default(styles_, after->xf_id).apply_font;
    if (!named && before->font_index == after->font_index) {
      continue;
    }
    const FontRecord& font_before = styles_.fonts[before->font_index];
    const FontRecord& font_after = styles_.fonts[after->font_index];
    std::vector<TextRun> runs = cell->format_runs();
    for (TextRun& run : runs) {
      if (!run.font) {
        continue;
      }
      if (named) {
        run.font = style_run_font(font_after, locale);
      } else {
        copy_changed_properties(font_before, font_after, *run.font);
      }
    }
    sheet_.set_cell_format_runs(edited.at.row, edited.at.col, joined_equal_neighbours(std::move(runs)));
  }
}

}  // namespace formulon
