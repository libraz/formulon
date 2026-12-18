//
// Implementation of the shared A1 reference decoder. See `a1_ref.h` for
// the contract.

#include "utils/a1_ref.h"

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

#include "utils/strings.h"

namespace formulon::a1 {

bool parse_column_letters(std::string_view text, std::size_t* pos, std::uint32_t* out_col) noexcept {
  std::uint32_t col = 0;
  std::size_t consumed = 0;
  while (*pos < text.size()) {
    const char c = strings::ascii_to_upper(text[*pos]);
    if (c < 'A' || c > 'Z') {
      break;
    }
    if (consumed >= kMaxColumnLetters) {
      // Past XFD (4+ letters): reject. The caller only inspects the
      // boolean so leaving `*pos` advanced is fine; `*out_col` is
      // intentionally not written.
      return false;
    }
    col = col * 26U + static_cast<std::uint32_t>(c - 'A' + 1);
    ++(*pos);
    ++consumed;
  }
  if (consumed == 0U) {
    return false;
  }
  *out_col = col;
  return true;
}

bool parse_uint(std::string_view text, std::size_t* pos, std::uint32_t* out_val) noexcept {
  std::uint64_t v = 0;
  bool any = false;
  while (*pos < text.size()) {
    const char c = text[*pos];
    if (c < '0' || c > '9') {
      break;
    }
    v = v * 10U + static_cast<std::uint64_t>(c - '0');
    if (v > 0xFFFFFFFFULL) {
      return false;
    }
    ++(*pos);
    any = true;
  }
  if (!any) {
    return false;
  }
  *out_val = static_cast<std::uint32_t>(v);
  return true;
}

bool parse_a1_ref(std::string_view text, std::uint32_t* out_row, std::uint32_t* out_col) noexcept {
  std::size_t i = 0;
  std::uint32_t col_1based = 0;
  const auto skip_anchor = [&]() {
    if (i < text.size() && text[i] == '$') {
      ++i;
    }
  };
  skip_anchor();
  if (!parse_column_letters(text, &i, &col_1based)) {
    return false;
  }
  skip_anchor();
  std::uint32_t row_1based = 0;
  if (!parse_uint(text, &i, &row_1based)) {
    return false;
  }
  if (i != text.size()) {
    return false;
  }
  if (row_1based == 0U) {
    return false;
  }
  // Excel 365 range bounds. `parse_column_letters` already rejects 4+
  // letters (past XFD), but a 3-letter column past XFD (e.g. "ZZZ") and a
  // row past 1,048,576 both slip through the structural checks above, so
  // bound-check explicitly. This mirrors the DOM cell-ref path in
  // `cell_parser.cpp`, keeping the SAX and DOM readers convergent.
  if (col_1based > kMaxCols || row_1based > kMaxRows) {
    return false;
  }
  *out_row = row_1based - 1U;
  *out_col = col_1based - 1U;
  return true;
}

bool append_a1(std::string& out, std::uint32_t row, std::uint32_t col, bool absolute) {
  const std::size_t start = out.size();
  if (absolute) {
    out.push_back('$');
  }
  if (!append_column_letters(out, col)) {
    out.resize(start);
    return false;
  }
  if (absolute) {
    out.push_back('$');
  }
  out.append(std::to_string(static_cast<std::uint64_t>(row) + 1U));
  return true;
}

std::string encode_a1(std::uint32_t row, std::uint32_t col) {
  std::string out;
  out.reserve(10U);
  if (!append_a1(out, row, col)) {
    return {};
  }
  return out;
}

}  // namespace formulon::a1
