#include "io/num_fmt_narrow.h"

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <iterator>

#include "io/num_fmt_save_plan.h"
#include "utils/text_ops.h"

namespace formulon::io {
namespace {

constexpr std::uint16_t Bit(ExcelLocale locale) {
  return static_cast<std::uint16_t>(1U << static_cast<unsigned>(locale));
}

constexpr std::uint16_t kJa = Bit(ExcelLocale::kJaJP);
constexpr std::uint16_t kZhCN = Bit(ExcelLocale::kZhCN);
constexpr std::uint16_t kEastAsian = kJa | kZhCN | Bit(ExcelLocale::kKoKR) | Bit(ExcelLocale::kZhTW);
constexpr std::uint16_t kAll = 0x3FFF;

// A character and the locales that narrow it, on entry and on open alike.
struct NarrowRow {
  std::uint16_t cp;
  std::uint16_t locales;
  std::string_view to;
};

// Measured on Mac Excel 365: each character entered after a `0`, and opened from a saved code in ja-JP, zh-CN, ko-KR,
// zh-TW, th-TH, en-US and de-DE. The full-width digits 3 to 8 are measured on entry in ja-JP and en-US only.
constexpr NarrowRow kNarrowRows[] = {
    {0x037E, kAll, ";"},
    {0x2015, kJa, "\xEF\xBD\xB0"},
    {0x2018, kJa | Bit(ExcelLocale::kZhTW), "`"},
    {0x2019, kJa | Bit(ExcelLocale::kZhTW) | Bit(ExcelLocale::kThTH), "'"},
    {0x2024, kAll, "."},
    {0x3000, kEastAsian, " "},
    {0x3001, kJa, ","},
    {0x3002, kJa, "."},
    {0x3007, kAll, "0"},
    {0xFF03, kAll, "#"},
    {0xFF05, kEastAsian, "%"},
    {0xFF08, kEastAsian, "("},
    {0xFF09, kEastAsian, ")"},
    {0xFF0B, kEastAsian, "+"},
    {0xFF0C, kAll, ","},
    {0xFF0D, kEastAsian, "-"},
    {0xFF0E, kAll, "."},
    {0xFF10, kAll, "0"},
    {0xFF11, kEastAsian, "1"},
    {0xFF12, kEastAsian, "2"},
    {0xFF13, kEastAsian, "3"},
    {0xFF14, kEastAsian, "4"},
    {0xFF15, kEastAsian, "5"},
    {0xFF16, kEastAsian, "6"},
    {0xFF17, kEastAsian, "7"},
    {0xFF18, kEastAsian, "8"},
    {0xFF19, kEastAsian, "9"},
    {0xFF1A, kEastAsian, "\\:"},
    {0xFF1B, kAll, ";"},
    {0xFF1F, kAll, "?"},
    {0xFF3D, kEastAsian, "\\]"},
    {0xFF54, kEastAsian, "t"},
};

constexpr bool RowsSorted() {
  for (std::size_t i = 1; i < std::size(kNarrowRows); ++i) {
    if (kNarrowRows[i - 1U].cp >= kNarrowRows[i].cp) {
      return false;
    }
  }
  return true;
}
static_assert(RowsSorted(), "kNarrowRows must ascend by code point for lower_bound");

// Whether entry under `locale` reads the character at `code[i]` as `\`: ja-JP reads `￥` so, escaping the next one.
bool EntryBackslashAt(std::string_view code, std::size_t i, ExcelLocale locale, NumFmtReading reading) {
  constexpr std::string_view kFullwidthYen = "\xEF\xBF\xA5";
  return reading == NumFmtReading::kEntry && locale == ExcelLocale::kJaJP && code.substr(i, 3U) == kFullwidthYen;
}

// The row narrowing `cp` under `locale`, or null.
const NarrowRow* RowFor(std::uint32_t cp, ExcelLocale locale) {
  const NarrowRow* row = std::lower_bound(std::begin(kNarrowRows), std::end(kNarrowRows), cp,
                                          [](const NarrowRow& entry, std::uint32_t value) { return entry.cp < value; });
  if (row == std::end(kNarrowRows) || row->cp != cp) {
    return nullptr;
  }
  return (row->locales & Bit(locale)) != 0U ? row : nullptr;
}

// Entry narrows every section; a load keeps a date or time section, a stored form Excel refuses to open.
void NarrowSection(std::string_view section, ExcelLocale locale, NumFmtReading reading, std::string& out) {
  if (reading == NumFmtReading::kLoad && num_fmt_section_is_date_time(section)) {
    out.append(section);
    return;
  }
  for (std::size_t i = 0; i < section.size();) {
    const char c = section[i];
    if (c == '"' || c == '[') {
      const std::size_t close = section.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? section.size() : close + 1U;
      out.append(section.substr(i, end - i));
      i = end;
      continue;
    }
    std::size_t bytes = 0;
    if (c == '\\' || c == '_' || c == '*') {
      decode_utf8_step(section, i + 1U, &bytes);
      out.append(section.substr(i, 1U + bytes));
      i += 1U + bytes;
      continue;
    }
    if (EntryBackslashAt(section, i, locale, reading)) {
      i += 3U;
      if (i < section.size()) {
        decode_utf8_step(section, i, &bytes);
      }
      out.push_back('\\');
      out.append(section.substr(i, bytes));
      i += bytes;
      continue;
    }
    const std::uint32_t cp = decode_utf8_step(section, i, &bytes);
    const NarrowRow* row = static_cast<unsigned char>(c) >= 0x80U ? RowFor(cp, locale) : nullptr;
    out.append(row != nullptr ? row->to : section.substr(i, bytes));
    i += bytes;
  }
}

}  // namespace

std::string narrow_num_fmt_literals(std::string_view code, ExcelLocale locale, NumFmtReading reading) {
  std::string out;
  out.reserve(code.size());
  std::size_t start = 0;
  for (std::size_t i = 0; i <= code.size(); ++i) {
    if (i == code.size() || code[i] == ';') {
      NarrowSection(code.substr(start, i - start), locale, reading, out);
      if (i < code.size()) {
        out.push_back(';');
      }
      start = i + 1U;
    } else if (code[i] == '"' || code[i] == '[') {
      const std::size_t close = code.find(code[i] == '"' ? '"' : ']', i + 1U);
      i = close == std::string_view::npos ? code.size() - 1U : close;
    } else if ((code[i] == '\\' || code[i] == '_' || code[i] == '*') && i + 1U < code.size()) {
      ++i;
    } else if (EntryBackslashAt(code, i, locale, reading) && i + 3U < code.size()) {
      i += 3U;
    }
  }
  return out;
}

}  // namespace formulon::io
