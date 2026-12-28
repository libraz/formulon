#include "io/num_fmt_save_plan.h"

#include <algorithm>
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
#include "eval/text_format/number_format.h"
#include "io/styles_vocab.h"
#include "num_fmt_locale.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "styles.h"
#include "utils/text_ops.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace {

constexpr std::uint32_t kSharedOrder[] = {5, 6, 7, 8, 42, 41, 44, 43};
constexpr std::uint32_t kEastAsianOrder[] = {5, 6, 7, 8, 42, 41, 44, 43, 23, 24, 25, 26};
constexpr std::uint32_t kThaiOrder[] = {5, 6, 7, 8, 42, 41, 44, 43, 63, 64, 65, 66};
constexpr std::uint32_t kNoFold = 0xFFFFFFFFU;

// The id Excel's save writes a cell xf on a built-in id with no record as, by locale class: ja-JP / ko-KR / zh-TW,
// zh-CN, th-TH, the others. kKeep: the id is written as it is.
constexpr std::uint8_t kKeep = 0xFFU;
struct AliasRow {
  std::uint8_t id;
  std::uint8_t to[4];
};
// clang-format off
constexpr AliasRow kAliasIds[] = {
  {23, {kKeep, kKeep, 0, 0}},
  {24, {kKeep, kKeep, 0, 0}},
  {25, {kKeep, kKeep, 0, 0}},
  {26, {kKeep, kKeep, 0, 0}},
  {27, {57, 57, 14, 14}},
  {28, {58, 58, 14, 14}},
  {29, {58, 58, 14, 14}},
  {30, {kKeep, kKeep, 14, 14}},
  {31, {kKeep, kKeep, 14, 14}},
  {32, {kKeep, kKeep, 21, 21}},
  {33, {kKeep, kKeep, 21, 21}},
  {34, {55, 55, 21, 21}},
  {35, {56, 56, 21, 21}},
  {36, {57, 57, 14, 14}},
  {50, {57, 57, 14, 14}},
  {51, {58, 58, 14, 14}},
  {52, {55, 57, 14, 14}},
  {53, {56, 58, 14, 14}},
  {54, {58, 58, 14, 14}},
  {55, {kKeep, kKeep, 14, 14}},
  {56, {kKeep, kKeep, 14, 14}},
  {57, {kKeep, kKeep, 14, 14}},
  {58, {kKeep, kKeep, 14, 14}},
  {59, {1, 1, kKeep, 1}},
  {60, {2, 2, kKeep, 2}},
  {61, {3, 3, kKeep, 3}},
  {62, {4, 4, kKeep, 4}},
  {63, {5, 5, kKeep, 5}},
  {64, {6, 6, kKeep, 6}},
  {65, {7, 7, kKeep, 7}},
  {66, {8, 8, kKeep, 8}},
  {67, {9, 9, kKeep, 9}},
  {68, {10, 10, kKeep, 10}},
  {69, {12, 12, kKeep, 12}},
  {70, {13, 13, kKeep, 13}},
  {71, {14, 14, kKeep, 14}},
  {72, {14, 14, kKeep, 14}},
  {73, {15, 15, kKeep, 15}},
  {74, {16, 16, kKeep, 16}},
  {75, {17, 17, kKeep, 17}},
  {76, {20, 20, kKeep, 20}},
  {77, {21, 21, kKeep, 21}},
  {78, {22, 22, kKeep, 22}},
  {79, {45, 45, kKeep, 45}},
  {80, {46, 46, kKeep, 46}},
  {81, {47, 47, kKeep, 47}},
};
// clang-format on

std::size_t AliasColumn(ExcelLocale locale) {
  switch (locale) {
    case ExcelLocale::kJaJP:
    case ExcelLocale::kKoKR:
    case ExcelLocale::kZhTW:
      return 0U;
    case ExcelLocale::kZhCN:
      return 1U;
    case ExcelLocale::kThTH:
      return 2U;
    default:
      return 3U;
  }
}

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

// The built-in ids of the format list a dxf code is saved against, by position, shared by Mac ja-JP and en-US; each
// id stands for its code in the locale. kNoFold marks a position no measured id holds.
constexpr std::uint32_t kDxfList[] = {0,  1,  2,  3,  4,  37,      38,      39,      40, 5,  6,  7,  8,  9,  10, 11,
                                      48, 12, 13, 14, 15, 16,      17,      18,      19, 20, 21, 22, 45, 47, 49, 46,
                                      42, 41, 44, 43, 23, kNoFold, kNoFold, kNoFold, 30, 31, 32, 33, 27, 28, 34, 35};

IdList DxfList(ExcelLocale locale) {
  if (locale == ExcelLocale::kJaJP || locale == ExcelLocale::kEnUS) {
    return {std::begin(kDxfList), std::end(kDxfList)};
  }
  return {nullptr, nullptr};
}

enum class LiteralForm : std::uint8_t { kUnmeasured, kBare, kQuoted, kEscaped };

// A run of code points `first`..`first + span` that saves alike. `forms` holds a LiteralForm per locale column, two
// bits each from the low end: ja-JP, zh_CN and ko_KR, zh_TW, en-US and the other Latin-script locales with th-TH.
struct LiteralFormRun {
  std::uint16_t first;
  std::uint8_t span;
  std::uint8_t forms;
};

// Measured on Mac Excel 365: each character entered as a literal, then saved.
constexpr LiteralFormRun kLiteralForms[] = {
    {0x00A0, 39, 0xFF}, {0x00CC, 3, 0xFF},  {0x00D2, 10, 0xFF}, {0x00DE, 9, 0xFF},  {0x00EC, 3, 0xFF},
    {0x00F2, 10, 0xFF}, {0x00FE, 0, 0xFF},  {0x0100, 13, 0xFF}, {0x0128, 26, 0xFF}, {0x0149, 10, 0xFF},
    {0x0154, 1, 0xCC},  {0x0156, 1, 0xC0},  {0x0158, 0, 0xCC},  {0x0159, 0, 0xC0},  {0x0162, 19, 0xFF},
    {0x0179, 5, 0xFF},  {0x0192, 0, 0xFF},  {0x0301, 0, 0xFF},  {0x0370, 7, 0xFF},  {0x037A, 3, 0xFF},
    {0x037F, 0, 0xFF},  {0x0384, 6, 0xFF},  {0x038C, 0, 0xFF},  {0x038E, 19, 0xFF}, {0x03A3, 188, 0xFF},
    {0x05D0, 0, 0xFF},  {0x060B, 0, 0xFF},  {0x0915, 0, 0xFF},  {0x0E3F, 0, 0xFF},  {0x1100, 0, 0xEA},
    {0x1120, 0, 0xEA},  {0x1140, 0, 0xEA},  {0x1160, 0, 0xFF},  {0x1180, 0, 0xFF},  {0x11A0, 0, 0xFF},
    {0x11C0, 0, 0xFF},  {0x11E0, 0, 0xFF},  {0x2000, 20, 0xFF}, {0x2015, 0, 0xFC},  {0x2016, 1, 0xFF},
    {0x2018, 1, 0xCC},  {0x201A, 1, 0xFF},  {0x2020, 3, 0xFF},  {0x2025, 63, 0xFF}, {0x2066, 9, 0xFF},
    {0x20A0, 32, 0xFF}, {0x2100, 9, 0xFF},  {0x2110, 4, 0xFF},  {0x2116, 4, 0xFF},  {0x211B, 0, 0xCC},
    {0x211C, 1, 0xC0},  {0x211E, 13, 0xFF}, {0x212D, 1, 0xFF},  {0x2131, 1, 0xFF},  {0x2134, 16, 0xFF},
    {0x2148, 7, 0xFF},  {0x2190, 0, 0xFF},  {0x2192, 0, 0xFF},  {0x2198, 0, 0xFF},  {0x21A0, 0, 0xFF},
    {0x21A8, 0, 0xFF},  {0x21B0, 0, 0xFF},  {0x21B8, 0, 0xFF},  {0x21C0, 0, 0xFF},  {0x21C8, 0, 0xFF},
    {0x21D0, 0, 0xFF},  {0x21D8, 0, 0xFF},  {0x21E0, 0, 0xFF},  {0x21E8, 0, 0xFF},  {0x21F0, 0, 0xFF},
    {0x21F8, 0, 0xFF},  {0x2200, 0, 0xFF},  {0x2208, 0, 0xFF},  {0x2210, 0, 0xFF},  {0x2212, 0, 0xFF},
    {0x2218, 0, 0xFF},  {0x221A, 0, 0xFF},  {0x221E, 0, 0xFF},  {0x2220, 0, 0xFF},  {0x2228, 0, 0xFF},
    {0x2230, 0, 0xFF},  {0x2238, 0, 0xFF},  {0x2240, 0, 0xFF},  {0x2248, 0, 0xFF},  {0x2250, 0, 0xFF},
    {0x2258, 0, 0xFF},  {0x2260, 0, 0xFF},  {0x2268, 0, 0xFF},  {0x2270, 0, 0xFF},  {0x2278, 0, 0xFF},
    {0x2280, 0, 0xFF},  {0x2288, 0, 0xFF},  {0x2290, 0, 0xFF},  {0x2298, 0, 0xFF},  {0x22A0, 0, 0xFF},
    {0x22A8, 0, 0xFF},  {0x22B0, 0, 0xFF},  {0x22B8, 0, 0xFF},  {0x22C0, 0, 0xFF},  {0x22C8, 0, 0xFF},
    {0x22D0, 0, 0xFF},  {0x22D8, 0, 0xFF},  {0x22E0, 0, 0xFF},  {0x22E8, 0, 0xFF},  {0x22F0, 0, 0xFF},
    {0x22F8, 0, 0xFF},  {0x25A0, 0, 0xFF},  {0x2605, 0, 0xFF},  {0x266A, 0, 0xFF},  {0x3000, 0, 0xC0},
    {0x3001, 1, 0xE8},  {0x3003, 3, 0xEA},  {0x3008, 20, 0xEA}, {0x3020, 31, 0xEA}, {0x3042, 0, 0xEA},
    {0x3083, 0, 0xEA},  {0x3093, 0, 0xEA},  {0x3099, 0, 0xEA},  {0x30A2, 0, 0xEA},  {0x30F4, 0, 0xEA},
    {0x30FB, 1, 0xEA},  {0x3131, 0, 0xEA},  {0x3135, 0, 0xEA},  {0x3139, 0, 0xEA},  {0x313D, 0, 0xEA},
    {0x3141, 0, 0xEA},  {0x3145, 0, 0xEA},  {0x3149, 0, 0xEA},  {0x314D, 0, 0xEA},  {0x314F, 0, 0xE8},
    {0x3151, 0, 0xEA},  {0x3155, 0, 0xEA},  {0x3159, 0, 0xEA},  {0x315D, 0, 0xEA},  {0x3161, 0, 0xEA},
    {0x3165, 0, 0xEA},  {0x3169, 0, 0xEA},  {0x316D, 0, 0xEA},  {0x3171, 0, 0xEA},  {0x3175, 0, 0xEA},
    {0x3179, 0, 0xEA},  {0x317D, 0, 0xEA},  {0x3181, 0, 0xEA},  {0x3185, 0, 0xEA},  {0x3189, 0, 0xEA},
    {0x318D, 0, 0xEA},  {0x3231, 0, 0xEA},  {0x337F, 0, 0xEA},  {0x5143, 0, 0xEA},  {0x5186, 0, 0xEA},
    {0x5713, 0, 0xEA},  {0x5E74, 0, 0xEA},  {0x65E5, 0, 0xEA},  {0x6708, 0, 0xEA},  {0x6F22, 0, 0xEA},
    {0xAC00, 0, 0xEA},  {0xB144, 0, 0xE8},  {0xC6D0, 0, 0xEA},  {0xC6D4, 0, 0xE8},  {0xC77C, 0, 0xE8},
    {0xFDFC, 0, 0xFF},  {0xFF01, 0, 0xEA},  {0xFF05, 0, 0x40},  {0xFF06, 1, 0xEA},  {0xFF08, 1, 0xC0},
    {0xFF0B, 0, 0xC0},  {0xFF0D, 0, 0xC0},  {0xFF11, 9, 0xC0},  {0xFF1C, 2, 0xEA},  {0xFF21, 0, 0xEA},
    {0xFF23, 0, 0xEA},  {0xFF26, 0, 0xEA},  {0xFF29, 3, 0xEA},  {0xFF2F, 2, 0xEA},  {0xFF32, 0, 0xC8},
    {0xFF34, 4, 0xEA},  {0xFF3A, 0, 0xEA},  {0xFF3D, 0, 0xC0},  {0xFF3E, 0, 0xEA},  {0xFF40, 1, 0xEA},
    {0xFF43, 0, 0xEA},  {0xFF46, 0, 0xEA},  {0xFF49, 3, 0xEA},  {0xFF4F, 2, 0xEA},  {0xFF52, 0, 0xC8},
    {0xFF54, 0, 0xC0},  {0xFF55, 3, 0xEA},  {0xFF5A, 4, 0xEA},  {0xFF61, 62, 0xFF}, {0xFFE0, 4, 0xFF},
    {0xFFE5, 0, 0xFC},  {0xFFE6, 0, 0xFF},  {0xFFE8, 6, 0xFF},  {0xFFFD, 0, 0xFF},
};

unsigned LiteralColumn(ExcelLocale locale) {
  switch (locale) {
    case ExcelLocale::kJaJP:
      return 0U;
    case ExcelLocale::kZhCN:
    case ExcelLocale::kKoKR:
      return 1U;
    case ExcelLocale::kZhTW:
      return 2U;
    default:
      return 3U;
  }
}

// The blocks whose characters the ja-JP, zh_CN, ko_KR and zh_TW saves quote; they escape any other character. Ext-A
// (U+3400..U+4DBF) and U+4DC0 are escaped.
constexpr std::uint32_t kQuotedBlocks[][2] = {{0x1100, 0x115F}, {0x3000, 0x303F}, {0x3040, 0x30FF},
                                              {0x3130, 0x318F}, {0x3200, 0x33FF}, {0x4E00, 0x9FFF},
                                              {0xF900, 0xFAFF}, {0xAC00, 0xD7A3}, {0xFF01, 0xFF5E}};

// How a locale's save writes the bare non-ASCII literal `cp`: the measured form; for a character the locale narrows
// on entry, the previous form (ja-JP quotes, en-US escapes, others bare); else the ja-like locales quote it inside
// kQuotedBlocks and every locale escapes the rest, astral characters included.
LiteralForm LiteralFormOf(std::uint32_t cp, ExcelLocale locale) {
  LiteralForm form = LiteralForm::kUnmeasured;
  bool listed = false;
  if (cp <= 0xFFFFU) {
    const LiteralFormRun* run =
        std::upper_bound(std::begin(kLiteralForms), std::end(kLiteralForms), cp,
                         [](std::uint32_t value, const LiteralFormRun& entry) { return value < entry.first; });
    if (run != std::begin(kLiteralForms) && cp <= static_cast<std::uint32_t>((run - 1)->first) + (run - 1)->span) {
      listed = true;
      form = static_cast<LiteralForm>(((run - 1)->forms >> (2U * LiteralColumn(locale))) & 3U);
    }
  }
  // th-TH narrows ’ on entry, so its saved form is not measured there.
  if (locale == ExcelLocale::kThTH && cp == 0x2019U) {
    form = LiteralForm::kUnmeasured;
  }
  if (form != LiteralForm::kUnmeasured) {
    return form;
  }
  if (listed) {
    if (locale == ExcelLocale::kJaJP) {
      return LiteralForm::kQuoted;
    }
    return locale == ExcelLocale::kEnUS ? LiteralForm::kEscaped : LiteralForm::kBare;
  }
  if (LiteralColumn(locale) != 3U) {
    for (const auto& block : kQuotedBlocks) {
      if (cp >= block[0] && cp <= block[1]) {
        return LiteralForm::kQuoted;
      }
    }
  }
  return LiteralForm::kEscaped;
}

// The first id Excel gives a custom code, per locale.
std::uint32_t CustomBase(ExcelLocale locale) {
  if (EastAsian(locale)) {
    return 176U;
  }
  return locale == ExcelLocale::kThTH ? 187U : 164U;
}

std::string_view LoadedCode(const StylesTable& table, const NumFmtRecord& record) {
  return num_fmt_record_code(table, record).value_or(std::string_view{});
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

// Whether record `i` is rewritten: read from a file or a custom the API added, the first of its id, in a book no
// unrewritten part may name a format id of.
bool Rewritten(const StylesTable& table, const std::unordered_map<std::uint32_t, std::uint32_t>& first, bool keep_all,
               std::size_t i) {
  const NumFmtRecord& record = table.num_fmts[i];
  return !keep_all && (record.loaded || record.id >= kFirstCustomNumFmtId) && first.at(record.id) == i;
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

// The non-ASCII currency signs Excel's save escapes in a number section: ¢ £ ¥ ₩ € ₹ ＄ ￥. The ja-like locales quote
// ＄ as a full-width form instead.
bool CurrencySign(std::string_view character, ExcelLocale locale) {
  if (character == "\xEF\xBC\x84" && LiteralColumn(locale) != 3U) {
    return false;
  }
  return character == "\xC2\xA2" || character == "\xC2\xA3" || character == "\xC2\xA5" || character == "\xE2\x82\xA9" ||
         character == "\xE2\x82\xAC" || character == "\xE2\x82\xB9" || character == "\xEF\xBC\x84" ||
         character == "\xEF\xBF\xA5";
}

// Whether `character` is a bare literal the save quotes: non-ASCII, not a currency sign in a number section, and not
// a Thai letter, a date token under th-TH (the baht sign is not one).
bool QuotedLiteral(std::string_view character, bool date_time, ExcelLocale locale) {
  const bool thai = character.size() == 3U && character[0] == '\xE0' &&
                    (character[1] == '\xB8' || character[1] == '\xB9') && character != "\xE0\xB8\xBF";
  return character.size() > 1U && !thai && (date_time || !CurrencySign(character, locale));
}

// The length of the AM/PM token starting at `i`, or 0.
std::size_t AmPmTokenAt(std::string_view section, std::size_t i) {
  for (const std::string_view token :
       {std::string_view("上午/下午"), std::string_view("午前/午後"), std::string_view("오전/오후")}) {
    if (section.substr(i, token.size()) == token) {
      return token.size();
    }
  }
  return 0U;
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

// Whether a number section's character at `i`, a digit 1-9 right after a `0`, is a literal Excel's save escapes:
// measured in a section of bare characters holding no `.`, `/` or exponent.
bool EscapedDigit(std::string_view section, std::size_t i) {
  const char c = section[i];
  return c >= '1' && c <= '9' && i > 0U && section[i - 1U] == '0' &&
         section.find_first_of("./Ee[\"\\_*") == std::string_view::npos;
}

// `index` is the section's position in the code; the fourth is the text section.
void EscapeSection(std::string_view section, std::size_t index, ExcelLocale locale, std::string& out) {
  const bool date_time = num_fmt_section_is_date_time(section);
  const bool text = index == 3U;
  const std::vector<std::size_t> literal_commas = date_time || text || section.find(',') == std::string_view::npos
                                                      ? std::vector<std::size_t>()
                                                      : text_format::literal_comma_offsets(section);
  // The character at `at`, whole: one byte or a UTF-8 sequence.
  const auto character = [section](std::size_t at) {
    return at >= section.size() ? std::string_view{}
                                : section.substr(at, SequenceLength(static_cast<unsigned char>(section[at])));
  };
  for (std::size_t i = 0; i < section.size(); ++i) {
    const char c = section[i];
    const std::string_view whole = character(i);
    std::size_t bytes = 0;
    const LiteralForm form = QuotedLiteral(whole, date_time, locale)
                                 ? LiteralFormOf(decode_utf8_step(whole, 0U, &bytes), locale)
                                 : LiteralForm::kBare;
    if (c == '"' || c == '[') {
      const std::size_t close = section.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? section.size() : close + 1U;
      out.append(section.substr(i, end - i));
      i = end - 1U;
    } else if (c == '\\' || c == '_' || c == '*') {
      const std::string_view next = character(i + 1U);
      out.push_back(c);
      out.append(next);
      i += next.size();
    } else if (!date_time && GeneralAt(section, i)) {
      out.append(section.substr(i, 7U));
      i += 6U;
    } else if (const std::size_t token = AmPmTokenAt(section, i); token != 0U) {
      out.append(section.substr(i, token));
      i += token - 1U;
    } else if (form == LiteralForm::kQuoted) {
      out.push_back('"');
      out.append(whole);
      out.push_back('"');
      i += whole.size() - 1U;
    } else {
      const bool after_exponent = i > 0U && (section[i - 1U] == 'E' || section[i - 1U] == 'e');
      const bool sign = (c == '-' || c == '+') && !after_exponent;
      // th-TH keeps `t` bare in a number section.
      const bool letter = AsciiLetter(c) && c != 'E' && c != 'e' && !(c == 't' && locale == ExcelLocale::kThTH);
      const bool number_literal = !date_time && (letter || CurrencySign(whole, locale) || EscapedDigit(section, i));
      // `,` in a date or text section; `:` leading a date section or in a text section; `%` after General; `x` after
      // `!` in a date section (it-IT reads `x` as a date token).
      const bool separator =
          (c == ',' && (date_time || text)) ||
          (c == ':' && (text || (date_time && i == 0U && section.size() > 1U &&
                                 std::string_view("yYmMdDhHsS").find(section[1]) != std::string_view::npos)));
      const bool literal_comma = c == ',' && std::binary_search(literal_commas.begin(), literal_commas.end(), i);
      const bool after_general = c == '%' && !date_time && i >= 7U && GeneralAt(section, i - 7U);
      // Punctuation with no meaning in the section.
      const std::string_view no_meaning = date_time ? "&<=>^{|}" : text ? "&<^{" : "&'<=>]^`{|}:";
      const bool number_punct = no_meaning.find(c) != std::string_view::npos;
      const bool bang_x = c == 'x' && date_time && i > 0U && section[i - 1U] == '!' && locale != ExcelLocale::kItIT;
      // A `.` between seconds and a `0` is the decimal point of fractional seconds.
      const bool fraction = i > 0U && (section[i - 1U] == 's' || section[i - 1U] == 'S') && i + 1U < section.size() &&
                            section[i + 1U] == '0';
      if (sign || c == ' ' || c == '(' || c == ')' || c == '$' || c == '~' || c == '!' ||
          (c == '.' && date_time && !fraction) || number_literal || number_punct || separator || literal_comma ||
          after_general || bang_x || form == LiteralForm::kEscaped) {
        out.push_back('\\');
      }
      out.append(whole);
      i += whole.size() - 1U;
    }
  }
}

// `escaped` as a fold compares it: under ja-JP a non-ASCII character after `\` reads as that character quoted.
std::string FoldKey(std::string_view escaped, ExcelLocale locale) {
  std::string out;
  if (locale != ExcelLocale::kJaJP) {
    return out.assign(escaped);
  }
  out.reserve(escaped.size() + 8U);
  for (std::size_t i = 0; i < escaped.size(); ++i) {
    const char c = escaped[i];
    const auto lead = static_cast<unsigned char>(i + 1U < escaped.size() ? escaped[i + 1U] : '\0');
    if (c == '"' || c == '[') {
      const std::size_t close = escaped.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? escaped.size() : close + 1U;
      out.append(escaped.substr(i, end - i));
      i = end - 1U;
    } else if (c == '\\' && lead >= 0x80U) {
      const std::size_t size = SequenceLength(lead);
      out.push_back('"');
      out.append(escaped.substr(i + 1U, size));
      out.push_back('"');
      i += size;
    } else if (c == '\\' || c == '_' || c == '*') {
      out.append(escaped.substr(i, 2U));
      ++i;
    } else {
      out.push_back(c);
    }
  }
  return out;
}

// The built-in id of the locale whose code, as the locale renders it, a code equals once escaped; kNoFold when none
// does. ja-JP takes the highest such id among those it shows as their own code; other locales take the lowest.
std::uint32_t FoldTarget(std::string_view escaped, ExcelProfile profile) {
  const std::string key = FoldKey(escaped, profile.locale);
  const bool highest = profile.locale == ExcelLocale::kJaJP;
  for (std::uint16_t step = 0; step < kFirstCustomNumFmtId; ++step) {
    const auto id = static_cast<std::uint16_t>(highest ? kFirstCustomNumFmtId - 1U - step : step);
    const std::string_view localized = localized_builtin_num_fmt(id, profile);
    if (!localized.empty() && (!highest || shown_builtin_num_fmt_id(id, profile) == id) &&
        FoldKey(escape_num_fmt_literals(localized, profile.locale), profile.locale) == key) {
      return id;
    }
  }
  return kNoFold;
}

// The position in the locale's format list of the entry a dxf code equals once escaped; kNoFold when none does.
std::uint32_t DxfListPosition(std::string_view escaped, ExcelProfile profile) {
  const std::string key = FoldKey(escaped, profile.locale);
  std::uint32_t position = 0;
  for (const std::uint32_t id : DxfList(profile.locale)) {
    const std::string_view localized =
        id == kNoFold ? std::string_view() : localized_builtin_num_fmt(static_cast<std::uint16_t>(id), profile);
    if (!localized.empty() && FoldKey(escape_num_fmt_literals(localized, profile.locale), profile.locale) == key) {
      return position;
    }
    ++position;
  }
  return kNoFold;
}

}  // namespace

bool num_fmt_section_is_date_time(std::string_view section) {
  for (std::size_t i = 0; i < section.size(); ++i) {
    const char c = section[i];
    if (c == '"') {
      const std::size_t close = section.find('"', i + 1U);
      i = close == std::string_view::npos ? section.size() : close;
    } else if (c == '[') {
      const std::size_t close = section.find(']', i + 1U);
      i = close == std::string_view::npos ? section.size() : close;
    } else if (c == '\\' || c == '_' || c == '*') {
      ++i;
    } else if (GeneralAt(section, i)) {
      i += 6U;
    } else if (std::string_view("yYmMdDhHsSgG").find(c) != std::string_view::npos || section.substr(i, 3U) == "A/P" ||
               section.substr(i, 3U) == "aaa") {
      return true;
    } else if (c == 'e' && (i + 1U >= section.size() || (section[i + 1U] != '+' && section[i + 1U] != '-'))) {
      return true;
    }
  }
  return false;
}

std::string escape_num_fmt_literals(std::string_view code, ExcelLocale locale) {
  std::string out;
  out.reserve(code.size() + 8U);
  std::size_t start = 0;
  std::size_t index = 0;
  for (std::size_t i = 0; i <= code.size(); ++i) {
    if (i == code.size() && index == 3U && code.substr(start) == "General") {
      // A text section of General alone is dropped with its separator.
      out.pop_back();
    } else if (i == code.size() || code[i] == ';') {
      EscapeSection(code.substr(start, i - start), index++, locale, out);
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
    } else if ((code[i] == '\\' || code[i] == '_' || code[i] == '*') && i + 1U < code.size()) {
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

  // Fold a loaded record (an added one took its built-in id at entry); the records that stay customs keep their order.
  std::vector<std::size_t> custom_order;
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    const NumFmtRecord& record = table.num_fmts[i];
    if (!rewritten(i) || LocaleCode(table, record, profile)) {
      continue;
    }
    const std::uint32_t target =
        record.loaded ? FoldTarget(escape_num_fmt_literals(LoadedCode(table, record), profile.locale), profile)
                      : kNoFold;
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
    std::string code = escape_num_fmt_literals(LoadedCode(table, table.num_fmts[i]), profile.locale);
    std::uint32_t id = 0;
    if (const auto it = by_code.find(code); it != by_code.end()) {
      id = it->second;
    } else {
      id = next_free();
      by_code.emplace(code, id);
      renumbered_.emplace(id, std::move(code));
    }
    if (!table.num_fmts[i].loaded) {
      added_.insert(id);
    }
    if (id != table.num_fmts[i].id) {
      moved_.emplace(table.num_fmts[i].id, id);
    }
  }
  // A built-in id no record names is saved as the id Excel writes it as, following that id's own move.
  const std::size_t column = AliasColumn(profile.locale);
  for (const AliasRow& row : kAliasIds) {
    const std::uint8_t to = row.to[column];
    if (to == kKeep || first.count(row.id) != 0U) {
      continue;
    }
    const auto target = moved_.find(to);
    moved_.emplace(row.id, target == moved_.end() ? std::uint32_t{to} : target->second);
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
            Record{xf_num_fmt_id(dxf.num_fmt_id), escape_num_fmt_literals(dxf.num_fmt_code, profile.locale)};
        continue;
      }
    }
    if (!dxf.num_fmt_loaded) {
      continue;
    }
    std::string code = escape_num_fmt_literals(dxf.num_fmt_code, profile.locale);
    if (const std::uint32_t position = DxfListPosition(code, profile); position != kNoFold) {
      dxf_num_fmts_[d] = Record{static_cast<std::uint16_t>(position), std::move(code)};
      continue;
    }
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
    if (used.count(id) != 0U || added_.count(id) != 0U) {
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
  // Custom codes, escaped on their own ids: in load order when nothing is renumbered, else by id.
  for (std::size_t i = 0; i < table.num_fmts.size(); ++i) {
    if (!rewritten(i) && table.num_fmts[i].id >= kFirstCustomNumFmtId) {
      std::string code = escape_num_fmt_literals(LoadedCode(table, table.num_fmts[i]), profile.locale);
      if (keep_all_) {
        records_.push_back({table.num_fmts[i].id, std::move(code)});
      } else {
        customs.emplace(table.num_fmts[i].id, std::move(code));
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
  if (profile_.has_value() && dxf.num_fmt_id >= kFirstCustomNumFmtId) {
    return Record{dxf.num_fmt_id, escape_num_fmt_literals(dxf.num_fmt_code, profile_->locale)};
  }
  return Record{dxf.num_fmt_id, dxf.num_fmt_code};
}

std::uint16_t NumFmtSavePlan::xf_num_fmt_id(std::uint16_t id) const noexcept {
  const auto it = moved_.find(id);
  return it == moved_.end() ? id : static_cast<std::uint16_t>(it->second);
}

}  // namespace io
}  // namespace formulon
