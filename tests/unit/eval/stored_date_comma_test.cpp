// A `,` in a stored date code draws a comma in every locale, as Excel's cells do.

#include <string>
#include <string_view>

#include "eval/eval_profile_scope.h"
#include "eval/text_format/number_format.h"
#include "gtest/gtest.h"

namespace formulon {
namespace text_format {
namespace {

std::string Render(ExcelLocale locale, std::string_view format, FormatDialect dialect) {
  const eval::ScopedEvalProfile scope(ExcelProfile{ExcelHost::kMac365, locale});
  std::string out;
  EXPECT_EQ(apply_format(45356.0, format, out, false, dialect), FormatStatus::kOk) << format;
  return out;
}

TEST(NumberFormatStoredDateComma, CommaDrawsItselfInEveryLocale) {
  for (const ExcelLocale locale : {ExcelLocale::kJaJP, ExcelLocale::kDeDE, ExcelLocale::kKoKR, ExcelLocale::kFrFR,
                                   ExcelLocale::kEnUS, ExcelLocale::kRuRU}) {
    SCOPED_TRACE(static_cast<int>(locale));
    EXPECT_EQ(Render(locale, "d,m", FormatDialect::kStored), "5,3");
    EXPECT_EQ(Render(locale, "dd,mm,yyyy", FormatDialect::kStored), "05,03,2024");
    EXPECT_EQ(Render(locale, "m,d,yy", FormatDialect::kStored), "3,5,24");
  }
}

}  // namespace
}  // namespace text_format
}  // namespace formulon
