// A note's rich text stores each run's start (in UTF-16 units) and font index
// as u16 fields. A run starting past 65535 refuses the save rather than being
// written at the wrapped position.

#include <cstddef>
#include <cstdint>
#include <string>
#include <vector>

#include "gtest/gtest.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/writer.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "styles.h"
#include "text_run.h"
#include "utils/error.h"
#include "workbook.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {

/// A note on A1 of sheet index 1 whose second run, in a bold font, starts at `start`.
Workbook BookWithSecondRunAt(std::size_t start) {
  Workbook wb = Workbook::create_empty();
  wb.add_sheet("A");
  wb.add_sheet("B");
  CellComment note(0U, 0U, "Author", std::string());
  TextRun first;
  first.text = std::string(start, 'a');
  TextRun second;
  second.text = "b";
  FontRecord bold;
  bold.name = "Calibri";
  bold.has_bold = true;
  bold.bold = true;
  second.font = bold;
  note.text = first.text + second.text;
  note.runs = {first, second};
  wb.sheet(1).mutable_comments().push_back(note);
  return wb;
}

TEST(XlsbCommentRunLimit, RunAtTheFieldMaximumIsWritten) {
  auto saved = write_xlsb_with_result(BookWithSecondRunAt(0xFFFFU));
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message();
  auto loaded = read_xlsb(ByteSpan{saved.value().bytes.data(), saved.value().bytes.size()});
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message();
  const std::vector<CellComment>& notes = loaded.value().workbook.sheet(1).comments();
  ASSERT_EQ(notes.size(), 1U);
  ASSERT_EQ(notes[0].runs.size(), 2U);
  EXPECT_EQ(notes[0].runs[0].text.size(), 0xFFFFU);
  EXPECT_EQ(notes[0].runs[1].text, "b");
}

TEST(XlsbCommentRunLimit, RunPastTheFieldRefuses) {
  auto saved = write_xlsb_with_result(BookWithSecondRunAt(0x10000U));
  ASSERT_FALSE(static_cast<bool>(saved));
  EXPECT_EQ(saved.error().code, FormulonErrorCode::kIoFeatureNotWritable);
  EXPECT_NE(saved.error().context().find("kind=comment_rich_text sheet_index=1"), std::string::npos)
      << saved.error().context();
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
