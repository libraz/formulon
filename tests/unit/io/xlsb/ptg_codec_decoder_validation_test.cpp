// XLSB Ptg codec tests grouped by reference, function, scalar, and validation behavior.

#include <cstdio>
#include <cstring>
#include <optional>
#include <string>
#include <string_view>
#include <unordered_set>
#include <utility>
#include <vector>

#include "eval/function_registry.h"
#include "eval/tree_walker.h"
#include "field_read_message.h"
#include "gtest/gtest.h"
#include "io/future_functions.h"
#include "io/xlsb/ptg_reader.h"
#include "io/xlsb/ptg_writer.h"
#include "io/xlsb/record_writer.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/func_id_table.h"
#include "parser/parser.h"
#include "ptg_codec_test_helpers.h"
#include "utils/arena.h"

namespace formulon {
namespace io {
namespace xlsb {
namespace {
using namespace ptg_codec_test_support;
TEST(XlsbPtgCodec, DecoderRejectsTruncatedStream) {
  // PtgInt (0x1E) needs a 2-byte operand; supply only the tag.
  Arena arena;
  const std::vector<std::uint8_t> bytes = {0x1E};
  ByteSpan span{bytes.data(), bytes.size()};
  auto decoded = decode_ptgs(span, ByteSpan{}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
}
TEST(XlsbPtgCodec, AShortPtgAreaGivesItsFirstCutFieldsError) {
  // PtgArea B3:D9 (both corners relative): rwFirst, rwLast, colFirst, colLast.
  const std::vector<std::uint8_t> full = {0x25, 2, 0, 0, 0, 8, 0, 0, 0, 1, 0xC0, 3, 0xC0};
  {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{full.data(), full.size()}, ByteSpan{}, arena, {}, {}, {}, {});
    ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message();
    EXPECT_EQ(parser::format_formula(*decoded.value()), "B3:D9");
  }
  for (std::size_t body = 0; body < 12U; ++body) {
    SCOPED_TRACE(body);
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{full.data(), body + 1U}, ByteSpan{}, arena, {}, {}, {}, {});
    ASSERT_FALSE(static_cast<bool>(decoded));
    EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
    EXPECT_EQ(decoded.error().message(), CutFieldMessage({4, 4, 2, 2}, body));
  }
}
TEST(XlsbPtgCodec, DecoderRejectsUnknownPtg) {
  // 0x18 (PtgElfLel) is marked Unsupported in the dispatch table.
  Arena arena;
  const std::vector<std::uint8_t> bytes = {0x18, 0x00};
  ByteSpan span{bytes.data(), bytes.size()};
  auto decoded = decode_ptgs(span, ByteSpan{}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbUnsupportedPtg);
}
TEST(XlsbPtgCodec, PtgArrayDecodesRowsBeforeColsFromRawWireBytes) {
  // Raw-byte decode of a genuinely non-square (1 row x 3 cols) array
  // constant, independent of the encoder. `PtgExtraArray`
  // ([MS-XLSB] 2.5.97.41) is documented as `DRw` (row count) followed
  // by `DCol` (col count), each a plain u32 -- not a class-marked or
  // otherwise reordered pair, and the elements follow row-outer /
  // col-inner. A square real-Excel fixture cannot settle either point on
  // its own, so this test pins them from the wire bytes. If the reader
  // swapped the two u32 fields, this byte layout (rows=1, cols=3) would
  // either be rejected (3 rows needs 3x as many trailing elements) or,
  // for a same-total-count swap, transpose to `{1;2;3}`.
  const std::vector<std::uint8_t> rgce = {
      0x60,                                                  // PtgArray (array-class)
      0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,  // 14-byte placeholder
      0x00, 0x00, 0x00, 0x00, 0x00,
  };
  std::vector<std::uint8_t> rgcb;
  emit_u32(rgcb, 1U);  // DRw: rows = 1
  emit_u32(rgcb, 3U);  // DCol: cols = 3
  for (const double v : {1.0, 2.0, 3.0}) {
    rgcb.push_back(0x00);  // SerAr numeric tag
    std::uint8_t bytes[8];
    std::memcpy(bytes, &v, sizeof(v));
    rgcb.insert(rgcb.end(), bytes, bytes + 8);
  }
  Arena arena;
  auto decoded =
      decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, ByteSpan{rgcb.data(), rgcb.size()}, arena, {}, {}, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  EXPECT_EQ(parser::format_formula(*decoded.value()), "{1,2,3}");
}
TEST(XlsbPtgCodec, PtgArrayPastTheElementCeilingIsAResourceLimit) {
  const std::vector<std::uint8_t> rgce = {
      0x60,                                                  // PtgArray (array-class)
      0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,  // 14-byte placeholder
      0x00, 0x00, 0x00, 0x00, 0x00,
  };
  std::vector<std::uint8_t> rgcb;
  emit_u32(rgcb, 256U);
  emit_u32(rgcb, 257U);
  Arena arena;
  auto decoded =
      decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, ByteSpan{rgcb.data(), rgcb.size()}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kSecurityResourceLimit);
  EXPECT_EQ(decoded.error().context(), "part=array_elements requested=65792 limit=65536 context=xlsb_ptg_reader");
}
TEST(XlsbPtgCodec, PtgArrayElementsMatchExcelBytes) {
  struct Case {
    const char* formula;
    std::vector<std::uint8_t> rgce_head;  // opcode + the 10 bytes Excel sets
    std::vector<std::uint8_t> rgcb;
  };
  const Case cases[] = {
      {"{\"a\",\"b\";\"c\",\"d\"}",
       {0x40, 0x01, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00},
       {0x02, 0x00, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x01, 0x01, 0x00, 0x61, 0x00, 0x01,
        0x01, 0x00, 0x62, 0x00, 0x01, 0x01, 0x00, 0x63, 0x00, 0x01, 0x01, 0x00, 0x64, 0x00}},
      {"{TRUE;FALSE}",
       {0x40, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00},
       {0x02, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x02, 0x01, 0x02, 0x00}},
      {"{1;#N/A;\"z\"}",
       {0x40, 0x00, 0x00, 0x02, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00},
       {0x03, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00, 0x00,
        0x00, 0xF0, 0x3F, 0x04, 0x2A, 0x00, 0x00, 0x00, 0x01, 0x01, 0x00, 0x7A, 0x00}},
  };
  for (const Case& c : cases) {
    const EncodedFormula encoded = EncodeOnSheet1(c.formula, PtgRootClass::kValue);
    ASSERT_EQ(encoded.rgce.size(), 15U) << c.formula;
    EXPECT_EQ(std::vector<std::uint8_t>(encoded.rgce.begin(), encoded.rgce.begin() + 11), c.rgce_head) << c.formula;
    EXPECT_EQ(encoded.rgcb, c.rgcb) << c.formula;
    EXPECT_EQ(RoundTrip(c.formula), c.formula);
  }
}
TEST(XlsbPtgCodec, PtgRefRowAtGridBoundIsRecordCorrupt) {
  // PtgRef (0x24) with row == Sheet::kMaxRows, one past the last valid
  // row (1048575). A crafted/corrupt row must be rejected at the Ref
  // node construction site rather than silently wrapping in a later
  // A1-text re-parse (`format_a1` would otherwise print `A1048577`).
  const std::vector<std::uint8_t> rgce = {
      0x24,                    // PtgRef
      0x00, 0x00, 0x10, 0x00,  // row = 1048576 (u32 LE) == Sheet::kMaxRows
      0x00, 0x00,              // col = 0, absolute
  };
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordCorrupt);
}
TEST(XlsbPtgCodec, PtgAreaReversedCornersDecodesInOrder) {
  // PtgArea (0x25) with row1 > row2: both corners are in-domain, so the area decodes top-left corner first, or as
  // stored when the caller keeps the stored order.
  const std::vector<std::uint8_t> rgce = {
      0x25,                    // PtgArea
      0x05, 0x00, 0x00, 0x00,  // row1 = 5
      0x01, 0x00, 0x00, 0x00,  // row2 = 1 (< row1)
      0x00, 0x00,              // col1 = 0, absolute
      0x00, 0x00,              // col2 = 0, absolute
  };
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  EXPECT_EQ(parser::format_formula(*decoded.value()), "$A$2:$A$6");
  auto kept = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, {}, {}, -1, std::nullopt, nullptr,
                          nullptr, nullptr, nullptr, /*keep_area_order=*/true);
  ASSERT_TRUE(static_cast<bool>(kept)) << (kept ? "" : kept.error().message());
  EXPECT_EQ(parser::format_formula(*kept.value()), "$A$6:$A$2");
}
TEST(XlsbPtgCodec, ReferenceTokenErrorsNameTheirToken) {
  const std::vector<std::string> sheets = {"Sheet1"};
  // ixti 0: Sheet1; 1: a sheet book 1 cannot bind; 2 lies past the table.
  const std::vector<XlsbSheetRange> ranges = {XlsbSheetRange{0, 0, 0U}, XlsbSheetRange{-1, 0, 1U}};
  const XlsbExternalBooks books = {XlsbExternalBook{{"Data", "Other"}, {}}};
  const auto decode = [&](const std::vector<std::uint8_t>& rgce, std::optional<PtgBaseCell> base) {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, sheets, {}, ranges, books, -1, base);
    return decoded ? std::make_pair(FormulonErrorCode::kOk, std::string())
                   : std::make_pair(decoded.error().code, decoded.error().message());
  };
  const auto corrupt = [](const char* message) {
    return std::make_pair(FormulonErrorCode::kIoXlsbRecordCorrupt, std::string(message));
  };
  const auto refused = [](FormulonErrorCode code, const char* message) {
    return std::make_pair(code, std::string(message));
  };
  const PtgBaseCell origin{0U, 0U};
  // Absolute row 1048576, one past the grid; reversed absolute rows 5 and 1, which decode in order.
  const std::vector<std::uint8_t> ref = {0x24, 0x00, 0x00, 0x10, 0x00, 0x00, 0x00};
  const std::vector<std::uint8_t> ref_n = {0x2C, 0x00, 0x00, 0x10, 0x00, 0x00, 0x00};
  const std::vector<std::uint8_t> area = {0x25, 5, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0};
  const std::vector<std::uint8_t> area_n = {0x2D, 5, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0};
  EXPECT_EQ(decode(ref, std::nullopt), corrupt("xlsb PtgRef coordinate out of range"));
  EXPECT_EQ(decode(ref_n, origin), corrupt("xlsb RefN coordinate out of range"));
  EXPECT_EQ(decode(area, std::nullopt).first, FormulonErrorCode::kOk);
  EXPECT_EQ(decode(area_n, origin).first, FormulonErrorCode::kOk);
  EXPECT_EQ(decode(area_n, std::nullopt).first, FormulonErrorCode::kIoXlsbUnsupportedPtg);
  EXPECT_EQ(decode({0x3A, 0, 0, 0x00, 0x00, 0x10, 0x00, 0x00, 0x00}, origin),
            corrupt("xlsb PtgRef3d coordinate out of range"));
  EXPECT_EQ(decode({0x3B, 0, 0, 5, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0}, origin).first, FormulonErrorCode::kOk);
  EXPECT_EQ(decode({0x3A, 2, 0, 0, 0, 0, 0, 0x00, 0xC0}, std::nullopt),
            refused(FormulonErrorCode::kIoXlsbCorrupt, "xlsb PtgRef3d: ixti 2 names no sheet"));
  EXPECT_EQ(decode({0x3B, 2, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0xC0, 0x01, 0xC0}, std::nullopt),
            refused(FormulonErrorCode::kIoXlsbCorrupt, "xlsb PtgArea3d: ixti 2 names no sheet"));
  EXPECT_EQ(decode({0x3A, 1, 0, 0, 0, 0, 0, 0x00, 0xC0}, std::nullopt),
            refused(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                    "PtgRef3d qualifies a sheet of an external workbook this reader cannot bind"));
  EXPECT_EQ(decode({0x3B, 1, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0xC0, 0x01, 0xC0}, std::nullopt),
            refused(FormulonErrorCode::kIoXlsbUnsupportedPtg,
                    "PtgArea3d qualifies a sheet of an external workbook this reader cannot bind"));
}
TEST(XlsbPtgCodec, PtgRefErrWithSentinelCoordinatesStillDecodesAsRef) {
  // PtgRefErr (0x2A) carries a `#REF!`-form single-cell reference; real
  // Excel files encode the dead payload with the maximum sentinel
  // row/col. Because this Ptg kind never materializes a `Reference`
  // (only `ErrorCode::Ref`), the domain check at Ref/Area construction
  // sites must not reject it.
  const std::vector<std::uint8_t> rgce = {
      0x2A,                    // PtgRefErr
      0xFF, 0xFF, 0xFF, 0xFF,  // sentinel row payload (discarded)
      0xFF, 0xFF,              // sentinel col payload (discarded)
  };
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  EXPECT_EQ(parser::format_formula(*decoded.value()), "#REF!");
}
TEST(XlsbPtgCodec, ErrorReferenceFormsConsumeTheirPayloads) {
  // PtgAreaErr (0x2B): two locs. PtgRefErr3d (0x3C) / PtgAreaErr3d (0x3D):
  // an ixti, then one or two locs. Each is followed by PtgInt(1) and PtgAdd,
  // so a payload consumed short or long misreads the rest of the stream.
  const std::vector<std::vector<std::uint8_t>> streams = {
      {0x2B, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0x1E, 1, 0, 0x03},
      {0x3C, 0, 0, 0, 0, 0, 0, 0, 0, 0x1E, 1, 0, 0x03},
      {0x3D, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1, 0, 0x1E, 1, 0, 0x03},
  };
  // ixti 0 is a book-scope entry, whose error forms read as a bare #REF!.
  const std::vector<XlsbSheetRange> ranges = {XlsbSheetRange{-2, -2, 0U}};
  for (const std::vector<std::uint8_t>& rgce : streams) {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, {}, {}, ranges, {});
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), "#REF!+1");
  }
  // One byte short of the second loc.
  const std::vector<std::uint8_t> truncated = {0x2B, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 1};
  Arena arena;
  auto decoded = decode_ptgs(ByteSpan{truncated.data(), truncated.size()}, {}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
}
TEST(XlsbPtgCodec, ErrorReferenceFormsKeepTheSheetTheirXtiNames) {
  const std::vector<std::string> sheets = {"Sheet1", "Sheet3"};
  // ixti 0: deleted sheet; 1: Sheet3; 2: an external book; 3: book scope.
  const std::vector<XlsbSheetRange> ranges = {XlsbSheetRange{-1, -1, 0U}, XlsbSheetRange{1, 1, 0U},
                                              XlsbSheetRange{0, 0, 1U}, XlsbSheetRange{-2, -2, 0U}};
  const auto decode = [&](const std::vector<std::uint8_t>& rgce) -> std::string {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, sheets, {}, ranges, {});
    EXPECT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    return decoded ? parser::format_formula(*decoded.value()) : std::string();
  };
  // PtgRef3d / PtgArea3d through the deleted-sheet XTI keep their address.
  EXPECT_EQ(decode({0x3A, 0, 0, 0, 0, 0, 0, 0x00, 0xC0}), "#REF!A1");
  EXPECT_EQ(decode({0x3A, 0, 0, 0, 0, 0, 0, 0x00, 0x00}), "#REF!$A$1");
  EXPECT_EQ(decode({0x3B, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0x00, 0x01, 0x00}), "#REF!$A$1:$B$2");
  EXPECT_EQ(decode({0x3B, 0, 0, 0, 0, 0, 0, 0xFF, 0xFF, 0x0F, 0, 0x00, 0x40, 0x00, 0x40}), "#REF!A:A");
  EXPECT_EQ(decode({0x3B, 0, 0, 0, 0, 0, 0, 2, 0, 0, 0, 0x00, 0x00, 0xFF, 0x3F}), "#REF!$1:$3");
  // PtgRefErr3d: the sheet, the deleted sheet, or bare.
  EXPECT_EQ(decode({0x3C, 1, 0, 0, 0, 0, 0, 0, 0}), "Sheet3!#REF!");
  EXPECT_EQ(decode({0x3C, 0, 0, 0, 0, 0, 0, 0, 0}), "#REF!#REF!");
  EXPECT_EQ(decode({0x3C, 2, 0, 0, 0, 0, 0, 0, 0}), "#REF!");
  EXPECT_EQ(decode({0x3C, 3, 0, 0, 0, 0, 0, 0, 0}), "#REF!");
  EXPECT_EQ(decode({0x3D, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0}), "#REF!#REF!");
}
TEST(XlsbPtgCodec, AnIxtiNamingNoSheetIsRefusedRatherThanReadAsALocalReference) {
  const std::vector<std::string> sheets = {"Sheet1", "Sheet3"};
  // ixti 0: Sheet3; 1: a sheet index past the workbook's sheets; 2: book scope. ixti 3 lies past the table.
  const std::vector<XlsbSheetRange> ranges = {XlsbSheetRange{1, 1, 0U}, XlsbSheetRange{5, 5, 0U},
                                              XlsbSheetRange{-2, -2, 0U}};
  const auto decode = [&](const std::vector<std::uint8_t>& rgce, const std::vector<XlsbSheetRange>& table) {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, sheets, {}, table, {});
    return decoded ? std::make_pair(FormulonErrorCode::kOk, parser::format_formula(*decoded.value()))
                   : std::make_pair(decoded.error().code, std::string());
  };
  const auto refused = std::make_pair(FormulonErrorCode::kIoXlsbCorrupt, std::string());
  EXPECT_EQ(decode({0x3A, 0, 0, 0, 0, 0, 0, 0x00, 0xC0}, ranges),
            std::make_pair(FormulonErrorCode::kOk, std::string("Sheet3!A1")));
  for (const std::uint8_t ixti : {std::uint8_t{1}, std::uint8_t{3}}) {
    EXPECT_EQ(decode({0x3A, ixti, 0, 0, 0, 0, 0, 0x00, 0xC0}, ranges), refused) << int{ixti};
    EXPECT_EQ(decode({0x3B, ixti, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0xC0, 0x01, 0xC0}, ranges), refused) << int{ixti};
    EXPECT_EQ(decode({0x3C, ixti, 0, 0, 0, 0, 0, 0, 0}, ranges), refused) << int{ixti};
    EXPECT_EQ(decode({0x3D, ixti, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0, 0, 1, 0}, ranges), refused) << int{ixti};
  }
  // The book-scope entry keeps its bare #REF! error form.
  EXPECT_EQ(decode({0x3C, 2, 0, 0, 0, 0, 0, 0, 0}, ranges),
            std::make_pair(FormulonErrorCode::kOk, std::string("#REF!")));
  // With no ExternSheet table the ixti is a sheet index, and one past the sheets is refused too.
  EXPECT_EQ(decode({0x3A, 2, 0, 0, 0, 0, 0, 0x00, 0xC0}, {}), refused);
  // A reference through a book-scope entry or a range with a broken end binds to no sheet, not the formula's own.
  const std::vector<XlsbSheetRange> broken = {XlsbSheetRange{-2, -2, 0U}, XlsbSheetRange{1, -1, 0U},
                                              XlsbSheetRange{0, 7, 0U}};
  for (const std::uint8_t ixti : {std::uint8_t{0}, std::uint8_t{1}, std::uint8_t{2}}) {
    EXPECT_EQ(decode({0x3A, ixti, 0, 0, 0, 0, 0, 0x00, 0xC0}, broken), refused) << int{ixti};
    EXPECT_EQ(decode({0x3B, ixti, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0xC0, 0x01, 0xC0}, broken), refused) << int{ixti};
  }
}
TEST(XlsbPtgCodec, ADeletedSheetOfAnExternalBookDecodesToABareRefError) {
  const std::vector<std::string> sheets = {"Sheet1"};
  const XlsbExternalBooks books = {XlsbExternalBook{{"Data", "Other"}, {}}};
  // ixti 0: book 1 deleted sheet; 1: book 1 with itabLast 0; 2: an unknown book.
  const std::vector<XlsbSheetRange> ranges = {XlsbSheetRange{-1, -1, 1U}, XlsbSheetRange{-1, 0, 1U},
                                              XlsbSheetRange{-1, -1, 2U}};
  const auto decode = [&](const std::vector<std::uint8_t>& rgce) {
    Arena arena;
    auto decoded = decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, {}, arena, sheets, {}, ranges, books);
    if (!decoded) {
      return std::make_pair(decoded.error().code, std::string());
    }
    EXPECT_EQ(decoded.value()->kind(), parser::NodeKind::ErrorLiteral);
    return std::make_pair(FormulonErrorCode::kOk, parser::format_formula(*decoded.value()));
  };
  const auto ok = std::make_pair(FormulonErrorCode::kOk, std::string("#REF!"));
  // PtgRef3d / PtgArea3d / PtgRefErr3d / PtgAreaErr3d through the book's deleted-sheet XTI.
  EXPECT_EQ(decode({0x3A, 0, 0, 0, 0, 0, 0, 0x00, 0xC0}), ok);
  EXPECT_EQ(decode({0x3A, 0, 0, 0, 0, 0, 0, 0x00, 0x00}), ok);
  EXPECT_EQ(decode({0x3B, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0x00, 0x01, 0x00}), ok);
  EXPECT_EQ(decode({0x3B, 0, 0, 0, 0, 0, 0, 0xFF, 0xFF, 0x0F, 0, 0x00, 0x40, 0x00, 0x40}), ok);
  EXPECT_EQ(decode({0x3C, 0, 0, 0, 0, 0, 0, 0x00, 0xC0}), ok);
  EXPECT_EQ(decode({0x3D, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0xC0, 0x01, 0xC0}), ok);
  // Any other negative pair and an unknown book stay undecodable.
  for (const std::uint8_t ixti : {std::uint8_t{1}, std::uint8_t{2}}) {
    EXPECT_EQ(decode({0x3A, ixti, 0, 0, 0, 0, 0, 0x00, 0xC0}).first, FormulonErrorCode::kIoXlsbUnsupportedPtg)
        << int{ixti};
    EXPECT_EQ(decode({0x3B, ixti, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0x00, 0x00, 0x01, 0x00}).first,
              FormulonErrorCode::kIoXlsbUnsupportedPtg)
        << int{ixti};
  }
}
TEST(XlsbPtgCodec, DecoderKeepsParenTokenInTheText) {
  // PtgInt(1), PtgInt(2), PtgAdd, PtgParen: the written parentheses Excel
  // shows, which leave the value stack unchanged.
  const std::vector<std::uint8_t> rgce = {0x1E, 0x01, 0x00, 0x1E, 0x02, 0x00, 0x03, 0x15};
  Arena arena;
  ByteSpan main{rgce.data(), rgce.size()};
  ByteSpan extra{nullptr, 0};
  auto decoded = decode_ptgs(main, extra, arena, {}, {}, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded));
  EXPECT_EQ(parser::format_formula(*decoded.value()), "(1+2)");
}
TEST(XlsbPtgCodec, DecoderConsumesMemoryCachePtgsWithoutChangingExpression) {
  // Each memory marker precedes an ordinary PtgInt(1) expression. PtgMemArea
  // additionally has a zero-range PtgExtraMem cache in RgbExtra.
  const std::vector<std::uint8_t> mem_area = {0x26, 0, 0, 0, 0, 3, 0, 0x1E, 1, 0};
  const std::vector<std::uint8_t> mem_err = {0x27, 0x17, 0, 0, 0, 3, 0, 0x1E, 1, 0};
  const std::vector<std::uint8_t> mem_no_mem = {0x28, 0, 0, 0, 0, 3, 0, 0x1E, 1, 0};
  const std::vector<std::uint8_t> mem_func = {0x29, 3, 0, 0x1E, 1, 0};
  const std::vector<std::uint8_t> extra_mem = {0, 0, 0, 0};

  const auto expect_expression = [&extra_mem](const std::vector<std::uint8_t>& rgce, bool has_extra_mem) {
    Arena arena;
    ByteSpan main{rgce.data(), rgce.size()};
    ByteSpan extra = has_extra_mem ? ByteSpan{extra_mem.data(), extra_mem.size()} : ByteSpan{};
    auto decoded = decode_ptgs(main, extra, arena, {}, {}, {}, {});
    ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
    EXPECT_EQ(parser::format_formula(*decoded.value()), "1");
  };
  expect_expression(mem_area, true);
  expect_expression(mem_err, false);
  expect_expression(mem_no_mem, false);
  expect_expression(mem_func, false);
}
TEST(XlsbPtgCodec, DecoderRejectsTruncatedMemAreaExtraCache) {
  const std::vector<std::uint8_t> rgce = {0x26, 0, 0, 0, 0, 3, 0, 0x1E, 1, 0};
  // PtgExtraMem declares one 16-byte range but supplies none.
  const std::vector<std::uint8_t> extra = {1, 0, 0, 0};
  Arena arena;
  auto decoded =
      decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, ByteSpan{extra.data(), extra.size()}, arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbRecordTruncated);
}
TEST(XlsbPtgCodec, DecoderRejectsAstDeeperThanSharedLimit) {
  Arena enc_arena;
  parser::AstNode* root = parser::make_literal(enc_arena, Value::number(1));
  for (std::uint32_t depth = 1; depth <= parser::kMaxFormulaAstDepth; ++depth) {
    root = parser::make_unary_op(enc_arena, parser::UnaryOp::Plus, root);
  }
  ASSERT_NE(root, nullptr);
  auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host);
  ASSERT_TRUE(static_cast<bool>(encoded));

  Arena dec_arena;
  ByteSpan rgce{encoded.value().rgce.data(), encoded.value().rgce.size()};
  ByteSpan rgcb{encoded.value().rgcb.data(), encoded.value().rgcb.size()};
  auto decoded = decode_ptgs(rgce, rgcb, dec_arena, {}, {}, {}, {});
  ASSERT_FALSE(static_cast<bool>(decoded));
  EXPECT_EQ(decoded.error().code, FormulonErrorCode::kIoXlsbCorrupt);
}
TEST(XlsbPtgCodec, EncoderUsesExcelClassesForReferenceArgumentsAndFunctionResults) {
  Arena arena;
  parser::Parser p("SUM(A1:A2,1)", arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  ASSERT_TRUE(p.errors().empty());
  auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host);
  ASSERT_TRUE(static_cast<bool>(encoded)) << (encoded ? "" : encoded.error().message());

  // Real Excel writes the range argument as reference-class PtgArea (0x25)
  // and the SUM result as value-class PtgFuncVar (0x42). Array-class 0x65
  // and reference-class 0x22 respectively make Excel repair the worksheet.
  ASSERT_GE(encoded.value().rgce.size(), 4U);
  EXPECT_EQ(encoded.value().rgce.front(), 0x25U);
  EXPECT_EQ(encoded.value().rgce[encoded.value().rgce.size() - 4U], 0x42U);
}
TEST(XlsbPtgCodec, EncoderRejectsUnregisteredDefinedName) {
  // A `NameRef` only lowers to `PtgName` when the caller's `name_table`
  // (built from `collect_ptg_names` across the whole workbook) already
  // carries an `ilbl` for it; an empty table means "not registered".
  Arena arena;
  parser::Parser p("MyName", arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  auto encoded = encode_ptgs(*root, {}, {}, {}, PtgRootClass::kValue, default_excel_profile().host);
  ASSERT_FALSE(static_cast<bool>(encoded));
  EXPECT_EQ(encoded.error().code, FormulonErrorCode::kIoXlsbUnsupportedPtg);
}
TEST(XlsbPtgCodec, EncoderLowersRegisteredDefinedName) {
  Arena arena;
  parser::Parser p("MyName", arena);
  parser::AstNode* root = p.parse();
  ASSERT_NE(root, nullptr);
  const NameTable names = {{"MyName", 1U}};
  auto encoded = encode_ptgs(*root, {}, {}, names, PtgRootClass::kValue, default_excel_profile().host);
  ASSERT_TRUE(static_cast<bool>(encoded)) << (encoded ? "" : encoded.error().message());

  Arena dec_arena;
  ByteSpan rgce{encoded.value().rgce.data(), encoded.value().rgce.size()};
  const std::vector<XlsbName> name_table = {{-1, "MyName", false}};
  auto decoded = decode_ptgs(rgce, ByteSpan{}, dec_arena, {}, name_table, {}, {});
  ASSERT_TRUE(static_cast<bool>(decoded)) << (decoded ? "" : decoded.error().message());
  EXPECT_EQ(parser::format_formula(*decoded.value()), "MyName");
}

TEST(XlsbPtgCodec, FutureFunctionNameAfterTheFirstTokenIsTheCallee) {
  // Excel's own rgce: the `_xlfn.` name follows the call's first emitted token when a union argument is written
  // as a PtgMemErr span (inside that span when the union is the first argument), and comes first otherwise.
  const auto hex = [](std::string_view text) {
    std::vector<std::uint8_t> out;
    for (std::size_t i = 0; i + 1 < text.size(); i += 2) {
      out.push_back(static_cast<std::uint8_t>(std::stoul(std::string(text.substr(i, 2)), nullptr, 16)));
    }
    return out;
  };
  const std::vector<XlsbName> names = {XlsbName{-1, "_xlfn.ANCHORARRAY", true}, XlsbName{-1, "_xlfn.F.DIST.RT", true},
                                       XlsbName{-1, "_xlfn.SINGLE", true}, XlsbName{-1, "_xlfn.TAKE", true},
                                       XlsbName{-1, "_xlfn.F.DIST.RT", true}};
  struct Case {
    std::string rgce;
    std::string rgcb;
    std::string formula;
  };
  // The union areas H1:H2 and A1:A2, then PtgUnion and PtgParen.
  const std::string u = "25000000000100000007c007c025000000000100000000c000c01015";
  const Case cases[] = {
      {"1e01002305000000470f0000001b00" + u + "1e01004204ff00", "", "_xlfn.F.DIST.RT(1,(H1:H2,A1:A2),1)"},
      {"470f00000020002302000000" + u + "1e01001e01004204ff00", "", "_xlfn.F.DIST.RT((H1:H2,A1:A2),1,1)"},
      {"1e010023020000001e0100470f0000001b00" + u + "4204ff00", "", "_xlfn.F.DIST.RT(1,1,(H1:H2,A1:A2))"},
      // The PtgMemArea's range cache is left empty here.
      {"230400000026501998701b00" + u + "1e01004203ff00", "00000000", "_xlfn.TAKE((H1:H2,A1:A2),1)"},
      {"23020000001e01001e02001e03004204ff00", "", "_xlfn.F.DIST.RT(1,2,3)"},
  };
  for (const Case& c : cases) {
    const std::vector<std::uint8_t> rgce = hex(c.rgce);
    const std::vector<std::uint8_t> rgcb = hex(c.rgcb);
    Arena arena;
    auto decoded =
        decode_ptgs(ByteSpan{rgce.data(), rgce.size()}, ByteSpan{rgcb.data(), rgcb.size()}, arena, {}, names, {}, {});
    ASSERT_TRUE(static_cast<bool>(decoded)) << c.formula << " | " << decoded.error().message();
    EXPECT_EQ(parser::format_formula(*decoded.value()), c.formula);
  }
}

}  // namespace
}  // namespace xlsb
}  // namespace io
}  // namespace formulon
