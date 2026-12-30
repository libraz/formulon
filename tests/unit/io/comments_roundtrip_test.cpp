//
// Round-trip tests for `xl/comments<N>.xml`. Builds a `CellComment`
// list, runs it through the writer, parses it back via the reader, and
// asserts the output matches the input.

#include <cstdint>
#include <string>
#include <vector>

#include "c_api/formulon_c.h"
#include "gtest/gtest.h"
#include "io/comments_reader.h"
#include "io/comments_writer.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "io/vml_anchor_edit.h"
#include "sheet.h"
#include "sheet_metadata.h"
#include "support/ooxml_package_fixture.h"
#include "support/roundtrip_symmetry.h"
#include "workbook.h"

#ifndef FORMULON_FIXTURES_DIR
#error "FORMULON_FIXTURES_DIR must be defined by the build"
#endif

namespace formulon {
namespace io {
namespace {

std::vector<std::uint8_t> AsBytes(const std::string& s) {
  return std::vector<std::uint8_t>(s.begin(), s.end());
}

std::string NoteShape(std::uint32_t row, std::uint32_t col, const char* style) {
  return std::string("<v:shape id=\"s\" style=\"") + style +
         "\"><x:ClientData ObjectType=\"Note\"><x:Anchor>1, 15, 0, 2, 3, 15, 4, 4</x:Anchor><x:Row>" +
         std::to_string(row) + "</x:Row><x:Column>" + std::to_string(col) + "</x:Column></x:ClientData></v:shape>";
}

TEST(CommentsRoundTrip, VmlNoteShapesMatchTheirCommentsOnce) {
  std::vector<CellComment> comments(3);
  comments[0].row = 0;
  comments[0].col = 0;
  comments[1].row = 4;
  comments[1].col = 2;
  comments[2].row = 4;
  comments[2].col = 2;  // a second comment at a cell keeps no shape
  const std::string vml = "<xml>" + NoteShape(4, 2, "visibility:visible") + NoteShape(0, 0, "visibility:hidden") +
                          "<v:shape id=\"c\"><x:ClientData ObjectType=\"Checkbox\"><x:Row>9</x:Row>"
                          "<x:Column>9</x:Column></x:ClientData></v:shape></xml>";
  apply_vml_note_shapes(vml, comments);
  EXPECT_FALSE(comments[0].visible);
  EXPECT_TRUE(comments[0].has_box);
  EXPECT_EQ(comments[0].vml_shape, NoteShape(0, 0, "visibility:hidden"));
  EXPECT_TRUE(comments[1].visible);
  EXPECT_EQ(comments[1].vml_shape, NoteShape(4, 2, "visibility:visible"));
  EXPECT_TRUE(comments[2].vml_shape.empty());
}

// An anchor value the cell-relative int32 box cannot hold leaves the default box instead of wrapping.
TEST(CommentsRoundTrip, AnAnchorPastTheInt32RangeLeavesTheDefaultBox) {
  const auto box_of = [](const char* anchor_text, std::uint32_t col) {
    std::vector<CellComment> comments(1);
    comments[0].col = col;
    const std::string vml = std::string("<xml><v:shape id=\"s\"><x:ClientData ObjectType=\"Note\"><x:Anchor>") +
                            anchor_text + "</x:Anchor><x:Row>0</x:Row><x:Column>" + std::to_string(col) +
                            "</x:Column></x:ClientData></v:shape></xml>";
    apply_vml_note_shapes(vml, comments);
    return comments[0];
  };
  EXPECT_FALSE(box_of("9999999999, 15, 0, 10, 3, 15, 4, 4", 0U).has_box);
  EXPECT_FALSE(box_of("1, 15, 0, 10, 3, -9999999999, 4, 4", 0U).has_box);
  EXPECT_FALSE(box_of("-2147483648, 15, 0, 10, 3, 15, 4, 4", 5U).has_box);
  const CellComment kept = box_of("2147483647, 15, 0, 10, 3, 15, 4, 4", 0U);
  ASSERT_TRUE(kept.has_box);
  EXPECT_EQ(kept.box[0], 2147483647);
  EXPECT_EQ(kept.box[5], 15);
}

TEST(CommentsRoundTrip, VmlRunOfUnclosedShapeOpensIsScannedOnce) {
  // ~10 MB of opens ahead of one closed note; a rescan per open is quadratic.
  std::string vml;
  vml.reserve(10U * 1024U * 1024U + 256U);
  while (vml.size() < 10U * 1024U * 1024U) {
    vml.append("<v:shape ");
  }
  vml.append(NoteShape(1, 1, "visibility:visible"));
  std::vector<CellComment> comments(1);
  comments[0].row = 1;
  comments[0].col = 1;
  apply_vml_note_shapes(vml, comments);
  EXPECT_TRUE(comments[0].visible);
  EXPECT_EQ(comments[0].vml_shape, NoteShape(1, 1, "visibility:visible"));
}

TEST(CommentsRoundTrip, EmptyListProducesEmptyString) {
  std::vector<CellComment> input;
  EXPECT_TRUE(write_comments(input).empty());
}

TEST(CommentsRoundTrip, SingleCommentRoundTrips) {
  std::vector<CellComment> input;
  CellComment c;
  c.row = 2;
  c.col = 3;
  c.author = "Alice";
  c.text = "Hello world";
  input.push_back(std::move(c));
  std::string xml = write_comments(input);
  ASSERT_FALSE(xml.empty());
  auto out_or = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(out_or)) << out_or.error().message;
  ASSERT_EQ(out_or.value().size(), 1U);
  const CellComment& got = out_or.value()[0];
  EXPECT_EQ(got.row, 2U);
  EXPECT_EQ(got.col, 3U);
  EXPECT_EQ(got.author, "Alice");
  EXPECT_EQ(got.text, "Hello world");
}

TEST(CommentsRoundTrip, MultipleAuthorsAreDeduplicated) {
  std::vector<CellComment> input;
  for (std::uint32_t i = 0; i < 4; ++i) {
    CellComment c;
    c.row = i;
    c.col = 0;
    c.author = (i % 2 == 0) ? "Alice" : "Bob";
    c.text = "comment " + std::to_string(i);
    input.push_back(std::move(c));
  }
  std::string xml = write_comments(input);
  auto out_or = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(out_or));
  ASSERT_EQ(out_or.value().size(), 4U);
  for (std::uint32_t i = 0; i < 4; ++i) {
    EXPECT_EQ(out_or.value()[i].row, i);
    EXPECT_EQ(out_or.value()[i].author, (i % 2 == 0) ? "Alice" : "Bob");
    EXPECT_EQ(out_or.value()[i].text, "comment " + std::to_string(i));
  }
}

TEST(CommentsRoundTrip, XmlEntityEscaping) {
  std::vector<CellComment> input;
  CellComment c;
  c.row = 0;
  c.col = 0;
  c.author = "<amp&aut>";
  c.text = "Use &amp; and \"quotes\" plus <tags>";
  input.push_back(std::move(c));
  std::string xml = write_comments(input);
  auto out_or = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(out_or));
  ASSERT_EQ(out_or.value().size(), 1U);
  EXPECT_EQ(out_or.value()[0].author, "<amp&aut>");
  EXPECT_EQ(out_or.value()[0].text, "Use &amp; and \"quotes\" plus <tags>");
}

TEST(CommentsRoundTrip, AuthorAndTextSurviveTwoOoxmlCycles) {
  const std::string payload = "literal _x0041_ & <猫> \rcontrol \x01 🙂";
  std::vector<CellComment> current = {CellComment(0, 0, payload, payload)};

  for (int cycle = 0; cycle < 2; ++cycle) {
    const std::string xml = write_comments(current);
    auto decoded = read_comments(AsBytes(xml));
    ASSERT_TRUE(static_cast<bool>(decoded)) << decoded.error().message;
    ASSERT_EQ(decoded.value().size(), 1U);
    current = std::move(decoded.value());
  }

  EXPECT_EQ(current[0].author, payload);
  EXPECT_EQ(current[0].text, payload);
}

TEST(CommentsRoundTrip, MultiRunRichTextConcatenated) {
  // Reader-only test: rich text with multiple runs collapses into a
  // single concatenated plain-text payload.
  const std::string xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<authors><author>Bob</author></authors>"
      "<commentList>"
      "<comment ref=\"A1\" authorId=\"0\">"
      "<text><r><t>foo</t></r><r><t>bar</t></r></text>"
      "</comment>"
      "</commentList></comments>";
  auto out_or = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(out_or));
  ASSERT_EQ(out_or.value().size(), 1U);
  EXPECT_EQ(out_or.value()[0].text, "foobar");
}

TEST(CommentsRoundTrip, InvalidAuthorIdsDoNotSelectAnAuthor) {
  const std::string xml =
      "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<authors><author>Alice</author><author>Bob</author></authors>"
      "<commentList>"
      "<comment ref=\"A1\" authorId=\"0junk\"><text><t>suffix</t></text></comment>"
      "<comment ref=\"B1\" authorId=\"0.5\"><text><t>fraction</t></text></comment>"
      "<comment ref=\"C1\" authorId=\"-1\"><text><t>negative</t></text></comment>"
      "<comment ref=\"D1\" authorId=\"4294967296\"><text><t>overflow</t></text></comment>"
      "<comment ref=\"E1\"><text><t>missing</t></text></comment>"
      "<comment ref=\"F1\" authorId=\"2\"><text><t>out of range</t></text></comment>"
      "<comment ref=\"G1\" authorId=\"0\"><text><t>zero</t></text></comment>"
      "<comment ref=\"H1\" authorId=\"1\"><text><t>one</t></text></comment>"
      "<comment ref=\"I1\" authorId=\"01\"><text><t>leading zero</t></text></comment>"
      "</commentList></comments>";

  auto out_or = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(out_or)) << out_or.error().message;
  ASSERT_EQ(out_or.value().size(), 9U);

  const std::vector<std::string> expected_authors = {"", "", "", "", "", "", "Alice", "Bob", "Bob"};
  const std::vector<std::string> expected_text = {"suffix",       "fraction", "negative", "overflow",    "missing",
                                                  "out of range", "zero",     "one",      "leading zero"};
  for (std::size_t i = 0; i < out_or.value().size(); ++i) {
    EXPECT_EQ(out_or.value()[i].row, 0U);
    EXPECT_EQ(out_or.value()[i].col, i);
    EXPECT_EQ(out_or.value()[i].author, expected_authors[i]);
    EXPECT_EQ(out_or.value()[i].text, expected_text[i]);
  }
}

// A note whose ref names no cell is skipped and counted; the notes around it load.
TEST(CommentsRoundTrip, ACommentWithoutACellIsSkippedAndCounted) {
  const std::string xml =
      "<?xml version=\"1.0\"?><comments><authors><author>a</author></authors><commentList>"
      "<comment ref=\"\" authorId=\"0\"><text><t>empty</t></text></comment>"
      "<comment ref=\"ZZZZ1\" authorId=\"0\"><text><t>off grid</t></text></comment>"
      "<comment ref=\"B2\" authorId=\"0\"><text><t>kept</t></text></comment></commentList></comments>";
  std::uint32_t skipped = 99U;
  auto out_or = read_comments(AsBytes(xml), nullptr, &skipped);
  ASSERT_TRUE(static_cast<bool>(out_or)) << out_or.error().message;
  ASSERT_EQ(out_or.value().size(), 1U);
  EXPECT_EQ(out_or.value()[0].text, "kept");
  EXPECT_EQ(skipped, 2U);
}

// A workbook whose note names no cell loads with that note counted, and its save
// regenerates the drawing, so the skipped note leaves no shape behind.
TEST(CommentsRoundTrip, ASkippedNoteLeavesNoShapeInTheSavedDrawing) {
  Workbook wb = Workbook::create();
  wb.sheet(0).mutable_comments().emplace_back(0U, 0U, "a", "keep");
  wb.sheet(0).mutable_comments().emplace_back(1U, 1U, "a", "drop");
  auto saved = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  std::string comments;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/comments1.xml", &comments));
  const std::size_t at = comments.find("ref=\"B2\"");
  ASSERT_NE(at, std::string::npos);
  comments.replace(at, 8U, "ref=\"\"");
  const std::vector<std::uint8_t> edited =
      test::replace_part(test::span_of(saved.value()), "xl/comments1.xml", comments);

  auto loaded = read_ooxml(test::span_of(edited));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  EXPECT_EQ(loaded.value().diagnostics.skipped_feature_count, 1U);
  ASSERT_EQ(loaded.value().workbook.sheet(0).comments().size(), 1U);
  auto resaved = write_ooxml(loaded.value().workbook);
  ASSERT_TRUE(static_cast<bool>(resaved)) << resaved.error().message;
  std::string vml;
  ASSERT_TRUE(test::extract_part(test::span_of(resaved.value()), "xl/drawings/vmlDrawing1.vml", &vml));
  std::size_t notes = 0U;
  for (std::size_t pos = vml.find("ObjectType=\"Note\""); pos != std::string::npos;
       pos = vml.find("ObjectType=\"Note\"", pos + 1U)) {
    ++notes;
  }
  EXPECT_EQ(notes, 1U);
}

TEST(CommentsRoundTrip, MissingRootRejected) {
  const std::string xml = "<?xml version=\"1.0\"?><notcomments/>";
  auto out_or = read_comments(AsBytes(xml));
  EXPECT_FALSE(static_cast<bool>(out_or));
  EXPECT_EQ(out_or.error().code, FormulonErrorCode::kIoSheetCorrupt);
}

TEST(CommentsRoundTrip, KeptShapeOutsideDrawingIdBlockIsRenumbered) {
  const auto shape_with = [](const char* id, std::uint32_t row) {
    CommentShape shape;
    shape.row = row;
    shape.xml = std::string("<v:shape id=\"") + id +
                "\" type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"><x:Row>0</x:Row>"
                "<x:Column>0</x:Column></x:ClientData></v:shape>";
    return shape;
  };
  // Drawing 2 owns ids 2049..2071; 1025 belongs to drawing 1, and the repeated 2050 collides.
  const std::vector<CommentShape> shapes = {shape_with("_x0000_s1025", 0), shape_with("_x0000_s2050", 1),
                                            shape_with("_x0000_s2050", 2)};
  const std::string vml = write_vml_drawing(shapes, 2U);
  EXPECT_EQ(vml.find("_x0000_s1025"), std::string::npos) << vml;
  const auto count = [&](const std::string& needle) {
    std::size_t n = 0;
    for (std::size_t at = vml.find(needle); at != std::string::npos; at = vml.find(needle, at + 1U)) {
      ++n;
    }
    return n;
  };
  EXPECT_EQ(count("id=\"_x0000_s2050\""), 1U) << vml;
  EXPECT_EQ(count("<v:shape id=\"_x0000_s20"), 3U) << vml;
}

TEST(CommentsRoundTrip, FormControlsSurviveARegeneratedDrawing) {
  const std::string checkbox =
      "<v:shape id=\"_x0000_s1026\" type=\"#_x0000_t201\"><x:ClientData ObjectType=\"Checkbox\">"
      "<x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>";
  const std::string button_type = "<v:shapetype id=\"_x0000_t201\" coordsize=\"21600,21600\"/>";
  const std::string source =
      "<xml><o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"1\"/></o:shapelayout>"
      "<v:shapetype id=\"_x0000_t202\"><v:path/></v:shapetype>" +
      button_type + NoteShape(0, 0, "visibility:hidden") + checkbox + "</xml>";
  const std::string others = vml_non_note_shapes(source);
  EXPECT_NE(others.find(button_type), std::string::npos) << others;
  EXPECT_NE(others.find(checkbox), std::string::npos) << others;
  EXPECT_EQ(others.find("ObjectType=\"Note\""), std::string::npos) << others;
  EXPECT_EQ(others.find("_x0000_t202"), std::string::npos) << others;

  // Regenerated as drawing 2, the checkbox keeps id 1026, which the
  // worksheet's controls cite, and drawing 1's block stays mapped.
  CommentShape note;
  note.row = 0;
  note.col = 0;
  const std::string vml = write_vml_drawing({note}, 2U, others);
  EXPECT_NE(vml.find(checkbox), std::string::npos) << vml;
  EXPECT_NE(vml.find("<o:idmap v:ext=\"edit\" data=\"2,1\"/>"), std::string::npos) << vml;
  EXPECT_NE(vml.find("<v:shape id=\"_x0000_s2049\""), std::string::npos) << vml;

  // In its own block the checkbox's id is skipped by new note shapes.
  const std::string same_block = write_vml_drawing({note}, 1U, others);
  EXPECT_NE(same_block.find("<o:idmap v:ext=\"edit\" data=\"1\"/>"), std::string::npos) << same_block;
  EXPECT_NE(same_block.find("<v:shape id=\"_x0000_s1025\""), std::string::npos) << same_block;
  EXPECT_EQ(same_block.find("_x0000_s1026"), same_block.rfind("_x0000_s1026")) << same_block;
}

constexpr char kRespelledDecls[] =
    "<xml xmlns:vv=\"urn:schemas-microsoft-com:vml\" xmlns:oo=\"urn:schemas-microsoft-com:office:office\""
    " xmlns:xx=\"urn:schemas-microsoft-com:office:excel\">";

TEST(VmlPrefixes, RespelledPrefixesReadAsExcelsSpelling) {
  const std::string source = std::string(kRespelledDecls) +
                             "<vv:shape id=\"s\" style='margin-left:1pt;x:y' oo:spid=\"a:b\"><!-- vv:c -->"
                             "<xx:ClientData ObjectType=\"Note\"><xx:Row>1</xx:Row></xx:ClientData></vv:shape></xml>";
  EXPECT_EQ(canonical_vml_prefixes(source),
            "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\""
            " xmlns:x=\"urn:schemas-microsoft-com:office:excel\">"
            "<v:shape id=\"s\" style='margin-left:1pt;x:y' o:spid=\"a:b\"><!-- vv:c -->"
            "<x:ClientData ObjectType=\"Note\"><x:Row>1</x:Row></x:ClientData></v:shape></xml>");
  const VmlPrefixes prefixes = vml_prefixes(source);
  EXPECT_EQ(prefixes.v, "vv");
  EXPECT_EQ(prefixes.o, "oo");
  EXPECT_EQ(prefixes.x, "xx");

  // A foreign namespace bound to `x` gives the name up; Excel's own spelling is copied unchanged.
  EXPECT_EQ(
      canonical_vml_prefixes("<xml xmlns:x=\"urn:foreign\" xmlns:e=\"urn:schemas-microsoft-com:office:excel\">"
                             "<x:a/><e:Row>1</e:Row></xml>"),
      "<xml xmlns:x_=\"urn:foreign\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\"><x_:a/><x:Row>1</x:Row></xml>");
  const std::string excel = "<xml xmlns:v=\"urn:schemas-microsoft-com:vml\"><v:shape id=\"s\"/></xml>";
  EXPECT_EQ(canonical_vml_prefixes(excel), excel);
}

TEST(VmlPrefixes, NotesAndFormControlsReadFromARespelledDrawing) {
  const std::string checkbox =
      "<vv:shape id=\"_x0000_s1026\" type=\"#_x0000_t201\"><xx:ClientData ObjectType=\"Checkbox\">"
      "<xx:Row>4</xx:Row><xx:Column>1</xx:Column></xx:ClientData></vv:shape>";
  const std::string note =
      "<vv:shape id=\"s\" style=\"visibility:visible\"><xx:ClientData ObjectType=\"Note\"><xx:Anchor>1, 15, 0, 2, 3, "
      "15, 4, 4</xx:Anchor><xx:Row>0</xx:Row><xx:Column>0</xx:Column></xx:ClientData></vv:shape>";
  const std::string source = std::string(kRespelledDecls) + note + checkbox + "</xml>";
  std::vector<CellComment> comments(1);
  apply_vml_note_shapes(source, comments);
  EXPECT_TRUE(comments[0].visible);
  EXPECT_TRUE(comments[0].has_box);
  EXPECT_EQ(comments[0].vml_shape, NoteShape(0, 0, "visibility:visible"));
  EXPECT_EQ(vml_non_note_shapes(source),
            "<v:shape id=\"_x0000_s1026\" type=\"#_x0000_t201\"><x:ClientData ObjectType=\"Checkbox\">"
            "<x:Row>4</x:Row><x:Column>1</x:Column></x:ClientData></v:shape>\n");
}

TEST(VmlPrefixes, ARetainedRespelledDrawingIsEditedInItsOwnSpelling) {
  const std::string shape =
      "<vv:shape id=\"_x0000_s1025\" style='margin-left:0pt;margin-top:0pt;width:10pt;height:10pt'>"
      "<vv:imagedata oo:relid=\"rId3\"/><xx:ClientData ObjectType=\"Pict\"><xx:Anchor>0, 0, 3, 0, 1, 0, 5, "
      "0</xx:Anchor>"
      "</xx:ClientData></vv:shape>";
  std::string vml = std::string(kRespelledDecls) + shape + "</xml>";
  EXPECT_TRUE(vml_has_shapes(vml));
  StructuralEdit edit;
  edit.index = 0;
  edit.count = 2;
  edit.row_axis = true;
  const auto offset_pt = [](bool, std::uint32_t line) { return line * 15.0; };
  ASSERT_TRUE(remap_vml_anchors(vml, edit, offset_pt));
  EXPECT_NE(vml.find("<xx:Anchor>0, 0, 5, 0, 1, 0, 7, 0</xx:Anchor>"), std::string::npos) << vml;
  EXPECT_EQ(vml.find("<x:"), std::string::npos) << vml;
  EXPECT_EQ(remove_vml_shapes(vml, {1025U}), std::vector<std::string>{"rId3"});
  EXPECT_FALSE(vml_has_shapes(vml));
}

const char kRunsFontsXlsx[] = FORMULON_FIXTURES_DIR "/excel/xlsb_parity/notes/runs_fonts.xlsx";

/// The notes of Excel's save of a note whose two runs carry their own fonts.
std::string RunsFontsCommentsXml() {
  std::string xml;
  EXPECT_TRUE(test::extract_part(test::span_of(test::read_file_bytes(kRunsFontsXlsx)), "xl/comments1.xml", &xml));
  return xml;
}

constexpr char kTahomaBold[] =
    "<rPr><b/><sz val=\"10\"/><color rgb=\"FF000000\"/><rFont val=\"Tahoma\"/><family val=\"2\"/></rPr>";
constexpr char kArialItalicRed[] =
    "<rPr><i/><sz val=\"12\"/><color rgb=\"FFFF0000\"/><rFont val=\"Arial\"/><family val=\"2\"/></rPr>";

TEST(CommentRuns, EachRunReadsWithItsFont) {
  auto read = read_comments(AsBytes(RunsFontsCommentsXml()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message;
  ASSERT_EQ(read.value().size(), 3U);
  const CellComment& note = read.value()[0];
  EXPECT_EQ(note.text, "Alice: red italic note");
  ASSERT_EQ(note.runs.size(), 2U);
  EXPECT_EQ(note.runs[0].text, "Alice:");
  ASSERT_TRUE(note.runs[0].font.has_value());
  EXPECT_EQ(note.runs[0].font->name, "Tahoma");
  EXPECT_TRUE(note.runs[0].font->bold);
  EXPECT_EQ(note.runs[0].font->size, 10.0);
  EXPECT_EQ(note.runs[1].text, " red italic note");
  ASSERT_TRUE(note.runs[1].font.has_value());
  EXPECT_EQ(note.runs[1].font->name, "Arial");
  EXPECT_TRUE(note.runs[1].font->italic);
  EXPECT_EQ(note.runs[1].font->color_argb, 0xFFFF0000U);
}

TEST(CommentRuns, RunsWriteBackWithExcelsRunProperties) {
  auto read = read_comments(AsBytes(RunsFontsCommentsXml()));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message;
  const std::string xml = write_comments(read.value());
  EXPECT_NE(xml.find(std::string("<r>") + kTahomaBold + "<t xml:space=\"preserve\">Alice:</t></r>"), std::string::npos)
      << xml;
  EXPECT_NE(xml.find(std::string("<r>") + kArialItalicRed + "<t xml:space=\"preserve\"> red italic note</t></r>"),
            std::string::npos)
      << xml;
  auto back = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  EXPECT_EQ(write_comments(back.value()), xml);
}

TEST(CommentRuns, SettingTheTextThroughTheApiClearsTheRuns) {
  const std::vector<std::uint8_t> source = test::read_file_bytes(kRunsFontsXlsx);
  fm_workbook_t* wb = nullptr;
  ASSERT_EQ(fm_workbook_load(source.data(), source.size(), nullptr, &wb), 0);
  fm_comment_t note = FM_STRUCT_INIT(fm_comment_t);
  note.author = "Alice";
  note.text = "plain";
  ASSERT_EQ(fm_sheet_set_comment(wb, 0, 0, 0, &note), 0);
  std::uint8_t* bytes = nullptr;
  std::size_t len = 0;
  ASSERT_EQ(fm_workbook_save(wb, FM_WORKBOOK_FORMAT_XLSX, &bytes, &len), 0);
  const std::vector<std::uint8_t> package(bytes, bytes + len);
  fm_buffer_destroy(bytes);
  fm_workbook_destroy(wb);
  std::string xml;
  ASSERT_TRUE(test::extract_part(test::span_of(package), "xl/comments1.xml", &xml));
  EXPECT_EQ(xml.find("Tahoma"), std::string::npos) << xml;
  EXPECT_NE(xml.find("<r><t xml:space=\"preserve\">plain</t></r>"), std::string::npos) << xml;
}

// A `<text>` with a direct `<t>` ahead of its runs keeps that text as an unformatted first run, so the save writes
// what the read holds.
TEST(CommentRuns, ADirectTextAheadOfTheRunsIsKeptAsAPlainRun) {
  const std::string xml =
      "<?xml version=\"1.0\" encoding=\"UTF-8\"?>"
      "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">"
      "<authors><author>Bob</author></authors><commentList>"
      "<comment ref=\"A1\" authorId=\"0\"><text><t>A</t><r><rPr><b/></rPr><t>B</t></r></text></comment>"
      "</commentList></comments>";
  auto read = read_comments(AsBytes(xml));
  ASSERT_TRUE(static_cast<bool>(read)) << read.error().message;
  ASSERT_EQ(read.value().size(), 1U);
  EXPECT_EQ(read.value()[0].text, "AB");
  ASSERT_EQ(read.value()[0].runs.size(), 2U);
  EXPECT_EQ(read.value()[0].runs[0].text, "A");
  EXPECT_FALSE(read.value()[0].runs[0].font.has_value());
  auto back = read_comments(AsBytes(write_comments(read.value())));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  ASSERT_EQ(back.value().size(), 1U);
  EXPECT_EQ(back.value()[0].text, "AB");
}

// `x:ClientData` children come in any order; `<x:RowHidden/>` ahead of `<x:Row>` is not the row element.
TEST(CommentsRoundTrip, ARowHiddenMarkerAheadOfTheRowIsNotTheRow) {
  const std::string shape =
      "<v:shape id=\"_x0000_s1025\" type=\"#_x0000_t202\" style=\"visibility:hidden\"><x:ClientData "
      "ObjectType=\"Note\"><x:RowHidden/><x:Anchor>1, 15, 0, 2, 3, 15, 4, 4</x:Anchor><x:Row>4</x:Row>"
      "<x:Column>2</x:Column></x:ClientData></v:shape>";
  std::vector<CellComment> comments(1);
  comments[0].row = 4;
  comments[0].col = 2;
  apply_vml_note_shapes("<xml>" + shape + "</xml>", comments);
  EXPECT_EQ(comments[0].vml_shape, shape);

  CommentShape moved;
  moved.row = 6;
  moved.col = 2;
  moved.xml = shape;
  const std::string vml = write_vml_drawing({moved}, 1U);
  EXPECT_NE(vml.find("<x:RowHidden/>"), std::string::npos) << vml;
  EXPECT_NE(vml.find("<x:Row>6</x:Row>"), std::string::npos) << vml;
}

// Drawing 1 owns ids 1025..2048; a kept note on its last id keeps it.
TEST(CommentsRoundTrip, KeptShapeOnTheLastIdOfItsBlockKeepsTheId) {
  CommentShape shape;
  shape.xml =
      "<v:shape id=\"_x0000_s2048\" type=\"#_x0000_t202\"><x:ClientData ObjectType=\"Note\"><x:Row>0</x:Row>"
      "<x:Column>0</x:Column></x:ClientData></v:shape>";
  const std::string vml = write_vml_drawing({shape}, 1U);
  EXPECT_NE(vml.find("id=\"_x0000_s2048\""), std::string::npos) << vml;
}

// A comments part the reader kept unmodelled holds its path: the notes written on save take the next number free for
// the comments, VML and threaded-comment parts together, and the kept part keeps its bytes.
TEST(CommentsRoundTrip, NotesWrittenOnSaveMoveOffAKeptCommentsPartPath) {
  const std::string kept =
      "<comments xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><authors><author>kept</author>"
      "</authors><commentList/></comments>";
  const std::vector<std::uint8_t> input =
      test::BuildOoxmlPackage(test::OoxmlContentTypes(test::kXlsxWorkbookContentType), test::kEmptySheetXml,
                              test::kOneSheetWorkbookXml, test::kOneSheetWorkbookRels, {{"xl/comments1.xml", kept}});
  auto loaded = read_ooxml(test::span_of(input));
  ASSERT_TRUE(static_cast<bool>(loaded)) << loaded.error().message;
  Workbook& wb = loaded.value().workbook;
  wb.sheet(0).mutable_comments().emplace_back(0U, 0U, "Author", "note");
  auto saved = write_ooxml(wb);
  ASSERT_TRUE(static_cast<bool>(saved)) << saved.error().message;
  std::string part;
  ASSERT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/comments1.xml", &part));
  EXPECT_EQ(part, kept);
  EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/comments2.xml", &part));
  EXPECT_TRUE(test::extract_part(test::span_of(saved.value()), "xl/drawings/vmlDrawing2.vml", &part));
  auto back = read_ooxml(test::span_of(saved.value()));
  ASSERT_TRUE(static_cast<bool>(back)) << back.error().message;
  const std::vector<CellComment>& notes = back.value().workbook.sheet(0).comments();
  ASSERT_EQ(notes.size(), 1U);
  EXPECT_EQ(notes[0].text, "note");
}

}  // namespace
}  // namespace io
}  // namespace formulon
