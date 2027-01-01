#include "drawing/shape_text_body.h"

#include <cmath>
#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "drawing/drawing_color.h"
#include "drawing/drawing_xml.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "pugixml.hpp"
#include "styles.h"
#include "workbook.h"

namespace formulon {
namespace {

constexpr const char* kWsDrOpen =
    "<xdr:wsDr xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\" "
    "xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">";

struct StringWriter : pugi::xml_writer {
  std::string out;
  void write(const void* data, std::size_t size) override { out.append(static_cast<const char*>(data), size); }
};

std::string Xml(const pugi::xml_node& node) {
  StringWriter writer;
  node.print(writer, "", pugi::format_raw);
  return writer.out;
}

/// Parses a drawing holding one shape with `body` as its text body; returns that `xdr:sp`.
pugi::xml_node ParseShape(pugi::xml_document& doc, const std::string& body, bool text_box) {
  const std::string xml = std::string(kWsDrOpen) +
                          "<xdr:twoCellAnchor><xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"2\" "
                          "name=\"S\"/><xdr:cNvSpPr" +
                          (text_box ? " txBox=\"1\"" : "") + "/></xdr:nvSpPr><xdr:spPr/>" + body +
                          "</xdr:sp><xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>";
  EXPECT_TRUE(doc.load_string(xml.c_str()));
  return doc.document_element().find_node([](const pugi::xml_node& n) { return local_name(n) == "sp"; });
}

Workbook ReadFixture(const std::string& name) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/shapes/" + name;
  std::vector<std::uint8_t> bytes;
  if (FILE* file = std::fopen(path.c_str(), "rb")) {
    for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
      bytes.push_back(static_cast<std::uint8_t>(c));
    }
    std::fclose(file);
  }
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()});
  if (!read) {
    ADD_FAILURE() << "cannot read " << path;
    return Workbook::create();
  }
  return std::move(read.value().workbook);
}

void LoadDrawing(const Workbook& wb, pugi::xml_document& doc) {
  const auto path = sheet_drawing_path(wb, 0);
  ASSERT_TRUE(static_cast<bool>(path));
  ASSERT_FALSE(path.value().empty());
  ASSERT_TRUE(static_cast<bool>(load_drawing_part(wb, path.value(), doc)));
}

pugi::xml_node ShapeNamed(const pugi::xml_node& root, std::string_view name) {
  return root.find_node([name](const pugi::xml_node& n) {
    return local_name(n) == "sp" && name == child_local(child_local(n, "nvSpPr"), "cNvPr").attribute("name").value();
  });
}

/// Empty when both elements have the same names, attributes (in order) and children; else where they differ.
std::string Diff(const pugi::xml_node& got, const pugi::xml_node& want, const std::string& path = "") {
  const std::string here = path + "/" + want.name();
  if (std::string_view(got.name()) != want.name() || std::string_view(got.value()) != want.value()) {
    return here + ": element " + got.name() + " " + got.value();
  }
  pugi::xml_attribute ga = got.first_attribute();
  pugi::xml_attribute wa = want.first_attribute();
  for (; ga && wa; ga = ga.next_attribute(), wa = wa.next_attribute()) {
    if (std::string_view(ga.name()) != wa.name() || std::string_view(ga.value()) != wa.value()) {
      return here + ": attribute " + ga.name() + "=" + ga.value() + " vs " + wa.name() + "=" + wa.value();
    }
  }
  if (ga || wa) {
    return here + ": attribute count";
  }
  pugi::xml_node gc = got.first_child();
  pugi::xml_node wc = want.first_child();
  for (; gc && wc; gc = gc.next_sibling(), wc = wc.next_sibling()) {
    const std::string d = Diff(gc, wc, here);
    if (!d.empty()) {
      return d;
    }
  }
  return gc || wc ? here + ": child count" : std::string();
}

std::string Attrs(const pugi::xml_node& node) {
  std::string out;
  for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute()) {
    out += (out.empty() ? "" : " ") + std::string(a.name()) + "=" + a.value();
  }
  return out;
}

// ---------------------------------------------------------------------------
// Reading Excel's saves
// ---------------------------------------------------------------------------

struct ReadCase {
  const char* name;
  std::optional<ShapeTextAnchor> anchor;
  std::optional<ShapeTextAlign> align;
  std::optional<double> size;
  std::optional<double> left, top, right, bottom;
  int color;  // 0 none, 1 red, 2 accent1
};

void ExpectRead(const Workbook& wb, const pugi::xml_node& root, const ReadCase& c) {
  SCOPED_TRACE(c.name);
  const pugi::xml_node sp = ShapeNamed(root, c.name);
  ASSERT_TRUE(sp);
  const ShapeTextProps got = read_text_props(wb, sp);
  EXPECT_EQ(got.anchor, c.anchor);
  EXPECT_EQ(got.align, c.align);
  EXPECT_EQ(got.font_size_pt, c.size);
  EXPECT_EQ(got.inset_left_pt, c.left);
  EXPECT_EQ(got.inset_top_pt, c.top);
  EXPECT_EQ(got.inset_right_pt, c.right);
  EXPECT_EQ(got.inset_bottom_pt, c.bottom);
  if (c.color == 0) {
    EXPECT_FALSE(got.font_color.has_value());
    return;
  }
  ASSERT_TRUE(got.font_color.has_value());
  EXPECT_TRUE(got.font_color->transforms.empty());
  if (c.color == 1) {
    EXPECT_EQ(got.font_color->base.kind, ColorSpec::Kind::kRgb);
    EXPECT_EQ(got.font_color->base.rgb & 0xFFFFFFU, 0xFF0000U);
    EXPECT_EQ(got.font_color->resolved_argb, std::optional<std::uint32_t>(0xFFFF0000U));
  } else {
    EXPECT_EQ(got.font_color->base.kind, ColorSpec::Kind::kTheme);
    EXPECT_EQ(got.font_color->base.theme, 4U);
    EXPECT_TRUE(got.font_color->resolved_argb.has_value());
  }
}

TEST(ShapeTextBody, ReadsEachKeyFromTheExcelFixture) {
  using A = ShapeTextAnchor;
  using L = ShapeTextAlign;
  const std::nullopt_t no = std::nullopt;
  {
    const Workbook wb = ReadFixture("text_properties.xlsx");
    pugi::xml_document doc;
    LoadDrawing(wb, doc);
    const ReadCase cases[] = {
        {"D_rect", A::kTop, L::kLeft, 11.0, no, no, no, no, 0},
        {"D_textbox", A::kTop, no, 11.0, no, no, no, no, 0},
        {"T_plain", A::kTop, L::kLeft, 11.0, no, no, no, no, 0},
        {"T_vmiddle", A::kCenter, L::kLeft, 11.0, no, no, no, no, 0},
        {"T_vbottom", A::kBottom, L::kLeft, 11.0, no, no, no, no, 0},
        {"T_hcenter", A::kTop, L::kCenter, 11.0, no, no, no, no, 0},
        {"T_hright", A::kTop, L::kRight, 11.0, no, no, no, no, 0},
        {"T_size14", A::kTop, L::kLeft, 14.0, no, no, no, no, 0},
        {"T_red", A::kTop, L::kLeft, 11.0, no, no, no, no, 1},
        {"T_theme_accent1", A::kTop, L::kLeft, 11.0, no, no, no, no, 2},
        {"T_mleft10", A::kTop, L::kLeft, 11.0, 10.0, no, no, no, 0},
        {"T_mright11", A::kTop, L::kLeft, 11.0, no, no, 11.0, no, 0},
        {"T_mtop12", A::kTop, L::kLeft, 11.0, no, 12.0, no, no, 0},
        {"T_mbottom13", A::kTop, L::kLeft, 11.0, no, no, no, 13.0, 0},
    };
    for (const ReadCase& c : cases) {
      ExpectRead(wb, doc.document_element(), c);
    }
  }
  const std::pair<const char*, ReadCase> others[] = {
      {"default_names_ja.xlsx", {"テキスト ボックス 4", A::kTop, no, 11.0, no, no, no, no, 0}},
      {"default_names_en.xlsx", {"TextBox 4", A::kTop, no, 11.0, no, no, no, no, 0}},
      {"text_edge_inset.xlsx", {"S_j1", A::kTop, no, 11.0, -1.0, no, no, no, 0}},
      {"text_edge_size_max.xlsx", {"S_j2", A::kTop, no, 4000.0, no, no, no, no, 0}},
      {"text_edge_size_min.xlsx", {"S_j3", A::kTop, no, 1.0, no, no, no, no, 0}},
  };
  for (const auto& [file, c] : others) {
    SCOPED_TRACE(file);
    const Workbook wb = ReadFixture(file);
    pugi::xml_document doc;
    LoadDrawing(wb, doc);
    ExpectRead(wb, doc.document_element(), c);
  }
}

TEST(ShapeTextBody, ReadLeavesUnreadableValuesUnset) {
  const Workbook wb = Workbook::create();
  pugi::xml_document doc;
  const pugi::xml_node sp =
      ParseShape(doc,
                 "<xdr:txBody><a:bodyPr lIns=\"1.5\" tIns=\"x\" rIns=\"99999999999\" anchor=\"middle\"/><a:lstStyle/>"
                 "<a:p><a:pPr algn=\"centre\"/><a:br/><a:r><a:rPr sz=\"big\"><a:gradFill/></a:rPr><a:t>t</a:t></a:r>"
                 "<a:endParaRPr sz=\"1400\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:endParaRPr></a:p>"
                 "</xdr:txBody>",
                 false);
  const ShapeTextProps got = read_text_props(wb, sp);
  EXPECT_FALSE(got.anchor.has_value());
  EXPECT_FALSE(got.align.has_value());
  EXPECT_FALSE(got.inset_left_pt.has_value());
  EXPECT_FALSE(got.inset_top_pt.has_value());
  EXPECT_FALSE(got.inset_right_pt.has_value());
  EXPECT_FALSE(got.inset_bottom_pt.has_value());
  // The paragraph has a run, so its mark is not consulted.
  EXPECT_FALSE(got.font_size_pt.has_value());
  EXPECT_FALSE(got.font_color.has_value());

  pugi::xml_document bare;
  const ShapeTextProps none = read_text_props(wb, ParseShape(bare, "", false));
  EXPECT_FALSE(none.anchor || none.align || none.font_size_pt || none.font_color || none.inset_left_pt);
}

// ---------------------------------------------------------------------------
// The default body
// ---------------------------------------------------------------------------

pugi::xml_node GeneratedBody(pugi::xml_document& doc, bool text_box, ExcelLocale locale) {
  const pugi::xml_node sp = ParseShape(doc, "", text_box);
  append_default_text_body(sp, text_box, locale);
  return child_local(sp, "txBody");
}

TEST(ShapeTextBody, DefaultBodyMatchesExcel) {
  struct Case {
    const char* file;
    const char* shape;
    bool text_box;
    ExcelLocale locale;
  };
  const Case cases[] = {
      {"insert_defaults.xlsx", "C2_rect", false, ExcelLocale::kJaJP},
      {"insert_defaults.xlsx", "C2_oval", false, ExcelLocale::kJaJP},
      {"default_names_ja.xlsx", "Shape_1", false, ExcelLocale::kJaJP},
      {"default_names_ja.xlsx", "テキスト ボックス 4", true, ExcelLocale::kJaJP},
      {"default_names_en.xlsx", "Shape_1", false, ExcelLocale::kEnUS},
      {"default_names_en.xlsx", "TextBox 4", true, ExcelLocale::kEnUS},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(std::string(c.file) + " " + c.shape);
    const Workbook wb = ReadFixture(c.file);
    pugi::xml_document excel;
    LoadDrawing(wb, excel);
    const pugi::xml_node want = child_local(ShapeNamed(excel.document_element(), c.shape), "txBody");
    ASSERT_TRUE(want);
    pugi::xml_document doc;
    const pugi::xml_node got = GeneratedBody(doc, c.text_box, c.locale);
    EXPECT_EQ(Diff(got, want), "") << Xml(got);

    // A body without paragraphs takes the same default paragraph.
    pugi::xml_document bare;
    const pugi::xml_node sp = ParseShape(bare, "<xdr:txBody><a:bodyPr/><a:lstStyle/></xdr:txBody>", c.text_box);
    append_default_paragraph(child_local(sp, "txBody"), c.text_box, c.locale);
    EXPECT_EQ(Diff(child_local(child_local(sp, "txBody"), "p"), child_local(want, "p")), "");
  }

  const std::pair<ExcelLocale, const char*> langs[] = {
      {ExcelLocale::kJaJP, "kumimoji=1 lang=ja-JP altLang=en-US sz=1100"},
      {ExcelLocale::kEnUS, "lang=en-US sz=1100"},
      {ExcelLocale::kDeDE, "lang=de-DE sz=1100"},
      {ExcelLocale::kFrFR, "lang=fr-FR sz=1100"},
      {ExcelLocale::kZhCN, "lang=zh-CN altLang=en-US sz=1100"},
      {ExcelLocale::kKoKR, "lang=ko-KR altLang=en-US sz=1100"},
      {ExcelLocale::kThTH, "lang=th-TH sz=1100"},
      {ExcelLocale::kEsES, "lang=es-ES_tradnl sz=1100"},
      {ExcelLocale::kEsMX, "lang=es-MX sz=1100"},
      {ExcelLocale::kPtBR, "lang=pt-BR sz=1100"},
      {ExcelLocale::kRuRU, "lang=ru-RU sz=1100"},
      {ExcelLocale::kZhTW, "lang=zh-TW altLang=en-US sz=1100"},
      {ExcelLocale::kItIT, "lang=it-IT sz=1100"},
      {ExcelLocale::kNlNL, "lang=nl-NL sz=1100"},
  };
  for (const auto& [locale, attrs] : langs) {
    for (const bool text_box : {false, true}) {
      pugi::xml_document doc;
      const pugi::xml_node body = GeneratedBody(doc, text_box, locale);
      EXPECT_EQ(Attrs(child_local(child_local(body, "p"), "endParaRPr")), attrs) << static_cast<int>(locale);
    }
  }
}

// ---------------------------------------------------------------------------
// Writing: the pairwise matrix
// ---------------------------------------------------------------------------

enum class Key { kAnchor, kAlign, kInsetL, kInsetT, kInsetR, kInsetB, kSize, kColor };
enum class Body { kNone, kNoParagraph, kEmpty, kOneRun, kTwoParagraphs, kFieldOnly, kMixedRuns, kRunWithLatin };

const char* BodyXml(Body body) {
  switch (body) {
    case Body::kNone:
      return "";
    case Body::kNoParagraph:
      return "<xdr:txBody><a:bodyPr rtlCol=\"0\" anchor=\"t\"/><a:lstStyle/></xdr:txBody>";
    case Body::kEmpty:
      return "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" "
             "anchor=\"t\"/><a:lstStyle/>"
             "<a:p><a:pPr algn=\"l\"/><a:endParaRPr kumimoji=\"1\" lang=\"ja-JP\" altLang=\"en-US\" sz=\"1100\"/></a:p>"
             "</xdr:txBody>";
    case Body::kOneRun:
      return "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" lIns=\"91440\" tIns=\"45720\" "
             "rIns=\"91440\" bIns=\"45720\" rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/><a:p><a:pPr marL=\"0\" "
             "algn=\"ctr\"/><a:r><a:rPr lang=\"en-US\" sz=\"1200\"><a:solidFill><a:srgbClr val=\"00FF00\"/>"
             "</a:solidFill></a:rPr><a:t>one</a:t></a:r><a:endParaRPr lang=\"en-US\" sz=\"1200\"/></a:p></xdr:txBody>";
    case Body::kTwoParagraphs:
      return "<xdr:txBody><a:bodyPr wrap=\"square\" lIns=\"0\" rtlCol=\"0\" anchor=\"b\"/><a:lstStyle/><a:p>"
             "<a:pPr algn=\"r\"/><a:r><a:rPr lang=\"en-US\" sz=\"1100\"/><a:t>a</a:t></a:r><a:br><a:rPr "
             "lang=\"en-US\" sz=\"1100\"/></a:br><a:r><a:t>b</a:t></a:r></a:p><a:p/></xdr:txBody>";
    case Body::kFieldOnly:
      return "<xdr:txBody><a:bodyPr wrap=\"square\" rtlCol=\"0\"/><a:lstStyle/><a:p><a:pPr marL=\"0\" rtl=\"0\"/>"
             "<a:fld id=\"{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}\" type=\"slidenum\"><a:t>1</a:t></a:fld>"
             "<a:endParaRPr lang=\"en-US\" sz=\"1100\"/></a:p></xdr:txBody>";
    case Body::kMixedRuns:
      return "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" bIns=\"0\" rtlCol=\"0\" anchor=\"t\"/>"
             "<a:lstStyle/><a:p><a:pPr algn=\"l\"/><a:r><a:rPr lang=\"en-US\" sz=\"1100\"><a:solidFill><a:srgbClr "
             "val=\"FF0000\"/></a:solidFill></a:rPr><a:t>x</a:t></a:r><a:r><a:rPr lang=\"en-US\" sz=\"1800\" "
             "b=\"1\"><a:solidFill><a:schemeClr val=\"accent1\"><a:lumMod val=\"75000\"/></a:schemeClr></a:solidFill>"
             "</a:rPr><a:t>y</a:t></a:r><a:r><a:rPr lang=\"en-US\" sz=\"900\"><a:noFill/></a:rPr><a:t>z</a:t></a:r>"
             "<a:endParaRPr lang=\"en-US\" sz=\"1400\"><a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill>"
             "</a:endParaRPr></a:p></xdr:txBody>";
    case Body::kRunWithLatin:
      return "<xdr:txBody><a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" vert=\"horz\" rIns=\"91440\" "
             "rtlCol=\"0\" anchor=\"t\"/><a:lstStyle/><a:p><a:r><a:rPr lang=\"en-US\" sz=\"1100\"><a:latin "
             "typeface=\"Arial\"/><a:cs typeface=\"Arial\"/></a:rPr><a:t>w</a:t></a:r><a:endParaRPr lang=\"en-US\" "
             "sz=\"1100\"><a:ln w=\"9525\"><a:solidFill><a:srgbClr val=\"000000\"/></a:solidFill></a:ln><a:latin "
             "typeface=\"Arial\"/></a:endParaRPr></a:p></xdr:txBody>";
  }
  return "";
}

struct KeyInfo {
  std::uint32_t bit;
  const char* attr;  // bodyPr / pPr / rPr attribute; null for the colour
  const char* value;
};

KeyInfo InfoOf(Key key) {
  switch (key) {
    case Key::kAnchor:
      return {text_prop_field::kAnchor, "anchor", "ctr"};
    case Key::kAlign:
      return {text_prop_field::kAlign, "algn", "r"};
    case Key::kInsetL:
      return {text_prop_field::kInsetLeft, "lIns", "127000"};
    case Key::kInsetT:
      return {text_prop_field::kInsetTop, "tIns", "139700"};
    case Key::kInsetR:
      return {text_prop_field::kInsetRight, "rIns", "152400"};
    case Key::kInsetB:
      return {text_prop_field::kInsetBottom, "bIns", "165100"};
    case Key::kSize:
      return {text_prop_field::kFontSize, "sz", "1400"};
    case Key::kColor:
      return {text_prop_field::kFontColor, nullptr, nullptr};
  }
  return {};
}

DrawingColor Red() {
  DrawingColor c;
  c.base.kind = ColorSpec::Kind::kRgb;
  c.base.rgb = 0xFFFF0000U;
  return c;
}

ShapeTextProps EveryKeySet() {
  ShapeTextProps p;
  p.anchor = ShapeTextAnchor::kCenter;
  p.align = ShapeTextAlign::kRight;
  p.inset_left_pt = 10.0;
  p.inset_top_pt = 11.0;
  p.inset_right_pt = 12.0;
  p.inset_bottom_pt = 13.0;
  p.font_size_pt = 14.0;
  p.font_color = Red();
  return p;
}

bool IsFill(const pugi::xml_node& n) {
  const std::string_view name = local_name(n);
  return name == "noFill" || name == "solidFill" || name == "gradFill" || name == "blipFill" || name == "pattFill" ||
         name == "grpFill";
}

bool IsRun(const pugi::xml_node& n) {
  return local_name(n) == "r" || local_name(n) == "fld";
}

/// Schema rank of a known attribute; attributes outside the list rank last.
std::size_t Rank(std::string_view name, const std::vector<std::string_view>& order) {
  for (std::size_t i = 0; i < order.size(); ++i) {
    if (order[i] == name) {
      return i;
    }
  }
  return order.size();
}

void ExpectSchemaOrder(const pugi::xml_node& node, const std::vector<std::string_view>& order) {
  std::size_t last = 0;
  for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute()) {
    const std::size_t r = Rank(a.name(), order);
    EXPECT_GE(r, last) << a.name() << " in " << Xml(node);
    last = r;
  }
}

const std::vector<std::string_view> kBodyPrOrder = {"vertOverflow", "horzOverflow", "vert", "wrap",   "lIns",
                                                    "tIns",         "rIns",         "bIns", "rtlCol", "anchor"};
const std::vector<std::string_view> kPPrOrder = {"marL", "algn", "rtl"};

/// The holders a run-level key writes: every run's `a:rPr` and every paragraph mark.
std::vector<pugi::xml_node> Holders(const pugi::xml_node& body) {
  std::vector<pugi::xml_node> out;
  for (const pugi::xml_node& p : children_local(body, "p")) {
    for (pugi::xml_node c = p.first_child(); c; c = c.next_sibling()) {
      if (IsRun(c) && child_local(c, "rPr")) {
        out.push_back(child_local(c, "rPr"));
      }
    }
    if (const pugi::xml_node end = child_local(p, "endParaRPr")) {
      out.push_back(end);
    }
  }
  return out;
}

std::size_t CountNamed(const pugi::xml_node& root, std::string_view name) {
  std::size_t n = 0;
  for (pugi::xml_node c = root.first_child(); c; c = c.next_sibling()) {
    n += (local_name(c) == name ? 1U : 0U) + CountNamed(c, name);
  }
  return n;
}

struct Row {
  Key key;
  bool set;
  Body body;
  bool text_box;
};

// All pairs of key x op x body x text_box, seeded with the run_with_latin, mixed_runs, field_only, no_paragraph and
// none cases each SET; 64 rows.
constexpr Row kRows[] = {
    {Key::kColor, true, Body::kRunWithLatin, false},
    {Key::kColor, true, Body::kMixedRuns, true},
    {Key::kSize, true, Body::kFieldOnly, false},
    {Key::kAlign, true, Body::kNoParagraph, true},
    {Key::kColor, true, Body::kNone, false},
    {Key::kAlign, true, Body::kTwoParagraphs, false},
    {Key::kAnchor, false, Body::kEmpty, true},
    {Key::kInsetL, false, Body::kOneRun, false},
    {Key::kInsetT, false, Body::kNone, true},
    {Key::kInsetR, false, Body::kTwoParagraphs, true},
    {Key::kInsetB, false, Body::kNoParagraph, false},
    {Key::kSize, false, Body::kRunWithLatin, true},
    {Key::kInsetT, true, Body::kEmpty, false},
    {Key::kInsetB, true, Body::kOneRun, true},
    {Key::kAnchor, false, Body::kMixedRuns, false},
    {Key::kInsetL, false, Body::kFieldOnly, true},
    {Key::kInsetR, true, Body::kNone, false},
    {Key::kAlign, false, Body::kEmpty, true},
    {Key::kAnchor, true, Body::kNoParagraph, true},
    {Key::kInsetL, true, Body::kTwoParagraphs, false},
    {Key::kColor, false, Body::kOneRun, true},
    {Key::kInsetT, false, Body::kFieldOnly, false},
    {Key::kInsetR, true, Body::kMixedRuns, true},
    {Key::kInsetB, false, Body::kRunWithLatin, false},
    {Key::kSize, true, Body::kNone, true},
    {Key::kAnchor, false, Body::kOneRun, false},
    {Key::kAlign, true, Body::kFieldOnly, true},
    {Key::kInsetL, false, Body::kNoParagraph, false},
    {Key::kInsetT, true, Body::kTwoParagraphs, true},
    {Key::kInsetR, false, Body::kEmpty, false},
    {Key::kInsetB, true, Body::kMixedRuns, true},
    {Key::kAnchor, false, Body::kRunWithLatin, false},
    {Key::kSize, true, Body::kNoParagraph, true},
    {Key::kAlign, false, Body::kNone, false},
    {Key::kInsetL, true, Body::kEmpty, true},
    {Key::kInsetT, false, Body::kOneRun, false},
    {Key::kInsetR, true, Body::kFieldOnly, true},
    {Key::kInsetB, false, Body::kTwoParagraphs, false},
    {Key::kSize, true, Body::kMixedRuns, true},
    {Key::kAlign, false, Body::kRunWithLatin, false},
    {Key::kColor, true, Body::kNoParagraph, true},
    {Key::kAnchor, false, Body::kNone, false},
    {Key::kInsetL, true, Body::kMixedRuns, true},
    {Key::kInsetT, false, Body::kRunWithLatin, false},
    {Key::kInsetR, true, Body::kOneRun, true},
    {Key::kInsetB, false, Body::kEmpty, false},
    {Key::kSize, true, Body::kTwoParagraphs, true},
    {Key::kColor, false, Body::kFieldOnly, false},
    {Key::kAnchor, true, Body::kTwoParagraphs, true},
    {Key::kAlign, false, Body::kOneRun, false},
    {Key::kInsetL, true, Body::kNone, true},
    {Key::kInsetT, false, Body::kNoParagraph, false},
    {Key::kInsetR, true, Body::kRunWithLatin, true},
    {Key::kInsetB, false, Body::kFieldOnly, false},
    {Key::kSize, true, Body::kEmpty, true},
    {Key::kAlign, false, Body::kMixedRuns, false},
    {Key::kColor, true, Body::kEmpty, true},
    {Key::kAnchor, false, Body::kFieldOnly, false},
    {Key::kInsetL, true, Body::kRunWithLatin, true},
    {Key::kInsetT, false, Body::kMixedRuns, false},
    {Key::kInsetR, true, Body::kNoParagraph, true},
    {Key::kInsetB, false, Body::kNone, false},
    {Key::kSize, true, Body::kOneRun, true},
    {Key::kColor, false, Body::kTwoParagraphs, false},
};

void CheckRow(const Workbook& wb, const Row& row) {
  pugi::xml_document doc;
  const pugi::xml_node sp = ParseShape(doc, BodyXml(row.body), row.text_box);
  const KeyInfo info = InfoOf(row.key);
  const bool run_key = row.key == Key::kSize || row.key == Key::kColor;
  const bool body_key = !run_key && row.key != Key::kAlign;

  // Paragraph marks present before the write, per paragraph that has runs.
  std::vector<bool> mark_with_runs;
  for (const pugi::xml_node& p : children_local(child_local(sp, "txBody"), "p")) {
    bool runs = false;
    for (pugi::xml_node c = p.first_child(); c; c = c.next_sibling()) {
      runs = runs || IsRun(c);
    }
    if (runs) {
      mark_with_runs.push_back(static_cast<bool>(child_local(p, "endParaRPr")));
    }
  }
  const std::size_t rpr_before = CountNamed(sp, "rPr");
  const std::size_t marks_before = CountNamed(sp, "endParaRPr");

  const ShapeTextProps props = row.set ? EveryKeySet() : ShapeTextProps{};
  ASSERT_TRUE(static_cast<bool>(write_text_props(sp, props, info.bit, row.text_box, ExcelLocale::kJaJP)));
  const pugi::xml_node body = child_local(sp, "txBody");
  const std::string xml = Xml(sp);
  SCOPED_TRACE(xml);

  if (!row.set && row.body == Body::kNone) {
    EXPECT_FALSE(body);
    return;
  }
  ASSERT_TRUE(body);
  const pugi::xml_node pr = child_local(body, "bodyPr");
  const std::vector<pugi::xml_node> paragraphs = children_local(body, "p");
  if (row.set) {
    EXPECT_FALSE(paragraphs.empty());
  }
  if (row.body == Body::kNone) {
    EXPECT_EQ(static_cast<bool>(pr.attribute("vert")), row.text_box);
    EXPECT_EQ(std::string_view(pr.attribute("horzOverflow").value()), "clip");
  }
  if (!row.set || (row.body != Body::kNone && row.body != Body::kNoParagraph)) {
    if (!(row.set && run_key)) {
      EXPECT_EQ(CountNamed(sp, "rPr"), rpr_before);
      EXPECT_EQ(CountNamed(sp, "endParaRPr"), marks_before);
    }
  }
  ExpectSchemaOrder(pr, kBodyPrOrder);

  const ShapeTextProps read = read_text_props(wb, sp);
  if (body_key) {
    if (row.set) {
      EXPECT_EQ(std::string_view(pr.attribute(info.attr).value()), info.value);
    } else {
      EXPECT_FALSE(pr.attribute(info.attr));
    }
  }
  if (row.key == Key::kAnchor) {
    EXPECT_EQ(read.anchor, row.set ? std::optional<ShapeTextAnchor>(ShapeTextAnchor::kCenter) : std::nullopt);
  }
  if (row.key == Key::kInsetL) {
    EXPECT_EQ(read.inset_left_pt, row.set ? std::optional<double>(10.0) : std::nullopt);
  }

  if (row.key == Key::kAlign) {
    for (const pugi::xml_node& p : paragraphs) {
      const pugi::xml_node ppr = child_local(p, "pPr");
      if (row.set) {
        ASSERT_TRUE(ppr);
        EXPECT_TRUE(ppr == p.first_child());
        EXPECT_EQ(std::string_view(ppr.attribute("algn").value()), "r");
        ExpectSchemaOrder(ppr, kPPrOrder);
      } else if (ppr) {
        EXPECT_FALSE(ppr.attribute("algn"));
        EXPECT_TRUE(ppr.first_attribute() || ppr.first_child());
      }
    }
    EXPECT_EQ(read.align, row.set ? std::optional<ShapeTextAlign>(ShapeTextAlign::kRight) : std::nullopt);
  }

  if (!run_key) {
    return;
  }
  // Runs, paragraph marks and line breaks after the write.
  std::size_t with_runs = 0;
  for (const pugi::xml_node& p : paragraphs) {
    bool runs = false;
    for (pugi::xml_node c = p.first_child(); c; c = c.next_sibling()) {
      if (local_name(c) == "br") {
        const pugi::xml_node br_pr = child_local(c, "rPr");
        EXPECT_TRUE(!br_pr || std::string_view(br_pr.attribute("sz").value()) == "1100");
        for (pugi::xml_node f = br_pr.first_child(); f; f = f.next_sibling()) {
          EXPECT_FALSE(IsFill(f));
        }
      } else if (IsRun(c)) {
        runs = true;
        if (row.set) {
          ASSERT_TRUE(child_local(c, "rPr"));
          EXPECT_TRUE(child_local(c, "rPr") == c.first_child());
        }
      }
    }
    const pugi::xml_node end = child_local(p, "endParaRPr");
    if (runs) {
      ASSERT_LT(with_runs, mark_with_runs.size());
      EXPECT_EQ(static_cast<bool>(end), mark_with_runs[with_runs]);
      ++with_runs;
    } else if (row.set) {
      ASSERT_TRUE(end);
      EXPECT_TRUE(end == p.last_child());
    }
  }
  for (const pugi::xml_node& holder : Holders(body)) {
    if (row.key == Key::kSize) {
      if (row.set) {
        EXPECT_EQ(std::string_view(holder.attribute("sz").value()), "1400");
      } else {
        EXPECT_FALSE(holder.attribute("sz"));
      }
      continue;
    }
    std::vector<pugi::xml_node> fills;
    for (pugi::xml_node c = holder.first_child(); c; c = c.next_sibling()) {
      if (IsFill(c)) {
        fills.push_back(c);
      }
    }
    if (!row.set) {
      EXPECT_TRUE(fills.empty());
      // A fill inside the outline is the outline's, not the text's.
      if (const pugi::xml_node ln = child_local(holder, "ln")) {
        EXPECT_TRUE(child_local(ln, "solidFill"));
      }
      continue;
    }
    ASSERT_EQ(fills.size(), 1U);
    EXPECT_EQ(local_name(fills[0]), "solidFill");
    EXPECT_EQ(Xml(fills[0].first_child()), "<a:srgbClr val=\"FF0000\"/>");
    const pugi::xml_node ln = child_local(holder, "ln");
    EXPECT_TRUE(fills[0] == (ln ? ln.next_sibling() : holder.first_child()));
    if (const pugi::xml_node latin = child_local(holder, "latin")) {
      EXPECT_TRUE(fills[0].next_sibling() == latin);
    }
  }
  if (row.key == Key::kSize) {
    EXPECT_EQ(read.font_size_pt, row.set ? std::optional<double>(14.0) : std::nullopt);
  } else {
    EXPECT_EQ(read.font_color.has_value(), row.set);
  }
}

TEST(ShapeTextBody, WriteMatrix) {
  const Workbook wb = Workbook::create();
  for (const Row& row : kRows) {
    SCOPED_TRACE("key " + std::to_string(static_cast<int>(row.key)) + (row.set ? " set" : " clear") + " body " +
                 std::to_string(static_cast<int>(row.body)) + (row.text_box ? " text box" : " shape"));
    CheckRow(wb, row);
  }
}

TEST(ShapeTextBody, SetMatchesExcelsSave) {
  // The rectangle Excel saved with no text change, given each key as Excel wrote it.
  const Workbook wb = ReadFixture("text_properties.xlsx");
  pugi::xml_document doc;
  LoadDrawing(wb, doc);
  struct Case {
    const char* changed;
    std::uint32_t bit;
  };
  const Case cases[] = {
      {"T_vmiddle", text_prop_field::kAnchor},    {"T_hright", text_prop_field::kAlign},
      {"T_size14", text_prop_field::kFontSize},   {"T_red", text_prop_field::kFontColor},
      {"T_mleft10", text_prop_field::kInsetLeft}, {"T_mright11", text_prop_field::kInsetRight},
      {"T_mtop12", text_prop_field::kInsetTop},   {"T_mbottom13", text_prop_field::kInsetBottom},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.changed);
    pugi::xml_document plain;
    plain.append_copy(doc.document_element());
    const pugi::xml_node sp = ShapeNamed(plain.document_element(), "T_plain");
    ASSERT_TRUE(sp);
    const ShapeTextProps want = read_text_props(wb, ShapeNamed(doc.document_element(), c.changed));
    ASSERT_TRUE(static_cast<bool>(write_text_props(sp, want, c.bit, false, ExcelLocale::kJaJP)));
    EXPECT_EQ(Xml(child_local(sp, "txBody")),
              Xml(child_local(ShapeNamed(doc.document_element(), c.changed), "txBody")));
  }
}

// ---------------------------------------------------------------------------
// Range checks
// ---------------------------------------------------------------------------

/// Writes `props` for `bits` into a one-run shape; returns the error code (kOk on success) and, when asked, the
/// message and the resulting body.
FormulonErrorCode WriteOneRun(const ShapeTextProps& props, std::uint32_t bits, std::string* message = nullptr,
                              std::string* body_out = nullptr) {
  pugi::xml_document doc;
  const pugi::xml_node sp = ParseShape(doc, BodyXml(Body::kOneRun), false);
  const std::string before = Xml(sp);
  const auto result = write_text_props(sp, props, bits, false, ExcelLocale::kJaJP);
  if (body_out != nullptr) {
    *body_out = Xml(child_local(sp, "txBody"));
  }
  if (result) {
    return FormulonErrorCode::kOk;
  }
  EXPECT_EQ(Xml(sp), before) << "a refused write changed the shape";
  if (message != nullptr) {
    *message = result.error().message();
  }
  return result.error().code;
}

bool LeadsWith(const std::string& message, const char* field) {
  return message.rfind(std::string(field) + " ", 0) == 0;
}

TEST(ShapeTextBody, FontSizeRange) {
  const double inf = std::numeric_limits<double>::infinity();
  for (const double bad : {0.0, -0.0, 0.996, -1.0, 4000.004, std::nan(""), inf, -inf}) {
    ShapeTextProps p;
    p.font_size_pt = bad;
    std::string message;
    EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontSize, &message), FormulonErrorCode::kInvalidArgument) << bad;
    EXPECT_TRUE(LeadsWith(message, "font_size_pt")) << message;
  }
  const std::pair<double, const char*> good[] = {
      {1.0, "sz=\"100\""}, {10.5, "sz=\"1050\""}, {4000.0, "sz=\"400000\""}, {10.557, "sz=\"1056\""}};
  for (const auto& [value, attr] : good) {
    ShapeTextProps p;
    p.font_size_pt = value;
    std::string body;
    EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontSize, nullptr, &body), FormulonErrorCode::kOk) << value;
    EXPECT_NE(body.find(std::string("<a:rPr lang=\"en-US\" ") + attr), std::string::npos) << body;
  }
}

TEST(ShapeTextBody, InsetRange) {
  const double inf = std::numeric_limits<double>::infinity();
  const std::pair<std::uint32_t, const char*> keys[] = {{text_prop_field::kInsetLeft, "text_inset_left_pt"},
                                                        {text_prop_field::kInsetTop, "text_inset_top_pt"},
                                                        {text_prop_field::kInsetRight, "text_inset_right_pt"},
                                                        {text_prop_field::kInsetBottom, "text_inset_bottom_pt"}};
  for (const auto& [bit, field] : keys) {
    for (const double bad : {std::nan(""), inf, -inf, 169094.0, -169094.0, 1e300}) {
      ShapeTextProps p;
      p.inset_left_pt = p.inset_top_pt = p.inset_right_pt = p.inset_bottom_pt = bad;
      std::string message;
      EXPECT_EQ(WriteOneRun(p, bit, &message), FormulonErrorCode::kInvalidArgument) << field << " " << bad;
      EXPECT_TRUE(LeadsWith(message, field)) << message;
    }
  }
  const std::pair<double, const char*> good[] = {{0.0, "lIns=\"0\""},
                                                 {-0.0, "lIns=\"0\""},
                                                 {0.1, "lIns=\"1270\""},
                                                 {-1.0, "lIns=\"-12700\""},
                                                 {169093.0, "lIns=\"2147481100\""}};
  for (const auto& [value, attr] : good) {
    ShapeTextProps p;
    p.inset_left_pt = value;
    std::string body;
    EXPECT_EQ(WriteOneRun(p, text_prop_field::kInsetLeft, nullptr, &body), FormulonErrorCode::kOk) << value;
    EXPECT_NE(body.find(attr), std::string::npos) << body;
  }
}

TEST(ShapeTextBody, FontColorRange) {
  DrawingColor many = Red();
  many.transforms.assign(drawing_color::kMaxTransforms, ColorTransform{"lumMod", 90000});
  ShapeTextProps p;
  p.font_color = many;
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontColor), FormulonErrorCode::kOk);
  many.transforms.push_back(ColorTransform{"lumMod", 90000});
  p.font_color = many;
  std::string message;
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontColor, &message), FormulonErrorCode::kSecurityResourceLimit);

  DrawingColor theme;
  theme.base.kind = ColorSpec::Kind::kTheme;
  theme.base.theme = 12;
  p.font_color = theme;
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontColor, &message), FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(LeadsWith(message, "font_color")) << message;
  theme.base.theme = 11;
  theme.base.tint = 0.5;
  theme.transforms.push_back(ColorTransform{"shade", 50000});
  p.font_color = theme;
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontColor), FormulonErrorCode::kInvalidArgument);

  DrawingColor indexed;
  indexed.base.kind = ColorSpec::Kind::kIndexed;
  p.font_color = indexed;
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontColor), FormulonErrorCode::kInvalidArgument);

  // A colour read back with its rendered value writes the base and transforms only.
  DrawingColor read = Red();
  read.resolved_argb = 0xFF123456U;
  read.resolved_alpha = 100000U;
  p.font_color = read;
  std::string body;
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kFontColor, nullptr, &body), FormulonErrorCode::kOk);
  EXPECT_NE(body.find("<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>"), std::string::npos) << body;
}

TEST(ShapeTextBody, EnumsAndCheckBeforeWrite) {
  ShapeTextProps p;
  std::string message;
  p.anchor = static_cast<ShapeTextAnchor>(5);
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kAnchor, &message), FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(LeadsWith(message, "text_anchor")) << message;
  p.anchor = static_cast<ShapeTextAnchor>(-1);
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kAnchor), FormulonErrorCode::kInvalidArgument);
  p.align = static_cast<ShapeTextAlign>(7);
  EXPECT_EQ(WriteOneRun(p, text_prop_field::kAlign, &message), FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(LeadsWith(message, "text_align")) << message;

  // A bad value anywhere in the write leaves every key unwritten.
  ShapeTextProps mixed = EveryKeySet();
  mixed.font_size_pt = 0.5;
  EXPECT_EQ(WriteOneRun(mixed, 0xFFU), FormulonErrorCode::kInvalidArgument);
  // A field the mask does not name is not checked.
  EXPECT_EQ(WriteOneRun(mixed, text_prop_field::kAnchor), FormulonErrorCode::kOk);
}

// ---------------------------------------------------------------------------
// Prefixes, mixed masks and element placement
// ---------------------------------------------------------------------------

std::size_t CountNamespaceDecls(const pugi::xml_node& node) {
  std::size_t n = 0;
  for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute()) {
    const std::string_view name = a.name();
    n += name == "xmlns" || name.rfind("xmlns:", 0) == 0 ? 1U : 0U;
  }
  for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling()) {
    n += CountNamespaceDecls(c);
  }
  return n;
}

/// Every element below `node` carries `prefix`.
void ExpectPrefix(const pugi::xml_node& node, std::string_view prefix) {
  for (pugi::xml_node c = node.first_child(); c; c = c.next_sibling()) {
    if (c.type() == pugi::node_element) {
      EXPECT_EQ(std::string_view(c.name()).substr(0, prefix.size()), prefix) << c.name();
      ExpectPrefix(c, prefix);
    }
  }
}

TEST(ShapeTextBody, CreatedElementsUseTheBoundPrefix) {
  const std::string kXdr = "xmlns:xdr=\"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing\"";
  const std::string kMain = "\"http://schemas.openxmlformats.org/drawingml/2006/main\"";
  struct Case {
    const char* label;
    std::string xml;
    const char* prefix;
  };
  const Case cases[] = {
      {"non-a prefix on the root",
       "<xdr:wsDr " + kXdr + " xmlns:d=" + kMain +
           "><xdr:twoCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"S\"/><xdr:cNvSpPr/></xdr:nvSpPr>"
           "<xdr:spPr/><xdr:txBody><d:lstStyle/><d:p><d:r><d:t>x</d:t></d:r></d:p><d:p/></xdr:txBody></xdr:sp>"
           "<xdr:clientData/></xdr:twoCellAnchor></xdr:wsDr>",
       "d:"},
      {"declared on the text body only",
       "<xdr:wsDr " + kXdr +
           "><xdr:twoCellAnchor><xdr:sp><xdr:nvSpPr><xdr:cNvPr id=\"2\" name=\"S\"/><xdr:cNvSpPr/></xdr:nvSpPr>"
           "<xdr:spPr/><xdr:txBody xmlns:a=" +
           kMain +
           "><a:lstStyle/><a:p><a:r><a:t>x</a:t></a:r></a:p><a:p/></xdr:txBody></xdr:sp><xdr:clientData/>"
           "</xdr:twoCellAnchor></xdr:wsDr>",
       "a:"},
  };
  const Workbook wb = Workbook::create();
  for (const Case& c : cases) {
    SCOPED_TRACE(c.label);
    pugi::xml_document doc;
    ASSERT_TRUE(doc.load_string(c.xml.c_str()));
    const pugi::xml_node sp =
        doc.document_element().find_node([](const pugi::xml_node& n) { return local_name(n) == "sp"; });
    const std::size_t decls = CountNamespaceDecls(doc);

    // A clear creates nothing and declares nothing.
    ASSERT_TRUE(static_cast<bool>(write_text_props(sp, ShapeTextProps{}, 0xFFU, false, ExcelLocale::kJaJP)));
    EXPECT_EQ(CountNamespaceDecls(doc), decls);

    ASSERT_TRUE(static_cast<bool>(write_text_props(sp, EveryKeySet(), 0xFFU, false, ExcelLocale::kJaJP)));
    EXPECT_EQ(CountNamespaceDecls(doc), decls) << Xml(doc);
    const pugi::xml_node body = child_local(sp, "txBody");
    ExpectPrefix(body, c.prefix);
    const std::string p = c.prefix;
    EXPECT_TRUE(child_local(body, "bodyPr")) << Xml(body);
    EXPECT_NE(Xml(body).find("<" + p + "pPr algn=\"r\"/><" + p + "r><" + p + "rPr sz=\"1400\"><" + p + "solidFill><" +
                             p + "srgbClr val=\"FF0000\"/>"),
              std::string::npos)
        << Xml(body);
    EXPECT_NE(Xml(body).find("<" + p + "endParaRPr sz=\"1400\">"), std::string::npos) << Xml(body);
    EXPECT_EQ(read_text_props(wb, sp).font_size_pt, std::optional<double>(14.0));
  }
}

TEST(ShapeTextBody, MixedMaskInOneWrite) {
  // Font size set and colour cleared on a run without properties: the run gains `sz` only, the mark loses its fill.
  {
    pugi::xml_document doc;
    const pugi::xml_node sp = ParseShape(doc,
                                         "<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>x</a:t></a:r>"
                                         "<a:endParaRPr sz=\"1100\"><a:solidFill><a:srgbClr val=\"0000FF\"/>"
                                         "</a:solidFill></a:endParaRPr></a:p></xdr:txBody>",
                                         false);
    ShapeTextProps p;
    p.font_size_pt = 14.0;
    ASSERT_TRUE(static_cast<bool>(
        write_text_props(sp, p, text_prop_field::kFontSize | text_prop_field::kFontColor, false, ExcelLocale::kJaJP)));
    EXPECT_EQ(Xml(child_local(child_local(sp, "txBody"), "p")),
              "<a:p><a:r><a:rPr sz=\"1400\"/><a:t>x</a:t></a:r><a:endParaRPr sz=\"1400\"/></a:p>");
  }
  // A run key set beside an inset clear.
  {
    pugi::xml_document doc;
    const pugi::xml_node sp = ParseShape(doc, BodyXml(Body::kOneRun), false);
    ShapeTextProps p;
    p.font_size_pt = 9.0;
    ASSERT_TRUE(static_cast<bool>(
        write_text_props(sp, p, text_prop_field::kFontSize | text_prop_field::kInsetLeft, false, ExcelLocale::kJaJP)));
    const pugi::xml_node body = child_local(sp, "txBody");
    EXPECT_EQ(Attrs(child_local(body, "bodyPr")),
              "vertOverflow=clip horzOverflow=clip tIns=45720 rIns=91440 bIns=45720 rtlCol=0 anchor=ctr");
    EXPECT_EQ(Attrs(child_local(child_local(child_local(body, "p"), "r"), "rPr")), "lang=en-US sz=900");
    EXPECT_EQ(Attrs(child_local(child_local(body, "p"), "endParaRPr")), "lang=en-US sz=900");
  }
}

TEST(ShapeTextBody, FieldPropertiesGoBeforeItsParagraphProperties) {
  pugi::xml_document doc;
  const pugi::xml_node sp =
      ParseShape(doc,
                 "<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id=\"{B6F15528-21DE-4FAA-801E-"
                 "634DDDAF4B2B}\" type=\"slidenum\"><a:pPr/><a:t>1</a:t></a:fld></a:p></xdr:txBody>",
                 false);
  ShapeTextProps p;
  p.font_size_pt = 12.0;
  ASSERT_TRUE(static_cast<bool>(write_text_props(sp, p, text_prop_field::kFontSize, false, ExcelLocale::kJaJP)));
  const pugi::xml_node fld = child_local(child_local(child_local(sp, "txBody"), "p"), "fld");
  EXPECT_EQ(Xml(fld),
            "<a:fld id=\"{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}\" type=\"slidenum\"><a:rPr sz=\"1200\"/><a:pPr/>"
            "<a:t>1</a:t></a:fld>");
}

TEST(ShapeTextBody, RunPropertiesKeepSchemaOrder) {
  pugi::xml_document doc;
  const pugi::xml_node sp = ParseShape(
      doc,
      "<xdr:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr kumimoji=\"1\" lang=\"en-US\" b=\"1\" kern=\"1200\">"
      "<a:ln w=\"9525\"/><a:effectLst/><a:latin typeface=\"Arial\"/></a:rPr><a:t>x</a:t></a:r></a:p><a:p>"
      "<a:endParaRPr lang=\"en-US\" b=\"1\"><a:latin typeface=\"Arial\"/></a:endParaRPr></a:p></xdr:txBody>",
      false);
  ShapeTextProps p;
  p.font_size_pt = 14.0;
  p.font_color = Red();
  ASSERT_TRUE(static_cast<bool>(
      write_text_props(sp, p, text_prop_field::kFontSize | text_prop_field::kFontColor, false, ExcelLocale::kJaJP)));
  const std::vector<pugi::xml_node> paragraphs = children_local(child_local(sp, "txBody"), "p");
  ASSERT_EQ(paragraphs.size(), 2U);
  EXPECT_EQ(Xml(child_local(child_local(paragraphs[0], "r"), "rPr")),
            "<a:rPr kumimoji=\"1\" lang=\"en-US\" sz=\"1400\" b=\"1\" kern=\"1200\"><a:ln w=\"9525\"/><a:solidFill>"
            "<a:srgbClr val=\"FF0000\"/></a:solidFill><a:effectLst/><a:latin typeface=\"Arial\"/></a:rPr>");
  EXPECT_EQ(Xml(child_local(paragraphs[1], "endParaRPr")),
            "<a:endParaRPr lang=\"en-US\" sz=\"1400\" b=\"1\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>"
            "<a:latin typeface=\"Arial\"/></a:endParaRPr>");
}

}  // namespace
}  // namespace formulon
