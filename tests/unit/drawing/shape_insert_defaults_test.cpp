#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "chart/chart_model.h"
#include "drawing/drawing_color.h"
#include "drawing/drawing_xml.h"
#include "drawing/shape_edit.h"
#include "drawing/shape_text_body.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "io/ooxml_reader.h"
#include "passthrough_part.h"
#include "pugixml.hpp"
#include "styles.h"
#include "workbook.h"

namespace formulon {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr const char* kCtDrawing = "application/vnd.openxmlformats-officedocument.drawing+xml";
constexpr const char* kDrawingPath = "xl/drawings/drawing1.xml";
constexpr const char* kWsDrOpen =
    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>\r\n"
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

template <typename T>
FormulonErrorCode Code(const Expected<T, Error>& result) {
  return result ? FormulonErrorCode::kOk : result.error().code;
}

Workbook ReadFixture(const std::string& name, ExcelProfile profile) {
  const std::string path = std::string(FORMULON_FIXTURES_DIR) + "/excel/shapes/" + name;
  Bytes bytes;
  if (FILE* file = std::fopen(path.c_str(), "rb")) {
    for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
      bytes.push_back(static_cast<std::uint8_t>(c));
    }
    std::fclose(file);
  }
  io::ReadOptions options;
  options.profile = profile;
  auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()}, options);
  if (!read) {
    ADD_FAILURE() << "cannot read " << path;
    return Workbook::create_for_profile(profile);
  }
  return std::move(read.value().workbook);
}

void LoadDrawing(const Workbook& wb, pugi::xml_document& doc) {
  const auto path = sheet_drawing_path(wb, 0);
  ASSERT_TRUE(static_cast<bool>(path));
  ASSERT_FALSE(path.value().empty());
  ASSERT_TRUE(static_cast<bool>(load_drawing_part(wb, path.value(), doc)));
}

/// The bytes of sheet 0's drawing part; empty when the sheet has none.
Bytes DrawingBytes(const Workbook& wb) {
  const std::string path = wb.sheet(0).drawing_rel_target();
  for (const PassthroughPart& part : wb.passthrough_parts()) {
    if (!path.empty() && part.path == path) {
      return part.bytes;
    }
  }
  return {};
}

bool IsObject(const pugi::xml_node& n) {
  return local_name(n) == "sp" || local_name(n) == "cxnSp" || local_name(n) == "grpSp";
}

/// The `sp`, `cxnSp` or `grpSp` whose `cNvPr/@id` is `id`.
pugi::xml_node ObjectWithId(const pugi::xml_node& root, std::uint32_t id) {
  return root
      .find_node([id](const pugi::xml_node& n) {
        return local_name(n) == "cNvPr" && n.attribute("id").as_uint() == id && IsObject(n.parent().parent());
      })
      .parent()
      .parent();
}

bool TextBoxFlag(const pugi::xml_node& content) {
  return child_local(child_local(content, "nvSpPr"), "cNvSpPr").attribute("txBox").as_bool();
}

/// The first top-level shape or connector with preset `prst` and the given text-box flag, in document order.
pugi::xml_node FirstWithPreset(const pugi::xml_node& root, std::string_view prst, bool text_box) {
  return root.find_node([prst, text_box](const pugi::xml_node& n) {
    return (local_name(n) == "sp" || local_name(n) == "cxnSp") &&
           prst == child_local(child_local(n, "spPr"), "prstGeom").attribute("prst").value() &&
           TextBoxFlag(n) == text_box;
  });
}

std::string ChildNames(const pugi::xml_node& node) {
  std::string out;
  for (pugi::xml_node child = node.first_child(); child; child = child.next_sibling()) {
    out += std::string(out.empty() ? "" : " ") + child.name();
  }
  return out;
}

/// The children of an `spPr` after its `a:xfrm`, printed raw: the geometry and any paint it states.
std::string PaintAndGeometry(const pugi::xml_node& sp_pr) {
  std::string out;
  for (pugi::xml_node child = sp_pr.first_child(); child; child = child.next_sibling()) {
    if (local_name(child) != "xfrm") {
      out += Xml(child);
    }
  }
  return out;
}

bool IsLanguageAttribute(const pugi::xml_node& node, std::string_view attr) {
  const std::string_view holder = local_name(node);
  return (holder == "rPr" || holder == "endParaRPr") && (attr == "lang" || attr == "altLang" || attr == "kumimoji");
}

std::vector<std::pair<std::string, std::string>> ComparedAttributes(const pugi::xml_node& node) {
  std::vector<std::pair<std::string, std::string>> out;
  for (pugi::xml_attribute a = node.first_attribute(); a; a = a.next_attribute()) {
    if (!IsLanguageAttribute(node, a.name())) {
      out.emplace_back(a.name(), a.value());
    }
  }
  return out;
}

/// Empty when both elements have the same names, attributes (in order, the language attributes of run and
/// paragraph-mark properties left out) and children; else where they first differ.
std::string Diff(const pugi::xml_node& got, const pugi::xml_node& want, const std::string& path = "") {
  const std::string here = path + "/" + want.name();
  if (std::string_view(got.name()) != want.name() || std::string_view(got.value()) != want.value()) {
    return here + ": element " + got.name() + " " + got.value();
  }
  if (ComparedAttributes(got) != ComparedAttributes(want)) {
    return here + ": attributes of " + Xml(got) + " vs " + Xml(want);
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

ShapeSpec OneCellShape(std::string prst, bool text_box = false) {
  ShapeSpec spec;
  spec.fields = shape_field::kAnchor | shape_field::kPrst;
  spec.prst = std::move(prst);
  spec.anchor_kind = AnchorKind::kOneCell;
  spec.from = AnchorPoint{1, 1, 0, 0};
  spec.cx = 914400;
  spec.cy = 457200;
  if (text_box) {
    spec.fields |= shape_field::kTextBox;
    spec.text_box = true;
  }
  return spec;
}

DrawingColor Rgb(std::uint32_t argb) {
  DrawingColor color;
  color.base.kind = ColorSpec::Kind::kRgb;
  color.base.rgb = argb;
  return color;
}

ShapeInfo ShapeWithId(const Workbook& wb, std::uint32_t id) {
  auto shapes = list_shapes(wb, 0);
  EXPECT_TRUE(static_cast<bool>(shapes));
  if (shapes) {
    for (const ShapeInfo& shape : shapes.value()) {
      if (shape.object.object_id == id) {
        return shape;
      }
    }
  }
  ADD_FAILURE() << "no shape " << id;
  return ShapeInfo{};
}

std::uint32_t Insert(Workbook& wb, const ShapeSpec& spec) {
  auto id = insert_shape(wb, 0, spec);
  EXPECT_TRUE(static_cast<bool>(id)) << (id ? "" : id.error().message());
  return id ? id.value() : 0U;
}

// ---------------------------------------------------------------------------
// The objects Excel inserts
// ---------------------------------------------------------------------------

struct KindCase {
  const char* fixture;
  const char* prst;
  bool text_box;
};

constexpr KindCase kKindCases[] = {
    {"insert_defaults.xlsx", "rect", false},
    {"insert_defaults.xlsx", "ellipse", false},
    {"insert_defaults.xlsx", "roundRect", false},
    {"insert_defaults.xlsx", "rightArrow", false},
    {"insert_defaults.xlsx", "straightConnector1", false},
    {"insert_defaults.xlsx", "bentConnector3", false},
    {"insert_defaults_open.xlsx", "rect", false},
    {"insert_defaults_open.xlsx", "arc", false},
    {"insert_defaults_open.xlsx", "leftBracket", false},
    {"insert_defaults_open.xlsx", "rightBracket", false},
    {"insert_defaults_open.xlsx", "leftBrace", false},
    {"insert_defaults_open.xlsx", "rightBrace", false},
    {"insert_defaults_open.xlsx", "bracketPair", false},
    {"insert_defaults_open.xlsx", "bracePair", false},
    {"default_names_ja.xlsx", "rect", true},
    {"connector_names_ja.xlsx", "curvedConnector3", false},
    {"connector_names_ja.xlsx", "line", false},
};

// An object added without name, fill or outline carries the style, text body and paint Excel's own insert writes.
TEST(ShapeInsertDefaults, EachKindMatchesExcelsInsert) {
  for (const KindCase& c : kKindCases) {
    SCOPED_TRACE(std::string(c.fixture) + " " + c.prst + (c.text_box ? " text box" : ""));
    const Workbook excel = ReadFixture(c.fixture, mac_365_ja_jp_profile());
    pugi::xml_document want_doc;
    LoadDrawing(excel, want_doc);
    const pugi::xml_node want = FirstWithPreset(want_doc.document_element(), c.prst, c.text_box);
    ASSERT_TRUE(want);

    Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
    const std::uint32_t id = Insert(wb, OneCellShape(c.prst, c.text_box));
    pugi::xml_document got_doc;
    LoadDrawing(wb, got_doc);
    const pugi::xml_node got = ObjectWithId(got_doc.document_element(), id);
    ASSERT_TRUE(got);

    EXPECT_EQ(std::string(got.name()), std::string(want.name()));
    EXPECT_EQ(ChildNames(got), ChildNames(want));
    const pugi::xml_node nv = got.first_child();
    const pugi::xml_node want_nv = want.first_child();
    EXPECT_EQ(Xml(nv.last_child()), Xml(want_nv.last_child()));
    EXPECT_EQ(PaintAndGeometry(child_local(got, "spPr")), PaintAndGeometry(child_local(want, "spPr")));
    EXPECT_EQ(Diff(child_local(got, "style"), child_local(want, "style")), "");
    if (child_local(want, "txBody")) {
      EXPECT_EQ(Diff(child_local(got, "txBody"), child_local(want, "txBody")), "");
    } else {
      EXPECT_FALSE(child_local(got, "txBody"));
    }
  }
}

// The paragraph mark of a new shape or text box carries the profile's language attributes, as Excel's insert does.
TEST(ShapeInsertDefaults, ParagraphMarkLanguageFollowsTheProfile) {
  struct Case {
    ExcelProfile profile;
    const char* fixture;
    const char* mark;
  };
  const Case cases[] = {
      {mac_365_ja_jp_profile(), "default_names_ja.xlsx", "kumimoji=1 lang=ja-JP altLang=en-US sz=1100"},
      {mac_365_en_us_profile(), "default_names_en.xlsx", "lang=en-US sz=1100"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.fixture);
    const Workbook excel = ReadFixture(c.fixture, c.profile);
    pugi::xml_document want_doc;
    LoadDrawing(excel, want_doc);
    Workbook wb = Workbook::create_for_profile(c.profile);
    const std::uint32_t shape = Insert(wb, OneCellShape("rect"));
    const std::uint32_t box = Insert(wb, OneCellShape("rect", true));
    pugi::xml_document got_doc;
    LoadDrawing(wb, got_doc);
    for (const bool text_box : {false, true}) {
      SCOPED_TRACE(text_box);
      const pugi::xml_node want = FirstWithPreset(want_doc.document_element(), "rect", text_box);
      const pugi::xml_node got = ObjectWithId(got_doc.document_element(), text_box ? box : shape);
      const auto mark = [](const pugi::xml_node& sp) {
        return child_local(child_local(child_local(sp, "txBody"), "p"), "endParaRPr");
      };
      EXPECT_EQ(Attrs(mark(got)), Attrs(mark(want)));
      EXPECT_EQ(Attrs(mark(got)), c.mark);
    }

    // Text given at insert takes the same attributes on its run, and the paragraph drops the equal mark.
    ShapeSpec text = OneCellShape("rect");
    text.fields |= shape_field::kText;
    text.text = "x";
    const std::uint32_t with_text = Insert(wb, text);
    pugi::xml_document text_doc;
    LoadDrawing(wb, text_doc);
    const pugi::xml_node p =
        child_local(child_local(ObjectWithId(text_doc.document_element(), with_text), "txBody"), "p");
    EXPECT_EQ(Attrs(child_local(child_local(p, "r"), "rPr")), c.mark);
    EXPECT_FALSE(child_local(p, "endParaRPr"));
  }
}

// A text box's explicit fill replaces its default white fill; an explicit outline edits the default grey one.
// An explicit paint never drops the style.
TEST(ShapeInsertDefaults, ExplicitPaintOverDefaults) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  ShapeSpec filled = OneCellShape("rect", true);
  filled.paint_fill.color = ChartPatchField<DrawingColor>::Set(Rgb(0xFFFF0000U));
  const std::uint32_t red = Insert(wb, filled);
  ShapeSpec wide = OneCellShape("rect", true);
  wide.paint_line.width_pt = ChartPatchField<double>::Set(2.0);
  const std::uint32_t outlined = Insert(wb, wide);
  ShapeSpec rect = OneCellShape("rect");
  rect.paint_fill.color = ChartPatchField<DrawingColor>::Set(Rgb(0xFFFF0000U));
  const std::uint32_t plain = Insert(wb, rect);

  pugi::xml_document doc;
  LoadDrawing(wb, doc);
  const pugi::xml_node red_props = child_local(ObjectWithId(doc.document_element(), red), "spPr");
  EXPECT_EQ(Xml(child_local(red_props, "solidFill")), "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>");
  EXPECT_EQ(Xml(child_local(red_props, "ln")),
            "<a:ln w=\"9525\" cmpd=\"sng\"><a:solidFill><a:schemeClr val=\"lt1\"><a:shade val=\"50000\"/>"
            "</a:schemeClr></a:solidFill></a:ln>");
  const pugi::xml_node wide_props = child_local(ObjectWithId(doc.document_element(), outlined), "spPr");
  EXPECT_EQ(Xml(child_local(wide_props, "solidFill")), "<a:solidFill><a:schemeClr val=\"lt1\"/></a:solidFill>");
  EXPECT_EQ(Xml(child_local(wide_props, "ln")),
            "<a:ln w=\"25400\" cmpd=\"sng\"><a:solidFill><a:schemeClr val=\"lt1\"><a:shade val=\"50000\"/>"
            "</a:schemeClr></a:solidFill></a:ln>");
  const pugi::xml_node style = child_local(ObjectWithId(doc.document_element(), plain), "style");
  ASSERT_TRUE(style);
  EXPECT_EQ(std::string(child_local(style, "fillRef").attribute("idx").value()), "1");
}

// ---------------------------------------------------------------------------
// Default names
// ---------------------------------------------------------------------------

TEST(ShapeInsertDefaults, DefaultNamesFollowTheProfileWord) {
  struct Case {
    ExcelProfile profile;
    const char* fixture;
    const char* text_box;
    const char* straight_arrow;
    const char* straight;
    const char* elbow;
    const char* curved;
    const char* oval;
  };
  const Case cases[] = {
      {mac_365_ja_jp_profile(), "connector_names_ja.xlsx", "テキスト ボックス", "直線矢印コネクタ", "直線コネクタ",
       "カギ線コネクタ", "曲線コネクタ", "円/楕円"},
      {mac_365_en_us_profile(), "connector_names_en.xlsx", "TextBox", "Straight Arrow Connector", "Straight Connector",
       "Elbow Connector", "Curved Connector", "Oval"},
  };
  for (const Case& c : cases) {
    SCOPED_TRACE(c.fixture);
    // The connectors in the order Excel's save holds them, so the ids and names line up.
    Workbook wb = Workbook::create_for_profile(c.profile);
    const Workbook excel = ReadFixture(c.fixture, c.profile);
    for (const char* prst : {"straightConnector1", "bentConnector3", "curvedConnector3", "line"}) {
      SCOPED_TRACE(prst);
      const std::uint32_t id = Insert(wb, OneCellShape(prst));
      EXPECT_EQ(ShapeWithId(wb, id).object.name, ShapeWithId(excel, id).object.name);
    }
    const auto named = [&wb](const ShapeSpec& spec) {
      const std::uint32_t id = Insert(wb, spec);
      return std::make_pair(id, ShapeWithId(wb, id).object.name);
    };
    const auto numbered = [](const char* word, std::uint32_t id) {
      return std::string(word) + " " + std::to_string(id - 1U);
    };
    auto [box, box_name] = named(OneCellShape("rect", true));
    EXPECT_EQ(box_name, numbered(c.text_box, box));
    auto [arrow, arrow_name] = named(OneCellShape("straightConnector1"));
    EXPECT_EQ(arrow_name, numbered(c.straight_arrow, arrow));
    auto [line, line_name] = named(OneCellShape("line"));
    EXPECT_EQ(line_name, numbered(c.straight, line));
    auto [elbow, elbow_name] = named(OneCellShape("bentConnector2"));
    EXPECT_EQ(elbow_name, numbered(c.elbow, elbow));
    auto [curved, curved_name] = named(OneCellShape("curvedConnector5"));
    EXPECT_EQ(curved_name, numbered(c.curved, curved));
    auto [shape, shape_name] = named(OneCellShape("ellipse"));
    EXPECT_EQ(shape_name, numbered(c.oval, shape));
    auto [other, other_name] = named(OneCellShape("chartX"));
    EXPECT_EQ(other_name, "Shape " + std::to_string(other));
    ShapeSpec explicit_name = OneCellShape("rect", true);
    explicit_name.fields |= shape_field::kName;
    explicit_name.name = "Notes";
    EXPECT_EQ(named(explicit_name).second, "Notes");
  }
}

// `lineInv` is inserted with the outline-only style of an open path, and keeps the `Shape <id>` name.
TEST(ShapeInsertDefaults, LineInvTakesTheOutlineStyle) {
  const Workbook excel = ReadFixture("insert_defaults_open.xlsx", mac_365_ja_jp_profile());
  pugi::xml_document want_doc;
  LoadDrawing(excel, want_doc);
  const pugi::xml_node arc = FirstWithPreset(want_doc.document_element(), "arc", false);
  ASSERT_TRUE(arc);

  Workbook wb = Workbook::create_for_profile(mac_365_en_us_profile());
  const std::uint32_t id = Insert(wb, OneCellShape("lineInv"));
  pugi::xml_document doc;
  LoadDrawing(wb, doc);
  const pugi::xml_node got = ObjectWithId(doc.document_element(), id);
  ASSERT_TRUE(got);
  const pugi::xml_node style = child_local(got, "style");
  EXPECT_EQ(std::string(child_local(style, "lnRef").attribute("idx").value()), "2");
  EXPECT_EQ(std::string(child_local(child_local(style, "lnRef"), "schemeClr").attribute("val").value()), "accent1");
  EXPECT_FALSE(child_local(child_local(child_local(style, "lnRef"), "schemeClr"), "shade"));
  EXPECT_EQ(std::string(child_local(style, "fillRef").attribute("idx").value()), "0");
  EXPECT_EQ(std::string(child_local(style, "effectRef").attribute("idx").value()), "1");
  EXPECT_EQ(std::string(child_local(style, "fontRef").attribute("idx").value()), "minor");
  EXPECT_EQ(std::string(child_local(child_local(style, "fontRef"), "schemeClr").attribute("val").value()), "tx1");
  EXPECT_EQ(Diff(style, child_local(arc, "style")), "");
  ASSERT_TRUE(child_local(got, "txBody"));
  EXPECT_EQ(Diff(child_local(got, "txBody"), child_local(arc, "txBody")), "");
  EXPECT_EQ(ShapeWithId(wb, id).object.name, "Shape " + std::to_string(id));
}

// ---------------------------------------------------------------------------
// Text keys by object kind
// ---------------------------------------------------------------------------

enum class Key {
  kAnchor,
  kAlign,
  kInsetLeft,
  kInsetTop,
  kInsetRight,
  kInsetBottom,
  kFontSize,
  kFontColor,
  kText,
  kTextVert
};
enum class Value { kSameAsRead, kDifferent, kClear };
enum class Kind { kShape, kTextBox, kConnector, kGroup };
enum class Entry { kAdd, kUpdate };

constexpr Key kKeys[] = {Key::kAnchor,      Key::kAlign,    Key::kInsetLeft, Key::kInsetTop, Key::kInsetRight,
                         Key::kInsetBottom, Key::kFontSize, Key::kFontColor, Key::kText,     Key::kTextVert};
constexpr const char* kKeyNames[] = {"anchor",       "align",     "inset_left", "inset_top", "inset_right",
                                     "inset_bottom", "font_size", "font_color", "text",      "text_vert"};
constexpr std::uint32_t kKeyBits[] = {shape_field::kTextAnchor,     shape_field::kTextAlign,
                                      shape_field::kTextInsetLeft,  shape_field::kTextInsetTop,
                                      shape_field::kTextInsetRight, shape_field::kTextInsetBottom,
                                      shape_field::kFontSize,       shape_field::kFontColor,
                                      shape_field::kText,           shape_field::kTextVert};
constexpr const char* kValueNames[] = {"same_as_read", "different", "clear"};
constexpr const char* kKindNames[] = {"shape", "textbox", "connector", "group"};
constexpr const char* kEntryNames[] = {"add", "update"};

template <typename T>
std::optional<T> Pick(Value value, const std::optional<T>& read, T different) {
  return value == Value::kSameAsRead ? read : value == Value::kClear ? std::nullopt : std::optional<T>(different);
}

// Points `spec` at one key: the value read, a value differing from every read in these tests, or none.
void Assign(ShapeSpec& spec, Key key, Value value, const ShapeInfo& read) {
  spec.fields |= kKeyBits[static_cast<std::size_t>(key)];
  ShapeTextProps& props = spec.text_props;
  const ShapeTextProps& have = read.text_props;
  switch (key) {
    case Key::kAnchor:
      props.anchor = Pick(value, have.anchor, ShapeTextAnchor::kBottom);
      break;
    case Key::kAlign:
      props.align = Pick(value, have.align, ShapeTextAlign::kCenter);
      break;
    case Key::kInsetLeft:
      props.inset_left_pt = Pick(value, have.inset_left_pt, 7.5);
      break;
    case Key::kInsetTop:
      props.inset_top_pt = Pick(value, have.inset_top_pt, 7.5);
      break;
    case Key::kInsetRight:
      props.inset_right_pt = Pick(value, have.inset_right_pt, 7.5);
      break;
    case Key::kInsetBottom:
      props.inset_bottom_pt = Pick(value, have.inset_bottom_pt, 7.5);
      break;
    case Key::kFontSize:
      props.font_size_pt = Pick(value, have.font_size_pt, 20.0);
      break;
    case Key::kFontColor:
      props.font_color = Pick(value, have.font_color, Rgb(0xFF00FF00U));
      break;
    case Key::kText:
      spec.text = value == Value::kSameAsRead ? read.text : value == Value::kClear ? "" : "changed";
      break;
    case Key::kTextVert:
      spec.text_vert = Pick(value, read.text_vert, ShapeTextVert::kVert270);
      break;
  }
}

// Whether the object now reads the value `spec` gave the key.
bool ReadsAsGiven(const ShapeInfo& got, const ShapeSpec& spec, Key key) {
  const ShapeTextProps& have = got.text_props;
  const ShapeTextProps& want = spec.text_props;
  switch (key) {
    case Key::kAnchor:
      return have.anchor == want.anchor;
    case Key::kAlign:
      return have.align == want.align;
    case Key::kInsetLeft:
      return have.inset_left_pt == want.inset_left_pt;
    case Key::kInsetTop:
      return have.inset_top_pt == want.inset_top_pt;
    case Key::kInsetRight:
      return have.inset_right_pt == want.inset_right_pt;
    case Key::kInsetBottom:
      return have.inset_bottom_pt == want.inset_bottom_pt;
    case Key::kFontSize:
      return have.font_size_pt == want.font_size_pt;
    case Key::kFontColor:
      if (!have.font_color || !want.font_color) {
        return have.font_color.has_value() == want.font_color.has_value();
      }
      return drawing_color::same_drawing_color(*have.font_color, *want.font_color);
    case Key::kText:
      return got.text == spec.text;
    case Key::kTextVert:
      return got.text_vert == spec.text_vert;
  }
  return false;
}

std::string Anchored(std::uint32_t row, const std::string& content) {
  const auto marker = [](const char* tag, std::uint32_t r) {
    return std::string("<xdr:") + tag + "><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>" + std::to_string(r) +
           "</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:" + tag + ">";
  };
  return "<xdr:twoCellAnchor>" + marker("from", row) + marker("to", row + 3U) + content +
         "<xdr:clientData/></xdr:twoCellAnchor>";
}

constexpr const char* kXfrm = "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm>";

// A rectangle stating every text key: anchor ctr, insets 1..4 pt, right alignment, a 14 pt red run "ab".
std::string TextShape(std::uint32_t id, bool text_box) {
  return "<xdr:sp macro=\"\" textlink=\"\"><xdr:nvSpPr><xdr:cNvPr id=\"" + std::to_string(id) + "\" name=\"S" +
         std::to_string(id) + "\"/><xdr:cNvSpPr" + (text_box ? " txBox=\"1\"" : "") + "/></xdr:nvSpPr><xdr:spPr>" +
         kXfrm +
         "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow=\"clip\" "
         "horzOverflow=\"clip\" vert=\"" +
         (text_box ? "horz" : "vert") +
         "\" lIns=\"12700\" tIns=\"25400\" rIns=\"38100\" bIns=\"50800\" rtlCol=\"0\" anchor=\"ctr\"/><a:lstStyle/>"
         "<a:p><a:pPr algn=\"r\"/><a:r><a:rPr lang=\"en-US\" sz=\"1400\"><a:solidFill><a:srgbClr val=\"FF0000\"/>"
         "</a:solidFill></a:rPr><a:t>ab</a:t></a:r></a:p></xdr:txBody></xdr:sp>";
}

// Shape 2, text box 3, connector 4 and group 5 holding shape 6.
Workbook KindFixture() {
  const std::string connector =
      "<xdr:cxnSp macro=\"\"><xdr:nvCxnSpPr><xdr:cNvPr id=\"4\" name=\"C4\"/><xdr:cNvCxnSpPr/></xdr:nvCxnSpPr>"
      "<xdr:spPr>" +
      std::string(kXfrm) + "<a:prstGeom prst=\"straightConnector1\"><a:avLst/></a:prstGeom></xdr:spPr></xdr:cxnSp>";
  const std::string group =
      "<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id=\"5\" name=\"G5\"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr>"
      "<a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"914400\" cy=\"457200\"/><a:chOff x=\"0\" y=\"0\"/>"
      "<a:chExt cx=\"914400\" cy=\"457200\"/></a:xfrm></xdr:grpSpPr>" +
      TextShape(6, false) + "</xdr:grpSp>";
  const std::string drawing = std::string(kWsDrOpen) + Anchored(0, TextShape(2, false)) +
                              Anchored(5, TextShape(3, true)) + Anchored(10, connector) + Anchored(15, group) +
                              "</xdr:wsDr>";
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  EXPECT_TRUE(static_cast<bool>(
      wb.add_passthrough_part(PassthroughPart(kDrawingPath, kCtDrawing, Bytes(drawing.begin(), drawing.end())))));
  wb.sheet(0).set_drawing_rel_target(kDrawingPath);
  return wb;
}

void RunAdd(Key key, Value value, Kind kind) {
  Workbook wb = Workbook::create_for_profile(mac_365_ja_jp_profile());
  ShapeSpec spec = OneCellShape(kind == Kind::kConnector ? "straightConnector1" : "rect", kind == Kind::kTextBox);
  Assign(spec, key, value, ShapeInfo{});
  auto id = insert_shape(wb, 0, spec);
  if (kind == Kind::kConnector && value == Value::kDifferent) {
    EXPECT_EQ(Code(id), FormulonErrorCode::kInvalidArgument);
    EXPECT_TRUE(DrawingBytes(wb).empty());
    return;
  }
  ASSERT_TRUE(static_cast<bool>(id)) << id.error().message();
  EXPECT_TRUE(ReadsAsGiven(ShapeWithId(wb, id.value()), spec, key));
  if (kind == Kind::kConnector) {
    pugi::xml_document doc;
    LoadDrawing(wb, doc);
    EXPECT_FALSE(child_local(ObjectWithId(doc.document_element(), id.value()), "txBody"));
  }
}

void RunUpdate(Key key, Value value, Kind kind) {
  Workbook wb = KindFixture();
  const std::uint32_t id = 2U + static_cast<std::uint32_t>(kind);
  // A first edit that changes nothing brings the part to the engine's serialisation.
  ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, id, ShapeSpec{})));
  const Bytes before = DrawingBytes(wb);
  ShapeSpec spec;
  Assign(spec, key, value, ShapeWithId(wb, id));
  const auto result = update_shape(wb, 0, id, spec);
  const bool takes_text = kind == Kind::kShape || kind == Kind::kTextBox;
  if (!takes_text && value == Value::kDifferent) {
    EXPECT_EQ(Code(result), FormulonErrorCode::kInvalidArgument);
    EXPECT_EQ(DrawingBytes(wb), before);
    return;
  }
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
  if (value == Value::kSameAsRead || !takes_text) {
    EXPECT_EQ(DrawingBytes(wb), before);
  }
  EXPECT_TRUE(ReadsAsGiven(ShapeWithId(wb, id), spec, key));
}

// Every key against every value, kind and entry (a group cannot be added, and an add has no read to repeat): an
// input equal to the read writes nothing on any kind, and a differing one is refused on a connector or group.
TEST(ShapeInsertDefaults, TextKeyKindMatrix) {
  for (const Key key : kKeys) {
    for (const Value value : {Value::kSameAsRead, Value::kDifferent, Value::kClear}) {
      for (const Kind kind : {Kind::kShape, Kind::kTextBox, Kind::kConnector, Kind::kGroup}) {
        for (const Entry entry : {Entry::kAdd, Entry::kUpdate}) {
          if (entry == Entry::kAdd && (value == Value::kSameAsRead || kind == Kind::kGroup)) {
            continue;
          }
          SCOPED_TRACE(std::string(kKeyNames[static_cast<std::size_t>(key)]) + " " +
                       kValueNames[static_cast<std::size_t>(value)] + " " + kKindNames[static_cast<std::size_t>(kind)] +
                       " " + kEntryNames[static_cast<std::size_t>(entry)]);
          if (entry == Entry::kAdd) {
            RunAdd(key, value, kind);
          } else {
            RunUpdate(key, value, kind);
          }
        }
      }
    }
  }
}

// ---------------------------------------------------------------------------
// Read, then write back
// ---------------------------------------------------------------------------

// Writing back what was read leaves Excel's text bodies as they are, runs that differ from each other included. The
// anchor is left out: it is rewritten from the sheet's geometry rather than compared with the read.
TEST(ShapeInsertDefaults, ReadThenUpdateChangesNothing) {
  for (const char* fixture : {"text_properties.xlsx", "text_set.xlsx", "text_two_paragraphs.xlsx"}) {
    SCOPED_TRACE(fixture);
    Workbook wb = ReadFixture(fixture, mac_365_ja_jp_profile());
    auto shapes = list_shapes(wb, 0);
    ASSERT_TRUE(static_cast<bool>(shapes));
    ASSERT_FALSE(shapes.value().empty());
    ASSERT_TRUE(static_cast<bool>(update_shape(wb, 0, shapes.value().front().object.object_id, ShapeSpec{})));
    const Bytes before = DrawingBytes(wb);
    for (const ShapeInfo& info : shapes.value()) {
      SCOPED_TRACE(info.object.object_id);
      ShapeSpec spec;
      spec.fields = shape_field::kAll & ~shape_field::kAnchor;
      if (info.prst.empty()) {
        spec.fields &= ~shape_field::kPrst;
      }
      spec.name = info.object.name;
      spec.hidden = info.object.hidden;
      spec.prst = info.prst;
      spec.text = info.text;
      spec.text_box = info.text_box;
      spec.text_vert = info.text_vert;
      spec.text_props = info.text_props;
      spec.rotation = info.rotation;
      spec.flip_h = info.flip_h;
      spec.flip_v = info.flip_v;
      const auto result = update_shape(wb, 0, info.object.object_id, spec);
      ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
      EXPECT_EQ(DrawingBytes(wb), before);
    }
  }
}

// ---------------------------------------------------------------------------
// Replacing the text
// ---------------------------------------------------------------------------

std::string TextBodyXml(const Workbook& wb, std::uint32_t id) {
  pugi::xml_document doc;
  LoadDrawing(wb, doc);
  return Xml(child_local(ObjectWithId(doc.document_element(), id), "txBody"));
}

void SetText(Workbook& wb, std::uint32_t id, const std::string& text) {
  ShapeSpec spec;
  spec.fields = shape_field::kText;
  spec.text = text;
  const auto result = update_shape(wb, 0, id, spec);
  ASSERT_TRUE(static_cast<bool>(result)) << result.error().message();
}

TEST(ShapeInsertDefaults, SetTextKeepsADifferingParagraphMark) {
  constexpr const char* kBodyPr =
      "<a:bodyPr vertOverflow=\"clip\" horzOverflow=\"clip\" rtlCol=\"0\" anchor=\"t\"/><a:lstStyle/>";
  constexpr const char* kLatinRun = "<a:rPr kumimoji=\"1\" lang=\"en-US\" altLang=\"ja-JP\" sz=\"1100\"/>";
  constexpr const char* kMark = "<a:endParaRPr kumimoji=\"1\" lang=\"ja-JP\" altLang=\"en-US\" sz=\"1100\"/>";
  Workbook wb = ReadFixture("text_two_paragraphs.xlsx", mac_365_ja_jp_profile());

  // Shape 2's mark differs from its run: it moves to the new last paragraph only; an empty paragraph keeps one.
  SetText(wb, 2, "One\n\nTwo");
  EXPECT_EQ(TextBodyXml(wb, 2), std::string("<xdr:txBody>") + kBodyPr + "<a:p><a:pPr algn=\"l\"/><a:r>" + kLatinRun +
                                    "<a:t>One</a:t></a:r></a:p><a:p><a:pPr algn=\"l\"/>" +
                                    "<a:endParaRPr kumimoji=\"1\" lang=\"en-US\" altLang=\"ja-JP\" sz=\"1100\"/>" +
                                    "</a:p><a:p><a:pPr algn=\"l\"/><a:r>" + kLatinRun + "<a:t>Two</a:t></a:r>" + kMark +
                                    "</a:p></xdr:txBody>");

  // Shape 3 states no mark on its last paragraph: no paragraph with runs gets one.
  SetText(wb, 3, "One\nTwo");
  EXPECT_EQ(TextBodyXml(wb, 3), std::string("<xdr:txBody>") + kBodyPr + "<a:p><a:pPr algn=\"l\"/><a:r>" + kLatinRun +
                                    "<a:t>One</a:t></a:r></a:p><a:p><a:pPr algn=\"l\"/><a:r>" + kLatinRun +
                                    "<a:t>Two</a:t></a:r></a:p></xdr:txBody>");

  // Text set on a new shape or text box takes the paragraph mark as its run and drops the then-equal mark, as
  // Excel's save of the same edit holds.
  const Workbook excel = ReadFixture("text_set.xlsx", mac_365_ja_jp_profile());
  Workbook fresh = Workbook::create_for_profile(mac_365_ja_jp_profile());
  const std::uint32_t box = Insert(fresh, OneCellShape("rect", true));
  const std::uint32_t rect = Insert(fresh, OneCellShape("rect"));
  SetText(fresh, box, "日本語");
  SetText(fresh, rect, "日本語");
  EXPECT_EQ(TextBodyXml(fresh, box), TextBodyXml(excel, 3));
  EXPECT_EQ(TextBodyXml(fresh, rect), TextBodyXml(excel, 8));
}

}  // namespace
}  // namespace formulon
