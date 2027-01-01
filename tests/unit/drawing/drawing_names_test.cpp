#include <cstddef>
#include <cstdint>
#include <cstdio>
#include <optional>
#include <set>
#include <string>
#include <utility>
#include <vector>

#include "drawing/drawing_edit.h"
#include "drawing/shape_default_names.h"
#include "drawing/shape_edit.h"
#include "gtest/gtest.h"
#include "io/ooxml/part_dom.h"
#include "io/ooxml/preset_geometry.h"
#include "io/ooxml_reader.h"
#include "io/ooxml_writer.h"
#include "passthrough_part.h"
#include "sheet.h"
#include "workbook.h"

namespace formulon {
namespace {

using Bytes = std::vector<std::uint8_t>;

constexpr const char* kChartRel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart";
constexpr const char* kCtChart = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
constexpr const char* kChartData =
    "<a:graphicData uri=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:chart "
    "xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" "
    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"{rId}\"/>"
    "</a:graphicData>";
constexpr const char* kChartSpace =
    "<c:chartSpace xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"/>";

struct Item {
  std::uint32_t id;
  std::string name;
  bool operator==(const Item& other) const { return id == other.id && name == other.name; }
};

// Inserts charts, each with a part of its own, and reads names and ids back.
class Book {
 public:
  explicit Book(Workbook wb) : wb_(std::move(wb)) {}

  void SetProfile(ExcelProfile profile) { wb_.set_excel_profile(profile); }

  std::uint32_t AddChart(std::size_t sheet, const std::string& name = std::string()) {
    ImageInsertOptions placement;
    placement.anchor_kind = AnchorKind::kTwoCell;
    placement.width_emu = 4572000;
    placement.height_emu = 2743200;
    placement.name = name;
    std::string path;
    do {
      path = "xl/charts/chart" + std::to_string(++charts_) + ".xml";
    } while (io::ooxml::find_passthrough_part(wb_, path) != nullptr);
    auto id = insert_graphic_frame(wb_, sheet, placement, kChartData, path, kChartRel);
    EXPECT_TRUE(static_cast<bool>(id));
    const std::string xml = kChartSpace;
    EXPECT_TRUE(
        static_cast<bool>(wb_.add_passthrough_part(PassthroughPart(path, kCtChart, Bytes(xml.begin(), xml.end())))));
    return id ? id.value() : 0U;
  }

  std::uint32_t AddPicture(std::size_t sheet) {
    const Bytes png = {0x89, 'P', 'N', 'G', 0x0D, 0x0A, 0x1A, 0x0A, 0, 0, 0, 13, 'I', 'H', 'D', 'R', 0,
                       0,    0,   4,   0,   0,    0,    4,    8,    6, 0, 0, 0,  0,   0,   0,   0};
    auto id = insert_image(wb_, sheet, png.data(), png.size(), ImageInsertOptions{});
    EXPECT_TRUE(static_cast<bool>(id));
    return id ? id.value() : 0U;
  }

  std::uint32_t Paste(std::size_t from_sheet, std::uint32_t id, std::size_t to_sheet) {
    auto snap = snapshot_drawing(wb_, from_sheet, id);
    EXPECT_TRUE(static_cast<bool>(snap));
    if (!snap) {
      return 0U;
    }
    auto pasted = restore_drawing(wb_, to_sheet, snap.value().data(), snap.value().size(), kDrawingRestoreNewId);
    EXPECT_TRUE(static_cast<bool>(pasted)) << (pasted ? "" : pasted.error().message());
    return pasted ? pasted.value() : 0U;
  }

  std::vector<Item> Items(std::size_t sheet) const {
    std::vector<Item> items;
    auto objects = list_drawing_objects(wb_, sheet);
    EXPECT_TRUE(static_cast<bool>(objects));
    if (objects) {
      for (const DrawingObject& obj : objects.value()) {
        items.push_back(Item{obj.object_id, obj.name});
      }
    }
    return items;
  }

  void Reload() {
    auto bytes = io::write_ooxml(wb_);
    ASSERT_TRUE(static_cast<bool>(bytes));
    auto read = io::read_ooxml(io::ByteSpan{bytes.value().data(), bytes.value().size()});
    ASSERT_TRUE(static_cast<bool>(read));
    wb_ = std::move(read.value().workbook);
  }

  Workbook& wb() { return wb_; }

 private:
  Workbook wb_;
  int charts_ = 0;
};

using Items = std::vector<Item>;

TEST(DrawingNames, JapaneseSessionNumbersLikeExcel) {
  Book book(Workbook::create_for_profile(mac_365_ja_jp_profile()));
  book.wb().add_sheet("S2");

  EXPECT_EQ(book.AddChart(0), 2U);
  EXPECT_EQ(book.AddChart(0), 3U);
  ASSERT_TRUE(static_cast<bool>(remove_drawing(book.wb(), 0, 2)));
  EXPECT_EQ(book.AddChart(0), 4U);
  EXPECT_EQ(book.Items(0), (Items{{3, "グラフ 2"}, {4, "グラフ 3"}}));

  EXPECT_EQ(book.Paste(0, 3, 0), 5U);
  ASSERT_TRUE(static_cast<bool>(set_drawing_name(book.wb(), 0, 3, "Sales")));
  EXPECT_EQ(book.Paste(0, 3, 0), 6U);
  EXPECT_EQ(book.Items(0), (Items{{3, "Sales"}, {4, "グラフ 3"}, {5, "グラフ 4"}, {6, "Sales"}}));

  EXPECT_EQ(book.Paste(0, 4, 1), 2U);
  EXPECT_EQ(book.Paste(0, 5, 1), 3U);
  EXPECT_EQ(book.Items(1), (Items{{2, "グラフ 1"}, {3, "グラフ 2"}}));

  book.Reload();
  book.SetProfile(mac_365_ja_jp_profile());
  EXPECT_EQ(book.AddChart(0), 2U);
  EXPECT_EQ(book.AddChart(1), 4U);
  EXPECT_EQ(book.Items(0), (Items{{3, "Sales"}, {4, "グラフ 3"}, {5, "グラフ 4"}, {6, "Sales"}, {2, "グラフ 1"}}));
  EXPECT_EQ(book.Items(1), (Items{{2, "グラフ 1"}, {3, "グラフ 2"}, {4, "グラフ 3"}}));

  auto copy = book.wb().copy_sheet(0, 2, std::nullopt);
  ASSERT_TRUE(static_cast<bool>(copy)) << copy.error().message();
  EXPECT_EQ(book.Items(copy.value()),
            (Items{{2, "Sales"}, {3, "グラフ 2"}, {4, "グラフ 3"}, {5, "Sales"}, {6, "グラフ 5"}}));
}

TEST(DrawingNames, EnglishNamesFollowTheSameRule) {
  Book book(Workbook::create_for_profile(win_365_en_us_profile()));
  EXPECT_EQ(book.AddChart(0), 2U);
  EXPECT_EQ(book.AddPicture(0), 3U);
  EXPECT_EQ(book.Items(0), (Items{{2, "Chart 1"}, {3, "Picture 2"}}));
}

TEST(DrawingNames, JapanesePictureName) {
  Book book(Workbook::create_for_profile(mac_365_ja_jp_profile()));
  EXPECT_EQ(book.AddPicture(0), 2U);
  EXPECT_EQ(book.Items(0), (Items{{2, "図 1"}}));
}

struct LocaleWords {
  ExcelLocale locale;
  const char* chart;
  const char* picture;
};

TEST(DrawingNames, DefaultChartAndPictureWordsPerLocale) {
  constexpr LocaleWords kWords[] = {
      {ExcelLocale::kJaJP, "グラフ", "図"},         {ExcelLocale::kEnUS, "Chart", "Picture"},
      {ExcelLocale::kDeDE, "Diagramm", "Grafik"},   {ExcelLocale::kFrFR, "Graphique", "Image"},
      {ExcelLocale::kZhCN, "图表", "图片"},         {ExcelLocale::kKoKR, "차트", "그림"},
      {ExcelLocale::kThTH, "แผนภูมิ", "รูปภาพ"},       {ExcelLocale::kEsES, "Gráfico", "Imagen"},
      {ExcelLocale::kEsMX, "Gráfico", "Imagen"},    {ExcelLocale::kPtBR, "Gráfico", "Imagem"},
      {ExcelLocale::kRuRU, "Диаграмма", "Рисунок"}, {ExcelLocale::kZhTW, "圖表", "圖片"},
      {ExcelLocale::kItIT, "Grafico", "Immagine"},  {ExcelLocale::kNlNL, "Grafiek", "Afbeelding"},
  };
  for (const LocaleWords& words : kWords) {
    SCOPED_TRACE(static_cast<int>(words.locale));
    Book book(Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, words.locale}));
    book.wb().add_sheet("Fresh");
    EXPECT_EQ(book.AddChart(1), 2U);
    EXPECT_EQ(book.AddPicture(1), 3U);
    EXPECT_EQ(book.Items(1), (Items{{2, std::string(words.chart) + " 1"}, {3, std::string(words.picture) + " 2"}}));
  }
}

TEST(DrawingNames, PastedDefaultNamesAreRecognisedByPattern) {
  Book book(Workbook::create_for_profile(mac_365_ja_jp_profile()));
  const std::uint32_t english = book.AddChart(0, "Chart 9");
  const std::uint32_t local = book.AddChart(0, "グラフ 9");
  const std::uint32_t custom = book.AddChart(0, "Chart A");
  const std::uint32_t bare = book.AddChart(0, "Chart");
  const std::uint32_t other_kind = book.AddChart(0, "図 9");
  EXPECT_EQ(book.Paste(0, english, 0), 7U);
  EXPECT_EQ(book.Paste(0, local, 0), 8U);
  EXPECT_EQ(book.Paste(0, custom, 0), 9U);
  EXPECT_EQ(book.Paste(0, bare, 0), 10U);
  EXPECT_EQ(book.Paste(0, other_kind, 0), 11U);
  const Items items = book.Items(0);
  ASSERT_EQ(items.size(), 10U);
  EXPECT_EQ(items[5].name, "グラフ 6");
  EXPECT_EQ(items[6].name, "グラフ 7");
  EXPECT_EQ(items[7].name, "Chart A");
  EXPECT_EQ(items[8].name, "Chart");
  EXPECT_EQ(items[9].name, "図 9");
}

TEST(DrawingNames, EnglishProfileKeepsLocalWordsAsCustom) {
  Book book(Workbook::create_for_profile(win_365_en_us_profile()));
  const std::uint32_t local = book.AddChart(0, "グラフ 9");
  const std::uint32_t english = book.AddChart(0, "Chart 9");
  EXPECT_EQ(book.Paste(0, local, 0), 4U);
  EXPECT_EQ(book.Paste(0, english, 0), 5U);
  const Items items = book.Items(0);
  EXPECT_EQ(items[2].name, "グラフ 9");
  EXPECT_EQ(items[3].name, "Chart 4");
}

TEST(DrawingNames, SetDrawingNameRenamesAndRejectsBadInput) {
  Book book(Workbook::create());
  const std::uint32_t id = book.AddChart(0);
  ASSERT_TRUE(static_cast<bool>(set_drawing_name(book.wb(), 0, id, "Revenue")));
  EXPECT_EQ(book.Items(0), (Items{{id, "Revenue"}}));
  book.Reload();
  EXPECT_EQ(book.Items(0), (Items{{id, "Revenue"}}));

  auto empty = set_drawing_name(book.wb(), 0, id, "");
  ASSERT_FALSE(static_cast<bool>(empty));
  EXPECT_EQ(empty.error().code, FormulonErrorCode::kInvalidArgument);
  auto missing = set_drawing_name(book.wb(), 0, 99, "X");
  ASSERT_FALSE(static_cast<bool>(missing));
  EXPECT_EQ(missing.error().code, FormulonErrorCode::kNotFound);
  EXPECT_EQ(book.Items(0), (Items{{id, "Revenue"}}));
}

struct ShapeWords {
  ExcelLocale locale;
  const char* text_box;
};

TEST(DrawingNames, TextBoxesTakeTheLocaleWord) {
  constexpr ShapeWords kWords[] = {
      {ExcelLocale::kJaJP, "テキスト ボックス"},
      {ExcelLocale::kEnUS, "TextBox"},
      {ExcelLocale::kDeDE, "Textfeld"},
      {ExcelLocale::kFrFR, "ZoneTexte"},
      {ExcelLocale::kZhCN, "文本框"},
      {ExcelLocale::kKoKR, "TextBox"},
      {ExcelLocale::kThTH, "กล่องข้อความ"},
      {ExcelLocale::kEsES, "CuadroTexto"},
      {ExcelLocale::kEsMX, "CuadroTexto"},
      {ExcelLocale::kPtBR, "TextBox"},
      {ExcelLocale::kRuRU, "Надпись"},
      {ExcelLocale::kZhTW, "文字方塊"},
      {ExcelLocale::kItIT, "CasellaDiTesto"},
      {ExcelLocale::kNlNL, "Tekstvak"},
  };
  for (const ShapeWords& words : kWords) {
    SCOPED_TRACE(static_cast<int>(words.locale));
    const Workbook wb = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, words.locale});
    EXPECT_EQ(default_shape_name(wb, "rect", true, 5U), std::string(words.text_box) + " 4");
  }

  const Workbook wb = Workbook::create_for_profile(win_365_en_us_profile());
  EXPECT_EQ(renumbered_default_shape_name(wb, "rect", true, "TextBox 3", 8U), "TextBox 7");
  EXPECT_FALSE(renumbered_default_shape_name(wb, "rect", true, "TextBox", 8U).has_value());
  EXPECT_FALSE(renumbered_default_shape_name(wb, "rect", true, "TextBox 3a", 8U).has_value());
  EXPECT_FALSE(renumbered_default_shape_name(wb, "rect", true, "テキスト ボックス 3", 8U).has_value());
}

Bytes ReadFile(const std::string& path) {
  Bytes bytes;
  if (FILE* file = std::fopen(path.c_str(), "rb")) {
    for (int c = std::fgetc(file); c != EOF; c = std::fgetc(file)) {
      bytes.push_back(static_cast<std::uint8_t>(c));
    }
    std::fclose(file);
  }
  return bytes;
}

// Every shape Excel inserted from its gallery is named with the word of its preset and the object id less one.
TEST(DrawingNames, MeasuredRibbonNamesMatch) {
  struct Case {
    const char* fixture;
    ExcelLocale locale;
  };
  for (const Case& c :
       {Case{"ribbon_names_ja.xlsx", ExcelLocale::kJaJP}, Case{"ribbon_names_en.xlsx", ExcelLocale::kEnUS},
        Case{"ribbon_names_de.xlsx", ExcelLocale::kDeDE}}) {
    SCOPED_TRACE(c.fixture);
    const Bytes bytes = ReadFile(std::string(FORMULON_FIXTURES_DIR) + "/excel/shapes/" + c.fixture);
    io::ReadOptions options;
    options.profile = ExcelProfile{ExcelHost::kMac365, c.locale};
    auto read = io::read_ooxml(io::ByteSpan{bytes.data(), bytes.size()}, options);
    ASSERT_TRUE(static_cast<bool>(read));
    const Workbook& wb = read.value().workbook;
    auto shapes = list_shapes(wb, 0);
    ASSERT_TRUE(static_cast<bool>(shapes));
    EXPECT_EQ(shapes.value().size(), 156U);
    for (const ShapeInfo& shape : shapes.value()) {
      SCOPED_TRACE(shape.prst + " " + std::to_string(shape.object.object_id));
      EXPECT_EQ(shape.object.name, default_shape_name(wb, shape.prst, false, shape.object.object_id));
    }
  }
}

// Every locale has a word for each of the gallery's presets, and its own word for a preset known by locale.
TEST(DrawingNames, EveryLocaleHasItsOwnWords) {
  struct Rect {
    ExcelLocale locale;
    const char* word;
  };
  constexpr Rect kRect[] = {
      {ExcelLocale::kJaJP, "正方形/長方形"}, {ExcelLocale::kEnUS, "Rectangle"},     {ExcelLocale::kDeDE, "Rechteck"},
      {ExcelLocale::kFrFR, "Rectangle"},     {ExcelLocale::kZhCN, "矩形"},          {ExcelLocale::kKoKR, "직사각형"},
      {ExcelLocale::kThTH, "สี่เหลี่ยมผืนผ้า"},    {ExcelLocale::kEsES, "Rectángulo"},    {ExcelLocale::kEsMX, "Rectángulo"},
      {ExcelLocale::kPtBR, "Retângulo"},     {ExcelLocale::kRuRU, "Прямоугольник"}, {ExcelLocale::kZhTW, "矩形"},
      {ExcelLocale::kItIT, "Rettangolo"},    {ExcelLocale::kNlNL, "Rechthoek"},
  };
  for (const Rect& row : kRect) {
    SCOPED_TRACE(static_cast<int>(row.locale));
    const Workbook wb = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, row.locale});
    EXPECT_EQ(default_shape_name(wb, "rect", false, 5U), std::string(row.word) + " 4");

    std::size_t with_word = 0;
    for (std::size_t i = 0; i < preset_geometry::preset_count(); ++i) {
      const std::string name = default_shape_name(wb, preset_geometry::name_at(i), false, 5U);
      if (name.rfind("Shape ", 0) != 0U) {
        ++with_word;
        EXPECT_GT(name.size(), std::string(" 4").size()) << preset_geometry::name_at(i);
      }
    }
    // 151 gallery presets, plus the six connector variants that take their base preset's word.
    EXPECT_EQ(with_word, 157U);
  }

  const Workbook fr = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kFrFR});
  EXPECT_EQ(default_shape_name(fr, "roundRect", false, 3U), "Rectangle\xC2\xA0: coins arrondis 2");
  const Workbook en = Workbook::create_for_profile(win_365_en_us_profile());
  EXPECT_EQ(default_shape_name(en, "noSmoking", false, 3U), "\"No\" Symbol 2");
}

// A preset the gallery does not offer keeps `Shape <id>`.
TEST(DrawingNames, PresetsOutsideTheGalleryKeepShapeId) {
  for (ExcelLocale locale : {ExcelLocale::kJaJP, ExcelLocale::kEnUS, ExcelLocale::kDeDE}) {
    SCOPED_TRACE(static_cast<int>(locale));
    const Workbook wb = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, locale});
    for (const char* prst :
         {"lineInv", "chartX", "chartPlus", "funnel", "actionButtonHome", "bentConnector9", "", "nope"}) {
      SCOPED_TRACE(prst);
      EXPECT_EQ(default_shape_name(wb, prst, false, 7U), "Shape 7");
    }
  }
}

// A connector takes the word of the gallery's connector, and the variants of a segment count share one word.
TEST(DrawingNames, ConnectorsTakeTheGalleryWord) {
  const Workbook de = Workbook::create_for_profile(ExcelProfile{ExcelHost::kMac365, ExcelLocale::kDeDE});
  EXPECT_EQ(default_shape_name(de, "line", false, 5U), "Gerade Verbindung 4");
  EXPECT_EQ(default_shape_name(de, "straightConnector1", false, 5U), "Gerade Verbindung mit Pfeil 4");
  EXPECT_EQ(default_shape_name(de, "bentConnector3", false, 5U), "Gewinkelte Verbindung 4");
  EXPECT_EQ(default_shape_name(de, "curvedConnector3", false, 5U), "Gekrümmte Verbindung 4");

  const Workbook en = Workbook::create_for_profile(win_365_en_us_profile());
  for (const char* prst : {"bentConnector2", "bentConnector4", "bentConnector5"}) {
    EXPECT_EQ(default_shape_name(en, prst, false, 9U), "Elbow Connector 8") << prst;
  }
  for (const char* prst : {"curvedConnector2", "curvedConnector4", "curvedConnector5"}) {
    EXPECT_EQ(default_shape_name(en, prst, false, 9U), "Curved Connector 8") << prst;
  }
  EXPECT_EQ(default_shape_name(en, "bentConnector9", false, 9U), "Shape 9");
  EXPECT_EQ(default_shape_name(en, "curvedConnector9", false, 9U), "Shape 9");
}

// A shape whose name is still its default takes the default name of its new id; any other name stays.
TEST(DrawingNames, RenumbersAutoshapeDefaultNames) {
  const Workbook en = Workbook::create_for_profile(win_365_en_us_profile());
  EXPECT_EQ(renumbered_default_shape_name(en, "rect", false, "Rectangle 3", 8U), "Rectangle 7");
  EXPECT_EQ(renumbered_default_shape_name(en, "line", false, "Straight Connector 3", 8U), "Straight Connector 7");
  EXPECT_FALSE(renumbered_default_shape_name(en, "rect", false, "Shape 3", 8U).has_value());
  EXPECT_FALSE(renumbered_default_shape_name(en, "rect", false, "Rectangle", 8U).has_value());
  EXPECT_FALSE(renumbered_default_shape_name(en, "rect", false, "Rectangle 3a", 8U).has_value());
  EXPECT_FALSE(renumbered_default_shape_name(en, "rect", false, "Notes", 8U).has_value());
  EXPECT_FALSE(renumbered_default_shape_name(en, "ellipse", false, "Rectangle 3", 8U).has_value());
  // A word that ends in a number is told from the number after it by the shape's own word.
  EXPECT_EQ(renumbered_default_shape_name(en, "accentCallout1", false,
                                          default_shape_name(en, "accentCallout1", false, 6U), 9U),
            default_shape_name(en, "accentCallout1", false, 9U));

  // The workbook's locale word and the en_US word both count.
  const Workbook ja = Workbook::create_for_profile(mac_365_ja_jp_profile());
  EXPECT_EQ(renumbered_default_shape_name(ja, "rect", false, "Rectangle 3", 8U), "正方形/長方形 7");
  EXPECT_EQ(renumbered_default_shape_name(ja, "rect", false, "正方形/長方形 3", 8U), "正方形/長方形 7");

  // Through a paste: a default name follows the new id, an explicit name does not.
  Book book(Workbook::create_for_profile(win_365_en_us_profile()));
  ShapeSpec spec;
  spec.fields = shape_field::kAnchor | shape_field::kPrst;
  spec.prst = "rect";
  spec.anchor_kind = AnchorKind::kOneCell;
  spec.from = AnchorPoint{1, 1, 0, 0};
  spec.cx = 914400;
  spec.cy = 457200;
  auto plain = insert_shape(book.wb(), 0, spec);
  ASSERT_TRUE(static_cast<bool>(plain));
  spec.fields |= shape_field::kName;
  spec.name = "Notes";
  auto named = insert_shape(book.wb(), 0, spec);
  ASSERT_TRUE(static_cast<bool>(named));
  spec.name = "Shape 3";
  auto numbered = insert_shape(book.wb(), 0, spec);
  ASSERT_TRUE(static_cast<bool>(numbered));
  const std::uint32_t copy_plain = book.Paste(0, plain.value(), 0);
  const std::uint32_t copy_named = book.Paste(0, named.value(), 0);
  const std::uint32_t copy_numbered = book.Paste(0, numbered.value(), 0);
  const Items items = book.Items(0);
  ASSERT_EQ(items.size(), 6U);
  EXPECT_EQ(items[0], (Item{plain.value(), "Rectangle " + std::to_string(plain.value() - 1U)}));
  EXPECT_EQ(items[3], (Item{copy_plain, "Rectangle " + std::to_string(copy_plain - 1U)}));
  EXPECT_EQ(items[4], (Item{copy_named, "Notes"}));
  EXPECT_EQ(items[5], (Item{copy_numbered, "Shape 3"}));
}

// The table rows follow the preset table's order: the presets without a word are exactly the ones listed.
TEST(DrawingNames, TableRowsRoundTripPresetNames) {
  const Workbook en = Workbook::create_for_profile(win_365_en_us_profile());
  const std::set<std::string> without_word = {"actionButtonBackPrevious",
                                              "actionButtonBeginning",
                                              "actionButtonBlank",
                                              "actionButtonDocument",
                                              "actionButtonEnd",
                                              "actionButtonForwardNext",
                                              "actionButtonHelp",
                                              "actionButtonHome",
                                              "actionButtonInformation",
                                              "actionButtonMovie",
                                              "actionButtonReturn",
                                              "actionButtonSound",
                                              "chartPlus",
                                              "chartStar",
                                              "chartX",
                                              "cornerTabs",
                                              "flowChartOfflineStorage",
                                              "funnel",
                                              "gear6",
                                              "gear9",
                                              "leftCircularArrow",
                                              "leftRightCircularArrow",
                                              "leftRightRibbon",
                                              "lineInv",
                                              "nonIsoscelesTrapezoid",
                                              "pieWedge",
                                              "plaqueTabs",
                                              "squareTabs",
                                              "swooshArrow",
                                              "upDownArrowCallout"};
  std::set<std::string> seen;
  for (std::size_t i = 0; i < preset_geometry::preset_count(); ++i) {
    const std::string prst(preset_geometry::name_at(i));
    EXPECT_EQ(preset_geometry::index_of(prst), i);
    const std::string name = default_shape_name(en, prst, false, 2U);
    const bool word = name.rfind("Shape ", 0) != 0U;
    if (!word) {
      seen.insert(prst);
      EXPECT_EQ(name, "Shape 2");
    } else {
      EXPECT_GT(name.size(), std::string(" 1").size()) << prst;
    }
  }
  EXPECT_EQ(seen, without_word);
}

}  // namespace
}  // namespace formulon
