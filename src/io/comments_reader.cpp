// @size-budget: 2 KB
//
// Implementation of the comments-part reader. See comments_reader.h
// for the contract; the format is a small fragment of OOXML so the
// implementation is intentionally short and self-contained.

#include "io/comments_reader.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <limits>
#include <string>
#include <string_view>
#include <unordered_map>
#include <utility>
#include <vector>

#include "io/cell_parser.h"
#include "io/ooxml_defs.h"
#include "io/styles_reader.h"
#include "io/xml_escape.h"
#include "io/xml_utils.h"
#include "pugixml.hpp"
#include "sheet.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "utils/structured_log.h"

namespace formulon::io {

Expected<std::vector<CellComment>, Error> read_comments(const std::vector<std::uint8_t>& bytes,
                                                        std::vector<std::string>* authors_out, std::uint32_t* skipped) {
  if (skipped != nullptr) {
    *skipped = 0;
  }
  std::vector<CellComment> out;
  pugi::xml_document doc;
  RETURN_IF_ERROR(load_xml_part(doc, bytes, "comments_reader", "comments part", kNsSpreadsheetMl));
  pugi::xml_node root = doc.child("comments");
  if (!root) {
    return make_error(FormulonErrorCode::kIoSheetCorrupt, "comments part: missing <comments> root",
                      "context=comments_reader");
  }

  // Author table: `<authors><author>Alice</author>...</authors>`. The
  // table is referenced by `<comment authorId="N">` indices.
  std::vector<std::string> authors;
  if (pugi::xml_node a = root.child("authors"); a) {
    for (pugi::xml_node au = a.child("author"); au; au = au.next_sibling("author")) {
      std::string author;
      AppendOoxmlTextUnescaped(author, au.text().get());
      authors.push_back(std::move(author));
    }
  }

  if (authors_out != nullptr) {
    *authors_out = authors;
  }
  pugi::xml_node list = root.child("commentList");
  if (!list) {
    // Empty author table with no <commentList> is technically legal;
    // surface the empty list rather than failing.
    return out;
  }
  std::uint32_t skip_count = 0;
  for (pugi::xml_node c = list.child("comment"); c; c = c.next_sibling("comment")) {
    const std::string_view ref = c.attribute("ref").value();
    auto rc = parse_a1(ref);
    if (ref.empty() || !rc) {
      // A note carries no cell value, so one without a cell is dropped and the load continues.
      StructuredLog("io.sheet.overlay.skip")
          .field("part", std::string_view("comments"))
          .field("reason", std::string_view("ref missing or unparseable"))
          .field("ref", ref)
          .error_code(FormulonErrorCode::kIoSheetCorrupt)
          .warn();
      ++skip_count;
      continue;
    }
    CellComment cc;
    cc.row = rc.value().first;
    cc.col = rc.value().second;
    const auto author_id = parse_xml_u32_attr_strict(c.attribute("authorId"));
    if (author_id && static_cast<std::size_t>(*author_id) < authors.size()) {
      cc.author = authors[static_cast<std::size_t>(*author_id)];
    }
    cc.uid = c.attribute("xr:uid").value();
    if (pugi::xml_node text = c.child("text"); text) {
      // Comment XML never carries `<rPh>` in practice (kana phonetic
      // guides only attach to shared-string entries), so the unified
      // walker's rPh-skip is a no-op for this path.
      (void)append_rich_text(text, cc.text);
      // A direct `<t>` ahead of the runs is unformatted text the runs alone would lose.
      if (pugi::xml_node t = text.child("t"); t && text.child("r")) {
        TextRun& lead = cc.runs.emplace_back();
        for (; t; t = t.next_sibling("t")) {
          AppendOoxmlTextUnescaped(lead.text, t.text().get());
        }
      }
      for (pugi::xml_node r = text.child("r"); r; r = r.next_sibling("r")) {
        TextRun& run = cc.runs.emplace_back();
        (void)append_rich_text(r, run.text);
        if (const pugi::xml_node props = r.child("rPr")) {
          ASSIGN_OR_RETURN(run.font, read_font(props));
        }
      }
    }
    out.push_back(std::move(cc));
  }
  if (skipped != nullptr) {
    *skipped = skip_count;
  }
  return out;
}

namespace {

/// Each `xmlns:<prefix>="<uri>"` of `vml` in text order.
template <typename Fn>
void ForEachPrefixDeclaration(std::string_view vml, Fn&& fn) {
  constexpr std::string_view kDecl = "xmlns:";
  for (std::size_t at = vml.find(kDecl); at != std::string_view::npos; at = vml.find(kDecl, at + 1U)) {
    const std::size_t name_at = at + kDecl.size();
    const std::size_t eq = vml.find('=', name_at);
    if (eq == std::string_view::npos || eq + 1U >= vml.size()) {
      return;
    }
    const char quote = vml[eq + 1U];
    const std::size_t value_end = quote == '"' || quote == '\'' ? vml.find(quote, eq + 2U) : std::string_view::npos;
    const std::string_view name = vml.substr(name_at, eq - name_at);
    if (value_end == std::string_view::npos || name.empty() ||
        name.find_first_of(" \t\r\n<>/") != std::string_view::npos) {
      continue;
    }
    fn(name, vml.substr(eq + 2U, value_end - eq - 2U));
  }
}

}  // namespace

VmlPrefixes vml_prefixes(std::string_view vml) {
  VmlPrefixes out;
  bool seen_v = false;
  bool seen_o = false;
  bool seen_x = false;
  ForEachPrefixDeclaration(vml, [&](std::string_view name, std::string_view uri) {
    const auto take = [&](bool& seen, std::string& slot) {
      if (!seen) {
        seen = true;
        slot = std::string(name);
      }
    };
    if (uri == kNsVml) {
      take(seen_v, out.v);
    } else if (uri == kNsVmlOffice) {
      take(seen_o, out.o);
    } else if (uri == kNsVmlExcel) {
      take(seen_x, out.x);
    }
  });
  return out;
}

std::string canonical_vml_prefixes(std::string_view vml) {
  // Source prefix -> canonical prefix, for every prefix that changes.
  std::unordered_map<std::string, std::string> renames;
  std::vector<std::string> declared;
  ForEachPrefixDeclaration(vml, [&](std::string_view name, std::string_view uri) {
    declared.emplace_back(name);
    const std::string_view canonical = uri == kNsVml         ? std::string_view("v")
                                       : uri == kNsVmlOffice ? std::string_view("o")
                                       : uri == kNsVmlExcel  ? std::string_view("x")
                                                             : std::string_view();
    if (!canonical.empty() && name != canonical) {
      renames.emplace(std::string(name), std::string(canonical));
    } else if (canonical.empty() && (name == "v" || name == "o" || name == "x")) {
      renames.emplace(std::string(name), std::string());
    }
  });
  if (renames.empty()) {
    return std::string(vml);
  }
  // A foreign namespace bound to `v`, `o` or `x` moves to the first free `<name>_`, `<name>__`, ...
  for (auto& [from, to] : renames) {
    if (!to.empty()) {
      continue;
    }
    to = from + "_";
    while (std::find(declared.begin(), declared.end(), to) != declared.end()) {
      to.push_back('_');
    }
  }
  std::string out;
  out.reserve(vml.size());
  // Appends an element, attribute or `xmlns:` declaration name with its prefix respelled.
  const auto append_name = [&](std::string_view name) {
    constexpr std::string_view kDecl = "xmlns:";
    const bool decl = name.compare(0, kDecl.size(), kDecl) == 0;
    const std::string_view body = decl ? name.substr(kDecl.size()) : name;
    const std::size_t colon = decl ? body.size() : body.find(':');
    const auto hit = colon == std::string_view::npos ? renames.end() : renames.find(std::string(body.substr(0, colon)));
    if (hit == renames.end()) {
      out.append(name);
      return;
    }
    out.append(decl ? kDecl : std::string_view()).append(hit->second).append(body.substr(colon));
  };
  std::size_t at = 0;
  while (at < vml.size()) {
    const std::size_t lt = vml.find('<', at);
    if (lt == std::string_view::npos) {
      out.append(vml.substr(at));
      break;
    }
    out.append(vml.substr(at, lt - at));
    const std::string_view rest = vml.substr(lt);
    // Comments, CDATA, declarations and processing instructions are copied as they are.
    std::string_view skip_to;
    if (rest.compare(0, 4, "<!--") == 0) {
      skip_to = "-->";
    } else if (rest.compare(0, 9, "<![CDATA[") == 0) {
      skip_to = "]]>";
    } else if (rest.size() > 1U && (rest[1] == '!' || rest[1] == '?')) {
      skip_to = ">";
    }
    if (!skip_to.empty()) {
      const std::size_t end = vml.find(skip_to, lt + 2U);
      const std::size_t stop = end == std::string_view::npos ? vml.size() : end + skip_to.size();
      out.append(vml.substr(lt, stop - lt));
      at = stop;
      continue;
    }
    // A tag: its name, then each attribute name outside quoted values.
    std::size_t i = lt + 1U;
    if (i < vml.size() && vml[i] == '/') {
      ++i;
    }
    out.append(vml.substr(lt, i - lt));
    std::size_t name_end = i;
    while (name_end < vml.size() && !is_xml_space(vml[name_end]) && vml[name_end] != '>' && vml[name_end] != '/') {
      ++name_end;
    }
    append_name(vml.substr(i, name_end - i));
    i = name_end;
    while (i < vml.size() && vml[i] != '>') {
      const char ch = vml[i];
      if (ch == '"' || ch == '\'') {
        const std::size_t close = vml.find(ch, i + 1U);
        const std::size_t stop = close == std::string_view::npos ? vml.size() : close + 1U;
        out.append(vml.substr(i, stop - i));
        i = stop;
      } else if (is_xml_space(ch) || ch == '/' || ch == '=') {
        out.push_back(ch);
        ++i;
      } else {
        std::size_t end = i;
        while (end < vml.size() && !is_xml_space(vml[end]) && vml[end] != '=' && vml[end] != '>' && vml[end] != '/') {
          ++end;
        }
        append_name(vml.substr(i, end - i));
        i = end;
      }
    }
    at = i;
  }
  return out;
}

std::size_t find_vml_element(std::string_view text, std::string_view qname, std::size_t from) {
  for (std::size_t at = text.find(qname, from); at != std::string_view::npos; at = text.find(qname, at + 1U)) {
    const std::size_t end = at + qname.size();
    if (at > 0U && text[at - 1U] == '<' &&
        (end == text.size() || text[end] == '>' || text[end] == '/' || is_xml_space(text[end]))) {
      return at - 1U;
    }
  }
  return std::string_view::npos;
}

namespace {

constexpr std::string_view kShapeOpen = "<v:shape ";
constexpr std::string_view kShapeClose = "</v:shape>";

/// The text between `<qname ...>` and `</qname>` inside `block`, or empty.
std::string_view ElementText(std::string_view block, std::string_view qname) {
  const std::size_t open = find_vml_element(block, qname);
  if (open == std::string_view::npos) {
    return {};
  }
  const std::string close_tag = "</" + std::string(qname) + ">";
  const std::size_t start = block.find('>', open);
  const std::size_t end = block.find(close_tag, open);
  if (start == std::string_view::npos || end == std::string_view::npos || end < start) {
    return {};
  }
  return block.substr(start + 1U, end - start - 1U);
}

std::string_view Trim(std::string_view text) {
  while (!text.empty() && is_xml_space(text.front())) {
    text.remove_prefix(1U);
  }
  while (!text.empty() && is_xml_space(text.back())) {
    text.remove_suffix(1U);
  }
  return text;
}

bool ParseInt(std::string_view text, std::int64_t& out) {
  text = Trim(text);
  if (text.empty() || text.size() > 10U) {
    return false;
  }
  const bool negative = text.front() == '-';
  if (negative) {
    text.remove_prefix(1U);
  }
  if (text.empty()) {
    return false;
  }
  std::int64_t value = 0;
  for (const char ch : text) {
    if (!strings::is_ascii_digit(ch)) {
      return false;
    }
    value = value * 10 + (ch - '0');
  }
  out = negative ? -value : value;
  return true;
}

}  // namespace

void apply_vml_note_shapes(std::string_view source, std::vector<CellComment>& comments) {
  const std::string canonical = canonical_vml_prefixes(source);
  const std::string_view vml = canonical;
  // The first comment at a cell takes its shape.
  std::unordered_map<std::uint64_t, std::size_t> by_cell;
  by_cell.reserve(comments.size());
  for (std::size_t i = 0; i < comments.size(); ++i) {
    by_cell.emplace((static_cast<std::uint64_t>(comments[i].row) << 32U) | comments[i].col, i);
  }
  // Each byte is scanned once: a shape is the last open before its close,
  // and the search resumes after that close.
  for (std::size_t at = vml.find(kShapeOpen); at != std::string_view::npos;) {
    const std::size_t end = vml.find(kShapeClose, at);
    if (end == std::string_view::npos) {
      break;
    }
    for (std::size_t inner = vml.find(kShapeOpen, at + 1U); inner < end; inner = vml.find(kShapeOpen, at + 1U)) {
      at = inner;
    }
    const std::size_t shape_at = at;
    at = vml.find(kShapeOpen, end + kShapeClose.size());
    const std::string_view shape = vml.substr(shape_at, end - shape_at);
    const std::size_t tag_end = shape.find('>');
    const std::string_view client = ElementText(shape, "x:ClientData");
    if (tag_end == std::string_view::npos || shape.find("ObjectType=\"Note\"") == std::string_view::npos) {
      continue;
    }
    std::int64_t row = 0;
    std::int64_t col = 0;
    if (!ParseInt(ElementText(client, "x:Row"), row) || !ParseInt(ElementText(client, "x:Column"), col) || row < 0 ||
        col < 0) {
      continue;
    }
    if (row > std::numeric_limits<std::uint32_t>::max() || col > std::numeric_limits<std::uint32_t>::max()) {
      continue;
    }
    const auto found = by_cell.find((static_cast<std::uint64_t>(row) << 32U) | static_cast<std::uint64_t>(col));
    if (found != by_cell.end()) {
      CellComment& comment = comments[found->second];
      comment.vml_shape = std::string(vml.substr(shape_at, end + kShapeClose.size() - shape_at));
      comment.visible = shape.substr(0, tag_end).find("visibility:visible") != std::string_view::npos ||
                        find_vml_element(client, "x:Visible") != std::string_view::npos;
      // Eight comma-separated integers, held relative to the cell; anything else, or a
      // value the int32 box cannot hold, leaves the default box.
      std::string_view anchor = ElementText(client, "x:Anchor");
      std::array<std::int64_t, 8> wide{};
      bool ok = !anchor.empty();
      for (std::size_t k = 0; k < wide.size() && ok; ++k) {
        const std::size_t comma = anchor.find(',');
        ok = ParseInt(anchor.substr(0, comma), wide[k]) && (k + 1U == wide.size() || comma != std::string_view::npos);
        anchor = comma == std::string_view::npos ? std::string_view() : anchor.substr(comma + 1U);
      }
      if (ok) {
        wide[0] -= static_cast<std::int64_t>(comment.col);
        wide[2] -= static_cast<std::int64_t>(comment.row);
        wide[4] -= static_cast<std::int64_t>(comment.col);
        wide[6] -= static_cast<std::int64_t>(comment.row);
        std::array<std::int32_t, 8> box{};
        for (std::size_t k = 0; k < wide.size() && ok; ++k) {
          ok = wide[k] >= std::numeric_limits<std::int32_t>::min() &&
               wide[k] <= std::numeric_limits<std::int32_t>::max();
          box[k] = static_cast<std::int32_t>(wide[k]);
        }
        if (ok) {
          comment.has_box = true;
          comment.box = box;
        }
      }
    }
  }
}

std::vector<CommentShape> comment_shapes_read_with(const Sheet& sheet, std::uint32_t skipped_notes) {
  std::vector<CommentShape> shapes = sheet.comment_shapes();
  if (skipped_notes != 0U) {
    CommentShape skipped;
    skipped.row = std::numeric_limits<std::uint32_t>::max();
    skipped.col = std::numeric_limits<std::uint32_t>::max();
    shapes.push_back(std::move(skipped));
  }
  return shapes;
}

std::string vml_non_note_shapes(std::string_view source) {
  const std::string canonical = canonical_vml_prefixes(source);
  const std::string_view vml = canonical;
  constexpr std::string_view kTypeOpen = "<v:shapetype";
  constexpr std::string_view kTypeClose = "</v:shapetype>";
  std::string out;
  for (std::size_t at = vml.find("<v:shape"); at != std::string_view::npos; at = vml.find("<v:shape", at)) {
    const bool is_type = vml.compare(at, kTypeOpen.size(), kTypeOpen) == 0;
    if (!is_type && vml.compare(at, kShapeOpen.size(), kShapeOpen) != 0) {
      at += kShapeOpen.size() - 1U;
      continue;
    }
    const std::size_t tag_end = vml.find('>', at);
    if (tag_end == std::string_view::npos) {
      break;
    }
    std::size_t end = tag_end + 1U;
    if (vml[tag_end - 1U] != '/') {
      const std::string_view close = is_type ? kTypeClose : kShapeClose;
      const std::size_t close_at = vml.find(close, tag_end);
      if (close_at == std::string_view::npos) {
        break;
      }
      end = close_at + close.size();
    }
    const std::string_view element = vml.substr(at, end - at);
    const std::string_view open_tag = vml.substr(at, tag_end - at);
    const bool keep = is_type ? open_tag.find("id=\"_x0000_t202\"") == std::string_view::npos
                              : element.find("ObjectType=\"Note\"") == std::string_view::npos;
    if (keep) {
      out.append(element);
      out.push_back('\n');
    }
    at = end;
  }
  return out;
}

}  // namespace formulon::io
