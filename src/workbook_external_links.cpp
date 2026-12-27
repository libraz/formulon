//
// Cross-workbook links for `Workbook`: the external-link table lookups, the
// binding of external-book references in formulas, formula ingestion and the
// self-book-name spelling.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "defined_name.h"
#include "defined_name_table.h"
#include "eval/builtin_names.h"
#include "external_link.h"
#include "hyperlink_address.h"
#include "io/format_detect.h"
#include "io/future_functions.h"
#include "local_path.h"
#include "parser/ast.h"
#include "parser/ast_format.h"
#include "parser/ast_shift.h"
#include "parser/external_book_spelling.h"
#include "parser/formula_prefix.h"
#include "parser/literal_spelling.h"
#include "parser/parser_detail.h"
#include "parser/structured_ref_spelling.h"
#include "sheet.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/expected.h"
#include "utils/formula_text.h"
#include "utils/resource_budget.h"
#include "utils/status_macros.h"
#include "utils/strings.h"
#include "workbook.h"
#include "workbook_formula_index.h"
#include "workbook_internal.h"

namespace formulon {

namespace {

using detail::MayNameExternalBook;

using local_path::LocalPath;
using local_path::RootKind;
using parser::detail::IsPathSeparator;

// The percent-decoded file name a link target ends in.
std::string LinkFileName(std::string_view target) {
  const std::size_t sep = target.find_last_of("/\\");
  return parser::percent_decode(sep == std::string_view::npos ? target : target.substr(sep + 1));
}

constexpr std::string_view kFileUrlPrefix = "file:///";

// Directory the link displays: from the alternate absolute URL when Excel recorded one, otherwise from the target
// itself; a `/`-rooted target is a path on `main_root`, the drive or share of the book (see `MainRoot`).
std::string LinkDisplayPath(const ExternalLinkRecord& rec, std::string_view main_root,
                            parser::LinkPathDisplay display = parser::LinkPathDisplay::kWindows) {
  return parser::display_path_for_link_target(rec.absolute_target.empty() ? rec.target : rec.absolute_target, main_root,
                                              display);
}

std::string LinkBookName(const ExternalLinkRecord& rec) {
  return LinkFileName(rec.target.empty() ? rec.absolute_target : rec.target);
}

bool IsBookLink(const ExternalLinkRecord& rec) noexcept {
  return rec.kind == ExternalLinkRecord::Kind::kExternalBook || rec.kind == ExternalLinkRecord::Kind::kUnknown;
}

// Path equality under ASCII case folding, with `/` and `\` interchangeable.
bool SamePath(std::string_view a, std::string_view b) noexcept {
  if (a.size() != b.size()) {
    return false;
  }
  for (std::size_t i = 0; i < a.size(); ++i) {
    if (IsPathSeparator(a[i]) && IsPathSeparator(b[i])) {
      continue;
    }
    if (strings::ascii_to_lower(a[i]) != strings::ascii_to_lower(b[i])) {
      return false;
    }
  }
  return true;
}

std::string_view StripTrailingSeparators(std::string_view path) noexcept {
  while (!path.empty() && IsPathSeparator(path.back())) {
    path.remove_suffix(1U);
  }
  return path;
}

// The folder a book's rule paths are spelled against: the location's directory, the loaded `absPath`, or the one
// both name; empty when they differ or neither exists.
std::string RuleFolder(const Workbook& wb) {
  std::string_view located;
  if (wb.location() && wb.location()->directory) {
    located = StripTrailingSeparators(*wb.location()->directory);
  }
  const std::string_view loaded = StripTrailingSeparators(wb.loaded_abs_path());
  if (located.empty()) {
    return std::string(loaded);
  }
  return loaded.empty() || SamePath(located, loaded) ? std::string(located) : std::string();
}

// `folder` split at its root; a bare drive (`C:`) is that drive's root folder.
std::optional<LocalPath> ParseFolder(std::string_view folder) {
  if (folder.size() == 2U && strings::is_ascii_alpha(folder[0]) && folder[1] == ':') {
    return local_path::parse_plain_path(std::string(folder) + "\\");
  }
  return local_path::parse_plain_path(folder);
}

// The root of a drive or UNC path as Windows writes it (`C:`, `\\server\share`); empty for a POSIX path.
std::string RootText(const LocalPath& path) {
  switch (path.kind) {
    case RootKind::kDrive:
      return path.root + ":";
    case RootKind::kUnc: {
      std::string out = "\\\\" + path.root;
      for (char& c : out) {
        c = c == '/' ? '\\' : c;
      }
      return out;
    }
    case RootKind::kPosix:
      break;
  }
  return {};
}

// The drive or share of the folder `wb` is saved in; empty for a POSIX or unknown folder.
std::string MainRoot(const Workbook& wb) {
  const std::optional<LocalPath> folder = ParseFolder(RuleFolder(wb));
  return folder ? RootText(*folder) : std::string();
}

// The book a `file:///` URL on a drive or UNC share names, split at its root; none for any other target.
std::optional<LocalPath> ParseWindowsUrl(std::string_view target) {
  if (!strings::starts_with(target, kFileUrlPrefix)) {
    return std::nullopt;
  }
  std::optional<LocalPath> path =
      local_path::parse_plain_path(parser::percent_decode(target.substr(kFileUrlPrefix.size())));
  if (!path || path->kind == RootKind::kPosix || path->segments.empty()) {
    return std::nullopt;
  }
  return path;
}

// The segments of `path` from `from` on, joined with `/`.
std::string SlashPath(const LocalPath& path, std::size_t from) {
  std::string out;
  for (std::size_t i = from; i < path.segments.size(); ++i) {
    if (i != from) {
      out.push_back('/');
    }
    out.append(path.segments[i]);
  }
  return out;
}

// Whether the folders of the book `link` names open with the first `count` folders of `folder`, ASCII
// case-insensitively.
bool OpensWithFolders(const LocalPath& link, const LocalPath& folder, std::size_t count) {
  if (link.segments.size() <= count) {
    return false;
  }
  for (std::size_t i = 0; i < count; ++i) {
    if (!strings::case_insensitive_eq(link.segments[i], folder.segments[i])) {
      return false;
    }
  }
  return true;
}

// The target a new link records for `path` + `book`: a drive or UNC path as the `file:///` URL a save writes for
// it, any other path followed by the book.
std::string TargetForNewLink(std::string_view path, std::string_view book) {
  const std::optional<LocalPath> folder = path.empty() || path[0] == '/' ? std::nullopt : ParseFolder(path);
  if (!folder) {
    std::string out(path);
    out.append(book);
    return out;
  }
  std::string url(kFileUrlPrefix);
  url.append(RootText(*folder)).push_back('\\');
  for (const std::string& name : folder->segments) {
    url.append(name).push_back('\\');
  }
  url.append(book);
  return parser::percent_encode_target(url);
}

// Position in `links` of the link `path` + `book` names (see
// `Workbook::find_external_link`), or `links.size()` when none does.
std::size_t FindLinkPosition(const std::vector<ExternalLinkRecord>& links, std::string_view path, std::string_view book,
                             std::string_view main_root) {
  std::size_t found = links.size();
  const auto take_lowest = [&links, &found](std::size_t i) {
    if (found == links.size() || links[i].index < links[found].index) {
      found = i;
    }
  };
  if (!path.empty()) {
    std::string key(path);
    key.append(book);
    std::vector<std::string> dirs;
    std::vector<std::string> names;
    dirs.reserve(links.size());
    names.reserve(links.size());
    for (const ExternalLinkRecord& link : links) {
      dirs.push_back(LinkDisplayPath(link, main_root));
      names.push_back(LinkBookName(link));
    }
    for (std::size_t i = 0; i < links.size(); ++i) {
      if (!dirs[i].empty() && SamePath(dirs[i] + names[i], key)) {
        return i;
      }
    }
    // The folder a Mac formula bar shows names the same link.
    for (std::size_t i = 0; i < links.size(); ++i) {
      const std::string mac = LinkDisplayPath(links[i], main_root, parser::LinkPathDisplay::kMac);
      if (!mac.empty() && mac != dirs[i] && SamePath(mac + names[i], key)) {
        return i;
      }
    }
    for (std::size_t i = 0; i < links.size(); ++i) {
      if (dirs[i].empty() && strings::case_insensitive_eq(names[i], book)) {
        take_lowest(i);
      }
    }
    return found;
  }
  for (std::size_t i = 0; i < links.size(); ++i) {
    if (strings::case_insensitive_eq(LinkFileName(links[i].target), book) ||
        strings::case_insensitive_eq(LinkFileName(links[i].absolute_target), book)) {
      take_lowest(i);
    }
  }
  return found;
}

// The link a cross-workbook reference's directory and book name, or none.
const ExternalLinkRecord* LinkForBook(const Workbook& wb, std::string_view path, std::string_view book) {
  if (const ExternalLinkRecord* rec = wb.find_external_link(path, book); rec != nullptr) {
    return rec;
  }
  // Formula text kept as stored in a part (a sparkline or x14 rule source) names its book by link index, `[n]`.
  std::uint32_t index = 0U;
  if (!path.empty() || book.empty() || book.size() > 9U || !parser::detail::IsAllAsciiDigits(book)) {
    return nullptr;
  }
  for (const char c : book) {
    index = index * 10U + static_cast<std::uint32_t>(c - '0');
  }
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    if (rec.index == index) {
      return &rec;
    }
  }
  return nullptr;
}

// `linked_book_path` of the link `path` / `book` names, or empty when none does.
std::string BookPathOf(const void* ctx, std::string_view path, std::string_view book) {
  const auto& wb = *static_cast<const Workbook*>(ctx);
  const ExternalLinkRecord* rec = LinkForBook(wb, path, book);
  return rec != nullptr ? linked_book_path(wb, *rec) : std::string();
}

std::uint32_t IndexForBook(const void* ctx, std::string_view path, std::string_view book) {
  const ExternalLinkRecord* rec = LinkForBook(*static_cast<const Workbook*>(ctx), path, book);
  return rec != nullptr ? rec->index : 0U;
}

// Position of `sheet` in the sheet list of the link `path` / `book` names, entered names included.
std::size_t SheetPositionInLink(const void* ctx, std::string_view path, std::string_view book, std::string_view sheet) {
  const ExternalLinkRecord* rec = LinkForBook(*static_cast<const Workbook*>(ctx), path, book);
  const std::uint32_t at = rec != nullptr ? rec->book.sheet_index(sheet) : ExternalBook::kNoSheet;
  return at != ExternalBook::kNoSheet ? at : parser::kUnknownSheet;
}

// `SheetPositionInLink` for a cross-workbook span; a span of this workbook is left as it is.
std::size_t LinkedSheetPosition(const void* ctx, std::string_view path, std::string_view book, std::string_view sheet) {
  return book.empty() ? parser::kUnknownSheet : SheetPositionInLink(ctx, path, book, sheet);
}

// Tab position of a sheet of this workbook; links are not consulted.
std::size_t LocalSheetPosition(const void* ctx, std::string_view /*path*/, std::string_view book,
                               std::string_view sheet) {
  if (!book.empty()) {
    return parser::kUnknownSheet;
  }
  const std::size_t index = static_cast<const Workbook*>(ctx)->sheet_index_by_name(sheet);
  return index != Workbook::kNoSheet ? index : parser::kUnknownSheet;
}

bool ResolveLinkIndex(const void* ctx, std::uint32_t index, parser::ExternalBookDisplay* out) {
  const auto& wb = *static_cast<const Workbook*>(ctx);
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    if (rec.index != index) {
      continue;
    }
    out->book = LinkBookName(rec);
    if (out->book.empty()) {
      return false;
    }
    out->path = LinkDisplayPath(rec, MainRoot(wb));
    return true;
  }
  return false;
}

// `relative` joined onto `folder`; empty when `relative` has a `.` or `..` segment.
std::string ResolveAgainst(std::string_view folder, std::string_view relative) {
  for (std::size_t begin = 0; begin <= relative.size();) {
    std::size_t end = begin;
    while (end < relative.size() && !IsPathSeparator(relative[end])) {
      ++end;
    }
    const std::string_view segment = relative.substr(begin, end - begin);
    if (segment == "." || segment == "..") {
      return {};
    }
    begin = end + 1U;
  }
  std::string out(folder);
  if (!IsPathSeparator(out.back())) {
    out.push_back(folder.find('\\') != std::string_view::npos ? '\\' : '/');
  }
  out.append(relative);
  return out;
}

// `full` below `folder` as a `/`-separated path; empty when it is not.
std::string BelowFolder(std::string_view folder, std::string_view full) {
  if (folder.empty() || full.size() <= folder.size() + 1U || full.substr(0, folder.size()) != folder ||
      !IsPathSeparator(full[folder.size()])) {
    return {};
  }
  std::string out(full.substr(folder.size() + 1U));
  for (char& c : out) {
    c = c == '\\' ? '/' : c;
  }
  return out;
}

// Spells a created link to `full` from `folder` as Excel does: relative to the folder alone when below it, else the
// absolute target plus a `../` relative URL when below its parent.
void SpellFolderRelative(ExternalLinkSpelling& out, std::string_view folder, std::string_view full) {
  if (std::string below = BelowFolder(folder, full); !below.empty()) {
    out.target = std::move(below);
    return;
  }
  std::size_t cut = folder.size();
  while (cut > 0 && !IsPathSeparator(folder[cut - 1U])) {
    --cut;
  }
  if (cut <= 1U) {
    return;
  }
  if (std::string below = BelowFolder(folder.substr(0, cut - 1U), full); !below.empty()) {
    out.relative_target = "../" + below;
    out.relative_rel_id = "rId2";
  }
}

// The spelling a save gives the created link `rec` from the book's `folder` (empty when unknown), keyed by the root
// of the link's path. A drive or UNC book is written with its absolute URL beside the primary target: on another
// root, or with no folder, the URL is the primary too; on the folder's root the primary is the path from the folder
// when below it, else the path below the root, with a `../` relative URL when below the folder's parent. Any other
// path takes the POSIX rule (`SpellFolderRelative`), unless the link was retargeted at it, which keeps the path as
// both its target and its absolute URL.
ExternalLinkSpelling SpellCreatedLink(const ExternalLinkRecord& rec, std::string_view folder) {
  ExternalLinkSpelling out;
  out.target = rec.target;
  if (rec.target_path_missing || rec.target.find_first_of("/\\") == std::string::npos) {
    return out;
  }
  const std::optional<LocalPath> link = ParseWindowsUrl(rec.target);
  if (!link && !rec.absolute_target.empty()) {
    out.absolute_target = rec.absolute_target;
    out.absolute_rel_id = "rId2";
    return out;
  }
  if (!link) {
    SpellFolderRelative(out, folder, rec.target);
    return out;
  }
  out.absolute_target = rec.target;
  out.absolute_rel_id = "rId2";
  const std::optional<LocalPath> main = ParseFolder(folder);
  if (!main || main->kind != link->kind || !strings::case_insensitive_eq(main->root, link->root)) {
    return out;
  }
  const std::size_t depth = main->segments.size();
  if (OpensWithFolders(*link, *main, depth)) {
    out.target = parser::percent_encode_target(SlashPath(*link, depth));
    return out;
  }
  out.target = parser::percent_encode_target("/" + SlashPath(*link, 0));
  // One `..` level at most, and none from a folder directly below the root.
  if (depth >= 2U && OpensWithFolders(*link, *main, depth - 1U)) {
    out.relative_target = parser::percent_encode_target("../" + SlashPath(*link, depth - 1U));
    out.relative_rel_id = "rId3";
  }
  return out;
}

}  // namespace

ExternalLinkSpelling spell_link(const Workbook& wb, const ExternalLinkRecord& rec) {
  if (rec.created) {
    return SpellCreatedLink(rec, RuleFolder(wb));
  }
  return ExternalLinkSpelling{rec.target, rec.absolute_target, rec.absolute_rel_id, rec.relative_target,
                              rec.relative_rel_id};
}

std::string linked_book_path(const Workbook& wb, const ExternalLinkRecord& rec) {
  const std::string name = LinkFileName(rec.target);
  if (name.empty()) {
    return {};
  }
  // A drive or UNC URL names the book whatever the folder; a target beside it may lack the drive.
  for (const std::string* url : {&rec.absolute_target, &rec.target}) {
    if (ParseWindowsUrl(*url)) {
      return parser::display_path_for_link_target(*url) + name;
    }
  }
  const std::string folder = RuleFolder(wb);
  if (folder.empty()) {
    return {};
  }
  if (const std::string dir = parser::display_path_for_link_target(rec.target, MainRoot(wb)); !dir.empty()) {
    return dir + name;
  }
  const std::string target = parser::percent_decode(rec.target);
  const std::optional<LocalPath> rooted = local_path::parse_plain_path(target);
  return rooted && rooted->kind != RootKind::kPosix ? target : ResolveAgainst(folder, target);
}

std::vector<const ExternalLinkRecord*> Workbook::external_links_by_index(bool skip_ole_dde) const {
  std::vector<const ExternalLinkRecord*> out;
  out.reserve(external_links_.size());
  for (const ExternalLinkRecord& rec : external_links_) {
    if (skip_ole_dde &&
        (rec.kind == ExternalLinkRecord::Kind::kOleLink || rec.kind == ExternalLinkRecord::Kind::kDdeLink)) {
      continue;
    }
    // Insertion sort: stable, and the list is almost always in order already.
    std::size_t at = out.size();
    out.push_back(&rec);
    for (; at > 0 && out[at - 1]->index > rec.index; --at) {
      out[at] = out[at - 1];
    }
    out[at] = &rec;
  }
  return out;
}

bool Workbook::links_book_named(std::string_view name) const {
  return std::any_of(external_links_.begin(), external_links_.end(), [name](const ExternalLinkRecord& link) {
    return strings::case_insensitive_eq(LinkBookName(link), name);
  });
}

const ExternalLinkRecord* Workbook::find_external_link(std::string_view path, std::string_view book) const noexcept {
  const std::size_t at = FindLinkPosition(external_links_, path, book, MainRoot(*this));
  return at == external_links_.size() ? nullptr : &external_links_[at];
}

bool Workbook::extensionless_link_spelling(std::string_view qualifier, std::string* book, std::string* sheet) const {
  std::vector<const ExternalLinkRecord*> links;
  std::vector<std::string> names;
  const std::string main_root = MainRoot(*this);
  for (const ExternalLinkRecord* rec : external_links_by_index(/*skip_ole_dde=*/true)) {
    std::string name = LinkBookName(*rec);
    if (!name.empty() && LinkDisplayPath(*rec, main_root).empty() && !parser::detail::HasWorkbookExtension(name)) {
      links.push_back(rec);
      names.push_back(std::move(name));
    }
  }
  const std::size_t at = sheet_names::resolve(names, qualifier);
  if (at == sheet_names::kNotFound) {
    return false;
  }
  const std::vector<std::string>& sheets = links[at]->book.sheet_names;
  const std::size_t own = sheet_names::resolve(sheets, qualifier);
  *sheet = own != sheet_names::kNotFound ? sheets[own] : names[at];
  *book = std::move(names[at]);
  return true;
}

parser::ExternalBookIndexer Workbook::external_book_indexer() const noexcept {
  parser::ExternalBookIndexer indexer{&IndexForBook, this, &SheetPositionInLink};
  indexer.book_path = &BookPathOf;
  indexer.book_path_ctx = this;
  return indexer;
}

void Workbook::bind_external_books(const parser::AstNode& root) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  bind_external_books_unlocked(root);
}

void Workbook::bind_external_books(std::string_view formula) {
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  bind_external_books_unlocked(formula);
}

void Workbook::bind_external_books_unlocked(std::string_view formula) {
  if (!MayNameExternalBook(formula) && formula.find('!') == std::string_view::npos) {
    return;
  }
  formula = strip_formula_prefix(formula);
  Arena arena;
  // Name bodies come through here too; the name-body grammar only adds the
  // top-level union, so a cell formula parses to the same tree.
  if (const parser::AstNode* root = eval::parse_name_body(formula, arena); root != nullptr) {
    bind_external_books_unlocked(*root);
  }
}

namespace {

// True when `node`, a reference into another book qualified by `sheet`, is a book-scope name (`[book]!nm`), not a
// table of that book.
bool IsBookScopeName(const parser::AstNode& node, std::string_view sheet) {
  return node.kind() == parser::NodeKind::ExternalRef && sheet.empty() && !node.as_external_ref_name().empty() &&
         node.as_external_ref_structured().empty();
}

}  // namespace

void Workbook::bind_external_books_unlocked(const parser::AstNode& root) {
  const std::string main_root = MainRoot(*this);
  std::vector<const parser::AstNode*> pending{&root};
  while (!pending.empty()) {
    const parser::AstNode* node = pending.back();
    pending.pop_back();
    std::string_view path;
    std::string_view book;
    std::string_view sheet;
    std::string_view sheet_end;
    if (node->kind() == parser::NodeKind::ExternalRef) {
      if (parser::is_self_book_name_ref(*node)) {
        note_xti_use_unlocked(0, {}, {});
        continue;
      }
      path = node->as_external_ref_path();
      book = node->as_external_ref_book();
      sheet = node->as_external_ref_sheet();
      sheet_end = node->as_external_ref_sheet_end();
    } else if (const parser::RefErrorSite* site =
                   node->kind() == parser::NodeKind::ErrorLiteral ? node->as_ref_error_site() : nullptr;
               site != nullptr && site->form == parser::RefErrorSite::Form::kExternal) {
      path = site->path;
      book = site->book;
      sheet = site->sheet;
      sheet_end = site->sheet_end;
    } else {
      std::string_view first;
      std::string_view last;
      switch (node->kind()) {
        case parser::NodeKind::Ref:
          first = last = node->as_ref().sheet;
          break;
        case parser::NodeKind::SpillRef:
          if (node->as_spill_ref_anchor_expr() == nullptr) {
            first = last = node->as_spill_ref().sheet;
          }
          break;
        case parser::NodeKind::Ref3D:
          first = node->as_ref3d_sheet_begin();
          last = node->as_ref3d_sheet_end();
          break;
        case parser::NodeKind::NameRef:
          first = last = node->as_name_sheet();
          break;
        case parser::NodeKind::ErrorLiteral:
          if (const parser::RefErrorSite* qualified = node->as_ref_error_site();
              qualified != nullptr && qualified->form == parser::RefErrorSite::Form::kQualified) {
            first = last = qualified->sheet;
          }
          break;
        default:
          break;
      }
      if (!first.empty()) {
        note_xti_use_unlocked(0, first, last.empty() ? first : last);
      }
      // Reversed, so references bind in source order.
      const parser::ChildRange children = parser::child_range(*node);
      for (std::uint32_t i = children.size(); i > 0; --i) {
        pending.push_back(&children[i - 1]);
      }
      continue;
    }
    const std::size_t at = FindLinkPosition(external_links_, path, book, main_root);
    ExternalLinkRecord* rec = at == external_links_.size() ? nullptr : &external_links_[at];
    if (rec == nullptr) {
      std::uint32_t next = 1;
      for (const ExternalLinkRecord& existing : external_links_) {
        next = existing.index >= next ? existing.index + 1U : next;
      }
      ExternalLinkRecord created;
      created.index = next;
      created.kind = ExternalLinkRecord::Kind::kExternalBook;
      created.target_external = true;
      // A bare name with no directory or extension is a source Excel could not locate; its
      // target is percent-encoded as Excel saves it.
      created.target_path_missing = path.empty() && !parser::detail::HasWorkbookExtension(book);
      created.target = created.target_path_missing ? parser::percent_encode_target(book) : TargetForNewLink(path, book);
      // Mac Excel takes a sheet span (`'S1:S2'!nm`) as a file of that name in its current directory. Windows is an
      // estimate: the span stays a source it could not locate.
      if (created.target_path_missing && excel_profile().host == ExcelHost::kMac365 &&
          book.find(':') != std::string_view::npos && IsBookScopeName(*node, sheet)) {
        const std::optional<std::string> documents = app_current_directory(location());
        created.target_path_missing = false;
        // With no container folder, the target as measured for a book saved at the container root (an estimate).
        created.target = TargetForNewLink(documents ? *documents + "/" : std::string("Documents/"), book);
      }
      created.created = true;
      external_links_.push_back(std::move(created));
      rec = &external_links_.back();
    } else if (!path.empty() && ParseFolder(path) && LinkDisplayPath(*rec, main_root).empty()) {
      // Excel keeps one link for the book and retargets it at the absolute path; a relative one keeps its target.
      rec->target = TargetForNewLink(path, book);
      rec->target_path_missing = false;
      rec->absolute_target = rec->target;
      rec->body_stale = rec->body_stale || !rec->part_path.empty();
    }
    note_xti_use_unlocked(rec->index, sheet, sheet_end.empty() ? sheet : sheet_end);
    // A name in a book Excel could not locate lists the qualifier it was typed with as a sheet, and the name with no
    // body at book scope. A table there (`[1]!Tbl[v]`) lists neither.
    const std::string_view name =
        node->kind() == parser::NodeKind::ExternalRef ? node->as_external_ref_name() : std::string_view{};
    const bool path_link = !rec->target_path_missing && path.empty() && excel_profile().host == ExcelHost::kMac365 &&
                           book.find(':') != std::string_view::npos && !parser::detail::HasWorkbookExtension(book);
    const bool unlocated_name = (rec->target_path_missing || path_link) && IsBookScopeName(*node, sheet);
    if (unlocated_name && rec->book.find_name(name) == nullptr) {
      ExternalBookName declared;
      declared.name = std::string(name);
      declared.exists = false;
      rec->book.names.push_back(std::move(declared));
      rec->body_stale = rec->body_stale || !rec->part_path.empty();
    }
    // A path link lists the span's last sheet.
    const std::string_view listed = path_link ? book.substr(book.rfind(':') + 1U) : book;
    for (const std::string_view named : {unlocated_name ? listed : sheet, sheet_end}) {
      if (named.empty() || rec->book.sheet_index(named) != ExternalBook::kNoSheet) {
        continue;
      }
      if (rec->book.entered_from == ExternalBook::kNoSheet) {
        rec->book.entered_from = static_cast<std::uint32_t>(rec->book.sheet_names.size());
      }
      rec->book.sheet_names.emplace_back(named);
      // A loaded body no longer lists every sheet the model does.
      rec->body_stale = rec->body_stale || !rec->part_path.empty();
    }
  }
}

namespace {

bool LoadedSheetExists(const void* ctx, std::string_view typed) {
  return static_cast<const Workbook*>(ctx)->sheet_by_name(typed) != nullptr;
}

parser::LinkSpelling LoadedLinkByName(const void* ctx, std::string_view typed) {
  parser::LinkSpelling link;
  (void)static_cast<const Workbook*>(ctx)->extensionless_link_spelling(typed, &link.book, &link.sheet);
  return link;
}

// Turns the external addresses of a rule formula into the `#REF!` site of their book and sheet, as Excel reads a
// conditional format or validation that names another workbook. A site naming no link by directory and file
// is re-pointed at the one link of that file name; a `Sheet!#REF!` naming no sheet of the workbook reads as the
// `[Sheet]Sheet!#REF!` of the directory-less link of that name that lists the sheet, and never creates a link.
// External defined names, structured references and 3-D spans are left as stored.
class RuleExternalRewriter final : public parser::RefTransform {
 public:
  explicit RuleExternalRewriter(const Workbook& wb) : wb_(wb), links_(wb.external_links()), main_root_(MainRoot(wb)) {}

  std::optional<parser::Reference> apply(const parser::Reference& ref) const override { return ref; }

  const parser::AstNode* apply_external_ref(const parser::AstNode& node, Arena& arena) const override {
    if (parser::is_self_book_name_ref(node) || node.as_external_ref_sheet().empty() ||
        !node.as_external_ref_sheet_end().empty() || !node.as_external_ref_name().empty() ||
        !node.as_external_ref_structured().empty()) {
      return &node;
    }
    return ExternalSite(node, /*is_site=*/false, node.as_external_ref_path(), node.as_external_ref_book(),
                        node.as_external_ref_sheet(), {}, arena);
  }

  const parser::AstNode* apply_ref_error_site(const parser::AstNode& node, const parser::RefErrorSite& site,
                                              Arena& arena) const override {
    if (site.form == parser::RefErrorSite::Form::kExternal) {
      return ExternalSite(node, /*is_site=*/true, site.path, site.book, site.sheet, site.sheet_end, arena);
    }
    if (wb_.sheet_by_name(site.sheet) != nullptr) {
      return &node;
    }
    for (const ExternalLinkRecord& rec : links_) {
      if (!IsBookLink(rec) || !LinkDisplayPath(rec, main_root_).empty()) {
        continue;
      }
      const std::string name = LinkBookName(rec);
      const std::uint32_t at = rec.book.sheet_index(site.sheet);
      if (!name.empty() && sheet_names::equal(name, site.sheet) && at != ExternalBook::kNoSheet) {
        return parser::make_external_ref_error(arena, {}, name, rec.book.sheet_names[at], {});
      }
    }
    return &node;
  }

 private:
  const parser::AstNode* ExternalSite(const parser::AstNode& node, bool is_site, std::string_view path,
                                      std::string_view book, std::string_view sheet, std::string_view sheet_end,
                                      Arena& arena) const {
    std::string pointed_path;
    std::string pointed_book;
    bool repointed = false;
    if (!path.empty() && FindLinkPosition(links_, path, book, main_root_) == links_.size()) {
      const ExternalLinkRecord* only = nullptr;
      std::size_t same_name = 0;
      for (const ExternalLinkRecord& rec : links_) {
        if (IsBookLink(rec) && strings::case_insensitive_eq(LinkBookName(rec), book)) {
          only = &rec;
          ++same_name;
        }
      }
      if (same_name == 1U) {
        pointed_path = LinkDisplayPath(*only, main_root_);
        pointed_book = LinkBookName(*only);
        path = pointed_path;
        book = pointed_book;
        repointed = true;
      }
    }
    if (is_site && !repointed) {
      return &node;
    }
    return parser::make_external_ref_error(arena, path, book, sheet, sheet_end);
  }

  const Workbook& wb_;
  const std::vector<ExternalLinkRecord>& links_;
  std::string main_root_;
};

}  // namespace

std::string Workbook::ingest_stored_formula(std::string_view stored, FormulaSource source,
                                            UnknownQualifierBinding binding, ExcelHost host) {
  // The reader's host-free passes left a call some host lacks as stored for the host the file loads under.
  std::string text =
      source == FormulaSource::kEntered
          ? normalize_formula_text(io::spell_loaded_host_calls(stored, host), source, io::loaded_prefix_filter(host))
          : normalize_formula_text(std::string(stored), source);
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (text.find('[') != std::string::npos) {
    // A link whose rels named no target is the book its index spells.
    for (ExternalLinkRecord& rec : external_links_) {
      if (IsBookLink(rec) && rec.target.empty() && rec.absolute_target.empty() && rec.relative_target.empty()) {
        rec.target = std::to_string(rec.index);
      }
    }
    text = parser::spell_external_books(text, parser::ExternalBookResolver{&ResolveLinkIndex, this});
    // A span into a link reads in the link's sheet-list order, as Excel shows it while the source is closed.
    text = parser::order_sheet_spans(text, parser::SheetOrder{&LinkedSheetPosition, this});
  }
  if (binding != UnknownQualifierBinding::kKeep && text.find('!') != std::string::npos) {
    text =
        parser::bind_unknown_qualifiers(text, parser::UnknownQualifiers{&LoadedSheetExists, &LoadedLinkByName, this});
  }
  if (binding == UnknownQualifierBinding::kRule && text.find('!') != std::string::npos) {
    const parser::FormulaRewriteResult rewritten = parser::rewrite_formula(text, RuleExternalRewriter(*this));
    if (rewritten.changed && !rewritten.error) {
      text = rewritten.text;
    }
  }
  if (MayNameExternalBook(text)) {
    bind_external_books_unlocked(std::string_view(text));
  }
  return text;
}

std::string Workbook::ingest_stored_table_formula(std::string_view stored, FormulaSource source, ExcelHost host) {
  std::string with_eq("=");
  with_eq.append(stored);
  return std::string(
      strip_formula_prefix(ingest_stored_formula(with_eq, source, UnknownQualifierBinding::kBind, host)));
}

namespace {

std::string XtiKey(std::uint32_t book, std::string_view first, std::string_view last) {
  std::string key = std::to_string(book);
  key += '\x1F';
  key += first;
  key += '\x1F';
  key += last;
  return key;
}

}  // namespace

const std::vector<XlsbExternSheetEntry>& Workbook::xti_order() const noexcept {
  return xti_order_;
}

void Workbook::set_xti_order(std::vector<XlsbExternSheetEntry> order) {
  xti_order_.clear();
  xti_order_index_.clear();
  for (XlsbExternSheetEntry& entry : order) {
    if (xti_order_index_.insert(XtiKey(entry.external_book, entry.first, entry.last)).second) {
      xti_order_.push_back(std::move(entry));
    }
  }
}

void Workbook::note_xti_use_unlocked(std::uint32_t book, std::string_view first, std::string_view last) {
  if (!xti_order_index_.insert(XtiKey(book, first, last)).second) {
    return;
  }
  XlsbExternSheetEntry entry;
  entry.first = std::string(first);
  entry.last = std::string(last);
  entry.external_book = book;
  xti_order_.push_back(std::move(entry));
}

namespace {

/// Where a formula is entered, for the bare-table-name predicate: the
/// defined names visible there are workbook-scope ones and `sheet`'s locals.
struct EnteredNameScope {
  const Workbook* workbook;
  std::int32_t sheet;  ///< -1 for workbook scope only.
};

bool IsBareTableName(const void* ctx, std::string_view name) {
  const EnteredNameScope& scope = *static_cast<const EnteredNameScope*>(ctx);
  if (!scope.workbook->is_table_name(name)) {
    return false;
  }
  // A defined name visible here takes the spelling: the sheet's locals first, then workbook scope.
  return scope.workbook->defined_name_table().index().resolve_local_then_book(name, scope.sheet) ==
         DefinedNameIndex::kNotFound;
}

// The bare-table-name predicate for `scope`; none in a book without tables, where no name is a table, so text
// without a `[` binds unparsed.
parser::BareTableNamePredicate bare_table_predicate(const EnteredNameScope& scope) {
  return scope.workbook->tables().empty() ? parser::BareTableNamePredicate{}
                                          : parser::BareTableNamePredicate{&IsBareTableName, &scope};
}

}  // namespace

std::string Workbook::bind_entered_structured_refs(std::string_view text, std::size_t sheet, std::uint32_t row,
                                                   std::uint32_t col) const {
  const std::optional<std::size_t> own = table_containing(sheet, row, col);
  const std::string_view own_table = own ? std::string_view(tables_[*own].display_name) : std::string_view();
  const EnteredNameScope scope{this, static_cast<std::int32_t>(sheet)};
  return parser::bind_structured_refs(text, own_table, bare_table_predicate(scope));
}

void Workbook::ingest_entered_formula(std::string& formula) {
  formula = normalize_formula_text(std::move(formula), FormulaSource::kEntered);
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  const EnteredNameScope scope{this, -1};
  formula = parser::bind_structured_refs(formula, {}, bare_table_predicate(scope));
  if (!file_name().empty()) {
    formula = parser::bind_self_book_names(formula, file_name());
  }
  bind_external_books_unlocked(std::string_view(formula));
}

namespace {

// Excel's limit on a file name.
// @limit: excel
constexpr std::size_t kMaxFileNameBytes = 218;
// The engine's bound on `directory/file_name`, not a platform limit.
// @limit: engine
constexpr std::size_t kMaxLocationPathBytes = 1024;

Expected<void, Error> CheckFileName(std::string_view name, bool linked_book) {
  const auto refuse = [name](const char* reason) {
    return make_error(FormulonErrorCode::kInvalidArgument, std::string(reason),
                      "file_name=\"" + std::string(name) + "\"");
  };
  if (name.empty()) {
    return refuse("file_name is empty");
  }
  if (!parser::detail::HasWorkbookExtension(name)) {
    return refuse("file_name has no workbook extension");
  }
  if (name.find_first_of(std::string_view("[]:/\\?*\0", 8)) != std::string_view::npos) {
    return refuse("file_name holds a forbidden character");
  }
  if (!sheet_names::valid_utf8(name)) {
    return refuse("file_name is not valid UTF-8");
  }
  if (name.size() > kMaxFileNameBytes) {
    return refuse("file_name is longer than 218 bytes");
  }
  if (linked_book) {
    return refuse("file_name is the book of an external link");
  }
  return Expected<void, Error>::Ok();
}

// `dir` in the canonical form `WorkbookLocation` documents: `/a/b`, `C:/a`
// or `//server/share/a`, with no trailing separator except at a root.
Expected<std::string, Error> CanonicalDirectory(std::string_view dir) {
  const auto refuse = [dir](const char* reason) {
    return make_error(FormulonErrorCode::kInvalidArgument, std::string(reason),
                      "directory=\"" + std::string(dir) + "\"");
  };
  if (dir.empty()) {
    return refuse("directory is empty");
  }
  if (dir.find_first_of(std::string_view("[]\0", 3)) != std::string_view::npos) {
    return refuse("directory holds a forbidden character");
  }
  if (!sheet_names::valid_utf8(dir)) {
    return refuse("directory is not valid UTF-8");
  }
  std::string out;
  std::string_view rest;
  bool unc = false;
  if (dir.size() >= 2 && ((dir[0] == '/' && dir[1] == '/') || (dir[0] == '\\' && dir[1] == '\\'))) {
    unc = true;
    out = "/";
    rest = dir.substr(2);
  } else if (dir.size() >= 2 && strings::is_ascii_alpha(dir[0]) && dir[1] == ':') {
    if (dir.size() == 2 || !IsPathSeparator(dir[2])) {
      return refuse("directory names a drive without a root");
    }
    out.push_back(strings::ascii_to_upper(dir[0]));
    out.push_back(':');
    rest = dir.substr(3);
  } else if (dir[0] == '/') {
    rest = dir.substr(1);
  } else {
    return refuse("directory is not absolute");
  }
  // A backslash is a literal character in a POSIX directory.
  const bool posix = !unc && out.empty();
  const auto is_separator = [posix](char c) { return c == '/' || (!posix && c == '\\'); };
  if (!rest.empty() && is_separator(rest.back())) {
    rest.remove_suffix(1);
  }
  std::size_t segments = 0;
  std::size_t start = 0;
  for (std::size_t i = 0; !rest.empty() && i <= rest.size(); ++i) {
    if (i != rest.size() && !is_separator(rest[i])) {
      continue;
    }
    const std::string_view segment = rest.substr(start, i - start);
    if (segment.empty()) {
      return refuse("directory has an empty segment");
    }
    if (segment == "." || segment == "..") {
      return refuse("directory has a . or .. segment");
    }
    out.push_back('/');
    out.append(segment);
    ++segments;
    start = i + 1;
  }
  if (unc && segments < 2) {
    return refuse("directory is a UNC path with no share");
  }
  if (segments == 0) {
    out.push_back('/');
  }
  return out;
}

}  // namespace

const std::string& Workbook::file_name() const noexcept {
  static const std::string kUnset;
  return location_ ? location_->file_name : kUnset;
}

Expected<void, Error> Workbook::set_location(std::optional<WorkbookLocation> new_location) {
  if (new_location && new_location->directory) {
    ASSIGN_OR_RETURN(std::string directory, CanonicalDirectory(*new_location->directory));
    const std::size_t path_bytes = directory.size() + 1 + new_location->file_name.size();
    if (path_bytes > kMaxLocationPathBytes) {
      return make_error(FormulonErrorCode::kSecurityResourceLimit, "directory and file_name together exceed 1024 bytes",
                        limit_context("location_path", path_bytes, kMaxLocationPathBytes));
    }
    new_location->directory = std::move(directory);
  }
  std::lock_guard<std::mutex> guard(engine_->mutex_for_compound_mutation());
  if (new_location) {
    RETURN_IF_ERROR(CheckFileName(new_location->file_name, links_book_named(new_location->file_name)));
  }
  const bool had_directory = location_ && location_->directory;
  location_ = std::move(new_location);
  if (!had_directory && location_ && location_->directory) {
    // A relative local target anchors on the first folder the book gets.
    for (Sheet& sheet : sheets_) {
      for (Hyperlink& link : sheet.mutable_hyperlinks()) {
        if (std::optional<std::string> resolved = resolve_relative_target(link.target, *location_->directory)) {
          link.target = std::move(*resolved);
        }
      }
    }
  }
  return Expected<void, Error>::Ok();
}

namespace {

// The folder the formula bar resolves a relative link target against: the loaded `absPath`, else the folder the book
// was opened from; empty when neither is known. Unlike `RuleFolder`, `absPath` wins when the two differ.
std::string DisplayFolder(const Workbook& wb) {
  if (const std::string_view loaded = StripTrailingSeparators(wb.loaded_abs_path()); !loaded.empty()) {
    return std::string(loaded);
  }
  if (wb.location() && wb.location()->directory) {
    return std::string(StripTrailingSeparators(*wb.location()->directory));
  }
  return {};
}

// The directory of `relative` (a link target) resolved onto the POSIX `folder`, `.` and `..` applied, with its
// trailing `/`; empty for another kind of folder or a path climbing above the root.
std::string ResolvedDirectory(std::string_view folder, std::string_view relative) {
  std::optional<LocalPath> path = local_path::parse_plain_path(folder);
  if (!path || path->kind != RootKind::kPosix) {
    return {};
  }
  std::vector<std::string> steps;
  local_path::split_segments(relative, /*backslash=*/true, steps);
  if (steps.empty()) {
    return {};
  }
  steps.pop_back();
  for (std::string& step : steps) {
    if (step == "..") {
      if (path->segments.empty()) {
        return {};
      }
      path->segments.pop_back();
    } else if (step != ".") {
      path->segments.push_back(std::move(step));
    }
  }
  std::string out = "/";
  for (const std::string& segment : path->segments) {
    out += segment;
    out.push_back('/');
  }
  return out;
}

// The formula bar's display of one external qualifier (see `Workbook::spell_book_qualifiers`).
bool DisplayBookQualifier(const void* ctx, std::string_view path, std::string_view book, std::string_view sheet,
                          parser::BookQualifierDisplay* out) {
  const auto& wb = *static_cast<const Workbook*>(ctx);
  if (path.empty() && (sheet.empty() || sheet_names::equal(sheet, book))) {
    for (const ExternalLinkRecord& rec : wb.external_links()) {
      if (rec.target_path_missing && IsBookLink(rec) && rec.book.sheet_names.size() == 1U &&
          sheet_names::equal(rec.book.sheet_names[0], book) && LinkBookName(rec) == book) {
        out->unbracketed = true;
        return true;
      }
    }
  }
  // Mac Excel shows the folder of a sheet qualifier and of a book-scope name; a local sheet's name stays local.
  if (wb.excel_profile().host != ExcelHost::kMac365 || (sheet.empty() && wb.sheet_by_name(book) != nullptr)) {
    return false;
  }
  if (local_path::is_drive_path(path)) {
    out->path = std::string(path);
    for (char& c : out->path) {
      c = c == '\\' ? '/' : c;
    }
    return out->path != path;
  }
  const std::string main_root = MainRoot(wb);
  if (!path.empty()) {
    for (const ExternalLinkRecord& rec : wb.external_links()) {
      if (IsBookLink(rec) && LinkBookName(rec) == book && LinkDisplayPath(rec, main_root) == path) {
        out->path = LinkDisplayPath(rec, main_root, parser::LinkPathDisplay::kMac);
        return out->path != path;
      }
    }
    return false;
  }
  const std::string folder = DisplayFolder(wb);
  if (folder.empty()) {
    return false;
  }
  for (const ExternalLinkRecord& rec : wb.external_links()) {
    if (rec.target_path_missing || !IsBookLink(rec) || LinkBookName(rec) != book ||
        !LinkDisplayPath(rec, main_root).empty()) {
      continue;
    }
    const std::string target = parser::percent_decode(rec.target);
    if (target.empty() || target.find(':') != std::string::npos || local_path::parse_plain_path(target)) {
      continue;
    }
    out->path = ResolvedDirectory(folder, target);
    return !out->path.empty();
  }
  return false;
}

}  // namespace

std::string Workbook::spell_book_qualifiers(std::string_view text) const {
  std::string shown = parser::display_external_books(parser::spell_self_book_names(text, file_name()),
                                                     parser::BookQualifierRule{DisplayBookQualifier, this});
  if (shown.find(":'") != std::string::npos) {
    shown = parser::display_split_spans(shown, parser::SheetOrder{&LocalSheetPosition, this});
  }
  return shown;
}

bool Workbook::spells_book_qualifiers(std::string_view text) const noexcept {
  return (!file_name().empty() && text.find("[0]!") != std::string_view::npos) ||
         (!external_links().empty() && text.find('!') != std::string_view::npos) ||
         text.find(":'") != std::string_view::npos;
}

std::string Workbook::bind_self_book_names(std::string_view text) const {
  return parser::bind_self_book_names(text, file_name());
}

}  // namespace formulon
