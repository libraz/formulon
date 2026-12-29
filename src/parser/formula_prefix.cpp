//
// Respelling of the `SINGLE` / `ANCHORARRAY` storage calls as the `@x` / `x#`
// operators, and the cell-shaped name prefixes; the contracts are declared in
// `parser/formula_prefix.h`.

#include "parser/formula_prefix.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <vector>

#include "parser/ast.h"
#include "parser/parser.h"
#include "parser/reference.h"
#include "parser/tokenizer.h"
#include "sheet_name.h"
#include "utils/arena.h"
#include "utils/formula_text.h"
#include "utils/index_sort.h"
#include "utils/strings.h"
#include "utils/text_ops.h"

namespace formulon {
namespace parser {

namespace {

bool IsOperatorCall(const AstNode& node, std::string_view name) {
  return node.kind() == NodeKind::Call && node.as_call_arity() == 1U &&
         strings::case_insensitive_eq(node.as_call_name(), name);
}

bool IsStorageOperatorCall(const AstNode& node) {
  return IsOperatorCall(node, kSingleFn) || IsOperatorCall(node, kAnchorArrayFn) ||
         trim_ref_call_mode(node) != TrimRefMode::None;
}

bool HasStorageOperatorCall(const AstNode& node) {
  if (IsStorageOperatorCall(node)) {
    return true;
  }
  if (node.kind() == NodeKind::ArrayLiteral) {
    return false;
  }
  return any_child_node(node, [](const AstNode& child) { return HasStorageOperatorCall(child); });
}

/// Rewrites `node`'s source text, copying every part without an operator call
/// verbatim so spacing and spelling survive.
class OperatorRespeller {
 public:
  explicit OperatorRespeller(std::string_view src) : src_(src) {}

  std::string text(const AstNode& node, bool tight_parent) const {
    const TextRange r = node.range();
    if (!HasStorageOperatorCall(node)) {
      return std::string(slice(r.start, r.end));
    }
    if (IsStorageOperatorCall(node)) {
      if (node.paren_depth() == 0U) {
        return operator_text(node, r, tight_parent);
      }
      // Grouping parentheses around the call stay as written: `D3:(F1#)` is no `D3:F1#`.
      std::uint32_t open = r.start;
      std::uint32_t close = r.end;
      for (std::uint16_t d = 0; d < node.paren_depth() && open < close; ++d) {
        while (open < close && slice(open, open + 1U) != "(") {
          ++open;
        }
        ++open;
        while (close > open && slice(close - 1U, close) != ")") {
          --close;
        }
        --close;
      }
      return std::string(slice(r.start, open)) + operator_text(node, TextRange{open, close}, false) +
             std::string(slice(close, r.end));
    }
    const ChildRange children = child_range(node);
    const auto by_start = [&](std::uint32_t lhs, std::uint32_t rhs) {
      return children[lhs].range().start < children[rhs].range().start;
    };
    std::vector<std::uint32_t> order;
    sorted_index_order(order, children.size(), make_index_less(by_start));
    const bool tight = node.kind() == NodeKind::RangeOp || node.kind() == NodeKind::IntersectOp ||
                       node.kind() == NodeKind::SpillRef ||
                       (node.kind() == NodeKind::UnaryOp && node.as_unary_op() == UnaryOp::Percent);
    std::string out;
    std::uint32_t at = r.start;
    for (const std::uint32_t index : order) {
      const AstNode& child = children[index];
      if (!HasStorageOperatorCall(child)) {
        continue;
      }
      out.append(slice(at, child.range().start));
      out.append(text(child, tight));
      at = child.range().end;
    }
    out.append(slice(at, r.end));
    return out;
  }

  /// A storage operator call spelled as its operator; `r` is the call's text inside any grouping parentheses.
  std::string operator_text(const AstNode& node, TextRange r, bool tight_parent) const {
    const AstNode& arg = node.as_call_arg(0);
    if (const TrimRefMode mode = trim_ref_call_mode(node); mode != TrimRefMode::None) {
      return trim_ref(node, r, arg, mode);
    }
    if (IsOperatorCall(node, kSingleFn)) {
      // `@` binds looser than `:`, ` ` and `%`, tighter than every infix operator.
      const bool wrap_arg = arg.kind() == NodeKind::BinaryOp ||
                            (arg.kind() == NodeKind::UnaryOp && arg.as_unary_op() == UnaryOp::Percent);
      const std::string at = "@" + parenthesised(arg, wrap_arg);
      return tight_parent ? "(" + at + ")" : at;
    }
    // An anchor `#` cannot follow keeps the call spelling, which parses.
    if (!is_spill_anchor(arg)) {
      return std::string(slice(r.start, arg.range().start)) + text(arg, false) +
             std::string(slice(arg.range().end, r.end));
    }
    // A trim range whose right corner would take the `#` keeps it off with parentheses.
    if (trim_ref_call_mode(arg) != TrimRefMode::None && !trim_area_spill_reads_back(arg)) {
      return "(" + text(arg, false) + ")#";
    }
    return text(arg, false) + "#";
  }

  /// The source text between two token offsets, which count UTF-16 code
  /// units while `src_` is UTF-8.
  std::string_view slice(std::uint32_t start, std::uint32_t end) const {
    const std::size_t from = utf16_to_byte_offset(src_, start);
    return src_.substr(from, utf16_to_byte_offset(src_, end) - from);
  }

 private:
  // `_TRO_TRAILING(A1:A10)` is `A1:.A10`; the range's own `:` takes the
  // operator. An argument that is no range keeps the call spelling.
  std::string trim_ref(const AstNode& call, TextRange r, const AstNode& arg, TrimRefMode mode) const {
    if (!trim_ref_operator_form(call)) {
      return std::string(slice(r.start, r.end));
    }
    if (arg.kind() == NodeKind::ExternalRef) {
      // The area's `:` follows the last `!`; a workbook path may hold a `:` of its own.
      const std::string ref(slice(arg.range().start, arg.range().end));
      const std::size_t bang = ref.rfind('!');
      if (const std::size_t colon = bang == std::string::npos ? bang : ref.find(':', bang);
          colon != std::string::npos) {
        return ref.substr(0, colon) + trim_ref_operator(mode) + ref.substr(colon + 1);
      }
    }
    if (arg.paren_depth() == 0U && arg.kind() == NodeKind::RangeOp) {
      // The chain's last `:` takes the operator.
      const std::uint32_t n = arg.as_range_arity();
      std::string out;
      for (std::uint32_t i = 0; i < n; ++i) {
        if (i > 0U) {
          out.append(i + 1U == n ? std::string_view(trim_ref_operator(mode)) : std::string_view(":"));
        }
        out.append(text(arg.as_range_operand(i), true));
      }
      return out;
    }
    if (arg.paren_depth() == 0U && arg.kind() == NodeKind::Ref) {
      const std::string ref(slice(arg.range().start, arg.range().end));
      if (const std::size_t colon = ref.rfind(':'); colon != std::string::npos) {
        return ref.substr(0, colon) + trim_ref_operator(mode) + ref.substr(colon + 1);
      }
    }
    return std::string(slice(r.start, r.end));
  }

  std::string parenthesised(const AstNode& node, bool wrap) const {
    std::string inner = text(node, false);
    return wrap && node.paren_depth() == 0U ? "(" + inner + ")" : inner;
  }

  std::string_view src_;
};

// Copies one structured-reference escape, quoted run or bracket, tracking
// `bracket_depth`; false when `formula[i]` starts none of them.
bool CopyOpaqueRun(std::string_view formula, std::size_t& i, std::size_t& bracket_depth, std::string& out) {
  if (copy_quoted_or_escaped(formula, bracket_depth > 0U, i, out)) {
    return true;
  }
  const char c = formula[i];
  if (c == '[') {
    ++bracket_depth;
  } else if (c == ']' && bracket_depth > 0U) {
    --bracket_depth;
  } else {
    return false;
  }
  out.push_back(c);
  ++i;
  return true;
}

}  // namespace

std::string spell_storage_operators(std::string_view formula) {
  const std::string_view body = strip_formula_prefix(formula);
  const std::size_t body_at = formula_prefix_len(formula);
  if (!strings::case_insensitive_contains(body, "SINGLE(") &&
      !strings::case_insensitive_contains(body, "ANCHORARRAY(") && !strings::case_insensitive_contains(body, "_TRO_")) {
    return std::string(formula);
  }
  Arena arena;
  const AstNode* root = parse_strict(body, arena);
  if (root == nullptr || !HasStorageOperatorCall(*root)) {
    return std::string(formula);
  }
  const OperatorRespeller respeller(body);
  const TextRange r = root->range();
  const std::string_view whole = respeller.slice(0, r.end);
  const std::string_view lead = respeller.slice(0, r.start);
  return std::string(formula.substr(0, body_at + lead.size())) + respeller.text(*root, false) +
         std::string(body.substr(whole.size()));
}

// Strings, quoted sheet names, error literals and bracketed structured-reference
// parts are other token kinds or skipped by depth.
bool spells_bound_name_bare(std::string_view formula, bool (*builtin_call)(std::string_view)) {
  if (!strings::case_insensitive_contains(formula, kParamPrefix) &&
      !strings::case_insensitive_contains(formula, kOptionalParamPrefix)) {
    return false;
  }
  TokenizerOptions opts;
  opts.max_formula_length_utf16 = UINT32_MAX;
  Tokenizer tokenizer(formula, opts);
  std::vector<std::string_view> params;
  std::vector<std::string_view> bare;
  std::uint32_t bracket_depth = 0;
  const std::vector<Token>& tokens = tokenizer.tokens();
  for (std::size_t i = 0; i < tokens.size(); ++i) {
    const Token& tok = tokens[i];
    if (tok.kind == TokenKind::LBracket) {
      ++bracket_depth;
      continue;
    }
    if (tok.kind == TokenKind::RBracket && bracket_depth > 0U) {
      --bracket_depth;
      continue;
    }
    if (tok.kind != TokenKind::Ident) {
      continue;
    }
    std::string_view lexeme = tok.lexeme;
    bool prefixed = false;
    for (const std::string_view prefix : {kParamPrefix, kOptionalParamPrefix}) {
      if (lexeme.size() > prefix.size() && strings::case_insensitive_starts_with(lexeme, prefix)) {
        params.push_back(lexeme.substr(prefix.size()));
        prefixed = true;
        break;
      }
    }
    // An optional declaration `[b]` is never in stored text; a bracketed run is a structured reference.
    const bool builtin_callee = builtin_call != nullptr && i + 1U < tokens.size() &&
                                tokens[i + 1U].kind == TokenKind::LParen && builtin_call(lexeme);
    if (!prefixed && bracket_depth == 0U && lexeme.front() != '_' && !builtin_callee) {
      bare.push_back(lexeme);
    }
  }
  for (const std::string_view name : bare) {
    for (const std::string_view param : params) {
      if (same_param_name(name, param)) {
        return true;
      }
    }
  }
  return false;
}

std::string_view cell_shaped_name_prefix(std::string_view name) noexcept {
  static constexpr std::array<std::string_view, 2> kPrefixes = {kParamPrefix, kNamePrefix};
  for (const std::string_view prefix : kPrefixes) {
    if (name.size() > prefix.size() && strings::case_insensitive_starts_with(name, prefix) &&
        is_a1_cell_shaped(name.substr(prefix.size()))) {
      return prefix;
    }
  }
  return {};
}

std::string_view cell_shaped_name_bare(std::string_view name) noexcept {
  return name.substr(cell_shaped_name_prefix(name).size());
}

std::string_view param_name_unprefixed(std::string_view name) noexcept {
  return name.size() > kParamPrefix.size() && strings::case_insensitive_starts_with(name, kParamPrefix)
             ? name.substr(kParamPrefix.size())
             : name;
}

bool same_param_name(std::string_view a, std::string_view b) noexcept {
  return sheet_names::write_collides(a, b);
}

std::string_view display_name_bare(std::string_view name) noexcept {
  return cell_shaped_name_bare(param_name_unprefixed(name));
}

std::string strip_storage_prefixes(std::string_view formula, bool (*known)(std::string_view),
                                   bool (*builtin_call)(std::string_view)) {
  // Longest first so `_xlfn._xlws.` is consumed as a unit before `_xlfn.`.
  static constexpr std::array<std::string_view, 5> kPrefixes = {kFnWsPrefix, kFnPrefix, kWsPrefix, kParamPrefix,
                                                                kEtaPrefix};
  // A formula that also spells a bound name bare keeps every `_xlpm.`, so the
  // parse still tells the two apart.
  const bool keep_params = spells_bound_name_bare(formula, builtin_call);
  std::string out;
  out.reserve(formula.size());
  std::size_t bracket_depth = 0;
  for (std::size_t i = 0; i < formula.size();) {
    if (CopyOpaqueRun(formula, i, bracket_depth, out)) {
      continue;
    }
    const char c = formula[i];
    if (c == '_') {
      const bool at_boundary = out.empty() || !formula_prefix_is_ident_byte(out.back());
      // A prefix with no name after it is an ordinary identifier, not a storage prefix.
      if (at_boundary && strings::case_insensitive_starts_with(formula.substr(i), kOptionalParamPrefix) &&
          ident_run_end(formula, i + kOptionalParamPrefix.size()) > i + kOptionalParamPrefix.size()) {
        const std::size_t end = ident_run_end(formula, i + kOptionalParamPrefix.size());
        const std::string_view name =
            formula.substr(i + kOptionalParamPrefix.size(), end - i - kOptionalParamPrefix.size());
        out.push_back('[');
        if (keep_params || is_a1_cell_shaped(name)) {
          out.append(kParamPrefix);
        }
        out.append(name);
        out.push_back(']');
        i = end;
        continue;
      }
      if (at_boundary) {
        bool matched = false;
        for (const std::string_view prefix : kPrefixes) {
          if (strings::case_insensitive_starts_with(formula.substr(i), prefix)) {
            const std::size_t end = ident_run_end(formula, i + prefix.size());
            const std::string_view name = formula.substr(i + prefix.size(), end - i - prefix.size());
            if (name.empty()) {
              break;
            }
            if (prefix == kParamPrefix && (keep_params || is_a1_cell_shaped(name))) {
              break;
            }
            if (prefix != kParamPrefix && prefix != kEtaPrefix && known != nullptr && !known(name)) {
              break;
            }
            i += prefix.size();
            matched = true;
            break;
          }
        }
        if (matched) {
          continue;
        }
      }
    }
    out.push_back(c);
    ++i;
  }
  return out;
}

std::string spell_names_for_display(std::string_view formula) {
  std::string out;
  out.reserve(formula.size());
  std::size_t bracket_depth = 0;
  // Depth of an optional-parameter declaration `[_xlpm.b]`: a `[` opened after `(` or `,`.
  std::size_t declaration_depth = 0;
  for (std::size_t i = 0; i < formula.size();) {
    if (formula[i] == '[' && bracket_depth == 0U && !out.empty() && (out.back() == '(' || out.back() == ',')) {
      declaration_depth = 1U;
    } else if (formula[i] == ']' && bracket_depth == 1U) {
      declaration_depth = 0U;
    }
    if (CopyOpaqueRun(formula, i, bracket_depth, out)) {
      continue;
    }
    const char c = formula[i];
    if (c == '_' && (out.empty() || !formula_prefix_is_ident_byte(out.back()))) {
      const std::size_t end = ident_run_end(formula, i);
      const std::string_view run = formula.substr(i, end - i);
      if (end < formula.size() && formula[end] == '(' && run.size() > kUdfPrefix.size() &&
          strings::case_insensitive_starts_with(run, kUdfPrefix)) {
        out.append(run.substr(kUdfPrefix.size()));
        i = end;
        continue;
      }
      const std::string_view prefix = cell_shaped_name_prefix(run);
      if (!prefix.empty()) {
        const std::string_view bare = run.substr(prefix.size());
        if (prefix == kNamePrefix) {
          out.push_back('\'');
          out.append(bare);
          out.push_back('\'');
        } else {
          out.append(bare);
        }
        i = end;
        continue;
      }
      if ((bracket_depth == 0U || bracket_depth == declaration_depth) && run.size() > kParamPrefix.size() &&
          strings::case_insensitive_starts_with(run, kParamPrefix)) {
        out.append(run.substr(kParamPrefix.size()));
        i = end;
        continue;
      }
      if (bracket_depth == 0U && run.size() > kNamePrefix.size() &&
          strings::case_insensitive_starts_with(run, kNamePrefix)) {
        out.append(run.substr(kNamePrefix.size()));
        i = end;
        continue;
      }
    }
    out.push_back(c);
    ++i;
  }
  return out;
}

std::string spell_bare_calls_as_udf(std::string_view formula, bool (*reads_as_udf)(std::string_view)) {
  std::string out;
  out.reserve(formula.size());
  std::size_t bracket_depth = 0;
  for (std::size_t i = 0; i < formula.size();) {
    if (CopyOpaqueRun(formula, i, bracket_depth, out)) {
      continue;
    }
    const char c = formula[i];
    if (bracket_depth == 0U && formula_prefix_is_ident_byte(c) &&
        (out.empty() || (!formula_prefix_is_ident_byte(out.back()) && out.back() != '!'))) {
      const std::size_t end = ident_run_end(formula, i);
      const std::string_view run = formula.substr(i, end - i);
      if (end < formula.size() && formula[end] == '(' && run.front() != '_' && reads_as_udf(run)) {
        out.append(kUdfPrefix);
        out.append(strings::to_ascii_upper(run));
      } else {
        out.append(run);
      }
      i = end;
      continue;
    }
    out.push_back(c);
    ++i;
  }
  return out;
}

std::string spell_udf_callees_as_builtin(std::string stored, bool (*is_builtin)(std::string_view)) {
  if (!strings::case_insensitive_contains(stored, kUdfPrefix)) {
    return stored;
  }
  const std::string_view formula = stored;
  std::string out;
  out.reserve(formula.size());
  std::size_t bracket_depth = 0;
  for (std::size_t i = 0; i < formula.size();) {
    if (CopyOpaqueRun(formula, i, bracket_depth, out)) {
      continue;
    }
    if (bracket_depth == 0U && formula[i] == '_' && !out.empty() && out.back() == '(') {
      const std::size_t end = ident_run_end(formula, i);
      const std::string_view run = formula.substr(i, end - i);
      // Grouping parentheses before the name, the outer ones possibly wrapping the whole call; one after an
      // identifier opens a call's arguments instead.
      std::size_t open = out.size();
      while (open > 0U && out[open - 1U] == '(') {
        --open;
      }
      const std::size_t grouping =
          out.size() - open - (open > 0U && formula_prefix_is_ident_byte(out[open - 1U]) ? 1U : 0U);
      std::size_t close = end;
      while (close < formula.size() && formula[close] == ')') {
        ++close;
      }
      if (close > end && close - end <= grouping && close < formula.size() && formula[close] == '(' &&
          run.size() > kUdfPrefix.size() && strings::case_insensitive_starts_with(run, kUdfPrefix) &&
          is_builtin(run.substr(kUdfPrefix.size()))) {
        out.append(run.substr(kUdfPrefix.size()));
        i = end;
        continue;
      }
    }
    out.push_back(formula[i]);
    ++i;
  }
  return out;
}

}  // namespace parser
}  // namespace formulon
