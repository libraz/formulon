//
// The parsed tree a formula cell keeps beside its stored text, so evaluation
// reads it instead of parsing the text again. A tree is a pure function of the
// text bytes, so a cell that keeps none (the workbook's tree budget was spent,
// or a write replaced the text alone) evaluates exactly as one that does.
// `Sheet::set_cell_formula` and `Sheet::set_cell_formula_text` are the only
// writers of a stored formula's text, and each takes the tree of the new text
// or none; dropping a formula clears both and a cell copy keeps no tree.
// Writers rely on this (`io::formula_root_for_save`).
//
// Every live tree's arena bytes count against a ledger shared with the owning
// workbook. The ledger is reference-counted because trees move with their
// sheets when a `Workbook` is moved, and a tree must still reach it then.

#ifndef FORMULON_FORMULA_TREE_H_
#define FORMULON_FORMULA_TREE_H_

#include <atomic>
#include <cstddef>
#include <memory>

#include "utils/arena.h"

namespace formulon {

namespace parser {
class AstNode;
}  // namespace parser

/// An immutable parsed formula: the arena holding its nodes and their root.
class FormulaTree {
 public:
  /// Running total of the arena bytes of every live tree of one workbook.
  using Ledger = std::shared_ptr<std::atomic<std::size_t>>;

  /// Takes `arena` and its `root` as a kept tree charged to `ledger`, or
  /// returns null when `root` or `ledger` is null or the tree would carry the
  /// ledger past `budget`.
  static std::unique_ptr<FormulaTree> keep(Arena&& arena, const parser::AstNode* root, const Ledger& ledger,
                                           std::size_t budget) {
    if (root == nullptr || ledger == nullptr) {
      return nullptr;
    }
    const std::size_t bytes = arena.bytes_allocated();
    const std::size_t prior = ledger->fetch_add(bytes, std::memory_order_relaxed);
    if (prior > budget || bytes > budget - prior) {
      ledger->fetch_sub(bytes, std::memory_order_relaxed);
      return nullptr;
    }
    return std::unique_ptr<FormulaTree>(new FormulaTree(std::move(arena), root, ledger, bytes));
  }

  ~FormulaTree() { ledger_->fetch_sub(bytes_, std::memory_order_relaxed); }

  FormulaTree(const FormulaTree&) = delete;
  FormulaTree& operator=(const FormulaTree&) = delete;
  FormulaTree(FormulaTree&&) = delete;
  FormulaTree& operator=(FormulaTree&&) = delete;

  const parser::AstNode& root() const noexcept { return *root_; }

  /// Arena bytes charged to the ledger.
  std::size_t bytes() const noexcept { return bytes_; }

 private:
  FormulaTree(Arena&& arena, const parser::AstNode* root, Ledger ledger, std::size_t bytes) noexcept
      : arena_(std::move(arena)), root_(root), ledger_(std::move(ledger)), bytes_(bytes) {}

  Arena arena_;
  const parser::AstNode* root_;
  Ledger ledger_;
  std::size_t bytes_;
};

}  // namespace formulon

#endif  // FORMULON_FORMULA_TREE_H_
