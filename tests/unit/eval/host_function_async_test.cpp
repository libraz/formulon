#include <gtest/gtest.h>

#include <algorithm>
#include <chrono>
#include <condition_variable>
#include <cstddef>
#include <cstdint>
#include <memory>
#include <mutex>
#include <optional>
#include <string>
#include <string_view>
#include <thread>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "cell.h"
#include "cf/auto_filter_eval.h"
#include "data_table.h"
#include "eval/adhoc_eval.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_functions.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/scheduler.h"
#include "io/ooxml_reader.h"
#include "io/xlsb/reader.h"
#include "io/xlsb/record.h"
#include "io/xlsb/workbook_props_records.h"
#include "io/zip_reader.h"
#include "merge_range.h"
#include "pivot/pivot_cache.h"
#include "sheet.h"
#include "table.h"
#include "util/test_log_recorder.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"
#include "workbook_format.h"

namespace formulon {
namespace {

using eval::HostCall;
using eval::HostCallOutcome;
using eval::HostFunctionMode;
using eval::HostFunctionSpec;
using eval::HostParamKind;
using eval::HostParamSpec;

enum class PostedKind : std::uint8_t { kValue, kEnd };

struct PostedResult {
  PostedKind kind = PostedKind::kValue;
  std::vector<Value> values{Value::number(42.0)};
  bool final = true;
};

struct CallbackPlan {
  bool create_token = true;
  bool create_token_twice = false;
  bool set_result_before_token = false;
  bool set_result_after_token = false;
  bool fail = false;
  std::vector<PostedResult> posts;
};

struct CallbackLockProbe {
  std::mutex mutex;
  std::condition_variable changed;
  std::vector<std::thread> workers;
  std::size_t completed = 0;
  bool unlocked = true;

  void check(Workbook& workbook) {
    workers.emplace_back([this, &workbook] {
      (void)workbook.has_dirty_cells();
      (void)workbook.host_tokens().has_posts();
      {
        const std::lock_guard<std::mutex> guard(mutex);
        ++completed;
      }
      changed.notify_all();
    });
    std::unique_lock<std::mutex> lock(mutex);
    if (!changed.wait_for(lock, std::chrono::seconds(2), [this] { return completed == workers.size(); })) {
      unlocked = false;
    }
  }
};

struct AsyncState {
  std::mutex mutex;
  Workbook* workbook = nullptr;
  HostFunctionMode mode = HostFunctionMode::kAsync;
  std::vector<CallbackPlan> plans;
  std::vector<std::uint64_t> tokens;
  std::vector<std::uint64_t> cancelled;
  std::vector<FormulonErrorCode> operation_codes;
  std::vector<std::string> lifecycle;
  std::size_t invocations = 0U;
  std::size_t frees = 0U;
  Value immediate = Value::number(7.0);
  bool free_records_lifecycle = false;
  CallbackLockProbe* callback_lock_probe = nullptr;

  std::size_t call_count() {
    const std::lock_guard<std::mutex> guard(mutex);
    return invocations;
  }

  std::size_t cancel_count() {
    const std::lock_guard<std::mutex> guard(mutex);
    return cancelled.size();
  }

  std::uint64_t token_at(std::size_t index) {
    const std::lock_guard<std::mutex> guard(mutex);
    return tokens.at(index);
  }
};

FormulonErrorCode Status(const Expected<void, Error>& result) {
  return result ? FormulonErrorCode::kOk : result.error().code;
}

HostCallOutcome InvokeHostFunction(HostCall& call, void* user_data) {
  auto& state = *static_cast<AsyncState*>(user_data);
  CallbackPlan plan;
  std::size_t ordinal = 0U;
  {
    const std::lock_guard<std::mutex> guard(state.mutex);
    ordinal = state.invocations++;
    if (ordinal < state.plans.size()) {
      plan = state.plans[ordinal];
    } else {
      plan.create_token = state.mode != HostFunctionMode::kSync;
      plan.set_result_after_token = state.mode == HostFunctionMode::kSync;
    }
  }

  if (plan.set_result_before_token) {
    const FormulonErrorCode code = Status(call.set_result_value(state.immediate));
    const std::lock_guard<std::mutex> guard(state.mutex);
    state.operation_codes.push_back(code);
  }

  std::optional<std::uint64_t> token;
  if (plan.create_token) {
    auto created = call.create_token();
    const std::lock_guard<std::mutex> guard(state.mutex);
    state.operation_codes.push_back(created ? FormulonErrorCode::kOk : created.error().code);
    if (created) {
      token = created.value();
      state.tokens.push_back(created.value());
    }
  }

  if (token.has_value()) {
    for (const PostedResult& post : plan.posts) {
      Expected<void, Error> result;
      switch (post.kind) {
        case PostedKind::kValue:
          result = state.workbook->post_host_result_value(*token, post.values.empty() ? nullptr : &post.values[0],
                                                          post.final);
          break;
        case PostedKind::kEnd:
          result = state.workbook->post_host_result_value(*token, nullptr, true);
          break;
      }
      const std::lock_guard<std::mutex> guard(state.mutex);
      state.operation_codes.push_back(Status(result));
    }
  }

  if (plan.create_token_twice) {
    auto created = call.create_token();
    const std::lock_guard<std::mutex> guard(state.mutex);
    state.operation_codes.push_back(created ? FormulonErrorCode::kOk : created.error().code);
  }

  if (plan.set_result_after_token) {
    const FormulonErrorCode code = Status(call.set_result_value(state.immediate));
    const std::lock_guard<std::mutex> guard(state.mutex);
    state.operation_codes.push_back(code);
  }
  if (plan.fail) {
    call.set_error_message("host callback failed");
    return HostCallOutcome::kFailed;
  }
  return HostCallOutcome::kOk;
}

void OnHostCancel(std::uint64_t token, void* user_data) {
  auto& state = *static_cast<AsyncState*>(user_data);
  if (state.callback_lock_probe != nullptr) {
    state.callback_lock_probe->check(*state.workbook);
  }
  const std::lock_guard<std::mutex> guard(state.mutex);
  state.cancelled.push_back(token);
  if (state.free_records_lifecycle) {
    state.lifecycle.push_back("cancel");
  }
}

void OnHostFree(void* user_data) {
  auto& state = *static_cast<AsyncState*>(user_data);
  if (state.callback_lock_probe != nullptr) {
    state.callback_lock_probe->check(*state.workbook);
  }
  const std::lock_guard<std::mutex> guard(state.mutex);
  ++state.frees;
  if (state.free_records_lifecycle) {
    state.lifecycle.push_back("free");
  }
}

[[maybe_unused]] void OnHostResult(std::uint64_t, void*) {}

struct HostBook {
  AsyncState state;
  std::unique_ptr<Workbook> workbook;

  HostBook() : workbook(std::make_unique<Workbook>(Workbook::create())) { state.workbook = workbook.get(); }
  HostBook(const HostBook&) = delete;
  HostBook& operator=(const HostBook&) = delete;

  void destroy() {
    state.workbook = nullptr;
    workbook.reset();
  }
};

HostFunctionSpec MakeSpec(AsyncState& state, std::string name = "HOSTTEST",
                          HostFunctionMode mode = HostFunctionMode::kAsync, bool thread_safe = false) {
  state.mode = mode;
  HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.params.push_back(HostParamSpec{"x", std::nullopt, HostParamKind::kValue, false});
  spec.mode = mode;
  spec.thread_safe = thread_safe;
  spec.callback = &InvokeHostFunction;
  spec.on_cancel = mode == HostFunctionMode::kSync ? nullptr : &OnHostCancel;
  spec.user_data = &state;
  return spec;
}

bool Register(HostBook& book, HostFunctionMode mode = HostFunctionMode::kAsync, bool thread_safe = false) {
  HostFunctionSpec spec = MakeSpec(book.state, "HOSTTEST", mode, thread_safe);
  auto result = book.workbook->add_host_function(std::move(spec));
  EXPECT_TRUE(result.has_value()) << (result ? "" : result.error().message());
  return result.has_value();
}

Value CachedAt(const Workbook& workbook, std::uint32_t row, std::uint32_t col) {
  const Cell* cell = workbook.sheet(0U).cell_at(row, col);
  return cell == nullptr ? Value::blank() : cell->cached_value;
}

void SetFormula(Workbook& workbook, std::uint32_t row, std::uint32_t col, std::string formula) {
  const auto result = workbook.set_cell_formula(0U, row, col, std::move(formula));
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
}

void SetNumber(Workbook& workbook, std::uint32_t row, std::uint32_t col, double value) {
  const auto result = workbook.set_cell_value(0U, row, col, Value::number(value));
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
}

void Recalc(Workbook& workbook) {
  const auto result = workbook.recalc(eval::default_registry());
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
}

void RecalcFull(Workbook& workbook) {
  const auto result = workbook.recalc_full(eval::default_registry());
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
}

void EnsureCalculated(Workbook& workbook) {
  const auto result = workbook.ensure_calculated(eval::default_registry());
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
}

Value ReadCell(Workbook& workbook, std::uint32_t row, std::uint32_t col) {
  if (workbook.calc_mode() == CalcMode::kAuto) {
    EnsureCalculated(workbook);
  }
  return CachedAt(workbook, row, col);
}

bool EvaluateCf(Workbook& workbook, std::string_view formula) {
  if (workbook.calc_mode() == CalcMode::kAuto) {
    EnsureCalculated(workbook);
  }
  Arena arena;
  return eval::evaluate_cf_formula(workbook, workbook.sheet(0U), 4U, 3U, 4U, 3U, formula, arena,
                                   eval::default_registry());
}

FormulonErrorCode PostValue(Workbook& workbook, std::uint64_t token, const Value* value, bool final,
                            bool other_thread = false) {
  FormulonErrorCode status = FormulonErrorCode::kInternalError;
  auto post = [&] { status = Status(workbook.post_host_result_value(token, value, final)); };
  if (other_thread) {
    std::thread thread(post);
    thread.join();
  } else {
    post();
  }
  return status;
}

FormulonErrorCode PostFailure(Workbook& workbook, std::uint64_t token, std::string_view message) {
  return Status(workbook.post_host_failure(token, message));
}

void SeedInputs(Workbook& workbook) {
  SetNumber(workbook, 0U, 0U, 1.0);
}

void SeedHostFormula(Workbook& workbook, bool two_cells = false) {
  SeedInputs(workbook);
  SetFormula(workbook, 4U, 3U, "=HOSTTEST(A1)");
  if (two_cells) {
    SetFormula(workbook, 5U, 3U, "=HOSTTEST(A1)");
  }
}

::testing::AssertionResult PrepareManualHostFormula(HostBook& book, int caller_line,
                                                    HostFunctionMode mode = HostFunctionMode::kAsync) {
  const ::testing::ScopedTrace trace(__FILE__, caller_line, "host-function setup");
  book.workbook->set_calc_mode(CalcMode::kManual);
  if (!Register(book, mode)) {
    return ::testing::AssertionFailure();
  }
  SeedHostFormula(*book.workbook);
  if (::testing::Test::HasFatalFailure()) {
    return ::testing::AssertionFailure() << "seeding the host formula failed";
  }
  Recalc(*book.workbook);
  if (::testing::Test::HasFatalFailure()) {
    return ::testing::AssertionFailure() << "recalc failed";
  }
  return ::testing::AssertionSuccess();
}

void ExpectError(const Value& value, ErrorCode expected) {
  ASSERT_TRUE(value.is_error());
  EXPECT_EQ(value.as_error(), expected);
}

void ExpectNumber(const Value& value, double expected) {
  ASSERT_TRUE(value.is_number());
  EXPECT_EQ(value.as_number(), expected);
}

FormulonErrorCode RemoveHostFunction(Workbook& workbook) {
  return Status(workbook.remove_host_function("HOSTTEST"));
}

void ClearCell(Workbook& workbook, std::uint32_t row, std::uint32_t col) {
  const auto result = workbook.set_cell_value(0U, row, col, Value::blank());
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
}

CallbackPlan InlinePost(bool final) {
  CallbackPlan plan;
  PostedResult post;
  post.final = final;
  plan.posts.push_back(std::move(post));
  return plan;
}

struct AsyncCase {
  const char* id;
  HostFunctionMode mode;
  CalcMode calc_mode;
  bool two_cells;
  std::vector<CallbackPlan> callback_plans;
  std::size_t invocations;
  std::size_t cancels;
  void (*steps)(HostBook&);
};

void RunAsyncCase(const AsyncCase& test_case) {
  SCOPED_TRACE(test_case.id);
  HostBook book;
  book.workbook->set_calc_mode(test_case.calc_mode);
  book.state.plans = test_case.callback_plans;
  ASSERT_TRUE(Register(book, test_case.mode));
  SeedHostFormula(*book.workbook, test_case.two_cells);
  test_case.steps(book);
  book.destroy();
  EXPECT_EQ(book.state.call_count(), test_case.invocations);
  EXPECT_EQ(book.state.cancel_count(), test_case.cancels);
}

TEST(HostFunctionAsync, FailureAfterInlinePostDiscards) {
  HostBook book;
  CallbackPlan plan;
  plan.fail = true;
  plan.posts.push_back(PostedResult{});
  book.state.plans.push_back(std::move(plan));
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook);
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.operation_codes,
            (std::vector<FormulonErrorCode>{FormulonErrorCode::kOk, FormulonErrorCode::kOk}));
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Value);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
  EXPECT_FALSE(book.workbook->has_dirty_cells());
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Value);
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
  book.destroy();
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, PostDuringRecalcVisibleNextRecalc) {
  HostBook book;
  CallbackPlan plan;
  PostedResult post;
  post.final = true;
  plan.posts.push_back(post);
  book.state.plans.push_back(std::move(plan));
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook);
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Busy);
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
  EXPECT_EQ(book.state.call_count(), 1U);
}

TEST(HostFunctionAsync, ExternalBookCalleeAsyncPostVisibleNextRecalc) {
  HostBook book;
  CallbackPlan plan;
  PostedResult post;
  post.final = true;
  plan.posts.push_back(post);
  book.state.plans.push_back(std::move(plan));
  ASSERT_TRUE(Register(book));
  SeedInputs(*book.workbook);
  SetFormula(*book.workbook, 4U, 4U, "=Src.xlsx!HOSTTEST(A1)");
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 4U), ErrorCode::Busy);
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 4U), 42.0);
  EXPECT_EQ(book.state.call_count(), 1U);
}

TEST(HostFunctionAsync, FullRecalcRecallsQueuedFinal) {
  HostBook book;
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook);
  Recalc(*book.workbook);
  const Value final = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &final, true), FormulonErrorCode::kOk);
  RecalcFull(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 2U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Busy);
}

TEST(HostFunctionAsync, PartialDrainsOffscreenStaysDirty) {
  HostBook book;
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook, true);
  Recalc(*book.workbook);
  const Value final = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &final, true), FormulonErrorCode::kOk);
  const eval::SheetCellRange viewport{0U, 4U, 4U, 3U, 3U};
  ASSERT_TRUE(book.workbook->partial_recalc(eval::default_registry(), viewport).has_value());
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
  ExpectError(CachedAt(*book.workbook, 5U, 3U), ErrorCode::Busy);
  EXPECT_TRUE(book.workbook->has_dirty_cells());
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 5U, 3U), 42.0);
}

TEST(HostFunctionAsync, DataTableSubstitutionLookupOnly) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kAutoNoTable);
  ASSERT_TRUE(Register(book));
  SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST($Z$1+1)");
  SetNumber(*book.workbook, 5U, 2U, 1.0);
  DataTableInput column_input;
  column_input.present = true;
  column_input.row = 0U;
  column_input.col = 25U;
  ASSERT_TRUE(
      book.workbook->add_data_table(0U, MergeRange{5U, 3U, 5U, 3U}, DataTableInput{}, column_input).has_value());
  Recalc(*book.workbook);
  const std::size_t before = book.state.call_count();
  ASSERT_EQ(before, 1U);
  const std::size_t tokens_before = book.state.tokens.size();
  const auto result = book.workbook->recalc_data_tables(eval::default_registry());
  ASSERT_TRUE(result.has_value()) << (result ? "" : result.error().message());
  EXPECT_EQ(book.state.call_count(), before);
  EXPECT_EQ(book.state.tokens.size(), tokens_before);
  ExpectError(CachedAt(*book.workbook, 5U, 3U), ErrorCode::Busy);
  EXPECT_TRUE(book.workbook->has_pending_host_calls());
}

TEST(HostFunctionAsync, AdhocNestedStoredFormulaLookupOnly) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook);
  Arena arena;
  const Value value = eval::evaluate_formula_text_array(*book.workbook, book.workbook->sheet(0U), 4U, 4U, "=D5", arena,
                                                        eval::default_registry());
  ExpectError(value, ErrorCode::Busy);
  EXPECT_EQ(book.state.call_count(), 0U);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
}

TEST(HostFunctionAsync, TwoInsertsBeforeRecalcKeepEqualKey) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__));
  ASSERT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());
  ASSERT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, ExternalBookCalleeSharesTheUnqualifiedKey) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book));
  SeedInputs(*book.workbook);
  SetFormula(*book.workbook, 4U, 4U, "=HOSTTEST(A1)");
  SetFormula(*book.workbook, 5U, 4U, "=Src.xlsx!HOSTTEST(A1)");
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 4U), ErrorCode::Busy);
  ExpectError(CachedAt(*book.workbook, 5U, 4U), ErrorCode::Busy);
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, BroadcastSameKeyCountsOnce) {
  HostBook book;
  ASSERT_TRUE(Register(book));
  SeedInputs(*book.workbook);
  SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST(A1:A3)");
  SetFormula(*book.workbook, 4U, 4U, "=HOSTTEST(A1:A3)");
  SetNumber(*book.workbook, 1U, 0U, 1.0);
  SetNumber(*book.workbook, 2U, 0U, 1.0);
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_TRUE(book.workbook->has_pending_host_calls());
  const Value final = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &final, true), FormulonErrorCode::kOk);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
  Recalc(*book.workbook);
  const std::uint32_t anchor_cols[] = {3U, 4U};
  for (const std::uint32_t anchor_col : anchor_cols) {
    const SpillRegion* spill = book.workbook->sheet(0U).spill_region_at_anchor(4U, anchor_col);
    ASSERT_NE(spill, nullptr);
    ASSERT_EQ(spill->cells.size(), 3U);
    for (const Value& value : spill->cells) {
      ExpectNumber(value, 42.0);
    }
  }
  book.destroy();
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, Date1904SwitchStartsNewKey) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__));
  book.workbook->set_date1904(true);
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 2U);
  EXPECT_EQ(book.state.cancel_count(), 1U);
}

TEST(HostFunctionAsync, RemoveCancelsBeforeFree) {
  HostBook book;
  book.state.free_records_lifecycle = true;
  HostFunctionSpec spec = MakeSpec(book.state);
  spec.free_user_data = &OnHostFree;
  ASSERT_TRUE(book.workbook->add_host_function(std::move(spec)).has_value());
  SeedHostFormula(*book.workbook);
  SetNumber(*book.workbook, 0U, 1U, 2.0);
  SetFormula(*book.workbook, 4U, 4U, "=HOSTTEST(B1)");
  Recalc(*book.workbook);
  ASSERT_EQ(book.state.call_count(), 2U);
  CallbackLockProbe probe;
  book.state.callback_lock_probe = &probe;
  const FormulonErrorCode removed = RemoveHostFunction(*book.workbook);
  book.state.callback_lock_probe = nullptr;
  for (auto& worker : probe.workers) {
    worker.join();
  }
  ASSERT_EQ(removed, FormulonErrorCode::kOk);
  EXPECT_TRUE(probe.unlocked);
  std::lock_guard<std::mutex> guard(book.state.mutex);
  ASSERT_EQ(book.state.cancelled.size(), 2U);
  ASSERT_EQ(book.state.tokens.size(), 2U);
  EXPECT_NE(book.state.tokens[0], book.state.tokens[1]);
  EXPECT_TRUE((book.state.cancelled[0] == book.state.tokens[0] && book.state.cancelled[1] == book.state.tokens[1]) ||
              (book.state.cancelled[0] == book.state.tokens[1] && book.state.cancelled[1] == book.state.tokens[0]));
  ASSERT_EQ(book.state.lifecycle.size(), 3U);
  EXPECT_EQ(book.state.lifecycle[0], "cancel");
  EXPECT_EQ(book.state.lifecycle[1], "cancel");
  EXPECT_EQ(book.state.lifecycle[2], "free");
}

TEST(HostFunctionAsync, ExternalBookCalleeRemoveCancels) {
  HostBook book;
  book.state.free_records_lifecycle = true;
  HostFunctionSpec spec = MakeSpec(book.state);
  spec.free_user_data = &OnHostFree;
  ASSERT_TRUE(book.workbook->add_host_function(std::move(spec)).has_value());
  SeedInputs(*book.workbook);
  SetNumber(*book.workbook, 0U, 1U, 2.0);
  SetFormula(*book.workbook, 4U, 3U, "=Src.xlsx!HOSTTEST(A1)");
  SetFormula(*book.workbook, 4U, 4U, "=Src.xlsx!HOSTTEST(B1)");
  Recalc(*book.workbook);
  ASSERT_EQ(book.state.call_count(), 2U);
  CallbackLockProbe probe;
  book.state.callback_lock_probe = &probe;
  const FormulonErrorCode removed = RemoveHostFunction(*book.workbook);
  book.state.callback_lock_probe = nullptr;
  for (auto& worker : probe.workers) {
    worker.join();
  }
  ASSERT_EQ(removed, FormulonErrorCode::kOk);
  EXPECT_TRUE(probe.unlocked);
  std::lock_guard<std::mutex> guard(book.state.mutex);
  ASSERT_EQ(book.state.cancelled.size(), 2U);
  ASSERT_EQ(book.state.tokens.size(), 2U);
  EXPECT_NE(book.state.tokens[0], book.state.tokens[1]);
  EXPECT_TRUE((book.state.cancelled[0] == book.state.tokens[0] && book.state.cancelled[1] == book.state.tokens[1]) ||
              (book.state.cancelled[0] == book.state.tokens[1] && book.state.cancelled[1] == book.state.tokens[0]));
  ASSERT_EQ(book.state.lifecycle.size(), 3U);
  EXPECT_EQ(book.state.lifecycle[0], "cancel");
  EXPECT_EQ(book.state.lifecycle[1], "cancel");
  EXPECT_EQ(book.state.lifecycle[2], "free");
}

TEST(HostFunctionAsync, StreamCoalescesBetweenDrains) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__, HostFunctionMode::kStream));
  const std::uint64_t token = book.state.token_at(0U);
  for (double n : {1.0, 2.0, 3.0}) {
    const Value value = Value::number(n);
    ASSERT_EQ(PostValue(*book.workbook, token, &value, false), FormulonErrorCode::kOk);
  }
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 3.0);
}

TEST(HostFunctionAsync, ExternalBookCalleeStreamCoalescesBetweenDrains) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  SeedInputs(*book.workbook);
  SetFormula(*book.workbook, 4U, 4U, "=Src.xlsx!HOSTTEST(A1)");
  Recalc(*book.workbook);
  const std::uint64_t token = book.state.token_at(0U);
  for (double n : {1.0, 2.0, 3.0}) {
    const Value value = Value::number(n);
    ASSERT_EQ(PostValue(*book.workbook, token, &value, false), FormulonErrorCode::kOk);
  }
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 4U), 3.0);
}

TEST(HostFunctionAsync, FinalSticksOverLaterNotFound) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__));
  const std::uint64_t token = book.state.token_at(0U);
  const Value final = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, token, &final, true), FormulonErrorCode::kOk);
  const Value later = Value::number(99.0);
  EXPECT_EQ(PostValue(*book.workbook, token, &later, true), FormulonErrorCode::kNotFound);
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
}

TEST(HostFunctionAsync, ScalarPostRejectsArrayValue) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__));
  const Value element = Value::number(42.0);
  const ArrayValue array{1U, 1U, &element};
  const Value array_value = Value::array(&array);
  EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &array_value, true),
            FormulonErrorCode::kInvalidArgument);
  EXPECT_TRUE(book.workbook->has_pending_host_calls());
  ASSERT_TRUE(book.workbook->post_host_result_array(book.state.token_at(0U), 1U, 1U, &element, true).has_value());
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
}

TEST(HostFunctionAsync, IterativeIntermediateKeyCancelled) {
  HostBook book;
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 8U;
  book.workbook->set_iterative_options(options);
  SetFormula(*book.workbook, 0U, 0U, "=IF(A1=0,IFERROR(HOSTTEST(1),1),1)");
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_EQ(book.state.cancel_count(), 1U);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
}

TEST(HostFunctionAsync, ManualSaveWithQueuedPostMarksStale) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  book.workbook->mutable_calc_options().calc_on_save = false;
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook);
  Recalc(*book.workbook);
  const Value final = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &final, true), FormulonErrorCode::kOk);
  ASSERT_TRUE(book.workbook->has_dirty_cells());

  auto xlsx = book.workbook->save_as(WorkbookFormat::Ooxml);
  ASSERT_TRUE(xlsx.has_value()) << (xlsx ? "" : xlsx.error().message());
  io::ZipReader xlsx_zip;
  ASSERT_TRUE(xlsx_zip.open(io::ByteSpan{xlsx.value().data(), xlsx.value().size()}).has_value());
  auto workbook_xml = xlsx_zip.read_entry("xl/workbook.xml");
  ASSERT_TRUE(workbook_xml.has_value()) << (workbook_xml ? "" : workbook_xml.error().message());
  const std::string xml(workbook_xml.value().begin(), workbook_xml.value().end());
  EXPECT_NE(xml.find("calcCompleted=\"0\""), std::string::npos);
  EXPECT_EQ(xml.find("fullCalcOnLoad"), std::string::npos);

  auto xlsb = book.workbook->save_as(WorkbookFormat::Xlsb);
  ASSERT_TRUE(xlsb.has_value()) << (xlsb ? "" : xlsb.error().message());
  io::ZipReader xlsb_zip;
  ASSERT_TRUE(xlsb_zip.open(io::ByteSpan{xlsb.value().data(), xlsb.value().size()}).has_value());
  auto workbook_bin = xlsb_zip.read_entry("xl/workbook.bin");
  ASSERT_TRUE(workbook_bin.has_value()) << (workbook_bin ? "" : workbook_bin.error().message());
  io::ByteSpan cursor{workbook_bin.value().data(), workbook_bin.value().size()};
  bool saw_calc = false;
  while (cursor.size != 0U) {
    auto record = io::xlsb::read_record(cursor);
    ASSERT_TRUE(record.has_value()) << (record ? "" : record.error().message());
    if (record.value().type != io::xlsb::kBrtCalcProp) {
      continue;
    }
    io::xlsb::XlsbCalcProps props;
    ASSERT_TRUE(io::xlsb::decode_calc_prop(record.value().payload, props));
    EXPECT_FALSE(props.options.calc_completed);
    EXPECT_FALSE(props.options.full_calc_on_load);
    saw_calc = true;
  }
  EXPECT_TRUE(saw_calc);
  EXPECT_TRUE(book.workbook->has_dirty_cells());
}

TEST(HostFunctionAsync, FailedRecalcKeepsSuspendedRefs) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book));
  ASSERT_TRUE(book.workbook->set_defined_name("N", "=Sheet1!$A$1").has_value());
  SetNumber(*book.workbook, 0U, 0U, 1.0);
  SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST(N)");
  Recalc(*book.workbook);
  ASSERT_EQ(book.state.call_count(), 1U);
  SetFormula(*book.workbook, 0U, 6U, "=1");
  SetFormula(*book.workbook, 0U, 0U, "=G1+SUM(SEQUENCE(1000,1,0,0))");
  ASSERT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());

  eval::SchedulerConfig tiny;
  tiny.num_threads = 1U;
  tiny.max_arena_bytes = 4096U;
  eval::SchedulerStats tiny_stats;
  auto failed = book.workbook->recalc_parallel(eval::default_registry(), tiny, &tiny_stats);
  ASSERT_FALSE(failed.has_value());
  EXPECT_EQ(failed.error().code, FormulonErrorCode::kOutOfMemory);
  EXPECT_EQ(book.state.cancel_count(), 0U);

  SetNumber(*book.workbook, 1U, 0U, 1.0);
  eval::SchedulerConfig roomy;
  roomy.num_threads = 1U;
  eval::SchedulerStats roomy_stats;
  ASSERT_TRUE(book.workbook->recalc_parallel(eval::default_registry(), roomy, &roomy_stats).has_value());
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, TokenIdCapReturns6005) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book));
  book.workbook->host_tokens().set_next_token_id_for_testing((std::uint64_t{1U} << 53U) - 1U);
  SetNumber(*book.workbook, 0U, 0U, 1.0);
  SetNumber(*book.workbook, 0U, 1U, 2.0);
  SetNumber(*book.workbook, 0U, 2U, 3.0);
  SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST(A1)");
  SetFormula(*book.workbook, 5U, 3U, "=IFERROR(D5,0)*0+HOSTTEST(B1)");
  SetFormula(*book.workbook, 4U, 4U, "=IFERROR(D6,0)*0+HOSTTEST(C1)");
  Recalc(*book.workbook);
  ASSERT_EQ(book.state.tokens.size(), 1U);
  EXPECT_EQ(book.state.call_count(), 3U);
  EXPECT_EQ(book.state.token_at(0U), (std::uint64_t{1U} << 53U) - 1U);
  EXPECT_EQ(std::count(book.state.operation_codes.begin(), book.state.operation_codes.end(),
                       FormulonErrorCode::kSecurityResourceLimit),
            2);
  EXPECT_TRUE(book.workbook->has_pending_host_calls());
  ExpectError(CachedAt(*book.workbook, 5U, 3U), ErrorCode::Value);
}

TEST(HostFunctionAsync, KeyEqualityTable) {
  struct Pair {
    const char* first;
    const char* second;
    bool equal;
    std::size_t optional_params;
  };
  const Pair pairs[] = {
      {"=HOSTTEST(1)", "=HOSTTEST(A1)", true, 1U},    {"=HOSTTEST(1)", "=HOSTTEST(\"1\")", false, 1U},
      {"=HOSTTEST(1)", "=HOSTTEST(TRUE)", false, 1U}, {"=HOSTTEST(\"1\")", "=HOSTTEST(TRUE)", false, 1U},
      {"=HOSTTEST(A2)", "=HOSTTEST()", false, 1U},    {"=HOSTTEST(0)", "=HOSTTEST(-0)", true, 1U},
      {"=HOSTTEST()", "=HOSTTEST(,)", true, 2U},
  };
  for (const Pair& pair : pairs) {
    SCOPED_TRACE(std::string(pair.first) + " / " + pair.second);
    HostBook book;
    HostFunctionSpec spec = MakeSpec(book.state);
    while (spec.params.size() < pair.optional_params) {
      spec.params.push_back(
          HostParamSpec{"p" + std::to_string(spec.params.size()), std::nullopt, HostParamKind::kValue, true});
    }
    for (std::size_t index = 0; index < pair.optional_params; ++index) {
      spec.params[index].optional = true;
    }
    ASSERT_TRUE(book.workbook->add_host_function(std::move(spec)).has_value());
    SetNumber(*book.workbook, 0U, 0U, 1.0);
    SetFormula(*book.workbook, 4U, 3U, pair.first);
    SetFormula(*book.workbook, 5U, 3U, pair.second);
    Recalc(*book.workbook);
    EXPECT_EQ(book.state.call_count(), pair.equal ? 1U : 2U);
    book.destroy();
  }
}

TEST(HostFunctionAsync, SetterOrderTable) {
  struct Scenario {
    HostFunctionMode mode;
    CallbackPlan plan;
    std::vector<FormulonErrorCode> expected;
  };
  std::vector<Scenario> scenarios;
  CallbackPlan result_then_token;
  result_then_token.set_result_before_token = true;
  scenarios.push_back(
      {HostFunctionMode::kAsync, result_then_token, {FormulonErrorCode::kOk, FormulonErrorCode::kPreconditionFailed}});
  CallbackPlan token_then_result;
  token_then_result.set_result_after_token = true;
  scenarios.push_back(
      {HostFunctionMode::kAsync, token_then_result, {FormulonErrorCode::kOk, FormulonErrorCode::kPreconditionFailed}});
  CallbackPlan sync_token;
  sync_token.create_token = true;
  sync_token.set_result_after_token = true;
  scenarios.push_back(
      {HostFunctionMode::kSync, sync_token, {FormulonErrorCode::kPreconditionFailed, FormulonErrorCode::kOk}});
  CallbackPlan duplicate_token;
  duplicate_token.create_token_twice = true;
  scenarios.push_back(
      {HostFunctionMode::kAsync, duplicate_token, {FormulonErrorCode::kOk, FormulonErrorCode::kPreconditionFailed}});
  CallbackPlan stream_result;
  stream_result.create_token = false;
  stream_result.set_result_before_token = true;
  scenarios.push_back({HostFunctionMode::kStream, stream_result, {FormulonErrorCode::kPreconditionFailed}});
  CallbackPlan stream_partial_then_final;
  PostedResult partial;
  partial.final = false;
  stream_partial_then_final.posts.push_back(partial);
  PostedResult final;
  final.final = true;
  stream_partial_then_final.posts.push_back(final);
  scenarios.push_back({HostFunctionMode::kStream,
                       stream_partial_then_final,
                       {FormulonErrorCode::kOk, FormulonErrorCode::kOk, FormulonErrorCode::kOk}});
  CallbackPlan stream_partial_then_end;
  PostedResult stream_partial;
  stream_partial.final = false;
  stream_partial_then_end.posts.push_back(stream_partial);
  PostedResult stream_end;
  stream_end.kind = PostedKind::kEnd;
  stream_end.final = true;
  stream_partial_then_end.posts.push_back(stream_end);
  scenarios.push_back({HostFunctionMode::kStream,
                       stream_partial_then_end,
                       {FormulonErrorCode::kOk, FormulonErrorCode::kOk, FormulonErrorCode::kOk}});
  CallbackPlan async_post_rules;
  PostedResult async_partial;
  async_partial.final = false;
  async_post_rules.posts.push_back(async_partial);
  PostedResult async_end;
  async_end.kind = PostedKind::kEnd;
  async_end.final = true;
  async_post_rules.posts.push_back(async_end);
  PostedResult async_final;
  async_final.final = true;
  async_post_rules.posts.push_back(async_final);
  scenarios.push_back({HostFunctionMode::kAsync,
                       async_post_rules,
                       {FormulonErrorCode::kOk, FormulonErrorCode::kPreconditionFailed,
                        FormulonErrorCode::kPreconditionFailed, FormulonErrorCode::kOk}});

  for (const Scenario& scenario : scenarios) {
    HostBook book;
    book.state.plans.push_back(scenario.plan);
    ASSERT_TRUE(Register(book, scenario.mode));
    SeedHostFormula(*book.workbook);
    Recalc(*book.workbook);
    ASSERT_EQ(book.state.operation_codes.size(), scenario.expected.size());
    EXPECT_EQ(book.state.operation_codes, scenario.expected);
    book.destroy();
  }
}

TEST(HostFunctionAsync, RejectedFutureLogsAtDrain) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__));
  const std::uint64_t token = book.state.token_at(0U);
  test::LogRecorder log;
  ASSERT_TRUE(log.probe_and_clear());
  ASSERT_EQ(PostFailure(*book.workbook, token, "rejected result"), FormulonErrorCode::kOk);
  EXPECT_FALSE(log.contains("eval.host_function.failed"));
  Recalc(*book.workbook);
  EXPECT_TRUE(log.contains("eval.host_function.failed")) << log.joined();
}

TEST(HostFunctionAsync, FailedFinalReachesZeroAndSavesValueError) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__));
  ASSERT_EQ(PostFailure(*book.workbook, book.state.token_at(0U), "no result"), FormulonErrorCode::kOk);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Value);
  auto saved = book.workbook->save_as(WorkbookFormat::Ooxml);
  ASSERT_TRUE(saved.has_value()) << (saved ? "" : saved.error().message());
  auto opened = io::read_ooxml(io::ByteSpan{saved.value().data(), saved.value().size()});
  ASSERT_TRUE(opened.has_value()) << (opened ? "" : opened.error().message());
  ExpectError(CachedAt(opened.value().workbook, 4U, 3U), ErrorCode::Value);
}

TEST(HostFunctionAsync, StreamValuelessEndAfterUndrainedPartial) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__, HostFunctionMode::kStream));
  const std::uint64_t token = book.state.token_at(0U);
  const Value partial = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, token, &partial, false), FormulonErrorCode::kOk);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
  ASSERT_EQ(PostValue(*book.workbook, token, nullptr, true), FormulonErrorCode::kOk);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
  book.destroy();
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, SequentialRecalcsEachLogTheirFirstFailure) {
  HostBook book;
  CallbackPlan failure;
  failure.create_token = false;
  failure.fail = true;
  book.state.plans = {failure, failure};
  ASSERT_TRUE(Register(book));
  SeedHostFormula(*book.workbook);
  test::LogRecorder log;
  ASSERT_TRUE(log.probe_and_clear());
  Recalc(*book.workbook);
  EXPECT_EQ(log.count("eval.host_function.failed"), 1U);
  log.clear();
  SetNumber(*book.workbook, 0U, 0U, 2.0);
  Recalc(*book.workbook);
  EXPECT_EQ(log.count("eval.host_function.failed"), 1U);
  EXPECT_EQ(book.state.call_count(), 2U);
}

TEST(HostFunctionAsync, NameShiftingInsertKeepsKey) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book));
  SetNumber(*book.workbook, 0U, 0U, 1.0);
  ASSERT_TRUE(book.workbook->set_defined_name("N", "=Sheet1!$A$1").has_value());
  SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST(N)");
  Recalc(*book.workbook);
  ASSERT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 1U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, CyclicBranchLeavingHostCancels) {
  HostBook book;
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  IterativeOptions options;
  options.enabled = true;
  options.max_iterations = 8U;
  book.workbook->set_iterative_options(options);
  SetNumber(*book.workbook, 0U, 25U, 0.0);
  SetFormula(*book.workbook, 0U, 0U, "=IF($Z$1=1,A1*0,HOSTTEST(1)+A1*0)");
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.call_count(), 1U);
  SetNumber(*book.workbook, 0U, 25U, 1.0);
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.cancel_count(), 1U);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
}

TEST(HostFunctionAsync, DynamicCycleRestoreKeepsSubscription) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  SetNumber(*book.workbook, 0U, 25U, 0.0);
  SetFormula(*book.workbook, 4U, 3U, "=IF($Z$1=0,HOSTTEST(1),INDIRECT(\"D5\"))");
  Recalc(*book.workbook);
  const Value first = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &first, false), FormulonErrorCode::kOk);
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
  SetNumber(*book.workbook, 0U, 25U, 1.0);
  Recalc(*book.workbook);
  ASSERT_EQ(std::as_const(*book.workbook).recalc_engine().dirty().size(), 0U);
  const Value later = Value::number(43.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &later, false), FormulonErrorCode::kOk);
  const eval::SheetCellRange viewport{0U, 0U, 0U, 0U, 0U};
  ASSERT_TRUE(book.workbook->partial_recalc(eval::default_registry(), viewport).has_value());
  EXPECT_TRUE(std::as_const(*book.workbook).recalc_engine().dirty().contains(eval::CellNodeId{0U, 4U, 3U}));
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

// Leaves D5 showing a stream's 42 while its formula cycles through its own dynamic read.
void SeedSelfReadingStream(HostBook& book, std::string formula = "=IF($Z$1=0,HOSTTEST(1),OFFSET(D5,0,0))") {
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  SetNumber(*book.workbook, 0U, 25U, 0.0);
  SetFormula(*book.workbook, 4U, 3U, std::move(formula));
  Recalc(*book.workbook);
  const Value first = Value::number(42.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &first, false), FormulonErrorCode::kOk);
  Recalc(*book.workbook);
  SetNumber(*book.workbook, 0U, 25U, 1.0);
  Recalc(*book.workbook);
  ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
  ASSERT_EQ(book.state.cancel_count(), 0U);
}

// The moved cycle cell still shows the delivered value and the stream's next value still dirties it.
void ExpectStreamFollowsCell(HostBook& book, eval::CellNodeId cell) {
  EXPECT_EQ(book.state.cancel_count(), 0U);
  const Cell* moved = book.workbook->sheet(cell.sheet_id).cell_at(cell.row, cell.col);
  ASSERT_NE(moved, nullptr);
  ExpectNumber(moved->cached_value, 42.0);
  ASSERT_FALSE(std::as_const(*book.workbook).recalc_engine().dirty().contains(cell));
  const Value later = Value::number(43.0);
  ASSERT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &later, false), FormulonErrorCode::kOk);
  const eval::SheetCellRange viewport{0U, 0U, 0U, 0U, 0U};
  ASSERT_TRUE(book.workbook->partial_recalc(eval::default_registry(), viewport).has_value());
  EXPECT_TRUE(std::as_const(*book.workbook).recalc_engine().dirty().contains(cell));
  EXPECT_EQ(book.state.cancel_count(), 0U);
}

TEST(HostFunctionAsync, SheetInsertedBeforeKeepsCycleCellSubscription) {
  HostBook book;
  ASSERT_NO_FATAL_FAILURE(SeedSelfReadingStream(book));
  ASSERT_TRUE(book.workbook->add_sheet_entered("S0", 0U).has_value());
  Recalc(*book.workbook);
  ExpectStreamFollowsCell(book, eval::CellNodeId{1U, 4U, 3U});
}

TEST(HostFunctionAsync, SheetMovedBeforeKeepsCycleCellSubscription) {
  HostBook book;
  ASSERT_NO_FATAL_FAILURE(SeedSelfReadingStream(book));
  ASSERT_EQ(book.workbook->add_sheet("S2"), 1U);
  ASSERT_TRUE(book.workbook->move_sheet(1U, 0U).has_value());
  Recalc(*book.workbook);
  ExpectStreamFollowsCell(book, eval::CellNodeId{1U, 4U, 3U});
}

TEST(HostFunctionAsync, SheetRemovedBeforeKeepsCycleCellSubscription) {
  HostBook book;
  ASSERT_NO_FATAL_FAILURE(SeedSelfReadingStream(book));
  ASSERT_TRUE(book.workbook->add_sheet_entered("S0", 0U).has_value());
  Recalc(*book.workbook);
  ASSERT_EQ(book.state.cancel_count(), 0U);
  ASSERT_TRUE(book.workbook->remove_sheet(0U).has_value());
  Recalc(*book.workbook);
  ExpectStreamFollowsCell(book, eval::CellNodeId{0U, 4U, 3U});
}

// The self-read is position-free, so a row insert below Z1 moves the cell without rewriting its formula.
constexpr const char* kPositionFreeSelfRead = "=IF($Z$1=0,HOSTTEST(1),INDIRECT(ADDRESS(ROW(),COLUMN())))";

TEST(HostFunctionAsync, NameShiftingRowInsertKeepsCycleCellSubscription) {
  HostBook book;
  ASSERT_NO_FATAL_FAILURE(SeedSelfReadingStream(book, kPositionFreeSelfRead));
  ASSERT_TRUE(book.workbook->set_defined_name("N", "=Sheet1!$A$1:$A$4").has_value());
  ASSERT_TRUE(book.workbook->insert_rows(0U, 2U, 1U).has_value());
  Recalc(*book.workbook);
  ExpectStreamFollowsCell(book, eval::CellNodeId{0U, 5U, 3U});
}

TEST(HostFunctionAsync, RowInsertedAboveKeepsCycleCellSubscription) {
  HostBook book;
  ASSERT_NO_FATAL_FAILURE(SeedSelfReadingStream(book, kPositionFreeSelfRead));
  ASSERT_TRUE(book.workbook->insert_rows(0U, 2U, 1U).has_value());
  Recalc(*book.workbook);
  ExpectStreamFollowsCell(book, eval::CellNodeId{0U, 5U, 3U});
}

TEST(HostFunctionAsync, DeletingCycleCellRowCancelsItsCall) {
  HostBook book;
  ASSERT_NO_FATAL_FAILURE(SeedSelfReadingStream(book));
  ASSERT_TRUE(book.workbook->delete_rows(0U, 4U, 1U).has_value());
  Recalc(*book.workbook);
  EXPECT_EQ(book.workbook->sheet(0U).cell_at(4U, 3U), nullptr);
  EXPECT_EQ(book.state.cancel_count(), 1U);
}

TEST(HostFunctionAsync, BlockedSpillAnchorStaysSubscribed) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  SeedHostFormula(*book.workbook);
  SetNumber(*book.workbook, 5U, 3U, 99.0);
  Recalc(*book.workbook);
  const Value values[] = {Value::number(7.0), Value::number(8.0)};
  ASSERT_TRUE(book.workbook->post_host_result_array(book.state.token_at(0U), 2U, 1U, values, false).has_value());
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Spill);
  EXPECT_EQ(book.state.cancel_count(), 0U);
  ASSERT_EQ(std::as_const(*book.workbook).recalc_engine().dirty().size(), 0U);
  const Value updated_values[] = {Value::number(9.0), Value::number(10.0)};
  ASSERT_TRUE(
      book.workbook->post_host_result_array(book.state.token_at(0U), 2U, 1U, updated_values, false).has_value());
  const eval::SheetCellRange viewport{0U, 0U, 0U, 0U, 0U};
  ASSERT_TRUE(book.workbook->partial_recalc(eval::default_registry(), viewport).has_value());
  EXPECT_TRUE(std::as_const(*book.workbook).recalc_engine().dirty().contains(eval::CellNodeId{0U, 4U, 3U}));
  ClearCell(*book.workbook, 5U, 3U);
  Recalc(*book.workbook);
  const SpillRegion* spill = book.workbook->sheet(0U).spill_region_at_anchor(4U, 3U);
  ASSERT_NE(spill, nullptr);
  ASSERT_EQ(spill->cells.size(), 2U);
  ExpectNumber(spill->cells[0], 9.0);
  ExpectNumber(spill->cells[1], 10.0);
  EXPECT_EQ(book.state.call_count(), 1U);
}

TEST(HostFunctionAsync, RenamedHeaderFormulaReleasesTouch) {
  HostBook book;
  book.workbook->set_calc_mode(CalcMode::kManual);
  ASSERT_TRUE(Register(book, HostFunctionMode::kStream));
  TableMetadata table;
  table.sheet_index = 0U;
  table.name = "tblHost";
  table.display_name = "tblHost";
  table.ref = "A1:A2";
  TableColumn column;
  column.name = "Header";
  table.columns.push_back(std::move(column));
  ASSERT_TRUE(book.workbook->add_table(std::move(table)).has_value());
  SetFormula(*book.workbook, 0U, 0U, "=HOSTTEST(1)");
  Recalc(*book.workbook);
  ASSERT_TRUE(book.workbook->rename_table_column(0U, 0U, "Renamed").has_value());
  Recalc(*book.workbook);
  EXPECT_EQ(book.state.cancel_count(), 1U);
  EXPECT_FALSE(book.workbook->has_pending_host_calls());
}

TEST(HostFunctionAsync, BusyPropagatesThroughDependents) {
  HostBook book;
  ASSERT_TRUE(Register(book));
  SeedInputs(*book.workbook);
  SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST(A1)");
  SetFormula(*book.workbook, 4U, 4U, "=D5+1");
  SetFormula(*book.workbook, 4U, 5U, "=IFERROR(D5,\"caught\")");
  SetFormula(*book.workbook, 4U, 6U, "=ISERROR(D5)");
  Recalc(*book.workbook);
  ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Busy);
  ExpectError(CachedAt(*book.workbook, 4U, 4U), ErrorCode::Busy);
  const Value caught = CachedAt(*book.workbook, 4U, 5U);
  ASSERT_TRUE(caught.is_text());
  EXPECT_EQ(caught.as_text(), "caught");
  const Value is_error = CachedAt(*book.workbook, 4U, 6U);
  ASSERT_TRUE(is_error.is_boolean());
  EXPECT_TRUE(is_error.as_boolean());
}

TEST(HostFunctionAsync, RefreshOnLoadRunsBeforeTheCall) {
  auto run = [](bool request_refresh) {
    HostBook book;
    CallbackPlan plan;
    PostedResult partial;
    partial.kind = PostedKind::kValue;
    partial.final = false;
    plan.posts.push_back(partial);
    book.state.plans.push_back(std::move(plan));
    EXPECT_TRUE(Register(book, HostFunctionMode::kStream));
    SetNumber(*book.workbook, 0U, 0U, 1.0);
    SetFormula(*book.workbook, 4U, 3U, "=HOSTTEST(A1)");
    auto cache = std::make_unique<pivot::PivotCache>();
    cache->set_cache_id(1U);
    cache->mutable_fields().push_back(pivot::PivotCacheField{"Input", {}});
    pivot::WorksheetSource& source = cache->mutable_worksheet_source();
    source.present = true;
    source.ref = "A1:A2";
    source.sheet = book.workbook->sheet(0U).name();
    cache->set_refresh_on_load(true);
    book.workbook->add_pivot_cache(std::move(cache));
    if (request_refresh) {
      book.workbook->request_pivot_refresh_on_load();
    }
    Recalc(*book.workbook);
    return std::pair<Value, std::size_t>{CachedAt(*book.workbook, 4U, 3U), book.state.call_count()};
  };
  const auto without_refresh = run(false);
  ExpectError(without_refresh.first, ErrorCode::Busy);
  EXPECT_EQ(without_refresh.second, 1U);
  const auto with_refresh = run(true);
  ExpectNumber(with_refresh.first, 42.0);
  EXPECT_EQ(with_refresh.second, 1U);
}

TEST(HostFunctionAsync, PartialThatEmptiesDirtySetSweeps) {
  HostBook book;
  ASSERT_TRUE(PrepareManualHostFormula(book, __LINE__, HostFunctionMode::kStream));
  ClearCell(*book.workbook, 4U, 3U);
  EXPECT_EQ(book.state.cancel_count(), 0U);
  const eval::SheetCellRange viewport{0U, 4U, 4U, 3U, 3U};
  ASSERT_TRUE(book.workbook->partial_recalc(eval::default_registry(), viewport).has_value());
  EXPECT_EQ(book.state.cancel_count(), 1U);
}

TEST(HostFunctionAsync, MoveAssertsQuiescent) {
#if !defined(NDEBUG)
  EXPECT_DEATH(
      {
        HostBook book;
        Register(book);
        SeedHostFormula(*book.workbook);
        Recalc(*book.workbook);
        Workbook moved(std::move(*book.workbook));
        (void)moved;
      },
      "other\\.store->quiescent");
  EXPECT_DEATH(
      {
        Workbook source = Workbook::create();
        source.set_host_result_listener(&OnHostResult, nullptr);
        Workbook moved(std::move(source));
        (void)moved;
      },
      "other\\.store->quiescent");
  EXPECT_DEATH(
      {
        HostBook destination;
        Register(destination);
        SeedHostFormula(*destination.workbook);
        Recalc(*destination.workbook);
        Workbook source = Workbook::create();
        *destination.workbook = std::move(source);
      },
      "store == nullptr \\|\\| store->quiescent\\(\\)");
#else
  GTEST_SKIP() << "workbook move assertions are enabled in Debug builds";
#endif
}

TEST(HostFunctionAsync, AsyncPartialRejectedThenCancelled) {
  RunAsyncCase(AsyncCase{"async_01_async_partial_rejected_then_cancelled",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         true,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           EXPECT_TRUE(book.workbook->has_pending_host_calls());
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false, true),
                                     FormulonErrorCode::kPreconditionFailed);
                           ExpectError(CachedAt(*book.workbook, 4U, 3U), ErrorCode::Busy);
                         }});
}

TEST(HostFunctionAsync, StreamInlinePartialNextReadDrains) {
  RunAsyncCase(AsyncCase{"async_02_stream_inline_partial_next_read_drains",
                         HostFunctionMode::kStream,
                         CalcMode::kAuto,
                         false,
                         {InlinePost(false)},
                         1U,
                         1U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           EXPECT_FALSE(book.workbook->has_pending_host_calls());
                         }});
}

TEST(HostFunctionAsync, AsyncFullRecalcRestartsResolvedCall) {
  RunAsyncCase(AsyncCase{"async_03_async_full_recalc_restarts_resolved_call",
                         HostFunctionMode::kAsync,
                         CalcMode::kAuto,
                         false,
                         {},
                         2U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, true),
                                     FormulonErrorCode::kOk);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           RecalcFull(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 2U);
                           EXPECT_FALSE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                         }});
}

TEST(HostFunctionAsync, StreamInlineFinalDrainsOnRecalc) {
  RunAsyncCase(AsyncCase{"async_04_stream_inline_final_drains_on_recalc",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         false,
                         {InlinePost(true)},
                         1U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_FALSE(book.workbook->has_pending_host_calls());
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                         }});
}

TEST(HostFunctionAsync, AsyncFinalWaitsForManualRecalc) {
  RunAsyncCase(AsyncCase{"async_05_async_final_waits_for_manual_recalc",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         false,
                         {},
                         1U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, true),
                                     FormulonErrorCode::kOk);
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                         }});
}

TEST(HostFunctionAsync, AsyncSharedKeyChangesWithArgs) {
  RunAsyncCase(AsyncCase{"async_06_async_shared_key_changes_with_args",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         true,
                         {InlinePost(true), InlinePost(true)},
                         2U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           Recalc(*book.workbook);
                           ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
                           SetNumber(*book.workbook, 0U, 0U, 2.0);
                           Recalc(*book.workbook);
                           Recalc(*book.workbook);
                           ExpectNumber(CachedAt(*book.workbook, 5U, 3U), 42.0);
                           EXPECT_EQ(book.state.call_count(), 2U);
                         }});
}

TEST(HostFunctionAsync, StreamRemoveCancelsSharedCall) {
  RunAsyncCase(AsyncCase{"async_07_stream_remove_cancels_shared_call",
                         HostFunctionMode::kStream,
                         CalcMode::kAuto,
                         true,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           EXPECT_TRUE(book.workbook->has_pending_host_calls());
                           EXPECT_EQ(RemoveHostFunction(*book.workbook), FormulonErrorCode::kOk);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Name);
                           ExpectError(ReadCell(*book.workbook, 5U, 3U), ErrorCode::Name);
                         }});
}

TEST(HostFunctionAsync, AsyncInsertPreservesSharedToken) {
  RunAsyncCase(AsyncCase{"async_08_async_insert_preserves_shared_token",
                         HostFunctionMode::kAsync,
                         CalcMode::kAuto,
                         true,
                         {},
                         1U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           EXPECT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, true, true),
                                     FormulonErrorCode::kOk);
                           ExpectNumber(ReadCell(*book.workbook, 6U, 3U), 42.0);
                         }});
}

TEST(HostFunctionAsync, AsyncRemoveLeavesManualCache) {
  RunAsyncCase(AsyncCase{"async_09_async_remove_leaves_manual_cache",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         false,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           EXPECT_TRUE(book.workbook->has_pending_host_calls());
                           EXPECT_EQ(RemoveHostFunction(*book.workbook), FormulonErrorCode::kOk);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                           EXPECT_FALSE(book.workbook->has_pending_host_calls());
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           Recalc(*book.workbook);
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Name);
                         }});
}

TEST(HostFunctionAsync, AsyncClearAfterFinalSkipsCancel) {
  RunAsyncCase(AsyncCase{"async_10_async_clear_after_final_skips_cancel",
                         HostFunctionMode::kAsync,
                         CalcMode::kAuto,
                         false,
                         {InlinePost(true)},
                         1U,
                         0U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                           ClearCell(*book.workbook, 4U, 3U);
                           Recalc(*book.workbook);
                         }});
}

TEST(HostFunctionAsync, StreamFullRecalcKeepsSharedValue) {
  RunAsyncCase(AsyncCase{"async_11_stream_full_recalc_keeps_shared_value",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         true,
                         {InlinePost(false)},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           Recalc(*book.workbook);
                           ExpectNumber(CachedAt(*book.workbook, 5U, 3U), 42.0);
                           RecalcFull(*book.workbook);
                           ExpectNumber(CachedAt(*book.workbook, 4U, 3U), 42.0);
                         }});
}

TEST(HostFunctionAsync, StreamArgChangeCancelsOldToken) {
  RunAsyncCase(AsyncCase{"async_12_stream_arg_change_cancels_old_token",
                         HostFunctionMode::kStream,
                         CalcMode::kAuto,
                         false,
                         {},
                         2U,
                         2U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false, true),
                                     FormulonErrorCode::kOk);
                           SetNumber(*book.workbook, 0U, 0U, 2.0);
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                           EXPECT_FALSE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                         }});
}

TEST(HostFunctionAsync, StreamCfDrainsInlinePartial) {
  RunAsyncCase(AsyncCase{"async_13_stream_cf_drains_inline_partial",
                         HostFunctionMode::kStream,
                         CalcMode::kAuto,
                         false,
                         {InlinePost(false)},
                         1U,
                         1U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                           EXPECT_EQ(RemoveHostFunction(*book.workbook), FormulonErrorCode::kOk);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Name);
                         }});
}

TEST(HostFunctionAsync, AsyncArgChangeCancelsOldToken) {
  RunAsyncCase(AsyncCase{"async_14_async_arg_change_cancels_old_token",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         false,
                         {},
                         2U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           SetNumber(*book.workbook, 0U, 0U, 2.0);
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                           EXPECT_EQ(book.state.call_count(), 2U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(1U), &value, true),
                                     FormulonErrorCode::kOk);
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                         }});
}

TEST(HostFunctionAsync, AsyncInsertKeepsResolvedKey) {
  RunAsyncCase(AsyncCase{"async_15_async_insert_keeps_resolved_key",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         false,
                         {InlinePost(true)},
                         1U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           Recalc(*book.workbook);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                           EXPECT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                         }});
}

TEST(HostFunctionAsync, StreamInlinePartialWaitsForRecalc) {
  RunAsyncCase(AsyncCase{"async_16_stream_inline_partial_waits_for_recalc",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         false,
                         {InlinePost(false)},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_FALSE(book.workbook->has_pending_host_calls());
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                         }});
}

TEST(HostFunctionAsync, StreamInsertKeepsQueuedPartial) {
  RunAsyncCase(AsyncCase{"async_17_stream_insert_keeps_queued_partial",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         false,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false),
                                     FormulonErrorCode::kOk);
                           EXPECT_TRUE(book.workbook->insert_rows(0U, 0U, 1U).has_value());
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 5U, 3U), 42.0);
                           EXPECT_EQ(book.state.call_count(), 1U);
                         }});
}

TEST(HostFunctionAsync, StreamBackgroundPartialUpdatesSharedCells) {
  RunAsyncCase(AsyncCase{"async_18_stream_background_partial_updates_shared_cells",
                         HostFunctionMode::kStream,
                         CalcMode::kAuto,
                         true,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false, true),
                                     FormulonErrorCode::kOk);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           ExpectNumber(ReadCell(*book.workbook, 5U, 3U), 42.0);
                           EXPECT_EQ(book.state.call_count(), 1U);
                         }});
}

TEST(HostFunctionAsync, StreamClearDefersCancelUntilRecalc) {
  RunAsyncCase(AsyncCase{"async_19_stream_clear_defers_cancel_until_recalc",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         false,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false, true),
                                     FormulonErrorCode::kOk);
                           ClearCell(*book.workbook, 4U, 3U);
                           EXPECT_EQ(book.state.cancel_count(), 0U);
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                         }});
}

TEST(HostFunctionAsync, AsyncFullRecalcDrainsAndRestarts) {
  RunAsyncCase(AsyncCase{
      "async_20_async_full_recalc_drains_and_restarts",
      HostFunctionMode::kAsync,
      CalcMode::kManual,
      false,
      {},
      2U,
      0U,
      [](HostBook& book) {
        Recalc(*book.workbook);
        EXPECT_EQ(book.state.call_count(), 1U);
        const Value first = Value::number(42.0);
        EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &first, true, true), FormulonErrorCode::kOk);
        RecalcFull(*book.workbook);
        EXPECT_EQ(book.state.call_count(), 2U);
        const Value second = Value::number(42.0);
        EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(1U), &second, true, true), FormulonErrorCode::kOk);
        Recalc(*book.workbook);
        ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
      }});
}

TEST(HostFunctionAsync, StreamClearCancelsLastSubscriber) {
  RunAsyncCase(AsyncCase{"async_21_stream_clear_cancels_last_subscriber",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         true,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false),
                                     FormulonErrorCode::kOk);
                           ClearCell(*book.workbook, 4U, 3U);
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.cancel_count(), 0U);
                           ExpectNumber(ReadCell(*book.workbook, 5U, 3U), 42.0);
                           ClearCell(*book.workbook, 5U, 3U);
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.cancel_count(), 1U);
                         }});
}

TEST(HostFunctionAsync, AsyncBackgroundFinalWaitsForRecalc) {
  RunAsyncCase(AsyncCase{"async_22_async_background_final_waits_for_recalc",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         true,
                         {},
                         1U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, true, true),
                                     FormulonErrorCode::kOk);
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           ExpectError(ReadCell(*book.workbook, 5U, 3U), ErrorCode::Busy);
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           ExpectNumber(ReadCell(*book.workbook, 5U, 3U), 42.0);
                         }});
}

TEST(HostFunctionAsync, StreamBackgroundPartialVisibleToCf) {
  RunAsyncCase(AsyncCase{"async_23_stream_background_partial_visible_to_cf",
                         HostFunctionMode::kStream,
                         CalcMode::kManual,
                         false,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false, true),
                                     FormulonErrorCode::kOk);
                           Recalc(*book.workbook);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                         }});
}

TEST(HostFunctionAsync, AsyncDestroyAfterFinalSkipsCancel) {
  RunAsyncCase(AsyncCase{"async_24_async_destroy_after_final_skips_cancel",
                         HostFunctionMode::kAsync,
                         CalcMode::kManual,
                         false,
                         {},
                         1U,
                         0U,
                         [](HostBook& book) {
                           Recalc(*book.workbook);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, true),
                                     FormulonErrorCode::kOk);
                           Recalc(*book.workbook);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                         }});
}

TEST(HostFunctionAsync, AsyncAutoReadDrainsFinalForCf) {
  RunAsyncCase(AsyncCase{"async_25_async_auto_read_drains_final_for_cf",
                         HostFunctionMode::kAsync,
                         CalcMode::kAuto,
                         false,
                         {},
                         1U,
                         0U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, true),
                                     FormulonErrorCode::kOk);
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                           EXPECT_TRUE(EvaluateCf(*book.workbook, "HOSTTEST(1)"));
                         }});
}

TEST(HostFunctionAsync, StreamAutoReadDrainsPartial) {
  RunAsyncCase(AsyncCase{"async_26_stream_auto_read_drains_partial",
                         HostFunctionMode::kStream,
                         CalcMode::kAuto,
                         false,
                         {},
                         1U,
                         1U,
                         [](HostBook& book) {
                           ExpectError(ReadCell(*book.workbook, 4U, 3U), ErrorCode::Busy);
                           EXPECT_EQ(book.state.call_count(), 1U);
                           EXPECT_TRUE(book.workbook->has_pending_host_calls());
                           const Value value = Value::number(42.0);
                           EXPECT_EQ(PostValue(*book.workbook, book.state.token_at(0U), &value, false),
                                     FormulonErrorCode::kOk);
                           EXPECT_FALSE(book.workbook->has_pending_host_calls());
                           ExpectNumber(ReadCell(*book.workbook, 4U, 3U), 42.0);
                         }});
}

}  // namespace
}  // namespace formulon
