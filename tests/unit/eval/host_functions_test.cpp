#include "eval/host_functions.h"

#include <gtest/gtest.h>

#include <algorithm>
#include <cmath>
#include <cstddef>
#include <cstdint>
#include <deque>
#include <functional>
#include <initializer_list>
#include <iterator>
#include <limits>
#include <optional>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "calc_settings.h"
#include "eval/array_alloc.h"
#include "eval/function_registry.h"
#include "eval/host_call.h"
#include "eval/host_tokens.h"
#include "eval/recalc_engine.h"
#include "eval/recalc_reentry.h"
#include "eval/scheduler.h"
#include "eval/tail_array.h"
#include "io/future_functions.h"
#include "picture_table.h"
#include "utils/a1_ref.h"
#include "utils/arena.h"
#include "utils/error.h"
#include "utils/strings.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

HostCallOutcome ReturnOne(HostCall& call, void*) {
  return call.set_result_value(Value::number(1.0)) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostFunctionSpec MakeSpec(std::string name, std::size_t param_count = 0U) {
  HostFunctionSpec spec;
  spec.name = std::move(name);
  spec.callback = &ReturnOne;
  for (std::size_t i = 0; i < param_count; ++i) {
    spec.params.push_back(HostParamSpec{"p" + std::to_string(i), std::nullopt, HostParamKind::kValue, false});
  }
  return spec;
}

// Records every release: the user data it saw and whether it ran in the callback scope.
struct ReleaseLog {
  std::vector<int> ids;
  bool all_in_scope = true;
};

struct Tagged {
  ReleaseLog* log;
  int id;
};

void ReleaseTagged(void* data) {
  auto* tagged = static_cast<Tagged*>(data);
  tagged->log->ids.push_back(tagged->id);
  tagged->log->all_in_scope = tagged->log->all_in_scope && detail::in_engine_reentry_scope();
}

int g_null_releases = 0;
void CountNullRelease(void* data) {
  if (data == nullptr) {
    ++g_null_releases;
  }
}

void ReleaseTableEntries(HostFunctionTable& table) {
  for (auto& entry : table.detach_all()) {
    HostRegistration::destroy(entry->registration.release());
  }
}

class OwnedHostFunctionTable : public HostFunctionTable {
 public:
  ~OwnedHostFunctionTable() { ReleaseTableEntries(*this); }

  void release_all() { ReleaseTableEntries(*this); }
};

bool ReserveReservedName(std::string_view name) {
  return strings::case_insensitive_eq(name, "RESERVEDNAME");
}

// ---------------------------------------------------------------------------
// Registration
// ---------------------------------------------------------------------------

TEST(HostFunctionTable, FindsTheRegisteredSpellingIgnoringCase) {
  OwnedHostFunctionTable table;
  const std::uint64_t before = table.generation();
  auto added = table.add(MakeSpec("My.Fn_2"), default_registry());
  ASSERT_TRUE(added) << added.error().message();
  EXPECT_EQ(table.size(), 1U);
  EXPECT_GT(table.generation(), before);
  EXPECT_EQ(added.value()->spec.name, "My.Fn_2");
  for (const char* spelling : {"My.Fn_2", "MY.FN_2", "my.fn_2"}) {
    EXPECT_EQ(table.find(spelling), added.value()) << spelling;
  }
  // A storage-prefixed spelling is not a name.
  for (const char* spelling : {"_xludf.My.Fn_2", "_xll.MY.FN_2", "_XLFN.my.fn_2", "_xlfn._xlws.My.Fn_2"}) {
    EXPECT_EQ(table.find(spelling), nullptr) << spelling;
    const auto removed = table.detach(spelling);
    if (removed) {
      HostRegistration::destroy(removed.value()->registration.release());
    }
    ASSERT_FALSE(removed) << spelling;
    EXPECT_EQ(removed.error().code, FormulonErrorCode::kNotFound) << spelling;
  }
  EXPECT_EQ(table.size(), 1U);
  EXPECT_EQ(&table.at(0U), added.value());
  EXPECT_EQ(table.find("OTHER"), nullptr);
}

struct RefusalCase {
  const char* label;
  std::function<void(HostFunctionSpec&)> edit;
  FormulonErrorCode code;
};

TEST(HostFunctionTable, RefusesWithTheDocumentedCode) {
  const std::vector<RefusalCase> cases = {
      {"null callback", [](HostFunctionSpec& s) { s.callback = nullptr; }, FormulonErrorCode::kBindingNullPointer},
      {"null callback before a bad name",
       [](HostFunctionSpec& s) {
         s.callback = nullptr;
         s.name = "1X";
       },
       FormulonErrorCode::kBindingNullPointer},
      {"empty name", [](HostFunctionSpec& s) { s.name = ""; }, FormulonErrorCode::kInvalidArgument},
      {"leading digit", [](HostFunctionSpec& s) { s.name = "1ABC"; }, FormulonErrorCode::kInvalidArgument},
      {"leading underscore", [](HostFunctionSpec& s) { s.name = "_ABC"; }, FormulonErrorCode::kInvalidArgument},
      {"storage prefix", [](HostFunctionSpec& s) { s.name = "_xludf.ABC"; }, FormulonErrorCode::kInvalidArgument},
      {"hyphen", [](HostFunctionSpec& s) { s.name = "A-B"; }, FormulonErrorCode::kInvalidArgument},
      {"full-width underscore",
       [](HostFunctionSpec& s) {
         s.name =
             "\xEF\xBC\xBF"
             "ABC";
       },
       FormulonErrorCode::kInvalidArgument},
      {"leading backslash", [](HostFunctionSpec& s) { s.name = "\\ABC"; }, FormulonErrorCode::kInvalidArgument},
      {"full-width backslash",
       [](HostFunctionSpec& s) {
         s.name =
             "\xEF\xBC\xBC"
             "ABC";
       },
       FormulonErrorCode::kInvalidArgument},
      {"question mark", [](HostFunctionSpec& s) { s.name = "A?B"; }, FormulonErrorCode::kInvalidArgument},
      {"inner backslash", [](HostFunctionSpec& s) { s.name = "A\\B"; }, FormulonErrorCode::kInvalidArgument},
      {"byte order mark",
       [](HostFunctionSpec& s) {
         s.name =
             "A\xEF\xBB\xBF"
             "B";
       },
       FormulonErrorCode::kInvalidArgument},
      {"full-width question mark",
       [](HostFunctionSpec& s) {
         s.name =
             "A\xEF\xBC\x9F"
             "B";
       },
       FormulonErrorCode::kInvalidArgument},
      {"malformed UTF-8", [](HostFunctionSpec& s) { s.name = "A\xC3"; }, FormulonErrorCode::kInvalidArgument},
      {"ideographic space",
       [](HostFunctionSpec& s) {
         s.name =
             "A\xE3\x80\x80"
             "B";
       },
       FormulonErrorCode::kInvalidArgument},
      {"full-width A1 cell", [](HostFunctionSpec& s) { s.name = "\xEF\xBC\xA1\xEF\xBC\x91"; },
       FormulonErrorCode::kInvalidArgument},
      {"256 UTF-16 units",
       [](HostFunctionSpec& s) {
         s.name.clear();
         for (int i = 0; i < 128; ++i) {
           s.name += "\xF0\x9F\x98\x80";
         }
       },
       FormulonErrorCode::kInvalidArgument},
      {"A1 cell", [](HostFunctionSpec& s) { s.name = "AB12"; }, FormulonErrorCode::kInvalidArgument},
      {"R1C1 reference", [](HostFunctionSpec& s) { s.name = "R1C1"; }, FormulonErrorCode::kInvalidArgument},
      {"bare R", [](HostFunctionSpec& s) { s.name = "R"; }, FormulonErrorCode::kInvalidArgument},
      {"256 characters", [](HostFunctionSpec& s) { s.name = std::string(256U, 'X'); },
       FormulonErrorCode::kInvalidArgument},
      {"empty description", [](HostFunctionSpec& s) { s.description = std::string(); },
       FormulonErrorCode::kInvalidArgument},
      {"256 parameters", [](HostFunctionSpec& s) { s.params.resize(256U); }, FormulonErrorCode::kInvalidArgument},
      {"repeating group too large", [](HostFunctionSpec& s) { s.repeating_count = 3U; },
       FormulonErrorCode::kInvalidArgument},
      {"empty parameter description", [](HostFunctionSpec& s) { s.params[1].description = std::string(); },
       FormulonErrorCode::kInvalidArgument},
      {"parameter kind out of range", [](HostFunctionSpec& s) { s.params[0].kind = static_cast<HostParamKind>(3); },
       FormulonErrorCode::kInvalidArgument},
      {"required after optional", [](HostFunctionSpec& s) { s.params[0].optional = true; },
       FormulonErrorCode::kInvalidArgument},
      {"bad parameter on a taken name",
       [](HostFunctionSpec& s) {
         s.name = "SUM";
         s.repeating_count = 3U;
       },
       FormulonErrorCode::kInvalidArgument},
      {"eager built-in", [](HostFunctionSpec& s) { s.name = "sum"; }, FormulonErrorCode::kAlreadyExists},
      {"lazy built-in", [](HostFunctionSpec& s) { s.name = "IF"; }, FormulonErrorCode::kAlreadyExists},
      {"special form", [](HostFunctionSpec& s) { s.name = "LET"; }, FormulonErrorCode::kAlreadyExists},
      {"LAMBDA", [](HostFunctionSpec& s) { s.name = "Lambda"; }, FormulonErrorCode::kAlreadyExists},
      {"TRUE", [](HostFunctionSpec& s) { s.name = "TRUE"; }, FormulonErrorCode::kAlreadyExists},
      {"false", [](HostFunctionSpec& s) { s.name = "false"; }, FormulonErrorCode::kAlreadyExists},
      {"localized name", [](HostFunctionSpec& s) { s.name = "SUMME"; }, FormulonErrorCode::kAlreadyExists},
      {"full-width built-in", [](HostFunctionSpec& s) { s.name = "\xEF\xBC\xB3\xEF\xBC\xB5\xEF\xBC\xAD"; },
       FormulonErrorCode::kAlreadyExists},
      {"full-width TRUE", [](HostFunctionSpec& s) { s.name = "\xEF\xBC\xB4\xEF\xBC\xB2\xEF\xBC\xB5\xEF\xBC\xA5"; },
       FormulonErrorCode::kAlreadyExists},
      // сумм against ru-RU СУММ, länge against de-DE LÄNGE.
      {"lower-case Cyrillic localized name", [](HostFunctionSpec& s) { s.name = "\xD1\x81\xD1\x83\xD0\xBC\xD0\xBC"; },
       FormulonErrorCode::kAlreadyExists},
      {"lower-case accented localized name",
       [](HostFunctionSpec& s) {
         s.name =
             "l\xC3\xA4"
             "nge";
       },
       FormulonErrorCode::kAlreadyExists},
      {"full-width registered host function",
       [](HostFunctionSpec& s) { s.name = "\xEF\xBD\x94\xEF\xBD\x81\xEF\xBD\x8B\xEF\xBD\x85\xEF\xBD\x8E"; },
       FormulonErrorCode::kAlreadyExists},
      {"registered host function", [](HostFunctionSpec& s) { s.name = "taken"; }, FormulonErrorCode::kAlreadyExists},
      {"extra reservation", [](HostFunctionSpec& s) { s.name = "ReservedName"; }, FormulonErrorCode::kAlreadyExists},
  };
  for (const RefusalCase& c : cases) {
    OwnedHostFunctionTable table;
    ASSERT_TRUE(table.add(MakeSpec("TAKEN"), default_registry()));
    HostFunctionSpec spec = MakeSpec("FRESH", 2U);
    spec.repeating_count = 1U;
    c.edit(spec);
    const auto added = table.add(std::move(spec), default_registry(), &ReserveReservedName);
    ASSERT_FALSE(added) << c.label;
    EXPECT_EQ(added.error().code, c.code) << c.label;
    EXPECT_EQ(table.size(), 1U) << c.label;
  }
}

TEST(HostFunctionTable, AcceptsDefinedNameSpellingsVerbatim) {
  OwnedHostFunctionTable table;
  // Fé, Привет, 売上, MyФн, Отчёт.Сумма_1, Ñandú (NFD).
  for (const char* name :
       {"F\xC3\xA9", "\xD0\x9F\xD1\x80\xD0\xB8\xD0\xB2\xD0\xB5\xD1\x82", "\xE5\xA3\xB2\xE4\xB8\x8A",
        "My\xD0\xA4\xD0\xBD", "\xD0\x9E\xD1\x82\xD1\x87\xD1\x91\xD1\x82.\xD0\xA1\xD1\x83\xD0\xBC\xD0\xBC\xD0\xB0_1",
        "N\xCC\x83"
        "andu\xCC\x81"}) {
    auto added = table.add(MakeSpec(name), default_registry());
    ASSERT_TRUE(added) << name << ": " << added.error().message();
    EXPECT_EQ(added.value()->spec.name, name);
    EXPECT_EQ(table.find(name), added.value()) << name;
  }
}

TEST(HostFunctionTable, WideFoldTwinsCollideInBothDirections) {
  // Straße against STRASSE, and the reverse.
  for (const auto& pair : {std::pair<const char*, const char*>{"Stra\xC3\x9F"
                                                               "e",
                                                               "STRASSE"},
                           std::pair<const char*, const char*>{"STRASSE",
                                                               "Stra\xC3\x9F"
                                                               "e"}}) {
    OwnedHostFunctionTable table;
    auto first = table.add(MakeSpec(pair.first), default_registry());
    ASSERT_TRUE(first) << first.error().message();
    const auto twin = table.add(MakeSpec(pair.second), default_registry());
    ASSERT_FALSE(twin) << pair.second;
    EXPECT_EQ(twin.error().code, FormulonErrorCode::kAlreadyExists) << pair.second;
    EXPECT_EQ(table.find(pair.second), first.value()) << pair.second;
    EXPECT_EQ(table.find("strasse"), first.value());
    auto removed = table.detach(pair.second);
    ASSERT_TRUE(removed);
    HostRegistration::destroy(removed.value()->registration.release());
    EXPECT_EQ(table.size(), 0U);
  }
}

TEST(HostFunctionTable, DottedAndDotlessIAreDistinctNames) {
  OwnedHostFunctionTable table;
  auto dotted = table.add(MakeSpec("\xC4\xB0stanbul"), default_registry());  // İstanbul
  ASSERT_TRUE(dotted) << dotted.error().message();
  auto plain = table.add(MakeSpec("istanbul"), default_registry());
  ASSERT_TRUE(plain) << plain.error().message();
  auto dotless = table.add(MakeSpec("\xC4\xB1stanbul"), default_registry());  // ıstanbul
  ASSERT_TRUE(dotless) << dotless.error().message();
  EXPECT_EQ(table.find("ISTANBUL"), plain.value());
  EXPECT_EQ(table.find("\xC4\xB0STANBUL"), dotted.value());
  EXPECT_EQ(table.find("\xC4\xB1STANBUL"), dotless.value());
}

TEST(HostFunctionTable, AcceptsTheLimits) {
  OwnedHostFunctionTable table;
  EXPECT_TRUE(table.add(MakeSpec(std::string(255U, 'X'), 255U), default_registry()));
  std::string kana;
  for (int i = 0; i < 255; ++i) {
    kana += "\xE3\x81\x82";  // あ
  }
  EXPECT_TRUE(table.add(MakeSpec(kana), default_registry()));
  HostFunctionSpec optional_tail = MakeSpec("OPTIONALTAIL", 3U);
  optional_tail.params[1].optional = true;
  optional_tail.params[2].optional = true;
  optional_tail.description = std::string("adds");
  EXPECT_TRUE(table.add(std::move(optional_tail), default_registry()));
  EXPECT_EQ(table.size(), 3U);
}

TEST(HostFunctionTable, RefusedAddLeavesUserDataWithTheCaller) {
  ReleaseLog log;
  Tagged tagged{&log, 1};
  {
    OwnedHostFunctionTable table;
    HostFunctionSpec spec = MakeSpec("SUM");
    spec.user_data = &tagged;
    spec.free_user_data = &ReleaseTagged;
    EXPECT_FALSE(table.add(std::move(spec), default_registry()));
  }
  EXPECT_TRUE(log.ids.empty());
}

TEST(HostFunctionTable, ReleasesUserDataOnceInTheCallbackScope) {
  ReleaseLog log;
  Tagged a{&log, 1};
  Tagged b{&log, 2};
  Tagged c{&log, 3};
  Tagged d{&log, 4};
  {
    OwnedHostFunctionTable table;
    for (Tagged* t : {&a, &b, &c, &d}) {
      HostFunctionSpec spec = MakeSpec("REL_" + std::to_string(t->id));
      spec.user_data = t;
      spec.free_user_data = &ReleaseTagged;
      ASSERT_TRUE(table.add(std::move(spec), default_registry()));
    }
    auto removed = table.detach("rel_2");
    ASSERT_TRUE(removed);
    HostRegistration::destroy(removed.value()->registration.release());
    EXPECT_EQ(log.ids, (std::vector<int>{2}));
    const auto missing = table.detach("REL_2");
    if (missing) {
      HostRegistration::destroy(missing.value()->registration.release());
    }
    ASSERT_FALSE(missing);
    EXPECT_EQ(missing.error().code, FormulonErrorCode::kNotFound);
    table.release_all();
    ASSERT_EQ(log.ids.size(), 4U);
    std::sort(log.ids.begin() + 1, log.ids.end());
    EXPECT_EQ(log.ids, (std::vector<int>{2, 1, 3, 4}));
    EXPECT_EQ(table.size(), 0U);
    HostFunctionSpec spec = MakeSpec("REL_1");
    spec.user_data = &a;
    spec.free_user_data = &ReleaseTagged;
    ASSERT_TRUE(table.add(std::move(spec), default_registry()));
  }
  EXPECT_EQ(log.ids, (std::vector<int>{2, 1, 3, 4, 1}));
  EXPECT_TRUE(log.all_in_scope);
  EXPECT_FALSE(detail::in_engine_reentry_scope());
}

TEST(HostFunctionTable, ReleasesNullUserData) {
  g_null_releases = 0;
  {
    OwnedHostFunctionTable table;
    HostFunctionSpec spec = MakeSpec("NULLDATA");
    spec.free_user_data = &CountNullRelease;
    ASSERT_TRUE(table.add(std::move(spec), default_registry()));
  }
  EXPECT_EQ(g_null_releases, 1);
}

TEST(HostFunctionTable, GenerationAndIds) {
  OwnedHostFunctionTable table;
  const std::uint64_t g0 = table.generation();
  EXPECT_TRUE(table.detach_all().empty());
  EXPECT_EQ(table.generation(), g0);
  auto first = table.add(MakeSpec("A"), default_registry());
  ASSERT_TRUE(first);
  const std::uint64_t first_id = first.value()->id;
  auto removed = table.detach("A");
  ASSERT_TRUE(removed);
  HostRegistration::destroy(removed.value()->registration.release());
  auto second = table.add(MakeSpec("A"), default_registry());
  ASSERT_TRUE(second);
  EXPECT_GT(second.value()->id, first_id);
  const std::uint64_t g1 = table.generation();
  table.release_all();
  EXPECT_GT(table.generation(), g1);
}

TEST(HostFunctionTable, EntriesKeepTheirAddressAndStrings) {
  OwnedHostFunctionTable table;
  HostFunctionSpec spec = MakeSpec("STABLE", 1U);
  spec.description = std::string("a description long enough to live on the heap");
  auto added = table.add(std::move(spec), default_registry());
  ASSERT_TRUE(added);
  const HostFunctionEntry* entry = added.value();
  const char* description = entry->spec.description->data();
  const char* param_name = entry->spec.params[0].name.data();
  for (int i = 0; i < 64; ++i) {
    ASSERT_TRUE(table.add(MakeSpec("MORE" + std::to_string(i)), default_registry()));
  }
  EXPECT_EQ(table.find("STABLE"), entry);
  EXPECT_EQ(entry->spec.description->data(), description);
  EXPECT_EQ(entry->spec.params[0].name.data(), param_name);
}

TEST(HostFunctionTable, StripsOneStoragePrefix) {
  EXPECT_EQ(strip_storage_prefix("foo"), "foo");
  EXPECT_EQ(strip_storage_prefix("_xlfn._xlws.foo"), "foo");
  EXPECT_EQ(strip_storage_prefix("_XLFN.foo"), "foo");
  EXPECT_EQ(strip_storage_prefix("_xll.a.b"), "a.b");
  EXPECT_EQ(strip_storage_prefix("_XlUdF.Foo"), "Foo");
  EXPECT_EQ(strip_storage_prefix("_xlfn._xludf.x"), "_xludf.x");
  EXPECT_EQ(strip_storage_prefix("_xludf."), "_xludf.");
  EXPECT_EQ(strip_storage_prefix("_xlws.foo"), "_xlws.foo");
  EXPECT_EQ(strip_storage_prefix("_xlfn._xlws."), "_xlfn._xlws.");
  EXPECT_EQ(strip_storage_prefix("_XLFN._XLWS."), "_XLFN._XLWS.");
  EXPECT_EQ(strip_storage_prefix("_xlfn."), "_xlfn.");
}

TEST(HostFunctionTable, EntryServesItsMetadata) {
  OwnedHostFunctionTable table;
  HostFunctionSpec spec = MakeSpec("META", 3U);
  spec.params[0].description = std::string("first");
  spec.params[1].kind = HostParamKind::kArray;
  spec.params[2].kind = HostParamKind::kReference;
  spec.params[2].optional = true;
  spec.repeating_count = 1U;
  spec.recalc_always = true;
  auto added = table.add(std::move(spec), default_registry());
  ASSERT_TRUE(added);
  const HostFunctionSpec& stored = added.value()->spec;
  EXPECT_EQ(stored.param_count(), 3U);
  EXPECT_EQ(stored.repeating_count, 1U);
  EXPECT_EQ(stored.min_arity(), 2U);
  EXPECT_EQ(stored.max_arity(), 255U);
  EXPECT_TRUE(stored.recalc_always);
  EXPECT_FALSE(stored.thread_safe);
  ASSERT_EQ(stored.params.size(), 3U);
  EXPECT_EQ(stored.params[0].name, "p0");
  EXPECT_EQ(stored.params[0].description, std::optional<std::string>("first"));
  EXPECT_EQ(stored.params[1].description, std::nullopt);
  EXPECT_EQ(stored.params[1].kind, HostParamKind::kArray);
  EXPECT_FALSE(stored.params[1].optional);
  EXPECT_EQ(stored.params[2].kind, HostParamKind::kReference);
  EXPECT_TRUE(stored.params[2].optional);
}

TEST(HostFunctionTable, ArityWithoutRepeatingGroup) {
  HostFunctionSpec spec = MakeSpec("F", 3U);
  spec.params[2].optional = true;
  EXPECT_EQ(spec.min_arity(), 2U);
  EXPECT_EQ(spec.max_arity(), 3U);
  EXPECT_FALSE(spec.accepts_arg_count(1U));
  EXPECT_TRUE(spec.accepts_arg_count(2U));
  EXPECT_TRUE(spec.accepts_arg_count(3U));
  EXPECT_FALSE(spec.accepts_arg_count(4U));
  const HostFunctionSpec none = MakeSpec("G");
  EXPECT_EQ(none.min_arity(), 0U);
  EXPECT_EQ(none.max_arity(), 0U);
  EXPECT_TRUE(none.accepts_arg_count(0U));
  EXPECT_FALSE(none.accepts_arg_count(1U));
}

TEST(HostFunctionTable, ArityWithRepeatingGroupStopsAt255) {
  struct Case {
    std::size_t params;
    std::uint32_t repeating;
    std::uint32_t max;
  };
  for (const Case& c : {Case{3U, 2U, 255U}, Case{4U, 2U, 254U}, Case{3U, 3U, 255U}, Case{1U, 1U, 255U},
                        Case{255U, 5U, 255U}, Case{10U, 4U, 254U}}) {
    HostFunctionSpec spec = MakeSpec("F", c.params);
    spec.repeating_count = c.repeating;
    EXPECT_EQ(spec.max_arity(), c.max) << c.params << "/" << c.repeating;
    EXPECT_TRUE(spec.accepts_arg_count(c.max));
    EXPECT_FALSE(spec.accepts_arg_count(c.max + 1U));
  }
  HostFunctionSpec spec = MakeSpec("F", 3U);
  spec.repeating_count = 2U;
  spec.params[0].kind = HostParamKind::kReference;
  spec.params[1].kind = HostParamKind::kArray;
  EXPECT_TRUE(spec.accepts_arg_count(5U));
  EXPECT_FALSE(spec.accepts_arg_count(4U));
  EXPECT_EQ(spec.param_kind(0U), HostParamKind::kReference);
  EXPECT_EQ(spec.param_kind(3U), HostParamKind::kArray);
  EXPECT_EQ(spec.param_kind(4U), HostParamKind::kValue);
  EXPECT_EQ(spec.param_kind(5U), HostParamKind::kArray);
}

// ---------------------------------------------------------------------------
// HostCall setters
// ---------------------------------------------------------------------------

FormulonErrorCode ValueCode(const Value& v) {
  HostCall call(nullptr, 0U, std::nullopt, nullptr);
  const auto set = call.set_result_value(v);
  EXPECT_EQ(call.has_result(), static_cast<bool>(set));
  return set ? FormulonErrorCode::kOk : set.error().code;
}

TEST(HostCall, ScalarResultBoundaries) {
  const std::string at_cap(32767U, 'a');
  const std::string over_cap(32768U, 'a');
  EXPECT_EQ(ValueCode(Value::number(1.5)), FormulonErrorCode::kOk);
  EXPECT_EQ(ValueCode(Value::blank()), FormulonErrorCode::kOk);
  EXPECT_EQ(ValueCode(Value::boolean(true)), FormulonErrorCode::kOk);
  EXPECT_EQ(ValueCode(Value::error(ErrorCode::Div0)), FormulonErrorCode::kOk);
  EXPECT_EQ(ValueCode(Value::text(at_cap)), FormulonErrorCode::kOk);
  EXPECT_EQ(ValueCode(Value::text(over_cap)), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ValueCode(Value::number(std::numeric_limits<double>::quiet_NaN())), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ValueCode(Value::number(std::numeric_limits<double>::infinity())), FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ValueCode(Value::error(static_cast<ErrorCode>(std::size(kErrorTable)))),
            FormulonErrorCode::kInvalidArgument);
  EXPECT_EQ(ValueCode(Value::picture(PicturePayload{1U, 1U}, 0U)), FormulonErrorCode::kInvalidArgument);
  Arena arena;
  Value* buffer = nullptr;
  const ArrayValue* array = allocate_array_value(1U, 1U, arena, buffer, kMaxDerivedArrayCells);
  ASSERT_NE(array, nullptr);
  buffer[0] = Value::number(1.0);
  EXPECT_EQ(ValueCode(Value::array(array)), FormulonErrorCode::kInvalidArgument);
}

TEST(HostCall, ScalarResultIsCopiedAndSetOnce) {
  HostCall call(nullptr, 0U, std::nullopt, nullptr);
  std::string text = "hello";
  ASSERT_TRUE(call.set_result_value(Value::text(text)));
  text = "XXXXX";
  ASSERT_EQ(call.result_cells().size(), 1U);
  EXPECT_EQ(call.result_cells()[0].as_text(), "hello");
  EXPECT_FALSE(call.result_is_array());
  const auto again = call.set_result_value(Value::number(1.0));
  ASSERT_FALSE(again);
  EXPECT_EQ(again.error().code, FormulonErrorCode::kPreconditionFailed);
  const auto array_again = call.set_result_array(0U, 0U, nullptr);
  ASSERT_FALSE(array_again);
  EXPECT_EQ(array_again.error().code, FormulonErrorCode::kPreconditionFailed);
}

TEST(HostCall, NegativeZeroIsStoredAsZero) {
  HostCall call(nullptr, 0U, std::nullopt, nullptr);
  ASSERT_TRUE(call.set_result_value(Value::number(-0.0)));
  EXPECT_FALSE(std::signbit(call.result_cells()[0].as_number()));
}

TEST(HostCall, ArrayResultBoundaries) {
  struct Case {
    std::uint32_t rows;
    std::uint32_t cols;
    FormulonErrorCode code;
  };
  const FormulonErrorCode ok = FormulonErrorCode::kOk;
  const FormulonErrorCode invalid = FormulonErrorCode::kInvalidArgument;
  const FormulonErrorCode resource = FormulonErrorCode::kSecurityResourceLimit;
  for (const Case& c : {Case{a1::kMaxRows + 1U, 1U, invalid}, Case{1U, a1::kMaxCols + 1U, invalid},
                        Case{a1::kMaxRows + 1U, a1::kMaxCols, invalid}, Case{4096U, 4097U, resource}, Case{2U, 3U, ok},
                        Case{0U, 0U, ok}, Case{0U, 5U, ok}}) {
    HostCall call(nullptr, 0U, std::nullopt, nullptr);
    // Shapes that pass the checks are given a buffer only when they hold elements.
    std::vector<Value> buffer(c.code == ok ? static_cast<std::size_t>(c.rows) * c.cols : 0U, Value::blank());
    const auto set = call.set_result_array(c.rows, c.cols, buffer.empty() ? nullptr : buffer.data());
    EXPECT_EQ(set ? ok : set.error().code, c.code) << c.rows << "x" << c.cols;
    EXPECT_EQ(call.has_result(), c.code == ok) << c.rows << "x" << c.cols;
  }
  const std::string a = "a";
  const std::string b = "bb";
  const Value good[] = {Value::text(a), Value::number(-0.0), Value::text(b), Value::blank()};
  HostCall call(nullptr, 0U, std::nullopt, nullptr);
  ASSERT_TRUE(call.set_result_array(2U, 2U, good));
  EXPECT_TRUE(call.result_is_array());
  EXPECT_EQ(call.result_rows(), 2U);
  EXPECT_EQ(call.result_cols(), 2U);
  EXPECT_EQ(call.result_cells()[0].as_text(), "a");
  EXPECT_FALSE(std::signbit(call.result_cells()[1].as_number()));
  EXPECT_EQ(call.result_cells()[2].as_text(), "bb");
  const Value bad[] = {Value::number(1.0), Value::number(std::numeric_limits<double>::infinity())};
  HostCall refused(nullptr, 0U, std::nullopt, nullptr);
  const auto set = refused.set_result_array(1U, 2U, bad);
  ASSERT_FALSE(set);
  EXPECT_EQ(set.error().code, FormulonErrorCode::kInvalidArgument);
  EXPECT_FALSE(refused.has_result());
  EXPECT_TRUE(refused.result_cells().empty());
}

// ---------------------------------------------------------------------------
// call_host_function
// ---------------------------------------------------------------------------

// What the callback saw on each call. Argument values point into `values`, copied during the call, because the
// engine's argument storage lives only as long as the callback.
struct Seen {
  std::vector<std::vector<HostArg>> args;
  std::deque<std::vector<Value>> values;
  bool in_scope = true;
  std::optional<HostCaller> caller;
};

// Sums the numbers of every VALUE / ARRAY argument; records what it saw.
HostCallOutcome SumAndRecord(HostCall& call, void* data) {
  auto& seen = *static_cast<Seen*>(data);
  seen.in_scope = seen.in_scope && detail::in_engine_reentry_scope();
  seen.caller = call.caller();
  std::vector<HostArg> args;
  double sum = 0.0;
  for (std::uint32_t i = 0; i < call.arg_count(); ++i) {
    const HostArg& arg = call.arg(i);
    args.push_back(arg);
    if (arg.values != nullptr) {
      seen.values.emplace_back(arg.values, arg.values + static_cast<std::size_t>(arg.rows) * arg.cols);
      args.back().values = seen.values.back().data();
    }
    for (std::uint32_t k = 0; k < arg.rows * arg.cols; ++k) {
      if (arg.values[k].is_number()) {
        sum += arg.values[k].as_number();
      }
    }
  }
  seen.args.push_back(std::move(args));
  return call.set_result_value(Value::number(sum)) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

// Returns its first argument as it is.
HostCallOutcome Echo(HostCall& call, void*) {
  return call.set_result_value(call.arg(0U).values[0]) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostCallOutcome FailWithMessage(HostCall& call, void* data) {
  ++*static_cast<int*>(data);
  call.set_error_message("bad input");
  return HostCallOutcome::kFailed;
}

HostCallOutcome OkWithoutResult(HostCall&, void*) {
  return HostCallOutcome::kOk;
}

HostCallOutcome EmptyArray(HostCall& call, void*) {
  return call.set_result_array(0U, 0U, nullptr) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

// A 2x2 array whose top-left is the first argument and the rest -1.
HostCallOutcome ArrayFromFirst(HostCall& call, void*) {
  const std::string label = "label";
  const Value cells[] = {call.arg(0U).values[0], Value::number(-1.0), Value::text(label), Value::number(-1.0)};
  return call.set_result_array(2U, 2U, cells) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

HostFunctionSpec CallSpec(HostFunctionCallback callback, void* data, std::vector<HostParamKind> kinds) {
  HostFunctionSpec spec;
  spec.name = "HOSTFN";
  spec.callback = callback;
  spec.user_data = data;
  for (HostParamKind kind : kinds) {
    spec.params.push_back(HostParamSpec{"p", std::nullopt, kind, false});
  }
  return spec;
}

testing::AssertionResult CallRegisteredHostFunction(const HostFunctionSpec& spec, const HostInput* inputs,
                                                    std::uint32_t input_count, const std::optional<HostCaller>& caller,
                                                    const PictureTable* pictures, Arena& arena,
                                                    HostCallResult& result) {
  OwnedHostFunctionTable table;
  const auto added = table.add(spec, default_registry());
  if (!added) {
    return testing::AssertionFailure() << added.error().message();
  }
  const HostFunctionEntry* entry = table.find(spec.name);
  if (entry == nullptr) {
    return testing::AssertionFailure() << "registered host function not found: " << spec.name;
  }
  HostTokenStore tokens;
  result = call_host_function(*entry, false, inputs, input_count, caller, pictures, tokens, false, arena);
  return testing::AssertionSuccess();
}

HostInput Scalar(Value v) {
  HostInput in;
  in.kind = HostInputKind::kValue;
  in.value = Shaped{v, nullptr};
  return in;
}

HostInput Dense(Arena& arena, std::uint32_t rows, std::uint32_t cols, double first) {
  Value* buffer = nullptr;
  const ArrayValue* array = allocate_array_value(rows, cols, arena, buffer, kMaxDerivedArrayCells);
  for (std::uint32_t i = 0; i < rows * cols; ++i) {
    buffer[i] = Value::number(first + i);
  }
  return Scalar(Value::array(array));
}

// A whole column whose populated head holds `head` numbers starting at `first`.
HostInput WholeColumn(Arena& arena, std::uint32_t head, double first) {
  Value* cells = head == 0U ? nullptr : arena.create_array<Value>(head);
  for (std::uint32_t i = 0; i < head; ++i) {
    cells[i] = Value::number(first + i);
  }
  Value* tail = arena.create_array<Value>(1U);
  tail[0] = Value::blank();
  HostInput in;
  in.kind = HostInputKind::kValue;
  in.value.tail_array = make_tail_array(arena, a1::kMaxRows, 1U, head, TailAxis::kRows, cells, tail, true);
  return in;
}

double At(const Value& array, std::uint32_t r, std::uint32_t c) {
  return array.as_array_cells()[static_cast<std::size_t>(r) * array.as_array_cols() + c].as_number();
}

TEST(HostCall, ScalarArgumentsCallOnce) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
  const HostInput inputs[] = {Scalar(Value::number(2.0)), Scalar(Value::number(3.0))};
  const HostCaller caller{1U, 4U, 7U};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, caller, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_number());
  EXPECT_EQ(result.value.as_number(), 5.0);
  EXPECT_EQ(result.calls, 1U);
  EXPECT_EQ(result.failures, 0U);
  EXPECT_TRUE(seen.in_scope);
  ASSERT_TRUE(seen.caller.has_value());
  EXPECT_EQ(seen.caller->row, 4U);
  EXPECT_EQ(seen.args[0][0].kind, HostArgKind::kValue);
  EXPECT_FALSE(detail::in_engine_reentry_scope());
}

TEST(HostCall, MissingParametersArePassedAsOmitted) {
  Arena arena;
  Seen seen;
  HostFunctionSpec spec =
      CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kArray, HostParamKind::kReference});
  spec.params[1].optional = true;
  spec.params[2].optional = true;
  HostInput inputs[] = {Scalar(Value::number(1.0)), HostInput{}};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  EXPECT_EQ(result.calls, 1U);
  ASSERT_EQ(seen.args[0].size(), 3U);
  EXPECT_EQ(seen.args[0][1].kind, HostArgKind::kOmitted);
  EXPECT_EQ(seen.args[0][2].kind, HostArgKind::kOmitted);
  EXPECT_EQ(seen.args[0][2].rows, 0U);
  EXPECT_FALSE(seen.caller.has_value());
}

TEST(HostCall, ValueParameterBroadcasts) {
  struct Case {
    const char* label;
    std::uint32_t a_rows, a_cols, b_rows, b_cols;
    std::uint32_t out_rows, out_cols, calls, na_cells;
  };
  const Case cases[] = {
      {"row with scalar-like 1x1", 1U, 3U, 1U, 1U, 1U, 3U, 3U, 0U},
      {"column by row", 3U, 1U, 1U, 2U, 3U, 2U, 6U, 0U},
      {"equal shapes", 2U, 2U, 2U, 2U, 2U, 2U, 4U, 0U},
      {"short rows", 2U, 2U, 3U, 1U, 3U, 2U, 4U, 2U},
      {"short both", 2U, 3U, 3U, 2U, 3U, 3U, 4U, 5U},
  };
  for (const Case& c : cases) {
    Arena arena;
    Seen seen;
    const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
    const HostInput inputs[] = {Dense(arena, c.a_rows, c.a_cols, 1.0), Dense(arena, c.b_rows, c.b_cols, 100.0)};
    HostCallResult result;
    ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
    ASSERT_TRUE(result.value.is_array()) << c.label;
    EXPECT_EQ(result.value.as_array_rows(), c.out_rows) << c.label;
    EXPECT_EQ(result.value.as_array_cols(), c.out_cols) << c.label;
    EXPECT_EQ(result.calls, c.calls) << c.label;
    std::uint32_t na = 0;
    for (std::uint32_t i = 0; i < c.out_rows * c.out_cols; ++i) {
      const Value& v = result.value.as_array_cells()[i];
      na += v.is_error() && v.as_error() == ErrorCode::NA ? 1U : 0U;
    }
    EXPECT_EQ(na, c.na_cells) << c.label;
    for (const auto& call_args : seen.args) {
      EXPECT_EQ(call_args[0].kind, HostArgKind::kValue) << c.label;
      EXPECT_EQ(call_args[0].rows, 1U) << c.label;
    }
  }
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
  const HostInput inputs[] = {Dense(arena, 3U, 1U, 1.0), Dense(arena, 1U, 2U, 10.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  EXPECT_EQ(At(result.value, 0U, 0U), 11.0);
  EXPECT_EQ(At(result.value, 2U, 1U), 14.0);
}

TEST(HostCall, OneByOneArrayStillLifts) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue});
  const HostInput inputs[] = {Dense(arena, 1U, 1U, 4.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 1U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_array());
  EXPECT_EQ(result.value.as_array_rows(), 1U);
  EXPECT_EQ(At(result.value, 0U, 0U), 4.0);
}

TEST(HostCall, WholeColumnLiftsOverItsPopulatedHead) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue});
  const HostInput inputs[] = {WholeColumn(arena, 3U, 1.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 1U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_array());
  EXPECT_EQ(result.value.as_array_rows(), 3U);
  EXPECT_EQ(result.value.as_array_cols(), 1U);
  EXPECT_EQ(result.calls, 3U);
  EXPECT_EQ(At(result.value, 2U, 0U), 3.0);

  Seen empty_seen;
  const HostFunctionSpec empty_spec = CallSpec(&SumAndRecord, &empty_seen, {HostParamKind::kValue});
  const HostInput empty[] = {WholeColumn(arena, 0U, 0.0)};
  HostCallResult none;
  ASSERT_TRUE(CallRegisteredHostFunction(empty_spec, empty, 1U, std::nullopt, nullptr, arena, none));
  ASSERT_TRUE(none.value.is_error());
  EXPECT_EQ(none.value.as_error(), ErrorCode::Calc);
  EXPECT_EQ(none.calls, 0U);
}

TEST(HostCall, ArrayParameterIsPassedWhole) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kArray, HostParamKind::kArray});
  const HostInput inputs[] = {Dense(arena, 2U, 3U, 1.0), WholeColumn(arena, 2U, 10.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_number());
  EXPECT_EQ(result.value.as_number(), 21.0 + 21.0);
  EXPECT_EQ(result.calls, 1U);
  EXPECT_EQ(seen.args[0][0].kind, HostArgKind::kArray);
  EXPECT_EQ(seen.args[0][0].rows, 2U);
  EXPECT_EQ(seen.args[0][0].cols, 3U);
  EXPECT_EQ(seen.args[0][1].rows, 2U);
  EXPECT_EQ(seen.args[0][1].cols, 1U);
}

TEST(HostCall, ReferenceArguments) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kReference});
  const HostArea areas[2] = {};
  HostInput ref;
  ref.kind = HostInputKind::kReference;
  ref.areas = areas;
  ref.area_count = 2U;
  HostCallResult passed;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &ref, 1U, std::nullopt, nullptr, arena, passed));
  EXPECT_EQ(passed.calls, 1U);
  EXPECT_EQ(seen.args[0][0].kind, HostArgKind::kReference);
  EXPECT_EQ(seen.args[0][0].areas, areas);
  EXPECT_EQ(seen.args[0][0].area_count, 2U);

  const HostInput error = Scalar(Value::error(ErrorCode::Div0));
  HostCallResult propagated;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &error, 1U, std::nullopt, nullptr, arena, propagated));
  ASSERT_TRUE(propagated.value.is_error());
  EXPECT_EQ(propagated.value.as_error(), ErrorCode::Div0);
  EXPECT_EQ(propagated.calls, 0U);

  const HostInput number = Scalar(Value::number(1.0));
  HostCallResult refused;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &number, 1U, std::nullopt, nullptr, arena, refused));
  ASSERT_TRUE(refused.value.is_error());
  EXPECT_EQ(refused.value.as_error(), ErrorCode::Value);
  EXPECT_EQ(refused.calls, 0U);
}

TEST(HostCall, MultiAreaValueIsValueError) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kArray});
  HostInput multi;
  multi.kind = HostInputKind::kMultiArea;
  const HostInput inputs[] = {Scalar(Value::number(1.0)), multi};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_error());
  EXPECT_EQ(result.value.as_error(), ErrorCode::Value);
  EXPECT_EQ(result.calls, 0U);
}

TEST(HostCall, ErrorValuesReachTheCallback) {
  Arena arena;
  const HostFunctionSpec spec = CallSpec(&Echo, nullptr, {HostParamKind::kValue});
  const HostInput input = Scalar(Value::error(ErrorCode::Div0));
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &input, 1U, std::nullopt, nullptr, arena, result));
  EXPECT_EQ(result.calls, 1U);
  ASSERT_TRUE(result.value.is_error());
  EXPECT_EQ(result.value.as_error(), ErrorCode::Div0);
}

TEST(HostCall, FailedCallsAreValueErrors) {
  Arena arena;
  int failures = 0;
  const HostFunctionSpec spec = CallSpec(&FailWithMessage, &failures, {HostParamKind::kValue});
  const HostInput lifted = Dense(arena, 1U, 3U, 1.0);
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &lifted, 1U, std::nullopt, nullptr, arena, result));
  EXPECT_EQ(failures, 3);
  EXPECT_EQ(result.calls, 3U);
  EXPECT_EQ(result.failures, 3U);
  EXPECT_EQ(result.first_failure_message, "bad input");
  ASSERT_TRUE(result.value.is_array());
  for (std::uint32_t i = 0; i < 3U; ++i) {
    EXPECT_EQ(result.value.as_array_cells()[i].as_error(), ErrorCode::Value);
  }
  const HostFunctionSpec silent = CallSpec(&OkWithoutResult, nullptr, {});
  HostCallResult no_result;
  ASSERT_TRUE(CallRegisteredHostFunction(silent, nullptr, 0U, std::nullopt, nullptr, arena, no_result));
  ASSERT_TRUE(no_result.value.is_error());
  EXPECT_EQ(no_result.value.as_error(), ErrorCode::Value);
  EXPECT_EQ(no_result.failures, 1U);
  EXPECT_TRUE(no_result.first_failure_message.empty());
}

// Tries an array over the element cap; `user_data` non-null reports kOk anyway.
HostCallOutcome OverCap(HostCall& call, void* data) {
  const auto set = call.set_result_array(4096U, 4097U, nullptr);
  return set || data != nullptr ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

TEST(HostCall, RefusedResultIsValueError) {
  Arena arena;
  int report_ok = 1;
  for (void* data : {static_cast<void*>(nullptr), static_cast<void*>(&report_ok)}) {
    const HostFunctionSpec spec = CallSpec(&OverCap, data, {});
    HostCallResult result;
    ASSERT_TRUE(CallRegisteredHostFunction(spec, nullptr, 0U, std::nullopt, nullptr, arena, result));
    ASSERT_TRUE(result.value.is_error());
    EXPECT_EQ(result.value.as_error(), ErrorCode::Value);
    EXPECT_EQ(result.failures, 1U);
  }
}

TEST(HostCall, ArrayResults) {
  Arena arena;
  const HostFunctionSpec empty_spec = CallSpec(&EmptyArray, nullptr, {});
  HostCallResult empty;
  ASSERT_TRUE(CallRegisteredHostFunction(empty_spec, nullptr, 0U, std::nullopt, nullptr, arena, empty));
  ASSERT_TRUE(empty.value.is_error());
  EXPECT_EQ(empty.value.as_error(), ErrorCode::Calc);

  const HostFunctionSpec spec = CallSpec(&ArrayFromFirst, nullptr, {HostParamKind::kValue});
  const HostInput scalar = Scalar(Value::number(7.0));
  HostCallResult whole;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &scalar, 1U, std::nullopt, nullptr, arena, whole));
  ASSERT_TRUE(whole.value.is_array());
  EXPECT_EQ(whole.value.as_array_rows(), 2U);
  EXPECT_EQ(At(whole.value, 0U, 0U), 7.0);
  EXPECT_EQ(whole.value.as_array_cells()[2].as_text(), "label");

  const HostInput lifted = Dense(arena, 1U, 3U, 1.0);
  HostCallResult top_left;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &lifted, 1U, std::nullopt, nullptr, arena, top_left));
  ASSERT_TRUE(top_left.value.is_array());
  EXPECT_EQ(top_left.value.as_array_rows(), 1U);
  EXPECT_EQ(top_left.value.as_array_cols(), 3U);
  EXPECT_EQ(At(top_left.value, 0U, 0U), 1.0);
  EXPECT_EQ(At(top_left.value, 0U, 2U), 3.0);
}

TEST(HostCall, TextCapCountsSurrogatePairs) {
  std::string emoji;
  for (std::uint32_t i = 0; i < 16384U; ++i) {
    emoji += "\xF0\x9F\x98\x80";
  }
  EXPECT_EQ(ValueCode(Value::text(emoji)), FormulonErrorCode::kInvalidArgument);
  std::string fits = emoji.substr(0U, emoji.size() - 4U);
  fits += "a";
  EXPECT_EQ(ValueCode(Value::text(fits)), FormulonErrorCode::kOk);
  const std::string huge(4U * 32767U + 1U, 'a');
  EXPECT_EQ(ValueCode(Value::text(huge)), FormulonErrorCode::kInvalidArgument);
}

TEST(HostCall, LambdaArgumentIsValueError) {
  Arena arena;
  for (HostParamKind kind : {HostParamKind::kValue, HostParamKind::kArray}) {
    Seen seen;
    const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {kind});
    const HostInput lambda = Scalar(Value::lambda(nullptr));
    HostCallResult result;
    ASSERT_TRUE(CallRegisteredHostFunction(spec, &lambda, 1U, std::nullopt, nullptr, arena, result));
    ASSERT_TRUE(result.value.is_error());
    EXPECT_EQ(result.value.as_error(), ErrorCode::Value);
    EXPECT_EQ(result.calls, 0U);
  }
}

// Returns the picture `user_data` points at.
HostCallOutcome ReturnPicture(HostCall& call, void* data) {
  return call.set_result_value(*static_cast<const Value*>(data)) ? HostCallOutcome::kOk : HostCallOutcome::kFailed;
}

TEST(HostCall, PictureResultTakesTheWorkbookMedia) {
  PictureTable pictures;
  const std::uint32_t media = pictures.add_media_at(0U, MediaKey{3U, 7U});
  const std::uint32_t id = pictures.add_entry(media, std::nullopt);
  // The media id the callback gives is replaced by the table's.
  Value picture = Value::picture(PicturePayload{id, media + 100U}, 0U);
  Arena arena;
  const HostFunctionSpec spec = CallSpec(&ReturnPicture, &picture, {});
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, nullptr, 0U, std::nullopt, &pictures, arena, result));
  ASSERT_TRUE(result.value.is_picture());
  EXPECT_EQ(result.value.as_picture().picture_id, id);
  EXPECT_EQ(result.value.as_picture().media_id, media);
  EXPECT_EQ(result.failures, 0U);

  Value unknown = Value::picture(PicturePayload{id + 1U, media}, 0U);
  const HostFunctionSpec unknown_spec = CallSpec(&ReturnPicture, &unknown, {});
  HostCallResult refused;
  ASSERT_TRUE(CallRegisteredHostFunction(unknown_spec, nullptr, 0U, std::nullopt, &pictures, arena, refused));
  ASSERT_TRUE(refused.value.is_error());
  EXPECT_EQ(refused.value.as_error(), ErrorCode::Value);
}

TEST(HostCall, LiftedValueBesideAnArrayParameter) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kArray});
  const HostInput inputs[] = {Dense(arena, 1U, 3U, 1.0), Dense(arena, 2U, 2U, 10.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_array());
  EXPECT_EQ(result.value.as_array_rows(), 1U);
  EXPECT_EQ(result.value.as_array_cols(), 3U);
  EXPECT_EQ(result.calls, 3U);
  for (std::uint32_t c = 0; c < 3U; ++c) {
    EXPECT_EQ(At(result.value, 0U, c), 1.0 + c + 46.0) << c;
  }
  for (const auto& call_args : seen.args) {
    EXPECT_EQ(call_args[1].kind, HostArgKind::kArray);
    EXPECT_EQ(call_args[1].rows, 2U);
    EXPECT_EQ(call_args[1].cols, 2U);
  }
}

TEST(HostCall, WholeColumnSuppliesItsTailBesideALongerArray) {
  // Past its populated head a whole column reads blank, whatever the head's length.
  for (std::uint32_t head : {1U, 2U}) {
    Arena arena;
    Seen seen;
    const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
    const HostInput inputs[] = {WholeColumn(arena, head, 1.0), Dense(arena, 5U, 1U, 100.0)};
    HostCallResult result;
    ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
    ASSERT_TRUE(result.value.is_array()) << head;
    EXPECT_EQ(result.value.as_array_rows(), 5U) << head;
    EXPECT_EQ(result.value.as_array_cols(), 1U) << head;
    EXPECT_EQ(result.calls, 5U) << head;
    for (std::uint32_t r = 0; r < 5U; ++r) {
      const double column = r < head ? 1.0 + r : 0.0;
      EXPECT_EQ(At(result.value, r, 0U), column + 100.0 + r) << head << " row " << r;
      EXPECT_EQ(seen.args[r][0].values[0].is_blank(), r >= head) << head << " row " << r;
    }
  }
  // A one-row operand still stretches across the column's head.
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
  const HostInput inputs[] = {WholeColumn(arena, 3U, 1.0), Dense(arena, 1U, 2U, 10.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_array());
  EXPECT_EQ(result.value.as_array_rows(), 3U);
  EXPECT_EQ(result.value.as_array_cols(), 2U);
  EXPECT_EQ(At(result.value, 2U, 1U), 3.0 + 11.0);
}

TEST(HostCall, EmptyHeadArrayArgumentIsOneBlank) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kArray});
  const HostInput empty = WholeColumn(arena, 0U, 0.0);
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, &empty, 1U, std::nullopt, nullptr, arena, result));
  EXPECT_EQ(result.calls, 1U);
  ASSERT_EQ(seen.args.size(), 1U);
  EXPECT_EQ(seen.args[0][0].kind, HostArgKind::kArray);
  EXPECT_EQ(seen.args[0][0].rows, 1U);
  EXPECT_EQ(seen.args[0][0].cols, 1U);
  EXPECT_TRUE(seen.args[0][0].values[0].is_blank());
}

TEST(HostCall, EmptyHeadWholeColumnBesideALongerArraySuppliesBlanks) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
  const HostInput inputs[] = {WholeColumn(arena, 0U, 0.0), Dense(arena, 3U, 1U, 10.0)};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_array());
  EXPECT_EQ(result.value.as_array_rows(), 3U);
  EXPECT_EQ(result.value.as_array_cols(), 1U);
  EXPECT_EQ(result.calls, 3U);
  for (std::uint32_t r = 0; r < 3U; ++r) {
    EXPECT_EQ(At(result.value, r, 0U), 10.0 + r) << r;
    EXPECT_TRUE(seen.args[r][0].values[0].is_blank()) << r;
  }
}

TEST(HostCall, EmptyHeadWholeColumnAloneIsCalcError) {
  Arena arena;
  Seen seen;
  const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, {HostParamKind::kValue, HostParamKind::kValue});
  // A scalar beside it does not lift, so nothing sets the call shape.
  const HostInput inputs[] = {WholeColumn(arena, 0U, 0.0), Scalar(Value::number(1.0))};
  HostCallResult result;
  ASSERT_TRUE(CallRegisteredHostFunction(spec, inputs, 2U, std::nullopt, nullptr, arena, result));
  ASSERT_TRUE(result.value.is_error());
  EXPECT_EQ(result.value.as_error(), ErrorCode::Calc);
  EXPECT_EQ(result.calls, 0U);
  EXPECT_TRUE(seen.args.empty());
}

TEST(HostCall, ArgumentErrorsTakeTheFirstInOrder) {
  Arena arena;
  HostInput multi;
  multi.kind = HostInputKind::kMultiArea;
  const HostInput div0 = Scalar(Value::error(ErrorCode::Div0));
  const HostInput lambda = Scalar(Value::lambda(nullptr));
  struct Case {
    const char* label;
    std::vector<HostParamKind> kinds;
    std::vector<HostInput> inputs;
    ErrorCode expected;
  };
  const Case cases[] = {
      {"reference error first", {HostParamKind::kReference, HostParamKind::kValue}, {div0, multi}, ErrorCode::Div0},
      {"several areas first", {HostParamKind::kValue, HostParamKind::kReference}, {multi, div0}, ErrorCode::Value},
      {"lambda first", {HostParamKind::kValue, HostParamKind::kReference}, {lambda, div0}, ErrorCode::Value},
      {"reference error before lambda",
       {HostParamKind::kReference, HostParamKind::kValue},
       {div0, lambda},
       ErrorCode::Div0},
  };
  for (const Case& c : cases) {
    Seen seen;
    const HostFunctionSpec spec = CallSpec(&SumAndRecord, &seen, c.kinds);
    HostCallResult result;
    ASSERT_TRUE(CallRegisteredHostFunction(spec, c.inputs.data(), 2U, std::nullopt, nullptr, arena, result));
    ASSERT_TRUE(result.value.is_error()) << c.label;
    EXPECT_EQ(result.value.as_error(), c.expected) << c.label;
    EXPECT_EQ(result.calls, 0U) << c.label;
  }
}

// ---------------------------------------------------------------------------
// Workbook registration
// ---------------------------------------------------------------------------

TEST(HostFunctionTable, WorkbookRegistration) {
  ReleaseLog log;
  Tagged tagged{&log, 9};
  {
    Workbook wb = Workbook::create();
    HostFunctionSpec spec = MakeSpec("Mine");
    spec.user_data = &tagged;
    spec.free_user_data = &ReleaseTagged;
    const auto added = wb.add_host_function(std::move(spec));
    ASSERT_TRUE(added);
    EXPECT_EQ(added.value(), "Mine");
    EXPECT_EQ(added.value().data(), wb.host_function_at(0U)->spec.name.data());
    EXPECT_EQ(wb.host_function_count(), 1U);
    ASSERT_NE(wb.host_function_at(0U), nullptr);
    EXPECT_EQ(wb.host_function_at(0U)->spec.name, "Mine");
    EXPECT_EQ(wb.host_function_at(1U), nullptr);
    EXPECT_EQ(wb.find_host_function("MINE"), wb.host_function_at(0U));
    EXPECT_EQ(wb.find_host_function("_xludf.Mine"), nullptr);
    const auto prefixed = wb.remove_host_function("_xludf.Mine");
    ASSERT_FALSE(prefixed);
    EXPECT_EQ(prefixed.error().code, FormulonErrorCode::kNotFound);
    const auto again = wb.add_host_function(MakeSpec("mine"));
    ASSERT_FALSE(again);
    EXPECT_EQ(again.error().code, FormulonErrorCode::kAlreadyExists);
    EXPECT_EQ(wb.host_functions().size(), 1U);

    const auto future = wb.add_host_function(MakeSpec("XLOOKUP"));
    ASSERT_FALSE(future);
    EXPECT_EQ(future.error().code, FormulonErrorCode::kAlreadyExists);
    const auto absent = wb.remove_host_function("NOPE");
    ASSERT_FALSE(absent);
    EXPECT_EQ(absent.error().code, FormulonErrorCode::kNotFound);
    EXPECT_TRUE(log.ids.empty());
  }
  EXPECT_EQ(log.ids, (std::vector<int>{9}));
}

TEST(HostFunctionTable, MoveAssignmentReleasesDestinationRegistration) {
  ReleaseLog log;
  Tagged source_tag{&log, 1};
  Tagged destination_tag{&log, 2};
  {
    Workbook source = Workbook::create();
    Workbook destination = Workbook::create();
    HostFunctionSpec source_spec = MakeSpec("SOURCE_FN");
    source_spec.user_data = &source_tag;
    source_spec.free_user_data = &ReleaseTagged;
    ASSERT_TRUE(source.add_host_function(std::move(source_spec)));
    HostFunctionSpec destination_spec = MakeSpec("DESTINATION_FN");
    destination_spec.user_data = &destination_tag;
    destination_spec.free_user_data = &ReleaseTagged;
    ASSERT_TRUE(destination.add_host_function(std::move(destination_spec)));

    destination = std::move(source);

    EXPECT_EQ(log.ids, (std::vector<int>{2}));
    ASSERT_NE(destination.find_host_function("SOURCE_FN"), nullptr);
    EXPECT_EQ(destination.find_host_function("SOURCE_FN")->spec.name, "SOURCE_FN");
    EXPECT_EQ(destination.find_host_function("DESTINATION_FN"), nullptr);
    EXPECT_EQ(destination.host_function_count(), 1U);
  }
  EXPECT_EQ(log.ids, (std::vector<int>{2, 1}));
  EXPECT_TRUE(log.all_in_scope);
}

// Registers each visited name in `table`, sorting the outcomes.
struct StoragePrefixedSweep {
  OwnedHostFunctionTable table;
  std::size_t visited = 0;
  std::vector<std::string> malformed;
  std::vector<std::string> not_taken;
};

void RegisterStoragePrefixedName(std::string_view name, void* context) {
  auto& sweep = *static_cast<StoragePrefixedSweep*>(context);
  ++sweep.visited;
  const auto added = sweep.table.add(MakeSpec(std::string(name)), default_registry());
  if (!added && added.error().code == FormulonErrorCode::kInvalidArgument) {
    sweep.malformed.emplace_back(name);
  } else if (added || added.error().code != FormulonErrorCode::kAlreadyExists) {
    sweep.not_taken.emplace_back(name);
  }
}

TEST(HostFunctionTable, EvaluatorReservesEveryStoragePrefixedName) {
  StoragePrefixedSweep sweep;
  io::for_each_storage_prefixed_name(&RegisterStoragePrefixedName, &sweep);
  EXPECT_GT(sweep.visited, 0U);
  std::string not_taken;
  for (const std::string& name : sweep.not_taken) {
    not_taken += name + " ";
  }
  EXPECT_TRUE(sweep.not_taken.empty()) << not_taken;
  // The trim-reference operators start with `_`, which no host name may.
  EXPECT_EQ(sweep.malformed, (std::vector<std::string>{"_TRO_ALL", "_TRO_LEADING", "_TRO_TRAILING"}));
  EXPECT_EQ(sweep.table.size(), 0U);
}

TEST(HostFunctionTable, WorkbookRefusesInsideAHostCallback) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_host_function(MakeSpec("KEPT")));
  ReleaseLog log;
  Tagged tagged{&log, 1};
  {
    detail::HostCallbackScope scope;
    HostFunctionSpec spec = MakeSpec("LATE");
    spec.user_data = &tagged;
    spec.free_user_data = &ReleaseTagged;
    const auto added = wb.add_host_function(std::move(spec));
    ASSERT_FALSE(added);
    EXPECT_EQ(added.error().code, FormulonErrorCode::kGraphRecalcReentrant);
    const auto removed = wb.remove_host_function("KEPT");
    ASSERT_FALSE(removed);
    EXPECT_EQ(removed.error().code, FormulonErrorCode::kGraphRecalcReentrant);
    const auto cleared = wb.clear_host_functions();
    ASSERT_FALSE(cleared);
    EXPECT_EQ(cleared.error().code, FormulonErrorCode::kGraphRecalcReentrant);
    const auto recalc = wb.recalc(default_registry());
    ASSERT_FALSE(recalc);
    EXPECT_EQ(recalc.error().code, FormulonErrorCode::kGraphRecalcReentrant);
  }
  EXPECT_TRUE(log.ids.empty());
  EXPECT_EQ(wb.host_function_count(), 1U);
  EXPECT_TRUE(wb.clear_host_functions());
  EXPECT_EQ(wb.host_function_count(), 0U);
}

TEST(HostFunctionTable, WorkbookRefusesInsideARecalc) {
  Workbook wb = Workbook::create();
  ASSERT_TRUE(wb.add_host_function(MakeSpec("KEPT")));
  {
    detail::RecalcReentryGuard guard;
    const auto added = wb.add_host_function(MakeSpec("LATE"));
    ASSERT_FALSE(added);
    EXPECT_EQ(added.error().code, FormulonErrorCode::kGraphRecalcReentrant);
    const auto removed = wb.remove_host_function("KEPT");
    ASSERT_FALSE(removed);
    EXPECT_EQ(removed.error().code, FormulonErrorCode::kGraphRecalcReentrant);
    const auto cleared = wb.clear_host_functions();
    ASSERT_FALSE(cleared);
    EXPECT_EQ(cleared.error().code, FormulonErrorCode::kGraphRecalcReentrant);
  }
  EXPECT_EQ(wb.host_function_count(), 1U);
  EXPECT_NE(wb.find_host_function("KEPT"), nullptr);
}

TEST(HostFunctionTable, RecalcParallelInsideAHostCallbackResetsStats) {
  Workbook wb = Workbook::create();
  SchedulerStats stats;
  stats.cells_evaluated = 5U;
  stats.sccs_processed = 3U;
  detail::HostCallbackScope scope;
  const auto refused = wb.recalc_parallel(default_registry(), SchedulerConfig{}, &stats);
  ASSERT_FALSE(refused);
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kGraphRecalcReentrant);
  EXPECT_EQ(stats.cells_evaluated, 0U);
  EXPECT_EQ(stats.sccs_processed, 0U);
}

TEST(HostFunctionTable, RecalcFullParallelInsideAHostCallbackResetsStats) {
  Workbook wb = Workbook::create();
  SchedulerStats stats;
  stats.cells_evaluated = 5U;
  stats.sccs_processed = 3U;
  detail::HostCallbackScope scope;
  const auto refused = wb.recalc_full_parallel(default_registry(), SchedulerConfig{}, &stats);
  ASSERT_FALSE(refused);
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kGraphRecalcReentrant);
  EXPECT_EQ(stats.cells_evaluated, 0U);
  EXPECT_EQ(stats.sccs_processed, 0U);
}

TEST(HostFunctionTable, EnsureCalculatedInsideAHostCallback) {
  Workbook automatic = Workbook::create();
  Workbook manual = Workbook::create();
  manual.set_calc_mode(CalcMode::kManual);
  detail::HostCallbackScope scope;
  const auto refused = automatic.ensure_calculated(default_registry());
  ASSERT_FALSE(refused);
  EXPECT_EQ(refused.error().code, FormulonErrorCode::kGraphRecalcReentrant);
  EXPECT_TRUE(manual.ensure_calculated(default_registry()));
}

}  // namespace
}  // namespace eval
}  // namespace formulon
