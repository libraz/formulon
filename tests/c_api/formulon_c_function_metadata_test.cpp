//
// Stable C ABI function-catalog metadata tests.

#include <cctype>
#include <cstdint>
#include <cstring>
#include <iterator>
#include <string>
#include <unordered_set>

#include "c_api/formulon_c.h"
#include "formulon_c_count_of.h"
#include "gtest/gtest.h"
#include "utils/error.h"

TEST(FormulonCApiFunctionMetadata, KnownFunctionResolves) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("SUM", "win-365-en_US", &present, &md), 0);
  EXPECT_EQ(present, 1);
  ASSERT_NE(md.canonical_name, nullptr);
  EXPECT_STREQ(md.canonical_name, "SUM");
  EXPECT_EQ(md.min_arity, 1U);
  // SUM is variadic: no upper bound is reported.
  EXPECT_EQ(md.has_max_arity, 0);
  EXPECT_EQ(md.max_arity, 0U);
  EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_IMPLEMENTED);
  // Display text is host-supplied; the engine always reports NULL.
  EXPECT_EQ(md.signature_template, nullptr);
  EXPECT_EQ(md.description, nullptr);
}

TEST(FormulonCApiFunctionMetadata, LookupIsCaseInsensitive) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("sum", "win-365-en_US", &present, &md), 0);
  EXPECT_STREQ(md.canonical_name, "SUM");
  ASSERT_EQ(fm_get_function_metadata("SuM", "win-365-en_US", &present, &md), 0);
  EXPECT_STREQ(md.canonical_name, "SUM");
}

TEST(FormulonCApiFunctionMetadata, UnknownFunctionIsAbsent) {
  int32_t present = 1;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("NOT_A_FUNCTION", "win-365-en_US", &present, &md), 0);
  EXPECT_EQ(present, 0);
  EXPECT_EQ(md.canonical_name, nullptr);
}

TEST(FormulonCApiFunctionMetadata, AvailabilityDistinguishesUnavailableStubs) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("WEBSERVICE", "win-365-en_US", &present, &md), 0);
  EXPECT_STREQ(md.canonical_name, "WEBSERVICE");
  EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_UNAVAILABLE_STUB);

  ASSERT_EQ(fm_get_function_metadata("CUBEVALUE", "win-365-en_US", &present, &md), 0);
  EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_UNAVAILABLE_STUB);
}

TEST(FormulonCApiFunctionMetadata, AvailabilityDistinguishesNonStubSpecialCases) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("FILTERXML", "win-365-en_US", &present, &md), 0);
  EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_IMPLEMENTED);

  ASSERT_EQ(fm_get_function_metadata("INFO", "win-365-en_US", &present, &md), 0);
  EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_ENVIRONMENT_BOUND);

  ASSERT_EQ(fm_get_function_metadata("SUM", "win-365-en_US", &present, &md), 0);
  EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_IMPLEMENTED);
}

TEST(FormulonCApiFunctionMetadata, NullArgsReturnBindingNullPointer) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  EXPECT_EQ(fm_get_function_metadata(nullptr, "win-365-en_US", &present, &md),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_get_function_metadata("SUM", nullptr, &present, &md),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_get_function_metadata("SUM", "win-365-en_US", &present, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_get_function_metadata("SUM", "win-365-en_US", nullptr, &md),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));

  std::size_t count = 0;
  const char* name = nullptr;
  EXPECT_EQ(fm_get_function_count(nullptr, &count),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_get_function_count("win-365-en_US", nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_get_function_name_at(nullptr, 0, &name),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
  EXPECT_EQ(fm_get_function_name_at("win-365-en_US", 0, nullptr),
            static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer));
}

TEST(FormulonCApiFunctionMetadata, CatalogReadsRejectAnUnknownProfileWithoutMutation) {
  const fm_status_t invalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  for (const char* id : {"", "de_DE", "mac-365-xx_XX", "win-365-en-US"}) {
    int32_t present = 7;
    fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
    md.min_arity = 99U;
    EXPECT_EQ(fm_get_function_metadata("SUM", id, &present, &md), invalid) << id;
    EXPECT_EQ(present, 7) << id;
    EXPECT_EQ(md.min_arity, 99U) << id;
    EXPECT_NE(std::strstr(fm_get_last_error_context(), "profile_id="), nullptr) << id;

    std::size_t count = 42U;
    EXPECT_EQ(fm_get_function_count(id, &count), invalid) << id;
    EXPECT_EQ(count, 42U) << id;
    EXPECT_NE(std::strstr(fm_get_last_error_context(), "profile_id="), nullptr) << id;

    const char* name = "sentinel";
    EXPECT_EQ(fm_get_function_name_at(id, 0, &name), invalid) << id;
    EXPECT_STREQ(name, "sentinel") << id;
    EXPECT_NE(std::strstr(fm_get_last_error_context(), "profile_id="), nullptr) << id;
  }
}

// The built-ins Excel on a Mac does not have, with their entry arity.
struct HostAbsentFunction {
  const char* name;
  std::uint32_t min_arity;
  std::uint32_t max_arity;
};
constexpr HostAbsentFunction kHostAbsent[] = {
    {"FILTERXML", 2U, 2U}, {"WEBSERVICE", 1U, 1U}, {"ENCODEURL", 1U, 1U}, {"JIS", 1U, 1U}};

TEST(FormulonCApiFunctionMetadata, HostAbsentFunctionsAreAbsentOnMacAndPresentOnWindows) {
  for (const char* mac : {"mac-365-en_US", "mac-365-ja_JP", "mac-365-de_DE"}) {
    for (const HostAbsentFunction& fn : kHostAbsent) {
      int32_t present = 1;
      fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
      ASSERT_EQ(fm_get_function_metadata(fn.name, mac, &present, &md), 0) << mac << " " << fn.name;
      EXPECT_EQ(present, 0) << mac << " " << fn.name;
      EXPECT_EQ(md.canonical_name, nullptr) << mac << " " << fn.name;
    }
  }
  for (const char* win : {"win-365-en_US", "win-365-ja_JP"}) {
    for (const HostAbsentFunction& fn : kHostAbsent) {
      int32_t present = 0;
      fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
      ASSERT_EQ(fm_get_function_metadata(fn.name, win, &present, &md), 0) << win << " " << fn.name;
      ASSERT_EQ(present, 1) << win << " " << fn.name;
      EXPECT_STREQ(md.canonical_name, fn.name);
      EXPECT_EQ(md.min_arity, fn.min_arity) << win << " " << fn.name;
      EXPECT_EQ(md.has_max_arity, 1) << win << " " << fn.name;
      EXPECT_EQ(md.max_arity, fn.max_arity) << win << " " << fn.name;
    }
  }
}

TEST(FormulonCApiFunctionMetadata, CommonFunctionIsIdenticalOnBothHosts) {
  int32_t mac_present = 0;
  int32_t win_present = 0;
  fm_function_metadata_info_t mac = FM_STRUCT_INIT(fm_function_metadata_info_t);
  fm_function_metadata_info_t win = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("ABS", "mac-365-en_US", &mac_present, &mac), 0);
  ASSERT_EQ(fm_get_function_metadata("ABS", "win-365-en_US", &win_present, &win), 0);
  ASSERT_EQ(mac_present, 1);
  ASSERT_EQ(win_present, 1);
  EXPECT_STREQ(mac.canonical_name, win.canonical_name);
  EXPECT_EQ(mac.min_arity, win.min_arity);
  EXPECT_EQ(mac.has_max_arity, win.has_max_arity);
  EXPECT_EQ(mac.max_arity, win.max_arity);
  EXPECT_EQ(mac.availability, win.availability);
}

TEST(FormulonCApiFunctionMetadata, MacListingLacksTheHostAbsentFunctions) {
  const std::size_t mac_count = count_of(fm_get_function_count, "mac-365-en_US");
  const std::size_t win_count = count_of(fm_get_function_count, "win-365-en_US");
  EXPECT_EQ(mac_count + std::size(kHostAbsent), win_count);
  EXPECT_EQ(count_of(fm_get_function_count, "mac-365-de_DE"), mac_count);
  EXPECT_EQ(count_of(fm_get_function_count, "win-365-ja_JP"), win_count);

  for (const char* id : {"mac-365-en_US", "win-365-en_US"}) {
    const std::size_t count = count_of(fm_get_function_count, id);
    std::unordered_set<std::string> names;
    const char* prev = nullptr;
    for (std::size_t i = 0; i < count; ++i) {
      const char* name = nullptr;
      ASSERT_EQ(fm_get_function_name_at(id, i, &name), 0) << id;
      if (prev != nullptr) {
        EXPECT_LT(std::strcmp(prev, name), 0) << id << " names not sorted at idx=" << i;
      }
      prev = name;
      names.insert(name);
    }
    for (const HostAbsentFunction& fn : kHostAbsent) {
      const bool is_mac = std::strncmp(id, "mac-", 4) == 0;
      EXPECT_EQ(names.count(fn.name), is_mac ? 0U : 1U) << id << " " << fn.name;
    }
  }
}

// The listing and the keyed read are one answer: every listed name reads as
// present, and every name the catalog knows on any host reads as present
// exactly when it is listed.
TEST(FormulonCApiFunctionMetadata, MacListingAgreesWithMetadataBothWays) {
  const char* const id = "mac-365-en_US";
  const std::size_t count = count_of(fm_get_function_count, id);
  std::unordered_set<std::string> mac_names;
  for (std::size_t i = 0; i < count; ++i) {
    const char* name = nullptr;
    ASSERT_EQ(fm_get_function_name_at(id, i, &name), 0);
    mac_names.insert(name);
    int32_t present = 0;
    fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
    ASSERT_EQ(fm_get_function_metadata(name, id, &present, &md), 0) << name;
    EXPECT_EQ(present, 1) << name;
  }
  const std::size_t win_count = count_of(fm_get_function_count, "win-365-en_US");
  for (std::size_t i = 0; i < win_count; ++i) {
    const char* name = nullptr;
    ASSERT_EQ(fm_get_function_name_at("win-365-en_US", i, &name), 0);
    int32_t present = 0;
    fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
    ASSERT_EQ(fm_get_function_metadata(name, id, &present, &md), 0) << name;
    EXPECT_EQ(present == 1, mac_names.count(name) == 1U) << name;
  }
}

TEST(FormulonCApiFunctionMetadata, NameAtPastTheProfileCountIsOutOfRange) {
  const char* name = nullptr;
  for (const char* id : {"mac-365-en_US", "win-365-en_US"}) {
    const std::size_t count = count_of(fm_get_function_count, id);
    EXPECT_EQ(fm_get_function_name_at(id, count, &name), FM_STATUS_INDEX_OUT_OF_RANGE) << id;
    EXPECT_EQ(fm_get_function_name_at(id, count - 1U, &name), 0) << id;
  }
}

// Across every documented profile the count equals the number of readable
// names, and each of them reads back as present.
TEST(FormulonCApiFunctionMetadata, EveryProfileCountMatchesItsListing) {
  const std::size_t profile_count = count_of(fm_get_profile_id_count);
  ASSERT_EQ(profile_count, 28U);
  for (std::size_t p = 0; p < profile_count; ++p) {
    const char* id = nullptr;
    ASSERT_EQ(fm_get_profile_id_at(p, &id), 0);
    ASSERT_NE(id, nullptr);
    const std::size_t count = count_of(fm_get_function_count, id);
    std::size_t hits = 0;
    for (std::size_t i = 0;; ++i) {
      const char* name = nullptr;
      const fm_status_t rc = fm_get_function_name_at(id, i, &name);
      if (rc == FM_STATUS_INDEX_OUT_OF_RANGE) {
        break;
      }
      ASSERT_EQ(rc, 0) << id;
      ++hits;
      int32_t present = 0;
      fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
      ASSERT_EQ(fm_get_function_metadata(name, id, &present, &md), 0) << id << " " << name;
      EXPECT_EQ(present, 1) << id << " " << name;
    }
    EXPECT_EQ(hits, count) << id;
  }
}

TEST(FormulonCApiFunctionMetadata, HostAbsentFunctionNameFormsAreNotFoundOnMac) {
  const char* out = "sentinel";
  for (const char* mac : {"mac-365-en_US", "mac-365-ja_JP", "mac-365-de_DE"}) {
    for (const HostAbsentFunction& fn : kHostAbsent) {
      out = "sentinel";
      EXPECT_EQ(fm_localize_function_name(fn.name, mac, &out), FM_STATUS_NOT_FOUND) << mac << " " << fn.name;
      EXPECT_EQ(out, nullptr);
      // `JIS` is also the ja-JP spelling of DBCS, so ja-JP text reads it as DBCS.
      if (std::strcmp(mac, "mac-365-ja_JP") == 0 && std::strcmp(fn.name, "JIS") == 0) {
        ASSERT_EQ(fm_canonicalize_function_name(fn.name, mac, &out), 0);
        EXPECT_STREQ(out, "DBCS");
        continue;
      }
      EXPECT_EQ(fm_canonicalize_function_name(fn.name, mac, &out), FM_STATUS_NOT_FOUND) << mac << " " << fn.name;
      EXPECT_EQ(out, nullptr);
    }
  }
  for (const char* win : {"win-365-en_US", "win-365-de_DE"}) {
    for (const HostAbsentFunction& fn : kHostAbsent) {
      ASSERT_EQ(fm_canonicalize_function_name(fn.name, win, &out), 0) << win << " " << fn.name;
      EXPECT_STREQ(out, fn.name);
    }
  }
  for (const HostAbsentFunction& fn : kHostAbsent) {
    ASSERT_EQ(fm_localize_function_name(fn.name, "win-365-de_DE", &out), 0) << fn.name;
    ASSERT_NE(out, nullptr);
    const char* canonical = nullptr;
    ASSERT_EQ(fm_canonicalize_function_name(out, "win-365-de_DE", &canonical), 0) << fn.name;
    EXPECT_STREQ(canonical, fn.name);
    EXPECT_EQ(fm_canonicalize_function_name(out, "mac-365-de_DE", &canonical), FM_STATUS_NOT_FOUND) << fn.name;
  }
}

TEST(FormulonCApiFunctionMetadata, UnknownProfileIsRejectedWithoutMutation) {
  const fm_status_t invalid = static_cast<fm_status_t>(formulon::FormulonErrorCode::kInvalidArgument);
  for (const char* id : {"", "de_DE", "mac-365-xx_XX", "win-365-en-US"}) {
    const char* localized = "sentinel";
    EXPECT_EQ(fm_localize_function_name("SUM", id, &localized), invalid) << id;
    EXPECT_EQ(localized, nullptr);
    EXPECT_NE(std::strstr(fm_get_last_error_context(), "profile_id="), nullptr) << id;

    const char* canonical = "sentinel";
    EXPECT_EQ(fm_canonicalize_function_name("SUM", id, &canonical), invalid) << id;
    EXPECT_EQ(canonical, nullptr);
  }
}

TEST(FormulonCApiFunctionMetadata, NullProfileReturnsBindingNullPointer) {
  const fm_status_t null_ptr = static_cast<fm_status_t>(formulon::FormulonErrorCode::kBindingNullPointer);
  const char* out = nullptr;
  EXPECT_EQ(fm_localize_function_name("SUM", nullptr, &out), null_ptr);
  EXPECT_EQ(fm_canonicalize_function_name("SUM", nullptr, &out), null_ptr);
  EXPECT_EQ(fm_localize_function_name(nullptr, "mac-365-de_DE", &out), null_ptr);
  EXPECT_EQ(fm_canonicalize_function_name("SUM", "mac-365-de_DE", nullptr), null_ptr);
}

TEST(FormulonCApiFunctionMetadata, GermanAndFrenchShowLocalizedNames) {
  const char* out = nullptr;
  for (const char* id : {"mac-365-de_DE", "win-365-de_DE"}) {
    ASSERT_EQ(fm_localize_function_name("sum", id, &out), 0);
    EXPECT_STREQ(out, "SUMME");
    ASSERT_EQ(fm_canonicalize_function_name("SUMME", id, &out), 0);
    EXPECT_STREQ(out, "SUM");
    // The canonical spelling stays accepted as a fallback.
    ASSERT_EQ(fm_canonicalize_function_name("sum", id, &out), 0);
    EXPECT_STREQ(out, "SUM");
  }
  ASSERT_EQ(fm_localize_function_name("XLOOKUP", "mac-365-fr_FR", &out), 0);
  EXPECT_STREQ(out, "RECHERCHEX");
  ASSERT_EQ(fm_canonicalize_function_name("SOMME", "mac-365-fr_FR", &out), 0);
  EXPECT_STREQ(out, "SUM");
  ASSERT_EQ(fm_canonicalize_function_name("TRIM", "mac-365-fr_FR", &out), 0);
  EXPECT_STREQ(out, "MIRR");
  // A localized spelling of another locale is not a function here.
  EXPECT_EQ(fm_canonicalize_function_name("SUMME", "mac-365-fr_FR", &out), FM_STATUS_NOT_FOUND);
}

TEST(FormulonCApiFunctionMetadata, OtherLocalesShowCanonicalNames) {
  const char* out = nullptr;
  for (const char* id : {"mac-365-ja_JP", "win-365-ja_JP", "mac-365-en_US", "win-365-en_US", "mac-365-zh_CN",
                         "mac-365-ko_KR", "mac-365-th_TH"}) {
    ASSERT_EQ(fm_localize_function_name("SUM", id, &out), 0) << id;
    EXPECT_STREQ(out, "SUM") << id;
    ASSERT_EQ(fm_canonicalize_function_name("sum", id, &out), 0) << id;
    EXPECT_STREQ(out, "SUM") << id;
  }
  for (const char* id : {"mac-365-en_US", "mac-365-zh_CN", "mac-365-ko_KR", "mac-365-th_TH"}) {
    ASSERT_EQ(fm_localize_function_name("DOLLAR", id, &out), 0) << id;
    EXPECT_STREQ(out, "DOLLAR") << id;
  }
}

// ja-JP renames only the three functions its name column lists.
TEST(FormulonCApiFunctionMetadata, JapaneseRenamesTheListedFunctions) {
  const char* out = nullptr;
  ASSERT_EQ(fm_localize_function_name("DOLLAR", "mac-365-ja_JP", &out), 0);
  EXPECT_STREQ(out, "YEN");
  ASSERT_EQ(fm_canonicalize_function_name("YEN", "win-365-ja_JP", &out), 0);
  EXPECT_STREQ(out, "DOLLAR");
  ASSERT_EQ(fm_localize_function_name("SUM", "mac-365-ja_JP", &out), 0);
  EXPECT_STREQ(out, "SUM");
}

TEST(FormulonCApiFunctionMetadata, FunctionCountIsPositive) {
  EXPECT_GT(count_of(fm_get_function_count, "win-365-en_US"), 100U);
}

TEST(FormulonCApiFunctionMetadata, FunctionNamesAreSortedAndComplete) {
  const std::size_t count = count_of(fm_get_function_count, "win-365-en_US");
  ASSERT_GT(count, 0U);
  const char* prev = nullptr;
  for (std::size_t i = 0; i < count; ++i) {
    const char* name = nullptr;
    ASSERT_EQ(fm_get_function_name_at("win-365-en_US", i, &name), 0);
    ASSERT_NE(name, nullptr);
    if (prev != nullptr) {
      EXPECT_LT(std::strcmp(prev, name), 0) << "names not sorted at idx=" << i;
    }
    prev = name;
  }
}

TEST(FormulonCApiFunctionMetadata, NameAtOutOfRangeReturnsIndexOutOfRange) {
  const char* out = nullptr;
  fm_status_t rc = fm_get_function_name_at("win-365-en_US", static_cast<std::size_t>(-1), &out);
  EXPECT_EQ(rc, FM_STATUS_INDEX_OUT_OF_RANGE);
}

// Lazy-dispatch forms (XLOOKUP, SUMIFS, ...) and parser special forms (LET,
// LAMBDA) are recognised by the evaluator but are NOT in the eager registry.
// The catalog must still enumerate them and resolve their metadata.
TEST(FormulonCApiFunctionMetadata, EnumerationIncludesLazyAndSpecialForms) {
  std::unordered_set<std::string> names;
  const std::size_t count = count_of(fm_get_function_count, "win-365-en_US");
  for (std::size_t i = 0; i < count; ++i) {
    const char* name = nullptr;
    ASSERT_EQ(fm_get_function_name_at("win-365-en_US", i, &name), 0);
    ASSERT_NE(name, nullptr);
    names.insert(name);
  }
  for (const char* expected : {"XLOOKUP", "SUMIFS", "IFERROR", "INDEX", "OFFSET", "INDIRECT", "SORT", "UNIQUE",
                               "FILTER", "LET", "LAMBDA", "VLOOKUP"}) {
    EXPECT_TRUE(names.count(expected) != 0) << expected << " missing from catalog enumeration";
  }
}

TEST(FormulonCApiFunctionMetadata, LazyAndSpecialFormsResolveMetadata) {
  int32_t present = 0;
  struct Expected {
    const char* name;
    std::uint32_t min_arity;
    std::uint32_t max_arity;  // 0 for an open argument list
  };
  for (const Expected& fn :
       {Expected{"XLOOKUP", 3U, 6U}, Expected{"SUMIFS", 3U, 0U}, Expected{"IFERROR", 2U, 2U}, Expected{"INDEX", 2U, 4U},
        Expected{"OFFSET", 3U, 5U}, Expected{"INDIRECT", 1U, 2U}, Expected{"SORT", 1U, 4U}, Expected{"UNIQUE", 1U, 3U},
        Expected{"FILTER", 2U, 3U}, Expected{"IF", 2U, 3U}, Expected{"LET", 3U, 253U}, Expected{"LAMBDA", 1U, 254U},
        Expected{"VLOOKUP", 3U, 4U}}) {
    fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
    ASSERT_EQ(fm_get_function_metadata(fn.name, "win-365-en_US", &present, &md), 0) << fn.name;
    ASSERT_EQ(present, 1) << fn.name << " did not resolve";
    ASSERT_NE(md.canonical_name, nullptr);
    EXPECT_STREQ(md.canonical_name, fn.name);
    EXPECT_EQ(md.min_arity, fn.min_arity) << fn.name;
    EXPECT_EQ(md.has_max_arity, fn.max_arity == 0U ? 0 : 1) << fn.name;
    EXPECT_EQ(md.max_arity, fn.max_arity) << fn.name;
    EXPECT_EQ(md.availability, FM_FUNCTION_AVAILABILITY_IMPLEMENTED);
  }
}

TEST(FormulonCApiFunctionMetadata, BoundedFunctionReportsMaxArity) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("ABS", "win-365-en_US", &present, &md), 0);
  ASSERT_EQ(present, 1);
  EXPECT_EQ(md.has_max_arity, 1);
  EXPECT_EQ(md.max_arity, 1U);
}

TEST(FormulonCApiFunctionMetadata, LazyFormLookupIsCaseInsensitive) {
  int32_t present = 0;
  fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
  ASSERT_EQ(fm_get_function_metadata("xlookup", "win-365-en_US", &present, &md), 0);
  EXPECT_STREQ(md.canonical_name, "XLOOKUP");
}

// Every enumerated name — eager, lazy, and special form alike — must
// resolve through the same catalog APIs. Regression guard for the
// membership split where localize / canonicalize consulted only the eager
// registry and rejected XLOOKUP / LET / SUMIFS despite enumerating them.
//
// Swept across locales with no name column, because metadata is
// locale-invariant and a function-text table growing inside the engine would
// break the merge contract in `docs/function-metadata-schema.md`.
TEST(FormulonCApiFunctionMetadata, EveryEnumeratedNameRoundTripsAcrossAllCatalogApis) {
  int32_t present = 0;
  for (const char* profile : {"win-365-en_US", "mac-365-zh_CN"}) {
    const std::size_t count = count_of(fm_get_function_count, profile);
    ASSERT_GT(count, 0U);
    for (std::size_t i = 0; i < count; ++i) {
      const char* name = nullptr;
      ASSERT_EQ(fm_get_function_name_at(profile, i, &name), 0);
      ASSERT_NE(name, nullptr);

      // metadata
      fm_function_metadata_info_t md = FM_STRUCT_INIT(fm_function_metadata_info_t);
      EXPECT_EQ(fm_get_function_metadata(name, profile, &present, &md), 0) << name;
      EXPECT_EQ(present, 1) << name << " has no metadata";
      // Display text is host-supplied, never engine-owned. Asserted for
      // the whole catalog rather than one sample: the eager and the
      // lazy / special-form branches populate the result separately, so
      // a single function only covers one of them.
      EXPECT_EQ(md.signature_template, nullptr) << name << " carries engine-side signature text";
      EXPECT_EQ(md.description, nullptr) << name << " carries engine-side description text";

      // canonicalize: an enumerated name is already canonical, so it maps to
      // itself.
      const char* canonical = nullptr;
      ASSERT_EQ(fm_canonicalize_function_name(name, profile, &canonical), 0) << name << " did not canonicalize";
      ASSERT_NE(canonical, nullptr);
      EXPECT_STREQ(canonical, name);

      // localize: with no alias table it falls through to the canonical name.
      const char* localized = nullptr;
      ASSERT_EQ(fm_localize_function_name(name, profile, &localized), 0) << name << " did not localize";
      ASSERT_NE(localized, nullptr);
      EXPECT_STREQ(localized, name);
    }
  }
}

TEST(FormulonCApiFunctionMetadata, LazyAndSpecialFormsCanonicalizeCaseInsensitively) {
  for (const char* fn : {"xlookup", "sumifs", "let", "lambda", "filter"}) {
    const char* canonical = nullptr;
    ASSERT_EQ(fm_canonicalize_function_name(fn, "win-365-en_US", &canonical), 0) << fn << " did not canonicalize";
    ASSERT_NE(canonical, nullptr);
    std::string upper(fn);
    for (char& c : upper) {
      c = static_cast<char>(std::toupper(static_cast<unsigned char>(c)));
    }
    EXPECT_EQ(std::string(canonical), upper);
  }
}
