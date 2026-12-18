//
// Tests for the Web-category built-ins:
//   * ENCODEURL   -- real impl (RFC 3986 percent-encoding, uppercase hex; #NAME? on Mac).
//   * FILTERXML   -- real impl (pugixml + XPath 1.0).
//   * WEBSERVICE  -- deterministic #VALUE! stub (#NAME? on Mac).
//   * PY          -- deterministic #NAME? stub.
//
// Stub arguments are evaluated for error-propagation side effects; the
// tests at the bottom of the file pin that behaviour.

#include <string>
#include <string_view>

#include "eval/builtin_names.h"
#include "eval/eval_profile_scope.h"
#include "eval/formula_entry.h"
#include "eval/function_registry.h"
#include "eval/recalc_engine.h"
#include "eval/tree_walker.h"
#include "gtest/gtest.h"
#include "parser/ast.h"
#include "parser/parser.h"
#include "util/test_eval_helpers.h"
#include "utils/arena.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSource;
using formulon::test::EvalSourceIn;

// Evaluates `src` under a ja-JP profile of `host`.
Value EvalOnHost(ExcelHost host, const char* src) {
  const ExcelProfile profile{host, ExcelLocale::kJaJP};
  ScopedEvalProfile scope(profile);
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  return EvalSourceIn(src, wb, wb.sheet(0));
}

// ---------------------------------------------------------------------------
// Registry pin
// ---------------------------------------------------------------------------

TEST(BuiltinsWebRegistry, NamesRegistered) {
  const FunctionRegistry& reg = default_registry();
  EXPECT_NE(reg.lookup("ENCODEURL"), nullptr);
  EXPECT_NE(reg.lookup("FILTERXML"), nullptr);
  EXPECT_NE(reg.lookup("WEBSERVICE"), nullptr);
  EXPECT_NE(reg.lookup("PY"), nullptr);
}

// ---------------------------------------------------------------------------
// ENCODEURL
// ---------------------------------------------------------------------------

TEST(BuiltinsWebEncodeUrl, SpaceEncodesAsPercent20) {
  const Value v = EvalSource("=ENCODEURL(\"hello world\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hello%20world");
}

TEST(BuiltinsWebEncodeUrl, QueryStringCharsAreEncoded) {
  const Value v = EvalSource("=ENCODEURL(\"a/b c?d=1&e=2\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a%2Fb%20c%3Fd%3D1%26e%3D2");
}

TEST(BuiltinsWebEncodeUrl, ExcelEncodesTilde) {
  const Value v = EvalSource("=ENCODEURL(\"ABCabc012-_.~\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "ABCabc012-_.%7E");
}

TEST(BuiltinsWebEncodeUrl, UsesUppercaseHex) {
  // Each Japanese character takes three UTF-8 bytes; ENCODEURL emits them
  // as uppercase `%XX` sequences. This is the concrete uppercase pin.
  const Value v = EvalSource("=ENCODEURL(\"\xE6\x97\xA5\xE6\x9C\xAC\xE8\xAA\x9E\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "%E6%97%A5%E6%9C%AC%E8%AA%9E");
}

TEST(BuiltinsWebEncodeUrl, BooleanCoercesToLiteral) {
  const Value v = EvalSource("=ENCODEURL(TRUE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "TRUE");
}

TEST(BuiltinsWebEncodeUrl, FalseBooleanCoercesToLiteral) {
  const Value v = EvalSource("=ENCODEURL(FALSE)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "FALSE");
}

TEST(BuiltinsWebEncodeUrl, NumberCoercesToText) {
  const Value v = EvalSource("=ENCODEURL(123)");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "123");
}

TEST(BuiltinsWebEncodeUrl, EmptyStringPassesThrough) {
  const Value v = EvalSource("=ENCODEURL(\"\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "");
}

TEST(BuiltinsWebEncodeUrl, PropagatesDivideByZero) {
  const Value v = EvalSource("=ENCODEURL(1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsWebEncodeUrl, PercentIsEncoded) {
  // '%' itself is not in the unreserved set, so it encodes to "%25".
  const Value v = EvalSource("=ENCODEURL(\"100%\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "100%25");
}

TEST(BuiltinsWebEncodeUrl, ArityMismatchSurfacesValue) {
  const Value v = EvalSource("=ENCODEURL(\"a\",\"b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebEncodeUrl, MacProfileReturnsName) {
  for (const char* src : {"=ENCODEURL(\"a b\")", "=ENCODEURL(1/0)", "=ENCODEURL()"}) {
    const Value v = EvalOnHost(ExcelHost::kMac365, src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << src;
  }
}

// ---------------------------------------------------------------------------
// FILTERXML
// ---------------------------------------------------------------------------

TEST(BuiltinsWebFilterXml, ReturnsSingleNodeText) {
  const Value v = EvalSource("=FILTERXML(\"<r><a>hello</a></r>\",\"//a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "hello");
}

TEST(BuiltinsWebFilterXml, SingleNodeMatchStillReturnsScalar) {
  // Single match returns plain text (matches Mac Excel's anchor read-back
  // and pins the historical scalar contract for one-node node sets).
  const Value v = EvalSource("=FILTERXML(\"<r><a>only</a></r>\",\"//a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "only");
}

TEST(BuiltinsWebFilterXml, MultiNodeSetReturnsArray) {
  // Mac Excel 365 spills the full node set into a vertical N x 1 region
  // via dynamic-array spill. Formulon now returns the spill payload as
  // a Value::Array; sheet contexts commit it through
  // dispatch_array_result, non-sheet contexts (here) see the Array
  // directly.
  const Value v = EvalSource("=FILTERXML(\"<r><a>1</a><a>2</a><a>3</a></r>\",\"//a\")");
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 3U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  ASSERT_TRUE(v.as_array_cells()[0].is_number());
  ASSERT_TRUE(v.as_array_cells()[1].is_number());
  ASSERT_TRUE(v.as_array_cells()[2].is_number());
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
  EXPECT_EQ(v.as_array_cells()[2].as_number(), 3.0);
}

TEST(BuiltinsWebFilterXml, MultiNodeSetSpillAnchorMatchesFirstNode) {
  // Anchor unwrap: the comparator-side projection landed in commit 779b028.
  // Mirror that here at the value layer so callers that intentionally
  // collapse an Array result (e.g., scalar consumers) see the first node.
  const Value v = EvalSource("=FILTERXML(\"<r><a>1</a><a>2</a></r>\",\"//a\")");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_number(), 1.0);
  EXPECT_EQ(v.as_array_cells()[1].as_number(), 2.0);
}

TEST(BuiltinsWebFilterXml, AttributeAxisSpillsAcrossMatches) {
  // Attribute-axis multi-match: each `xpath_node` carries an attribute
  // rather than an element node. `node_text` reads the attribute's
  // value, and the spill shape is identical to element-axis multi-match.
  const Value v = EvalSource("=FILTERXML(\"<r><a id='x'/><a id='y'/></r>\",\"//a/@id\")");
  ASSERT_TRUE(v.is_array());
  EXPECT_EQ(v.as_array_rows(), 2U);
  EXPECT_EQ(v.as_array_cols(), 1U);
  EXPECT_EQ(v.as_array_cells()[0].as_text(), "x");
  EXPECT_EQ(v.as_array_cells()[1].as_text(), "y");
}

TEST(BuiltinsWebFilterXml, EmptyNodeSetReturnsValue) {
  // A valid XPath that matches nothing is #VALUE!, the same code Excel 365
  // ja-JP reports for a malformed expression.
  const Value v = EvalSource("=FILTERXML(\"<r><a>1</a></r>\",\"//b\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, MalformedXmlReturnsValue) {
  const Value v = EvalSource("=FILTERXML(\"not xml\",\"//a\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, TextOutsideRootReturnsValue) {
  for (const char* src : {"=FILTERXML(\"x<r><a>v</a></r>\",\"//a\")", "=FILTERXML(\"<r><a>v</a></r>x\",\"//a\")",
                          "=FILTERXML(\"<r><a>v</a></r><s/>\",\"//a\")"}) {
    SCOPED_TRACE(src);
    const Value v = EvalSource(src);
    ASSERT_TRUE(v.is_error());
    EXPECT_EQ(v.as_error(), ErrorCode::Value);
  }
}

TEST(BuiltinsWebFilterXml, WhitespaceOutsideRootIsAccepted) {
  const Value v = EvalSource("=FILTERXML(\" <r><a>v</a></r>\" & CHAR(10),\"//a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "v");
}

TEST(BuiltinsWebFilterXml, MalformedXPathReturnsValue) {
  // "///" is a syntax error in XPath 1.0.
  const Value v = EvalSource("=FILTERXML(\"<r/>\",\"///\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, NumericArgumentFailsXmlParse) {
  // Numbers coerce to text ("42"), which is not valid XML -> #VALUE!.
  const Value v = EvalSource("=FILTERXML(42,\"//a\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, BooleanArgumentFailsXmlParse) {
  // TRUE coerces to "TRUE" which is not valid XML -> #VALUE!.
  const Value v = EvalSource("=FILTERXML(TRUE,\"//a\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, AttributeNodeReturnsAttributeValue) {
  // `//@attr` is an attribute-node xpath; we return the attribute's value.
  const Value v = EvalSource("=FILTERXML(\"<r a=\"\"v\"\"/>\",\"//@a\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "v");
}

TEST(BuiltinsWebFilterXml, DefaultNamespaceCanBeQueriedWithLocalName) {
  const Value v = EvalSource("=FILTERXML(\"<r xmlns=\"\"urn:x\"\"><a>v</a></r>\",\"//*[local-name()=\"\"a\"\"]\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "v");
}

TEST(BuiltinsWebFilterXml, CdataReturnsTextContent) {
  const Value v = EvalSource("=FILTERXML(\"<r><![CDATA[a<b&c]]></r>\",\"//r\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a<b&c");
}

TEST(BuiltinsWebFilterXml, EntityReferencesAreDecoded) {
  const Value v = EvalSource("=FILTERXML(\"<r>a&amp;b&#10;&#x41;</r>\",\"//r\")");
  ASSERT_TRUE(v.is_text());
  EXPECT_EQ(v.as_text(), "a&b\nA");
}

TEST(BuiltinsWebFilterXml, TextAxisOverMixedContentSpillsTextNodes) {
  const Value v = EvalSource("=FILTERXML(\"<r>a<b>B</b>c</r>\",\"//r/text()\")");
  ASSERT_TRUE(v.is_array());
  ASSERT_EQ(v.as_array_rows(), 2U);
  ASSERT_EQ(v.as_array_cols(), 1U);
  EXPECT_TRUE(v.as_array_cells()[0].is_error());
  EXPECT_EQ(v.as_array_cells()[0].as_error(), ErrorCode::Value);
  EXPECT_TRUE(v.as_array_cells()[1].is_error());
  EXPECT_EQ(v.as_array_cells()[1].as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, PropagatesErrorInFirstArg) {
  const Value v = EvalSource("=FILTERXML(1/0,\"//a\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsWebFilterXml, PropagatesErrorInSecondArg) {
  const Value v = EvalSource("=FILTERXML(\"<r/>\",1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsWebFilterXml, ArityMismatchSurfacesValue) {
  const Value v = EvalSource("=FILTERXML(\"<r/>\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebFilterXml, MacProfileReturnsNameWhateverTheArguments) {
  // Mac Excel has no FILTERXML, so the name is unknown there.
  for (const char* src : {"=FILTERXML(\"<r><a>hello</a></r>\",\"//a\")", "=FILTERXML(1/0,\"//a\")",
                          "=FILTERXML(\"<r/>\",NA())", "=FILTERXML(\"<r/>\")"}) {
    const Value v = EvalOnHost(ExcelHost::kMac365, src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << src;
  }
}

TEST(BuiltinsWebFilterXml, BareNameIsAFunctionValueOnlyWhereFilterXmlExists) {
  // Passed as a function value, FILTERXML is an unknown name on Mac and the
  // built-in on Windows.
  const char* const src = "=MAP(\"<r><a>hello</a></r>\",\"//a\",FILTERXML)";
  const Value mac = EvalOnHost(ExcelHost::kMac365, src);
  ASSERT_TRUE(mac.is_error()) << mac.debug_to_string();
  EXPECT_EQ(mac.as_error(), ErrorCode::Name);
  const Value win = EvalOnHost(ExcelHost::kWin365, src);
  ASSERT_TRUE(win.is_array()) << win.debug_to_string();
  ASSERT_TRUE(win.as_array_cells()[0].is_text()) << win.as_array_cells()[0].debug_to_string();
  EXPECT_EQ(win.as_array_cells()[0].as_text(), "hello");
  const Value mac_web = EvalOnHost(ExcelHost::kMac365, "=MAP(\"x\",WEBSERVICE)");
  ASSERT_TRUE(mac_web.is_error()) << mac_web.debug_to_string();
  EXPECT_EQ(mac_web.as_error(), ErrorCode::Name);
}

TEST(BuiltinsWebFilterXml, WindowsProfileEvaluates) {
  const Value v = EvalOnHost(ExcelHost::kWin365, "=FILTERXML(\"<r><a>hello</a></r>\",\"//a\")");
  ASSERT_TRUE(v.is_text()) << v.debug_to_string();
  EXPECT_EQ(v.as_text(), "hello");
  const Value err = EvalOnHost(ExcelHost::kWin365, "=FILTERXML(1/0,\"//a\")");
  ASSERT_TRUE(err.is_error());
  EXPECT_EQ(err.as_error(), ErrorCode::Div0);
  const Value web = EvalOnHost(ExcelHost::kWin365, "=WEBSERVICE(\"http://example.com\")");
  ASSERT_TRUE(web.is_error());
  EXPECT_EQ(web.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// WEBSERVICE (stub)
// ---------------------------------------------------------------------------

TEST(BuiltinsWebWebService, AlwaysReturnsValue) {
  const Value v = EvalSource("=WEBSERVICE(\"http://example.com\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

TEST(BuiltinsWebWebService, MacProfileReturnsName) {
  for (const char* src : {"=WEBSERVICE(\"http://example.com\")", "=WEBSERVICE(1/0)", "=WEBSERVICE()"}) {
    const Value v = EvalOnHost(ExcelHost::kMac365, src);
    ASSERT_TRUE(v.is_error()) << src;
    EXPECT_EQ(v.as_error(), ErrorCode::Name) << src;
  }
}

TEST(BuiltinsWebWebService, PropagatesArgumentError) {
  // An error in the argument short-circuits before the stub body runs.
  const Value v = EvalSource("=WEBSERVICE(1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

TEST(BuiltinsWebWebService, ArityMismatchSurfacesValue) {
  const Value v = EvalSource("=WEBSERVICE()");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Value);
}

// ---------------------------------------------------------------------------
// Entry on a host without the function
// ---------------------------------------------------------------------------

// Enters `formula` at Sheet1!B2 of a ja-JP book of `host`; returns the stored
// text, or "<refused>".
std::string EnterOnHost(ExcelHost host, const char* formula) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(ExcelProfile{host, ExcelLocale::kJaJP});
  EnteredSpellings spellings;
  std::string stored;
  parser::ParseFailure failure;
  if (enter_cell_formula(wb, spellings, 0, 1U, 1U, formula, &stored, &failure) != EntryResult::kStored) {
    return "<refused>";
  }
  return stored;
}

TEST(BuiltinsWebEntry, MacTakesAnyArityAndKeepsTheTypedSpelling) {
  // On Mac FILTERXML is an unknown name, so no arity applies and the call
  // keeps the spelling it was typed with.
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=filterXml()"), "=filterXml()");
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=filterXml(1)"), "=filterXml(1)");
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=FILTERXML(1,2,3)"), "=FILTERXML(1,2,3)");
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=webService()"), "=webService()");
}

TEST(BuiltinsWebEntry, WindowsChecksArityAndSpellsTheBuiltIn) {
  EXPECT_EQ(EnterOnHost(ExcelHost::kWin365, "=filterXml()"), "<refused>");
  EXPECT_EQ(EnterOnHost(ExcelHost::kWin365, "=filterXml(1,2,3)"), "<refused>");
  EXPECT_EQ(EnterOnHost(ExcelHost::kWin365, "=filterXml(1,2)"), "=FILTERXML(1,2)");
}

TEST(BuiltinsWebEntry, MacTakesTheNameWhereOnlyANameMayStand) {
  // A sheet-qualified call and an endpoint after a bound name are refused for
  // a built-in and taken for an unknown name.
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=A1:FILTERXML"), "=A1:FILTERXML");
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=Sheet1!FILTERXML(1)"), "=Sheet1!FILTERXML(1)");
  EXPECT_EQ(EnterOnHost(ExcelHost::kMac365, "=LET(x,A1,x:FILTERXML)"), "=LET(x,A1,x:FILTERXML)");
  EXPECT_EQ(EnterOnHost(ExcelHost::kWin365, "=Sheet1!FILTERXML(1)"), "<refused>");
  EXPECT_EQ(EnterOnHost(ExcelHost::kWin365, "=LET(x,A1,x:FILTERXML)"), "<refused>");
}

TEST(BuiltinsWebEntry, MacStoredCallEvaluatesToName) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  EnteredSpellings spellings;
  std::string stored;
  parser::ParseFailure failure;
  ASSERT_EQ(enter_cell_formula(wb, spellings, 0, 1U, 1U, "=filterXml()", &stored, &failure), EntryResult::kStored);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1U, 1U, stored)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value v = wb.sheet(0).resolve_cell_value(1U, 1U);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(BuiltinsWebEntry, MacEncodeUrlTakesTheFirstSpellingBookWide) {
  // Measured on Mac Excel 16.118: every position reads ENCODEURL as an
  // unknown name spelled as first typed, except a sheet-qualified call.
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  EnteredSpellings spellings;
  const auto enter = [&](const char* formula) {
    std::string stored;
    parser::ParseFailure failure;
    return enter_cell_formula(wb, spellings, 0, 1U, 1U, formula, &stored, &failure) == EntryResult::kStored
               ? stored
               : std::string("<refused>");
  };
  EXPECT_EQ(enter("=encodeUrl(\"a b\")"), "=encodeUrl(\"a b\")");
  EXPECT_EQ(enter("=ENCODEURL(\"x\",\"y\")"), "=encodeUrl(\"x\",\"y\")");
  EXPECT_EQ(enter("=ENCODEURL()"), "=encodeUrl()");
  EXPECT_EQ(enter("=A1:ENCODEURL"), "=A1:encodeUrl");
  EXPECT_EQ(enter("=ENCODEURL+1"), "=encodeUrl+1");
  EXPECT_EQ(enter("=Sheet1!ENCODEURL(1)"), "=Sheet1!ENCODEURL(1)");
  EXPECT_EQ(enter("=ABS()"), "<refused>");
  EXPECT_EQ(enter("=Sheet1!ABS(1)"), "<refused>");
}

TEST(BuiltinsWebEntry, StoredQualifiedCallParsesWithoutAProfile) {
  // Stored text parses the same whatever profile is open: a qualified call
  // is refused only for a function every host provides.
  Arena arena;
  EXPECT_NE(parse_formula_entry("Sheet1!FILTERXML(1)", arena), nullptr);
  EXPECT_NE(parse_name_body("Sheet1!WEBSERVICE(1)", arena), nullptr);
  EXPECT_EQ(parse_formula_entry("Sheet1!ABS(1)", arena), nullptr);
}

TEST(BuiltinsWebEntry, MacQualifiedCallEvaluatesToName) {
  Workbook wb = Workbook::create();
  wb.set_excel_profile(mac_365_ja_jp_profile());
  EnteredSpellings spellings;
  std::string stored;
  parser::ParseFailure failure;
  ASSERT_EQ(enter_cell_formula(wb, spellings, 0, 1U, 1U, "=Sheet1!FILTERXML(1)", &stored, &failure),
            EntryResult::kStored);
  ASSERT_TRUE(static_cast<bool>(wb.set_cell_formula(0, 1U, 1U, stored)));
  ASSERT_TRUE(static_cast<bool>(wb.recalc(default_registry())));
  const Value v = wb.sheet(0).resolve_cell_value(1U, 1U);
  ASSERT_TRUE(v.is_error()) << v.debug_to_string();
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

// ---------------------------------------------------------------------------
// PY (stub)
// ---------------------------------------------------------------------------

TEST(BuiltinsWebPy, AlwaysReturnsName) {
  const Value v = EvalSource("=PY(\"1+1\")");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Name);
}

TEST(BuiltinsWebPy, PropagatesArgumentError) {
  const Value v = EvalSource("=PY(1/0)");
  ASSERT_TRUE(v.is_error());
  EXPECT_EQ(v.as_error(), ErrorCode::Div0);
}

}  // namespace
}  // namespace eval
}  // namespace formulon
