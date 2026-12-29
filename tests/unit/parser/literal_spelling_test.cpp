// Respelling the number literals of formula text: values printed by the
// formula-literal renderer and a touching unary sign absorbed.

#include "parser/literal_spelling.h"

#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "gtest/gtest.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {
namespace {

struct Case {
  std::string_view typed;
  std::string_view stored;
};

TEST(SpellNumberLiterals, MatchesStoredFormText) {
  const std::vector<Case> cases = {
      {"=+5", "=5"},
      {"=-5", "=-5"},
      {"=--5", "=--5"},
      {"=+-5", "=+-5"},
      {"=-+5", "=-5"},
      {"=++5", "=+5"},
      {"=---5", "=---5"},
      {"=+A1", "=+A1"},
      {"=-A1", "=-A1"},
      {"=--A1", "=--A1"},
      {"=+(5)", "=+(5)"},
      {"=-(5)", "=-(5)"},
      {"=--(5)", "=--(5)"},
      {"=+(-5)", "=+(-5)"},
      {"=1+-5", "=1+-5"},
      {"=1-+5", "=1-5"},
      {"=1--5", "=1--5"},
      {"=1++5", "=1+5"},
      {"=1*-0", "=1*0"},
      {"=-0", "=0"},
      {"=+0", "=0"},
      {"=--0", "=-0"},
      {"=-0+1", "=0+1"},
      {"=2^-0", "=2^0"},
      {"=-0.0", "=0"},
      {"=+0.0", "=0"},
      {"=-0*1", "=0*1"},
      {"=-A1+1", "=-A1+1"},
      {"=+A1+1", "=+A1+1"},
      {"=-SUM(1)", "=-SUM(1)"},
      {"=+SUM(1)", "=+SUM(1)"},
      {"=+\"a\"", "=+\"a\""},
      {"=-TRUE", "=-TRUE"},
      {"=+TRUE", "=+TRUE"},
      {"=-#N/A", "=-#N/A"},
      {"=+#N/A", "=+#N/A"},
      {"=-{1,2}", "=-{1,2}"},
      {"=+{1,2}", "=+{1,2}"},
      {"=- 5", "=- 5"},
      {"=+ 5", "=+ 5"},
      {"= -5", "= -5"},
      {"=1 + -5", "=1 + -5"},
      {"=-1E-309", "=0"},
      {"=--1E-309", "=-0"},
      {"=-1E-309*2", "=0*2"},
      {"=-(1E-309)", "=-(0)"},
      {"=1E-309", "=0"},
      {"=1.50", "=1.5"},
      {"=1.0", "=1"},
      {"=01", "=1"},
      {"=007", "=7"},
      {"=.5", "=0.5"},
      {"=5.", "=5"},
      {"=-.5", "=-0.5"},
      {"=1e3", "=1000"},
      {"=1E+3", "=1000"},
      {"=1E3", "=1000"},
      {"=1E03", "=1000"},
      {"=1.5E-3", "=0.0015"},
      {"=1E15", "=1000000000000000"},
      {"=1E16", "=10000000000000000"},
      {"=1E14", "=100000000000000"},
      {"=123456789012345", "=123456789012345"},
      {"=1234567890123456", "=1234567890123450"},
      {"=123456789012345678", "=123456789012345000"},
      {"=999999999999999", "=999999999999999"},
      {"=9999999999999999", "=9999999999999990"},
      {"=0.000001", "=0.000001"},
      {"=0.0000001", "=0.0000001"},
      {"=0.00001", "=0.00001"},
      {"=1E-5", "=0.00001"},
      {"=1E-4", "=0.0001"},
      {"=0.0001", "=0.0001"},
      {"=0.001", "=0.001"},
      {"=1E-6", "=0.000001"},
      {"=1E-7", "=0.0000001"},
      {"=1E-9", "=0.000000001"},
      {"=1E-10", "=0.0000000001"},
      {"=0.1", "=0.1"},
      {"=0.123456789012345678", "=0.123456789012345"},
      {"=1.23456789012345678", "=1.23456789012345"},
      {"=12345.678901234567", "=12345.6789012345"},
      {"=100", "=100"},
      {"=1E2", "=100"},
      {"=1.5E2", "=150"},
      {"=150E0", "=150"},
      {"=1E20", "=100000000000000000000"},
      {"=1.5E20", "=150000000000000000000"},
      {"=1.23E+100", "=1.23E+100"},
      {"=1E-100", "=1E-100"},
      {"=1E307", "=1E+307"},
      {"=1E-307", "=1E-307"},
      {"=9.999999999999999E307", "=9.99999999999999E+307"},
      {"=99999999999999.9", "=99999999999999.9"},
      {"=999999999999999.9", "=999999999999999"},
      {"=0.30000000000000004", "=0.3"},
      {"=1.0000000000000002", "=1"},
      {"=2.5E-15", "=0.0000000000000025"},
      {"=1E+00", "=1"},
      {"=0E5", "=0"},
      {"=0.000", "=0"},
      {"=00.5", "=0.5"},
      {"=1.e3", "=1000"},
      {"=.5e1", "=5"},
      {"=5.E1", "=50"},
      {"=1234567890123456789012345678901234567890123456789012345678901234567890", "=1.23456789012345E+69"},
      {"={-0,+1,-1.50}", "={0,1,-1.5}"},
      {"={1.0,01,.5}", "={1,1,0.5}"},
      {"={1E3,1E16,0.0000001}", "={1000,10000000000000000,0.0000001}"},
      {"={-5;+5}", "={-5;5}"},
      {"=SUM(-0,+1)", "=SUM(0,1)"},
      {"=ABS(-0.0)", "=ABS(0)"},
      {"=SUM(+A1,-A1)", "=SUM(+A1,-A1)"},
      {"=SUM(1.50,1E3)", "=SUM(1.5,1000)"},
      {"=ROUND(1.50,01)", "=ROUND(1.5,1)"},
      {"=5%", "=5%"},
      {"=-5%", "=-5%"},
      {"=+5%", "=5%"},
      {"=5%%", "=5%%"},
      {"=1.50%", "=1.5%"},
      {"=-0%", "=0%"},
      {"=A1%", "=A1%"},
      {"=-A1%", "=-A1%"},
      {"=1E3%", "=1000%"},
      {"=1+2", "=1+2"},
      {"=1 +2", "=1 +2"},
      {"=(5)", "=(5)"},
      {"=((5))", "=((5))"},
      {"=1=1.0", "=1=1"},
      {"=\"1.50\"", "=\"1.50\""},
      {"=-\"5\"", "=-\"5\""},
      {"=1E17", "=100000000000000000"},
      {"=1E18", "=1000000000000000000"},
      {"=1E19", "=10000000000000000000"},
      {"=1E21", "=1E+21"},
      {"=1E22", "=1E+22"},
      {"=1E23", "=1E+23"},
      {"=1E24", "=1E+24"},
      {"=1E25", "=1E+25"},
      {"=1E26", "=1E+26"},
      {"=1E27", "=1E+27"},
      {"=1E28", "=1E+28"},
      {"=1E29", "=1E+29"},
      {"=1E30", "=1E+30"},
      {"=1.5E19", "=15000000000000000000"},
      {"=1.5E21", "=1.5E+21"},
      {"=1.5E22", "=1.5E+22"},
      {"=1.23456789012345E20", "=123456789012345000000"},
      {"=1.23456789012345E21", "=1.23456789012345E+21"},
      {"=123456789012345E6", "=123456789012345000000"},
      {"=123456789012345E7", "=1.23456789012345E+21"},
      {"=1.2E21", "=1.2E+21"},
      {"=9.99999999999999E20", "=999999999999999000000"},
      {"=-1E21", "=-1E+21"},
      {"=-1E20", "=-100000000000000000000"},
      {"=1E99", "=1E+99"},
      {"=1E100", "=1E+100"},
      {"=1.5E100", "=1.5E+100"},
      {"=1E+5", "=100000"},
      {"=1.5E5", "=150000"},
      {"=1E-11", "=0.00000000001"},
      {"=1E-12", "=0.000000000001"},
      {"=1E-13", "=0.0000000000001"},
      {"=1E-14", "=0.00000000000001"},
      {"=1E-15", "=0.000000000000001"},
      {"=1E-16", "=0.0000000000000001"},
      {"=1E-17", "=0.00000000000000001"},
      {"=1E-18", "=0.000000000000000001"},
      {"=1E-19", "=0.0000000000000000001"},
      {"=1E-20", "=1E-20"},
      {"=1E-21", "=1E-21"},
      {"=1E-22", "=1E-22"},
      {"=1E-23", "=1E-23"},
      {"=1E-24", "=1E-24"},
      {"=1E-25", "=1E-25"},
      {"=1E-26", "=1E-26"},
      {"=1E-27", "=1E-27"},
      {"=1E-28", "=1E-28"},
      {"=1E-29", "=1E-29"},
      {"=1E-30", "=1E-30"},
      {"=2.5E-16", "=0.00000000000000025"},
      {"=2.5E-17", "=0.000000000000000025"},
      {"=2.5E-18", "=0.0000000000000000025"},
      {"=2.5E-19", "=2.5E-19"},
      {"=2.5E-20", "=2.5E-20"},
      {"=1.23456789012345E-5", "=0.0000123456789012345"},
      {"=1.23456789012345E-10", "=1.23456789012345E-10"},
      {"=1.23456789012345E-15", "=1.23456789012345E-15"},
      {"=1.23456789012345E-16", "=1.23456789012345E-16"},
      {"=1.23456789012345E-20", "=1.23456789012345E-20"},
      {"=1.2345E-18", "=1.2345E-18"},
      {"=1.2345E-19", "=1.2345E-19"},
      {"=-1E-20", "=-1E-20"},
      {"=-1E-21", "=-1E-21"},
      {"=1.5E-99", "=1.5E-99"},
      {"=1E-99", "=1E-99"},
      {"=-+0", "=-0"},
      {"=+-0", "=+0"},
      {"=- 0", "=- 0"},
      {"=-+ 5", "=-+ 5"},
      {"=+ -5", "=+ -5"},
      {"=-(-0)", "=-(0)"},
      {"=+0%", "=0%"},
      {"=1+ +5", "=1+ 5"},
      {"=1+(+5)", "=1+(5)"},
      {"=+5+1", "=5+1"},
      {"=(+5)", "=(5)"},
      {"=SUM(+5)", "=SUM(5)"},
      {"=SUM(+ 5)", "=SUM(+ 5)"},
      {"=+1E-309", "=0"},
      {"=-+1E-309", "=-0"},
      {"=+-1E-309", "=+0"},
      {"=+5&\"\"", "=5&\"\""},
      {"=-5^2", "=-5^2"},
      {"=-A1^2", "=-A1^2"},
      {"=2^+3", "=2^3"},
      {"=2^-3", "=2^-3"},
      {"=- -5", "=- -5"},
      {"=-(+5)", "=-(5)"},
      {"=+-+5", "=+-5"},
      {"=-+-5", "=-+-5"},
      {"=+--5", "=+--5"},
      {"=1*+5", "=1*5"},
      {"=1/+5", "=1/5"},
      {"=1&+5", "=1&5"},
      {"=1=+5", "=1=5"},
      {"=1<-0", "=1<0"},
      {"=+-0%", "=+0%"},
      {"=-+0%", "=-0%"},
      {"=(-0)", "=(0)"},
      {"=(+0)", "=(0)"},
      {"={+0}", "={0}"},
      {"={-0.0}", "={0}"},
      {"={1E20}", "={100000000000000000000}"},
      {"={1E21}", "={1E+21}"},
      {"={1E-20}", "={1E-20}"},
      {"={+5,-0,1.50}", "={5,0,1.5}"},
      {"=+{1,2}+1", "=+{1,2}+1"},
      {"=+A1:A2", "=+A1:A2"},
      {"=-0-0", "=0-0"},
      {"=--1E-309*1", "=-0*1"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(spell_number_literals(c.typed), c.stored) << c.typed;
  }
}

TEST(SpellNumberLiterals, OnlyTheTouchingUnarySignIsAbsorbed) {
  EXPECT_EQ(spell_number_literals("=1-5"), "=1-5");
  EXPECT_EQ(spell_number_literals("=1+5"), "=1+5");
  EXPECT_EQ(spell_number_literals("=A1-0"), "=A1-0");
  EXPECT_EQ(spell_number_literals("=(1)-0"), "=(1)-0");
  EXPECT_EQ(spell_number_literals("=5%-0"), "=5%-0");
  EXPECT_EQ(spell_number_literals("=\"a\"&+5"), "=\"a\"&5");
  EXPECT_EQ(spell_number_literals("=1 -0"), "=1 -0");
  EXPECT_EQ(spell_number_literals("=1+ -0"), "=1+ 0");
}

TEST(SpellNumberLiterals, WhitespaceIsKeptAndBlocksAbsorption) {
  EXPECT_EQ(spell_number_literals("=- 1.50"), "=- 1.5");
  EXPECT_EQ(spell_number_literals("= 1.50 + 2.0 "), "= 1.5 + 2 ");
  EXPECT_EQ(spell_number_literals("=sum( +1.0 )"), "=sum( 1 )");
}

TEST(SpellNumberLiterals, NonLiteralTextIsUntouched) {
  EXPECT_EQ(spell_number_literals("=\"1.50\"&\"-0\""), "=\"1.50\"&\"-0\"");
  EXPECT_EQ(spell_number_literals("=SUM(1:03)"), "=SUM(1:03)");
  EXPECT_EQ(spell_number_literals("=SUM($1:$3)+1.0"), "=SUM($1:$3)+1");
  EXPECT_EQ(spell_number_literals("=$1+1.0"), "=$1+1");
  EXPECT_EQ(spell_number_literals("=Table1[[#This Row],[1.50]]+1.0"), "=Table1[[#This Row],[1.50]]+1");
  EXPECT_EQ(spell_number_literals("='2024'!A1+1.0"), "='2024'!A1+1");
  EXPECT_EQ(spell_number_literals("=LOG10(1.0E2)"), "=LOG10(100)");
}

TEST(SpellNumberLiterals, LeadingEqualSignIsOptional) {
  EXPECT_EQ(spell_number_literals("+1.50"), "1.5");
  EXPECT_EQ(spell_number_literals("1-+5"), "1-5");
  EXPECT_EQ(spell_number_literals(""), "");
  EXPECT_EQ(spell_number_literals("="), "=");
}

TEST(SpellNumberLiterals, RejectedRunsAreLeftAlone) {
  EXPECT_EQ(spell_number_literals("=-1E-310+1.50"), "=-1E-310+1.5");
  EXPECT_EQ(spell_number_literals("=1.50+\"open"), "=1.5+\"open");
}

TEST(SpellNumberLiterals, IdempotentOnTextWithoutASurvivingTouchingSign) {
  const std::vector<std::string_view> stored = {
      "=1.5",
      "=1000",
      "=1E+21",
      "=-1E+21",
      "=0.0000000000000000001",
      "={5,0,1.5}",
      "=-5",
      "=--5",
      "=+-5",
      "=-+-5",
      "=1+ 5",
      "=- 5",
      "=-(0)",
      "=SUM(0,1)",
      "=1-5",
      "=1.2345E-18",
      "=1.23456789012345E+69",
      "=-5^2",
      "=5%",
      "=+A1",
      "=-\"5\"",
      "=+{1,2}+1",
      "=-0.5",
      "=0-0",
  };
  for (const std::string_view text : stored) {
    EXPECT_EQ(spell_number_literals(text), text) << text;
  }
}

TEST(SpellNumberLiterals, SurvivingTouchingSignIsAbsorbedOnReentry) {
  EXPECT_EQ(spell_number_literals(spell_number_literals("=++5")), "=5");
  EXPECT_EQ(spell_number_literals(spell_number_literals("=--0")), "=0");
}

TEST(DropUnkeptWhitespace, MatchesStoredFormText) {
  const std::vector<Case> cases = {
      {"=SUM( 1 , 2 )", "=SUM( 1, 2 )"},
      {"=IF( A1 >0 , 1 , 2 )", "=IF( A1 >0, 1, 2 )"},
      {"=SUM(1 ,\n2)", "=SUM(1,\n2)"},
      {"=SUM(A1 :A2)", "=SUM(A1:A2)"},
      {"=SUM(A1: A2)", "=SUM(A1:A2)"},
      {"=SUM(A1 : A2)", "=SUM(A1:A2)"},
      {"=SUM(A:A , 1 : 3)", "=SUM(A:A, 1:3)"},
      {"={1, 2}", "={1,2}"},
      {"={ 1,2}", "={1,2}"},
      {"={ 1 , 2 ; 3 , 4 }", "={1,2;3,4}"},
      {"={\"a b\", \" c \"}", "={\"a b\",\" c \"}"},
      {"=1+2 ", "=1+2"},
      {"=1+2   ", "=1+2"},
      {"=1+2\n", "=1+2"},
      {"= 1+2 ", "= 1+2"},
      {"=SUM(1, 2) \n ", "=SUM(1, 2)"},
      {"=1+ \n2", "=1+\n2"},
      {"=1+  \n 2", "=1+\n 2"},
      {"=1+ \n \n2", "=1+\n\n2"},
      {"=SUM(1 \n)", "=SUM(1\n)"},
      {"=LET(x, 1, \n x)", "=LET(x, 1,\n x)"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(drop_unkept_whitespace(c.typed), c.stored) << c.typed;
  }
}

TEST(DropUnkeptWhitespace, KeepsWhitespaceThatHasAPlaceInTheFormula) {
  const std::vector<std::string_view> kept = {
      "=- 5",
      "=-  5",
      "=1 +2",
      "=1+ 2",
      "=1  +   2",
      "=SUM(1, 2)",
      "=SUM(1,\n2)",
      "=1+\n2",
      "= 1",
      "=  1+2",
      "=\n1+2",
      "=(1 )+2",
      "=( 1+2 )",
      "=1 + -5",
      "=A1 A1",
      "=A1  A1",
      "=A1:A3 A2:A4",
      "=1 &\"a\"",
      "=-( 5)",
      "=5 %",
      "=SUM(\n1)",
      "=A1 =1",
      "=1 <> 2",
      "=1 ^ 2",
      "=\"a\" & \"b\"",
      "=-\n5",
      "=\"x , y : z \"",
      "=Table1[[#This Row], [Col]]",
      "=1+ (2)",
      "=SUM(1\n)",
      "=NOW( )",
      "=LET(x, 1,\n x)",
      "=(A1, A2)",
      "=\"a \nb\"",
  };
  for (const std::string_view text : kept) {
    EXPECT_EQ(drop_unkept_whitespace(text), text) << text;
  }
}

TEST(DropUnkeptWhitespace, LeadingEqualSignIsOptional) {
  EXPECT_EQ(drop_unkept_whitespace("SUM( 1 , 2 ) "), "SUM( 1, 2 )");
  EXPECT_EQ(drop_unkept_whitespace(" 1+2 "), " 1+2");
  EXPECT_EQ(drop_unkept_whitespace(""), "");
  EXPECT_EQ(drop_unkept_whitespace("= "), "=");
}

TEST(SpellEnteredFormula, DropsWhitespaceAndRespellsLiterals) {
  const std::vector<Case> cases = {
      {"=SUM( +1.50 , 2 ) ", "=SUM( 1.5, 2 )"},
      {"=1+ +5", "=1+ 5"},
      {"={+5, -0, 1.50}", "={5,0,1.5}"},
      {"=OFFSET($A$1,+0,-0,3,1)", "=OFFSET($A$1,0,0,3,1)"},
      {"=OFFSET($A$1,0,0,1E3/1E3+2,1)", "=OFFSET($A$1,0,0,1000/1000+2,1)"},
      {"=+$A$1:$A$3", "=+$A$1:$A$3"},
      {"=\"1.50,1E3,+5\"", "=\"1.50,1E3,+5\""},
      {"=S!$A$1+-0", "=S!$A$1+0"},
      {"=- 5", "=- 5"},
      {"=1E21 ", "=1E+21"},
  };
  for (const Case& c : cases) {
    EXPECT_EQ(spell_entered_formula(c.typed), c.stored) << c.typed;
  }
}

TEST(SpellEnteredFormula, IdempotentOnStoredText) {
  const std::vector<std::string_view> stored = {
      "=SUM( 1, 2 )", "=IF( A1 >0, 1, 2 )",
      "=SUM(1,\n2)",  "=SUM(A1:A2)",
      "={1,2}",       "= 1+2",
      "=1+ 5",        "=- 5",
      "=A1:A3 A2:A4", "=A1  A1",
      "=5 %",         "=1E+21",
      "=S!A1+1.5",    "=+$A$1:$A$3",
      "=-( 5)",       "=\n1+2",
      "=1 + -5",      "=0%",
  };
  for (const std::string_view text : stored) {
    EXPECT_EQ(spell_entered_formula(text), text) << text;
  }
}

bool IsTestFunction(std::string_view name) {
  return name == "SUM" || name == "LOG10" || name == "NOW";
}

TEST(HasRefusedWhitespace, RefusesTabCarriageReturnAndSpacedCall) {
  const std::vector<std::string_view> refused = {
      "=1\t+2", "=SUM(1,\r\n2)", "=1+\r2", "=SUM (1)", "=SUM\n(1)", "=LOG10 (100)", "=1+NOW ()", "SUM (1)",
  };
  for (const std::string_view text : refused) {
    EXPECT_TRUE(has_refused_whitespace(text, &IsTestFunction)) << text;
  }
}

TEST(HasRefusedWhitespace, AcceptsKeptWhitespaceAndIntersections) {
  const std::vector<std::string_view> accepted = {
      "=1+ (2)",  "=SUM(1\n)",    "=NOW( )",     "=1+ \n2",   "=(A1, A2)",
      "=A1 (A1)", "=Rng (A1:B2)", "=S!SUM (A1)", "=\"a\tb\"", "=Table1[[#This Row], [Col]]",
      "",
  };
  for (const std::string_view text : accepted) {
    EXPECT_FALSE(has_refused_whitespace(text, &IsTestFunction)) << text;
  }
}

const char* TestBuiltin(std::string_view name) {
  for (const char* builtin : {"SUM", "IFERROR", "XLOOKUP", "PI", "LET", "LAMBDA", "ISERROR", "INDIRECT", "LOG10"}) {
    if (strings::case_insensitive_eq(name, builtin)) {
      return builtin;
    }
  }
  return nullptr;
}

// `BookName` is a workbook-scope name no sheet defines; `Print_Area` is a built-in reached through `[0]`.
OwnName TestOwn(const void*, EnteredNameKind kind, std::string_view typed, std::string_view sheet) {
  if (kind == EnteredNameKind::kDefinedName && sheet == "[0]" && strings::case_insensitive_eq(typed, "print_area")) {
    return {"_xlnm.Print_Area", true};
  }
  if (kind == EnteredNameKind::kDefinedName && strings::case_insensitive_eq(typed, "BookName")) {
    return {"BookName", !sheet.empty()};
  }
  std::vector<std::string_view> own;
  switch (kind) {
    case EnteredNameKind::kSheet:
      own = {"Sheet1", "Sheet2", "My Data", "Src", "C"};
      break;
    case EnteredNameKind::kDefinedName:
      own = {"MyName"};
      break;
    case EnteredNameKind::kTable:
      own = {"Table1"};
      break;
  }
  for (const std::string_view name : own) {
    if (strings::case_insensitive_eq(typed, name)) {
      return {name};
    }
  }
  return {};
}

// First spellings of unknown calls and names, as a workbook records them.
struct UnknownNames {
  std::vector<std::string> seen;
};

std::string_view TestUnknownName(const void* ctx, std::string_view typed) {
  auto& calls = *static_cast<UnknownNames*>(const_cast<void*>(ctx));
  for (const std::string& spelling : calls.seen) {
    if (strings::case_insensitive_eq(spelling, typed)) {
      return spelling;
    }
  }
  calls.seen.emplace_back(typed);
  return calls.seen.back();
}

std::string SpellNames(std::string_view text, UnknownNames* calls = nullptr) {
  UnknownNames local;
  return spell_entered_names(text,
                             EnteredNames{&TestBuiltin, &TestOwn, &TestUnknownName, calls != nullptr ? calls : &local});
}

TEST(SpellEnteredNames, UpperCasesBuiltinsReferencesErrorsAndBooleans) {
  EXPECT_EQ(SpellNames("=sum(a2,$c$2:d3)"), "=SUM(A2,$C$2:D3)");
  EXPECT_EQ(SpellNames("=sum(c:c)+sum($a:b)"), "=SUM(C:C)+SUM($A:B)");
  EXPECT_EQ(SpellNames("=a$2+$a3"), "=A$2+$A3");
  EXPECT_EQ(SpellNames("=IFERROR(a2:c3 b2:d4,0)"), "=IFERROR(A2:C3 B2:D4,0)");
  EXPECT_EQ(SpellNames("=iserror(#div/0!)"), "=ISERROR(#DIV/0!)");
  EXPECT_EQ(SpellNames("=true"), "=TRUE");
  EXPECT_EQ(SpellNames("=false()"), "=FALSE()");
  EXPECT_EQ(SpellNames("=pi( )"), "=PI( )");
  EXPECT_EQ(SpellNames("=log10(100)"), "=LOG10(100)");
  EXPECT_EQ(SpellNames("=_xlfn.xlookup(1,{1},{2})"), "=XLOOKUP(1,{1},{2})");
}

// `S1:S2!name` is the name `S1` ranged with `S2!name`: a book-scope name through `S2` is written `[0]!name`, and a
// quoted `S1` keeps its quotes only where the name needs them.
TEST(SpellEnteredNames, ASpanBeforeANameIsARangeOverNames) {
  const struct {
    const char* typed;
    const char* stored;
  } kRows[] = {
      // `=SUM(Sheet1:Sheet2!nm)`.
      {"=SUM(Sheet1:Sheet2!BookName)", "=SUM(Sheet1:[0]!BookName)"},
      // `=SUM(Sheet2:Sheet1!nm)`.
      {"=SUM(Sheet2:Sheet1!BookName)", "=SUM(Sheet2:[0]!BookName)"},
      // `SUM(A1:Sheet2!nm)`.
      {"=SUM(A1:Sheet2!BookName)", "=SUM(A1:[0]!BookName)"},
      // `SUM('Sheet1':Sheet2!nm)`, `SUM('Nope':Sheet2!nm)` and `SUM('My Sheet':Sheet2!nm)`.
      {"=SUM('Sheet1':Sheet2!BookName)", "=SUM(Sheet1:[0]!BookName)"},
      {"=SUM('Nope':Sheet2!BookName)", "=SUM(Nope:[0]!BookName)"},
      {"=SUM('My Data':Sheet2!BookName)", "=SUM('My Data':[0]!BookName)"},
      // `SUM('Sheet1':'Sheet2'!nm)` and `SUM(Sheet1:'My Sheet'!nm)`.
      {"=SUM('Sheet1':'Sheet2'!BookName)", "=SUM(Sheet1:[0]!BookName)"},
      {"=SUM(Sheet1:'My Data'!BookName)", "=SUM(Sheet1:[0]!BookName)"},
      // `SUM(Nope:Sheet2!nm)`.
      {"=SUM(Nope:Sheet2!BookName)", "=SUM(Nope:[0]!BookName)"},
      // `SUM(Sheet1:'Sheet2'!snm)`: the quotes drop, the name is the sheet's own.
      {"=SUM(Sheet1:'Sheet2'!snm)", "=SUM(Sheet1:Sheet2!snm)"},
      // `=SUM(Sheet1:Sheet2!snm)` and `=SUM(Sheet1:Sheet2!undefnm)` keep their typed spelling.
      {"=SUM(Sheet1:Sheet2!snm)", "=SUM(Sheet1:Sheet2!snm)"},
      {"=SUM(Sheet1:Sheet2!undefnm)", "=SUM(Sheet1:Sheet2!undefnm)"},
  };
  for (const auto& row : kRows) {
    EXPECT_EQ(SpellNames(row.typed), row.stored) << row.typed;
  }
}

TEST(SpellEnteredNames, DropsLeadingZerosFromCellRows) {
  EXPECT_EQ(SpellNames("=a00000001"), "=A1");
  EXPECT_EQ(SpellNames("=$a$0007+xfd01"), "=$A$7+XFD1");
  EXPECT_EQ(SpellNames("=sum(a00000001:c02)"), "=SUM(A1:C2)");
  EXPECT_EQ(SpellNames("=a10+a100"), "=A10+A100");
  EXPECT_EQ(SpellNames("=\"a01\"&a001048577"), "=\"a01\"&a001048577");
}

TEST(SpellEnteredNames, KeepsStringsNamesStructuredRefsAndWhitespace) {
  EXPECT_EQ(SpellNames("=\"abc\"&indirect(\"a2\")"), "=\"abc\"&INDIRECT(\"a2\")");
  EXPECT_EQ(SpellNames("=myname+abc"), "=MyName+abc");
  EXPECT_EQ(SpellNames("=sum(table1[[#this row],[col a]])"), "=SUM(Table1[[#this row],[col a]])");
  EXPECT_EQ(SpellNames("=sum( a1 ,\n b2 )"), "=SUM( A1 ,\n B2 )");
  EXPECT_EQ(SpellNames("=[Book.xlsx]sheet1!a1"), "=[Book.xlsx]sheet1!A1");
}

TEST(SpellEnteredNames, RequalifiesAWorkbookNameItsSheetDoesNotDefine) {
  EXPECT_EQ(SpellNames("=sheet2!bookname+sheet2!myname+bookname"), "=[0]!BookName+Sheet2!MyName+BookName");
  EXPECT_EQ(SpellNames("='my data'!bookname"), "=[0]!BookName");
  // An external qualifier is not requalified. Before a name a span is a range over names (`=SUM(Sheet1:Sheet2!nm)`
  // is stored as `SUM(Sheet1:[0]!nm)`); the left name keeps its typed spelling.
  EXPECT_EQ(SpellNames("=sheet1:sheet2!bookname"), "=sheet1:[0]!BookName");
  EXPECT_EQ(SpellNames("=[1]sheet2!x"), "=[1]sheet2!x");
}

TEST(SpellEnteredNames, ReadsANameAfterTheSelfBookQualifierAsOwn) {
  EXPECT_EQ(SpellNames("=sum([0]!print_area)"), "=SUM([0]!_xlnm.Print_Area)");
  EXPECT_EQ(SpellNames("=sum([0]!Print_Area)"), "=SUM([0]!_xlnm.Print_Area)");
  // Any other book keeps its name as typed.
  EXPECT_EQ(SpellNames("=sum([Src]!print_area)"), "=SUM([Src]!print_area)");
  EXPECT_EQ(SpellNames("=sum([1]!print_area)"), "=SUM([1]!print_area)");
}

TEST(SpellEnteredNames, RespellsSheetQualifiers) {
  EXPECT_EQ(SpellNames("=sheet2!a1"), "=Sheet2!A1");
  EXPECT_EQ(SpellNames("='sheet2'!a1"), "=Sheet2!A1");
  EXPECT_EQ(SpellNames("='my data'!a1"), "='My Data'!A1");
  EXPECT_EQ(SpellNames("=sum(SHEET1:sheet2!a2)"), "=SUM(Sheet1:Sheet2!A2)");
  // A 3-D span whose sheet needs quotes stays as typed rather than reading as a column range.
  EXPECT_EQ(SpellNames("=sum(Src:C!a1)"), "=SUM(Src:C!A1)");
  EXPECT_EQ(SpellNames("=sum(src:c!a1)"), "=SUM(src:c!A1)");
  EXPECT_EQ(SpellNames("=nosuch!a1"), "=nosuch!A1");
}

TEST(SpellEnteredNames, FoldsParametersAndUnknownNamesToTheirFirstSpelling) {
  EXPECT_EQ(SpellNames("=let(Xy,1,xY+1)"), "=LET(Xy,1,Xy+1)");
  EXPECT_EQ(SpellNames("=let(x,1,X+1)"), "=LET(x,1,x+1)");
  EXPECT_EQ(SpellNames("=lambda(Ab,aB+1)(2)"), "=LAMBDA(Ab,Ab+1)(2)");
  // An optional parameter binds its uses too, ahead of a workbook name of the same spelling.
  EXPECT_EQ(SpellNames("=lambda([MYNAME],myname+1)(2)"), "=LAMBDA([MYNAME],MYNAME+1)(2)");
  EXPECT_EQ(SpellNames("=lambda(x, [ MYNAME ] ,myname+x)(2)"), "=LAMBDA(x, [ MYNAME ] ,MYNAME+x)(2)");
  EXPECT_EQ(SpellNames("=lambda(x,Table1[MYNAME]+myname)(2)"), "=LAMBDA(x,Table1[MYNAME]+MyName)(2)");
  EXPECT_EQ(SpellNames("=let(f,lambda(v,V*2),F(3))"), "=LET(f,LAMBDA(v,v*2),f(3))");
  EXPECT_EQ(SpellNames("=IFERROR(foo(1),0)"), "=IFERROR(foo(1),0)");
  EXPECT_EQ(SpellNames("=IFERROR(FOO(1)+fOo(2),0)"), "=IFERROR(FOO(1)+FOO(2),0)");
  EXPECT_EQ(SpellNames("=let(_X1,1,_x1+1)"), "=LET(_X1,1,_X1+1)");
  // A parameter matches as defined and unknown names do: Unicode case and width fold.
  EXPECT_EQ(SpellNames("=LET(ä,1,Ä)"), "=LET(ä,1,ä)");
  EXPECT_EQ(SpellNames("=LET(ｘ,1,x)"), "=LET(ｘ,1,ｘ)");
  EXPECT_EQ(SpellNames("=LAMBDA(ｖ,V*2)(3)"), "=LAMBDA(ｖ,ｖ*2)(3)");
  // Accents do not fold.
  EXPECT_EQ(SpellNames("=LET(a,1,ä)"), "=LET(a,1,ä)");

  // The first spelling the workbook saw wins across formulas.
  UnknownNames calls;
  EXPECT_EQ(SpellNames("=IFERROR(foo(1),0)", &calls), "=IFERROR(foo(1),0)");
  EXPECT_EQ(SpellNames("=IFERROR(FOO(1),0)", &calls), "=IFERROR(foo(1),0)");
  // An unknown name shares the table with calls, and so does a local-sheet-qualified one.
  EXPECT_EQ(SpellNames("=FOO+1", &calls), "=foo+1");
  EXPECT_EQ(SpellNames("=bar+1", &calls), "=bar+1");
  EXPECT_EQ(SpellNames("=BAR(1)", &calls), "=bar(1)");
  EXPECT_EQ(SpellNames("=Sheet1!undefq+1", &calls), "=Sheet1!undefq+1");
  EXPECT_EQ(SpellNames("=SHEET1!UNDEFQ+2", &calls), "=Sheet1!undefq+2");
  // A name qualified by this workbook shares it too.
  EXPECT_EQ(SpellNames("=[0]!undefz+1", &calls), "=[0]!undefz+1");
  EXPECT_EQ(SpellNames("=[0]!UNDEFZ+2", &calls), "=[0]!undefz+2");
  EXPECT_EQ(SpellNames("=UNDEFZ+3", &calls), "=undefz+3");
}

// Local sheets A, B, C; the external book `/d/[X.xlsx]` lists P then Q.
std::size_t TestSheetPosition(const void*, std::string_view path, std::string_view book, std::string_view sheet) {
  if (book.empty()) {
    return sheet.size() == 1U && sheet[0] >= 'A' && sheet[0] <= 'C' ? static_cast<std::size_t>(sheet[0] - 'A')
                                                                    : kUnknownSheet;
  }
  if ((path.empty() || path == "/d/") && book == "X.xlsx") {
    return sheet == "P" ? 0U : sheet == "Q" ? 1U : kUnknownSheet;
  }
  return kUnknownSheet;
}

std::string OrderSpans(std::string_view text) {
  return order_sheet_spans(text, SheetOrder{&TestSheetPosition, nullptr});
}

TEST(OrderSheetSpans, WritesAReversedSpanFirstToLast) {
  EXPECT_EQ(OrderSpans("=SUM(C:A!A1)"), "=SUM(A:C!A1)");
  EXPECT_EQ(OrderSpans("=SUM(C:B!A1:B2)+C:A!B1"), "=SUM(B:C!A1:B2)+A:C!B1");
  EXPECT_EQ(OrderSpans("=SUM('C:A'!A1)"), "=SUM('A:C'!A1)");
  EXPECT_EQ(OrderSpans("=SUM([X.xlsx]Q:P!A1)"), "=SUM([X.xlsx]P:Q!A1)");
  EXPECT_EQ(OrderSpans("=SUM('/d/[X.xlsx]Q:P'!A1)"), "=SUM('/d/[X.xlsx]P:Q'!A1)");
}

// `SUM(Sheet2:Sheet1!snm)` is stored as typed: the span before a name is no span to order.
TEST(OrderSheetSpans, ASpanBeforeANameIsNotOrdered) {
  EXPECT_EQ(OrderSpans("=SUM(C:A!snm)"), "=SUM(C:A!snm)");
  EXPECT_EQ(OrderSpans("=SUM(C:A!A1)"), "=SUM(A:C!A1)");
}

TEST(OrderSheetSpans, KeepsEverythingElseVerbatim) {
  for (const char* text :
       {"=SUM(A:C!A1)", "=SUM(C:Z!A1)", "=SUM([Y.xlsx]Q:P!A1)", "=C!A1+B!A1", "=SUM(C:A)", "=\"C:A!A1\""}) {
    EXPECT_EQ(OrderSpans(text), text);
  }
  EXPECT_EQ(OrderSpans("=SUM( C:A!A1 )"), "=SUM( A:C!A1 )");
}

std::size_t SpacedSheetPosition(const void*, std::string_view, std::string_view book, std::string_view sheet) {
  if (!book.empty()) {
    return kUnknownSheet;
  }
  return sheet == "Data" ? 0U : sheet == "Mid" ? 1U : sheet == "My Sheet" ? 2U : kUnknownSheet;
}

std::string JoinSpans(std::string_view text) {
  return order_sheet_spans(text, SheetOrder{&SpacedSheetPosition, nullptr});
}

// Mac Excel stores and opens a quoted first sheet and a bare last one as one
// span in tab order, quoted as a unit only when a sheet needs quotes.
TEST(OrderSheetSpans, AQuotedFirstSheetJoinsTheSpan) {
  EXPECT_EQ(JoinSpans("=SUM('My Sheet':Mid!A1:A2)"), "=SUM('Mid:My Sheet'!A1:A2)");
  EXPECT_EQ(JoinSpans("='My Sheet':Data!A1"), "='Data:My Sheet'!A1");
  EXPECT_EQ(JoinSpans("='Data':Mid!A1"), "=Data:Mid!A1");
}

TEST(OrderSheetSpans, AQuotedFirstSheetElsewhereIsKept) {
  for (const char* text : {"=\"'My Sheet':Mid!A1\"", "=T[['My Sheet':Mid]]", "='[X.xlsx]My Sheet':Mid!A1",
                           "=SUM('My Sheet':Mid!nm)", "='Nope':Mid!A1"}) {
    EXPECT_EQ(JoinSpans(text), text);
  }
}

// Mac Excel drops the quotes of a span quoted as a unit when neither sheet needs them.
TEST(OrderSheetSpans, ASpanQuotedAsAUnitKeepsOnlyNeededQuotes) {
  EXPECT_EQ(JoinSpans("=SUM('Data:Mid'!A1)"), "=SUM(Data:Mid!A1)");
  EXPECT_EQ(JoinSpans("=SUM('Mid:Data'!A1)"), "=SUM(Data:Mid!A1)");
  EXPECT_EQ(JoinSpans("=SUM('My Sheet:Mid'!A1)"), "=SUM('Mid:My Sheet'!A1)");
  for (const char* text : {"=SUM('Data:My Sheet'!A1)", "=SUM('Nope:Mid'!A1)", "=SUM('Data:Mid'!nm)", "='Data'!A1"}) {
    EXPECT_EQ(JoinSpans(text), text);
  }
}

// Mac Excel links `'Sheet1:Sheet2'!nm` and `'a:b:c'!nm` to a file named by the span, and stores
// `'A b:Cd':Sheet2!nm` as a name ranged with `Sheet2!nm`; `'Host:Nope'!A1` is a 3-D reference.
TEST(BindQuotedSpanNames, AQuotedSpanBeforeANameBecomesABookQualifier) {
  EXPECT_EQ(bind_quoted_span_names("=SUM('Sheet1:Sheet2'!nm)"), "=SUM('[Sheet1:Sheet2]'!nm)");
  EXPECT_EQ(bind_quoted_span_names("=SUM('a:b:c'!nm)"), "=SUM('[a:b:c]'!nm)");
  for (const char* text :
       {"=SUM('A b:Cd':Sheet2!nm)", "=SUM('Host:Nope'!A1)", "=SUM('[Sheet1:Sheet2]'!nm)", "=\"'S1:S2'!nm\""}) {
    EXPECT_EQ(bind_quoted_span_names(text), text);
  }
}

// One area token is stored top-left first, each axis on its own with its `$`.
TEST(OrderAreaCorners, OrdersEachAxisOfOneAreaToken) {
  const std::pair<const char*, const char*> cases[] = {
      {"=SUM(D3:F1)", "=SUM(D1:F3)"},
      {"=SUM(F3:D1)", "=SUM(D1:F3)"},
      {"=SUM(F1:D3)", "=SUM(D1:F3)"},
      {"=SUM($D$3:F1)", "=SUM($D1:F$3)"},
      {"=SUM(D$3:$F1)", "=SUM(D1:$F$3)"},
      {"=SUM(D3:D1)", "=SUM(D1:D3)"},
      {"=SUM(F1:D1)", "=SUM(D1:F1)"},
      {"=SUM(F:D)", "=SUM(D:F)"},
      {"=SUM(3:1)", "=SUM(1:3)"},
      {"=SUM($F:D)", "=SUM(D:$F)"},
      {"=SUM(3:$1)", "=SUM($1:3)"},
      {"=SUM(s_k13!D3:F1)", "=SUM(s_k13!D1:F3)"},
      {"=SUM(s_k13:s_k14!F3:D1)", "=SUM(s_k13:s_k14!D1:F3)"},
      {"=SUM('My Sheet'!F3:D1)", "=SUM('My Sheet'!D1:F3)"},
      {"=SUM(F3:D1:H2)", "=SUM(D1:F3:H2)"},
      {"=F3:D1", "=D1:F3"},
      {"=INDEX(F3:D1,1,1)", "=INDEX(D1:F3,1,1)"},
      {"=SUM($D$3:$F$1)", "=SUM($D$1:$F$3)"},
      {"=SUM(D$3:D$1)", "=SUM(D$1:D$3)"},
      {"=SUM($D3:D1)", "=SUM($D1:D3)"},
      {"=SUM($D$3:F1#)", "=SUM($D1:F$3#)"},
      {"=SUM(D3:$F$1#)", "=SUM(D$1:$F3#)"},
      {"=SUM(D3:A1:F1#)", "=SUM(A1:D3:F1#)"},
      {"=D3:F1#", "=D1:F3#"},
      {"=SUM(F3:D1,H2:G1)", "=SUM(D1:F3,G1:H2)"},
      {"=SUM(F3:.D1)", "=SUM(D1:.F3)"},
      {"=SUM(F3.:D1)", "=SUM(D1.:F3)"},
      {"=LAMBDA(x,SUM(F:D))(1)", "=LAMBDA(x,SUM(D:F))(1)"},
      {"=LET(LE,5,1)+SUM(LE:B)", "=LET(LE,5,1)+SUM(B:LE)"},
      {"=SUM(LE:B)+LET(LE,5,LE:B)", "=SUM(B:LE)+LET(LE,5,LE:B)"},
      {"=LET(a,LET(LE,5,1),LE:B)", "=LET(a,LET(LE,5,1),B:LE)"},
      {"=LET(a,LE,LE:B)", "=LET(a,LE,B:LE)"},
      {"=LET(x,LE:B,x)", "=LET(x,B:LE,x)"},
      {"=SUM(A10:A9)", "=SUM(A9:A10)"},
      {"=SUM(AA1:Z1)", "=SUM(Z1:AA1)"},
      {"=SUM(A1:B2)+F3:D1", "=SUM(A1:B2)+D1:F3"},
  };
  for (const auto& [typed, stored] : cases) {
    EXPECT_EQ(order_area_corners(typed), stored) << typed;
  }
}

// A range operation, another book's reference, a column pair naming an enclosing LET or LAMBDA name and everything
// else keep their spelling.
TEST(OrderAreaCorners, KeepsRangeOperationsAndOtherText) {
  for (const char* typed : {"=SUM(A1:F3:D1)",
                            "=SUM((F3):D1)",
                            "=SUM(F3:(D1))",
                            "=SUM(s!F3:s!D1)",
                            "=SUM(D1:D1)",
                            "=SUM(D1:F3)",
                            "=SUM(F1#:D3)",
                            "=SUM(sp_x D1:G1)",
                            "=SUM([1]S!F3:D1)",
                            "=SUM('[B.xlsx]S'!F3:D1)",
                            "=\"F3:D1\"",
                            "=T[[F3]:[D1]]",
                            "={1,2}",
                            "=SUM(F3 :D1)",
                            "=SUM(F3: D1)",
                            "=SUM(1.5:1)",
                            "=SUM(F3.:.D1)",
                            "=LET(LE,5,LE:B)",
                            "=SUM(S2:S1!A1)",
                            "=_xlfn.LET(_xlpm.le,5,LE:B)",
                            "=LET(LE,5,LAMBDA(y,LE:B)(1))",
                            "=LAMBDA([LE],LE:B)(1)",
                            "=LAMBDA(x,B:X)(1)",
                            "=SUM(A9:A10)",
                            "=SUM(Z1:AA1)",
                            "=SUM(A1:B2,C1:C3)"}) {
    EXPECT_EQ(order_area_corners(typed), typed) << typed;
  }
}

}  // namespace
}  // namespace parser
}  // namespace formulon
