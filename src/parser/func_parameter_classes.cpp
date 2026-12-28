//
// The XLSB per-argument reference-class, iterated-reference, array-result and
// calc-exp tables of the built-ins, and their lookups.

#include <algorithm>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "parser/func_id_table.h"
#include "utils/index_sort.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {
namespace {

/// Per-parameter reference class of every built-in with a parameter that is
/// not plain value (`V`), as `|NAME:LETTERS|`. Harvested from Excel 365 by
/// `tools/dev/xlsb_func_id_harvest.py classes-emit` (four probes calling each
/// function with an area, a cell, and each as an operator's operand); the
/// letters are documented at `xlsb_parameter_class`. A trailing `2` repeats
/// the last two letters for the arguments past the list, otherwise the last
/// one repeats.
constexpr std::string_view kParameterClasses =
    "|ACCRINT:R|ACCRINTM:R|AGGREGATE:VVXR|AMORDEGRC:R|AMORLINC:R|AND:S|AREAS:R|ARRAYTOTEXT:FV|AVEDEV:S|AV"
    "ERAGE:S|AVERAGEA:S|AVERAGEIF:RVR|AVERAGEIFS:RRV2|BESSELI:R|BESSELJ:R|BESSELK:R|BESSELY:R|BIN2DEC:R|B"
    "IN2HEX:R|BIN2OCT:R|BYCOL:XV|BYROW:XV|CELL:VR|CHISQ.TEST:F|CHITEST:F|CHOOSE:IS|CHOOSECOLS:XF|CHOOSERO"
    "WS:XF|COLUMN:R|COLUMNS:X|COMPLEX:R|CONCAT:S|CONVERT:R|COPILOT:X|CORREL:F|COUNT:S|COUNTA:S|COUNTBLANK"
    ":R|COUNTIF:RV|COUNTIFS:RV2|COUPDAYBS:R|COUPDAYS:R|COUPDAYSNC:R|COUPNCD:R|COUPNUM:R|COUPPCD:R|COVAR:F"
    "|COVARIANCE.P:F|COVARIANCE.S:F|CUBEMEMBER:VSV|CUBESET:VSV|CUBEVALUE:VS|CUMIPMT:R|CUMPRINC:R|DAVERAGE"
    ":R|DCOUNT:R|DCOUNTA:R|DEC2BIN:R|DEC2HEX:R|DEC2OCT:R|DELTA:R|DEVSQ:S|DGET:R|DISC:R|DMAX:R|DMIN:R|DOLL"
    "ARDE:R|DOLLARFR:R|DPRODUCT:R|DROP:XV|DSTDEV:R|DSTDEVP:R|DSUM:R|DURATION:R|DVAR:R|DVARP:R|EDATE:R|EFF"
    "ECT:R|ENCODEURL:X|EOMONTH:R|ERF:R|ERF.PRECISE:R|ERFC:R|ERFC.PRECISE:R|EXPAND:FVVF|F.TEST:F|FACTDOUBL"
    "E:R|FILTER:XXF|FILTERXML:X|FORECAST:VF|FORECAST.ETS:VXXV|FORECAST.ETS.CONFINT:VXXV|FORECAST.ETS.SEAS"
    "ONALITY:XXV|FORECAST.ETS.STAT:XXV|FORECAST.LINEAR:VF|FORMULATEXT:R|FREQUENCY:X|FTEST:F|FVSCHEDULE:RS"
    "|GCD:S|GEOMEAN:S|GESTEP:R|GETPIVOTDATA:RRV|GROUPBY:XFFV|GROWTH:XXXR|HARMEAN:S|HEX2BIN:R|HEX2DEC:R|HE"
    "X2OCT:R|HLOOKUP:VSSV|HSTACK:X|HYPERLINK:VI|IF:IS|IFERROR:IS|IFNA:IS|IFS:FX2|IMABS:R|IMAGINARY:R|IMAR"
    "GUMENT:R|IMCONJUGATE:R|IMCOS:R|IMCOSH:R|IMCOT:R|IMCSC:R|IMCSCH:R|IMDIV:R|IMEXP:R|IMLN:R|IMLOG10:R|IM"
    "LOG2:R|IMPOWER:R|IMPRODUCT:S|IMREAL:R|IMSEC:R|IMSECH:R|IMSIN:R|IMSINH:R|IMSQRT:R|IMSUB:R|IMSUM:S|IMT"
    "AN:R|INDEX:XV|INTERCEPT:F|INTRATE:R|IRR:XV|ISEVEN:R|ISFORMULA:R|ISODD:R|ISOMITTED:S|ISREF:S|KURT:S|L"
    "ARGE:SV|LCM:S|LINEST:XXR|LOGEST:XXR|LOOKUP:VX|MAKEARRAY:VVX|MAP:X|MATCH:VSR|MAX:S|MAXA:S|MAXIFS:RRV2|"
    "MDETERM:F|MDURATION:R|MEDIAN:S|MIN:S|MINA:S|MINIFS:RRV2|MINVERSE:F|MIRR:XV|MMULT:F|MODE:F|MODE.MULT:F"
    "|MODE.SNGL:F|MROUND:R|MULTINOMIAL:S|N:R|NETWORKDAYS:RRS|NETWORKDAYS.INTL:RRVS|NOMINAL:R|NPV:VS|OCT2B"
    "IN:R|OCT2DEC:R|OCT2HEX:R|ODDFPRICE:R|ODDFYIELD:R|ODDLPRICE:R|ODDLYIELD:R|OFFSET:RV|OR:S|PEARSON:F|PE"
    "RCENTILE:SV|PERCENTILE.EXC:SV|PERCENTILE.INC:SV|PERCENTOF:S|PERCENTRANK:SV|PERCENTRANK.EXC:SV|PERCEN"
    "TRANK.INC:SV|PHONETIC:R|PIVOTBY:XXF|PRICE:R|PRICEDISC:R|PRICEMAT:R|PROB:FFV|PRODUCT:S|QUARTILE:SV|QU"
    "ARTILE.EXC:SV|QUARTILE.INC:SV|QUOTIENT:R|RANDBETWEEN:R|RANK:VRV|RANK.AVG:VRV|RANK.EQ:VRV|RECEIVED:R|"
    "REDUCE:XXV|ROW:R|ROWS:X|RSQ:F|SCAN:XXV|SERIESSUM:RRRS|SHEET:S|SHEETS:X|SINGLE:Y|SKEW:S|SKEW.P:S|SLOP"
    "E:F|SMALL:SV|SORT:FFFV|SORTBY:FFV|SQRTPI:R|STDEV:S|STDEV.P:S|STDEV.S:S|STDEVA:S|STDEVP:S|STDEVPA:S|S"
    "TEYX:F|SUBTOTAL:VR|SUM:S|SUMIF:RVR|SUMIFS:RRV2|SUMPRODUCT:F|SUMSQ:S|SUMX2MY2:F|SUMX2PY2:F|SUMXMY2:F|"
    "SWITCH:FFX|T:R|T.TEST:FFV|TAKE:XV|TBILLEQ:R|TBILLPRICE:R|TBILLYIELD:R|TEXTAFTER:VIV|TEXTBEFORE:VIV|T"
    "EXTJOIN:SVS|TEXTSPLIT:VFFV|TOCOL:XV|TOROW:XV|TRANSPOSE:F|TREND:XXXR|TRIMMEAN:SV|TRIMRANGE:XV|TTEST:F"
    "FV|TYPE:I|UNIQUE:FV|VAR:S|VAR.P:S|VAR.S:S|VARA:S|VARP:S|VARPA:S|VLOOKUP:VSSV|VSTACK:X|WEBSERVICE:X|W"
    "EEKNUM:R|WORKDAY:RRS|WORKDAY.INTL:RRVS|WRAPCOLS:FV|WRAPROWS:FV|XIRR:SSR|XLOOKUP:VXXS|XMATCH:VXV|XNPV"
    ":RS|XOR:S|YEARFRAC:R|YIELD:R|YIELDDISC:R|YIELDMAT:R|Z.TEST:SV|ZTEST:SV|"
    // The trim-reference operators, TRIMRANGE's range parameter.
    "_TRO_ALL:X|_TRO_LEADING:X|_TRO_TRAILING:X|";

/// The built-ins whose parameters a legacy formula evaluates as value
/// class, in `kParameterClasses`' form; read by `xlsb_legacy_parameter_class`.
constexpr std::string_view kLegacyParameterClasses = "|IFERROR:V|TRANSPOSE:V|";

/// The parameters `xlsb_iterates_references` lists, as `|NAME:FLAGS|` with
/// `I` for such a parameter and `-` otherwise, repeating as in
/// `kParameterClasses`.
constexpr std::string_view kIteratedReferences =
    "|AGGREGATE:--I|AREAS:I|AVERAGEIF:I-I|AVERAGEIFS:II-2|COLUMNS:I|COUNTBLANK:I|COUNTIF:I-|COUNTIFS:I-2|DAVERAGE:I-|"
    "DCOUNT:I-|DCOUNTA:I-|DGET:I-|DMAX:I-|DMIN:I-|DPRODUCT:I-|DSTDEV:I-|DSTDEVP:I-|DSUM:I-|DVAR:I-|DVARP:I-|ISREF:I|"
    "MAXIFS:II-2|MINIFS:II-2|N:I|ROWS:I|SUBTOTAL:-I|SUMIF:I-I|SUMIFS:II-2|T:I|";

/// The built-ins `xlsb_returns_array` lists, as `|NAME|`: those Excel 365
/// marks dynamic-array in the `classes-build --slot A1` probe of
/// `tools/dev/xlsb_func_id_harvest.py` (every argument one cell), less OFFSET.
constexpr std::string_view kArrayResults =
    "|BYCOL|BYROW|CELL|CHOOSECOLS|CHOOSEROWS|COPILOT|DROP|ENCODEURL|EXPAND|FILTER|FILTERXML|FREQUENCY|GROUPBY|GROWT"
    "H|HSTACK|IFS|LINEST|LOGEST|MAKEARRAY|MAP|MINVERSE|MMULT|MODE.MULT|MUNIT|PIVOTBY|RANDARRAY|REDUCE|REGEXEXTRACT|"
    "SCAN|SEQUENCE|SORT|SORTBY|STOCKHISTORY|SWITCH|TAKE|TEXTSPLIT|TOCOL|TOROW|TRANSPOSE|TREND|TRIMRANGE|UNIQUE|VSTA"
    "CK|WEBSERVICE|WRAPCOLS|WRAPROWS|"
    // The trim-reference operators, as TRIMRANGE.
    "_TRO_ALL|_TRO_LEADING|_TRO_TRAILING|";

/// Argument positions where `xlsb_argument_array_context` departs from the
/// parameter letter, in `kParameterClasses`' form: `A` evaluated as an
/// array, `-` as one value.
constexpr std::string_view kArrayContextArguments =
    "|ENCODEURL:-|FILTERXML:-|GROUPBY:AAA--AA-|PIVOTBY:AAAA--A-AA-|SORTBY:AA-A2|TEXTSPLIT:-AA--A|WEBSERVICE:-|"
    "XLOOKUP:-AAA-|";

/// The built-ins `xlsb_result_ends_array_context` lists, as `|NAME|`.
constexpr std::string_view kArrayContextResults =
    "|ANCHORARRAY|BYCOL|BYROW|CHOOSE|CHOOSECOLS|CHOOSEROWS|COPILOT|DROP|EXPAND|FILTER|FREQUENCY|GROUPBY|GROWTH|HSTACK"
    "|IF|IFS|INDEX|INDIRECT|LAMBDA|LET|LINEST|LOGEST|MAKEARRAY|MAP|MINVERSE|MMULT|MODE.MULT|MUNIT|OFFSET|PIVOTBY|RAN"
    "DARRAY|REDUCE|REGEXEXTRACT|SCAN|SEQUENCE|SINGLE|SORT|SORTBY|STOCKHISTORY|SWITCH|TAKE|TEXTSPLIT|TOCOL|TOROW|TRANS"
    "POSE|TREND|TRIMRANGE|UNIQUE|VSTACK|WRAPCOLS|WRAPROWS|XLOOKUP|_TRO_ALL|_TRO_LEADING|_TRO_TRAILING|";

/// The built-ins `xlsb_sets_calc_exp` lists, as `|NAME|`: those whose call,
/// as the whole body of a defined name, Excel 365 saves with `fCalcExp`,
/// harvested one name per built-in (cell and area arguments alike).
constexpr std::string_view kCalcExp =
    "|BYCOL|BYROW|CELL|CHOOSE|CHOOSECOLS|CHOOSEROWS|COLUMN|COPILOT|DROP|ENCODEURL|EXPAND|FILTER|FILTERXML|FREQUENCY|G"
    "ROUPBY|GROWTH|HLOOKUP|HSTACK|HYPERLINK|IF|IFERROR|IFNA|IFS|INDEX|LINEST|LOGEST|MAKEARRAY|MAP|MINVERSE|MMULT|MODE"
    ".MULT|MUNIT|PIVOTBY|RANDARRAY|REDUCE|REGEXEXTRACT|ROW|SCAN|SEQUENCE|SORT|SORTBY|STOCKHISTORY|SWITCH|TAKE|TEXTSPL"
    "IT|TOCOL|TOROW|TRANSPOSE|TREND|UNIQUE|VLOOKUP|VSTACK|WEBSERVICE|WRAPCOLS|WRAPROWS|XLOOKUP|";

/// True when `table`, a `|`-separated name list as above, lists `name` (ASCII case-insensitive).
bool ListsName(std::string_view table, std::string_view name) {
  std::string key = "|";
  key.append(strings::to_ascii_upper(name));
  key.push_back('|');
  return table.find(key) != std::string_view::npos;
}

}  // namespace

namespace {

/// One `|NAME:LETTERS|` row of a parameter-class table.
using ClassRow = std::pair<std::string_view, std::string_view>;

/// Splits `table` (in `kParameterClasses`' form) into rows ordered by name.
std::vector<ClassRow> BuildClassIndex(std::string_view table) {
  std::vector<ClassRow> rows;
  std::size_t at = 0;
  while ((at = table.find('|', at)) != std::string_view::npos && at + 1 < table.size()) {
    const std::size_t colon = table.find(':', at + 1);
    if (colon == std::string_view::npos) {
      break;
    }
    const std::size_t end = table.find('|', colon + 1);
    rows.emplace_back(table.substr(at + 1, colon - at - 1), table.substr(colon + 1, end - colon - 1));
    at = end;
  }
  sort_by_index(rows, [](const ClassRow& a, const ClassRow& b) {
    return strings::case_insensitive_compare(a.first, b.first) < 0;
  });
  return rows;
}

/// The letter `rows` gives argument `index` of `name`, or 0 when it lists no
/// entry for `name`.
char ParameterClassIn(const std::vector<ClassRow>& rows, std::string_view name, std::uint32_t index) {
  // NOLINTNEXTLINE(readability-qualified-auto): iterator may be a raw pointer or a wrapper.
  auto it = std::lower_bound(rows.begin(), rows.end(), name, [](const ClassRow& row, std::string_view key) {
    return strings::case_insensitive_compare(row.first, key) < 0;
  });
  if (it == rows.end() || !strings::case_insensitive_eq(it->first, name)) {
    return 0;
  }
  std::string_view letters = it->second;
  std::size_t period = 1;
  if (letters.back() == '2') {
    period = 2;
    letters.remove_suffix(1);
  }
  if (index < letters.size()) {
    return letters[index];
  }
  const std::size_t tail = letters.size() - period;
  return letters[tail + (index - tail) % period];
}

}  // namespace

char xlsb_parameter_class(std::string_view name, std::uint32_t index) {
  static const std::vector<ClassRow> rows = BuildClassIndex(kParameterClasses);
  const char letter = ParameterClassIn(rows, name, index);
  return letter != 0 ? letter : 'V';
}

char xlsb_legacy_parameter_class(std::string_view name, std::uint32_t index) {
  static const std::vector<ClassRow> rows = BuildClassIndex(kLegacyParameterClasses);
  const char letter = ParameterClassIn(rows, name, index);
  return letter != 0 ? letter : xlsb_parameter_class(name, index);
}

bool xlsb_iterates_references(std::string_view name, std::uint32_t index) {
  static const std::vector<ClassRow> rows = BuildClassIndex(kIteratedReferences);
  return ParameterClassIn(rows, name, index) == 'I';
}

bool xlsb_returns_array(std::string_view name) {
  return ListsName(kArrayResults, name);
}

bool xlsb_argument_array_context(std::string_view name, std::uint32_t index) {
  static const std::vector<ClassRow> rows = BuildClassIndex(kArrayContextArguments);
  const char listed = ParameterClassIn(rows, name, index);
  if (listed != 0) {
    return listed == 'A';
  }
  const char letter = xlsb_parameter_class(name, index);
  return letter == 'F' || letter == 'I' || letter == 'S' || letter == 'X' || letter == 'Y';
}

bool xlsb_result_ends_array_context(std::string_view name) {
  return ListsName(kArrayContextResults, name);
}

bool xlsb_sets_calc_exp(std::string_view name) {
  return ListsName(kCalcExp, name);
}

}  // namespace parser
}  // namespace formulon
