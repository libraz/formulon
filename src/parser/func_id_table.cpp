//
// Implementation of the MS-XLSB function-id mapping. The table is a
// flat `constexpr` array sorted by id, so a binary search lands the row
// in O(log N) without `<map>` / `<unordered_map>`.
//
// Coverage policy: every row is either an id documented in [MS-XLS]
// §2.5.198.17 (Cetab) / [MS-XLSB] §2.5.97.74, or an id decoded from the
// Ptg stream of an Excel-produced workbook. The Reader surfaces `#NAME?`
// for any id missing from this table, so the table can grow
// incrementally as additional names are needed; we deliberately do not
// pad it out with guessed ids, because a wrong id substitutes a
// different function in both directions.

#include "parser/func_id_table.h"

#include <algorithm>
#include <array>
#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>
#include <utility>
#include <vector>

#include "utils/index_sort.h"
#include "utils/strings.h"

namespace formulon {
namespace parser {
namespace {

/// Sentinel for "no documented upper bound" used by variadic functions.
constexpr std::uint8_t kVariadicMax = 255;

constexpr std::size_t kEntriesCountConst = 873;
using FuncEntryArray = std::array<XlsbFuncEntry, kEntriesCountConst>;

constexpr FuncEntryArray kEntries = {{
    // ---- Functions ([MS-XLS] Ftab) -----------------------------------------
    // A `macro_only` row is refused as a worksheet call in Excel 365 (Mac
    // Excel 16.115.2 against [MS-XLS] rev 12.2) and carries the spec's own
    // parameter counts, which the codec never reads.
    // The id range 0..0x16C is documented; we include the entries we have
    // a credible source for. Functions absent from this list fall back to
    // `#NAME?` at read time, which is the documented behaviour for
    // unknown ids.
    {0, "COUNT", 0, kVariadicMax, true},
    {1, "IF", 2, 3, false},
    {2, "ISNA", 1, 1, false},
    {3, "ISERROR", 1, 1, false},
    {4, "SUM", 0, kVariadicMax, true},
    {5, "AVERAGE", 0, kVariadicMax, true},
    {6, "MIN", 0, kVariadicMax, true},
    {7, "MAX", 0, kVariadicMax, true},
    {8, "ROW", 0, 1, true},
    {9, "COLUMN", 0, 1, true},
    {10, "NA", 0, 0, false},
    {11, "NPV", 2, kVariadicMax, true},
    {12, "STDEV", 0, kVariadicMax, true},
    {13, "DOLLAR", 1, 2, true},
    {14, "FIXED", 1, 3, true},
    {15, "SIN", 1, 1, false},
    {16, "COS", 1, 1, false},
    {17, "TAN", 1, 1, false},
    {18, "ATAN", 1, 1, false},
    {19, "PI", 0, 0, false},
    {20, "SQRT", 1, 1, false},
    {21, "EXP", 1, 1, false},
    {22, "LN", 1, 1, false},
    {23, "LOG10", 1, 1, false},
    {24, "ABS", 1, 1, false},
    {25, "INT", 1, 1, false},
    {26, "SIGN", 1, 1, false},
    {27, "ROUND", 2, 2, false},
    {28, "LOOKUP", 2, 3, true},
    {29, "INDEX", 2, 4, true},
    {30, "REPT", 2, 2, false},
    {31, "MID", 3, 3, false},
    {32, "LEN", 1, 1, false},
    {33, "VALUE", 1, 1, false},
    {34, "TRUE", 0, 0, false},
    {35, "FALSE", 0, 0, false},
    {36, "AND", 1, kVariadicMax, true},
    {37, "OR", 1, kVariadicMax, true},
    {38, "NOT", 1, 1, false},
    {39, "MOD", 2, 2, false},
    {40, "DCOUNT", 3, 3, false},
    {41, "DSUM", 3, 3, false},
    {42, "DAVERAGE", 3, 3, false},
    {43, "DMIN", 3, 3, false},
    {44, "DMAX", 3, 3, false},
    {45, "DSTDEV", 3, 3, false},
    {46, "VAR", 0, kVariadicMax, true},
    {47, "DVAR", 3, 3, false},
    {48, "TEXT", 2, 2, false},
    {49, "LINEST", 1, 4, true},
    {50, "TREND", 1, 4, true},
    {51, "LOGEST", 1, 4, true},
    {52, "GROWTH", 1, 4, true},
    {53, "GOTO", 1, 1, false, FuncTab::kFtab, true},
    {54, "HALT", 0, 1, true, FuncTab::kFtab, true},
    {55, "RETURN", 0, 1, true, FuncTab::kFtab, true},
    {56, "PV", 3, 5, true},
    {57, "FV", 3, 5, true},
    {58, "NPER", 3, 5, true},
    {59, "PMT", 3, 5, true},
    {60, "RATE", 3, 6, true},
    {61, "MIRR", 3, 3, false},
    {62, "IRR", 1, 2, true},
    {63, "RAND", 0, 0, false},
    {64, "MATCH", 2, 3, true},
    {65, "DATE", 3, 3, false},
    {66, "TIME", 3, 3, false},
    {67, "DAY", 1, 1, false},
    {68, "MONTH", 1, 1, false},
    {69, "YEAR", 1, 1, false},
    {70, "WEEKDAY", 1, 2, true},
    {71, "HOUR", 1, 1, false},
    {72, "MINUTE", 1, 1, false},
    {73, "SECOND", 1, 1, false},
    {74, "NOW", 0, 0, false},
    {75, "AREAS", 1, 1, false},
    {76, "ROWS", 1, 1, false},
    {77, "COLUMNS", 1, 1, false},
    {78, "OFFSET", 3, 5, true},
    {79, "ABSREF", 2, 2, false, FuncTab::kFtab, true},
    {80, "RELREF", 2, 2, false, FuncTab::kFtab, true},
    {81, "ARGUMENT", 0, 1, true, FuncTab::kFtab, true},
    {82, "SEARCH", 2, 3, true},
    {83, "TRANSPOSE", 1, 1, false},
    {84, "ERROR", 0, 1, true, FuncTab::kFtab, true},
    {85, "STEP", 0, 0, false, FuncTab::kFtab, true},
    {86, "TYPE", 1, 1, false},
    {87, "ECHO", 0, 1, true, FuncTab::kFtab, true},
    {88, "SET.NAME", 1, 2, true, FuncTab::kFtab, true},
    {89, "CALLER", 0, 0, false, FuncTab::kFtab, true},
    {90, "DEREF", 1, 1, false, FuncTab::kFtab, true},
    {91, "WINDOWS", 0, 1, true, FuncTab::kFtab, true},
    {92, "SERIES", 4, 5, true, FuncTab::kFtab, true},
    {93, "DOCUMENTS", 0, 1, true, FuncTab::kFtab, true},
    {94, "ACTIVE.CELL", 0, 0, false, FuncTab::kFtab, true},
    {95, "SELECTION", 0, 0, false, FuncTab::kFtab, true},
    {96, "RESULT", 0, 1, true, FuncTab::kFtab, true},
    {97, "ATAN2", 2, 2, false},
    {98, "ASIN", 1, 1, false},
    {99, "ACOS", 1, 1, false},
    {100, "CHOOSE", 2, kVariadicMax, true},
    {101, "HLOOKUP", 3, 4, true},
    {102, "VLOOKUP", 3, 4, true},
    {103, "LINKS", 0, 1, true, FuncTab::kFtab, true},
    {104, "INPUT", 1, 2, true, FuncTab::kFtab, true},
    {105, "ISREF", 1, 1, false},
    {106, "GET.FORMULA", 1, 1, false, FuncTab::kFtab, true},
    {107, "GET.NAME", 1, 2, true, FuncTab::kFtab, true},
    {108, "SET.VALUE", 2, 2, false, FuncTab::kFtab, true},
    {109, "LOG", 1, 2, true},
    {110, "EXEC", 1, 2, true, FuncTab::kFtab, true},
    {111, "CHAR", 1, 1, false},
    {112, "LOWER", 1, 1, false},
    {113, "UPPER", 1, 1, false},
    {114, "PROPER", 1, 1, false},
    {115, "LEFT", 1, 2, true},
    {116, "RIGHT", 1, 2, true},
    {117, "EXACT", 2, 2, false},
    {118, "TRIM", 1, 1, false},
    {119, "REPLACE", 4, 4, false},
    {120, "SUBSTITUTE", 3, 4, true},
    {121, "CODE", 1, 1, false},
    {122, "NAMES", 0, 1, true, FuncTab::kFtab, true},
    {123, "DIRECTORY", 0, 1, true, FuncTab::kFtab, true},
    {124, "FIND", 2, 3, true},
    {125, "CELL", 1, 2, true},
    {126, "ISERR", 1, 1, false},
    {127, "ISTEXT", 1, 1, false},
    {128, "ISNUMBER", 1, 1, false},
    {129, "ISBLANK", 1, 1, false},
    {130, "T", 1, 1, false},
    {131, "N", 1, 1, false},
    {132, "FOPEN", 1, 2, true, FuncTab::kFtab, true},
    {133, "FCLOSE", 1, 1, false, FuncTab::kFtab, true},
    {134, "FSIZE", 1, 1, false, FuncTab::kFtab, true},
    {135, "FREADLN", 1, 1, false, FuncTab::kFtab, true},
    {136, "FREAD", 2, 2, false, FuncTab::kFtab, true},
    {137, "FWRITELN", 2, 2, false, FuncTab::kFtab, true},
    {138, "FWRITE", 2, 2, false, FuncTab::kFtab, true},
    {139, "FPOS", 1, 2, true, FuncTab::kFtab, true},
    {140, "DATEVALUE", 1, 1, false},
    {141, "TIMEVALUE", 1, 1, false},
    {142, "SLN", 3, 3, false},
    {143, "SYD", 4, 4, false},
    {144, "DDB", 4, 5, true},
    {145, "GET.DEF", 1, 2, true, FuncTab::kFtab, true},
    {146, "REFTEXT", 1, 2, true, FuncTab::kFtab, true},
    {147, "TEXTREF", 1, 2, true, FuncTab::kFtab, true},
    {148, "INDIRECT", 1, 2, true},
    {149, "REGISTER", 1, 2, true, FuncTab::kFtab, true},
    {150, "CALL", 1, 2, true, FuncTab::kFtab, true},
    {151, "ADD.BAR", 0, 1, true, FuncTab::kFtab, true},
    {152, "ADD.MENU", 2, 3, true, FuncTab::kFtab, true},
    {153, "ADD.COMMAND", 3, 4, true, FuncTab::kFtab, true},
    {154, "ENABLE.COMMAND", 4, 5, true, FuncTab::kFtab, true},
    {155, "CHECK.COMMAND", 4, 5, true, FuncTab::kFtab, true},
    {156, "RENAME.COMMAND", 4, 5, true, FuncTab::kFtab, true},
    {157, "SHOW.BAR", 0, 1, true, FuncTab::kFtab, true},
    {158, "DELETE.MENU", 2, 3, true, FuncTab::kFtab, true},
    {159, "DELETE.COMMAND", 3, 4, true, FuncTab::kFtab, true},
    {160, "GET.CHART.ITEM", 1, 2, true, FuncTab::kFtab, true},
    {161, "DIALOG.BOX", 1, 1, false, FuncTab::kFtab, true},
    {162, "CLEAN", 1, 1, false},
    {163, "MDETERM", 1, 1, false},
    {164, "MINVERSE", 1, 1, false},
    {165, "MMULT", 2, 2, false},
    {166, "FILES", 0, 2, true, FuncTab::kFtab, true},
    {167, "IPMT", 4, 6, true},
    {168, "PPMT", 4, 6, true},
    {169, "COUNTA", 0, kVariadicMax, true},
    {170, "CANCEL.KEY", 0, 1, true, FuncTab::kFtab, true},
    {171, "FOR", 3, 4, true, FuncTab::kFtab, true},
    {172, "WHILE", 1, 1, false, FuncTab::kFtab, true},
    {173, "BREAK", 0, 0, false, FuncTab::kFtab, true},
    {174, "NEXT", 0, 0, false, FuncTab::kFtab, true},
    {175, "INITIATE", 2, 2, false, FuncTab::kFtab, true},
    {176, "REQUEST", 2, 2, false, FuncTab::kFtab, true},
    {177, "POKE", 3, 3, false, FuncTab::kFtab, true},
    {178, "EXECUTE", 2, 2, false, FuncTab::kFtab, true},
    {179, "TERMINATE", 1, 1, false, FuncTab::kFtab, true},
    {180, "RESTART", 0, 1, true, FuncTab::kFtab, true},
    {181, "HELP", 0, 1, true, FuncTab::kFtab, true},
    {182, "GET.BAR", 0, 4, true, FuncTab::kFtab, true},
    {183, "PRODUCT", 0, kVariadicMax, true},
    {184, "FACT", 1, 1, false},
    {185, "GET.CELL", 1, 2, true, FuncTab::kFtab, true},
    {186, "GET.WORKSPACE", 1, 1, false, FuncTab::kFtab, true},
    {187, "GET.WINDOW", 1, 2, true, FuncTab::kFtab, true},
    {188, "GET.DOCUMENT", 1, 2, true, FuncTab::kFtab, true},
    {189, "DPRODUCT", 3, 3, false},
    {190, "ISNONTEXT", 1, 1, false},
    {191, "GET.NOTE", 0, 1, true, FuncTab::kFtab, true},
    {192, "NOTE", 0, 1, true, FuncTab::kFtab, true},
    {193, "STDEVP", 0, kVariadicMax, true},
    {194, "VARP", 0, kVariadicMax, true},
    {195, "DSTDEVP", 3, 3, false},
    {196, "DVARP", 3, 3, false},
    {197, "TRUNC", 1, 2, true},
    {198, "ISLOGICAL", 1, 1, false},
    {199, "DCOUNTA", 3, 3, false},
    {200, "DELETE.BAR", 1, 1, false, FuncTab::kFtab, true},
    {201, "UNREGISTER", 1, 1, false, FuncTab::kFtab, true},
    {204, "USDOLLAR", 1, 2, true},
    {205, "FINDB", 2, 3, true},
    {206, "SEARCHB", 2, 3, true},
    {207, "REPLACEB", 4, 4, false},
    {208, "LEFTB", 1, 2, true},
    {209, "RIGHTB", 1, 2, true},
    {210, "MIDB", 3, 3, false},
    {211, "LENB", 1, 1, false},
    {212, "ROUNDUP", 2, 2, false},
    {213, "ROUNDDOWN", 2, 2, false},
    {214, "ASC", 1, 1, false},
    {215, "DBCS", 1, 1, false},
    {216, "RANK", 2, 3, true},
    {219, "ADDRESS", 2, 5, true},
    {220, "DAYS360", 2, 3, true},
    {221, "TODAY", 0, 0, false},
    {222, "VDB", 5, 7, true},
    {223, "ELSE", 0, 0, false, FuncTab::kFtab, true},
    {224, "ELSE.IF", 1, 1, false, FuncTab::kFtab, true},
    {225, "END.IF", 0, 0, false, FuncTab::kFtab, true},
    {226, "FOR.CELL", 1, 2, true, FuncTab::kFtab, true},
    {227, "MEDIAN", 0, kVariadicMax, true},
    {228, "SUMPRODUCT", 1, kVariadicMax, true},
    {229, "SINH", 1, 1, false},
    {230, "COSH", 1, 1, false},
    {231, "TANH", 1, 1, false},
    {232, "ASINH", 1, 1, false},
    {233, "ACOSH", 1, 1, false},
    {234, "ATANH", 1, 1, false},
    {235, "DGET", 3, 3, false},
    {236, "CREATE.OBJECT", 2, 3, true, FuncTab::kFtab, true},
    {237, "VOLATILE", 0, 1, true, FuncTab::kFtab, true},
    {238, "LAST.ERROR", 0, 0, false, FuncTab::kFtab, true},
    {239, "CUSTOM.UNDO", 0, 2, true, FuncTab::kFtab, true},
    {240, "CUSTOM.REPEAT", 0, 3, true, FuncTab::kFtab, true},
    {241, "FORMULA.CONVERT", 2, 5, true, FuncTab::kFtab, true},
    {242, "GET.LINK.INFO", 2, 3, true, FuncTab::kFtab, true},
    {243, "TEXT.BOX", 1, 2, true, FuncTab::kFtab, true},
    {244, "INFO", 1, 1, false},
    {245, "GROUP", 0, 0, false, FuncTab::kFtab, true},
    {246, "GET.OBJECT", 1, 2, true, FuncTab::kFtab, true},
    {247, "DB", 4, 5, true},
    {248, "PAUSE", 0, 1, true, FuncTab::kFtab, true},
    {251, "RESUME", 0, 1, true, FuncTab::kFtab, true},
    {252, "FREQUENCY", 2, 2, false},
    {253, "ADD.TOOLBAR", 0, 1, true, FuncTab::kFtab, true},
    {254, "DELETE.TOOLBAR", 1, 1, false, FuncTab::kFtab, true},
    {256, "RESET.TOOLBAR", 1, 1, false, FuncTab::kFtab, true},
    {257, "EVALUATE", 1, 1, false, FuncTab::kFtab, true},
    {258, "GET.TOOLBAR", 1, 2, true, FuncTab::kFtab, true},
    {259, "GET.TOOL", 1, 2, true, FuncTab::kFtab, true},
    {260, "SPELLING.CHECK", 1, 2, true, FuncTab::kFtab, true},
    {261, "ERROR.TYPE", 1, 1, false},
    {262, "APP.TITLE", 0, 1, true, FuncTab::kFtab, true},
    {263, "WINDOW.TITLE", 0, 1, true, FuncTab::kFtab, true},
    {264, "SAVE.TOOLBAR", 0, 1, true, FuncTab::kFtab, true},
    {265, "ENABLE.TOOL", 3, 3, false, FuncTab::kFtab, true},
    {266, "PRESS.TOOL", 3, 3, false, FuncTab::kFtab, true},
    {267, "REGISTER.ID", 2, 3, true, FuncTab::kFtab, true},
    {268, "GET.WORKBOOK", 1, 2, true, FuncTab::kFtab, true},
    {269, "AVEDEV", 1, kVariadicMax, true},
    {270, "BETADIST", 3, 5, true},
    {271, "GAMMALN", 1, 1, false},
    {272, "BETAINV", 3, 5, true},
    {273, "BINOMDIST", 4, 4, false},
    {274, "CHIDIST", 2, 2, false},
    {275, "CHIINV", 2, 2, false},
    {276, "COMBIN", 2, 2, false},
    {277, "CONFIDENCE", 3, 3, false},
    {278, "CRITBINOM", 3, 3, false},
    {279, "EVEN", 1, 1, false},
    {280, "EXPONDIST", 3, 3, false},
    {281, "FDIST", 3, 3, false},
    {282, "FINV", 3, 3, false},
    {283, "FISHER", 1, 1, false},
    {284, "FISHERINV", 1, 1, false},
    {285, "FLOOR", 2, 2, false},
    {286, "GAMMADIST", 4, 4, false},
    {287, "GAMMAINV", 3, 3, false},
    {288, "CEILING", 2, 2, false},
    {289, "HYPGEOMDIST", 4, 4, false},
    {290, "LOGNORMDIST", 3, 3, false},
    {291, "LOGINV", 3, 3, false},
    {292, "NEGBINOMDIST", 3, 3, false},
    {293, "NORMDIST", 4, 4, false},
    {294, "NORMSDIST", 1, 1, false},
    {295, "NORMINV", 3, 3, false},
    {296, "NORMSINV", 1, 1, false},
    {297, "STANDARDIZE", 3, 3, false},
    {298, "ODD", 1, 1, false},
    {299, "PERMUT", 2, 2, false},
    {300, "POISSON", 3, 3, false},
    {301, "TDIST", 3, 3, false},
    {302, "WEIBULL", 4, 4, false},
    {303, "SUMXMY2", 2, 2, false},
    {304, "SUMX2MY2", 2, 2, false},
    {305, "SUMX2PY2", 2, 2, false},
    {306, "CHITEST", 2, 2, false},
    {307, "CORREL", 2, 2, false},
    {308, "COVAR", 2, 2, false},
    {309, "FORECAST", 3, 3, false},
    {310, "FTEST", 2, 2, false},
    {311, "INTERCEPT", 2, 2, false},
    {312, "PEARSON", 2, 2, false},
    {313, "RSQ", 2, 2, false},
    {314, "STEYX", 2, 2, false},
    {315, "SLOPE", 2, 2, false},
    {316, "TTEST", 4, 4, false},
    {317, "PROB", 3, 4, true},
    {318, "DEVSQ", 1, kVariadicMax, true},
    {319, "GEOMEAN", 1, kVariadicMax, true},
    {320, "HARMEAN", 1, kVariadicMax, true},
    {321, "SUMSQ", 0, kVariadicMax, true},
    {322, "KURT", 1, kVariadicMax, true},
    {323, "SKEW", 1, kVariadicMax, true},
    {324, "ZTEST", 2, 3, true},
    {325, "LARGE", 2, 2, false},
    {326, "SMALL", 2, 2, false},
    {327, "QUARTILE", 2, 2, false},
    {328, "PERCENTILE", 2, 2, false},
    {329, "PERCENTRANK", 2, 3, true},
    {330, "MODE", 1, kVariadicMax, true},
    {331, "TRIMMEAN", 2, 2, false},
    {332, "TINV", 2, 2, false},
    {334, "MOVIE.COMMAND", 3, 4, true, FuncTab::kFtab, true},
    {335, "GET.MOVIE", 2, 3, true, FuncTab::kFtab, true},
    {336, "CONCATENATE", 0, kVariadicMax, true},
    {337, "POWER", 2, 2, false},
    {338, "PIVOT.ADD.DATA", 2, 3, true, FuncTab::kFtab, true},
    {339, "GET.PIVOT.TABLE", 1, 2, true, FuncTab::kFtab, true},
    {340, "GET.PIVOT.FIELD", 1, 2, true, FuncTab::kFtab, true},
    {341, "GET.PIVOT.ITEM", 1, 2, true, FuncTab::kFtab, true},
    {342, "RADIANS", 1, 1, false},
    {343, "DEGREES", 1, 1, false},
    {344, "SUBTOTAL", 2, kVariadicMax, true},
    {345, "SUMIF", 2, 3, true},
    {346, "COUNTIF", 2, 2, false},
    {347, "COUNTBLANK", 1, 1, false},
    {348, "SCENARIO.GET", 1, 2, true, FuncTab::kFtab, true},
    {349, "OPTIONS.LISTS.GET", 1, 1, false, FuncTab::kFtab, true},
    {350, "ISPMT", 4, 4, false},
    {351, "DATEDIF", 3, 3, false},
    {352, "DATESTRING", 1, 1, false},
    {353, "NUMBERSTRING", 2, 2, false},
    {354, "ROMAN", 1, 2, true},
    {355, "OPEN.DIALOG", 0, 1, true, FuncTab::kFtab, true},
    {356, "SAVE.DIALOG", 0, 1, true, FuncTab::kFtab, true},
    {357, "VIEW.GET", 1, 2, true, FuncTab::kFtab, true},
    {358, "GETPIVOTDATA", 2, kVariadicMax, true},
    {359, "HYPERLINK", 1, 2, true},
    {360, "PHONETIC", 1, 1, false},
    {361, "AVERAGEA", 0, kVariadicMax, true},
    {362, "MAXA", 0, kVariadicMax, true},
    {363, "MINA", 0, kVariadicMax, true},
    {364, "STDEVPA", 0, kVariadicMax, true},
    {365, "VARPA", 0, kVariadicMax, true},
    {366, "STDEVA", 0, kVariadicMax, true},
    {367, "VARA", 0, kVariadicMax, true},
    {368, "BAHTTEXT", 1, 1, false},
    {369, "THAIDAYOFWEEK", 1, 1, false},
    {370, "THAIDIGIT", 1, 1, false},
    {371, "THAIMONTHOFYEAR", 1, 1, false},
    {372, "THAINUMSOUND", 1, 1, false},
    {373, "THAINUMSTRING", 1, 1, false},
    {374, "THAISTRINGLENGTH", 1, 1, false},
    {375, "ISTHAIDIGIT", 1, 1, false},
    {376, "ROUNDBAHTDOWN", 1, 1, false},
    {377, "ROUNDBAHTUP", 1, 1, false},
    {378, "THAIYEAR", 1, 1, false},
    {379, "RTD", 2, kVariadicMax, true},
    // Ids and the PtgFunc / PtgFuncVar choice decoded from an Excel-365-saved
    // .xlsb; the arity bounds are the documented signatures.
    {380, "CUBEVALUE", 1, kVariadicMax, true},
    {381, "CUBEMEMBER", 2, 3, true},
    {382, "CUBEMEMBERPROPERTY", 3, 3, false},
    {383, "CUBERANKEDMEMBER", 3, 4, true},
    // ---- Analysis ToolPak functions Excel 2007 made native ---------------
    // These ids were decoded from the `PtgFunc` / `PtgFuncVar` tokens of an
    // Excel-365-produced workbook (`tests/fixtures/excel/xlsb_func_ids.xlsb`,
    // one probe formula per function per arity); the harvester that produced
    // it is `tools/dev/xlsb_func_id_harvest.py`. A row is fixed-arity
    // (`variadic = false`) exactly when Excel encoded the call as `PtgFunc`,
    // in which case `arg_min` is the arity Excel accepted -- the Reader pops
    // that many operands for such a call.
    {384, "HEX2BIN", 1, 2, true},
    {385, "HEX2DEC", 1, 1, false},
    {386, "HEX2OCT", 1, 2, true},
    {387, "DEC2BIN", 1, 2, true},
    {388, "DEC2HEX", 1, 2, true},
    {389, "DEC2OCT", 1, 2, true},
    {390, "OCT2BIN", 1, 2, true},
    {391, "OCT2HEX", 1, 2, true},
    {392, "OCT2DEC", 1, 1, false},
    {393, "BIN2DEC", 1, 1, false},
    {394, "BIN2OCT", 1, 2, true},
    {395, "BIN2HEX", 1, 2, true},
    {396, "IMSUB", 2, 2, false},
    {397, "IMDIV", 2, 2, false},
    {398, "IMPOWER", 2, 2, false},
    {399, "IMABS", 1, 1, false},
    {400, "IMSQRT", 1, 1, false},
    {401, "IMLN", 1, 1, false},
    {402, "IMLOG2", 1, 1, false},
    {403, "IMLOG10", 1, 1, false},
    {404, "IMSIN", 1, 1, false},
    {405, "IMCOS", 1, 1, false},
    {406, "IMEXP", 1, 1, false},
    {407, "IMARGUMENT", 1, 1, false},
    {408, "IMCONJUGATE", 1, 1, false},
    {409, "IMAGINARY", 1, 1, false},
    {410, "IMREAL", 1, 1, false},
    {411, "COMPLEX", 2, 3, true},
    {412, "IMSUM", 1, kVariadicMax, true},
    {413, "IMPRODUCT", 1, kVariadicMax, true},
    {414, "SERIESSUM", 4, 4, false},
    {415, "FACTDOUBLE", 1, 1, false},
    {416, "SQRTPI", 1, 1, false},
    {417, "QUOTIENT", 2, 2, false},
    {418, "DELTA", 1, 2, true},
    {419, "GESTEP", 1, 2, true},
    {420, "ISEVEN", 1, 1, false},
    {421, "ISODD", 1, 1, false},
    {422, "MROUND", 2, 2, false},
    {423, "ERF", 1, 2, true},
    {424, "ERFC", 1, 1, false},
    {425, "BESSELJ", 2, 2, false},
    {426, "BESSELK", 2, 2, false},
    {427, "BESSELY", 2, 2, false},
    {428, "BESSELI", 2, 2, false},
    {429, "XIRR", 2, 3, true},
    {430, "XNPV", 3, 3, false},
    {431, "PRICEMAT", 5, 6, true},
    {432, "YIELDMAT", 5, 6, true},
    {433, "INTRATE", 4, 5, true},
    {434, "RECEIVED", 4, 5, true},
    {435, "DISC", 4, 5, true},
    {436, "PRICEDISC", 4, 5, true},
    {437, "YIELDDISC", 4, 5, true},
    {438, "TBILLEQ", 3, 3, false},
    {439, "TBILLPRICE", 3, 3, false},
    {440, "TBILLYIELD", 3, 3, false},
    {441, "PRICE", 6, 7, true},
    {442, "YIELD", 6, 7, true},
    {443, "DOLLARDE", 2, 2, false},
    {444, "DOLLARFR", 2, 2, false},
    {445, "NOMINAL", 2, 2, false},
    {446, "EFFECT", 2, 2, false},
    {447, "CUMPRINC", 6, 6, false},
    {448, "CUMIPMT", 6, 6, false},
    {449, "EDATE", 2, 2, false},
    {450, "EOMONTH", 2, 2, false},
    {451, "YEARFRAC", 2, 3, true},
    {452, "COUPDAYBS", 3, 4, true},
    {453, "COUPDAYS", 3, 4, true},
    {454, "COUPDAYSNC", 3, 4, true},
    {455, "COUPNCD", 3, 4, true},
    {456, "COUPNUM", 3, 4, true},
    {457, "COUPPCD", 3, 4, true},
    {458, "DURATION", 5, 6, true},
    {459, "MDURATION", 5, 6, true},
    {460, "ODDLPRICE", 7, 8, true},
    {461, "ODDLYIELD", 7, 8, true},
    {462, "ODDFPRICE", 8, 9, true},
    {463, "ODDFYIELD", 8, 9, true},
    {464, "RANDBETWEEN", 2, 2, false},
    {465, "WEEKNUM", 1, 2, true},
    {466, "AMORDEGRC", 6, 7, true},
    {467, "AMORLINC", 6, 7, true},
    {468, "CONVERT", 3, 3, false},
    {469, "ACCRINT", 6, 8, true},
    {470, "ACCRINTM", 4, 5, true},
    {471, "WORKDAY", 2, 3, true},
    {472, "NETWORKDAYS", 2, 3, true},
    {473, "GCD", 1, kVariadicMax, true},
    {474, "MULTINOMIAL", 1, kVariadicMax, true},
    {475, "LCM", 1, kVariadicMax, true},
    {476, "FVSCHEDULE", 2, 2, false},
    {477, "CUBEKPIMEMBER", 3, 4, true},
    {478, "CUBESET", 2, 5, true},
    {479, "CUBESETCOUNT", 1, 1, false},
    {480, "IFERROR", 2, 2, false},
    {481, "COUNTIFS", 2, kVariadicMax, true},
    {482, "SUMIFS", 3, kVariadicMax, true},
    {483, "AVERAGEIF", 2, 3, true},
    {484, "AVERAGEIFS", 3, kVariadicMax, true},
    // ---- Commands ([MS-XLS] Cetab) ------------------------------------------
    {0, "BEEP", 0, 1, true, FuncTab::kCetab, true},
    {1, "OPEN", 0, 17, true, FuncTab::kCetab, true},
    {2, "OPEN.LINKS", 0, 15, true, FuncTab::kCetab, true},
    {3, "CLOSE.ALL", 0, 0, false, FuncTab::kCetab, true},
    {4, "SAVE", 0, 0, false, FuncTab::kCetab, true},
    {5, "SAVE.AS", 0, 7, true, FuncTab::kCetab, true},
    {6, "FILE.DELETE", 0, 1, true, FuncTab::kCetab, true},
    {7, "PAGE.SETUP", 0, 30, true, FuncTab::kCetab, true},
    {8, "PRINT", 0, 17, true, FuncTab::kCetab, true},
    {9, "PRINTER.SETUP", 0, 1, true, FuncTab::kCetab, true},
    {10, "QUIT", 0, 0, false, FuncTab::kCetab, true},
    {11, "NEW.WINDOW", 0, 0, false, FuncTab::kCetab, true},
    {12, "ARRANGE.ALL", 0, 4, true, FuncTab::kCetab, true},
    {13, "WINDOW.SIZE", 0, 3, true, FuncTab::kCetab, true},
    {14, "WINDOW.MOVE", 0, 3, true, FuncTab::kCetab, true},
    {15, "FULL", 0, 1, true, FuncTab::kCetab, true},
    {16, "CLOSE", 0, 2, true, FuncTab::kCetab, true},
    {17, "RUN", 0, 1, true, FuncTab::kCetab, true},
    {22, "SET.PRINT.AREA", 0, 1, true, FuncTab::kCetab, true},
    {23, "SET.PRINT.TITLES", 0, 2, true, FuncTab::kCetab, true},
    {24, "SET.PAGE.BREAK", 0, 0, false, FuncTab::kCetab, true},
    {25, "REMOVE.PAGE.BREAK", 0, 2, true, FuncTab::kCetab, true},
    {26, "FONT", 0, 2, true, FuncTab::kCetab, true},
    {27, "DISPLAY", 0, 9, true, FuncTab::kCetab, true},
    {28, "PROTECT.DOCUMENT", 0, 7, true, FuncTab::kCetab, true},
    {29, "PRECISION", 0, 1, true, FuncTab::kCetab, true},
    {30, "A1.R1C1", 0, 1, true, FuncTab::kCetab, true},
    {31, "CALCULATE.NOW", 0, 0, false, FuncTab::kCetab, true},
    {32, "CALCULATION", 0, 11, true, FuncTab::kCetab, true},
    {34, "DATA.FIND", 0, 1, true, FuncTab::kCetab, true},
    {35, "EXTRACT", 0, 1, true, FuncTab::kCetab, true},
    {36, "DATA.DELETE", 0, 0, false, FuncTab::kCetab, true},
    {37, "SET.DATABASE", 0, 0, false, FuncTab::kCetab, true},
    {38, "SET.CRITERIA", 0, 0, false, FuncTab::kCetab, true},
    {39, "SORT", 0, 1, true, FuncTab::kCetab, false},
    {40, "DATA.SERIES", 0, 6, true, FuncTab::kCetab, true},
    {41, "TABLE", 0, 2, true, FuncTab::kCetab, true},
    {42, "FORMAT.NUMBER", 0, 1, true, FuncTab::kCetab, true},
    {43, "ALIGNMENT", 0, 10, true, FuncTab::kCetab, true},
    {44, "STYLE", 0, 2, true, FuncTab::kCetab, true},
    {45, "BORDER", 0, 27, true, FuncTab::kCetab, true},
    {46, "CELL.PROTECTION", 0, 2, true, FuncTab::kCetab, true},
    {47, "COLUMN.WIDTH", 0, 1, true, FuncTab::kCetab, true},
    {48, "UNDO", 0, 0, false, FuncTab::kCetab, true},
    {49, "CUT", 0, 2, true, FuncTab::kCetab, true},
    {50, "COPY", 0, 2, true, FuncTab::kCetab, true},
    {51, "PASTE", 0, 1, true, FuncTab::kCetab, true},
    {52, "CLEAR", 0, 1, true, FuncTab::kCetab, true},
    {53, "PASTE.SPECIAL", 0, 7, true, FuncTab::kCetab, true},
    {54, "EDIT.DELETE", 0, 1, true, FuncTab::kCetab, true},
    {55, "INSERT", 0, 2, true, FuncTab::kCetab, true},
    {56, "FILL.RIGHT", 0, 0, false, FuncTab::kCetab, true},
    {57, "FILL.DOWN", 0, 0, false, FuncTab::kCetab, true},
    {61, "DEFINE.NAME", 0, 1, true, FuncTab::kCetab, true},
    {62, "CREATE.NAMES", 0, 4, true, FuncTab::kCetab, true},
    {63, "FORMULA.GOTO", 0, 1, true, FuncTab::kCetab, true},
    {64, "FORMULA.FIND", 0, 12, true, FuncTab::kCetab, true},
    {65, "SELECT.LAST.CELL", 0, 0, false, FuncTab::kCetab, true},
    {66, "SHOW.ACTIVE.CELL", 0, 0, false, FuncTab::kCetab, true},
    {67, "GALLERY.AREA", 0, 2, true, FuncTab::kCetab, true},
    {68, "GALLERY.BAR", 0, 2, true, FuncTab::kCetab, true},
    {69, "GALLERY.COLUMN", 0, 2, true, FuncTab::kCetab, true},
    {70, "GALLERY.LINE", 0, 2, true, FuncTab::kCetab, true},
    {71, "GALLERY.PIE", 0, 2, true, FuncTab::kCetab, true},
    {72, "GALLERY.SCATTER", 0, 2, true, FuncTab::kCetab, true},
    {73, "COMBINATION", 0, 1, true, FuncTab::kCetab, true},
    {74, "PREFERRED", 0, 0, false, FuncTab::kCetab, true},
    {75, "ADD.OVERLAY", 0, 0, false, FuncTab::kCetab, true},
    {76, "GRIDLINES", 0, 7, true, FuncTab::kCetab, true},
    {77, "SET.PREFERRED", 0, 1, true, FuncTab::kCetab, true},
    {78, "AXES", 0, 6, true, FuncTab::kCetab, true},
    {79, "LEGEND", 0, 1, true, FuncTab::kCetab, true},
    {80, "ATTACH.TEXT", 0, 3, true, FuncTab::kCetab, true},
    {81, "ADD.ARROW", 0, 0, false, FuncTab::kCetab, true},
    {82, "SELECT.CHART", 0, 0, false, FuncTab::kCetab, true},
    {83, "SELECT.PLOT.AREA", 0, 0, false, FuncTab::kCetab, true},
    {84, "PATTERNS", 0, 13, true, FuncTab::kCetab, true},
    {85, "MAIN.CHART", 0, 10, true, FuncTab::kCetab, true},
    {86, "OVERLAY", 0, 12, true, FuncTab::kCetab, true},
    {87, "SCALE", 0, 10, true, FuncTab::kCetab, true},
    {88, "FORMAT.LEGEND", 0, 1, true, FuncTab::kCetab, true},
    {89, "FORMAT.TEXT", 0, 11, true, FuncTab::kCetab, true},
    {90, "EDIT.REPEAT", 0, 0, false, FuncTab::kCetab, true},
    {91, "PARSE", 0, 1, true, FuncTab::kCetab, true},
    {92, "JUSTIFY", 0, 0, false, FuncTab::kCetab, true},
    {93, "HIDE", 0, 0, false, FuncTab::kCetab, true},
    {94, "UNHIDE", 0, 1, true, FuncTab::kCetab, true},
    {95, "WORKSPACE", 0, 16, true, FuncTab::kCetab, true},
    {96, "FORMULA", 0, 1, true, FuncTab::kCetab, true},
    {97, "FORMULA.FILL", 0, 1, true, FuncTab::kCetab, true},
    {98, "FORMULA.ARRAY", 0, 1, true, FuncTab::kCetab, true},
    {99, "DATA.FIND.NEXT", 0, 0, false, FuncTab::kCetab, true},
    {100, "DATA.FIND.PREV", 0, 0, false, FuncTab::kCetab, true},
    {101, "FORMULA.FIND.NEXT", 0, 0, false, FuncTab::kCetab, true},
    {102, "FORMULA.FIND.PREV", 0, 0, false, FuncTab::kCetab, true},
    {103, "ACTIVATE", 0, 2, true, FuncTab::kCetab, true},
    {104, "ACTIVATE.NEXT", 0, 1, true, FuncTab::kCetab, true},
    {105, "ACTIVATE.PREV", 0, 1, true, FuncTab::kCetab, true},
    {106, "UNLOCKED.NEXT", 0, 0, false, FuncTab::kCetab, true},
    {107, "UNLOCKED.PREV", 0, 0, false, FuncTab::kCetab, true},
    {108, "COPY.PICTURE", 0, 3, true, FuncTab::kCetab, true},
    {109, "SELECT", 0, 2, true, FuncTab::kCetab, true},
    {110, "DELETE.NAME", 0, 1, true, FuncTab::kCetab, true},
    {111, "DELETE.FORMAT", 0, 1, true, FuncTab::kCetab, true},
    {112, "VLINE", 0, 1, true, FuncTab::kCetab, true},
    {113, "HLINE", 0, 1, true, FuncTab::kCetab, true},
    {114, "VPAGE", 0, 1, true, FuncTab::kCetab, true},
    {115, "HPAGE", 0, 1, true, FuncTab::kCetab, true},
    {116, "VSCROLL", 0, 2, true, FuncTab::kCetab, true},
    {117, "HSCROLL", 0, 2, true, FuncTab::kCetab, true},
    {118, "ALERT", 0, 3, true, FuncTab::kCetab, true},
    {119, "NEW", 0, 3, true, FuncTab::kCetab, true},
    {120, "CANCEL.COPY", 0, 1, true, FuncTab::kCetab, true},
    {121, "SHOW.CLIPBOARD", 0, 0, false, FuncTab::kCetab, true},
    {122, "MESSAGE", 0, 2, true, FuncTab::kCetab, true},
    {124, "PASTE.LINK", 0, 0, false, FuncTab::kCetab, true},
    {125, "APP.ACTIVATE", 0, 2, true, FuncTab::kCetab, true},
    {126, "DELETE.ARROW", 0, 0, false, FuncTab::kCetab, true},
    {127, "ROW.HEIGHT", 0, 1, true, FuncTab::kCetab, true},
    {128, "FORMAT.MOVE", 0, 1, true, FuncTab::kCetab, true},
    {129, "FORMAT.SIZE", 0, 1, true, FuncTab::kCetab, true},
    {130, "FORMULA.REPLACE", 0, 11, true, FuncTab::kCetab, true},
    {131, "SEND.KEYS", 0, 2, true, FuncTab::kCetab, true},
    {132, "SELECT.SPECIAL", 0, 3, true, FuncTab::kCetab, true},
    {133, "APPLY.NAMES", 0, 7, true, FuncTab::kCetab, true},
    {134, "REPLACE.FONT", 0, 10, true, FuncTab::kCetab, true},
    {135, "FREEZE.PANES", 0, 3, true, FuncTab::kCetab, true},
    {136, "SHOW.INFO", 0, 1, true, FuncTab::kCetab, true},
    {137, "SPLIT", 0, 2, true, FuncTab::kCetab, true},
    {138, "ON.WINDOW", 0, 2, true, FuncTab::kCetab, true},
    {139, "ON.DATA", 0, 2, true, FuncTab::kCetab, true},
    {140, "DISABLE.INPUT", 0, 1, true, FuncTab::kCetab, true},
    {142, "OUTLINE", 0, 4, true, FuncTab::kCetab, true},
    {143, "LIST.NAMES", 0, 0, false, FuncTab::kCetab, true},
    {144, "FILE.CLOSE", 0, 2, true, FuncTab::kCetab, true},
    {145, "SAVE.WORKBOOK", 0, 6, true, FuncTab::kCetab, true},
    {146, "DATA.FORM", 0, 0, false, FuncTab::kCetab, true},
    {147, "COPY.CHART", 0, 1, true, FuncTab::kCetab, true},
    {148, "ON.TIME", 0, 4, true, FuncTab::kCetab, true},
    {149, "WAIT", 0, 1, true, FuncTab::kCetab, true},
    {150, "FORMAT.FONT", 0, 15, true, FuncTab::kCetab, true},
    {151, "FILL.UP", 0, 0, false, FuncTab::kCetab, true},
    {152, "FILL.LEFT", 0, 0, false, FuncTab::kCetab, true},
    {153, "DELETE.OVERLAY", 0, 0, false, FuncTab::kCetab, true},
    {155, "SHORT.MENUS", 0, 1, true, FuncTab::kCetab, true},
    {159, "SET.UPDATE.STATUS", 0, 3, true, FuncTab::kCetab, true},
    {161, "COLOR.PALETTE", 0, 1, true, FuncTab::kCetab, true},
    {162, "DELETE.STYLE", 0, 1, true, FuncTab::kCetab, true},
    {163, "WINDOW.RESTORE", 0, 1, true, FuncTab::kCetab, true},
    {164, "WINDOW.MAXIMIZE", 0, 1, true, FuncTab::kCetab, true},
    {166, "CHANGE.LINK", 0, 3, true, FuncTab::kCetab, true},
    {167, "CALCULATE.DOCUMENT", 0, 0, false, FuncTab::kCetab, true},
    {168, "ON.KEY", 0, 2, true, FuncTab::kCetab, true},
    {169, "APP.RESTORE", 0, 0, false, FuncTab::kCetab, true},
    {170, "APP.MOVE", 0, 2, true, FuncTab::kCetab, true},
    {171, "APP.SIZE", 0, 2, true, FuncTab::kCetab, true},
    {172, "APP.MINIMIZE", 0, 0, false, FuncTab::kCetab, true},
    {173, "APP.MAXIMIZE", 0, 0, false, FuncTab::kCetab, true},
    {174, "BRING.TO.FRONT", 0, 0, false, FuncTab::kCetab, true},
    {175, "SEND.TO.BACK", 0, 0, false, FuncTab::kCetab, true},
    {185, "MAIN.CHART.TYPE", 0, 1, true, FuncTab::kCetab, true},
    {186, "OVERLAY.CHART.TYPE", 0, 1, true, FuncTab::kCetab, true},
    {187, "SELECT.END", 0, 1, true, FuncTab::kCetab, true},
    {188, "OPEN.MAIL", 0, 2, true, FuncTab::kCetab, true},
    {189, "SEND.MAIL", 0, 1, true, FuncTab::kCetab, true},
    {190, "STANDARD.FONT", 0, 9, true, FuncTab::kCetab, true},
    {191, "CONSOLIDATE", 0, 5, true, FuncTab::kCetab, true},
    {192, "SORT.SPECIAL", 0, 1, true, FuncTab::kCetab, true},
    {193, "GALLERY.3D.AREA", 0, 1, true, FuncTab::kCetab, true},
    {194, "GALLERY.3D.COLUMN", 0, 1, true, FuncTab::kCetab, true},
    {195, "GALLERY.3D.LINE", 0, 1, true, FuncTab::kCetab, true},
    {196, "GALLERY.3D.PIE", 0, 1, true, FuncTab::kCetab, true},
    {197, "VIEW.3D", 0, 6, true, FuncTab::kCetab, true},
    {198, "GOAL.SEEK", 0, 3, true, FuncTab::kCetab, true},
    {199, "WORKGROUP", 0, 1, true, FuncTab::kCetab, true},
    {200, "FILL.GROUP", 0, 1, true, FuncTab::kCetab, true},
    {201, "UPDATE.LINK", 0, 2, true, FuncTab::kCetab, true},
    {202, "PROMOTE", 0, 1, true, FuncTab::kCetab, true},
    {203, "DEMOTE", 0, 1, true, FuncTab::kCetab, true},
    {204, "SHOW.DETAIL", 0, 4, true, FuncTab::kCetab, true},
    {206, "UNGROUP", 0, 0, false, FuncTab::kCetab, true},
    {207, "OBJECT.PROPERTIES", 0, 2, true, FuncTab::kCetab, true},
    {208, "SAVE.NEW.OBJECT", 0, 1, true, FuncTab::kCetab, true},
    {209, "SHARE", 0, 0, false, FuncTab::kCetab, true},
    {210, "SHARE.NAME", 0, 1, true, FuncTab::kCetab, true},
    {211, "DUPLICATE", 0, 0, false, FuncTab::kCetab, true},
    {212, "APPLY.STYLE", 0, 1, true, FuncTab::kCetab, true},
    {213, "ASSIGN.TO.OBJECT", 0, 1, true, FuncTab::kCetab, true},
    {214, "OBJECT.PROTECTION", 0, 2, true, FuncTab::kCetab, true},
    {215, "HIDE.OBJECT", 0, 2, true, FuncTab::kCetab, true},
    {216, "SET.EXTRACT", 0, 0, false, FuncTab::kCetab, true},
    {217, "CREATE.PUBLISHER", 0, 4, true, FuncTab::kCetab, true},
    {218, "SUBSCRIBE.TO", 0, 2, true, FuncTab::kCetab, true},
    {219, "ATTRIBUTES", 0, 2, true, FuncTab::kCetab, true},
    {220, "SHOW.TOOLBAR", 0, 10, true, FuncTab::kCetab, true},
    {222, "PRINT.PREVIEW", 0, 1, true, FuncTab::kCetab, true},
    {223, "EDIT.COLOR", 0, 4, true, FuncTab::kCetab, true},
    {224, "SHOW.LEVELS", 0, 2, true, FuncTab::kCetab, true},
    {225, "FORMAT.MAIN", 0, 14, true, FuncTab::kCetab, true},
    {226, "FORMAT.OVERLAY", 0, 14, true, FuncTab::kCetab, true},
    {227, "ON.RECALC", 0, 2, true, FuncTab::kCetab, true},
    {228, "EDIT.SERIES", 0, 1, true, FuncTab::kCetab, true},
    {229, "DEFINE.STYLE", 0, 14, true, FuncTab::kCetab, true},
    {240, "LINE.PRINT", 0, 11, true, FuncTab::kCetab, true},
    {243, "ENTER.DATA", 0, 1, true, FuncTab::kCetab, true},
    {249, "GALLERY.RADAR", 0, 2, true, FuncTab::kCetab, true},
    {250, "MERGE.STYLES", 0, 1, true, FuncTab::kCetab, true},
    {251, "EDITION.OPTIONS", 0, 1, true, FuncTab::kCetab, true},
    {252, "PASTE.PICTURE", 0, 0, false, FuncTab::kCetab, true},
    {253, "PASTE.PICTURE.LINK", 0, 0, false, FuncTab::kCetab, true},
    {254, "SPELLING", 0, 6, true, FuncTab::kCetab, true},
    {256, "ZOOM", 0, 1, true, FuncTab::kCetab, true},
    {259, "INSERT.OBJECT", 0, 1, true, FuncTab::kCetab, true},
    {260, "WINDOW.MINIMIZE", 0, 1, true, FuncTab::kCetab, true},
    {265, "SOUND.NOTE", 0, 1, true, FuncTab::kCetab, true},
    {266, "SOUND.PLAY", 0, 1, true, FuncTab::kCetab, true},
    {267, "FORMAT.SHAPE", 0, 1, true, FuncTab::kCetab, true},
    {268, "EXTEND.POLYGON", 0, 1, true, FuncTab::kCetab, true},
    {269, "FORMAT.AUTO", 0, 7, true, FuncTab::kCetab, true},
    {272, "GALLERY.3D.BAR", 0, 1, true, FuncTab::kCetab, true},
    {273, "GALLERY.3D.SURFACE", 0, 1, true, FuncTab::kCetab, true},
    {274, "FILL.AUTO", 0, 1, true, FuncTab::kCetab, true},
    {276, "CUSTOMIZE.TOOLBAR", 0, 1, true, FuncTab::kCetab, true},
    {277, "ADD.TOOL", 0, 3, true, FuncTab::kCetab, true},
    {278, "EDIT.OBJECT", 0, 1, true, FuncTab::kCetab, true},
    {279, "ON.DOUBLECLICK", 0, 2, true, FuncTab::kCetab, true},
    {280, "ON.ENTRY", 0, 2, true, FuncTab::kCetab, true},
    {281, "WORKBOOK.ADD", 0, 3, true, FuncTab::kCetab, true},
    {282, "WORKBOOK.MOVE", 0, 3, true, FuncTab::kCetab, true},
    {283, "WORKBOOK.COPY", 0, 3, true, FuncTab::kCetab, true},
    {284, "WORKBOOK.OPTIONS", 0, 3, true, FuncTab::kCetab, true},
    {285, "SAVE.WORKSPACE", 0, 1, true, FuncTab::kCetab, true},
    {288, "CHART.WIZARD", 0, 1, true, FuncTab::kCetab, true},
    {289, "DELETE.TOOL", 0, 2, true, FuncTab::kCetab, true},
    {290, "MOVE.TOOL", 0, 6, true, FuncTab::kCetab, true},
    {291, "WORKBOOK.SELECT", 0, 3, true, FuncTab::kCetab, true},
    {292, "WORKBOOK.ACTIVATE", 0, 2, true, FuncTab::kCetab, true},
    {293, "ASSIGN.TO.TOOL", 0, 1, true, FuncTab::kCetab, true},
    {295, "COPY.TOOL", 0, 2, true, FuncTab::kCetab, true},
    {296, "RESET.TOOL", 0, 2, true, FuncTab::kCetab, true},
    {297, "CONSTRAIN.NUMERIC", 0, 1, true, FuncTab::kCetab, true},
    {298, "PASTE.TOOL", 0, 2, true, FuncTab::kCetab, true},
    {302, "WORKBOOK.NEW", 0, 3, true, FuncTab::kCetab, true},
    {305, "SCENARIO.CELLS", 0, 1, true, FuncTab::kCetab, true},
    {306, "SCENARIO.DELETE", 0, 1, true, FuncTab::kCetab, true},
    {307, "SCENARIO.ADD", 0, 1, true, FuncTab::kCetab, true},
    {308, "SCENARIO.EDIT", 0, 1, true, FuncTab::kCetab, true},
    {309, "SCENARIO.SHOW", 0, 1, true, FuncTab::kCetab, true},
    {310, "SCENARIO.SHOW.NEXT", 0, 0, false, FuncTab::kCetab, true},
    {311, "SCENARIO.SUMMARY", 0, 1, true, FuncTab::kCetab, true},
    {312, "PIVOT.TABLE.WIZARD", 0, 1, true, FuncTab::kCetab, true},
    {313, "PIVOT.FIELD.PROPERTIES", 0, 7, true, FuncTab::kCetab, true},
    {314, "PIVOT.FIELD", 0, 4, true, FuncTab::kCetab, true},
    {315, "PIVOT.ITEM", 0, 4, true, FuncTab::kCetab, true},
    {316, "PIVOT.ADD.FIELDS", 0, 5, true, FuncTab::kCetab, true},
    {318, "OPTIONS.CALCULATION", 0, 10, true, FuncTab::kCetab, true},
    {319, "OPTIONS.EDIT", 0, 11, true, FuncTab::kCetab, true},
    {320, "OPTIONS.VIEW", 0, 18, true, FuncTab::kCetab, true},
    {321, "ADDIN.MANAGER", 0, 3, true, FuncTab::kCetab, true},
    {322, "MENU.EDITOR", 0, 0, false, FuncTab::kCetab, true},
    {323, "ATTACH.TOOLBARS", 0, 0, false, FuncTab::kCetab, true},
    {324, "VBAActivate", 0, 2, true, FuncTab::kCetab, true},
    {325, "OPTIONS.CHART", 0, 3, true, FuncTab::kCetab, true},
    {328, "VBA.INSERT.FILE", 0, 1, true, FuncTab::kCetab, true},
    {330, "VBA.PROCEDURE.DEFINITION", 0, 0, false, FuncTab::kCetab, true},
    {336, "ROUTING.SLIP", 0, 1, true, FuncTab::kCetab, true},
    {338, "ROUTE.DOCUMENT", 0, 0, false, FuncTab::kCetab, true},
    {339, "MAIL.LOGON", 0, 1, true, FuncTab::kCetab, true},
    {342, "INSERT.PICTURE", 0, 2, true, FuncTab::kCetab, true},
    {343, "EDIT.TOOL", 0, 2, true, FuncTab::kCetab, true},
    {344, "GALLERY.DOUGHNUT", 0, 2, true, FuncTab::kCetab, true},
    {350, "CHART.TREND", 0, 8, true, FuncTab::kCetab, true},
    {352, "PIVOT.ITEM.PROPERTIES", 0, 7, true, FuncTab::kCetab, true},
    {354, "WORKBOOK.INSERT", 0, 1, true, FuncTab::kCetab, true},
    {355, "OPTIONS.TRANSITION", 0, 5, true, FuncTab::kCetab, true},
    {356, "OPTIONS.GENERAL", 0, 14, true, FuncTab::kCetab, true},
    {370, "FILTER.ADVANCED", 0, 1, true, FuncTab::kCetab, true},
    {373, "MAIL.ADD.MAILER", 0, 0, false, FuncTab::kCetab, true},
    {374, "MAIL.DELETE.MAILER", 0, 0, false, FuncTab::kCetab, true},
    {375, "MAIL.REPLY", 0, 0, false, FuncTab::kCetab, true},
    {376, "MAIL.REPLY.ALL", 0, 0, false, FuncTab::kCetab, true},
    {377, "MAIL.FORWARD", 0, 0, false, FuncTab::kCetab, true},
    {378, "MAIL.NEXT.LETTER", 0, 0, false, FuncTab::kCetab, true},
    {379, "DATA.LABEL", 0, 10, true, FuncTab::kCetab, true},
    {380, "INSERT.TITLE", 0, 5, true, FuncTab::kCetab, true},
    {381, "FONT.PROPERTIES", 0, 14, true, FuncTab::kCetab, true},
    {382, "MACRO.OPTIONS", 0, 10, true, FuncTab::kCetab, true},
    {383, "WORKBOOK.HIDE", 0, 2, true, FuncTab::kCetab, true},
    {384, "WORKBOOK.UNHIDE", 0, 1, true, FuncTab::kCetab, true},
    {385, "WORKBOOK.DELETE", 0, 1, true, FuncTab::kCetab, true},
    {386, "WORKBOOK.NAME", 0, 2, true, FuncTab::kCetab, true},
    {388, "GALLERY.CUSTOM", 0, 1, true, FuncTab::kCetab, true},
    {390, "ADD.CHART.AUTOFORMAT", 0, 2, true, FuncTab::kCetab, true},
    {391, "DELETE.CHART.AUTOFORMAT", 0, 1, true, FuncTab::kCetab, true},
    {392, "CHART.ADD.DATA", 0, 1, true, FuncTab::kCetab, true},
    {393, "AUTO.OUTLINE", 0, 0, false, FuncTab::kCetab, true},
    {394, "TAB.ORDER", 0, 0, false, FuncTab::kCetab, true},
    {395, "SHOW.DIALOG", 0, 1, true, FuncTab::kCetab, true},
    {396, "SELECT.ALL", 0, 0, false, FuncTab::kCetab, true},
    {397, "UNGROUP.SHEETS", 0, 0, false, FuncTab::kCetab, true},
    {398, "SUBTOTAL.CREATE", 0, 6, true, FuncTab::kCetab, true},
    {399, "SUBTOTAL.REMOVE", 0, 0, false, FuncTab::kCetab, true},
    {400, "RENAME.OBJECT", 0, 1, true, FuncTab::kCetab, true},
    {412, "WORKBOOK.SCROLL", 0, 2, true, FuncTab::kCetab, true},
    {413, "WORKBOOK.NEXT", 0, 0, false, FuncTab::kCetab, true},
    {414, "WORKBOOK.PREV", 0, 0, false, FuncTab::kCetab, true},
    {415, "WORKBOOK.TAB.SPLIT", 0, 1, true, FuncTab::kCetab, true},
    {416, "FULL.SCREEN", 0, 1, true, FuncTab::kCetab, true},
    {417, "WORKBOOK.PROTECT", 0, 3, true, FuncTab::kCetab, true},
    {420, "SCROLLBAR.PROPERTIES", 0, 7, true, FuncTab::kCetab, true},
    {421, "PIVOT.SHOW.PAGES", 0, 2, true, FuncTab::kCetab, true},
    {422, "TEXT.TO.COLUMNS", 0, 1, true, FuncTab::kCetab, true},
    {423, "FORMAT.CHARTTYPE", 0, 4, true, FuncTab::kCetab, true},
    {424, "LINK.FORMAT", 0, 0, false, FuncTab::kCetab, true},
    {425, "TRACER.DISPLAY", 0, 2, true, FuncTab::kCetab, true},
    {430, "TRACER.NAVIGATE", 0, 3, true, FuncTab::kCetab, true},
    {431, "TRACER.CLEAR", 0, 0, false, FuncTab::kCetab, true},
    {432, "TRACER.ERROR", 0, 0, false, FuncTab::kCetab, true},
    {433, "PIVOT.FIELD.GROUP", 0, 4, true, FuncTab::kCetab, true},
    {434, "PIVOT.FIELD.UNGROUP", 0, 0, false, FuncTab::kCetab, true},
    {435, "CHECKBOX.PROPERTIES", 0, 5, true, FuncTab::kCetab, true},
    {436, "LABEL.PROPERTIES", 0, 3, true, FuncTab::kCetab, true},
    {437, "LISTBOX.PROPERTIES", 0, 5, true, FuncTab::kCetab, true},
    {438, "EDITBOX.PROPERTIES", 0, 4, true, FuncTab::kCetab, true},
    {439, "PIVOT.REFRESH", 0, 1, true, FuncTab::kCetab, true},
    {440, "LINK.COMBO", 0, 1, true, FuncTab::kCetab, true},
    {441, "OPEN.TEXT", 0, 17, true, FuncTab::kCetab, true},
    {442, "HIDE.DIALOG", 0, 1, true, FuncTab::kCetab, true},
    {443, "SET.DIALOG.FOCUS", 0, 1, true, FuncTab::kCetab, true},
    {444, "ENABLE.OBJECT", 0, 2, true, FuncTab::kCetab, true},
    {445, "PUSHBUTTON.PROPERTIES", 0, 6, true, FuncTab::kCetab, true},
    {446, "SET.DIALOG.DEFAULT", 0, 1, true, FuncTab::kCetab, true},
    {447, "FILTER", 0, 6, true, FuncTab::kCetab, false},
    {448, "FILTER.SHOW.ALL", 0, 0, false, FuncTab::kCetab, true},
    {449, "CLEAR.OUTLINE", 0, 0, false, FuncTab::kCetab, true},
    {450, "FUNCTION.WIZARD", 0, 1, true, FuncTab::kCetab, true},
    {451, "ADD.LIST.ITEM", 0, 2, true, FuncTab::kCetab, true},
    {452, "SET.LIST.ITEM", 0, 2, true, FuncTab::kCetab, true},
    {453, "REMOVE.LIST.ITEM", 0, 2, true, FuncTab::kCetab, true},
    {454, "SELECT.LIST.ITEM", 0, 2, true, FuncTab::kCetab, true},
    {455, "SET.CONTROL.VALUE", 0, 1, true, FuncTab::kCetab, true},
    {456, "SAVE.COPY.AS", 0, 1, true, FuncTab::kCetab, true},
    {458, "OPTIONS.LISTS.ADD", 0, 1, true, FuncTab::kCetab, true},
    {459, "OPTIONS.LISTS.DELETE", 0, 1, true, FuncTab::kCetab, true},
    {460, "SERIES.AXES", 0, 1, true, FuncTab::kCetab, true},
    {461, "SERIES.X", 0, 1, true, FuncTab::kCetab, true},
    {462, "SERIES.Y", 0, 2, true, FuncTab::kCetab, true},
    {463, "ERRORBAR.X", 0, 1, true, FuncTab::kCetab, true},
    {464, "ERRORBAR.Y", 0, 1, true, FuncTab::kCetab, true},
    {465, "FORMAT.CHART", 0, 1, true, FuncTab::kCetab, true},
    {466, "SERIES.ORDER", 0, 3, true, FuncTab::kCetab, true},
    {467, "MAIL.LOGOFF", 0, 0, false, FuncTab::kCetab, true},
    {468, "CLEAR.ROUTING.SLIP", 0, 1, true, FuncTab::kCetab, true},
    {469, "APP.ACTIVATE.MICROSOFT", 0, 1, true, FuncTab::kCetab, true},
    {470, "MAIL.EDIT.MAILER", 0, 1, true, FuncTab::kCetab, true},
    {471, "ON.SHEET", 0, 3, true, FuncTab::kCetab, true},
    {472, "STANDARD.WIDTH", 0, 1, true, FuncTab::kCetab, true},
    {473, "SCENARIO.MERGE", 0, 1, true, FuncTab::kCetab, true},
    {474, "SUMMARY.INFO", 0, 5, true, FuncTab::kCetab, true},
    {475, "FIND.FILE", 0, 0, false, FuncTab::kCetab, true},
    {476, "ACTIVE.CELL.FONT", 0, 14, true, FuncTab::kCetab, true},
    {477, "ENABLE.TIPWIZARD", 0, 1, true, FuncTab::kCetab, true},
    {478, "VBA.MAKE.ADDIN", 0, 1, true, FuncTab::kCetab, true},
    {480, "INSERTDATATABLE", 0, 1, true, FuncTab::kCetab, true},
    {481, "WORKGROUP.OPTIONS", 0, 0, false, FuncTab::kCetab, true},
    {482, "MAIL.SEND.MAILER", 0, 2, true, FuncTab::kCetab, true},
    {485, "AUTOCORRECT", 0, 2, true, FuncTab::kCetab, true},
    {489, "POST.DOCUMENT", 0, 1, true, FuncTab::kCetab, true},
    {491, "PICKLIST", 0, 0, false, FuncTab::kCetab, true},
    {493, "VIEW.SHOW", 0, 1, true, FuncTab::kCetab, true},
    {494, "VIEW.DEFINE", 0, 3, true, FuncTab::kCetab, true},
    {495, "VIEW.DELETE", 0, 1, true, FuncTab::kCetab, true},
    {509, "SHEET.BACKGROUND", 0, 2, true, FuncTab::kCetab, true},
    {510, "INSERT.MAP.OBJECT", 0, 0, false, FuncTab::kCetab, true},
    {511, "OPTIONS.MENONO", 0, 5, true, FuncTab::kCetab, true},
    {517, "MSOCHECKS", 0, 0, false, FuncTab::kCetab, false},
    {518, "NORMAL", 0, 0, false, FuncTab::kCetab, true},
    {519, "LAYOUT", 0, 0, false, FuncTab::kCetab, true},
    {520, "RM.PRINT.AREA", 0, 1, true, FuncTab::kCetab, true},
    {521, "CLEAR.PRINT.AREA", 0, 0, false, FuncTab::kCetab, true},
    {522, "ADD.PRINT.AREA", 0, 0, false, FuncTab::kCetab, true},
    {523, "MOVE.BRK", 0, 4, true, FuncTab::kCetab, true},
    {545, "HIDECURR.NOTE", 0, 1, true, FuncTab::kCetab, true},
    {546, "HIDEALL.NOTES", 0, 1, true, FuncTab::kCetab, true},
    {547, "DELETE.NOTE", 0, 1, true, FuncTab::kCetab, true},
    {548, "TRAVERSE.NOTES", 0, 1, true, FuncTab::kCetab, true},
    {549, "ACTIVATE.NOTES", 0, 1, true, FuncTab::kCetab, true},
    {620, "PROTECT.REVISIONS", 0, 0, false, FuncTab::kCetab, true},
    {621, "UNPROTECT.REVISIONS", 0, 0, false, FuncTab::kCetab, true},
    {647, "OPTIONS.ME", 0, 1, true, FuncTab::kCetab, true},
    {653, "WEB.PUBLISH", 0, 9, true, FuncTab::kCetab, true},
    {667, "NEWWEBQUERY", 0, 1, true, FuncTab::kCetab, true},
    {673, "PIVOT.TABLE.CHART", 0, 1, true, FuncTab::kCetab, true},
    {753, "OPTIONS.SAVE", 0, 4, true, FuncTab::kCetab, true},
    {755, "OPTIONS.SPELL", 0, 12, true, FuncTab::kCetab, true},
    {808, "HIDEALL.INKANNOTS", 0, 1, true, FuncTab::kCetab, true},
}};

constexpr std::size_t kEntriesCount = kEntries.size();

constexpr bool EntryLess(const XlsbFuncEntry& a, FuncTab kind, std::uint16_t id) {
  return a.kind != kind ? a.kind < kind : a.id < id;
}

constexpr bool TableIsSortedByKindAndId() {
  for (std::size_t i = 1; i < kEntriesCount; ++i) {
    if (!EntryLess(kEntries[i - 1], kEntries[i].kind, kEntries[i].id)) {
      return false;
    }
  }
  return true;
}

static_assert(TableIsSortedByKindAndId(), "kEntries must be sorted by (kind, id)");

// A name Excel accepts but never stores (the ja-JP formula bar's `JIS`
// for `DBCS`) is resolved by `io::canonical_function_name` before it
// reaches this table, so both persistence paths agree on the callee and
// there is exactly one place aliases are enumerated. This table stays a
// pure id <-> stored-name mapping.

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

/// The built-ins `xlsb_sets_calc_exp` lists, as `|NAME|`: those whose call,
/// as the whole body of a defined name, Excel 365 saves with `fCalcExp`,
/// harvested one name per built-in (cell and area arguments alike).
constexpr std::string_view kCalcExp =
    "|BYCOL|BYROW|CELL|CHOOSE|CHOOSECOLS|CHOOSEROWS|COLUMN|COPILOT|DROP|ENCODEURL|EXPAND|FILTER|FILTERXML|FREQUENCY|G"
    "ROUPBY|GROWTH|HLOOKUP|HSTACK|HYPERLINK|IF|IFERROR|IFNA|IFS|INDEX|LINEST|LOGEST|MAKEARRAY|MAP|MINVERSE|MMULT|MODE"
    ".MULT|MUNIT|PIVOTBY|RANDARRAY|REDUCE|REGEXEXTRACT|ROW|SCAN|SEQUENCE|SORT|SORTBY|STOCKHISTORY|SWITCH|TAKE|TEXTSPL"
    "IT|TOCOL|TOROW|TRANSPOSE|TREND|UNIQUE|VLOOKUP|VSTACK|WEBSERVICE|WRAPCOLS|WRAPROWS|XLOOKUP|";

/// `|NAME` with `name` upper-cased: the start of its entry in the tables above.
std::string EntryPrefix(std::string_view name) {
  std::string key = "|";
  key.append(strings::to_ascii_upper(name));
  return key;
}

}  // namespace

const std::size_t kXlsbFuncEntryCount = kEntriesCount;
const XlsbFuncEntry* const kXlsbFuncEntries = kEntries.data();

const XlsbFuncEntry* lookup_func_by_id(FuncTab kind, std::uint16_t id) {
  // NOLINTNEXTLINE(readability-qualified-auto): the iterator type may be
  // a raw pointer (libc++ macOS) or a wrapped iterator (libc++ wasm); a
  // bare `auto` works for both.
  auto it = std::lower_bound(kEntries.begin(), kEntries.end(), id,
                             [kind](const XlsbFuncEntry& entry, std::uint16_t v) { return EntryLess(entry, kind, v); });
  if (it == kEntries.end() || it->kind != kind || it->id != id || it->macro_only) {
    return nullptr;
  }
  return &(*it);
}

namespace {

/// Indices into `kEntries` ordered by name (case-insensitive, then id order),
/// built on first use.
const std::vector<std::uint32_t>& EntriesByName() {
  static const std::vector<std::uint32_t> index = [] {
    const auto by_name = [](std::uint32_t a, std::uint32_t b) {
      return strings::case_insensitive_compare(kEntries[a].name, kEntries[b].name) < 0;
    };
    std::vector<std::uint32_t> rows;
    sorted_index_order(rows, static_cast<std::uint32_t>(kEntriesCount), make_index_less(by_name));
    return rows;
  }();
  return index;
}

}  // namespace

const XlsbFuncEntry* lookup_command_by_name(std::string_view name) {
  const std::vector<std::uint32_t>& index = EntriesByName();
  // NOLINTNEXTLINE(readability-qualified-auto): iterator may be a raw pointer or a wrapper.
  auto it = std::lower_bound(index.begin(), index.end(), name, [](std::uint32_t row, std::string_view key) {
    return strings::case_insensitive_compare(kEntries[row].name, key) < 0;
  });
  if (it == index.end() || !strings::case_insensitive_eq(name, kEntries[*it].name)) {
    return nullptr;
  }
  return &kEntries[*it];
}

const XlsbFuncEntry* lookup_func_by_name(std::string_view name) {
  const XlsbFuncEntry* row = lookup_command_by_name(name);
  return row != nullptr && row->kind == FuncTab::kFtab && !row->macro_only ? row : nullptr;
}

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
  return kArrayResults.find(EntryPrefix(name) + "|") != std::string_view::npos;
}

bool xlsb_sets_calc_exp(std::string_view name) {
  return kCalcExp.find(EntryPrefix(name) + "|") != std::string_view::npos;
}

}  // namespace parser
}  // namespace formulon
