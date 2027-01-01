//
// Per-locale built-in number formats ids 0-163 as Mac Excel 365 16.113.4
// shows them in each of the fourteen UI locales. Windows profiles reuse the Mac table; Windows Excel
// 16.0.20430 in ja-JP renders every id 0-163 the same as Mac.
//
// Only ids whose rendering differs from the ECMA-376 table in `styles.cpp` are
// listed; every other id falls through to that table. Two shared rules keep the per-locale lists short: outside th-TH
// the Thai-digit ids 59-81 show as their Latin counterparts, and locales without East Asian date ids show 27-36 and
// 50-58 as the short date (14) or the long time (21).

#include "num_fmt_locale.h"

#include <array>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <string>
#include <string_view>

#include "excel_locale.h"
#include "styles.h"

namespace formulon {
namespace {

constexpr const char* kCodes[] = {
    /*   0 */ "\"¥\"#,##0;\"¥\"\\-#,##0",
    /*   1 */ "\"¥\"#,##0;[Red]\"¥\"\\-#,##0",
    /*   2 */ "\"¥\"#,##0.00;\"¥\"\\-#,##0.00",
    /*   3 */ "\"¥\"#,##0.00;[Red]\"¥\"\\-#,##0.00",
    /*   4 */ "yyyy/m/d",
    /*   5 */ "yyyy/m/d h:mm",
    /*   6 */ "\\$#,##0_);\\(\\$#,##0\\)",
    /*   7 */ "\\$#,##0_);[Red]\\(\\$#,##0\\)",
    /*   8 */ "\\$#,##0.00_);\\(\\$#,##0.00\\)",
    /*   9 */ "\\$#,##0.00_);[Red]\\(\\$#,##0.00\\)",
    /*  10 */ "[$-411]ge\\.m\\.d",
    /*  11 */ "[$-411]ggge\"年\"m\"月\"d\"日\"",
    /*  12 */ "m/d/yy",
    /*  13 */ "yyyy\"年\"m\"月\"d\"日\"",
    /*  14 */ "h\"時\"mm\"分\"",
    /*  15 */ "h\"時\"mm\"分\"ss\"秒\"",
    /*  16 */ "yyyy\"年\"m\"月\"",
    /*  17 */ "m\"月\"d\"日\"",
    /*  18 */ "#,##0;-#,##0",
    /*  19 */ "#,##0;[Red]-#,##0",
    /*  20 */ "#,##0.00;-#,##0.00",
    /*  21 */ "#,##0.00;[Red]-#,##0.00",
    /*  22 */ "_ * #,##0_ ;_ * \\-#,##0_ ;_ * \"-\"_ ;_ @_ ",
    /*  23 */ "_ \"¥\"* #,##0_ ;_ \"¥\"* \\-#,##0_ ;_ \"¥\"* \"-\"_ ;_ @_ ",
    /*  24 */ "_ * #,##0.00_ ;_ * \\-#,##0.00_ ;_ * \"-\"??_ ;_ @_ ",
    /*  25 */ "_ \"¥\"* #,##0.00_ ;_ \"¥\"* \\-#,##0.00_ ;_ \"¥\"* \"-\"??_ ;_ @_ ",
    /*  26 */ "mm:ss.0",
    /*  27 */ "\"$\"#,##0_);\\(\"$\"#,##0\\)",
    /*  28 */ "\"$\"#,##0_);[Red]\\(\"$\"#,##0\\)",
    /*  29 */ "\"$\"#,##0.00_);\\(\"$\"#,##0.00\\)",
    /*  30 */ "\"$\"#,##0.00_);[Red]\\(\"$\"#,##0.00\\)",
    /*  31 */ "#,##0.00_);(#,##0.00)",
    /*  32 */ "#,##0.00_);[Red](#,##0.00)",
    /*  33 */ "_(* #,##0_);_(* \\(#,##0\\);_(* \"-\"_);_(@_)",
    /*  34 */ "_(\"$\"* #,##0_);_(\"$\"* \\(#,##0\\);_(\"$\"* \"-\"_);_(@_)",
    /*  35 */ "_(* #,##0.00_);_(* \\(#,##0.00\\);_(* \"-\"??_);_(@_)",
    /*  36 */ "_(\"$\"* #,##0.00_);_(\"$\"* \\(#,##0.00\\);_(\"$\"* \"-\"??_);_(@_)",
    /*  37 */ "#,##0\\ \"€\";\\-#,##0\\ \"€\"",
    /*  38 */ "#,##0\\ \"€\";[Red]\\-#,##0\\ \"€\"",
    /*  39 */ "#,##0.00\\ \"€\";\\-#,##0.00\\ \"€\"",
    /*  40 */ "#,##0.00\\ \"€\";[Red]\\-#,##0.00\\ \"€\"",
    /*  41 */ "dd\\.mm\\.yy",
    /*  42 */ "dd\\. mmm yy",
    /*  43 */ "dd\\. mmm",
    /*  44 */ "mmm yy",
    /*  45 */ "hh:mm",
    /*  46 */ "hh:mm:ss",
    /*  47 */ "dd\\.mm\\.yy hh:mm",
    /*  48 */ "_-* #,##0_-;\\-* #,##0_-;_-* \"-\"_-;_-@_-",
    /*  49 */ "_-* #,##0\\ \"€\"_-;\\-* #,##0\\ \"€\"_-;_-* \"-\"\\ \"€\"_-;_-@_-",
    /*  50 */ "_-* #,##0.00_-;\\-* #,##0.00_-;_-* \"-\"??_-;_-@_-",
    /*  51 */ "_-* #,##0.00\\ \"€\"_-;\\-* #,##0.00\\ \"€\"_-;_-* \"-\"??\\ \"€\"_-;_-@_-",
    /*  52 */ "#,##0\\ \"€\"_);\\(#,##0\\ \"€\"\\)",
    /*  53 */ "#,##0\\ \"€\"_);[Red]\\(#,##0\\ \"€\"\\)",
    /*  54 */ "#,##0.00\\ \"€\"_);\\(#,##0.00\\ \"€\"\\)",
    /*  55 */ "#,##0.00\\ \"€\"_);[Red]\\(#,##0.00\\ \"€\"\\)",
    /*  56 */ "dd/mm/yyyy",
    /*  57 */ "dd-mmm-yy",
    /*  58 */ "dd-mmm",
    /*  59 */ "dd/mm/yyyy hh:mm",
    /*  60 */ "_ * #,##0_)_ ;_ * \\(#,##0\\)_ ;_ * \"-\"_)_ ;_ @_ ",
    /*  61 */ "_ * #,##0_)\\ \"€\"_ ;_ * \\(#,##0\\)\\ \"€\"_ ;_ * \"-\"_)\\ \"€\"_ ;_ @_ ",
    /*  62 */ "_ * #,##0.00_)_ ;_ * \\(#,##0.00\\)_ ;_ * \"-\"??_)_ ;_ @_ ",
    /*  63 */ "_ * #,##0.00_)\\ \"€\"_ ;_ * \\(#,##0.00\\)\\ \"€\"_ ;_ * \"-\"??_)\\ \"€\"_ ;_ @_ ",
    /*  64 */ "\"¥\"#,##0_);\\(\"¥\"#,##0\\)",
    /*  65 */ "\"¥\"#,##0_);[Red]\\(\"¥\"#,##0\\)",
    /*  66 */ "\"¥\"#,##0.00_);\\(\"¥\"#,##0.00\\)",
    /*  67 */ "\"¥\"#,##0.00_);[Red]\\(\"¥\"#,##0.00\\)",
    /*  68 */ "yyyy/m/d hh:mm",
    /*  69 */ "hh\"时\"mm\"分\"",
    /*  70 */ "hh\"时\"mm\"分\"ss\"秒\"",
    /*  71 */ "AM/PM\"tw\"h\"时\"mm\"分\"",
    /*  72 */ "AM/PM\"tw\"h\"时\"mm\"分\"ss\"秒\"",
    /*  73 */ "_(\"¥\"* #,##0_);_(\"¥\"* \\(#,##0\\);_(\"¥\"* \"-\"_);_(@_)",
    /*  74 */ "_(\"¥\"* #,##0.00_);_(\"¥\"* \\(#,##0.00\\);_(\"¥\"* \"-\"??_);_(@_)",
    /*  75 */ "\"₩\"#,##0_);\\(\"₩\"#,##0\\)",
    /*  76 */ "\"₩\"#,##0_);[Red]\\(\"₩\"#,##0\\)",
    /*  77 */ "\"₩\"#,##0.00_);\\(\"₩\"#,##0.00\\)",
    /*  78 */ "\"₩\"#,##0.00_);[Red]\\(\"₩\"#,##0.00\\)",
    /*  79 */ "yyyy\\.m\\.d",
    /*  80 */ "d\\.mmm\\.yy",
    /*  81 */ "d\\.mmm",
    /*  82 */ "mmm\\.yy",
    /*  83 */ "yyyy\\.m\\.d h:mm",
    /*  84 */ "yyyy\"年\" m\"月\" d\"日\"",
    /*  85 */ "m\\.d",
    /*  86 */ "m\\.d\\.yy",
    /*  87 */ "yyyy\"년\" m\"월\" d\"일\"",
    /*  88 */ "h\"시\" mm\"분\"",
    /*  89 */ "h\"시\" mm\"분\" ss\"초\"",
    /*  90 */ "_(\"₩\"* #,##0_);_(\"₩\"* \\(#,##0\\);_(\"₩\"* \"-\"_);_(@_)",
    /*  91 */ "_(\"₩\"* #,##0.00_);_(\"₩\"* \\(#,##0.00\\);_(\"₩\"* \"-\"??_);_(@_)",
    /*  92 */ "\"฿\"#,##0_);\\(\"฿\"#,##0\\)",
    /*  93 */ "\"฿\"#,##0_);[Red]\\(\"฿\"#,##0\\)",
    /*  94 */ "\"฿\"#,##0.00_);\\(\"฿\"#,##0.00\\)",
    /*  95 */ "\"฿\"#,##0.00_);[Red]\\(\"฿\"#,##0.00\\)",
    /*  96 */ "d/m/yy",
    /*  97 */ "d/m/yy hh:mm",
    /*  98 */ "_(\"฿\"* #,##0_);_(\"฿\"* \\(#,##0\\);_(\"฿\"* \"-\"_);_(@_)",
    /*  99 */ "_(\"฿\"* #,##0.00_);_(\"฿\"* \\(#,##0.00\\);_(\"฿\"* \"-\"??_);_(@_)",
    /* 100 */ "t0",
    /* 101 */ "t0.00",
    /* 102 */ "t#,##0",
    /* 103 */ "t#,##0.00",
    /* 104 */ "t\"฿\"#,##0_);\\(t\"฿\"#,##0\\)",
    /* 105 */ "t\"฿\"#,##0_);[Red]\\(t\"฿\"#,##0\\)",
    /* 106 */ "t\"฿\"#,##0.00_);\\(t\"฿\"#,##0.00\\)",
    /* 107 */ "t\"฿\"#,##0.00_);[Red]\\(t\"฿\"#,##0.00\\)",
    /* 108 */ "t0%",
    /* 109 */ "t0.00%",
    /* 110 */ "t# ?/?",
    /* 111 */ "t# ?\?/??",
    /* 112 */ "[$-D07041E]d/m/yy",
    /* 113 */ "[$-D07041E]d-mmm-yy",
    /* 114 */ "[$-D07041E]d-mmm",
    /* 115 */ "[$-D07041E]mmm-yy",
    /* 116 */ "[$-D07041E]hh:mm",
    /* 117 */ "[$-D07041E]hh:mm:ss",
    /* 118 */ "[$-D07041E]d/m/yy hh:mm",
    /* 119 */ "[$-D07041E]mm:ss",
    /* 120 */ "[$-D07041E][h]:mm:ss",
    /* 121 */ "[$-D07041E]mm:ss.0",
    /* 122 */ "d/m/bb",
    /* 123 */ "d/m/yy h:mm",
    /* 124 */ "\"$\"#,##0;\\-\"$\"#,##0",
    /* 125 */ "\"$\"#,##0;[Red]\\-\"$\"#,##0",
    /* 126 */ "\"$\"#,##0.00;\\-\"$\"#,##0.00",
    /* 127 */ "\"$\"#,##0.00;[Red]\\-\"$\"#,##0.00",
    /* 128 */ "dd/mm/yy",
    /* 129 */ "dd/mm/yy h:mm",
    /* 130 */ "_-\"$\"* #,##0_-;\\-\"$\"* #,##0_-;_-\"$\"* \"-\"_-;_-@_-",
    /* 131 */ "_-\"$\"* #,##0.00_-;\\-\"$\"* #,##0.00_-;_-\"$\"* \"-\"??_-;_-@_-",
    /* 132 */ "\"R$\"\\ #,##0;\\-\"R$\"\\ #,##0",
    /* 133 */ "\"R$\"\\ #,##0;[Red]\\-\"R$\"\\ #,##0",
    /* 134 */ "\"R$\"\\ #,##0.00;\\-\"R$\"\\ #,##0.00",
    /* 135 */ "\"R$\"\\ #,##0.00;[Red]\\-\"R$\"\\ #,##0.00",
    /* 136 */ "dd/mmm/yy",
    /* 137 */ "dd/mmm",
    /* 138 */ "mmm/yy",
    /* 139 */ "_-\"R$\"\\ * #,##0_-;\\-\"R$\"\\ * #,##0_-;_-\"R$\"\\ * \"-\"_-;_-@_-",
    /* 140 */ "_-\"R$\"\\ * #,##0.00_-;\\-\"R$\"\\ * #,##0.00_-;_-\"R$\"\\ * \"-\"??_-;_-@_-",
    /* 141 */ "#,##0\\ \"₽\";\\-#,##0\\ \"₽\"",
    /* 142 */ "#,##0\\ \"₽\";[Red]\\-#,##0\\ \"₽\"",
    /* 143 */ "#,##0.00\\ \"₽\";\\-#,##0.00\\ \"₽\"",
    /* 144 */ "#,##0.00\\ \"₽\";[Red]\\-#,##0.00\\ \"₽\"",
    /* 145 */ "dd\\.mm\\.yyyy",
    /* 146 */ "dd\\.mmm\\.yy",
    /* 147 */ "dd\\.mmm",
    /* 148 */ "dd\\.mm\\.yyyy hh:mm",
    /* 149 */ "_-* #,##0\\ \"₽\"_-;\\-* #,##0\\ \"₽\"_-;_-* \"-\"\\ \"₽\"_-;_-@_-",
    /* 150 */ "_-* #,##0.00\\ \"₽\"_-;\\-* #,##0.00\\ \"₽\"_-;_-* \"-\"??\\ \"₽\"_-;_-@_-",
    /* 151 */ "\"US$\"#,##0_);\\(\"US$\"#,##0\\)",
    /* 152 */ "\"US$\"#,##0_);[Red]\\(\"US$\"#,##0\\)",
    /* 153 */ "\"US$\"#,##0.00_);\\(\"US$\"#,##0.00\\)",
    /* 154 */ "\"US$\"#,##0.00_);[Red]\\(\"US$\"#,##0.00\\)",
    /* 155 */ "[$-404]e/m/d",
    /* 156 */ "[$-404]e\"年\"m\"月\"d\"日\"",
    /* 157 */ "上午/下午h\"時\"mm\"分\"",
    /* 158 */ "上午/下午h\"時\"mm\"分\"ss\"秒\"",
    /* 159 */ "dd/mm/yy hh:mm",
    /* 160 */ "\"€\"\\ #,##0_);\\(\"€\"\\ #,##0\\)",
    /* 161 */ "\"€\"\\ #,##0_);[Red]\\(\"€\"\\ #,##0\\)",
    /* 162 */ "\"€\"\\ #,##0.00_);\\(\"€\"\\ #,##0.00\\)",
    /* 163 */ "\"€\"\\ #,##0.00_);[Red]\\(\"€\"\\ #,##0.00\\)",
    /* 164 */ "dd-mm-yyyy",
    /* 165 */ "dd-mm-yyyy hh:mm",
    /* 166 */ "_(\"€\"\\ * #,##0_);_(\"€\"\\ * \\(#,##0\\);_(\"€\"\\ * \"-\"_);_(@_)",
    /* 167 */ "_(\"€\"\\ * #,##0.00_);_(\"€\"\\ * \\(#,##0.00\\);_(\"€\"\\ * \"-\"??_);_(@_)",
    /* 168 */ "#\\ ?/?",
    /* 169 */ "#\\ ?\?/?\?",
    /* 170 */ "d\\-mmm\\-yy",
    /* 171 */ "d\\-mmm",
    /* 172 */ "mmm\\-yy",
    /* 173 */ "h:mm\\ AM/PM",
    /* 174 */ "h:mm:ss\\ AM/PM",
    /* 175 */ "m/d/yy\\ h:mm",
    /* 176 */ "#,##0_);\\(#,##0\\)",
    /* 177 */ "#,##0_);[Red]\\(#,##0\\)",
    /* 178 */ "#,##0.00_);\\(#,##0.00\\)",
    /* 179 */ "#,##0.00_);[Red]\\(#,##0.00\\)",
    /* 180 */ "General",
    /* 181 */ "[$-411]m\\.d\\.ge",
    /* 182 */ "[$-411]m\"月\"d\"日\"ggge\"年\"",
    /* 183 */ "m\"月\"d\"日\"yy\"年\"",
    /* 184 */ "yy\"年\"m\"月\"",
    /* 185 */ "m\"月\"\\ d\"日\"\\ yyyy\"年\"",
    /* 186 */ "m/d",
    /* 187 */ "m\"월\"\\ d\"일\"\\ yy\"년\"",
    /* 188 */ "h\"시\"\\ mm\"분\"",
    /* 189 */ "h\"시\"\\ mm\"분\"\\ ss\"초\"",
    /* 190 */ "m\\-d\\-yy",
    /* 191 */ "m/d/yyyy",
    /* 192 */ "h\"时\"mm\"分\"",
    /* 193 */ "h\"时\"mm\"分\"ss\"秒\"",
    /* 194 */ "上午/下午h\"时\"mm\"分\"",
    /* 195 */ "上午/下午h\"时\"mm\"分\"ss\"秒\"",
    /* 196 */ "[$-404]m/d/e",
    /* 197 */ "[$-404]m\"月\"d\"日\"e\"年\"",
    /* 198 */ "t#\\ ?/?",
    /* 199 */ "t#\\ \?\?/\?\?",
    /* 200 */ "ด/ว/ปป",
    /* 201 */ "ว\\-ดดด\\-ปป",
    /* 202 */ "ว\\-ดดด",
    /* 203 */ "ดดด\\-ปป",
    /* 204 */ "ช:นน",
    /* 205 */ "ช:นน:ทท",
    /* 206 */ "ด/ว/ปป\\ ช:นน",
    /* 207 */ "นน:ทท",
    /* 208 */ "[ช]:นน:ทท",
    /* 209 */ "นน:ทท.0",
    /* 210 */ "m/d/bb",
    /* 211 */ "#,##0_);(#,##0)",
    /* 212 */ "#,##0_);[Red](#,##0)",
    /* 213 */ "h:mm am/pm",
    /* 214 */ "h:mm:ss am/pm",
    /* 215 */ "$#,##0_);($#,##0)",
    /* 216 */ "$#,##0_);[Red]($#,##0)",
    /* 217 */ "$#,##0.00_);($#,##0.00)",
    /* 218 */ "$#,##0.00_);[Red]($#,##0.00)",
    /* 219 */ "_(* #,##0_);_(* (#,##0);_(* \"-\"_);_(@_)",
    /* 220 */ "_($* #,##0_);_($* (#,##0);_($* \"-\"_);_(@_)",
    /* 221 */ "_(* #,##0.00_);_(* (#,##0.00);_(* \"-\"??_);_(@_)",
    /* 222 */ "_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)",
    /* 223 */ "\\$#,##0_);(\\$#,##0)",
    /* 224 */ "\\$#,##0_);[Red](\\$#,##0)",
    /* 225 */ "\\$#,##0.00_);(\\$#,##0.00)",
    /* 226 */ "\\$#,##0.00_);[Red](\\$#,##0.00)",
    /* 227 */ "[$-411]m.d.ge",
    /* 228 */ "AMtw/PMtwh\"时\"mm\"分\"",
    /* 229 */ "AMtw/PMtwh\"时\"mm\"分\"ss\"秒\"",
    /* 230 */ "m\"月\" d\"日\" yyyy\"年\"",
    /* 231 */ "m\"월\" d\"일\" yy\"년\"",
    /* 232 */ "m-d-yy",
    /* 233 */ "\"US$\"#,##0_);(\"US$\"#,##0)",
    /* 234 */ "\"US$\"#,##0_);[Red](\"US$\"#,##0)",
    /* 235 */ "\"US$\"#,##0.00_);(\"US$\"#,##0.00)",
    /* 236 */ "\"US$\"#,##0.00_);[Red](\"US$\"#,##0.00)",
    /* 237 */ "t$#,##0_);(t$#,##0)",
    /* 238 */ "t$#,##0_);[Red](t$#,##0)",
    /* 239 */ "t$#,##0.00_);(t$#,##0.00)",
    /* 240 */ "t$#,##0.00_);[Red](t$#,##0.00)",
    /* 241 */ "t# ?\?/??",
    /* 242 */ "ว-ดดด-ปป",
    /* 243 */ "ว-ดดด",
    /* 244 */ "ดดด-ปป",
    /* 245 */ "ด/ว/ปป ช:นน",
    /* 246 */ "h:mm Am/Pm",
    /* 247 */ "h:mm aM/pM",
};

struct Override {
  std::uint8_t id;
  std::uint8_t code;
};

constexpr Override kJaJP[] = {{5, 0},   {6, 1},   {7, 2},   {8, 3},   {14, 4},  {22, 5},  {23, 6},  {24, 7},
                              {25, 8},  {26, 9},  {27, 10}, {28, 11}, {29, 11}, {30, 12}, {31, 13}, {32, 14},
                              {33, 15}, {34, 16}, {35, 17}, {36, 10}, {37, 18}, {38, 19}, {39, 20}, {40, 21},
                              {41, 22}, {42, 23}, {43, 24}, {44, 25}, {47, 26}, {50, 10}, {51, 11}, {52, 16},
                              {53, 17}, {54, 11}, {55, 16}, {56, 17}, {57, 10}, {58, 11}};
constexpr Override kEnUS[] = {{5, 27},  {6, 28},  {7, 29},  {8, 30},  {14, 12}, {37, 211}, {38, 212},
                              {39, 31}, {40, 32}, {41, 33}, {42, 34}, {43, 35}, {44, 36},  {47, 26}};
constexpr Override kDeDE[] = {{5, 37},  {6, 38},  {7, 39},  {8, 40},  {14, 41}, {15, 42}, {16, 43},
                              {17, 44}, {20, 45}, {21, 46}, {22, 47}, {37, 18}, {38, 19}, {39, 20},
                              {40, 21}, {41, 48}, {42, 49}, {43, 50}, {44, 51}, {47, 26}};
constexpr Override kFrFR[] = {{5, 52},  {6, 53},  {7, 54},  {8, 55},  {14, 56},  {15, 57},
                              {16, 58}, {20, 45}, {21, 46}, {22, 59}, {37, 211}, {39, 31},
                              {40, 32}, {41, 60}, {42, 61}, {43, 62}, {44, 63},  {47, 26}};
constexpr Override kZhCN[] = {{5, 64},  {6, 65},  {7, 66},  {8, 67},  {14, 4},  {20, 45}, {21, 46},  {22, 68},
                              {23, 6},  {24, 7},  {25, 8},  {26, 9},  {27, 16}, {28, 17}, {29, 17},  {30, 12},
                              {31, 13}, {32, 69}, {33, 70}, {34, 71}, {35, 72}, {36, 16}, {37, 211}, {39, 31},
                              {40, 32}, {41, 33}, {42, 73}, {43, 35}, {44, 74}, {47, 26}, {50, 16},  {51, 17},
                              {52, 16}, {53, 17}, {54, 17}, {55, 71}, {56, 72}, {57, 16}, {58, 17}};
constexpr Override kKoKR[] = {{5, 75},  {6, 76},  {7, 77},  {8, 78},  {14, 79}, {15, 80}, {16, 81}, {17, 82},
                              {22, 83}, {23, 6},  {24, 7},  {25, 8},  {26, 9},  {27, 84}, {28, 85}, {29, 85},
                              {30, 86}, {31, 87}, {32, 88}, {33, 89}, {34, 4},  {35, 79}, {36, 84}, {37, 211},
                              {39, 31}, {40, 32}, {41, 33}, {42, 90}, {43, 35}, {44, 91}, {47, 26}, {50, 84},
                              {51, 85}, {52, 4},  {53, 79}, {54, 85}, {55, 4},  {56, 79}, {57, 84}, {58, 85}};
constexpr Override kThTH[] = {{5, 92},   {6, 93},   {7, 94},   {8, 95},   {14, 96},  {20, 45},  {21, 46},  {22, 97},
                              {37, 211}, {39, 31},  {40, 32},  {41, 33},  {42, 98},  {43, 35},  {44, 99},  {47, 26},
                              {59, 100}, {60, 101}, {61, 102}, {62, 103}, {63, 104}, {64, 105}, {65, 106}, {66, 107},
                              {67, 108}, {68, 109}, {69, 110}, {70, 111}, {71, 112}, {72, 113}, {73, 114}, {74, 115},
                              {75, 116}, {76, 117}, {77, 118}, {78, 119}, {79, 120}, {80, 121}, {81, 122}};
constexpr Override kEsES[] = {{5, 37},  {6, 38},  {7, 39},  {8, 40},  {14, 96}, {22, 123}, {37, 18}, {38, 19},
                              {39, 20}, {40, 21}, {41, 48}, {42, 49}, {43, 50}, {44, 51},  {47, 26}};
constexpr Override kEsMX[] = {{5, 124}, {6, 125},  {7, 126}, {8, 127},  {14, 128}, {15, 57},
                              {16, 58}, {22, 129}, {37, 18}, {38, 19},  {39, 20},  {40, 21},
                              {41, 48}, {42, 130}, {43, 50}, {44, 131}, {47, 26}};
constexpr Override kPtBR[] = {{5, 132},  {6, 133}, {7, 134},  {8, 135}, {14, 56},  {15, 136}, {16, 137},
                              {17, 138}, {20, 45}, {21, 46},  {22, 59}, {37, 18},  {38, 19},  {39, 20},
                              {40, 21},  {41, 48}, {42, 139}, {43, 50}, {44, 140}, {47, 26}};
constexpr Override kRuRU[] = {{5, 141}, {6, 142}, {7, 143},  {8, 144},  {14, 145}, {15, 146}, {16, 147},
                              {17, 82}, {20, 45}, {21, 46},  {22, 148}, {37, 18},  {38, 19},  {39, 20},
                              {40, 21}, {41, 48}, {42, 149}, {43, 50},  {44, 150}, {47, 26}};
constexpr Override kZhTW[] = {{5, 27},   {6, 28},   {7, 29},   {8, 30},   {14, 4},   {22, 5},   {23, 151}, {24, 152},
                              {25, 153}, {26, 154}, {27, 155}, {28, 156}, {29, 156}, {30, 12},  {31, 13},  {32, 14},
                              {33, 15},  {34, 157}, {35, 158}, {36, 155}, {37, 211}, {39, 31},  {40, 32},  {41, 33},
                              {42, 34},  {43, 35},  {44, 36},  {47, 26},  {50, 155}, {51, 156}, {52, 157}, {53, 158},
                              {54, 156}, {55, 157}, {56, 158}, {57, 155}, {58, 156}};
constexpr Override kItIT[] = {{5, 37},  {6, 38},  {7, 39},   {8, 40},  {14, 128}, {15, 57}, {16, 58},
                              {20, 45}, {21, 46}, {22, 159}, {37, 18}, {38, 19},  {39, 20}, {40, 21},
                              {41, 48}, {42, 49}, {43, 50},  {44, 51}, {47, 26}};
constexpr Override kNlNL[] = {{5, 160}, {6, 161}, {7, 162},  {8, 163},  {14, 164}, {15, 57},
                              {16, 58}, {20, 45}, {21, 46},  {22, 165}, {37, 211}, {39, 31},
                              {40, 32}, {41, 33}, {42, 166}, {43, 35},  {44, 167}, {47, 26}};

struct LocaleTable {
  const Override* entries;
  std::size_t count;
  /// Ids 27-36 and 50-58 render as id 14 or 21.
  bool latin_cjk_ids;
  /// Ids 59-81 render as their Latin counterparts (`kLatinThaiIds`).
  bool latin_thai_ids;
};

// Indexed by `ExcelLocale`.
constexpr LocaleTable kTables[] = {
    {kJaJP, std::size(kJaJP), false, true}, {kEnUS, std::size(kEnUS), true, true},
    {kDeDE, std::size(kDeDE), true, true},  {kFrFR, std::size(kFrFR), true, true},
    {kZhCN, std::size(kZhCN), false, true}, {kKoKR, std::size(kKoKR), false, true},
    {kThTH, std::size(kThTH), true, false}, {kEsES, std::size(kEsES), true, true},
    {kEsMX, std::size(kEsMX), true, true},  {kPtBR, std::size(kPtBR), true, true},
    {kRuRU, std::size(kRuRU), true, true},  {kZhTW, std::size(kZhTW), false, true},
    {kItIT, std::size(kItIT), true, true},  {kNlNL, std::size(kNlNL), true, true},
};
static_assert(std::size(kTables) == static_cast<std::size_t>(ExcelLocale::kNlNL) + 1U, "one table per ExcelLocale");

// Latin counterpart of Thai-digit ids 59-81.
constexpr std::uint8_t kLatinThaiIds[] = {1,  2,  3,  4,  5,  6,  7,  8,  9,  10, 12, 13,
                                          14, 14, 15, 16, 17, 20, 21, 22, 45, 46, 47};

// Chart cache spelling of built-in ids, measured on Mac Excel 365 16.118 in all fourteen UI locales: every
// locale caches the en-US code with literals escaped, its currency ids quoting the locale's own symbol for `$`.
// Only the East Asian date ids (and 23-26) and th-TH's Thai-digit ids are per locale; any other id listed in
// neither list caches its ECMA-376 code. win-* behaviour is an estimate from the Mac measurement (no Windows
// capture).
constexpr Override kCacheShared[] = {{12, 168}, {13, 169}, {14, 12},  {15, 170}, {16, 171}, {17, 172},
                                     {18, 173}, {19, 174}, {22, 175}, {37, 176}, {38, 177}, {39, 178},
                                     {40, 179}, {41, 33},  {43, 35},  {47, 26}};
// Currency ids in their en-US form; `"$"` becomes the locale's symbol.
constexpr Override kCacheCurrency[] = {{5, 27}, {6, 28}, {7, 29}, {8, 30}, {42, 34}, {44, 36}};
constexpr std::uint8_t kGeneralCode = 180;
constexpr Override kCacheJaJP[] = {{23, 6},   {24, 7},   {25, 8},   {26, 9},   {27, 181}, {28, 182},
                                   {29, 182}, {30, 12},  {31, 183}, {32, 14},  {33, 15},  {34, 184},
                                   {35, 17},  {36, 181}, {50, 181}, {51, 182}, {52, 184}, {53, 17},
                                   {54, 182}, {55, 184}, {56, 17},  {57, 181}, {58, 182}};
constexpr Override kCacheKoKR[] = {{23, 6},   {24, 7},   {25, 8},   {26, 9},   {27, 185}, {28, 186},
                                   {29, 186}, {30, 12},  {31, 187}, {32, 188}, {33, 189}, {34, 190},
                                   {35, 191}, {36, 185}, {50, 185}, {51, 186}, {52, 190}, {53, 191},
                                   {54, 186}, {55, 190}, {56, 191}, {57, 185}, {58, 186}};
constexpr Override kCacheZhCN[] = {{23, 6},   {24, 7},   {25, 8},   {26, 9},   {27, 184}, {28, 17},
                                   {29, 17},  {30, 12},  {31, 183}, {32, 192}, {33, 193}, {34, 194},
                                   {35, 195}, {36, 184}, {50, 184}, {51, 17},  {52, 184}, {53, 17},
                                   {54, 17},  {55, 194}, {56, 195}, {57, 184}, {58, 17}};
constexpr Override kCacheZhTW[] = {{23, 151}, {24, 152}, {25, 153}, {26, 154}, {27, 196}, {28, 197},
                                   {29, 197}, {30, 12},  {31, 183}, {32, 14},  {33, 15},  {34, 157},
                                   {35, 158}, {36, 196}, {50, 196}, {51, 197}, {52, 157}, {53, 158},
                                   {54, 197}, {55, 157}, {56, 158}, {57, 196}, {58, 197}};
constexpr Override kCacheThTH[] = {{59, 100}, {60, 101}, {61, 102}, {62, 103}, {63, 104}, {64, 105},
                                   {65, 106}, {66, 107}, {67, 108}, {68, 109}, {69, 198}, {70, 199},
                                   {71, 200}, {72, 201}, {73, 202}, {74, 203}, {75, 204}, {76, 205},
                                   {77, 206}, {78, 207}, {79, 208}, {80, 209}, {81, 210}};

// The cache list of `locale`'s per-locale ids: East Asian date ids or Thai-digit ids.
struct CacheTable {
  const Override* entries;
  std::size_t count;
};

CacheTable cache_table(ExcelLocale locale) noexcept {
  switch (locale) {
    case ExcelLocale::kJaJP:
      return {kCacheJaJP, std::size(kCacheJaJP)};
    case ExcelLocale::kKoKR:
      return {kCacheKoKR, std::size(kCacheKoKR)};
    case ExcelLocale::kZhCN:
      return {kCacheZhCN, std::size(kCacheZhCN)};
    case ExcelLocale::kZhTW:
      return {kCacheZhTW, std::size(kCacheZhTW)};
    case ExcelLocale::kThTH:
      return {kCacheThTH, std::size(kCacheThTH)};
    default:
      return {nullptr, 0U};
  }
}

// The id whose code `id` shows: Thai-digit ids as Latin, East Asian date ids as short date or long time.
std::uint16_t shown_id(std::uint16_t id, bool latin_cjk_ids, bool latin_thai_ids) noexcept {
  if (latin_thai_ids && id >= 59U && id <= 81U) {
    id = kLatinThaiIds[id - 59U];
  }
  if (latin_cjk_ids && ((id >= 27U && id <= 36U) || (id >= 50U && id <= 58U))) {
    id = id >= 32U && id <= 35U ? 21U : 14U;
  }
  return id;
}

std::string_view find_override(const Override* entries, std::size_t count, std::uint16_t id) noexcept {
  for (std::size_t i = 0; i < count; ++i) {
    if (entries[i].id == id) {
      return kCodes[entries[i].code];
    }
  }
  return {};
}

constexpr std::string_view kQuotedDollar = "\"$\"";

// A cache code: `code`, with each `"$"` standing for `"<symbol>"` when `symbol` is set.
struct CachedCode {
  std::string_view code;
  std::string_view symbol;
};

CachedCode cached_code(std::uint16_t id, ExcelProfile profile) noexcept {
  const LocaleTable& table = kTables[static_cast<std::size_t>(profile.locale)];
  id = shown_id(id, table.latin_cjk_ids, table.latin_thai_ids);
  const CacheTable own = cache_table(profile.locale);
  if (const std::string_view code = find_override(own.entries, own.count, id); !code.empty()) {
    return {code, {}};
  }
  if (table.latin_cjk_ids && id >= 23U && id <= 26U) {
    return {kCodes[kGeneralCode], {}};
  }
  if (const std::string_view en = find_override(kCacheCurrency, std::size(kCacheCurrency), id); !en.empty()) {
    return {en, locale_facts(profile).currency.symbol};
  }
  const std::string_view code = find_override(kCacheShared, std::size(kCacheShared), id);
  return {code.empty() ? std::string_view(builtin_num_fmt(id)) : code, {}};
}

bool cached_code_equals(const CachedCode& cached, std::string_view text) noexcept {
  std::size_t at = 0;
  for (std::size_t i = 0; i < cached.code.size();) {
    if (!cached.symbol.empty() && cached.code.compare(i, kQuotedDollar.size(), kQuotedDollar) == 0) {
      if (text.size() < at + cached.symbol.size() + 2U || text[at] != '"' ||
          text.compare(at + 1U, cached.symbol.size(), cached.symbol) != 0 ||
          text[at + 1U + cached.symbol.size()] != '"') {
        return false;
      }
      at += cached.symbol.size() + 2U;
      i += kQuotedDollar.size();
    } else {
      if (at >= text.size() || text[at] != cached.code[i]) {
        return false;
      }
      ++at;
      ++i;
    }
  }
  return at == text.size();
}

// Highest id with a built-in code (th-TH's last Thai-digit id).
constexpr std::uint16_t kLastEntryNumFmtId = 81;

// The record-free built-in ids that read the en-US code in every UI locale (see the entry tables below).
constexpr bool is_en_us_entry_id(std::uint16_t id) noexcept {
  return id <= 22U || (id >= 37U && id <= 49U);
}

// The code Excel's NumberFormat reads for record-free built-in ids, measured on Mac Excel 365 in all fourteen UI
// locales: ids 0-22 and 37-49 read the en-US code everywhere; ja-JP, zh-CN, ko-KR and zh-TW add 23-35, th-TH 59-81.
// Typing one of these codes into a cell selects the lowest id that reads it.
constexpr Override kEntryJaJP[] = {{23, 223}, {24, 224}, {25, 225}, {26, 226}, {27, 227}, {28, 182},
                                   {31, 183}, {32, 14},  {33, 15},  {34, 184}, {35, 17}};
constexpr Override kEntryZhCN[] = {{23, 223}, {24, 224}, {25, 225}, {26, 226}, {27, 184}, {28, 17},
                                   {31, 183}, {32, 192}, {33, 193}, {34, 228}, {35, 229}};
constexpr Override kEntryKoKR[] = {{23, 223}, {24, 224}, {25, 225}, {26, 226}, {27, 230}, {28, 186},
                                   {31, 231}, {32, 88},  {33, 89},  {34, 232}, {35, 191}};
constexpr Override kEntryZhTW[] = {{23, 233}, {24, 234}, {25, 235}, {26, 236}, {27, 196}, {28, 197},
                                   {31, 183}, {32, 14},  {33, 15},  {34, 157}, {35, 158}};
constexpr Override kEntryThTH[] = {{59, 100}, {60, 101}, {61, 102}, {62, 103}, {63, 237}, {64, 238},
                                   {65, 239}, {66, 240}, {67, 108}, {68, 109}, {69, 110}, {70, 241},
                                   {71, 200}, {72, 242}, {73, 243}, {74, 244}, {75, 204}, {76, 205},
                                   {77, 245}, {78, 207}, {79, 208}, {80, 209}, {81, 210}};
// The read-back spelling of the currency and accounting ids; entry takes it beside their en-US code.
constexpr Override kEntrySpelling[] = {{5, 215},  {6, 216},  {7, 217},  {8, 218},
                                       {41, 219}, {42, 220}, {43, 221}, {44, 222}};
// Meridiem case spellings that select the en-US time ids, measured in en-US, es-ES and es-MX only.
constexpr Override kEntryMeridiem[] = {{18, 213}, {18, 246}, {18, 247}, {19, 214}};

CacheTable entry_table(ExcelLocale locale) noexcept {
  switch (locale) {
    case ExcelLocale::kJaJP:
      return {kEntryJaJP, std::size(kEntryJaJP)};
    case ExcelLocale::kZhCN:
      return {kEntryZhCN, std::size(kEntryZhCN)};
    case ExcelLocale::kKoKR:
      return {kEntryKoKR, std::size(kEntryKoKR)};
    case ExcelLocale::kZhTW:
      return {kEntryZhTW, std::size(kEntryZhTW)};
    case ExcelLocale::kThTH:
      return {kEntryThTH, std::size(kEntryThTH)};
    default:
      return {nullptr, 0U};
  }
}

// The CJK ids Excel's NumberFormat reads as a lower id's code (ja-JP, ko-KR, zh-TW); zh-CN reads 52 and 53 as 27 and
// 28 instead.
constexpr std::uint8_t kCjkReadAlias[][2] = {{29, 28}, {30, 14}, {36, 27}, {50, 27}, {51, 28}, {52, 34},
                                             {53, 35}, {54, 28}, {55, 34}, {56, 35}, {57, 27}, {58, 28}};

std::uint16_t cjk_read_id(std::uint16_t id, ExcelLocale locale) noexcept {
  if (locale == ExcelLocale::kZhCN && (id == 52U || id == 53U)) {
    return static_cast<std::uint16_t>(id - 25U);
  }
  for (const auto& alias : kCjkReadAlias) {
    if (alias[0] == id) {
      return alias[1];
    }
  }
  return id;
}

// `code` as entry reads it: a `\` before `-`, `(`, `)`, `.` or a space, outside quoted text and brackets, is
// dropped, as Excel's NumberFormat reads such a code back.
std::string entry_escape_reading(std::string_view code) {
  return drop_code_escapes(code, "-(). ", /*keep_exponent_sign=*/false);
}

// `entry_escape_reading` of every `kCodes` entry, built once.
const std::array<std::string, std::size(kCodes)>& code_entry_readings() {
  static const std::array<std::string, std::size(kCodes)> readings = [] {
    std::array<std::string, std::size(kCodes)> out;
    for (std::size_t i = 0; i < out.size(); ++i) {
      out[i] = entry_escape_reading(kCodes[i]);
    }
    return out;
  }();
  return readings;
}

bool override_matches(const Override* entries, std::size_t count, std::uint16_t id, std::string_view code) {
  for (std::size_t i = 0; i < count; ++i) {
    if (entries[i].id == id && code_entry_readings()[entries[i].code] == code) {
      return true;
    }
  }
  return false;
}

// `entry_escape_reading` of each entry id's en-US code (empty for an id entry does not take from en-US), built once.
const std::array<std::string, kLastEntryNumFmtId + 1U>& en_us_entry_readings() {
  static const std::array<std::string, kLastEntryNumFmtId + 1U> readings = [] {
    std::array<std::string, kLastEntryNumFmtId + 1U> out;
    for (std::uint16_t id = 0; id <= kLastEntryNumFmtId; ++id) {
      if (is_en_us_entry_id(id)) {
        out[id] =
            entry_escape_reading(localized_builtin_num_fmt(id, ExcelProfile{ExcelHost::kWin365, ExcelLocale::kEnUS}));
      }
    }
    return out;
  }();
  return readings;
}

}  // namespace

std::string drop_code_escapes(std::string_view code, std::string_view bare_after, bool keep_exponent_sign) {
  std::string out;
  out.reserve(code.size());
  bool after_exponent_letter = false;
  for (std::size_t i = 0; i < code.size();) {
    const char c = code[i];
    if (c == '"' || c == '[') {
      const std::size_t close = code.find(c == '"' ? '"' : ']', i + 1U);
      const std::size_t end = close == std::string_view::npos ? code.size() : close + 1U;
      out.append(code.substr(i, end - i));
      i = end;
      after_exponent_letter = false;
    } else if ((c == '\\' || c == '_' || c == '*') && i + 1U < code.size()) {
      const char next = code[i + 1U];
      const bool bare = c == '\\' && bare_after.find(next) != std::string_view::npos &&
                        !(keep_exponent_sign && (next == '+' || next == '-') && after_exponent_letter);
      if (!bare) {
        out.push_back(c);
      }
      out.push_back(next);
      i += 2U;
      after_exponent_letter = false;
    } else {
      out.push_back(c);
      after_exponent_letter = c == 'E' || c == 'e';
      ++i;
    }
  }
  return out;
}

std::string_view localized_builtin_num_fmt(std::uint16_t id, ExcelProfile profile) noexcept {
  const LocaleTable& table = kTables[static_cast<std::size_t>(profile.locale)];
  id = shown_id(id, table.latin_cjk_ids, table.latin_thai_ids);
  const std::string_view code = find_override(table.entries, table.count, id);
  return code.empty() ? std::string_view(builtin_num_fmt(id)) : code;
}

std::string cached_builtin_num_fmt(std::uint16_t id, ExcelProfile profile) {
  const CachedCode cached = cached_code(id, profile);
  std::string out;
  for (std::size_t at = 0; at < cached.code.size();) {
    if (!cached.symbol.empty() && cached.code.compare(at, kQuotedDollar.size(), kQuotedDollar) == 0) {
      out += '"';
      out += cached.symbol;
      out += '"';
      at += kQuotedDollar.size();
    } else {
      out += cached.code[at++];
    }
  }
  return out;
}

std::uint16_t shown_builtin_num_fmt_id(std::uint16_t id, ExcelProfile profile) noexcept {
  const LocaleTable& table = kTables[static_cast<std::size_t>(profile.locale)];
  return shown_id(id, table.latin_cjk_ids, table.latin_thai_ids);
}

bool is_builtin_num_fmt_id(std::uint16_t id) noexcept {
  for (std::size_t locale = 0; locale < std::size(kTables); ++locale) {
    const ExcelProfile profile{ExcelHost::kMac365, static_cast<ExcelLocale>(locale)};
    if (!localized_builtin_num_fmt(id, profile).empty()) {
      return true;
    }
  }
  return false;
}

std::optional<std::uint16_t> builtin_num_fmt_id_for_cached_code(std::string_view code, ExcelProfile profile) {
  for (std::uint16_t id = 1; id < kFirstCustomNumFmtId && !code.empty(); ++id) {
    if (cached_code_equals(cached_code(id, profile), code)) {
      return id;
    }
  }
  return std::nullopt;
}

std::optional<std::uint16_t> builtin_num_fmt_id_for_entry(std::string_view code, ExcelProfile profile) {
  const CacheTable own = entry_table(profile.locale);
  const std::string read = entry_escape_reading(code);
  for (std::uint16_t id = 0; id <= kLastEntryNumFmtId; ++id) {
    if ((is_en_us_entry_id(id) && (en_us_entry_readings()[id] == read ||
                                   override_matches(kEntrySpelling, std::size(kEntrySpelling), id, read))) ||
        override_matches(own.entries, own.count, id, read)) {
      return id;
    }
  }
  const bool meridiem_measured = profile.locale == ExcelLocale::kEnUS || profile.locale == ExcelLocale::kEsES ||
                                 profile.locale == ExcelLocale::kEsMX;
  for (const Override& entry : kEntryMeridiem) {
    if (meridiem_measured && kCodes[entry.code] == read) {
      return entry.id;
    }
  }
  return std::nullopt;
}

std::string_view builtin_num_fmt_reading(std::uint16_t id, ExcelProfile profile) noexcept {
  const LocaleTable& table = kTables[static_cast<std::size_t>(profile.locale)];
  id = shown_id(id, table.latin_cjk_ids, table.latin_thai_ids);
  if (!table.latin_cjk_ids) {
    id = cjk_read_id(id, profile.locale);
  }
  const CacheTable own = entry_table(profile.locale);
  if (const std::string_view code = find_override(own.entries, own.count, id); !code.empty()) {
    return code;
  }
  if (table.latin_cjk_ids && id >= 23U && id <= 26U) {
    return kCodes[kGeneralCode];
  }
  if (id > 22U && (id < 37U || id > 49U)) {
    return {};
  }
  if (const std::string_view spelling = find_override(kEntrySpelling, std::size(kEntrySpelling), id);
      !spelling.empty()) {
    return spelling;
  }
  // The en-US codes of the ids left escape none of the characters the reading drops a `\` before.
  return localized_builtin_num_fmt(id, ExcelProfile{profile.host, ExcelLocale::kEnUS});
}

}  // namespace formulon
