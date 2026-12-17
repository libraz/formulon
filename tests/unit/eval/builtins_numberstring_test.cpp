//
// End-to-end tests for NUMBERSTRING: locale gate, argument coercion, and the
// unit / positional readings of the ja-JP, ko-KR, zh-CN and zh-TW locales.

#include <optional>
#include <string>

#include "eval/eval_profile_scope.h"
#include "excel_profile.h"
#include "gtest/gtest.h"
#include "util/test_eval_helpers.h"
#include "value.h"
#include "workbook.h"

namespace formulon {
namespace eval {
namespace {

using formulon::test::EvalSourceIn;

// Evaluation takes its profile from the workbook, so each call binds one in `locale`.
Value NumberstringIn(ExcelLocale locale, const std::string& args) {
  const ExcelProfile profile{ExcelHost::kMac365, locale};
  ScopedEvalProfile scope(profile);
  Workbook wb = Workbook::create();
  wb.set_excel_profile(profile);
  return EvalSourceIn("=NUMBERSTRING(" + args + ")", wb, wb.sheet(0));
}

struct Case {
  ExcelLocale locale;
  const char* args;
  const char* text;
  std::optional<ErrorCode> error;
};

// Korean type 2 results contain CJK compatibility ideographs, written as \u escapes.
const Case kCases[] = {
    // ja_JP
    {ExcelLocale::kJaJP, "1,1", "一", std::nullopt},
    {ExcelLocale::kJaJP, "1,2", "壱", std::nullopt},
    {ExcelLocale::kJaJP, "1,3", "一", std::nullopt},
    {ExcelLocale::kJaJP, "1,0", "", ErrorCode::Num},
    {ExcelLocale::kJaJP, "1,4", "", ErrorCode::Num},
    {ExcelLocale::kJaJP, "1,-1", "", ErrorCode::Num},
    {ExcelLocale::kJaJP, "1,1.9", "一", std::nullopt},
    {ExcelLocale::kJaJP, "1,\"2\"", "壱", std::nullopt},
    {ExcelLocale::kJaJP, "0,1", "〇", std::nullopt},
    {ExcelLocale::kJaJP, "-5,1", "", ErrorCode::Num},
    {ExcelLocale::kJaJP, "1.5,1", "二", std::nullopt},
    {ExcelLocale::kJaJP, "11,1", "十一", std::nullopt},
    {ExcelLocale::kJaJP, "100,1", "百", std::nullopt},
    {ExcelLocale::kJaJP, "101,1", "百一", std::nullopt},
    {ExcelLocale::kJaJP, "10000,1", "一万", std::nullopt},
    {ExcelLocale::kJaJP, "100000000,1", "一億", std::nullopt},
    {ExcelLocale::kJaJP, "12345678901234,1", "十二兆三千四百五十六億七千八百九十万千二百三十四", std::nullopt},
    {ExcelLocale::kJaJP, "1E+15,1", "千兆", std::nullopt},
    {ExcelLocale::kJaJP, "1E+20,1", "一〇〇〇〇〇〇〇〇兆", std::nullopt},
    {ExcelLocale::kJaJP, "0,2", "〇", std::nullopt},
    {ExcelLocale::kJaJP, "11,2", "壱拾壱", std::nullopt},
    {ExcelLocale::kJaJP, "101,2", "壱百壱", std::nullopt},
    {ExcelLocale::kJaJP, "12345678901234,2", "壱拾弐兆参阡四百伍拾六億七阡八百九拾萬壱阡弐百参拾四", std::nullopt},
    {ExcelLocale::kJaJP, "0,3", "〇", std::nullopt},
    {ExcelLocale::kJaJP, "11,3", "一一", std::nullopt},
    {ExcelLocale::kJaJP, "101,3", "一〇一", std::nullopt},
    {ExcelLocale::kJaJP, "12345678901234,3", "一二三四五六七八九〇一二三四", std::nullopt},
    {ExcelLocale::kJaJP, "\"5\",1", "五", std::nullopt},
    {ExcelLocale::kJaJP, "TRUE,1", "一", std::nullopt},
    {ExcelLocale::kJaJP, "A1,1", "〇", std::nullopt},
    {ExcelLocale::kJaJP, "1/0,1", "", ErrorCode::Div0},
    {ExcelLocale::kJaJP, "10,1", "十", std::nullopt},
    {ExcelLocale::kJaJP, "10,2", "壱拾", std::nullopt},
    {ExcelLocale::kJaJP, "10,3", "一〇", std::nullopt},
    {ExcelLocale::kJaJP, "20,1", "二十", std::nullopt},
    {ExcelLocale::kJaJP, "20,2", "弐拾", std::nullopt},
    {ExcelLocale::kJaJP, "20,3", "二〇", std::nullopt},
    {ExcelLocale::kJaJP, "110,1", "百十", std::nullopt},
    {ExcelLocale::kJaJP, "110,2", "壱百壱拾", std::nullopt},
    {ExcelLocale::kJaJP, "110,3", "一一〇", std::nullopt},
    {ExcelLocale::kJaJP, "1000,1", "千", std::nullopt},
    {ExcelLocale::kJaJP, "1000,2", "壱阡", std::nullopt},
    {ExcelLocale::kJaJP, "1000,3", "一〇〇〇", std::nullopt},
    {ExcelLocale::kJaJP, "1010,1", "千十", std::nullopt},
    {ExcelLocale::kJaJP, "1010,2", "壱阡壱拾", std::nullopt},
    {ExcelLocale::kJaJP, "1010,3", "一〇一〇", std::nullopt},
    {ExcelLocale::kJaJP, "1100,1", "千百", std::nullopt},
    {ExcelLocale::kJaJP, "1100,2", "壱阡壱百", std::nullopt},
    {ExcelLocale::kJaJP, "1100,3", "一一〇〇", std::nullopt},
    {ExcelLocale::kJaJP, "20000,1", "二万", std::nullopt},
    {ExcelLocale::kJaJP, "20000,2", "弐萬", std::nullopt},
    {ExcelLocale::kJaJP, "20000,3", "二〇〇〇〇", std::nullopt},
    {ExcelLocale::kJaJP, "100010000,1", "一億一万", std::nullopt},
    {ExcelLocale::kJaJP, "100010000,2", "壱億壱萬", std::nullopt},
    {ExcelLocale::kJaJP, "100010000,3", "一〇〇〇一〇〇〇〇", std::nullopt},
    {ExcelLocale::kJaJP, "1000000000000,1", "一兆", std::nullopt},
    {ExcelLocale::kJaJP, "1000000000000,2", "壱兆", std::nullopt},
    {ExcelLocale::kJaJP, "1000000000000,3", "一〇〇〇〇〇〇〇〇〇〇〇〇", std::nullopt},
    {ExcelLocale::kJaJP, "10000000000000000,1", "一〇〇〇〇兆", std::nullopt},
    {ExcelLocale::kJaJP, "10000000000000000,2", "壱〇〇〇〇兆", std::nullopt},
    {ExcelLocale::kJaJP, "10000000000000000,3", "一〇〇〇〇〇〇〇〇〇〇〇〇〇〇〇〇", std::nullopt},
    {ExcelLocale::kJaJP, "2.5,1", "三", std::nullopt},
    {ExcelLocale::kJaJP, "1.4,1", "一", std::nullopt},
    {ExcelLocale::kJaJP, "0.5,3", "一", std::nullopt},
    {ExcelLocale::kJaJP, "2.5,2", "参", std::nullopt},
    // ko_KR
    {ExcelLocale::kKoKR, "1,1", "일", std::nullopt},
    {ExcelLocale::kKoKR, "1,2", "壹", std::nullopt},
    {ExcelLocale::kKoKR, "1,3", "일", std::nullopt},
    {ExcelLocale::kKoKR, "1,0", "", ErrorCode::Num},
    {ExcelLocale::kKoKR, "1,4", "", ErrorCode::Num},
    {ExcelLocale::kKoKR, "1,-1", "", ErrorCode::Num},
    {ExcelLocale::kKoKR, "1,1.9", "일", std::nullopt},
    {ExcelLocale::kKoKR, "1,\"2\"", "壹", std::nullopt},
    {ExcelLocale::kKoKR, "0,1", "영", std::nullopt},
    {ExcelLocale::kKoKR, "-5,1", "", ErrorCode::Num},
    {ExcelLocale::kKoKR, "1.5,1", "이", std::nullopt},
    {ExcelLocale::kKoKR, "11,1", "일십일", std::nullopt},
    {ExcelLocale::kKoKR, "100,1", "일백", std::nullopt},
    {ExcelLocale::kKoKR, "101,1", "일백일", std::nullopt},
    {ExcelLocale::kKoKR, "10000,1", "일만", std::nullopt},
    {ExcelLocale::kKoKR, "100000000,1", "일억", std::nullopt},
    {ExcelLocale::kKoKR, "12345678901234,1", "일십이조삼천사백오십육억칠천팔백구십만일천이백삼십사", std::nullopt},
    {ExcelLocale::kKoKR, "1E+15,1", "일천조", std::nullopt},
    {ExcelLocale::kKoKR, "1E+20,1", "일영영영영영영영영조", std::nullopt},
    {ExcelLocale::kKoKR, "0,2", "\uF9B2", std::nullopt},
    {ExcelLocale::kKoKR, "11,2", "壹\uF973壹", std::nullopt},
    {ExcelLocale::kKoKR, "101,2", "壹百壹", std::nullopt},
    {ExcelLocale::kKoKR, "12345678901234,2",
     "壹\uF973貳兆\uF96B阡四百伍\uF973\uF9D1億七阡八百九\uF973萬壹阡貳百\uF96B\uF973四", std::nullopt},
    {ExcelLocale::kKoKR, "0,3", "영", std::nullopt},
    {ExcelLocale::kKoKR, "11,3", "일일", std::nullopt},
    {ExcelLocale::kKoKR, "101,3", "일영일", std::nullopt},
    {ExcelLocale::kKoKR, "12345678901234,3", "일이삼사오육칠팔구영일이삼사", std::nullopt},
    {ExcelLocale::kKoKR, "\"5\",1", "오", std::nullopt},
    {ExcelLocale::kKoKR, "TRUE,1", "일", std::nullopt},
    {ExcelLocale::kKoKR, "A1,1", "영", std::nullopt},
    {ExcelLocale::kKoKR, "1/0,1", "", ErrorCode::Div0},
    {ExcelLocale::kKoKR, "10,1", "일십", std::nullopt},
    {ExcelLocale::kKoKR, "10,2", "壹\uF973", std::nullopt},
    {ExcelLocale::kKoKR, "10,3", "일영", std::nullopt},
    {ExcelLocale::kKoKR, "20,1", "이십", std::nullopt},
    {ExcelLocale::kKoKR, "20,2", "貳\uF973", std::nullopt},
    {ExcelLocale::kKoKR, "20,3", "이영", std::nullopt},
    {ExcelLocale::kKoKR, "110,1", "일백일십", std::nullopt},
    {ExcelLocale::kKoKR, "110,2", "壹百壹\uF973", std::nullopt},
    {ExcelLocale::kKoKR, "110,3", "일일영", std::nullopt},
    {ExcelLocale::kKoKR, "1000,1", "일천", std::nullopt},
    {ExcelLocale::kKoKR, "1000,2", "壹阡", std::nullopt},
    {ExcelLocale::kKoKR, "1000,3", "일영영영", std::nullopt},
    {ExcelLocale::kKoKR, "1010,1", "일천일십", std::nullopt},
    {ExcelLocale::kKoKR, "1010,2", "壹阡壹\uF973", std::nullopt},
    {ExcelLocale::kKoKR, "1010,3", "일영일영", std::nullopt},
    {ExcelLocale::kKoKR, "1100,1", "일천일백", std::nullopt},
    {ExcelLocale::kKoKR, "1100,2", "壹阡壹百", std::nullopt},
    {ExcelLocale::kKoKR, "1100,3", "일일영영", std::nullopt},
    {ExcelLocale::kKoKR, "20000,1", "이만", std::nullopt},
    {ExcelLocale::kKoKR, "20000,2", "貳萬", std::nullopt},
    {ExcelLocale::kKoKR, "20000,3", "이영영영영", std::nullopt},
    {ExcelLocale::kKoKR, "100010000,1", "일억일만", std::nullopt},
    {ExcelLocale::kKoKR, "100010000,2", "壹億壹萬", std::nullopt},
    {ExcelLocale::kKoKR, "100010000,3", "일영영영일영영영영", std::nullopt},
    {ExcelLocale::kKoKR, "1000000000000,1", "일조", std::nullopt},
    {ExcelLocale::kKoKR, "1000000000000,2", "壹兆", std::nullopt},
    {ExcelLocale::kKoKR, "1000000000000,3", "일영영영영영영영영영영영영", std::nullopt},
    {ExcelLocale::kKoKR, "10000000000000000,1", "일영영영영조", std::nullopt},
    {ExcelLocale::kKoKR, "10000000000000000,2", "壹\uF9B2\uF9B2\uF9B2\uF9B2兆", std::nullopt},
    {ExcelLocale::kKoKR, "10000000000000000,3", "일영영영영영영영영영영영영영영영영", std::nullopt},
    {ExcelLocale::kKoKR, "2.5,1", "삼", std::nullopt},
    {ExcelLocale::kKoKR, "1.4,1", "일", std::nullopt},
    {ExcelLocale::kKoKR, "0.5,3", "일", std::nullopt},
    {ExcelLocale::kKoKR, "2.5,2", "\uF96B", std::nullopt},
    // zh_CN
    {ExcelLocale::kZhCN, "1,1", "一", std::nullopt},
    {ExcelLocale::kZhCN, "1,2", "壹", std::nullopt},
    {ExcelLocale::kZhCN, "1,3", "一", std::nullopt},
    {ExcelLocale::kZhCN, "1,0", "", ErrorCode::Num},
    {ExcelLocale::kZhCN, "1,4", "", ErrorCode::Num},
    {ExcelLocale::kZhCN, "1,-1", "", ErrorCode::Num},
    {ExcelLocale::kZhCN, "1,1.9", "一", std::nullopt},
    {ExcelLocale::kZhCN, "1,\"2\"", "壹", std::nullopt},
    {ExcelLocale::kZhCN, "0,1", "○", std::nullopt},
    {ExcelLocale::kZhCN, "-5,1", "", ErrorCode::Num},
    {ExcelLocale::kZhCN, "1.5,1", "二", std::nullopt},
    {ExcelLocale::kZhCN, "11,1", "一十一", std::nullopt},
    {ExcelLocale::kZhCN, "100,1", "一百", std::nullopt},
    {ExcelLocale::kZhCN, "101,1", "一百○一", std::nullopt},
    {ExcelLocale::kZhCN, "10000,1", "一万", std::nullopt},
    {ExcelLocale::kZhCN, "100000000,1", "一亿", std::nullopt},
    {ExcelLocale::kZhCN, "12345678901234,1", "一十二兆三千四百五十六亿七千八百九十万一千二百三十四", std::nullopt},
    {ExcelLocale::kZhCN, "1E+15,1", "一千兆", std::nullopt},
    {ExcelLocale::kZhCN, "1E+20,1", "一○○○○○○○○兆", std::nullopt},
    {ExcelLocale::kZhCN, "0,2", "零", std::nullopt},
    {ExcelLocale::kZhCN, "11,2", "壹拾壹", std::nullopt},
    {ExcelLocale::kZhCN, "101,2", "壹佰零壹", std::nullopt},
    {ExcelLocale::kZhCN, "12345678901234,2", "壹拾贰兆叁仟肆佰伍拾陆亿柒仟捌佰玖拾万壹仟贰佰叁拾肆", std::nullopt},
    {ExcelLocale::kZhCN, "0,3", "○", std::nullopt},
    {ExcelLocale::kZhCN, "11,3", "一一", std::nullopt},
    {ExcelLocale::kZhCN, "101,3", "一○一", std::nullopt},
    {ExcelLocale::kZhCN, "12345678901234,3", "一二三四五六七八九○一二三四", std::nullopt},
    {ExcelLocale::kZhCN, "\"5\",1", "五", std::nullopt},
    {ExcelLocale::kZhCN, "TRUE,1", "一", std::nullopt},
    {ExcelLocale::kZhCN, "A1,1", "○", std::nullopt},
    {ExcelLocale::kZhCN, "1/0,1", "", ErrorCode::Div0},
    {ExcelLocale::kZhCN, "10,1", "一十", std::nullopt},
    {ExcelLocale::kZhCN, "10,2", "壹拾", std::nullopt},
    {ExcelLocale::kZhCN, "10,3", "一○", std::nullopt},
    {ExcelLocale::kZhCN, "20,1", "二十", std::nullopt},
    {ExcelLocale::kZhCN, "20,2", "贰拾", std::nullopt},
    {ExcelLocale::kZhCN, "20,3", "二○", std::nullopt},
    {ExcelLocale::kZhCN, "110,1", "一百一十", std::nullopt},
    {ExcelLocale::kZhCN, "110,2", "壹佰壹拾", std::nullopt},
    {ExcelLocale::kZhCN, "110,3", "一一○", std::nullopt},
    {ExcelLocale::kZhCN, "1000,1", "一千", std::nullopt},
    {ExcelLocale::kZhCN, "1000,2", "壹仟", std::nullopt},
    {ExcelLocale::kZhCN, "1000,3", "一○○○", std::nullopt},
    {ExcelLocale::kZhCN, "1010,1", "一千○一十", std::nullopt},
    {ExcelLocale::kZhCN, "1010,2", "壹仟零壹拾", std::nullopt},
    {ExcelLocale::kZhCN, "1010,3", "一○一○", std::nullopt},
    {ExcelLocale::kZhCN, "1100,1", "一千一百", std::nullopt},
    {ExcelLocale::kZhCN, "1100,2", "壹仟壹佰", std::nullopt},
    {ExcelLocale::kZhCN, "1100,3", "一一○○", std::nullopt},
    {ExcelLocale::kZhCN, "20000,1", "二万", std::nullopt},
    {ExcelLocale::kZhCN, "20000,2", "贰万", std::nullopt},
    {ExcelLocale::kZhCN, "20000,3", "二○○○○", std::nullopt},
    {ExcelLocale::kZhCN, "100010000,1", "一亿○一万", std::nullopt},
    {ExcelLocale::kZhCN, "100010000,2", "壹亿零壹万", std::nullopt},
    {ExcelLocale::kZhCN, "100010000,3", "一○○○一○○○○", std::nullopt},
    {ExcelLocale::kZhCN, "1000000000000,1", "一兆", std::nullopt},
    {ExcelLocale::kZhCN, "1000000000000,2", "壹兆", std::nullopt},
    {ExcelLocale::kZhCN, "1000000000000,3", "一○○○○○○○○○○○○", std::nullopt},
    {ExcelLocale::kZhCN, "10000000000000000,1", "一○○○○兆", std::nullopt},
    {ExcelLocale::kZhCN, "10000000000000000,2", "壹零零零零兆", std::nullopt},
    {ExcelLocale::kZhCN, "10000000000000000,3", "一○○○○○○○○○○○○○○○○", std::nullopt},
    {ExcelLocale::kZhCN, "2.5,1", "三", std::nullopt},
    {ExcelLocale::kZhCN, "1.4,1", "一", std::nullopt},
    {ExcelLocale::kZhCN, "0.5,3", "一", std::nullopt},
    {ExcelLocale::kZhCN, "2.5,2", "叁", std::nullopt},
    // zh_TW
    {ExcelLocale::kZhTW, "1,1", "一", std::nullopt},
    {ExcelLocale::kZhTW, "1,2", "壹", std::nullopt},
    {ExcelLocale::kZhTW, "1,3", "一", std::nullopt},
    {ExcelLocale::kZhTW, "1,0", "", ErrorCode::Num},
    {ExcelLocale::kZhTW, "1,4", "", ErrorCode::Num},
    {ExcelLocale::kZhTW, "1,-1", "", ErrorCode::Num},
    {ExcelLocale::kZhTW, "1,1.9", "一", std::nullopt},
    {ExcelLocale::kZhTW, "1,\"2\"", "壹", std::nullopt},
    {ExcelLocale::kZhTW, "0,1", "○", std::nullopt},
    {ExcelLocale::kZhTW, "-5,1", "", ErrorCode::Num},
    {ExcelLocale::kZhTW, "1.5,1", "二", std::nullopt},
    {ExcelLocale::kZhTW, "11,1", "一十一", std::nullopt},
    {ExcelLocale::kZhTW, "100,1", "一百", std::nullopt},
    {ExcelLocale::kZhTW, "101,1", "一百○一", std::nullopt},
    {ExcelLocale::kZhTW, "10000,1", "一萬", std::nullopt},
    {ExcelLocale::kZhTW, "100000000,1", "一億", std::nullopt},
    {ExcelLocale::kZhTW, "12345678901234,1", "一十二兆三千四百五十六億七千八百九十萬一千二百三十四", std::nullopt},
    {ExcelLocale::kZhTW, "1E+15,1", "一千兆", std::nullopt},
    {ExcelLocale::kZhTW, "1E+20,1", "一○○○○○○○○兆", std::nullopt},
    {ExcelLocale::kZhTW, "0,2", "零", std::nullopt},
    {ExcelLocale::kZhTW, "11,2", "壹拾壹", std::nullopt},
    {ExcelLocale::kZhTW, "101,2", "壹佰零壹", std::nullopt},
    {ExcelLocale::kZhTW, "12345678901234,2", "壹拾貳兆參仟肆佰伍拾陸億柒仟捌佰玖拾萬壹仟貳佰參拾肆", std::nullopt},
    {ExcelLocale::kZhTW, "0,3", "○", std::nullopt},
    {ExcelLocale::kZhTW, "11,3", "一一", std::nullopt},
    {ExcelLocale::kZhTW, "101,3", "一○一", std::nullopt},
    {ExcelLocale::kZhTW, "12345678901234,3", "一二三四五六七八九○一二三四", std::nullopt},
    {ExcelLocale::kZhTW, "\"5\",1", "五", std::nullopt},
    {ExcelLocale::kZhTW, "TRUE,1", "一", std::nullopt},
    {ExcelLocale::kZhTW, "A1,1", "○", std::nullopt},
    {ExcelLocale::kZhTW, "1/0,1", "", ErrorCode::Div0},
    {ExcelLocale::kZhTW, "10,1", "一十", std::nullopt},
    {ExcelLocale::kZhTW, "10,2", "壹拾", std::nullopt},
    {ExcelLocale::kZhTW, "10,3", "一○", std::nullopt},
    {ExcelLocale::kZhTW, "20,1", "二十", std::nullopt},
    {ExcelLocale::kZhTW, "20,2", "貳拾", std::nullopt},
    {ExcelLocale::kZhTW, "20,3", "二○", std::nullopt},
    {ExcelLocale::kZhTW, "110,1", "一百一十", std::nullopt},
    {ExcelLocale::kZhTW, "110,2", "壹佰壹拾", std::nullopt},
    {ExcelLocale::kZhTW, "110,3", "一一○", std::nullopt},
    {ExcelLocale::kZhTW, "1000,1", "一千", std::nullopt},
    {ExcelLocale::kZhTW, "1000,2", "壹仟", std::nullopt},
    {ExcelLocale::kZhTW, "1000,3", "一○○○", std::nullopt},
    {ExcelLocale::kZhTW, "1010,1", "一千○一十", std::nullopt},
    {ExcelLocale::kZhTW, "1010,2", "壹仟零壹拾", std::nullopt},
    {ExcelLocale::kZhTW, "1010,3", "一○一○", std::nullopt},
    {ExcelLocale::kZhTW, "1100,1", "一千一百", std::nullopt},
    {ExcelLocale::kZhTW, "1100,2", "壹仟壹佰", std::nullopt},
    {ExcelLocale::kZhTW, "1100,3", "一一○○", std::nullopt},
    {ExcelLocale::kZhTW, "20000,1", "二萬", std::nullopt},
    {ExcelLocale::kZhTW, "20000,2", "貳萬", std::nullopt},
    {ExcelLocale::kZhTW, "20000,3", "二○○○○", std::nullopt},
    {ExcelLocale::kZhTW, "100010000,1", "一億○一萬", std::nullopt},
    {ExcelLocale::kZhTW, "100010000,2", "壹億零壹萬", std::nullopt},
    {ExcelLocale::kZhTW, "100010000,3", "一○○○一○○○○", std::nullopt},
    {ExcelLocale::kZhTW, "1000000000000,1", "一兆", std::nullopt},
    {ExcelLocale::kZhTW, "1000000000000,2", "壹兆", std::nullopt},
    {ExcelLocale::kZhTW, "1000000000000,3", "一○○○○○○○○○○○○", std::nullopt},
    {ExcelLocale::kZhTW, "10000000000000000,1", "一○○○○兆", std::nullopt},
    {ExcelLocale::kZhTW, "10000000000000000,2", "壹零零零零兆", std::nullopt},
    {ExcelLocale::kZhTW, "10000000000000000,3", "一○○○○○○○○○○○○○○○○", std::nullopt},
    {ExcelLocale::kZhTW, "2.5,1", "三", std::nullopt},
    {ExcelLocale::kZhTW, "1.4,1", "一", std::nullopt},
    {ExcelLocale::kZhTW, "0.5,3", "一", std::nullopt},
    {ExcelLocale::kZhTW, "2.5,2", "參", std::nullopt},
};

TEST(Numberstring, MeasuredCases) {
  for (const Case& c : kCases) {
    const Value v = NumberstringIn(c.locale, c.args);
    if (c.error) {
      ASSERT_TRUE(v.is_error()) << c.args;
      EXPECT_EQ(v.as_error(), *c.error) << c.args;
    } else {
      ASSERT_TRUE(v.is_text()) << c.args;
      EXPECT_EQ(std::string(v.as_text()), c.text) << c.args;
    }
  }
}

TEST(Numberstring, OtherLocalesAreNA) {
  for (ExcelLocale locale : {ExcelLocale::kEnUS, ExcelLocale::kDeDE, ExcelLocale::kThTH}) {
    for (const char* args : {"1,1", "0,3", "-5,1", "1,9"}) {
      const Value v = NumberstringIn(locale, args);
      ASSERT_TRUE(v.is_error()) << args;
      EXPECT_EQ(v.as_error(), ErrorCode::NA) << args;
    }
  }
}

TEST(Numberstring, ErrorArgumentPropagatesBeforeLocaleGate) {
  for (ExcelLocale locale : {ExcelLocale::kEnUS, ExcelLocale::kJaJP}) {
    for (const char* args : {"1/0,1", "1,1/0"}) {
      const Value v = NumberstringIn(locale, args);
      ASSERT_TRUE(v.is_error()) << args;
      EXPECT_EQ(v.as_error(), ErrorCode::Div0) << args;
    }
  }
}

}  // namespace
}  // namespace eval
}  // namespace formulon
