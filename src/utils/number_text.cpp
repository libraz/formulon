//
// Implementation of the printf-free number formatters. See `number_text.h`.
//
// Digits come from double-conversion, which rounds exact decimal ties up
// where printf rounds them to even. An exact tie is detected with integer
// arithmetic on the binary significand and resolved here; every other value
// is correctly rounded by the library already.

#include "utils/number_text.h"

#include <cassert>
#include <cmath>
#include <cstdarg>
#include <cstddef>
#include <cstdint>
#include <cstdlib>
#include <cstring>
#include <limits>
#include <string>
#include <string_view>

#include "double-conversion/double-conversion.h"

namespace formulon {
namespace {

using double_conversion::DoubleToStringConverter;

// A double has at most 767 significant digits and 1074 fractional places;
// requests beyond these only add zeros, which the layout pads itself.
// @limit: internal
constexpr int kMaxSignificant = 800;
// @limit: internal
constexpr int kMaxFraction = 1100;
// 309 integer digits + kMaxFraction places + one tie digit + NUL.
constexpr int kDigitBufferSize = 1500;

/// Bounded writer with snprintf's truncate-and-count behaviour.
class Out {
 public:
  Out(char* buf, std::size_t cap) : buf_(buf), cap_(cap) {}

  void put(char c) {
    if (n_ + 1 < cap_) {
      buf_[n_] = c;
    }
    ++n_;
  }

  void put_n(char c, int count) {
    for (int i = 0; i < count; ++i) {
      put(c);
    }
  }

  int finish() {
    if (cap_ > 0) {
      buf_[n_ < cap_ ? n_ : cap_ - 1] = '\0';
    }
    return static_cast<int>(n_);
  }

 private:
  char* buf_;
  std::size_t cap_;
  std::size_t n_ = 0;
};

/// Decimal digits of a value: 0.D1D2... x 10^point. Digits past `len` are zero.
struct Digits {
  char d[kDigitBufferSize];
  int len = 0;
  int point = 0;

  char at(int idx) const { return (idx >= 0 && idx < len) ? d[idx] : '0'; }
};

/// Splits |v| into m * 2^e (m a 53-bit integer) and returns its trailing zero
/// bit count and odd part.
void decompose(double v, int* z, std::uint64_t* odd, int* e) {
  std::uint64_t bits;
  std::memcpy(&bits, &v, sizeof(bits));
  const int biased = static_cast<int>((bits >> 52) & 0x7FFU);
  std::uint64_t m = bits & ((std::uint64_t{1} << 52) - 1U);
  if (biased == 0) {
    *e = -1074;
  } else {
    m |= std::uint64_t{1} << 52;
    *e = biased - 1075;
  }
  int tz = 0;
  while ((m & 1U) == 0U) {
    m >>= 1U;
    ++tz;
  }
  *z = tz;
  *odd = m;
}

/// True iff |v| is exactly halfway between two multiples of 10^-t, i.e.
/// 2 * |v| * 10^t is an odd integer. `v` must be finite and nonzero.
bool is_tie_at(double v, int t) {
  int z;
  int e;
  std::uint64_t odd;
  decompose(v, &z, &odd, &e);
  if (t >= 0) {
    return z + e + t + 1 == 0;
  }
  const int s = -t;
  if (z + e - s + 1 != 0 || s > 22) {
    return false;
  }
  std::uint64_t p5 = 1;
  for (int i = 0; i < s; ++i) {
    p5 *= 5U;
  }
  return odd % p5 == 0U;
}

/// Rounds up in place by one unit in the last of the first `keep` digits.
void increment(Digits* g, int keep) {
  int i = keep - 1;
  while (i >= 0 && g->d[i] == '9') {
    --i;
  }
  if (i < 0) {
    g->d[0] = '1';
    g->len = 1;
    ++g->point;
    return;
  }
  ++g->d[i];
  g->len = i + 1;
}

/// Drops digits past `keep`, rounding half to even when the dropped part is
/// exactly one half (the caller has established that it is).
void round_tie_even(Digits* g, int keep) {
  g->len = keep;
  if (keep > 0 && ((g->d[keep - 1] - '0') & 1) != 0) {
    increment(g, keep);
  }
}

/// PRECISION digits of an integer-valued |v| below 2^53 whose significant digits fit `requested`: exact, so
/// nothing rounds. The library's fast path cannot finish such a value and falls to its bignum path. Like the
/// library, the digits are padded with zeros to `requested`. False, leaving `g` untouched, for any other value.
bool exact_integer_precision(double v, int requested, Digits* g) {
  const double a = std::fabs(v);
  if (!(a >= 1.0 && a < 9007199254740992.0) || a != std::floor(a) || requested < 1 || requested >= kDigitBufferSize) {
    return false;
  }
  auto n = static_cast<std::uint64_t>(a);
  int zeros = 0;
  for (; n % 10U == 0U; n /= 10U) {
    ++zeros;
  }
  int len = 0;
  for (std::uint64_t rest = n; rest != 0U; rest /= 10U) {
    ++len;
  }
  if (len > requested) {
    return false;
  }
  g->len = requested;
  g->point = len + zeros;
  g->d[requested] = '\0';
  for (int i = len; i < requested; ++i) {
    g->d[i] = '0';
  }
  for (int i = len - 1; i >= 0; --i, n /= 10U) {
    g->d[i] = static_cast<char>('0' + n % 10U);
  }
  return true;
}

#ifndef NDEBUG
/// True when the library's PRECISION conversion of `v` gives `g`'s digits, length and point.
bool matches_library_precision(double v, int requested, const Digits& g) {
  Digits ref;
  bool sign;
  DoubleToStringConverter::DoubleToAscii(v, DoubleToStringConverter::PRECISION, requested, ref.d, kDigitBufferSize,
                                         &sign, &ref.len, &ref.point);
  return ref.len == g.len && ref.point == g.point && std::memcmp(ref.d, g.d, static_cast<std::size_t>(g.len) + 1U) == 0;
}
#endif

void to_ascii(double v, DoubleToStringConverter::DtoaMode mode, int requested, Digits* g) {
  if (mode == DoubleToStringConverter::PRECISION && exact_integer_precision(v, requested, g)) {
    assert(matches_library_precision(v, requested, *g));
    return;
  }
  bool sign;
  DoubleToStringConverter::DoubleToAscii(v, mode, requested, g->d, kDigitBufferSize, &sign, &g->len, &g->point);
}

/// Digits of |v| rounded to `frac` places after the point (printf `%f`).
void fixed_digits(double v, int frac, Digits* g) {
  if (v == 0.0) {
    g->len = 0;
    g->point = 0;
    return;
  }
  if (frac > kMaxFraction) {
    frac = kMaxFraction;
  }
  if (is_tie_at(v, frac)) {
    // The exact expansion ends in '5' one place further: generate it whole.
    to_ascii(v, DoubleToStringConverter::FIXED, frac + 1, g);
    round_tie_even(g, g->len - 1);
    return;
  }
  to_ascii(v, DoubleToStringConverter::FIXED, frac, g);
}

/// Digits of |v| rounded to `n` significant digits (printf `%e` / `%g`).
void precision_digits(double v, int n, Digits* g, bool tie_toward_zero = false) {
  if (v == 0.0) {
    g->d[0] = '0';
    g->len = 1;
    g->point = 1;
    return;
  }
  if (n > kMaxSignificant) {
    n = kMaxSignificant;
  }
  // One extra digit settles the rounding unless that digit is a '5'.
  to_ascii(v, DoubleToStringConverter::PRECISION, n + 1, g);
  if (g->len <= n) {
    return;
  }
  if (g->d[n] != '5') {
    if (g->d[n] > '5') {
      increment(g, n);
    } else {
      g->len = n;
    }
    return;
  }
  if (is_tie_at(v, n - g->point)) {
    if (tie_toward_zero) {
      g->len = n;
    } else {
      round_tie_even(g, n);
    }
    return;
  }
  to_ascii(v, DoubleToStringConverter::PRECISION, n, g);
}

void put_special(Out* out, double v) {
  if (std::signbit(v)) {
    out->put('-');
  }
  const char* text = std::isnan(v) ? "nan" : "inf";
  while (*text != '\0') {
    out->put(*text++);
  }
}

/// Writes the digits as a fixed-point number with exactly `frac` places.
void put_fixed(Out* out, const Digits& g, int frac) {
  if (g.point > 0) {
    for (int i = 0; i < g.point; ++i) {
      out->put(g.at(i));
    }
  } else {
    out->put('0');
  }
  if (frac > 0) {
    out->put('.');
    for (int j = 0; j < frac; ++j) {
      out->put(g.at(g.point + j));
    }
  }
}

/// Writes `D.DDD` + `e+XX` using the first `frac + 1` digits.
void put_exponential(Out* out, const Digits& g, int frac) {
  out->put(g.at(0));
  if (frac > 0) {
    out->put('.');
    for (int j = 1; j <= frac; ++j) {
      out->put(g.at(j));
    }
  }
  const int exp = g.point - 1;
  const int mag = exp < 0 ? -exp : exp;
  out->put('e');
  out->put(exp < 0 ? '-' : '+');
  if (mag < 10) {
    out->put('0');
  }
  char tmp[8];
  int n = 0;
  for (int m = mag; m > 0; m /= 10) {
    tmp[n++] = static_cast<char>('0' + m % 10);
  }
  while (n > 0) {
    out->put(tmp[--n]);
  }
  if (mag == 0) {
    out->put('0');
  }
}

/// Writes `-` for a negative `v` and returns true; for a non-finite `v` writes
/// its `inf` / `nan` spelling and returns false.
bool put_sign_or_special(Out* out, double v) {
  if (!std::isfinite(v)) {
    put_special(out, v);
    return false;
  }
  if (std::signbit(v)) {
    out->put('-');
  }
  return true;
}

int format_unsigned_base(char* buf, std::size_t cap, unsigned long long v, int min_width, bool negative, unsigned base,
                         bool upper) {
  char tmp[24];
  int n = 0;
  do {
    const unsigned digit = static_cast<unsigned>(v % base);
    tmp[n++] = static_cast<char>(digit < 10U ? '0' + digit : (upper ? 'A' : 'a') + (digit - 10U));
    v /= base;
  } while (v != 0U);
  Out out(buf, cap);
  if (negative) {
    out.put('-');
  }
  const int used = n + (negative ? 1 : 0);
  if (min_width > used) {
    out.put_n('0', min_width - used);
  }
  while (n > 0) {
    out.put(tmp[--n]);
  }
  return out.finish();
}

int exponential(char* buf, std::size_t cap, double v, int frac_digits, bool tie_toward_zero) {
  Out out(buf, cap);
  if (!put_sign_or_special(&out, v)) {
    return out.finish();
  }
  if (frac_digits < 0) {
    frac_digits = 0;
  }
  Digits g;
  precision_digits(std::fabs(v), frac_digits + 1, &g, tie_toward_zero);
  put_exponential(&out, g, frac_digits);
  return out.finish();
}

}  // namespace

int format_fixed(char* buf, std::size_t cap, double v, int frac_digits) {
  Out out(buf, cap);
  if (!put_sign_or_special(&out, v)) {
    return out.finish();
  }
  if (frac_digits < 0) {
    frac_digits = 0;
  }
  Digits g;
  fixed_digits(std::fabs(v), frac_digits, &g);
  put_fixed(&out, g, frac_digits);
  return out.finish();
}

std::string fixed_string(double v, int frac_digits) {
  std::string out;
  out.resize(static_cast<std::size_t>(format_fixed(nullptr, 0, v, frac_digits)));
  format_fixed(&out[0], out.size() + 1, v, frac_digits);
  return out;
}

int format_exponential(char* buf, std::size_t cap, double v, int frac_digits) {
  return exponential(buf, cap, v, frac_digits, /*tie_toward_zero=*/false);
}

int format_exponential_tie_toward_zero(char* buf, std::size_t cap, double v, int frac_digits) {
  return exponential(buf, cap, v, frac_digits, /*tie_toward_zero=*/true);
}

int format_general(char* buf, std::size_t cap, double v, int precision) {
  Out out(buf, cap);
  if (!put_sign_or_special(&out, v)) {
    return out.finish();
  }
  if (precision < 1) {
    precision = 1;
  }
  Digits g;
  precision_digits(std::fabs(v), precision, &g);
  // Significant digits without trailing zeros: `%g` drops them.
  int sig = g.len < precision ? g.len : precision;
  while (sig > 1 && g.d[sig - 1] == '0') {
    --sig;
  }
  const int x = g.point - 1;
  if (precision > x && x >= -4) {
    const int frac = sig > g.point ? sig - g.point : 0;
    put_fixed(&out, g, frac);
  } else {
    put_exponential(&out, g, sig - 1);
  }
  return out.finish();
}

int format_signed(char* buf, std::size_t cap, long long v, int min_width) {
  const bool negative = v < 0;
  const unsigned long long mag =
      negative ? 0ULL - static_cast<unsigned long long>(v) : static_cast<unsigned long long>(v);
  return format_unsigned_base(buf, cap, mag, min_width, negative, 10U, false);
}

int format_unsigned(char* buf, std::size_t cap, unsigned long long v, int min_width) {
  return format_unsigned_base(buf, cap, v, min_width, false, 10U, false);
}

int format_hex(char* buf, std::size_t cap, unsigned long long v, int min_width, bool upper) {
  return format_unsigned_base(buf, cap, v, min_width, false, 16U, upper);
}

void append_excel_exponent(std::string& out, int exp, int min_digits) {
  out.push_back('E');
  out.push_back(exp >= 0 ? '+' : '-');
  char tmp[16];
  format_signed(tmp, sizeof(tmp), exp < 0 ? -exp : exp, min_digits);
  out.append(tmp);
}

namespace {

// Decimal digits (no trailing zeros) and exponent of the leading digit.
struct Sci {
  char digits[24];
  int n = 0;
  int exp10 = 0;
};

// Splits format_exponential's output `buf` of length `len`.
Sci ParseSci(const char* buf, int len) {
  Sci r;
  int i = buf[0] == '-' ? 1 : 0;
  for (; i < len && buf[i] != 'e'; ++i) {
    if (buf[i] != '.') {
      r.digits[r.n++] = buf[i];
    }
  }
  const bool neg = buf[i + 1] == '-';
  for (i += 2; i < len; ++i) {
    r.exp10 = r.exp10 * 10 + (buf[i] - '0');
  }
  if (neg) {
    r.exp10 = -r.exp10;
  }
  while (r.n > 1 && r.digits[r.n - 1] == '0') {
    --r.n;
  }
  return r;
}

/// Count of hundredths an RK record's 30-bit signed integer holds, exclusive.
constexpr double kRkHundredthsLimit = 536870912.0;

}  // namespace

bool append_xml_number(std::string& out, double value) {
  if (!std::isfinite(value)) {
    return false;
  }
  // Zero and denormals read back as 0 in Excel.
  if (!(std::fabs(value) >= std::numeric_limits<double>::min())) {
    out.push_back('0');
    return true;
  }
  if (value < 0) {
    out.push_back('-');
  }
  const double mag = std::fabs(value);
  char buf[48];
  const double scaled = mag * 100.0;
  if (scaled < kRkHundredthsLimit) {
    const auto hundredths = static_cast<std::uint32_t>(scaled);
    if (static_cast<double>(hundredths) == scaled && scaled / 100.0 == mag) {
      format_unsigned(buf, sizeof(buf), hundredths / 100U);
      out.append(buf);
      const std::uint32_t decimals = hundredths % 100U;
      if (decimals != 0U) {
        out.push_back('.');
        out.push_back(static_cast<char>('0' + decimals / 10U));
        if (decimals % 10U != 0U) {
          out.push_back(static_cast<char>('0' + decimals % 10U));
        }
      }
      return true;
    }
  }
  const int buf_len = format_exponential(buf, sizeof(buf), mag, 16);
  const Sci s = ParseSci(buf, buf_len);
  if (s.exp10 < -1 || s.exp10 > 15) {
    out.push_back(s.digits[0]);
    if (s.n > 1) {
      out.push_back('.');
      out.append(s.digits + 1, static_cast<std::size_t>(s.n - 1));
    }
    append_excel_exponent(out, s.exp10, 0);
    return true;
  }
  if (s.exp10 < 0) {
    out.append("0.");
    out.append(static_cast<std::size_t>(-s.exp10 - 1), '0');
    out.append(s.digits, static_cast<std::size_t>(s.n));
  } else if (s.n <= s.exp10 + 1) {
    out.append(s.digits, static_cast<std::size_t>(s.n));
    out.append(static_cast<std::size_t>(s.exp10 + 1 - s.n), '0');
  } else {
    out.append(s.digits, static_cast<std::size_t>(s.exp10 + 1));
    out.push_back('.');
    out.append(s.digits + s.exp10 + 1, static_cast<std::size_t>(s.n - s.exp10 - 1));
  }
  return true;
}

}  // namespace formulon

#if defined(FORMULON_WASM)
// Target of the WASM link's `--wrap=snprintf` (cmake/FormulonWasm.cmake). After
// the engine moved to number_text, pugixml's XPath number-to-string is the
// only snprintf caller in the module; it uses exactly "%.*e" and "%.*g". A new
// snprintf call in engine code would silently land here and fail with -1:
// engine code must use the formatters above instead.
extern "C" int __wrap_snprintf(char* buf, std::size_t cap, const char* fmt,
                               ...) {  // NOLINT(bugprone-reserved-identifier)
  int result = -1;
  const bool is_e = std::strcmp(fmt, "%.*e") == 0;
  if (is_e || std::strcmp(fmt, "%.*g") == 0) {
    va_list args;
    va_start(args, fmt);
    const int precision = va_arg(args, int);
    const double value = va_arg(args, double);
    va_end(args);
    result = is_e ? formulon::format_exponential(buf, cap, value, precision)
                  : formulon::format_general(buf, cap, value, precision);
  } else if (cap > 0) {
    buf[0] = '\0';
  }
  return result;
}
#endif
