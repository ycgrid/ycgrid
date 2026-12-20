// SPDX-License-Identifier: Apache-2.0
// column_view.cpp - see column_view.h.
#include "engine/column_view.h"

#include "engine/document.h"  // engine::Lower

#include <algorithm>
#include <bit>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <execution>
#include <limits>
#include <numeric>
#include <thread>

namespace yc::engine::cols {

namespace {

constexpr int64_t kNaT = std::numeric_limits<int64_t>::min();

template <class T>
const T* As(const Column& c) {
  return static_cast<const T*>(c.data);
}

inline bool Bit(const uint8_t* v, size_t r) { return (v[r >> 3] >> (r & 7)) & 1; }

// calls f with the column's values as a typed pointer (Bool and Dict as their bytes / codes)
template <class F>
decltype(auto) Typed(const Column& c, F&& f) {
  switch (c.type) {
    case Type::I8: return f(As<int8_t>(c));
    case Type::I16: return f(As<int16_t>(c));
    case Type::I32: return f(As<int32_t>(c));
    case Type::I64: return f(As<int64_t>(c));
    case Type::U8: return f(As<uint8_t>(c));
    case Type::U16: return f(As<uint16_t>(c));
    case Type::U32: return f(As<uint32_t>(c));
    case Type::U64: return f(As<uint64_t>(c));
    case Type::F32: return f(As<float>(c));
    case Type::F64: return f(As<double>(c));
    case Type::Bool: return f(As<uint8_t>(c));
    case Type::Time: return f(As<int64_t>(c));
    case Type::Dict: return f(As<int32_t>(c));
  }
  return f(As<double>(c));
}

size_t Blocks(size_t rows) { return (rows + kBlock - 1) / kBlock; }

std::vector<size_t> Iota(size_t n) {
  std::vector<size_t> v(n);
  std::iota(v.begin(), v.end(), size_t{0});
  return v;
}

// floor division and its remainder (0 <= r < k)
void FloorDiv(int64_t a, int64_t k, int64_t* q, int64_t* r) {
  *q = a / k;
  *r = a % k;
  if (*r < 0) *r += k, --*q;
}

int64_t TicksSecond(const Column& c, int64_t t, int64_t* ns) {  // a tick's second and the nanoseconds past it
  if (c.tick_ns >= 1'000'000'000) {
    *ns = 0;
    return t * (c.tick_ns / 1'000'000'000);
  }
  const int64_t per = 1'000'000'000 / c.tick_ns;
  int64_t s, rem;
  FloorDiv(t, per, &s, &rem);
  *ns = rem * c.tick_ns;
  return s;
}

std::string Trim(const std::string& s) {
  size_t a = 0, b = s.size();
  while (a < b && s[a] == ' ') ++a;
  while (b > a && s[b - 1] == ' ') --b;
  return s.substr(a, b - a);
}

}  // namespace

bool Column::Missing(size_t r) const {
  if (valid && !Bit(valid, r)) return true;
  switch (type) {
    case Type::F32: return std::isnan(As<float>(*this)[r]);
    case Type::F64: return std::isnan(As<double>(*this)[r]);
    case Type::Time: return As<int64_t>(*this)[r] == kNaT;
    case Type::Dict: {
      const int32_t k = As<int32_t>(*this)[r];
      return k < 0 || static_cast<size_t>(k) >= dict.size();
    }
    default: return false;
  }
}

double Column::Number(size_t r) const {
  if (Missing(r) || type == Type::Dict) return std::nan("");
  if (type == Type::Time) {
    int64_t ns;
    const int64_t s = TicksSecond(*this, As<int64_t>(*this)[r], &ns);
    return static_cast<double>(s) + static_cast<double>(ns) * 1e-9;
  }
  return Typed(*this, [&](auto* p) { return static_cast<double>(p[r]); });
}

void Civil(int64_t days, int* y, int* m, int* d) {  // H. Hinnant's civil_from_days
  days += 719468;
  const int64_t era = (days >= 0 ? days : days - 146096) / 146097;
  const int64_t doe = days - era * 146097;
  const int64_t yoe = (doe - doe / 1460 + doe / 36524 - doe / 146096) / 365;
  const int64_t doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
  const int64_t mp = (5 * doy + 2) / 153;
  const int64_t dd = doy - (153 * mp + 2) / 5 + 1;
  const int64_t mm = mp < 10 ? mp + 3 : mp - 9;
  *y = static_cast<int>(yoe + era * 400 + (mm <= 2));
  *m = static_cast<int>(mm);
  *d = static_cast<int>(dd);
}

std::string WallText(int64_t sec, int64_t ns, int digits) {
  int64_t day, in_day;
  FloorDiv(sec, 86400, &day, &in_day);
  int y, m, d;
  Civil(day, &y, &m, &d);
  char b[64];
  const int k = std::snprintf(b, sizeof(b), "%04d-%02d-%02d %02d:%02d:%02d", y, m, d, static_cast<int>(in_day / 3600),
                              static_cast<int>(in_day / 60 % 60), static_cast<int>(in_day % 60));
  if (digits > 0 && k > 0) {
    char f[16];
    std::snprintf(f, sizeof(f), "%09lld", static_cast<long long>(ns));
    std::snprintf(b + k, sizeof(b) - static_cast<size_t>(k), ".%.*s", digits, f);
  }
  return b;
}

bool ParseWall(const std::string& text, int64_t* out) {
  const std::string t = Trim(text);
  size_t i = 0;
  auto num = [&](int max_digits, int64_t* v) {
    const size_t a = i;
    *v = 0;
    while (i < t.size() && i - a < static_cast<size_t>(max_digits) && t[i] >= '0' && t[i] <= '9') *v = *v * 10 + (t[i++] - '0');
    return i > a;
  };
  int64_t y, mo, d, h = 0, mi = 0, s = 0, frac = 0;
  bool neg = false;
  if (i < t.size() && t[i] == '-') neg = true, ++i;
  if (!num(6, &y) || i >= t.size() || t[i++] != '-' || !num(2, &mo) || i >= t.size() || t[i++] != '-' || !num(2, &d)) return false;
  if (neg) y = -y;
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return false;
  if (i < t.size()) {
    if (t[i] != ' ' && t[i] != 'T') return false;
    while (i < t.size() && (t[i] == ' ' || t[i] == 'T')) ++i;
    if (!num(2, &h) || i >= t.size() || t[i++] != ':' || !num(2, &mi)) return false;
    if (i < t.size() && t[i] == ':') {
      ++i;
      if (!num(2, &s)) return false;
      if (i < t.size() && t[i] == '.') {
        ++i;
        const size_t a = i;
        if (!num(9, &frac)) return false;
        for (size_t k = i - a; k < 9; ++k) frac *= 10;
      }
    }
    if (i != t.size() || h > 23 || mi > 59 || s > 60) return false;
  }
  const int64_t yy = y - (mo <= 2);
  const int64_t era = (yy >= 0 ? yy : yy - 399) / 400;
  const int64_t yoe = yy - era * 400;
  const int64_t doy = (153 * (mo + (mo > 2 ? -3 : 9)) + 2) / 5 + d - 1;
  const int64_t doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
  const int64_t days = era * 146097 + doe - 719468;
  *out = ((days * 86400 + h * 3600 + mi * 60 + s) * 1'000'000'000) + frac;
  return true;
}

std::string NumberText(const Column& c, double v) {
  if (!std::isfinite(v)) return {};
  if (c.type == Type::Time) {
    const double whole = std::floor(v);
    int64_t ns = std::llround((v - whole) * 1e9), sec = static_cast<int64_t>(whole);
    if (ns >= 1'000'000'000) ++sec, ns -= 1'000'000'000;
    return WallText(sec, ns, c.digits);
  }
  char b[64];
  std::snprintf(b, sizeof(b), "%.10g", v);
  return b;
}

std::string Text(const Column& c, size_t r) {
  if (c.Missing(r)) return {};
  char b[64];
  switch (c.type) {
    case Type::Dict: return c.dict[static_cast<size_t>(As<int32_t>(c)[r])];
    case Type::Time: {
      int64_t ns;
      const int64_t s = TicksSecond(c, As<int64_t>(c)[r], &ns);
      return WallText(s, ns, c.digits);
    }
    case Type::F32:
    case Type::F64: std::snprintf(b, sizeof(b), "%.10g", c.Number(r)); return b;
    case Type::U64: std::snprintf(b, sizeof(b), "%llu", static_cast<unsigned long long>(As<uint64_t>(c)[r])); return b;
    default:  // integers whole, not cut to 10 digits (an order id of 13)
      std::snprintf(b, sizeof(b), "%lld", Typed(c, [&](auto* p) { return static_cast<long long>(p[r]); }));
      return b;
  }
}

bool Prepare(Column* c, std::string* why) {
  if (c->rows > 0xFFFFFFFFull) {
    if (why) *why = "at most 4,294,967,295 rows";
    return false;
  }
  if (!c->data && c->rows) {
    if (why) *why = "no data";
    return false;
  }
  const std::vector<size_t> blocks = Iota(Blocks(c->rows));
  if (c->type == Type::Time && c->tick_ns < 1'000'000'000) {
    // the fraction of a second the values need
    const int64_t per = 1'000'000'000 / c->tick_ns;
    std::vector<int> need(blocks.size(), 0);
    const int64_t* t = As<int64_t>(*c);
    std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) {
      int dg = 0;
      const size_t r1 = std::min(c->rows, (b + 1) * kBlock);
      for (size_t r = b * kBlock; r < r1 && dg < 9; ++r) {
        if (t[r] == kNaT) continue;
        const int64_t frac = ((t[r] % per) + per) % per * c->tick_ns;
        dg = std::max(dg, frac == 0 ? 0 : frac % 1'000'000 == 0 ? 3 : frac % 1'000 == 0 ? 6 : 9);
      }
      need[b] = dg;
    });
    c->digits = need.empty() ? 0 : *std::max_element(need.begin(), need.end());
  }
  if (c->type == Type::Dict) {
    // a code past the dictionary would read past it: refused, as a file that lies about itself
    const int32_t* k = As<int32_t>(*c);
    const int64_t n = static_cast<int64_t>(c->dict.size());
    std::atomic<bool> bad{false};
    std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) {
      const size_t r1 = std::min(c->rows, (b + 1) * kBlock);
      for (size_t r = b * kBlock; r < r1; ++r) {
        if (k[r] >= n) {
          bad = true;
          return;
        }
      }
    });
    if (bad) {
      if (why) *why = "a code past its dictionary";
      return false;
    }
  }
  return true;
}

// ---- filters ----

Pred Compile(const Column& c, const std::string& filter) {
  Pred p;
  const std::string t = Trim(filter);
  if (t.empty()) return p;
  auto contains = [&] {
    p.kind = Pred::Contains;
    p.text = engine::Lower(t);
    if (c.type == Type::Dict) {
      p.codes.resize(c.dict.size());
      for (size_t k = 0; k < c.dict.size(); ++k) p.codes[k] = engine::Lower(c.dict[k]).find(p.text) != std::string::npos;
    }
    return p;
  };
  if (c.type == Type::Dict) return contains();
  const bool time = c.type == Type::Time;
  // a value: a number, or (times) a wall-clock time; times as nanoseconds
  auto value = [&](const std::string& x, double* v, int64_t* ns) {
    const std::string y = Trim(x);
    if (y.empty()) return false;
    if (time && ParseWall(y, ns)) return true;
    char* e = nullptr;
    *v = std::strtod(y.c_str(), &e);
    if (!e || *e || !std::isfinite(*v)) return false;
    if (time) {
      if (std::fabs(*v) > 9.2e9) return false;
      *ns = std::llround(*v * 1e9);
    }
    return true;
  };
  static const std::pair<const char*, int> ops[] = {{">=", 2}, {"<=", 4}, {"!=", 6}, {">", 1}, {"<", 3}, {"=", 5}};
  int op = 0;
  double a = 0, b = 0;
  int64_t na = 0, nb = 0;
  for (const auto& [s, o] : ops) {
    if (t.rfind(s, 0) == 0) {
      if (!value(t.substr(std::strlen(s)), &a, &na)) return contains();
      op = o;
      break;
    }
  }
  if (!op) {
    if (const size_t k = t.find(".."); k != std::string::npos) {
      if (!value(t.substr(0, k), &a, &na) || !value(t.substr(k + 2), &b, &nb)) return contains();
      op = 7;
    } else if (value(t, &a, &na)) {
      op = 5;
    } else {
      return contains();
    }
  }
  if (time) {
    p.time = true;
    // exact over ticks: t * k compared with a nanosecond count, through its floor division by k
    const int64_t k = c.tick_ns;
    int64_t qa, ra, qb, rb;
    FloorDiv(na, k, &qa, &ra);
    FloorDiv(nb, k, &qb, &rb);
    const int64_t lo_all = kNaT + 1, hi_all = std::numeric_limits<int64_t>::max();
    p.kind = Pred::Range;
    switch (op) {
      case 1: p.tlo = qa + 1, p.thi = hi_all; break;                 // t > a
      case 2: p.tlo = ra ? qa + 1 : qa, p.thi = hi_all; break;       // t >= a
      case 3: p.tlo = lo_all, p.thi = ra ? qa : qa - 1; break;       // t < a
      case 4: p.tlo = lo_all, p.thi = qa; break;                     // t <= a
      case 5:
        if (ra) p.kind = Pred::Empty;
        p.tlo = p.thi = qa;
        break;
      case 6:
        if (ra) {  // no tick equals it: every value passes, as a range over all
          p.tlo = lo_all, p.thi = hi_all;
        } else {
          p.kind = Pred::NotEqual;
          p.ne = static_cast<double>(qa);
          p.tlo = p.thi = qa;
        }
        break;
      case 7: {
        if (na > nb) std::swap(na, nb), std::swap(qa, qb), std::swap(ra, rb);
        p.tlo = ra ? qa + 1 : qa, p.thi = qb;
        break;
      }
    }
    if (p.kind == Pred::Range && p.tlo > p.thi) p.kind = Pred::Empty;
    return p;
  }
  const double inf = std::numeric_limits<double>::infinity();
  p.kind = Pred::Range;
  switch (op) {
    case 1: p.lo = a, p.lo_open = true, p.hi = inf; break;
    case 2: p.lo = a, p.hi = inf; break;
    case 3: p.lo = -inf, p.hi = a, p.hi_open = true; break;
    case 4: p.lo = -inf, p.hi = a; break;
    case 5: p.lo = p.hi = a; break;
    case 6: p.kind = Pred::NotEqual, p.ne = a; break;
    case 7: p.lo = std::min(a, b), p.hi = std::max(a, b); break;
  }
  return p;
}

bool Narrows(const Pred& now, const Pred& before) {
  if (before.kind == Pred::None) return true;
  if (now.kind == Pred::Empty) return true;
  if (now.kind != before.kind) return false;
  switch (now.kind) {
    case Pred::Range: {
      if (now.time != before.time) return false;
      if (now.time) return now.tlo >= before.tlo && now.thi <= before.thi;
      const bool lo_in = now.lo > before.lo || (now.lo == before.lo && (now.lo_open || !before.lo_open));
      const bool hi_in = now.hi < before.hi || (now.hi == before.hi && (now.hi_open || !before.hi_open));
      return lo_in && hi_in;
    }
    case Pred::NotEqual: return now.ne == before.ne && now.tlo == before.tlo;
    case Pred::Contains: return now.text.find(before.text) != std::string::npos;
    default: return false;
  }
}

namespace {

bool PassRow(const Column& c, const Pred& p, size_t r) {
  if (p.kind == Pred::None) return true;
  if (p.kind == Pred::Empty || c.Missing(r)) return false;
  switch (p.kind) {
    case Pred::Contains:
      if (c.type == Type::Dict) return p.codes[static_cast<size_t>(As<int32_t>(c)[r])] != 0;
      return engine::Lower(Text(c, r)).find(p.text) != std::string::npos;
    case Pred::Range:
      if (c.type == Type::Time) {
        const int64_t t = As<int64_t>(c)[r];
        return t >= p.tlo && t <= p.thi;
      } else {
        const double v = c.Number(r);
        return (p.lo_open ? v > p.lo : v >= p.lo) && (p.hi_open ? v < p.hi : v <= p.hi);
      }
    case Pred::NotEqual:
      if (c.type == Type::Time) return As<int64_t>(c)[r] != p.tlo;
      return c.Number(r) != p.ne;
    default: return true;
  }
}

std::shared_ptr<const Zones> ZonesOf(const Column& c) {
  {
    std::lock_guard<std::mutex> lk(c.caches->mu);
    if (c.caches->zones) return c.caches->zones;
  }
  auto z = std::make_shared<Zones>();
  const size_t nb = Blocks(c.rows);
  z->lo.assign(nb, 0), z->hi.assign(nb, 0), z->tlo.assign(nb, 0), z->thi.assign(nb, 0), z->missing.assign(nb, 0);
  const std::vector<size_t> blocks = Iota(nb);
  std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) {
    const size_t r0 = b * kBlock, r1 = std::min(c.rows, r0 + kBlock);
    double lo = std::numeric_limits<double>::infinity(), hi = -lo;
    int64_t tlo = std::numeric_limits<int64_t>::max(), thi = kNaT;
    uint32_t miss = 0;
    Typed(c, [&](auto* p) {
      for (size_t r = r0; r < r1; ++r) {
        if ((c.valid && !Bit(c.valid, r)) || c.Missing(r)) {
          ++miss;
          continue;
        }
        if (c.type == Type::Time) {
          const int64_t t = static_cast<int64_t>(p[r]);
          tlo = std::min(tlo, t), thi = std::max(thi, t);
        } else {
          const double v = static_cast<double>(p[r]);
          lo = std::min(lo, v), hi = std::max(hi, v);
        }
      }
      return 0;
    });
    z->lo[b] = lo, z->hi[b] = hi, z->tlo[b] = tlo, z->thi[b] = thi, z->missing[b] = miss;
  });
  std::lock_guard<std::mutex> lk(c.caches->mu);
  if (!c.caches->zones) c.caches->zones = z;
  return c.caches->zones;
}

// what a block's range says of a predicate: 0 some rows may pass, -1 none, 1 every row
int ZoneSays(const Column& c, const Pred& p, const Zones& z, size_t b, size_t n) {
  if (p.kind == Pred::Empty) return -1;
  if (z.missing[b] == n) return -1;
  if (p.kind == Pred::Range) {
    if (c.type == Type::Time) {
      if (z.thi[b] < p.tlo || z.tlo[b] > p.thi) return -1;
      return z.missing[b] == 0 && z.tlo[b] >= p.tlo && z.thi[b] <= p.thi ? 1 : 0;
    }
    const double lo = z.lo[b], hi = z.hi[b];
    if (hi < p.lo || (hi == p.lo && p.lo_open) || lo > p.hi || (lo == p.hi && p.hi_open)) return -1;
    const bool in = (p.lo_open ? lo > p.lo : lo >= p.lo) && (p.hi_open ? hi < p.hi : hi <= p.hi);
    return z.missing[b] == 0 && in ? 1 : 0;
  }
  if (p.kind == Pred::NotEqual) {
    if (c.type == Type::Time) return z.tlo[b] == z.thi[b] && z.tlo[b] == p.tlo ? -1 : 0;
    return z.lo[b] == z.hi[b] && z.lo[b] == p.ne ? -1 : 0;
  }
  return 0;
}

// m[i] &= whether row r0 + i passes: a typed loop over the block (the compiler vectorizes the comparisons)
void PassBlock(const Column& c, const Pred& p, size_t r0, size_t r1, uint8_t* m) {
  const size_t n = r1 - r0;
  switch (p.kind) {
    case Pred::None: return;
    case Pred::Empty: std::fill(m, m + n, uint8_t{0}); return;
    case Pred::Contains:
      if (c.type == Type::Dict) {
        const int32_t* k = As<int32_t>(c) + r0;
        const int64_t nd = static_cast<int64_t>(p.codes.size());
        const uint8_t* codes = p.codes.data();
        for (size_t i = 0; i < n; ++i) m[i] &= static_cast<uint8_t>(k[i] >= 0 && k[i] < nd && codes[k[i]]);
      } else {
        for (size_t i = 0; i < n; ++i) m[i] &= static_cast<uint8_t>(m[i] && PassRow(c, p, r0 + i));
      }
      break;
    case Pred::Range:
      if (c.type == Type::Time) {
        const int64_t* t = As<int64_t>(c) + r0;
        const int64_t lo = p.tlo, hi = p.thi;
        for (size_t i = 0; i < n; ++i) m[i] &= static_cast<uint8_t>(t[i] >= lo && t[i] <= hi);
      } else {
        Typed(c, [&](auto* x) {
          x += r0;
          const double lo = p.lo, hi = p.hi;
          if (p.lo_open || p.hi_open) {
            for (size_t i = 0; i < n; ++i) {
              const double v = static_cast<double>(x[i]);
              m[i] &= static_cast<uint8_t>((p.lo_open ? v > lo : v >= lo) && (p.hi_open ? v < hi : v <= hi));
            }
          } else {
            for (size_t i = 0; i < n; ++i) {
              const double v = static_cast<double>(x[i]);
              m[i] &= static_cast<uint8_t>(v >= lo && v <= hi);
            }
          }
          return 0;
        });
      }
      break;
    case Pred::NotEqual:
      if (c.type == Type::Time) {
        const int64_t* t = As<int64_t>(c) + r0;
        for (size_t i = 0; i < n; ++i) m[i] &= static_cast<uint8_t>(t[i] != p.tlo && t[i] != kNaT);
      } else {
        Typed(c, [&](auto* x) {
          x += r0;
          for (size_t i = 0; i < n; ++i) {
            const double v = static_cast<double>(x[i]);
            m[i] &= static_cast<uint8_t>(v == v && v != p.ne);
          }
          return 0;
        });
      }
      break;
  }
  if (c.valid) {
    for (size_t i = 0; i < n; ++i) m[i] &= static_cast<uint8_t>(Bit(c.valid, r0 + i));
  }
}

// the rows of `from` (or every row) whose mask says so, in order, made in parallel
template <class Test>
Rows Compact(size_t n, const uint32_t* from, Test&& test, const std::atomic<bool>* cancel) {
  const size_t nb = Blocks(n);
  std::vector<std::vector<uint32_t>> parts(nb);
  const std::vector<size_t> blocks = Iota(nb);
  std::atomic<bool> stopped{false};
  std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) {
    if (cancel && cancel->load(std::memory_order_relaxed)) {
      stopped = true;
      return;
    }
    const size_t i0 = b * kBlock, i1 = std::min(n, i0 + kBlock);
    test(b, i0, i1, from, &parts[b]);
  });
  if (stopped) return nullptr;
  std::vector<size_t> at(nb + 1, 0);
  for (size_t b = 0; b < nb; ++b) at[b + 1] = at[b] + parts[b].size();
  auto out = std::make_shared<std::vector<uint32_t>>(at[nb]);
  std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) { std::copy(parts[b].begin(), parts[b].end(), out->begin() + static_cast<std::ptrdiff_t>(at[b])); });
  return out;
}

}  // namespace

Rows Filter(const Table& t, const std::vector<Pred>& preds, const Rows& before, const std::vector<Pred>* before_preds,
            const std::atomic<bool>* cancel) {
  std::vector<size_t> active;
  for (size_t c = 0; c < t.cols.size() && c < preds.size(); ++c) {
    if (preds[c].kind != Pred::None) active.push_back(c);
  }
  if (active.empty()) {
    auto all = std::make_shared<std::vector<uint32_t>>(t.rows);
    std::iota(all->begin(), all->end(), 0u);
    return all;
  }
  bool narrows = before && before_preds && before_preds->size() == preds.size();
  for (size_t c = 0; narrows && c < preds.size(); ++c) narrows = Narrows(preds[c], (*before_preds)[c]);
  if (narrows) {
    // typing more of a filter: only the rows shown before can pass
    return Compact(before->size(), before->data(), [&](size_t, size_t i0, size_t i1, const uint32_t* from, std::vector<uint32_t>* out) {
      for (size_t i = i0; i < i1; ++i) {
        const uint32_t r = from[i];
        bool ok = true;
        for (size_t c : active) {
          if (!PassRow(t.cols[c], preds[c], r)) {
            ok = false;
            break;
          }
        }
        if (ok) out->push_back(r);
      }
    }, cancel);
  }
  std::vector<std::shared_ptr<const Zones>> zones(t.cols.size());
  for (size_t c : active) {
    if (!t.cols[c].IsText() && (preds[c].kind == Pred::Range || preds[c].kind == Pred::NotEqual)) zones[c] = ZonesOf(t.cols[c]);
  }
  return Compact(t.rows, nullptr, [&](size_t b, size_t r0, size_t r1, const uint32_t*, std::vector<uint32_t>* out) {
    std::vector<uint8_t> m(r1 - r0, 1);
    for (size_t c : active) {
      const int says = zones[c] ? ZoneSays(t.cols[c], preds[c], *zones[c], b, r1 - r0) : 0;
      if (says < 0) return;  // no row of the block passes
      if (says > 0) continue;  // every row passes this one
      PassBlock(t.cols[c], preds[c], r0, r1, m.data());
    }
    for (size_t i = 0; i < m.size(); ++i) {
      if (m[i]) out->push_back(static_cast<uint32_t>(r0 + i));
    }
  }, cancel);
}

// ---- sorting ----

void RadixSort(std::vector<uint64_t>& keys, std::vector<uint32_t>& rows) {
  const size_t n = keys.size();
  if (n < 2) return;
  if (n < (1u << 16)) {
    std::vector<size_t> idx = Iota(n);
    std::stable_sort(idx.begin(), idx.end(), [&](size_t a, size_t b) { return keys[a] < keys[b]; });
    std::vector<uint64_t> k2(n);
    std::vector<uint32_t> r2(n);
    for (size_t i = 0; i < n; ++i) k2[i] = keys[idx[i]], r2[i] = rows[idx[i]];
    keys.swap(k2), rows.swap(r2);
    return;
  }
  // only the bits that differ between the keys: the rest are the same everywhere
  const auto [mn, mx] = std::minmax_element(std::execution::par, keys.begin(), keys.end());
  const uint64_t span = *mn ^ *mx;
  const int bits = span ? 64 - std::countl_zero(span) : 0;
  constexpr int kDigit = 11, kBuckets = 1 << kDigit;
  const size_t threads = std::max<size_t>(1, std::min<size_t>(std::thread::hardware_concurrency(), n / 65536 + 1));
  const size_t chunk = (n + threads - 1) / threads;
  std::vector<uint64_t> k2(n);
  std::vector<uint32_t> r2(n);
  std::vector<std::vector<size_t>> hist(threads, std::vector<size_t>(kBuckets));
  const std::vector<size_t> parts = Iota(threads);
  for (int shift = 0; shift < bits; shift += kDigit) {
    std::for_each(std::execution::par, parts.begin(), parts.end(), [&](size_t t) {
      auto& h = hist[t];
      std::fill(h.begin(), h.end(), size_t{0});
      const size_t i1 = std::min(n, (t + 1) * chunk);
      for (size_t i = t * chunk; i < i1; ++i) ++h[(keys[i] >> shift) & (kBuckets - 1)];
    });
    // a digit every key shares moves nothing
    size_t used = 0;
    for (int d = 0; d < kBuckets && used < 2; ++d) {
      size_t tot = 0;
      for (size_t t = 0; t < threads; ++t) tot += hist[t][static_cast<size_t>(d)];
      used += tot != 0;
    }
    if (used < 2) continue;
    size_t at = 0;
    for (int d = 0; d < kBuckets; ++d) {
      for (size_t t = 0; t < threads; ++t) {
        const size_t c = hist[t][static_cast<size_t>(d)];
        hist[t][static_cast<size_t>(d)] = at;
        at += c;
      }
    }
    std::for_each(std::execution::par, parts.begin(), parts.end(), [&](size_t t) {
      auto& h = hist[t];
      const size_t i1 = std::min(n, (t + 1) * chunk);
      for (size_t i = t * chunk; i < i1; ++i) {
        const size_t o = h[(keys[i] >> shift) & (kBuckets - 1)]++;
        k2[o] = keys[i], r2[o] = rows[i];
      }
    });
    keys.swap(k2), rows.swap(r2);
  }
}

namespace {

// a value's key whose unsigned order is the value's order
uint64_t KeyAt(const Column& c, size_t r, const std::vector<uint32_t>* rank) {
  switch (c.type) {
    case Type::F32:
    case Type::F64: {
      const double v = c.type == Type::F32 ? static_cast<double>(As<float>(c)[r]) : As<double>(c)[r];
      uint64_t u;
      std::memcpy(&u, &v, 8);
      if (v == 0) u = 0;  // -0 and +0 are one value
      return (u & 0x8000000000000000ull) ? ~u : u | 0x8000000000000000ull;
    }
    case Type::I8: return static_cast<uint64_t>(static_cast<int64_t>(As<int8_t>(c)[r])) ^ 0x8000000000000000ull;
    case Type::I16: return static_cast<uint64_t>(static_cast<int64_t>(As<int16_t>(c)[r])) ^ 0x8000000000000000ull;
    case Type::I32: return static_cast<uint64_t>(static_cast<int64_t>(As<int32_t>(c)[r])) ^ 0x8000000000000000ull;
    case Type::I64:
    case Type::Time: return static_cast<uint64_t>(As<int64_t>(c)[r]) ^ 0x8000000000000000ull;
    case Type::U8:
    case Type::Bool: return As<uint8_t>(c)[r];
    case Type::U16: return As<uint16_t>(c)[r];
    case Type::U32: return As<uint32_t>(c)[r];
    case Type::U64: return As<uint64_t>(c)[r];
    case Type::Dict: return (*rank)[static_cast<size_t>(As<int32_t>(c)[r])];
  }
  return 0;
}

// a dictionary column: a stable counting sort by each text's place among the distinct texts, missing ones last, in
// one pass on all cores (no key a row)
Rows SortDict(const Column& c) {
  const size_t n = c.rows, nd = c.dict.size();
  std::vector<uint32_t> by(nd);
  std::iota(by.begin(), by.end(), 0u);
  std::sort(by.begin(), by.end(), [&](uint32_t a, uint32_t b) { return c.dict[a] < c.dict[b]; });
  std::vector<uint32_t> rank(nd);
  for (uint32_t k = 0; k < nd; ++k) rank[by[k]] = k;
  auto bucket = [&](size_t r) -> size_t { return c.Missing(r) ? nd : rank[static_cast<size_t>(As<int32_t>(c)[r])]; };
  const size_t parts = std::max<size_t>(1, std::min<size_t>(std::thread::hardware_concurrency(), n / 65536 + 1));
  const size_t chunk = (n + parts - 1) / parts;
  const std::vector<size_t> ids = Iota(parts);
  std::vector<std::vector<size_t>> hist(parts, std::vector<size_t>(nd + 1));
  std::for_each(std::execution::par, ids.begin(), ids.end(), [&](size_t t) {
    const size_t r1 = std::min(n, (t + 1) * chunk);
    for (size_t r = t * chunk; r < r1; ++r) ++hist[t][bucket(r)];
  });
  size_t at = 0;
  for (size_t k = 0; k <= nd; ++k) {
    for (size_t t = 0; t < parts; ++t) {
      const size_t cnt = hist[t][k];
      hist[t][k] = at;
      at += cnt;
    }
  }
  auto out = std::make_shared<std::vector<uint32_t>>(n);
  std::for_each(std::execution::par, ids.begin(), ids.end(), [&](size_t t) {
    const size_t r1 = std::min(n, (t + 1) * chunk);
    for (size_t r = t * chunk; r < r1; ++r) (*out)[hist[t][bucket(r)]++] = static_cast<uint32_t>(r);
  });
  return out;
}

Rows SortAscending(const Column& c, const std::atomic<bool>* cancel) {
  if (c.type == Type::Dict && c.dict.size() <= (1u << 20)) return SortDict(c);
  const size_t n = c.rows;
  // the rows with a value, the missing ones apart (last, in the data's order), both found on all cores
  auto split = [&](bool want_missing) {
    return Compact(n, nullptr, [&](size_t, size_t r0, size_t r1, const uint32_t*, std::vector<uint32_t>* out) {
      for (size_t r = r0; r < r1; ++r) {
        if (c.Missing(r) == want_missing) out->push_back(static_cast<uint32_t>(r));
      }
    }, nullptr);
  };
  const Rows with = split(false), without = split(true);
  std::vector<uint32_t> rows = *with;
  const std::vector<uint32_t>& missing = *without;
  std::vector<uint32_t> rank;
  if (c.type == Type::Dict) {  // each text's place among the distinct texts
    std::vector<uint32_t> by(c.dict.size());
    std::iota(by.begin(), by.end(), 0u);
    std::sort(by.begin(), by.end(), [&](uint32_t a, uint32_t b) { return c.dict[a] < c.dict[b]; });
    rank.resize(c.dict.size());
    for (uint32_t k = 0; k < by.size(); ++k) rank[by[k]] = k;
  }
  if (cancel && *cancel) return nullptr;
  // ticks in time order need no sort, and no key a row to find that out
  if (!std::is_sorted(std::execution::par, rows.begin(), rows.end(), [&](uint32_t a, uint32_t b) { return KeyAt(c, a, &rank) < KeyAt(c, b, &rank); })) {
    std::vector<uint64_t> keys(rows.size());
    std::transform(std::execution::par, rows.begin(), rows.end(), keys.begin(), [&](uint32_t r) { return KeyAt(c, r, &rank); });
    if (cancel && *cancel) return nullptr;
    RadixSort(keys, rows);
  }
  rows.insert(rows.end(), missing.begin(), missing.end());
  return std::make_shared<const std::vector<uint32_t>>(std::move(rows));
}

}  // namespace

Rows Sorted(const Column& c, bool descending, const std::atomic<bool>* cancel) {
  {
    std::lock_guard<std::mutex> lk(c.caches->mu);
    if (const Rows& r = descending ? c.caches->desc : c.caches->asc) return r;
  }
  Rows asc;
  {
    std::lock_guard<std::mutex> lk(c.caches->mu);
    asc = c.caches->asc;
  }
  if (!asc) {
    asc = SortAscending(c, cancel);
    if (!asc) return nullptr;
    std::lock_guard<std::mutex> lk(c.caches->mu);
    if (!c.caches->asc) c.caches->asc = asc;
  }
  if (!descending) return asc;
  // descending from ascending: the rows with a value turned round, each run of equal values put back in the data's
  // order, the missing ones last as they were
  const std::vector<uint32_t>& a = *asc;
  size_t valid = a.size();
  while (valid > 0 && c.Missing(a[valid - 1])) --valid;
  std::vector<uint32_t> rank;
  if (c.type == Type::Dict) {
    std::vector<uint32_t> by(c.dict.size());
    std::iota(by.begin(), by.end(), 0u);
    std::sort(by.begin(), by.end(), [&](uint32_t x, uint32_t y) { return c.dict[x] < c.dict[y]; });
    rank.resize(c.dict.size());
    for (uint32_t k = 0; k < by.size(); ++k) rank[by[k]] = k;
  }
  auto d = std::make_shared<std::vector<uint32_t>>(a.size());
  std::reverse_copy(std::execution::par, a.begin(), a.begin() + static_cast<std::ptrdiff_t>(valid), d->begin());
  // each run of equal values turned back, in parallel: where runs start is found first (reading only), then a block
  // turns the runs that start in it, to their end past the block if need be
  std::vector<uint32_t>& dv = *d;
  std::vector<uint8_t> starts(valid);
  const std::vector<size_t> runs = Iota(Blocks(valid));
  std::for_each(std::execution::par, runs.begin(), runs.end(), [&](size_t b) {
    const size_t i1 = std::min(valid, (b + 1) * kBlock);
    for (size_t i = b * kBlock; i < i1; ++i) starts[i] = i == 0 || KeyAt(c, dv[i], &rank) != KeyAt(c, dv[i - 1], &rank);
  });
  std::for_each(std::execution::par, runs.begin(), runs.end(), [&](size_t b) {
    const size_t i1 = std::min(valid, (b + 1) * kBlock);
    for (size_t i = b * kBlock; i < i1; ++i) {
      if (!starts[i]) continue;
      size_t j = i + 1;
      while (j < valid && !starts[j]) ++j;
      if (j - i > 1) std::reverse(dv.begin() + static_cast<std::ptrdiff_t>(i), dv.begin() + static_cast<std::ptrdiff_t>(j));
      i = j - 1;
    }
  });
  std::copy(a.begin() + static_cast<std::ptrdiff_t>(valid), a.end(), d->begin() + static_cast<std::ptrdiff_t>(valid));
  std::lock_guard<std::mutex> lk(c.caches->mu);
  if (!c.caches->desc) c.caches->desc = d;
  return c.caches->desc;
}

Rows Keep(const Rows& sorted, const Rows& filtered, size_t rows, const std::atomic<bool>* cancel) {
  if (!sorted || !filtered) return nullptr;
  if (filtered->size() == rows) return sorted;
  std::vector<uint8_t> keep(rows, 0);
  std::for_each(std::execution::par, filtered->begin(), filtered->end(), [&](uint32_t r) { keep[r] = 1; });
  return Compact(sorted->size(), sorted->data(), [&](size_t, size_t i0, size_t i1, const uint32_t* from, std::vector<uint32_t>* out) {
    for (size_t i = i0; i < i1; ++i) {
      if (keep[from[i]]) out->push_back(from[i]);
    }
  }, cancel);
}

Stats StatsOf(const Column& c, const Rows& rows) {
  struct Acc {
    double sum = 0, lo = INFINITY, hi = -INFINITY;
    size_t n = 0;
  };
  if (c.IsText()) return {};
  const size_t n = rows ? rows->size() : c.rows;
  const std::vector<size_t> blocks = Iota(Blocks(n));
  std::vector<Acc> part(blocks.size());
  std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) {
    Acc a;
    const size_t i1 = std::min(n, (b + 1) * kBlock);
    for (size_t i = b * kBlock; i < i1; ++i) {
      const double v = c.Number(rows ? (*rows)[i] : i);
      if (!std::isfinite(v)) continue;
      a.sum += v, a.lo = std::min(a.lo, v), a.hi = std::max(a.hi, v), ++a.n;
    }
    part[b] = a;
  });
  Acc a;
  for (const Acc& x : part) a.sum += x.sum, a.lo = std::min(a.lo, x.lo), a.hi = std::max(a.hi, x.hi), a.n += x.n;
  return Stats{a.n, a.n ? a.sum / static_cast<double>(a.n) : 0, a.lo, a.hi};
}

}  // namespace yc::engine::cols
