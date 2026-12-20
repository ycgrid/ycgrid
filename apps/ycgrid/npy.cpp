// SPDX-License-Identifier: Apache-2.0
// npy.cpp - see npy.h. Format: "\x93NUMPY", major, minor, header length (u16 for 1.x, u32 for 2.x / 3.x), a Python
// dict literal {'descr': '<f8', 'fortran_order': False, 'shape': (n,)}, then the data.
#include "npy.h"

#include <algorithm>
#include <cmath>
#include <cstring>
#include <ctime>
#include <execution>
#include <filesystem>
#include <fstream>
#include <limits>
#include <map>
#include <memory>
#include <mutex>
#include <numeric>
#include <thread>
#include <tuple>
#include <unordered_map>
#include <utility>

namespace yc::app {

namespace {

std::string Field(const std::string& h, const char* key) {
  const size_t k = h.find(std::string("'") + key + "'");
  if (k == std::string::npos) return {};
  size_t v = h.find(':', k);
  if (v == std::string::npos) return {};
  ++v;
  while (v < h.size() && h[v] == ' ') ++v;
  if (v < h.size() && h[v] == '\'') {
    const size_t e = h.find('\'', v + 1);
    return e == std::string::npos ? std::string() : h.substr(v + 1, e - v - 1);
  }
  if (v < h.size() && h[v] == '(') {
    const size_t e = h.find(')', v);
    return e == std::string::npos ? std::string() : h.substr(v + 1, e - v - 1);
  }
  size_t e = v;
  while (e < h.size() && h[e] != ',' && h[e] != '}') ++e;
  return h.substr(v, e - v);
}

void Utf8(std::string* out, uint32_t cp) {
  if (cp < 0x80) out->push_back(static_cast<char>(cp));
  else if (cp < 0x800) out->push_back(static_cast<char>(0xC0 | (cp >> 6))), out->push_back(static_cast<char>(0x80 | (cp & 0x3F)));
  else if (cp < 0x10000) {
    out->push_back(static_cast<char>(0xE0 | (cp >> 12)));
    out->push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
    out->push_back(static_cast<char>(0x80 | (cp & 0x3F)));
  } else {
    out->push_back(static_cast<char>(0xF0 | (cp >> 18)));
    out->push_back(static_cast<char>(0x80 | ((cp >> 12) & 0x3F)));
    out->push_back(static_cast<char>(0x80 | ((cp >> 6) & 0x3F)));
    out->push_back(static_cast<char>(0x80 | (cp & 0x3F)));
  }
}

// a dtype's item count ("8", "10"): digits only, false otherwise (numpy's object dtype "|O" has none)
bool Count(const std::string& s, uint64_t* out) {
  if (s.empty() || s.size() > 12) return false;
  uint64_t v = 0;
  for (char c : s) {
    if (c < '0' || c > '9') return false;
    v = v * 10 + static_cast<uint64_t>(c - '0');
  }
  *out = v;
  return true;
}

// a * b, false when it doesn't fit in 64 bits
bool Mul(uint64_t a, uint64_t b, uint64_t* out) {
  if (a && b > std::numeric_limits<uint64_t>::max() / a) return false;
  *out = a * b;
  return true;
}

double Half(uint16_t h) {  // IEEE 754 half precision (numpy float16)
  const int e = (h >> 10) & 0x1F, m = h & 0x3FF;
  const double sign = (h & 0x8000) ? -1.0 : 1.0;
  if (e == 0) return sign * std::ldexp(m, -24);
  if (e == 31) return m ? std::numeric_limits<double>::quiet_NaN() : sign * std::numeric_limits<double>::infinity();
  return sign * std::ldexp(m + 1024, e - 25);
}

// the Unix seconds of a wall-clock time in the local time zone (as SerialToEpoch in figures_ui.cpp); the offset is
// asked once an hour of the data, not once a point
class LocalTime {
 public:
  double operator()(double wall) {
    if (!std::isfinite(wall)) return wall;
    const int64_t hour = static_cast<int64_t>(std::floor(wall / 3600.0));
    if (hour != hour_) {
      hour_ = hour;
      off_ = 0;
      const std::time_t t = static_cast<std::time_t>(hour * 3600);
      std::tm tm{};
      if (gmtime_s(&tm, &t) == 0) {
        tm.tm_isdst = -1;
        if (const std::time_t e = std::mktime(&tm); e != -1) off_ = static_cast<double>(t - e);
      }
    }
    return wall - off_;
  }

 private:
  int64_t hour_ = std::numeric_limits<int64_t>::min();
  double off_ = 0;
};

using PreKey = std::tuple<std::wstring, int, NpyUse>;
std::mutex g_pre_mu;
std::map<PreKey, std::shared_ptr<NpyColumn>> g_pre;

bool ReadNpyFile(const std::wstring& path, NpyColumn* out, std::string* error, int column, NpyUse use);

}  // namespace

void NpyCivil(int64_t days, int* y, int* m, int* d) {  // H. Hinnant's civil_from_days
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

std::vector<std::string> NpyColumn::Strings() const {
  std::vector<std::string> out;
  out.reserve(codes.size());
  for (uint32_t c : codes) out.push_back(dict[c]);
  return out;
}

double NpyColumn::Seconds(size_t r) const {
  if (!date || ticks.empty()) return r < num.size() ? num[r] : std::nan("");
  const int64_t t = ticks[r];
  if (t == std::numeric_limits<int64_t>::min()) return std::nan("");
  if (tick_ns >= 1'000'000'000) return static_cast<double>(t) * static_cast<double>(tick_ns / 1'000'000'000);
  const int64_t per = 1'000'000'000 / tick_ns;  // ticks a second
  const int64_t s = t / per - (t % per < 0 ? 1 : 0);
  return static_cast<double>(s) + static_cast<double>(t - s * per) / static_cast<double>(per);
}

bool ReadNpy(const std::wstring& path, NpyColumn* out, std::string* error, int column, NpyUse use) {
  std::shared_ptr<NpyColumn> pre;
  {
    std::lock_guard<std::mutex> lk(g_pre_mu);
    auto it = g_pre.find({path, column, use});
    if (it != g_pre.end()) {
      pre = std::move(it->second);
      g_pre.erase(it);
    }
  }
  if (pre) {
    *out = std::move(*pre);
    return true;
  }
  return ReadNpyFile(path, out, error, column, use);
}

void NpyPreload::Add(const std::wstring& path, int column, NpyUse use) { keys_.push_back({path, column, use}); }

void NpyPreload::Load() {
  // every file at once (a column a thread): one after the other, four columns of fifty million rows took four reads
  std::vector<std::shared_ptr<NpyColumn>> cols(keys_.size());
  std::vector<uint8_t> ok(keys_.size(), 0);
  std::vector<std::thread> threads;
  for (size_t i = 0; i < keys_.size(); ++i) {
    threads.emplace_back([this, i, &cols, &ok] {
      auto col = std::make_shared<NpyColumn>();
      std::string why;
      if (ReadNpyFile(keys_[i].path, col.get(), &why, keys_[i].column, keys_[i].use)) cols[i] = std::move(col), ok[i] = 1;
    });
  }
  for (auto& t : threads) t.join();
  std::lock_guard<std::mutex> lk(g_pre_mu);
  for (size_t i = 0; i < keys_.size(); ++i) {
    if (ok[i]) g_pre[{keys_[i].path, keys_[i].column, keys_[i].use}] = std::move(cols[i]);  // else read again where used, for its reason
  }
}

NpyPreload::~NpyPreload() {
  std::lock_guard<std::mutex> lk(g_pre_mu);
  for (const auto& k : keys_) g_pre.erase({k.path, k.column, k.use});
}

namespace {

struct RawHash {
  size_t operator()(const std::string& s) const noexcept {  // FNV-1a: short keys (B, S, a ticker)
    uint64_t h = 1469598103934665603ull;
    for (unsigned char c : s) h = (h ^ c) * 1099511628211ull;
    return static_cast<size_t>(h);
  }
};

bool ReadNpyFile(const std::wstring& path, NpyColumn* out, std::string* error, int column, NpyUse use) {
  auto fail = [&](const std::string& why) {
    if (error) *error = why;
    return false;
  };
  std::ifstream f(std::filesystem::path(path), std::ios::binary);
  if (!f) return fail("can't open the file");
  char magic[8];
  if (!f.read(magic, 8) || std::memcmp(magic, "\x93NUMPY", 6) != 0) return fail("not a .npy file");
  uint32_t hlen = 0;
  if (magic[6] == 1) {
    uint16_t h16 = 0;
    f.read(reinterpret_cast<char*>(&h16), 2);
    hlen = h16;
  } else {
    f.read(reinterpret_cast<char*>(&hlen), 4);
  }
  if (!f || hlen > (1u << 20)) return fail("bad .npy header");
  std::string h(hlen, '\0');
  f.read(h.data(), hlen);
  const std::string descr = Field(h, "descr"), shape = Field(h, "shape"), fortran = Field(h, "fortran_order");
  if (fortran.find("True") != std::string::npos) return fail("Fortran-order arrays aren't supported (use np.ascontiguousarray)");
  // shape: (n,) or (n, m)
  std::vector<uint64_t> dims;
  for (size_t p = 0; p < shape.size();) {
    while (p < shape.size() && (shape[p] < '0' || shape[p] > '9')) ++p;
    if (p >= shape.size()) break;
    uint64_t v = 0;
    while (p < shape.size() && shape[p] >= '0' && shape[p] <= '9') v = v * 10 + static_cast<uint64_t>(shape[p++] - '0');
    dims.push_back(v);
  }
  if (dims.empty() || dims.size() > 2) return fail("only 1-D and 2-D arrays are supported");
  const uint64_t n = dims[0], width = dims.size() == 2 ? dims[1] : 1;
  const int col = dims.size() == 2 ? std::max(0, column) : 0;
  if (static_cast<uint64_t>(col) >= width) return fail("no such column");
  if (descr.size() < 3) return fail("unknown dtype " + descr);
  const char order = descr[0], kind = descr[1];
  if (order == '>') return fail("big-endian arrays aren't supported");
  const std::string unit = descr.substr(2);
  *out = NpyColumn{};
  // the data must be in the file: what the header says is never allocated before that is checked
  const std::streamoff data_at = f.tellg();
  f.seekg(0, std::ios::end);
  const std::streamoff file_end = f.tellg();
  f.seekg(data_at);
  if (data_at < 0 || file_end < data_at || !f) return fail("bad .npy header");
  const uint64_t avail = static_cast<uint64_t>(file_end - data_at);
  uint64_t item = 0;  // bytes per element
  const std::string count = kind == 'M' ? unit.substr(0, unit.find('[')) : unit;
  if (!Count(count, &item) || item == 0) return fail("unsupported dtype " + descr);
  const bool text = kind == 'U' || kind == 'S';
  if (kind == 'U' && !Mul(item, 4, &item)) return fail("unsupported dtype " + descr);
  const bool known = text || (kind == 'f' && (item == 2 || item == 4 || item == 8)) ||
                     ((kind == 'i' || kind == 'u') && (item == 1 || item == 2 || item == 4 || item == 8)) ||
                     (kind == 'b' && item == 1) || (kind == 'M' && item == 8);
  if (!known) return fail("unsupported dtype " + descr);
  uint64_t row_bytes = 0, need = 0;
  if (!Mul(item, width, &row_bytes) || !Mul(row_bytes, n, &need) || need > avail) return fail("the file is cut short");
  if (n > 0xFFFFFFFFull && text) return fail("at most 4,294,967,295 rows of text");
  if (text) {
    // fixed-width text: UTF-32 ('U') or bytes ('S', read as UTF-8), one dictionary entry a distinct value. Made into a
    // string a row, fifty million B / S took longer than the three number columns beside them together
    const uint64_t chars = kind == 'U' ? item / 4 : item;
    out->text = true;
    out->codes.resize(static_cast<size_t>(n));
    std::unordered_map<std::string, uint32_t, RawHash> seen;
    std::string key, last;
    uint32_t last_code = 0;
    bool have_last = false;
    const uint64_t chunk_rows = std::max<uint64_t>(1, (64ull << 20) / std::max<uint64_t>(row_bytes, 1));
    std::vector<char> buf;
    for (uint64_t r0 = 0; r0 < n; r0 += chunk_rows) {
      const uint64_t rows = std::min(chunk_rows, n - r0);
      buf.resize(static_cast<size_t>(rows * row_bytes));
      if (!f.read(buf.data(), static_cast<std::streamsize>(buf.size()))) return fail("the file is cut short");
      for (uint64_t r = 0; r < rows; ++r) {
        const char* at = buf.data() + static_cast<size_t>(r * row_bytes + static_cast<uint64_t>(col) * item);
        // the value's bytes up to its first zero character
        size_t len = 0;
        if (kind == 'S') {
          while (len < chars && at[len]) ++len;
        } else {
          for (uint64_t k = 0; k < chars; ++k, len += 4) {
            uint32_t cp;
            std::memcpy(&cp, at + k * 4, 4);
            if (!cp) break;
          }
        }
        if (have_last && last.size() == len && std::memcmp(last.data(), at, len) == 0) {  // runs of one value
          out->codes[static_cast<size_t>(r0 + r)] = last_code;
          continue;
        }
        key.assign(at, len);
        auto it = seen.find(key);
        if (it == seen.end()) {
          std::string s;
          if (kind == 'S') {
            s = key;
          } else {
            for (size_t k = 0; k < len; k += 4) {
              uint32_t cp;
              std::memcpy(&cp, key.data() + k, 4);
              Utf8(&s, cp);
            }
          }
          it = seen.emplace(key, static_cast<uint32_t>(out->dict.size())).first;
          out->dict.push_back(std::move(s));
        }
        last = key, last_code = it->second, have_last = true;
        out->codes[static_cast<size_t>(r0 + r)] = it->second;
      }
    }
    return true;
  }
  const size_t size = static_cast<size_t>(item);
  out->date = kind == 'M';
  int64_t tick_ns = 1'000'000'000;  // datetime64[unit]
  if (out->date) {
    const size_t lb = unit.find('['), rb = unit.find(']');
    const std::string u = lb == std::string::npos ? "s" : unit.substr(lb + 1, rb - lb - 1);
    tick_ns = u == "ns" ? 1 : u == "us" ? 1'000 : u == "ms" ? 1'000'000 : u == "s" ? 1'000'000'000 : u == "m" ? 60'000'000'000
            : u == "h" ? 3'600'000'000'000 : u == "D" ? 86'400'000'000'000 : 0;
    if (!tick_ns) return fail("unsupported dtype " + descr);
  }
  std::vector<uint8_t> raw(static_cast<size_t>(need));
  if (!f.read(reinterpret_cast<char*>(raw.data()), static_cast<std::streamsize>(raw.size()))) return fail("the file is cut short");
  const size_t stride = static_cast<size_t>(width) * size, off = static_cast<size_t>(col) * size;
  // the rows in blocks, on all cores
  constexpr size_t kBlock = 1 << 20;
  std::vector<size_t> blocks((static_cast<size_t>(n) + kBlock - 1) / kBlock);
  std::iota(blocks.begin(), blocks.end(), size_t{0});
  auto each_block = [&](auto&& fn) {
    std::for_each(std::execution::par, blocks.begin(), blocks.end(), [&](size_t b) {
      const size_t r0 = b * kBlock, r1 = std::min<size_t>(static_cast<size_t>(n), r0 + kBlock);
      fn(r0, r1);
    });
  };
  if (out->date && use == NpyUse::View) {
    // exact: the ticks themselves, and the fraction of a second they need
    out->tick_ns = tick_ns;
    out->ticks.resize(static_cast<size_t>(n));
    std::vector<int> need_digits(blocks.size(), 0);
    each_block([&](size_t r0, size_t r1) {
      int dg = 0;
      for (size_t r = r0; r < r1; ++r) {
        int64_t x;
        std::memcpy(&x, raw.data() + r * stride + off, 8);
        out->ticks[r] = x;
        if (dg == 9 || tick_ns >= 1'000'000'000 || x == std::numeric_limits<int64_t>::min()) continue;
        const int64_t per = 1'000'000'000 / tick_ns;  // ticks a second
        const int64_t frac = ((x % per) + per) % per * tick_ns;  // nanoseconds past the second
        const int d = frac == 0 ? 0 : frac % 1'000'000 == 0 ? 3 : frac % 1'000 == 0 ? 6 : 9;
        dg = std::max(dg, d);
      }
      need_digits[(r0 / kBlock)] = dg;
    });
    out->digits = need_digits.empty() ? 0 : *std::max_element(need_digits.begin(), need_digits.end());
    return true;
  }
  out->num.resize(static_cast<size_t>(n));
  const double nan = std::numeric_limits<double>::quiet_NaN();
  auto convert = [&](auto get) {
    each_block([&](size_t r0, size_t r1) {
      for (size_t r = r0; r < r1; ++r) out->num[r] = get(raw.data() + r * stride + off);
    });
  };
  auto as = [](auto zero) {
    return [](const uint8_t* p) {
      decltype(zero) x;
      std::memcpy(&x, p, sizeof(x));
      return static_cast<double>(x);
    };
  };
  if (kind == 'M') {
    const double scale = static_cast<double>(tick_ns) * 1e-9;
    convert([&](const uint8_t* p) {
      int64_t x;
      std::memcpy(&x, p, 8);
      return x == std::numeric_limits<int64_t>::min() ? nan : static_cast<double>(x) * scale;
    });
    // naive datetime64 holds the wall-clock time: the plot's time axis shows local time, as yc.plot does for naive
    // times (shown as UTC, 08:45 was 16:45 in Taipei)
    LocalTime local;
    for (double& v : out->num) v = local(v);
  } else if (kind == 'f' && size == 8) {
    convert(as(double{}));
  } else if (kind == 'f' && size == 4) {
    convert(as(float{}));
  } else if (kind == 'f' && size == 2) {
    convert([](const uint8_t* p) {
      uint16_t x;
      std::memcpy(&x, p, 2);
      return Half(x);
    });
  } else if (kind == 'i' && size == 8) {
    convert(as(int64_t{}));
  } else if (kind == 'i' && size == 4) {
    convert(as(int32_t{}));
  } else if (kind == 'i' && size == 2) {
    convert(as(int16_t{}));
  } else if (kind == 'i' && size == 1) {
    convert(as(int8_t{}));
  } else if (kind == 'u' && size == 8) {
    convert(as(uint64_t{}));
  } else if (kind == 'u' && size == 4) {
    convert(as(uint32_t{}));
  } else if (kind == 'u' && size == 2) {
    convert(as(uint16_t{}));
  } else if (kind == 'u' && size == 1) {
    convert(as(uint8_t{}));
  } else if (kind == 'b') {
    convert([](const uint8_t* p) { return *p ? 1.0 : 0.0; });
  } else {
    return fail("unsupported dtype " + descr);
  }
  return true;
}

}  // namespace

}  // namespace yc::app
