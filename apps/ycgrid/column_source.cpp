// SPDX-License-Identifier: Apache-2.0
// column_source.cpp - see column_source.h.
#include "column_source.h"

#include "app_state.h"  // FromUtf8, windows.h

#include <algorithm>
#include <cmath>
#include <cstring>
#include <execution>
#include <thread>
#include <limits>
#include <string_view>
#include <unordered_map>
#include <vector>

namespace yc::app {

namespace cv = engine::cols;
using io::MV;

namespace {

// a read-only view of a file or of a named section, closed when the last column using it goes
struct Mapping {
  HANDLE file = INVALID_HANDLE_VALUE, map = nullptr;
  const uint8_t* base = nullptr;
  uint64_t size = 0;
  ~Mapping() {
    if (base) ::UnmapViewOfFile(base);
    if (map) ::CloseHandle(map);
    if (file != INVALID_HANDLE_VALUE) ::CloseHandle(file);
  }
};

std::shared_ptr<Mapping> MapFile(const std::wstring& path, std::string* why) {
  auto m = std::make_shared<Mapping>();
  // shared for deleting: a script that removes its column files once the view opened isn't refused
  m->file = ::CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE, nullptr, OPEN_EXISTING,
                          FILE_ATTRIBUTE_NORMAL, nullptr);
  if (m->file == INVALID_HANDLE_VALUE) {
    *why = "can't open the file";
    return nullptr;
  }
  LARGE_INTEGER sz{};
  if (!::GetFileSizeEx(m->file, &sz) || sz.QuadPart <= 0) {
    *why = "the file is empty";
    return nullptr;
  }
  m->size = static_cast<uint64_t>(sz.QuadPart);
  m->map = ::CreateFileMappingW(m->file, nullptr, PAGE_READONLY, 0, 0, nullptr);
  if (!m->map || !(m->base = static_cast<const uint8_t*>(::MapViewOfFile(m->map, FILE_MAP_READ, 0, 0, 0)))) {
    *why = "can't map the file into memory";
    return nullptr;
  }
  return m;
}

std::shared_ptr<Mapping> MapSection(const std::wstring& name, uint64_t size, std::string* why) {
  auto m = std::make_shared<Mapping>();
  m->map = ::OpenFileMappingW(FILE_MAP_READ, FALSE, name.c_str());
  if (!m->map || !(m->base = static_cast<const uint8_t*>(::MapViewOfFile(m->map, FILE_MAP_READ, 0, 0, 0)))) {
    *why = "the shared memory with the columns is gone";
    return nullptr;
  }
  MEMORY_BASIC_INFORMATION mi{};
  if (!::VirtualQuery(m->base, &mi, sizeof(mi)) || mi.RegionSize < size) {
    *why = "the shared memory is smaller than its columns";
    return nullptr;
  }
  m->size = size;
  return m;
}

// [offset, offset + bytes) inside the mapping, without overflowing
bool Inside(const Mapping& m, uint64_t offset, uint64_t bytes) { return offset <= m.size && bytes <= m.size - offset; }

bool Mul(uint64_t a, uint64_t b, uint64_t* out) {
  if (a && b > std::numeric_limits<uint64_t>::max() / a) return false;
  *out = a * b;
  return true;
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

struct RawHash {
  size_t operator()(std::string_view s) const noexcept {  // FNV-1a: short keys (B, S, a ticker)
    uint64_t h = 1469598103934665603ull;
    for (unsigned char c : s) h = (h ^ c) * 1099511628211ull;
    return static_cast<size_t>(h);
  }
};

// fixed-width text (numpy 'U': UTF-32, 'S': bytes) as a dictionary, one entry a distinct value, in order of first
// appearance. Each part of the rows builds a dictionary of its own on its own core, then they are joined in order
void EncodeText(const uint8_t* base, uint64_t n, uint64_t stride, uint64_t item, char kind, cv::Column* c) {
  auto codes = std::make_shared<std::vector<int32_t>>(static_cast<size_t>(n));
  const size_t parts = std::max<size_t>(1, std::min<size_t>(std::thread::hardware_concurrency(), static_cast<size_t>(n / 65536) + 1));
  const uint64_t chunk = (n + parts - 1) / parts;
  struct Part {
    std::vector<std::string> keys;  // raw bytes, in order of first appearance in the part
  };
  std::vector<Part> part(parts);
  std::vector<size_t> ids(parts);
  for (size_t i = 0; i < parts; ++i) ids[i] = i;
  auto raw_len = [&](const char* at) {
    size_t len = 0;
    if (kind == 'S') {
      while (len < item && at[len]) ++len;
    } else {
      for (; len + 4 <= item; len += 4) {
        uint32_t cp;
        std::memcpy(&cp, at + len, 4);
        if (!cp) break;
      }
    }
    return len;
  };
  std::for_each(std::execution::par, ids.begin(), ids.end(), [&](size_t pi) {
    std::unordered_map<std::string, int32_t, RawHash> seen;
    std::string key, last;
    int32_t last_code = -1;
    const uint64_t r1 = std::min(n, (pi + 1) * chunk);
    for (uint64_t r = pi * chunk; r < r1; ++r) {
      const char* at = reinterpret_cast<const char*>(base + r * stride);
      const size_t len = raw_len(at);
      if (last_code >= 0 && last.size() == len && std::memcmp(last.data(), at, len) == 0) {  // runs of one value
        (*codes)[static_cast<size_t>(r)] = last_code;
        continue;
      }
      key.assign(at, len);
      auto it = seen.find(key);
      if (it == seen.end()) {
        it = seen.emplace(key, static_cast<int32_t>(part[pi].keys.size())).first;
        part[pi].keys.push_back(key);
      }
      last = key, last_code = it->second;
      (*codes)[static_cast<size_t>(r)] = it->second;
    }
  });
  // the parts' dictionaries joined in order, each part's codes moved to the joined ones
  std::unordered_map<std::string, int32_t, RawHash> all;
  std::vector<std::vector<int32_t>> remap(parts);
  std::vector<std::string> raw;
  for (size_t pi = 0; pi < parts; ++pi) {
    for (const std::string& k : part[pi].keys) {
      auto [it, added] = all.emplace(k, static_cast<int32_t>(raw.size()));
      if (added) raw.push_back(k);
      remap[pi].push_back(it->second);
    }
  }
  std::for_each(std::execution::par, ids.begin(), ids.end(), [&](size_t pi) {
    const uint64_t r1 = std::min(n, (pi + 1) * chunk);
    const std::vector<int32_t>& m = remap[pi];
    for (uint64_t r = pi * chunk; r < r1; ++r) (*codes)[static_cast<size_t>(r)] = m[static_cast<size_t>((*codes)[static_cast<size_t>(r)])];
  });
  c->dict.reserve(raw.size());
  for (const std::string& k : raw) {
    if (kind == 'S') {
      c->dict.push_back(k);
      continue;
    }
    std::string s;
    for (size_t i = 0; i + 4 <= k.size(); i += 4) {
      uint32_t cp;
      std::memcpy(&cp, k.data() + i, 4);
      Utf8(&s, cp);
    }
    c->dict.push_back(std::move(s));
  }
  c->type = cv::Type::Dict;
  c->data = codes->data();
  c->owner = codes;
}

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

int64_t TickNs(const std::string& unit) {  // datetime64's unit
  return unit == "ns" ? 1 : unit == "us" ? 1'000 : unit == "ms" ? 1'000'000 : unit == "s" ? 1'000'000'000 : unit == "m" ? 60'000'000'000
       : unit == "h" ? 3'600'000'000'000 : unit == "D" ? 86'400'000'000'000 : 0;
}

double Half(uint16_t h) {  // IEEE 754 half precision (numpy float16)
  const int e = (h >> 10) & 0x1F, m = h & 0x3FF;
  const double sign = (h & 0x8000) ? -1.0 : 1.0;
  if (e == 0) return sign * std::ldexp(m, -24);
  if (e == 31) return m ? std::numeric_limits<double>::quiet_NaN() : sign * std::numeric_limits<double>::infinity();
  return sign * std::ldexp(m + 1024, e - 25);
}

}  // namespace

bool MapNpyColumn(const std::wstring& path, int column, cv::Column* out, std::string* why) {
  auto m = MapFile(path, why);
  if (!m) return false;
  auto fail = [&](const std::string& w) {
    *why = w;
    return false;
  };
  const uint8_t* p = m->base;
  if (m->size < 10 || std::memcmp(p, "\x93NUMPY", 6) != 0) return fail("not a .npy file");
  uint64_t hlen = 0, hstart = 0;
  if (p[6] == 1) {
    hlen = static_cast<uint64_t>(p[8]) | (static_cast<uint64_t>(p[9]) << 8), hstart = 10;
  } else {
    if (m->size < 12) return fail("bad .npy header");
    uint32_t h32;
    std::memcpy(&h32, p + 8, 4);
    hlen = h32, hstart = 12;
  }
  if (hlen > (1u << 20) || !Inside(*m, hstart, hlen)) return fail("bad .npy header");
  const std::string h(reinterpret_cast<const char*>(p + hstart), static_cast<size_t>(hlen));
  const std::string descr = Field(h, "descr"), shape = Field(h, "shape"), fortran = Field(h, "fortran_order");
  if (fortran.find("True") != std::string::npos) return fail("Fortran-order arrays aren't supported (use np.ascontiguousarray)");
  std::vector<uint64_t> dims;
  for (size_t i = 0; i < shape.size();) {
    while (i < shape.size() && (shape[i] < '0' || shape[i] > '9')) ++i;
    if (i >= shape.size()) break;
    uint64_t v = 0;
    while (i < shape.size() && shape[i] >= '0' && shape[i] <= '9' && v < (1ull << 60)) v = v * 10 + static_cast<uint64_t>(shape[i++] - '0');
    dims.push_back(v);
  }
  if (dims.empty() || dims.size() > 2) return fail("only 1-D and 2-D arrays are supported");
  const uint64_t n = dims[0], width = dims.size() == 2 ? dims[1] : 1;
  const uint64_t col = dims.size() == 2 ? static_cast<uint64_t>(std::max(0, column)) : 0;
  if (col >= width) return fail("no such column");
  if (descr.size() < 3 || descr[0] == '>') return fail(descr.size() >= 3 ? "big-endian arrays aren't supported" : "unknown dtype " + descr);
  const char kind = descr[1];
  std::string unit = descr.substr(2), count = unit;
  if (kind == 'M') {
    const size_t lb = unit.find('['), rb = unit.find(']');
    count = unit.substr(0, lb);
    unit = lb == std::string::npos ? "s" : unit.substr(lb + 1, rb - lb - 1);
  }
  uint64_t item = 0;
  for (char ch : count) {
    if (ch < '0' || ch > '9' || item > (1ull << 32)) return fail("unsupported dtype " + descr);
    item = item * 10 + static_cast<uint64_t>(ch - '0');
  }
  if (count.empty() || item == 0) return fail("unsupported dtype " + descr);
  if (kind == 'U' && !Mul(item, 4, &item)) return fail("unsupported dtype " + descr);
  uint64_t stride = 0, need = 0;
  if (!Mul(item, width, &stride) || !Mul(stride, n, &need)) return fail("the file is cut short");
  const uint64_t at = hstart + hlen;
  if (!Inside(*m, at, need)) return fail("the file is cut short");
  out->rows = static_cast<size_t>(n);
  const uint8_t* base = p + at + col * item;
  if (kind == 'U' || kind == 'S') {
    EncodeText(base, n, stride, item, kind, out);
    return true;
  }
  cv::Type t;
  if (kind == 'f' && item == 8) t = cv::Type::F64;
  else if (kind == 'f' && (item == 4 || item == 2)) t = cv::Type::F32;
  else if (kind == 'i' && item == 1) t = cv::Type::I8;
  else if (kind == 'i' && item == 2) t = cv::Type::I16;
  else if (kind == 'i' && item == 4) t = cv::Type::I32;
  else if (kind == 'i' && item == 8) t = cv::Type::I64;
  else if (kind == 'u' && item == 1) t = cv::Type::U8;
  else if (kind == 'u' && item == 2) t = cv::Type::U16;
  else if (kind == 'u' && item == 4) t = cv::Type::U32;
  else if (kind == 'u' && item == 8) t = cv::Type::U64;
  else if (kind == 'b' && item == 1) t = cv::Type::Bool;
  else if (kind == 'M' && item == 8 && TickNs(unit)) t = cv::Type::Time, out->tick_ns = TickNs(unit);
  else return fail("unsupported dtype " + descr);
  out->type = t;
  if (kind == 'f' && item == 2) {  // float16: widened once
    auto v = std::make_shared<std::vector<float>>(static_cast<size_t>(n));
    for (uint64_t r = 0; r < n; ++r) {
      uint16_t x;
      std::memcpy(&x, base + r * stride, 2);
      (*v)[static_cast<size_t>(r)] = static_cast<float>(Half(x));
    }
    out->data = v->data(), out->owner = v;
    return true;
  }
  if (width != 1 || reinterpret_cast<uintptr_t>(base) % item != 0) {  // a column of a 2-D array, or misaligned: copied
    auto v = std::make_shared<std::vector<uint8_t>>(static_cast<size_t>(n * item));
    for (uint64_t r = 0; r < n; ++r) std::memcpy(v->data() + r * item, base + r * stride, static_cast<size_t>(item));
    out->data = v->data(), out->owner = v;
    return true;
  }
  out->data = base;  // read where it is: nothing copied
  out->owner = m;
  return true;
}

std::shared_ptr<cv::Table> LoadViewTable(const MV& p, std::string* why) {
  auto t = std::make_shared<cv::Table>();
  const MV* cols = p.Get("columns");
  if (!cols || cols->a.empty()) {
    *why = "No columns";
    return nullptr;
  }
  std::shared_ptr<Mapping> shm;
  if (const std::string name = p.GetStr("shm"); !name.empty()) {
    const int64_t size = p.GetInt("size", 0);
    if (size <= 0 || !(shm = MapSection(FromUtf8(name), static_cast<uint64_t>(size), why))) {
      if (why->empty()) *why = "bad shared memory size";
      return nullptr;
    }
  }
  for (const MV& d : cols->a) {
    cv::Column c;
    c.name = d.GetStr("name");
    auto fail = [&](const std::string& w) {
      *why = c.name + ": " + w;
      return nullptr;
    };
    if (const std::string path = d.GetStr("path"); !path.empty()) {
      if (!MapNpyColumn(FromUtf8(path), static_cast<int>(d.GetInt("column", -1)), &c, why)) return fail(*why);
    } else {
      if (!shm) return fail("no data");
      static const std::pair<const char*, std::pair<cv::Type, uint64_t>> kTypes[] = {
          {"i1", {cv::Type::I8, 1}},  {"i2", {cv::Type::I16, 2}}, {"i4", {cv::Type::I32, 4}}, {"i8", {cv::Type::I64, 8}},
          {"u1", {cv::Type::U8, 1}},  {"u2", {cv::Type::U16, 2}}, {"u4", {cv::Type::U32, 4}}, {"u8", {cv::Type::U64, 8}},
          {"f4", {cv::Type::F32, 4}}, {"f8", {cv::Type::F64, 8}}, {"b1", {cv::Type::Bool, 1}}, {"time", {cv::Type::Time, 8}},
          {"dict", {cv::Type::Dict, 4}}};
      const std::string type = d.GetStr("type");
      const auto* k = std::find_if(std::begin(kTypes), std::end(kTypes), [&](const auto& e) { return type == e.first; });
      if (k == std::end(kTypes)) return fail("unknown type " + type);
      c.type = k->second.first;
      const int64_t rows = d.GetInt("rows", -1), off = d.GetInt("offset", -1);
      uint64_t bytes = 0;
      if (rows < 0 || off < 0 || !Mul(static_cast<uint64_t>(rows), k->second.second, &bytes) || !Inside(*shm, static_cast<uint64_t>(off), bytes) ||
          static_cast<uint64_t>(off) % k->second.second)
        return fail("its data lie outside the shared memory");
      c.rows = static_cast<size_t>(rows);
      c.data = shm->base + off;
      if (const int64_t v = d.GetInt("valid", -1); v >= 0) {
        if (!Inside(*shm, static_cast<uint64_t>(v), (static_cast<uint64_t>(rows) + 7) / 8)) return fail("its validity lies outside the shared memory");
        c.valid = shm->base + v;
      }
      if (c.type == cv::Type::Time) {
        c.tick_ns = d.GetInt("tick_ns", 1);
        if (c.tick_ns <= 0 || (c.tick_ns < 1'000'000'000 && 1'000'000'000 % c.tick_ns) || (c.tick_ns > 1'000'000'000 && c.tick_ns % 1'000'000'000))
          return fail("bad time unit");
      }
      if (c.type == cv::Type::Dict) {
        // the texts: count + 1 offsets (uint64) into UTF-8 bytes
        const int64_t n = d.GetInt("dict_count", -1), oo = d.GetInt("dict_offsets", -1), od = d.GetInt("dict_data", -1), nd = d.GetInt("dict_bytes", -1);
        uint64_t ob = 0;
        if (n < 0 || n > 0x7FFFFFFF || oo < 0 || od < 0 || nd < 0 || !Mul(static_cast<uint64_t>(n) + 1, 8, &ob) || !Inside(*shm, static_cast<uint64_t>(oo), ob) ||
            !Inside(*shm, static_cast<uint64_t>(od), static_cast<uint64_t>(nd)) || static_cast<uint64_t>(oo) % 8)
          return fail("its texts lie outside the shared memory");
        const uint64_t* o = reinterpret_cast<const uint64_t*>(shm->base + oo);
        const char* txt = reinterpret_cast<const char*>(shm->base + od);
        c.dict.reserve(static_cast<size_t>(n));
        for (int64_t i = 0; i < n; ++i) {
          if (o[i] > o[i + 1] || o[i + 1] > static_cast<uint64_t>(nd)) return fail("bad text offsets");
          c.dict.emplace_back(txt + o[i], static_cast<size_t>(o[i + 1] - o[i]));
        }
      }
      c.owner = shm;
    }
    if (!cv::Prepare(&c, why)) return fail(*why);
    if (!t->cols.empty() && c.rows != t->rows) return fail("has " + std::to_string(c.rows) + " rows, the others " + std::to_string(t->rows));
    t->rows = c.rows;
    t->cols.push_back(std::move(c));
  }
  return t;
}

}  // namespace yc::app
