// SPDX-License-Identifier: Apache-2.0
// Damaged files, in-process. A workbook file that isn't what the program wrote (cut short by a failed copy, changed by
// a disk or a sync error, written by another program, or made to do harm) opens as an error or as a workbook: it never
// ends the process, hangs or takes all the memory. Thousands of changed copies a second of every seed file:
//   .ycg   a change inside a chunk's contents, with the checksums made right again so the change reaches the readers
//          (a file whose checksum fails is refused at once; the unit tests hold that)
//   .xlsx  a change inside one of its XML parts, zipped again, or a change of the zip's own bytes
//   .csv   changed bytes
// What opens is then used as the program uses it: calculated (a Document), dumped, saved as .ycg and as an Excel copy.
//
//   yc_open_fuzz [--seconds N] [--seed S] [--only I] [--out DIR] [--verbose] [--wait N] FILE_OR_FOLDER...
// Change I of seed S is always the same change. A run writes the number it is at into <out>/open_fuzz_<S>.state, so a
// run that died (a crash has no last word) is done again with --seed S --only I, under a debugger or in the
// AddressSanitizer build (scripts\build.cmd asan), which also sees the reads outside memory that don't crash.
// --wait N: N seconds before the first change, for scripts\crash_stack.py <pid> <folder of the .pdb> to attach.
#include "../no_dialogs.h"
#include "engine/document.h"
#include "io/content_dump.h"
#include "io/csv.h"
#include "io/msgpack.h"
#include "io/xlsx.h"
#include "io/ycg.h"

#include <algorithm>
#include <atomic>
#include <chrono>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <filesystem>
#include <fstream>
#include <string>
#include <thread>
#include <vector>

#ifdef _WIN32
#include <windows.h>
#include <psapi.h>
#endif

namespace engine = yc::engine;
namespace model = yc::model;
namespace io = yc::io;

namespace {

bool g_verbose = false;
std::string g_out_dir = ".";
std::atomic<int64_t> g_since{0};  // steady-clock ms when the running change began, 0 between changes
std::atomic<uint64_t> g_seed{0}, g_index{0};
std::string g_what;  // the running change in words (read by the watchdog when it is stuck)

int64_t NowMs() {
  return std::chrono::duration_cast<std::chrono::milliseconds>(std::chrono::steady_clock::now().time_since_epoch()).count();
}

uint64_t MemoryBytes() {
#ifdef _WIN32
  PROCESS_MEMORY_COUNTERS_EX pmc{};
  if (GetProcessMemoryInfo(GetCurrentProcess(), reinterpret_cast<PROCESS_MEMORY_COUNTERS*>(&pmc), sizeof pmc)) return pmc.PrivateUsage;
#endif
  return 0;
}

// a change that never ends, or takes all the memory, never returns to be reported: this thread says which and ends
void StartWatchdog() {
  std::thread([] {
    for (;;) {
      std::this_thread::sleep_for(std::chrono::milliseconds(200));
      const int64_t since = g_since.load();
      if (!since) continue;
      const bool stuck = NowMs() - since >= 20'000;
      const bool huge = MemoryBytes() > (uint64_t{4} << 30);
      if (!stuck && !huge) continue;
      std::printf("FAILED: seed %llu change %llu %s\n  again: yc_open_fuzz --seed %llu --only %llu --verbose <the same files>\n",
                  static_cast<unsigned long long>(g_seed.load()), static_cast<unsigned long long>(g_index.load()),
                  stuck ? "has run for more than 20 s" : "holds more than 4 GB", static_cast<unsigned long long>(g_seed.load()),
                  static_cast<unsigned long long>(g_index.load()));
      std::fflush(stdout);
      std::_Exit(1);
    }
  }).detach();
}

// SplitMix64: change I of seed S draws the same numbers on every machine
struct Rng {
  uint64_t s;
  uint64_t operator()() {
    uint64_t z = (s += 0x9E3779B97F4A7C15ull);
    z = (z ^ (z >> 30)) * 0xBF58476D1CE4E5B9ull;
    z = (z ^ (z >> 27)) * 0x94D049BB133111EBull;
    return z ^ (z >> 31);
  }
  size_t Below(size_t n) { return n ? static_cast<size_t>((*this)() % n) : 0; }
};

struct Chunk {
  uint32_t fourcc = 0;
  uint16_t version = 0, flags = 0;
  std::string data;
};

struct Seed {
  enum Kind { kYcg, kXlsx, kCsv } kind = kYcg;
  std::string name;
  std::string head;  // .ycg: the first 28 bytes of its header (magic, versions, feature bits)
  std::vector<Chunk> chunks;  // .ycg, stored uncompressed
  std::vector<io::ZipEntry> parts;  // .xlsx
  std::string bytes;  // .xlsx (the zip itself) and .csv
};

uint64_t GetLE(std::string_view b, size_t at, int n) {
  uint64_t v = 0;
  for (int i = 0; i < n; ++i) v |= uint64_t{static_cast<uint8_t>(b[at + static_cast<size_t>(i)])} << (8 * i);
  return v;
}
void PutLE(std::string& b, uint64_t v, int n) {
  for (int i = 0; i < n; ++i) b += static_cast<char>((v >> (8 * i)) & 0xFF);
}

// a .ycg as its writer lays it out (docs/ycg-format.md): header, the chunks' contents, the directory, each with its
// checksum, so the readers get the changed contents instead of a refusal
std::string YcgBytes(const std::string& head, const std::vector<Chunk>& chunks) {
  std::string body(48, '\0');
  std::string dir;
  for (const Chunk& c : chunks) {
    PutLE(dir, c.fourcc, 4), PutLE(dir, c.version, 2), PutLE(dir, c.flags, 2);
    PutLE(dir, body.size(), 8), PutLE(dir, c.data.size(), 8), PutLE(dir, c.data.size(), 8);
    PutLE(dir, 0, 4);  // not compressed, three reserved bytes
    PutLE(dir, io::Crc32c(c.data.data(), c.data.size()), 4);
    body += c.data;
  }
  const uint64_t dir_offset = body.size();
  PutLE(dir, io::Crc32c(dir.data(), dir.size()), 4);
  body += dir;
  std::string h = head.substr(0, 28);
  PutLE(h, chunks.size(), 4), PutLE(h, dir_offset, 8), PutLE(h, 0, 4);
  PutLE(h, io::Crc32c(h.data(), h.size()), 4);
  body.replace(0, 48, h);
  return body;
}

bool SplitYcg(const std::string& bytes, Seed* s) {
  if (bytes.size() < 52 || bytes.compare(0, 4, "YCG1") != 0) return false;
  const uint32_t count = static_cast<uint32_t>(GetLE(bytes, 28, 4));
  const uint64_t dir = GetLE(bytes, 32, 8);
  if (dir > bytes.size() || uint64_t{count} * 40 + 4 > bytes.size() - dir) return false;
  s->head = bytes.substr(0, 28);
  for (uint32_t i = 0; i < count; ++i) {
    const size_t at = static_cast<size_t>(dir) + size_t{i} * 40;
    Chunk c;
    c.fourcc = static_cast<uint32_t>(GetLE(bytes, at, 4));
    c.version = static_cast<uint16_t>(GetLE(bytes, at + 4, 2));
    c.flags = static_cast<uint16_t>(GetLE(bytes, at + 6, 2));
    const uint64_t off = GetLE(bytes, at + 8, 8), stored = GetLE(bytes, at + 16, 8);
    if (bytes[at + 32] != 0 || off > dir || stored > dir - off) return false;
    c.data = bytes.substr(static_cast<size_t>(off), static_cast<size_t>(stored));
    s->chunks.push_back(std::move(c));
  }
  return true;
}

// where a msgpack chunk's integers, counts and texts are, so a change can keep the structure and give a reader a
// value it didn't expect (an index past the end, a count of four billion, a text of nothing)
struct Spots {
  std::vector<std::pair<size_t, size_t>> ints, counts, texts;
};
void Walk(std::string_view d, io::MsgReader& r, Spots* s, int depth) {
  if (depth > 64 || r.AtEnd()) return;
  const size_t at = r.pos();
  switch (r.Peek()) {
    case io::MsgType::Array:
    case io::MsgType::Map: {
      const bool map = r.Peek() == io::MsgType::Map;
      uint32_t n = 0;
      if (!(map ? r.Map(&n) : r.Array(&n))) return;
      s->counts.emplace_back(at, r.pos());
      for (uint64_t i = 0, m = map ? uint64_t{n} * 2 : n; i < m && !r.AtEnd(); ++i) {
        const size_t before = r.pos();
        Walk(d, r, s, depth + 1);
        if (r.pos() == before) return;
      }
      break;
    }
    case io::MsgType::Int:
    case io::MsgType::UInt: {
      int64_t v;
      uint64_t u;
      if (!r.Int(&v) && !r.UInt(&u)) return;
      s->ints.emplace_back(at, r.pos());
      break;
    }
    case io::MsgType::Str: {
      std::string_view v;
      if (!r.StrView(&v)) return;
      s->texts.emplace_back(at, r.pos());
      break;
    }
    default:
      if (!r.Skip()) return;
  }
}

const char* const kBig[] = {
    "\xdd\xff\xff\xff\xff",  // an array of four billion
    "\xdf\xff\xff\xff\xff",  // a map of four billion
    "\xdb\x7f\xff\xff\xff",  // a text of 2 GB
    "\xc6\xff\xff\xff\xff",  // a binary of 4 GB
    "\xcf\xff\xff\xff\xff\xff\xff\xff\xff",  // the largest unsigned
    "\xd3\x80\x00\x00\x00\x00\x00\x00\x00",  // the smallest signed
    "\xcb\x7f\xf8\x00\x00\x00\x00\x00\x00",  // NaN
    "\xcb\x7f\xf0\x00\x00\x00\x00\x00\x00",  // infinity
    "\xff\xff\xff\xff\xff\xff\xff\xff\xff\x01",  // the largest varint
    "\x80\x80\x80\x80\x10",  // a varint of 2^32
    "\xff\xff\xff\xff\x0f",  // a varint of 2^32 - 1
};
const size_t kBigSize[] = {5, 5, 5, 5, 9, 9, 9, 9, 10, 5, 5};
const int64_t kInts[] = {0,        1,         -1,         2,           127,         128,        255,        256,          32767,
                         65535,    65536,     1048575,    1048576,     16383,       16384,      2147483647, 4294967295ll, 4294967296ll,
                         -2147483648ll, 9007199254740993ll, INT64_MAX, INT64_MIN, -2, 100, 1000, 100000};

std::string Encoded(int64_t v) {
  io::MsgWriter w;
  w.Int(v);
  return w.buf();
}

// one change of a chunk's contents; returns what it did
std::string ChangeBytes(std::string& d, Rng& rng, bool msgpack, const std::vector<Chunk>& all) {
  if (d.empty()) {
    d = std::string(kBig[rng.Below(std::size(kBig))], kBigSize[0]);
    return "filled an empty one";
  }
  const size_t at = rng.Below(d.size());
  size_t how = rng.Below(msgpack ? 13 : 9);
  if (how >= 9) {  // the structure kept: an integer, a count or a text replaced
    Spots sp;
    io::MsgReader r(d);
    while (!r.AtEnd()) {
      const size_t before = r.pos();
      Walk(d, r, &sp, 0);
      if (r.pos() == before) break;
    }
    if (how == 9 || how == 12) {
      if (sp.ints.empty()) how = 1;
      else {
        const auto [a, b] = sp.ints[rng.Below(sp.ints.size())];
        const int64_t v = kInts[rng.Below(std::size(kInts))];
        d.replace(a, b - a, Encoded(v));
        return "integer at " + std::to_string(a) + " = " + std::to_string(v);
      }
    } else if (how == 10) {
      if (sp.counts.empty()) how = 1;
      else {
        const auto [a, b] = sp.counts[rng.Below(sp.counts.size())];
        static const uint32_t kCounts[] = {0, 1, 2, 15, 16, 17, 65535, 65536, 0x7FFFFFFF, 0xFFFFFFFF};
        const uint32_t n = kCounts[rng.Below(std::size(kCounts))];
        const bool map = (static_cast<uint8_t>(d[a]) & 0xF0) == 0x80 || static_cast<uint8_t>(d[a]) == 0xDE || static_cast<uint8_t>(d[a]) == 0xDF;
        io::MsgWriter w;
        map ? w.Map(n) : w.Array(n);
        d.replace(a, b - a, w.buf());
        return std::string(map ? "map" : "array") + " at " + std::to_string(a) + " of " + std::to_string(n);
      }
    } else {
      if (sp.texts.empty()) how = 1;
      else {
        const auto [a, b] = sp.texts[rng.Below(sp.texts.size())];
        static const char* const kTexts[] = {"", "=", "=A1", "=#REF!", "=XFD1048576", "=A1:XFD1048576", "=SUM(", "'", "\xff\xfe", "A", "[", "=[1]!A1",
                                             "=Sheet1!A1", "0", "-1", "1E308", "=LAMBDA(x,x)(1)", "=A1#", "=1/0", "\xed\xa0\x80"};
        io::MsgWriter w;
        const size_t k = rng.Below(std::size(kTexts) + 2);
        if (k < std::size(kTexts)) w.Str(kTexts[k]);
        else w.Str(std::string(k == std::size(kTexts) ? 40000 : 300, k == std::size(kTexts) ? 'x' : '('));
        d.replace(a, b - a, w.buf());
        return "text at " + std::to_string(a) + " replaced (" + std::to_string(k) + ")";
      }
    }
  }
  switch (how) {
    case 0:
      d.resize(at);
      return "cut at " + std::to_string(at);
    case 1: {
      static const uint8_t kBytes[] = {0x00, 0x01, 0x7F, 0x80, 0xFF, 0xC0, 0xC2, 0xC3, 0xC4, 0xCA, 0xCB, 0xCC, 0xCF, 0xD0, 0xD3, 0xD9, 0xDC, 0xDD, 0xDE, 0xDF, 0x90, 0x9F, 0x8F, 0xA0, 0xBF, 0xE0};
      const uint8_t v = rng.Below(3) ? kBytes[rng.Below(std::size(kBytes))] : static_cast<uint8_t>(rng());
      d[at] = static_cast<char>(v);
      return "byte " + std::to_string(at) + " = " + std::to_string(v);
    }
    case 2: {
      const size_t k = rng.Below(std::size(kBig));
      d.insert(at, kBig[k], kBigSize[k]);
      return "large value " + std::to_string(k) + " put in at " + std::to_string(at);
    }
    case 3: {
      const size_t k = rng.Below(std::size(kBig));
      d.replace(at, std::min(kBigSize[k], d.size() - at), kBig[k], kBigSize[k]);
      return "large value " + std::to_string(k) + " written over " + std::to_string(at);
    }
    case 4: {
      const size_t n = std::min<size_t>(d.size() - at, 1 + rng.Below(64));
      d.insert(at, d.substr(at, n));
      return std::to_string(n) + " bytes at " + std::to_string(at) + " repeated";
    }
    case 5: {
      const size_t n = std::min<size_t>(d.size() - at, 1 + rng.Below(64));
      d.erase(at, n);
      return std::to_string(n) + " bytes at " + std::to_string(at) + " taken out";
    }
    case 6:
      d[at] = static_cast<char>(static_cast<uint8_t>(d[at]) ^ (1u << rng.Below(8)));
      return "a bit of byte " + std::to_string(at) + " turned";
    case 7:
      d[at] = static_cast<char>(static_cast<uint8_t>(d[at]) + (rng.Below(2) ? 1 : 0xFF));
      return "byte " + std::to_string(at) + " one up or down";
    default: {
      const Chunk& from = all[rng.Below(all.size())];
      if (from.data.empty()) return "nothing";
      const size_t a = rng.Below(from.data.size()), n = std::min<size_t>(from.data.size() - a, 1 + rng.Below(128));
      d.insert(at, from.data, a, n);
      return std::to_string(n) + " bytes of another chunk put in at " + std::to_string(at);
    }
  }
}

std::string FourCCText(uint32_t f) {
  std::string s;
  for (int i = 0; i < 4; ++i) s += static_cast<char>((f >> (8 * i)) & 0xFF);
  return s;
}

std::string ChangeYcg(const Seed& seed, Rng& rng, std::string* what) {
  std::vector<Chunk> chunks = seed.chunks;
  const size_t steps = 1 + rng.Below(3);
  for (size_t k = 0; k < steps && !chunks.empty(); ++k) {
    // a chunk at random, half the time by its size: the small ones (the workbook's own, the names) get their turns
    size_t i = rng.Below(chunks.size());
    if (rng.Below(2)) {
      size_t total = 0;
      for (const Chunk& c : chunks) total += c.data.size() + 1;
      size_t pick = rng.Below(total);
      for (i = 0; i + 1 < chunks.size() && pick > chunks[i].data.size(); ++i) pick -= chunks[i].data.size() + 1;
    }
    Chunk& c = chunks[i];
    const std::string name = FourCCText(c.fourcc);
    const size_t whole = rng.Below(40);
    if (whole == 0) {
      *what += name + " left out; ";
      chunks.erase(chunks.begin() + static_cast<std::ptrdiff_t>(i));
    } else if (whole == 1) {
      *what += name + " twice; ";
      chunks.insert(chunks.begin() + static_cast<std::ptrdiff_t>(i), Chunk(c));
    } else if (whole == 2) {
      const size_t j = rng.Below(chunks.size());
      *what += name + " and " + FourCCText(chunks[j].fourcc) + " change places; ";
      std::swap(chunks[i], chunks[j]);
    } else if (whole == 3) {
      c.version = static_cast<uint16_t>(rng.Below(2) ? c.version + 1 : 0xFFFF);
      *what += name + " of version " + std::to_string(c.version) + "; ";
    } else {
      *what += name + ": " + ChangeBytes(c.data, rng, c.fourcc != io::FourCC("CELL"), chunks) + "; ";
    }
  }
  return YcgBytes(seed.head, chunks);
}

std::string ChangeText(std::string& d, Rng& rng) {
  if (d.empty()) return "nothing";
  const size_t at = rng.Below(d.size());
  static const char kChars[] = "<>\"=/&;0123456789-:.AZaz #!$'";
  static const char* const kPieces[] = {"99999999999", "-1", "1048577", "XFD1048577", "A0", "4294967296", "1E999", "&#x0;", "&#xD800;", "&amp;", "<c r=\"A1\"/>",
                                        "<f>", "</f>", "<v>", "t=\"s\"", "t=\"e\"", "t=\"b\"", "t=\"str\"", "s=\"99999\"", "si=\"99999\"", "ref=\"A1:XFD1048576\"",
                                        "<![CDATA[", "<!--", "<?xml", "]]>", "\xff", "\xed\xa0\x80", "r=\"\"", "count=\"4294967295\"", "<mergeCell ref=\"A1:XFD1048576\"/>",
                                        // a text's escapes (_x000D_ is a carriage return), whole and cut short; a prefix
                                        "_x000D_", "_x005F_", "_xD83D_", "_xDE00_", "_xFFFF_", "_x0000_", "_x", "_x12", "_xZZZZ_", "<x:c>", "x:", "xmlns:x=\"\""};
  switch (rng.Below(7)) {
    case 0:
      d.resize(at);
      return "cut at " + std::to_string(at);
    case 1:
      d[at] = kChars[rng.Below(sizeof(kChars) - 1)];
      return "character " + std::to_string(at) + " changed";
    case 2: {
      const char* p = kPieces[rng.Below(std::size(kPieces))];
      d.insert(at, p);
      return std::string(p) + " put in at " + std::to_string(at);
    }
    case 3: {
      const size_t n = std::min<size_t>(d.size() - at, 1 + rng.Below(200));
      d.insert(at, d.substr(at, n));
      return std::to_string(n) + " characters at " + std::to_string(at) + " repeated";
    }
    case 4: {
      const size_t n = std::min<size_t>(d.size() - at, 1 + rng.Below(200));
      d.erase(at, n);
      return std::to_string(n) + " characters at " + std::to_string(at) + " taken out";
    }
    case 5: {  // a number in the text made large, small or not a number
      size_t a = d.find_first_of("0123456789", at);
      if (a == std::string::npos) return "nothing";
      size_t b = a;
      while (b < d.size() && std::isdigit(static_cast<unsigned char>(d[b]))) ++b;
      static const char* const kNums[] = {"0", "-1", "1048576", "1048577", "16385", "2147483648", "4294967296", "99999999999999999999", "1e400", "", "0x10", "NaN"};
      const char* p = kNums[rng.Below(std::size(kNums))];
      d.replace(a, b - a, p);
      return "the number at " + std::to_string(a) + " is " + p;
    }
    default: {  // the same element opened many times: a reader that walks the tree by calling itself
      const size_t n = size_t{1} << (4 + rng.Below(14));
      std::string deep;
      deep.reserve(n * 3);
      for (size_t i = 0; i < n; ++i) deep += "<a>";
      d.insert(at, deep);
      return std::to_string(n) + " open elements put in at " + std::to_string(at);
    }
  }
}

std::string ChangeXlsx(const Seed& seed, Rng& rng, std::string* what) {
  if (rng.Below(8) == 0 || seed.parts.empty()) {  // the zip's own bytes: its lengths, offsets and names
    std::string b = seed.bytes;
    std::vector<Chunk> none;
    for (size_t k = 0, n = 1 + rng.Below(3); k < n; ++k) *what += "zip: " + ChangeBytes(b, rng, false, std::vector<Chunk>{Chunk{0, 0, 0, seed.bytes}}) + "; ";
    return b;
  }
  std::vector<io::ZipEntry> parts = seed.parts;
  for (size_t k = 0, n = 1 + rng.Below(3); k < n; ++k) {
    const size_t i = rng.Below(parts.size());
    const size_t whole = rng.Below(60);
    if (whole == 0) {
      *what += parts[i].name + " left out; ";
      parts.erase(parts.begin() + static_cast<std::ptrdiff_t>(i));
      if (parts.empty()) break;
    } else if (whole == 1) {
      *what += parts[i].name + " twice; ";
      parts.push_back(parts[i]);
    } else if (whole == 2) {
      *what += parts[i].name + " renamed; ";
      parts[i].name = rng.Below(2) ? "../" + parts[i].name : std::string(300, 'n');
    } else {
      *what += parts[i].name + ": " + ChangeText(parts[i].data, rng) + "; ";
    }
  }
  return io::WriteZip(parts);
}

struct Counts {
  uint64_t opened = 0, refused = 0, threw = 0;
};

// what the program does with a file it is given: open it, and when it opened, calculate, show and save it
bool Use(const Seed& seed, const std::string& bytes, Counts* n, std::string* why) {
  try {
    model::Workbook wb;
    bool ok = false;
    if (seed.kind == Seed::kYcg) {
      io::LoadResult lr = io::LoadYcgFromBytes(bytes);
      ok = lr.ok;
      if (ok) wb = std::move(lr.wb);
    } else if (seed.kind == Seed::kXlsx) {
      std::string err;
      std::vector<std::string> warn;
      ok = io::ImportXlsxBytes(bytes, &wb, &err, &warn);
    } else {
      const io::CsvTable t = io::ParseCsv(io::DecodeText(bytes));
      (void)t;
      ++n->refused;
      return true;
    }
    if (!ok) {
      ++n->refused;
      return true;
    }
    ++n->opened;
    engine::Document d(std::move(wb));  // a full calculation of what the file held
    const std::string dump = io::ContentDump(d.wb());
    const std::string again = io::SaveYcgToBytes(d.wb(), io::SaveOptions{});
    const std::string copy = io::ExportXlsxBytes(d.wb());
    (void)dump, (void)again, (void)copy;
  } catch (const std::bad_alloc&) {
    *why = "ran out of memory (a length in the file was believed)";
    return false;
  } catch (const std::length_error&) {
    *why = "asked for a container longer than any (a length in the file was believed)";
    return false;
  } catch (const std::exception&) {
    ++n->threw;  // an error message for the person (OpenWorkbook catches it)
  }
  return true;
}

void AddSeed(const std::filesystem::path& p, std::vector<Seed>* seeds) {
  std::string ext = p.extension().string();
  std::transform(ext.begin(), ext.end(), ext.begin(), [](unsigned char c) { return static_cast<char>(std::tolower(c)); });
  if (ext != ".ycg" && ext != ".xlsx" && ext != ".csv") return;
  std::ifstream f(p, std::ios::binary);
  const std::string bytes((std::istreambuf_iterator<char>(f)), std::istreambuf_iterator<char>());
  Seed s;
  s.name = p.filename().string();
  if (ext == ".ycg") {
    // written again without compression: a change is made in a chunk's contents, not in its compressed bytes
    io::LoadResult lr = io::LoadYcgFromBytes(bytes);
    if (!lr.ok) {
      std::printf("  (not a seed, it doesn't open: %s)\n", p.string().c_str());
      return;
    }
    io::SaveOptions plain;
    plain.compress = false;
    if (!SplitYcg(io::SaveYcgToBytes(lr.wb, plain), &s)) return;
    seeds->push_back(s);
    // and the workbook as an Excel copy
    Seed x;
    x.kind = Seed::kXlsx;
    x.name = s.name + " as .xlsx";
    x.bytes = io::ExportXlsxBytes(lr.wb);
    std::string err;
    if (io::ReadZip(x.bytes, &x.parts, &err)) seeds->push_back(std::move(x));
  } else if (ext == ".xlsx") {
    s.kind = Seed::kXlsx;
    s.bytes = bytes;
    std::string err;
    if (io::ReadZip(bytes, &s.parts, &err)) seeds->push_back(std::move(s));
  } else {
    s.kind = Seed::kCsv;
    s.bytes = bytes;
    seeds->push_back(std::move(s));
  }
}

}  // namespace

int main(int argc, char** argv) {
  yctest::NoDialogs();
  double seconds = 30, wait = 0;
  uint64_t seed = 1;
  int64_t only = -1;
  std::vector<std::string> paths;
  for (int i = 1; i < argc; ++i) {
    const std::string a = argv[i];
    auto next = [&]() { return i + 1 < argc ? std::string(argv[++i]) : std::string(); };
    if (a == "--seconds") seconds = std::atof(next().c_str());
    else if (a == "--seed") seed = std::strtoull(next().c_str(), nullptr, 10);
    else if (a == "--only") only = std::atoll(next().c_str());
    else if (a == "--out") g_out_dir = next();
    else if (a == "--verbose") g_verbose = true;
    else if (a == "--wait") wait = std::atof(next().c_str());
    else if (!a.empty() && a[0] != '-') paths.push_back(a);
    else {
      std::fprintf(stderr, "usage: yc_open_fuzz [--seconds N] [--seed S] [--only I] [--out DIR] [--verbose] [--wait N] FILE_OR_FOLDER...\n");
      return 2;
    }
  }
  std::vector<Seed> seeds;
  for (const std::string& p : paths) {
    std::error_code ec;
    if (std::filesystem::is_directory(p, ec)) {
      std::vector<std::filesystem::path> found;
      for (const auto& e : std::filesystem::recursive_directory_iterator(p, ec)) {
        if (e.is_regular_file(ec)) found.push_back(e.path());
      }
      std::sort(found.begin(), found.end());  // the same order everywhere: change I picks its seed by number
      for (const auto& f : found) AddSeed(f, &seeds);
    } else {
      AddSeed(p, &seeds);
    }
  }
  if (seeds.empty()) {
    std::fprintf(stderr, "yc_open_fuzz: no seed file (.ycg, .xlsx, .csv) in the paths given\n");
    return 2;
  }
  if (wait > 0) {
#ifdef _WIN32
    std::printf("process %lu waits %.0f s\n", static_cast<unsigned long>(GetCurrentProcessId()), wait);
    std::fflush(stdout);
#endif
    std::this_thread::sleep_for(std::chrono::milliseconds(static_cast<int64_t>(wait * 1000)));
  }
  g_seed = seed;
  StartWatchdog();
  const std::string state = g_out_dir + "/open_fuzz_" + std::to_string(seed) + ".state";
  std::ofstream sf;
  if (only < 0) sf.open(state, std::ios::binary);
  const auto t0 = std::chrono::steady_clock::now();
  Counts n;
  uint64_t i = only < 0 ? 0 : static_cast<uint64_t>(only);
  for (;; ++i) {
    if (only < 0 && (i & 63) == 0 && std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count() >= seconds) break;
    Rng rng{seed * 0x9E3779B97F4A7C15ull + i};
    const Seed& s = seeds[rng.Below(seeds.size())];
    std::string what;
    std::string bytes;
    if (s.kind == Seed::kYcg) bytes = ChangeYcg(s, rng, &what);
    else if (s.kind == Seed::kXlsx) bytes = ChangeXlsx(s, rng, &what);
    else {
      bytes = s.bytes;
      std::vector<Chunk> self{Chunk{0, 0, 0, s.bytes}};
      for (size_t k = 0, m = 1 + rng.Below(3); k < m; ++k) what += ChangeBytes(bytes, rng, false, self) + "; ";
    }
    if (sf.is_open()) {  // (the bytes reach the system's cache at once: they are there when the process dies)
      char number[24];
      std::snprintf(number, sizeof number, "%020llu\n", static_cast<unsigned long long>(i));
      sf.seekp(0);
      sf.write(number, 21);
      sf.flush();
    }
    if (g_verbose) {
      std::printf("change %llu of %s: %s\n", static_cast<unsigned long long>(i), s.name.c_str(), what.c_str());
      std::fflush(stdout);
    }
    const std::string ext = s.kind == Seed::kYcg ? ".ycg" : s.kind == Seed::kXlsx ? ".xlsx" : ".csv";
    if (only >= 0) {  // the changed file itself, to open in the program or to look into
      std::ofstream(g_out_dir + "/open_fuzz_" + std::to_string(seed) + "_" + std::to_string(i) + ext, std::ios::binary).write(bytes.data(), static_cast<std::streamsize>(bytes.size()));
    }
    g_index = i;
    g_since = NowMs();
    std::string why;
    const bool fine = Use(s, bytes, &n, &why);
    const int64_t took = NowMs() - g_since.load();
    g_since = 0;
    if (!fine || took > 5000) {
      const std::string path = g_out_dir + "/open_fuzz_" + std::to_string(seed) + "_" + std::to_string(i) + ext;
      std::ofstream(path, std::ios::binary).write(bytes.data(), static_cast<std::streamsize>(bytes.size()));
      std::printf("FAILED: seed %llu change %llu of %s %s\n  the change: %s\n  the file: %s\n  again: yc_open_fuzz --seed %llu --only %llu --verbose <the same files>\n",
                  static_cast<unsigned long long>(seed), static_cast<unsigned long long>(i), s.name.c_str(),
                  fine ? ("took " + std::to_string(took) + " ms to open").c_str() : why.c_str(), what.c_str(), path.c_str(),
                  static_cast<unsigned long long>(seed), static_cast<unsigned long long>(i));
      return 1;
    }
    if (only >= 0) break;
  }
  if (sf.is_open()) {
    sf.close();
    std::error_code ec;
    std::filesystem::remove(state, ec);
  }
  const double elapsed = std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count();
  std::printf("open_fuzz: %llu changed files of %zu seeds from seed %llu in %.1f s, no problem (%llu opened, %llu refused, %llu ended with an error message)\n",
              static_cast<unsigned long long>(only < 0 ? i : 1), seeds.size(), static_cast<unsigned long long>(seed), elapsed,
              static_cast<unsigned long long>(n.opened), static_cast<unsigned long long>(n.refused), static_cast<unsigned long long>(n.threw));
  return 0;
}
