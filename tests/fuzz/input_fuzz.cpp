// SPDX-License-Identifier: Apache-2.0
// Any text, in-process. What a person types or pastes into a cell, a number format they write, a text a formula is
// given, a line of a .csv: whatever the characters are, the program takes it as a value, a text or an error, and goes
// on. Texts are put together from the pieces the readers look for (digits, date and time separators, month names,
// signs, full-width and half-width forms, the CJK date words) and from what no reader expects (letters with the same
// first bytes as those, bytes that aren't UTF-8, a NUL, 40,000 characters), thousands a second:
//   typed     into a cell (the reader of numbers, dates, times, fractions, formulas)
//   formula   given to the functions that read a text: VALUE, DATEVALUE, TEXT's format, the criteria of COUNTIF, FIND...
//   format    as a cell's number format over a number, a date and a text, and shown
//   line      as a .csv line and as Text to Columns' field; as a sheet's name and a defined name
// A crash, a change that runs for more than 20 s or memory past 4 GB fails. Every cell's value comes back from a save,
// and a second save gives the same workbook as the first (a formula's text may change once: =++1 typed is kept as
// =+1 and read again as =1, as retyping it in Excel does).
//
//   yc_input_fuzz [--seconds N] [--seed S] [--only I] [--out DIR] [--verbose]
// Text I of seed S is always the same text, and a workbook takes 400 of them before a new one: a run writes the number
// it is at into <out>/input_fuzz_<S>.state, and --seed S --only I does the texts of I's workbook up to I again (in the
// AddressSanitizer build: scripts\build.cmd asan). A value that a save doesn't give back is reported with the entry its
// cell was given; --verbose adds the workbook's names and whether a full calculation changes the open workbook.
#include "../no_dialogs.h"
#include "core/utf8.h"
#include "engine/document.h"
#include "formula/datetime.h"
#include "formula/numfmt.h"
#include "io/content_dump.h"
#include "io/csv.h"
#include "io/ycg.h"

#include <atomic>
#include <chrono>
#include <cstdint>
#include <cstdio>
#include <cstdlib>
#include <filesystem>
#include <fstream>
#include <memory>
#include <string>
#include <thread>
#include <unordered_map>
#include <vector>

#ifdef _WIN32
#include <windows.h>
#include <psapi.h>
#endif

namespace core = yc::core;
namespace engine = yc::engine;
namespace formula = yc::formula;
namespace model = yc::model;
namespace io = yc::io;
using yc::core::Rect;
using yc::core::Value;

namespace {

bool g_verbose = false;
std::atomic<int64_t> g_since{0};
std::atomic<uint64_t> g_seed{0}, g_index{0};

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

void StartWatchdog() {
  std::thread([] {
    for (;;) {
      std::this_thread::sleep_for(std::chrono::milliseconds(200));
      const int64_t since = g_since.load();
      if (!since) continue;
      const bool stuck = NowMs() - since >= 20'000;
      const bool huge = MemoryBytes() > (uint64_t{4} << 30);
      if (!stuck && !huge) continue;
      std::printf("FAILED: seed %llu text %llu %s\n  again: yc_input_fuzz --seed %llu --only %llu --verbose\n", static_cast<unsigned long long>(g_seed.load()),
                  static_cast<unsigned long long>(g_index.load()), stuck ? "has run for more than 20 s" : "holds more than 4 GB",
                  static_cast<unsigned long long>(g_seed.load()), static_cast<unsigned long long>(g_index.load()));
      std::fflush(stdout);
      std::_Exit(1);
    }
  }).detach();
}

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

// the pieces the readers of typed text look for, and their look-alikes
const char* const kPieces[] = {
    "0", "1", "2", "5", "9", "12", "31", "60", "99", "100", "1900", "2026", "9999", "10000", "45000", "2958465", "2958466", "0.5", "1e3", "1E308", "1e-320", "007",
    "/", "-", ".", ",", ":", " ", "  ", "E", "e", "%", "$", "NT$", "(", ")", "'", "\"", "=", "+", "*", "#", "!", "@", "^", "&", "<", ">", "~", "?", "[", "]", "{", "}", ";", "\\", "_", "|",
    "AM", "PM", "am", "p", "A/P", "Jan", "feb", "MARCH", "May", "Sept", "December", "Mon", "TRUE", "false", "N/A", "#N/A", "#DIV/0!", "#REF!", "NaN", "inf", "-0",
    "y", "yy", "yyyy", "m", "mm", "mmm", "mmmmm", "d", "dd", "ddd", "dddd", "h", "hh", "s", "ss", ".000", "[h]", "[mm]", "[ss]", "[Red]", "[>100]", "[$-404]", "[DBNum1]", "General", "0.00",
    "#,##0", "0%", "0.0E+00", "# ?/?", "??/??", "@", "*-", "_(", "\"x\"", ";", ";;", ";;;", "aaa", "aaaa", "e", "gg", "ggg", "ee", "bbbb", "r", "rr", "AM/PM", "\xE4\xB8\x8A\xE5\x8D\x88/\xE4\xB8\x8B\xE5\x8D\x88",
    "\xE5\xB9\xB4", "\xE6\x9C\x88", "\xE6\x97\xA5", "\xE6\x99\x82", "\xE5\x88\x86", "\xE7\xA7\x92", "\xE4\xB8\x8A\xE5\x8D\x88", "\xE4\xB8\x8B\xE5\x8D\x88", "\xE6\xB0\x91\xE5\x9C\x8B",
    "\xE4\xB8\x80", "\xE5\x8D\x81", "\xE5\x84\x84", "\xE8\x90\xAC", "\xE3\x80\x87",
    // full-width digits and marks, the ideographic space
    "\xEF\xBC\x90", "\xEF\xBC\x91", "\xEF\xBC\x99", "\xEF\xBC\x8F", "\xEF\xBC\x9A", "\xEF\xBC\x8E", "\xEF\xBC\x8C", "\xEF\xBC\x85", "\xEF\xBC\x84", "\xEF\xBC\x9D", "\xEF\xBC\x8B",
    "\xEF\xBC\x8D", "\xEF\xBC\x88", "\xEF\xBC\x89", "\xEF\xBC\xA1", "\xEF\xBD\x81", "\xEF\xBD\x9E", "\xE3\x80\x80", "\xEF\xBF\xA5", "\xEF\xBF\xA1",
    // letters with the same first bytes that aren't folded: half-width katakana and marks, and what lies between
    "\xEF\xBD\xA1", "\xEF\xBD\xA5", "\xEF\xBD\xB1", "\xEF\xBE\x83", "\xEF\xBE\x9F", "\xEF\xBD\x9F", "\xEF\xBC\x80", "\xEF\xBF\xBD", "\xEF\xBB\xBF", "\xEF\xB8\x8F", "\xEF\xBF\xBF",
    // other scripts, marks that join, an emoji, a surrogate's bytes, bytes that aren't UTF-8, control characters
    "\xC3\xA9", "\xC3\x9F", "\xCE\xA3", "\xD0\x96", "\xD7\xA9", "\xD8\xB9", "\xE0\xB8\x81", "\xE3\x81\x82", "\xE3\x82\xA2", "\xED\x95\x9C", "\xE2\x82\xAC", "\xC2\xA0", "\xE2\x80\x8B",
    "\xE2\x80\x8F", "\xCC\x81", "\xF0\x9F\x98\x80", "\xF0\x9F\x87\xB9\xF0\x9F\x87\xBC", "\xED\xA0\x80", "\xED\xBF\xBF", "\xFF", "\xC0\x80", "\xE4\xB8", "\xF4\x90\x80\x80", "\x80",
    "\t", "\n", "\r\n", "\x01", "\x7F",
};

std::string Text(Rng& rng) {
  std::string s;
  const size_t kind = rng.Below(40);
  if (kind == 0) return std::string(1 + rng.Below(40000), "0aA /-:.\xE3"[rng.Below(8)]);  // one character, many times
  const size_t n = kind < 4 ? 1 + rng.Below(60) : 1 + rng.Below(7);
  for (size_t i = 0; i < n; ++i) {
    if (rng.Below(16) == 0) s += static_cast<char>(rng());  // any byte
    else s += kPieces[rng.Below(std::size(kPieces))];
  }
  if (rng.Below(64) == 0) s.insert(rng.Below(s.size() + 1), 1, '\0');
  return s;
}

std::string Quoted(const std::string& s) {  // as a text in a formula
  std::string q = "\"";
  for (char ch : s) {
    if (ch == '"') q += '"';
    if (ch != '\0') q += ch;
  }
  return q + "\"";
}

const char* const kCalls[] = {
    "=VALUE(%)", "=DATEVALUE(%)", "=TIMEVALUE(%)", "=NUMBERVALUE(%)", "=NUMBERVALUE(%,\",\",\".\")", "=LEN(%)", "=LENB(%)", "=UPPER(%)", "=LOWER(%)", "=PROPER(%)", "=TRIM(%)",
    "=CLEAN(%)", "=ASC(%)", "=DBCS(%)", "=T(%)", "=N(%)", "=%*1", "=%+0", "=-%", "=%&%", "=%=%", "=%<\"a\"", "=TEXT(%,\"0.00\")", "=TEXT(1234.5,%)", "=TEXT(45000.75,%)",
    "=TEXT(-0.5,%)", "=TEXT(\"abc\",%)", "=FIND(\"1\",%)", "=SEARCH(%,\"a1b2\")", "=SEARCH(\"?\",%)", "=SUBSTITUTE(%,\"1\",\"22\")", "=REPLACE(%,2,3,\"x\")", "=LEFT(%,3)",
    "=RIGHT(%,2)", "=MID(%,2,4)", "=LEFTB(%,3)", "=MIDB(%,2,3)", "=CODE(%)", "=UNICODE(%)", "=EXACT(%,%)", "=TEXTSPLIT(%,\",\")", "=TEXTBEFORE(%,\"/\")", "=TEXTAFTER(%,\":\",-1)",
    "=COUNTIF(A1:A9,%)", "=SUMIF(A1:A9,%,B1:B9)", "=MATCH(%,A1:A9,0)", "=XLOOKUP(%,A1:A9,B1:B9,\"\",2)", "=VLOOKUP(%,A1:B9,2,FALSE)", "=COUNTIFS(A1:A9,\"<>\"&%)", "=DSUM(A1:B9,2,C1:C2)",
    "=ENCODEURL(%)", "=REGEXTEST(\"a1\",%)", "=REGEXREPLACE(%,\"[0-9]\",\"#\")", "=DOLLAR(%)", "=FIXED(%)", "=PHONETIC(%)", "=BAHTTEXT(%)", "=NUMBERSTRING(%,1)", "=DATESTRING(%)",
    "=YEAR(%)", "=HOUR(%)", "=WEEKDAY(%)", "=EDATE(%,1)", "=DAYS(%,\"2026/1/1\")", "=DATEDIF(%,\"2026/1/1\",\"d\")", "=CONVERT(1,%,\"m\")", "=DEC2BIN(%)", "=HEX2DEC(%)",
    "=IMSUM(%,\"1+i\")", "=COMPLEX(1,2,%)", "=INDIRECT(%)", "=CELL(%)", "=INFO(%)", "=ISNUMBER(--%)", "=SORT(TEXTSPLIT(%,\" \"))", "=UNIQUE(TEXTSPLIT(%,,\"/\"))", "=REPT(%,3)",
    "=FORMULATEXT(A1)&%", "=LAMBDA(x,x&%)(1)", "=LET(a,%,LEN(a))", "=IFERROR(VALUE(%),%)",
};

// every cell's value, as it shows
std::string Values(const engine::Document& d, bool with_input = false) {
  std::string out;
  for (const auto& s : d.wb().sheets) {
    if (!s->has_used) continue;
    for (uint32_t r = s->used.r0; r <= s->used.r1; ++r) {
      for (uint32_t c = s->used.c0; c <= s->used.c1; ++c) {
        const Value& v = d.GetValue(s->id, r, c);
        if (v.IsEmpty()) continue;
        out += std::to_string(r) + "," + std::to_string(c) + (v.IsString() ? " text " : v.IsError() ? " error " : v.IsBool() ? " logical " : " number ") +
               engine::DisplayTextOf(v, "General") + (with_input ? "   <- " + d.GetInputText(s->id, r, c) : std::string()) + "\n";
      }
    }
  }
  return out;
}

std::string FirstDifference(const std::string& before, const std::string& after) {
  size_t a = 0;
  while (a < before.size() && a < after.size() && before[a] == after[a]) ++a;
  const size_t line = before.rfind('\n', a ? a - 1 : 0) + 1;
  return "\n    before: " + before.substr(line, before.find('\n', a) - line).substr(0, 300) + "\n    after:  " + after.substr(line, after.find('\n', a) - line).substr(0, 300);
}

struct Counts {
  uint64_t typed = 0, formulas = 0, formats = 0, lines = 0;
};

std::string Bytes(const std::string& s) {
  std::string out;
  char hex[4];
  for (size_t k = 0; k < s.size() && k < 120; ++k) {
    std::snprintf(hex, sizeof hex, " %02X", static_cast<unsigned>(static_cast<unsigned char>(s[k])));
    out += hex;
  }
  return out;
}

struct Fuzz {
  std::unique_ptr<engine::Document> d;
  uint32_t sh = 0;
  uint64_t used = 0;
  // what each cell was last given (the text's number and the entry): a failure names it, as the cell may show less of
  // it than was typed (=Name[] is kept as =Name)
  std::unordered_map<uint64_t, std::pair<uint64_t, std::string>> given;

  void Given(uint32_t r, uint32_t c, const std::string& entry) { given[uint64_t{r} << 32 | c] = {g_index.load(), entry}; }
  std::string GivenAt(const std::string& difference) const {
    const size_t at = difference.find("before: ");
    if (at == std::string::npos) return std::string();
    char* end = nullptr;
    const uint64_t r = std::strtoull(difference.c_str() + at + 8, &end, 10);
    if (!end || *end != ',') return std::string();
    const auto it = given.find(r << 32 | std::strtoull(end + 1, nullptr, 10));
    if (it == given.end()) return std::string();
    return "\n    given:  text " + std::to_string(it->second.first) + ", the entry's bytes:" + Bytes(it->second.second);
  }

  void Fresh() {
    d = std::make_unique<engine::Document>();
    sh = d->wb().sheets[0]->id;
    const char* a[] = {"apple", "2330", "'0050", "2026/1/5", "12:30", "", "TRUE", "#N/A", "\xEF\xBE\x83"};
    for (uint32_t r = 0; r < 9; ++r) {
      d->SetInput(sh, r, 0, a[r]);
      d->SetInput(sh, r, 1, std::to_string(r * 1.5));
    }
    d->SetInput(sh, 0, 2, "apple");
    used = 0;
    given.clear();
  }

  void One(Rng& rng, const std::string& text, Counts* n) {
    ++used;
    const uint32_t r = 20 + static_cast<uint32_t>(rng.Below(40)), c = static_cast<uint32_t>(rng.Below(6));
    switch (rng.Below(8)) {
      case 0:
      case 1:
      case 2: {  // typed
        ++n->typed;
        std::string err;
        d->Begin("type");
        d->SetInput(sh, r, c, text, &err);
        Given(r, c, text);
        if (rng.Below(4) == 0) d->SetInput(sh, 1, 2, text), Given(1, 2, text);  // the criterion of the database function
        d->Commit();
        d->Recalc();
        (void)d->GetInputText(sh, r, c);
        (void)engine::DisplayTextOf(d->GetValue(sh, r, c), "General");
        double serial = 0;
        (void)yc::formula::ParseDateText(text, &serial);
        break;
      }
      case 3:
      case 4: {  // given to a function
        ++n->formulas;
        std::string f = kCalls[rng.Below(std::size(kCalls))];
        const std::string q = Quoted(text);
        for (size_t at = f.find('%'); at != std::string::npos; at = f.find('%', at + q.size())) f.replace(at, 1, q);
        std::string err;
        d->Begin("formula");
        d->SetInput(sh, r, c, f, &err);
        Given(r, c, f);
        d->Commit();
        d->Recalc();
        (void)engine::DisplayTextOf(d->GetValue(sh, r, c), "General");
        break;
      }
      case 5:
      case 6: {  // a number format
        ++n->formats;
        const Value vs[] = {Value::Number(1234.5678), Value::Number(-0.5), Value::Number(45000.75), Value::Number(0), Value::Number(1e300), Value::Number(2958465.99999),
                            Value::String("text"), Value::Bool(true), Value()};
        for (const Value& v : vs) (void)engine::DisplayTextOf(v, text);
        {
          // what a .xlsx copy holds for it (Excel refuses the whole workbook for a code its reader doesn't take): a code
          // that is taken here too, in valid UTF-8, that is its own form and, unless it says less, shows the same
          const formula::ExcelCode x = formula::ExcelFormatCode(text);
          if (!formula::ValidFormatCode(x.code)) throw std::runtime_error("the format's form for Excel isn't a format code: " + x.code);
          if (core::Utf8Valid(x.code) != x.code) throw std::runtime_error("the format's form for Excel isn't valid UTF-8: " + x.code);
          const formula::ExcelCode again = formula::ExcelFormatCode(x.code);
          if (again.code != x.code) throw std::runtime_error("the format's form for Excel has another form: " + x.code + " and then " + again.code);
          for (const Value& v : vs) {
            if (x.less) break;
            const std::string had = engine::DisplayTextOf(v, text), got = engine::DisplayTextOf(v, x.code);
            if (had != got) throw std::runtime_error("the format's form for Excel shows something else: " + x.code + " shows " + got + ", the format " + had);
          }
        }
        const uint32_t nf = text == "General" ? 0 : d->wb_mut().styles.mut().InternString(text);  // (as every caller does)
        d->Begin("format");
        d->ModifyStyle(sh, Rect{0, 1, 8, 1}, [nf](model::Style& s) { s.numfmt = nf; });
        d->Commit();
        d->Recalc();
        break;
      }
      default: {  // a line of a file, a field to split, a name
        ++n->lines;
        (void)io::ParseCsv(io::DecodeText(text));
        engine::TextToColumnsOptions o;
        o.comma = o.space = true;
        o.types = {1, 3, 5, 2};
        (void)engine::SplitColumns(text, o);
        for (int type = 3; type <= 8; ++type) (void)engine::TextToColumnsDate(text, type);
        std::string err;
        d->RenameSheet(sh, text, &err);
        model::NameDef def;
        def.name = text;
        def.refers_to = "=Sheet1!$A$1";
        d->DefineName(def, &err);
        def.name = "N" + std::to_string(used);
        def.refers_to = "=" + text;
        d->DefineName(def, &err);
        break;
      }
    }
    if (rng.Below(50) == 0) {  // what the cells hold comes back from a save
      d->Recalc();
      io::LoadResult lr = io::LoadYcgFromBytes(io::SaveYcgToBytes(d->wb(), io::SaveOptions{}));
      if (!lr.ok) throw std::runtime_error("the saved workbook doesn't open: " + lr.error);
      engine::Document again(std::move(lr.wb));
      const std::string had = Values(*d), got = Values(again);
      if (had != got) {
        const std::string live = Values(*d, true);
        const std::string difference = FirstDifference(live, Values(again, true));
        if (g_verbose) {
          // the names a formula may read, as they were and as they came back; and whether the workbook held a value
          // it wouldn't calculate again
          const auto names = [](const engine::Document& x) {
            std::string out;
            for (const model::NameDef& n : *x.wb().names) out += "      " + n.name + " -> " + n.refers_to + "\n";
            for (const auto& s : x.wb().sheets) out += "      (sheet " + s->name + ")\n";
            return out;
          };
          std::printf("    names before:\n%s    names after:\n%s", names(*d).c_str(), names(again).c_str());
          d->RecalcAll();
          const std::string all = Values(*d, true);
          std::printf("    calculated again in full, the workbook %s\n", live == all ? "is the same" : ("differs:" + FirstDifference(live, all)).c_str());
        }
        throw std::runtime_error("saved and opened, a cell's value differs:" + difference + GivenAt(difference));
      }
      io::LoadResult lr2 = io::LoadYcgFromBytes(io::SaveYcgToBytes(again.wb(), io::SaveOptions{}));
      if (!lr2.ok) throw std::runtime_error("the workbook saved a second time doesn't open: " + lr2.error);
      engine::Document twice(std::move(lr2.wb));
      const std::string first = io::ContentDump(again.wb()), second = io::ContentDump(twice.wb());
      if (first != second) throw std::runtime_error("saved and opened a second time, the workbook differs:" + FirstDifference(first, second));
    }
  }
};

}  // namespace

int main(int argc, char** argv) {
  yctest::NoDialogs();
  double seconds = 30;
  uint64_t seed = 1;
  int64_t only = -1;
  std::string out = ".";
  for (int i = 1; i < argc; ++i) {
    const std::string a = argv[i];
    auto next = [&]() { return i + 1 < argc ? std::string(argv[++i]) : std::string(); };
    if (a == "--seconds") seconds = std::atof(next().c_str());
    else if (a == "--seed") seed = std::strtoull(next().c_str(), nullptr, 10);
    else if (a == "--only") only = std::atoll(next().c_str());
    else if (a == "--out") out = next();
    else if (a == "--verbose") g_verbose = true;
    else {
      std::fprintf(stderr, "usage: yc_input_fuzz [--seconds N] [--seed S] [--only I] [--out DIR] [--verbose]\n");
      return 2;
    }
  }
  g_seed = seed;
  StartWatchdog();
  const std::string state = out + "/input_fuzz_" + std::to_string(seed) + ".state";
  std::ofstream sf;
  if (only < 0) sf.open(state, std::ios::binary);
  const auto t0 = std::chrono::steady_clock::now();
  Fuzz f;
  Counts n;
  constexpr uint64_t kTexts = 400;  // of a workbook
  uint64_t i = only < 0 ? 0 : static_cast<uint64_t>(only) / kTexts * kTexts;
  for (;; ++i) {
    if (only < 0 && (i & 63) == 0 && std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count() >= seconds) break;
    if (i % kTexts == 0) f.Fresh();
    Rng rng{seed * 0x9E3779B97F4A7C15ull + i};
    const std::string text = Text(rng);
    if (sf.is_open()) {
      char number[24];
      std::snprintf(number, sizeof number, "%020llu\n", static_cast<unsigned long long>(i));
      sf.seekp(0);
      sf.write(number, 21);
      sf.flush();
    }
    if (g_verbose) {
      std::printf("text %llu (%zu bytes):%s\n", static_cast<unsigned long long>(i), text.size(), Bytes(text).c_str());
      std::fflush(stdout);
    }
    g_index = i;
    g_since = NowMs();
    std::string why;
    try {
      f.One(rng, text, &n);
    } catch (const std::exception& e) {
      why = e.what();
    }
    const int64_t took = NowMs() - g_since.load();
    g_since = 0;
    if (!why.empty() || took > 5000) {
      const std::string path = out + "/input_fuzz_" + std::to_string(seed) + "_" + std::to_string(i) + ".txt";
      std::ofstream(path, std::ios::binary).write(text.data(), static_cast<std::streamsize>(text.size()));
      std::printf("FAILED: seed %llu text %llu %s\n  the text: %s\n  again: yc_input_fuzz --seed %llu --only %llu --verbose\n", static_cast<unsigned long long>(seed),
                  static_cast<unsigned long long>(i), why.empty() ? ("took " + std::to_string(took) + " ms").c_str() : why.c_str(), path.c_str(),
                  static_cast<unsigned long long>(seed), static_cast<unsigned long long>(i));
      return 1;
    }
    if (only >= 0 && i >= static_cast<uint64_t>(only)) break;
  }
  if (sf.is_open()) {
    sf.close();
    std::error_code ec;
    std::filesystem::remove(state, ec);
  }
  const double elapsed = std::chrono::duration<double>(std::chrono::steady_clock::now() - t0).count();
  std::printf("input_fuzz: %llu texts from seed %llu in %.1f s, no problem (%llu typed, %llu in formulas, %llu as formats, %llu as lines and names)\n",
              static_cast<unsigned long long>(only < 0 ? i : static_cast<uint64_t>(only) % kTexts + 1), static_cast<unsigned long long>(seed), elapsed, static_cast<unsigned long long>(n.typed),
              static_cast<unsigned long long>(n.formulas), static_cast<unsigned long long>(n.formats), static_cast<unsigned long long>(n.lines));
  return 0;
}
