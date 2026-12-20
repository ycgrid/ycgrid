// SPDX-License-Identifier: Apache-2.0
// dataview_ui.cpp - [YC] Data View: a read-only window over tens of millions of rows of columnar data (yc.data.view).
// The columns come from .npy files straight into C++ (no cells, no Python objects); rows scroll virtually, sorting and
// filtering run on all cores over the columns on a thread of their own (the window keeps drawing the rows it had), and
// a block of rows can go to a sheet or the Clipboard.
#include "app_state.h"
#include "core/i18n.h"
#include "npy.h"
#include "python_bridge.h"
#include "settings.h"

#include "engine/engine.h"
#include "frame/frame_context.h"

#include "imgui.h"
#include "imgui_internal.h"
#include "yc_ui_items.h"

#include <algorithm>
#include <array>
#include <atomic>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <ctime>
#include <execution>
#include <filesystem>
#include <functional>
#include <future>
#include <limits>
#include <map>
#include <memory>
#include <numeric>
#include <string>
#include <thread>
#include <vector>

namespace yc::app {

using io::MV;
using ui::S;

namespace {

struct DvColumn {
  std::string name;
  NpyColumn data;
};

// what a view shows, read once at the open and never changed: shared with the threads that sort and filter it, so a
// view closed while they work leaves them nothing freed
struct DvData {
  std::vector<DvColumn> cols;
  size_t rows = 0;
};

struct DvStats {
  size_t n = 0;
  double mean = 0, lo = 0, hi = 0;
};

// the rows shown for a spec (filters, sort) and every number column's statistics over them
struct DvResult {
  std::vector<std::string> filters;                       // the filters it was made for
  std::shared_ptr<const std::vector<uint32_t>> filtered;  // the rows they let through, in the data's order
  std::shared_ptr<const std::vector<uint32_t>> order;     // those rows as shown: sorted, or the same list
  std::vector<DvStats> stats;                             // over the filtered rows, a column each (empty for text)
};
using DvFuture = std::shared_future<std::shared_ptr<const DvResult>>;

struct DvSpec {
  std::vector<std::string> filters;
  int sort_col = -1;
  bool sort_desc = false;
};

struct DataView {
  int64_t id = 0;
  std::string title;
  std::shared_ptr<const DvData> data;
  std::vector<std::array<char, 96>> filter;  // the filter row's boxes
  int sort_col = -1;
  bool sort_desc = false;
  bool open = true;
  bool dirty = true;                        // the spec changed since the work running or done began
  std::shared_ptr<const DvResult> shown;    // the last finished work (null before the first)
  DvFuture running;                         // the work under way, if any
  uint64_t order_version = 0;               // bumped whenever the shown rows change
  int stats_col = 0;
};

std::map<int64_t, DataView>& Views() {
  static std::map<int64_t, DataView> v;
  return v;
}
int64_t g_next_view = 1;

// 20000000 -> "20,000,000"
std::string Grouped(size_t n) {
  std::string d = std::to_string(n), out;
  for (size_t i = 0; i < d.size(); ++i) {
    if (i > 0 && (d.size() - i) % 3 == 0) out += ',';
    out += d[i];
  }
  return out;
}

// a wall-clock time as seconds and nanoseconds past them: "2026-01-02 08:45:00.123" (digits: 0, 3, 6, 9)
std::string WallText(int64_t sec, int64_t ns, int digits) {
  const int64_t day = sec >= 0 ? sec / 86400 : -((-sec + 86399) / 86400);
  const int64_t in_day = sec - day * 86400;
  int y, m, d;
  NpyCivil(day, &y, &m, &d);
  char b[64];
  int k = std::snprintf(b, sizeof(b), "%04d-%02d-%02d %02d:%02d:%02d", y, m, d, static_cast<int>(in_day / 3600), static_cast<int>(in_day / 60 % 60),
                        static_cast<int>(in_day % 60));
  if (digits > 0 && k > 0) {
    char f[16];
    std::snprintf(f, sizeof(f), "%09lld", static_cast<long long>(ns));
    std::snprintf(b + k, sizeof(b) - static_cast<size_t>(k), ".%.*s", digits, f);
  }
  return b;
}

std::string SecondsText(double s, int digits) {
  if (!std::isfinite(s)) return {};
  const double whole = std::floor(s);
  int64_t ns = std::llround((s - whole) * 1e9), sec = static_cast<int64_t>(whole);
  if (ns >= 1'000'000'000) ++sec, ns -= 1'000'000'000;
  return WallText(sec, ns, digits);
}

std::string DateText(const NpyColumn& c, size_t r) {
  const int64_t t = c.ticks[r];
  if (t == std::numeric_limits<int64_t>::min()) return {};
  if (c.tick_ns >= 1'000'000'000) return WallText(t * (c.tick_ns / 1'000'000'000), 0, 0);
  const int64_t per = 1'000'000'000 / c.tick_ns;
  const int64_t s = t / per - (t % per < 0 ? 1 : 0);
  return WallText(s, (t - s * per) * c.tick_ns, c.digits);
}

std::string Number(const DvColumn& c, double v) {
  if (!std::isfinite(v)) return {};
  if (c.data.date) return SecondsText(v, c.data.digits);
  char b[64];
  std::snprintf(b, sizeof(b), "%.10g", v);
  return b;
}

std::string Cell(const DvColumn& c, size_t r) {
  if (c.data.text) return r < c.data.codes.size() ? c.data.str(r) : std::string();
  if (c.data.date) return r < c.data.ticks.size() ? DateText(c.data, r) : std::string();
  return Number(c, r < c.data.num.size() ? c.data.num[r] : std::nan(""));
}

double NumAt(const DvColumn& c, size_t r) { return c.data.date ? c.data.Seconds(r) : c.data.num[r]; }

// "2026-01-02", "2026-01-02 09:30", "2026-01-02 09:30:15.25": a date column's filter value as wall-clock seconds
bool ParseWall(const std::string& t, double* out) {
  int y = 0, mo = 0, d = 0, h = 0, mi = 0, n = 0;
  double sec = 0;
  if (sscanf_s(t.c_str(), "%d-%d-%d%n", &y, &mo, &d, &n) != 3 || mo < 1 || mo > 12 || d < 1 || d > 31) return false;
  const char* rest = t.c_str() + n;
  while (*rest == ' ' || *rest == 'T') ++rest;
  if (*rest) {
    int m = 0;
    if (sscanf_s(rest, "%d:%d%n", &h, &mi, &m) != 2) return false;
    rest += m;
    if (*rest == ':') {
      char* e = nullptr;
      sec = std::strtod(rest + 1, &e);
      rest = e;
    }
    if (*rest) return false;
  }
  // days from civil (H. Hinnant)
  const int yy = y - (mo <= 2);
  const int era = (yy >= 0 ? yy : yy - 399) / 400;
  const int yoe = yy - era * 400;
  const int doy = (153 * (mo + (mo > 2 ? -3 : 9)) + 2) / 5 + d - 1;
  const int doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
  const int64_t days = static_cast<int64_t>(era) * 146097 + doe - 719468;
  *out = static_cast<double>(days) * 86400.0 + h * 3600.0 + mi * 60.0 + sec;
  return true;
}

// a filter: ">5", ">=5", "<5", "<=5", "=5", "!=5", "a..b" (numbers; dates as "2026-01-02 09:30" or Unix seconds),
// text otherwise (contains, case-insensitive); "" = no filter
struct Filter {
  int op = 0;  // 0 none, 1 >, 2 >=, 3 <, 4 <=, 5 =, 6 !=, 7 range, 8 contains
  double a = 0, b = 0;
  std::string text;
};

Filter ParseFilter(const std::string& s, bool text_col, bool date_col) {
  Filter f;
  std::string t(s);
  while (!t.empty() && t.front() == ' ') t.erase(t.begin());
  while (!t.empty() && t.back() == ' ') t.pop_back();
  if (t.empty()) return f;
  auto num = [date_col](std::string x, double* v) {
    while (!x.empty() && x.front() == ' ') x.erase(x.begin());
    while (!x.empty() && x.back() == ' ') x.pop_back();
    if (date_col && ParseWall(x, v)) return true;
    char* e = nullptr;
    *v = std::strtod(x.c_str(), &e);
    return e && *e == 0 && !x.empty();
  };
  if (!text_col) {
    static const std::pair<const char*, int> ops[] = {{">=", 2}, {"<=", 4}, {"!=", 6}, {">", 1}, {"<", 3}, {"=", 5}};
    for (const auto& [p, o] : ops) {
      if (t.rfind(p, 0) == 0 && num(t.substr(std::strlen(p)), &f.a)) {
        f.op = o;
        return f;
      }
    }
    if (const size_t k = t.find(".."); k != std::string::npos && num(t.substr(0, k), &f.a) && num(t.substr(k + 2), &f.b)) {
      f.op = 7;
      return f;
    }
    if (num(t, &f.a)) {
      f.op = 5;
      return f;
    }
  }
  f.op = 8;
  f.text = engine::Lower(t);
  return f;
}

bool PassNumber(const Filter& f, double v) {
  if (!std::isfinite(v)) return false;
  switch (f.op) {
    case 1: return v > f.a;
    case 2: return v >= f.a;
    case 3: return v < f.a;
    case 4: return v <= f.a;
    case 5: return v == f.a;
    case 6: return v != f.a;
    case 7: return v >= std::min(f.a, f.b) && v <= std::max(f.a, f.b);
    default: return true;
  }
}

// the rows a spec's filters let through, in the data's order
std::vector<uint32_t> FilterRows(const DvData& d, const std::vector<std::string>& filters) {
  std::vector<Filter> fs;
  std::vector<std::vector<uint8_t>> pass_code(d.cols.size());  // text: whether each dictionary entry passes
  bool any = false;
  for (size_t c = 0; c < d.cols.size(); ++c) {
    const NpyColumn& col = d.cols[c].data;
    fs.push_back(ParseFilter(c < filters.size() ? filters[c] : std::string(), col.text, col.date));
    any = any || fs.back().op != 0;
    if (col.text && fs.back().op == 8) {  // once a distinct value, not once a row
      pass_code[c].resize(col.dict.size());
      for (size_t k = 0; k < col.dict.size(); ++k) pass_code[c][k] = engine::Lower(col.dict[k]).find(fs.back().text) != std::string::npos;
    }
  }
  std::vector<uint32_t> rows(d.rows);
  std::iota(rows.begin(), rows.end(), 0u);
  if (!any) return rows;
  std::vector<uint8_t> keep(d.rows, 1);
  std::for_each(std::execution::par, rows.begin(), rows.end(), [&](uint32_t r) {
    for (size_t c = 0; c < d.cols.size(); ++c) {
      const Filter& f = fs[c];
      if (f.op == 0) continue;
      const DvColumn& col = d.cols[c];
      bool ok;
      if (col.data.text) ok = pass_code[c][col.data.codes[r]] != 0;
      else if (f.op == 8) ok = engine::Lower(Cell(col, r)).find(f.text) != std::string::npos;
      else ok = PassNumber(f, NumAt(col, r));
      if (!ok) {
        keep[r] = 0;
        return;
      }
    }
  });
  size_t w = 0;
  for (size_t r = 0; r < d.rows; ++r) {
    if (keep[r]) rows[w++] = static_cast<uint32_t>(r);
  }
  rows.resize(w);
  rows.shrink_to_fit();
  return rows;
}

// rows (in the data's order) sorted by a column; equal values keep the data's order
std::vector<uint32_t> SortRows(const NpyColumn& c, bool desc, const std::vector<uint32_t>& rows) {
  std::vector<uint32_t> order(rows.size());
  if (c.text) {
    // a stable counting sort by each value's place among the distinct values: no string compared a row
    std::vector<uint32_t> by(c.dict.size());
    std::iota(by.begin(), by.end(), 0u);
    std::sort(by.begin(), by.end(), [&](uint32_t a, uint32_t b) { return desc ? c.dict[b] < c.dict[a] : c.dict[a] < c.dict[b]; });
    std::vector<uint32_t> rank(c.dict.size());
    for (uint32_t k = 0; k < by.size(); ++k) rank[by[k]] = k;
    std::vector<size_t> start(c.dict.size() + 1, 0);
    for (uint32_t r : rows) ++start[rank[c.codes[r]] + 1];
    for (size_t k = 1; k < start.size(); ++k) start[k] += start[k - 1];
    for (uint32_t r : rows) order[start[rank[c.codes[r]]]++] = r;
    return order;
  }
  // the rows themselves, compared by their values (a (key, row) pair a row took 800 MB over fifty million rows, and a
  // key made at each comparison was twice as slow); missing values last either way
  auto run = [&](auto less) {
    if (std::is_sorted(std::execution::par, rows.begin(), rows.end(), less)) {
      std::copy(std::execution::par, rows.begin(), rows.end(), order.begin());  // already in order (ticks by time)
    } else if (std::is_sorted(std::execution::par, rows.rbegin(), rows.rend(), less)) {
      // in the opposite order (ticks by time, descending): turned round, equal values put back in the data's order
      std::reverse_copy(rows.begin(), rows.end(), order.begin());
      for (size_t i = 0; i < order.size();) {
        size_t j = i + 1;
        while (j < order.size() && !less(order[i], order[j]) && !less(order[j], order[i])) ++j;
        if (j - i > 1) std::reverse(order.begin() + static_cast<std::ptrdiff_t>(i), order.begin() + static_cast<std::ptrdiff_t>(j));
        i = j;
      }
    } else {
      std::copy(std::execution::par, rows.begin(), rows.end(), order.begin());
      std::stable_sort(std::execution::par, order.begin(), order.end(), less);
    }
  };
  if (c.date) {
    constexpr int64_t kMissing = std::numeric_limits<int64_t>::min();
    const int64_t* t = c.ticks.data();
    if (desc) run([t](uint32_t a, uint32_t b) { return t[a] != kMissing && (t[b] == kMissing || t[b] < t[a]); });
    else run([t](uint32_t a, uint32_t b) { return t[a] != kMissing && (t[b] == kMissing || t[a] < t[b]); });
  } else {
    const double* x = c.num.data();
    if (desc) run([x](uint32_t a, uint32_t b) { return !std::isnan(x[a]) && (std::isnan(x[b]) || x[b] < x[a]); });
    else run([x](uint32_t a, uint32_t b) { return !std::isnan(x[a]) && (std::isnan(x[b]) || x[a] < x[b]); });
  }
  return order;
}

// the work: the rows a spec shows, and the statistics over them. Runs on a thread of its own. What the filters gave
// before is kept while they are the same: a sort only sorts
std::shared_ptr<const DvResult> Compute(const std::shared_ptr<const DvData>& data, const DvSpec& spec, const std::shared_ptr<const DvResult>& prev) {
  auto res = std::make_shared<DvResult>();
  const DvData& d = *data;
  res->filters = spec.filters;
  if (prev && prev->filters == spec.filters) {
    res->filtered = prev->filtered;
    res->stats = prev->stats;
  } else {
    auto rows = std::make_shared<std::vector<uint32_t>>(FilterRows(d, spec.filters));
    res->filtered = rows;
    // every number column's statistics over the rows shown (their order doesn't matter), once and not every frame
    res->stats.resize(d.cols.size());
    for (size_t c = 0; c < d.cols.size(); ++c) {
      const DvColumn& col = d.cols[c];
      if (col.data.text) continue;
      struct Acc {
        double sum = 0, lo = INFINITY, hi = -INFINITY;
        size_t n = 0;
      };
      const Acc a = std::transform_reduce(
          std::execution::par, rows->begin(), rows->end(), Acc{},
          [](Acc x, const Acc& y) {
            x.sum += y.sum, x.lo = std::min(x.lo, y.lo), x.hi = std::max(x.hi, y.hi), x.n += y.n;
            return x;
          },
          [&](uint32_t r) {
            const double v = NumAt(col, r);
            return std::isfinite(v) ? Acc{v, v, v, 1} : Acc{};
          });
      res->stats[c] = DvStats{a.n, a.n ? a.sum / static_cast<double>(a.n) : 0, a.lo, a.hi};
    }
  }
  if (spec.sort_col >= 0 && static_cast<size_t>(spec.sort_col) < d.cols.size())
    res->order = std::make_shared<const std::vector<uint32_t>>(SortRows(d.cols[static_cast<size_t>(spec.sort_col)].data, spec.sort_desc, *res->filtered));
  else
    res->order = res->filtered;
  return res;
}

// starts the work for the view's spec when none runs; a spec changed meanwhile waits for the running one to end
void StartWork(DataView& v) {
  if (v.running.valid() || !v.dirty) return;
  DvSpec spec;
  for (const auto& f : v.filter) spec.filters.emplace_back(f.data());
  spec.sort_col = v.sort_col;
  spec.sort_desc = v.sort_desc;
  auto promise = std::make_shared<std::promise<std::shared_ptr<const DvResult>>>();
  v.running = promise->get_future().share();
  v.dirty = false;
  std::thread([data = v.data, spec = std::move(spec), prev = v.shown, promise] {
    try {
      promise->set_value(Compute(data, spec, prev));
    } catch (...) {  // out of memory over hundreds of millions of rows: the rows shown stay
      promise->set_exception(std::current_exception());
    }
  }).detach();
}

// takes the finished work's rows, and starts the next spec's
void PollWork(DataView& v) {
  if (v.running.valid() && v.running.wait_for(std::chrono::seconds(0)) == std::future_status::ready) {
    try {
      v.shown = v.running.get();
      ++v.order_version;
    } catch (...) {
    }
    v.running = DvFuture();
  }
  StartWork(v);
}

bool Busy(const DataView& v) { return v.running.valid() || v.dirty; }

// the shown rows (at most 1,048,576) on a new sheet
void ToSheet(AppState& s, const DataView& v) {
  if (!v.shown) return;
  const DvData& d = *v.data;
  const std::vector<uint32_t>& order = *v.shown->order;
  const size_t n = std::min<size_t>(order.size(), 1048575);
  const uint32_t ncols = static_cast<uint32_t>(d.cols.size());
  std::vector<core::Value> vals;
  vals.reserve((n + 1) * ncols);
  for (const auto& c : d.cols) vals.push_back(core::Value::String(c.name));
  for (size_t i = 0; i < n; ++i) {
    const size_t r = order[i];
    for (const auto& c : d.cols) {
      if (c.data.text) {
        vals.push_back(core::Value::String(c.data.str(r)));
        continue;
      }
      const double x = NumAt(c, r);
      if (!std::isfinite(x)) vals.push_back(core::Value());
      else vals.push_back(core::Value::Number(c.data.date ? x / 86400.0 + 25569.0 : x));
    }
  }
  std::vector<std::pair<uint32_t, bool>> date_cols;  // a column, and whether it shows fractions of a second
  for (uint32_t k = 0; k < ncols; ++k) {
    if (d.cols[k].data.date) date_cols.emplace_back(k, d.cols[k].data.digits > 0);
  }
  const uint32_t id = s.engine->Call([&](engine::Document& doc) {
    doc.Begin(TR("Data View to Sheet"));
    const uint32_t sid = doc.AddSheet();
    doc.SetValues(sid, Rect{0, 0, static_cast<uint32_t>(n), ncols - 1}, vals, engine::kSrcUser);
    const uint32_t whole = doc.wb_mut().styles.mut().InternString("yyyy-mm-dd hh:mm:ss");
    const uint32_t frac = doc.wb_mut().styles.mut().InternString("yyyy-mm-dd hh:mm:ss.000");
    for (const auto& [k, ms] : date_cols) {
      const uint32_t fmt = ms ? frac : whole;
      doc.ModifyStyle(sid, Rect{1, k, static_cast<uint32_t>(n), k}, [fmt](model::Style& st) { st.numfmt = fmt; });
    }
    doc.Commit();
    return sid;
  });
  s.engine->Sync();
  s.snap = s.engine->Current();
  ActivateSheet(s, id);
  s.SetStatus(std::to_string(n) + TR(" rows written to a new sheet") + (n < order.size() ? TR(" (the sheet's limit)") : std::string()), 6.0);
}

}  // namespace

// dataview.open {title, columns: [{name, path, column}]} / dataview.close {id} / dataview.filter {id, column, filter} /
// dataview.sort {id, column, descending} / dataview.state {id}. A filter, a sort or a state that the work hasn't
// caught up with yet sets *wait: the caller waits for it off the UI thread and asks dataview.state again.
io::MV DataViewRequest(AppState& /*s*/, const std::string& m, const io::MV& p, std::string* err, std::function<void()>* wait) {
  auto& views = Views();
  if (m == "dataview.open") {
    auto data = std::make_shared<DvData>();
    if (const MV* cols = p.Get("columns")) {
      for (const MV& c : cols->a) {
        DvColumn col;
        col.name = c.GetStr("name");
        std::string why;
        if (!ReadNpy(FromUtf8(c.GetStr("path")), &col.data, &why, static_cast<int>(c.GetInt("column", -1)), NpyUse::View)) {
          *err = col.name + ": " + why;
          return MV();
        }
        const size_t n = col.data.rows();
        if (!data->cols.empty() && n != data->rows) {
          *err = col.name + " has " + std::to_string(n) + " rows, the others " + std::to_string(data->rows);
          return MV();
        }
        data->rows = n;
        data->cols.push_back(std::move(col));
      }
    }
    if (data->cols.empty()) {
      *err = "No columns";
      return MV();
    }
    if (data->rows > 0xFFFFFFFFull) {
      *err = "At most 4,294,967,295 rows";
      return MV();
    }
    DataView v;
    v.id = g_next_view++;
    v.title = p.GetStr("title", "Data");
    v.filter.resize(data->cols.size());
    for (auto& f : v.filter) f.fill(0);
    v.data = std::move(data);
    StartWork(v);
    const int64_t id = v.id;
    views[id] = std::move(v);
    ui::RequestRedrawIn(0.0);
    return MV::Int(id);
  }
  auto it = views.find(p.GetInt("id", 0));
  if (it == views.end()) {
    *err = "No data view " + std::to_string(p.GetInt("id", 0)) + " (it was closed)";
    return MV();
  }
  DataView& v = it->second;
  auto col_index = [&](const std::string& name) -> int {
    for (size_t c = 0; c < v.data->cols.size(); ++c) {
      if (engine::Lower(v.data->cols[c].name) == engine::Lower(name)) return static_cast<int>(c);
    }
    return -1;
  };
  ui::RequestRedrawIn(0.0);
  if (m == "dataview.close") {
    views.erase(it);
    return MV::Bool(true);
  }
  if (m == "dataview.filter") {
    const int c = col_index(p.GetStr("column"));
    if (c < 0) {
      *err = "No column " + p.GetStr("column");
      return MV();
    }
    std::snprintf(v.filter[static_cast<size_t>(c)].data(), v.filter[0].size(), "%s", p.GetStr("filter").c_str());
    v.dirty = true;
  } else if (m == "dataview.sort") {
    v.sort_col = p.GetStr("column").empty() ? -1 : col_index(p.GetStr("column"));
    v.sort_desc = p.GetBool("descending", false);
    v.dirty = true;
  } else if (m != "dataview.state") {
    *err = "Unknown data view request: " + m;
    return MV();
  }
  PollWork(v);
  if (Busy(v)) {  // the answer is the work's: wait for it (off this thread), then ask again
    if (wait) *wait = [f = v.running] { f.wait(); };
    return MV();
  }
  if (m != "dataview.state") return MV::Int(static_cast<int64_t>(v.shown->order->size()));
  const std::vector<uint32_t>& order = *v.shown->order;
  MV x = MV::Map();
  x.Set("rows", MV::Int(static_cast<int64_t>(v.data->rows)));
  x.Set("shown", MV::Int(static_cast<int64_t>(order.size())));
  MV first = MV::Array();  // the first shown row numbers (0-based in the data), for checks
  MV cells = MV::Array();  // and the texts they show, a list a row
  for (size_t i = 0; i < order.size() && i < 20; ++i) {
    first.Push(MV::Int(order[i]));
    MV row = MV::Array();
    for (const auto& c : v.data->cols) row.Push(MV::Str(Cell(c, order[i])));
    cells.Push(std::move(row));
  }
  x.Set("first", std::move(first));
  x.Set("cells", std::move(cells));
  return x;
}

// yc.data.view writes a DataFrame's columns into the temporary folder's ycview_<pid>_... (pid: the Python process
// writing them) and deletes the folder once YCGrid has read them (whole, at the open). A process that ended before
// that (a crash, a kill) left it, up to gigabytes for tens of millions of rows: such folders go at the next start,
// once their process is gone. save_columns' folders (yccols_...) hold the caller's files and are never touched.
void RemoveLeftDataViewFiles() {
  namespace fs = std::filesystem;
  std::error_code ec;
  std::vector<fs::path> left;
  for (fs::directory_iterator it(fs::path(TempFolder()), ec), end; !ec && it != end; it.increment(ec)) {
    const std::wstring name = it->path().filename().wstring();
    std::error_code dir_ec;
    if (name.rfind(L"ycview_", 0) != 0 || !it->is_directory(dir_ec)) continue;
    const DWORD pid = std::wcstoul(name.c_str() + 7, nullptr, 10);
    if (pid == 0) continue;
    if (HANDLE h = ::OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid)) {
      DWORD code = 0;
      const bool alive = ::GetExitCodeProcess(h, &code) && code == STILL_ACTIVE;
      ::CloseHandle(h);
      if (alive) continue;  // still writing or reading it
    } else if (::GetLastError() == ERROR_ACCESS_DENIED) {
      continue;  // a process that exists, of another user
    }
    left.push_back(it->path());
  }
  for (const fs::path& p : left) fs::remove_all(p, ec);
}

void DrawDataViews(AppState& s) {
  auto& views = Views();
  for (auto it = views.begin(); it != views.end();) {
    DataView& v = it->second;
    if (!v.open) {
      it = views.erase(it);
      continue;
    }
    PollWork(v);
    if (Busy(v)) ui::RequestRedrawIn(0.05);  // until the work comes back
    const DvData& d = *v.data;
    static const std::vector<uint32_t> kNone;
    const std::vector<uint32_t>& order = v.shown ? *v.shown->order : kNone;
    ImGui::SetNextWindowSize(ImVec2(S(900), S(560)), ImGuiCond_FirstUseEver);
    PlaceNewWindow(WindowPlace::Center);
    const std::string title = v.title + "  (" + Grouped(d.rows) + TR(" rows") + ")###yc_view" + std::to_string(v.id);
    if (ImGui::Begin(title.c_str(), &v.open, ImGuiWindowFlags_NoSavedSettings)) {
      // the footer: shown rows, statistics of one column, actions
      const float footer = ImGui::GetFrameHeightWithSpacing() * 1.6f;
      const ImGuiTableFlags tf = ImGuiTableFlags_ScrollX | ImGuiTableFlags_ScrollY | ImGuiTableFlags_RowBg | ImGuiTableFlags_BordersInnerV |
                                 ImGuiTableFlags_Resizable | ImGuiTableFlags_Sortable | ImGuiTableFlags_SortTristate | ImGuiTableFlags_Hideable;
      const int ncols = static_cast<int>(d.cols.size()) + 1;
      if (ImGui::BeginTable("##data", ncols, tf, ImVec2(0, -footer))) {
        ImGui::TableSetupScrollFreeze(1, 2);
        ImGui::TableSetupColumn("#", ImGuiTableColumnFlags_NoSort | ImGuiTableColumnFlags_WidthFixed, S(70));
        for (const auto& c : d.cols) {
          if (c.data.date) {  // wide enough for its whole time (cut to "2026-01-" at the default width)
            const std::string sample = WallText(0, 0, c.data.digits);
            ImGui::TableSetupColumn(c.name.c_str(), ImGuiTableColumnFlags_PreferSortDescending | ImGuiTableColumnFlags_WidthFixed,
                                    ImGui::CalcTextSize(sample.c_str()).x + ImGui::GetStyle().CellPadding.x * 2 + S(4));
          } else {
            ImGui::TableSetupColumn(c.name.c_str(), c.data.text ? ImGuiTableColumnFlags_None : ImGuiTableColumnFlags_PreferSortDescending);
          }
        }
        ImGui::TableHeadersRow();
        if (ImGuiTableSortSpecs* ss = ImGui::TableGetSortSpecs(); ss && ss->SpecsDirty) {
          v.sort_col = ss->SpecsCount ? ss->Specs[0].ColumnIndex - 1 : -1;
          v.sort_desc = ss->SpecsCount && ss->Specs[0].SortDirection == ImGuiSortDirection_Descending;
          ss->SpecsDirty = false;
          v.dirty = true;
          StartWork(v);
        }
        // the filter row: ">100", "a..b", text
        ImGui::TableNextRow();
        ImGui::TableNextColumn();
        ImGui::TextDisabled("%s", TR("filter"));
        for (size_t c = 0; c < d.cols.size(); ++c) {
          ImGui::TableNextColumn();
          ImGui::SetNextItemWidth(-1);
          ImGui::PushID(static_cast<int>(c));
          const char* hint = d.cols[c].data.text ? TR("contains") : d.cols[c].data.date ? ">2026-01-02 09:00" : ">x  <x  a..b";
          if (ImGui::InputTextWithHint("##f", hint, v.filter[c].data(), v.filter[c].size())) {
            v.dirty = true;
            StartWork(v);
          }
          ImGui::PopID();
        }
        ImGuiListClipper clip;
        clip.Begin(static_cast<int>(std::min<size_t>(order.size(), 0x7FFFFFFF)));
        while (clip.Step()) {
          for (int i = clip.DisplayStart; i < clip.DisplayEnd; ++i) {
            const size_t r = order[static_cast<size_t>(i)];
            ImGui::TableNextRow();
            ImGui::TableNextColumn();
            ImGui::TextDisabled("%zu", r + 1);
            for (const auto& c : d.cols) {
              ImGui::TableNextColumn();
              const std::string t = Cell(c, r);
              if (!c.data.text) {  // numbers to the right
                const float w = ImGui::CalcTextSize(t.c_str()).x;
                ImGui::SetCursorPosX(ImGui::GetCursorPosX() + std::max(0.0f, ImGui::GetContentRegionAvail().x - w));
              }
              ImGui::TextUnformatted(t.c_str());
            }
          }
        }
        ImGui::EndTable();
      }
      ImGui::Text("%s %s / %s", TR("Rows shown:"), Grouped(order.size()).c_str(), Grouped(d.rows).c_str());
      if (Busy(v)) {
        ImGui::SameLine();
        ImGui::TextDisabled("%s", TR("Working..."));
      }
      ImGui::SameLine();
      ImGui::SetNextItemWidth(S(160));
      std::vector<const char*> names;
      for (const auto& c : d.cols) names.push_back(c.name.c_str());
      ui::Combo("##stat", &v.stats_col, names.data(), static_cast<int>(names.size()));
      ImGui::SameLine();
      if (ImGui::Button(TR("To Sheet"))) ToSheet(s, v);
      ImGui::SetItemTooltip("%s", TR("Write the shown rows (at most 1,048,575) to a new sheet."));
      if (v.shown && v.stats_col >= 0 && static_cast<size_t>(v.stats_col) < d.cols.size() && !d.cols[static_cast<size_t>(v.stats_col)].data.text) {
        const auto& c = d.cols[static_cast<size_t>(v.stats_col)];
        const DvStats& st = v.shown->stats[static_cast<size_t>(v.stats_col)];
        ImGui::SameLine();
        if (st.n)
          ImGui::TextDisabled("n %s   %s %s   %s %s   %s %s", Grouped(st.n).c_str(), TR("mean"), Number(c, st.mean).c_str(), TR("min"),
                              Number(c, st.lo).c_str(), TR("max"), Number(c, st.hi).c_str());
      }
    }
    ImGui::End();
    ++it;
  }
}

}  // namespace yc::app
