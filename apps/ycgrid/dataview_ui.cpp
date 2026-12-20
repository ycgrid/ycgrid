// SPDX-License-Identifier: Apache-2.0
// dataview_ui.cpp - [YC] Data View: a read-only window over tens of millions of rows of columnar data (yc.data.view).
// The columns stay where they were handed over (a shared memory section, mapped .npy files: column_source.cpp) in
// their own types; filtering and sorting (engine/column_view.h) run on a thread of their own, the window drawing the
// rows it had, and a block of rows can go to a sheet.
#include "app_state.h"
#include "core/i18n.h"
#include "python_bridge.h"
#include "settings.h"

#include "engine/column_view.h"
#include "engine/engine.h"
#include "frame/frame_context.h"

#include "imgui.h"
#include "imgui_internal.h"
#include "yc_ui_items.h"

#include <algorithm>
#include <array>
#include <atomic>
#include <chrono>
#include <cmath>
#include <cstdio>
#include <cstring>
#include <filesystem>
#include <functional>
#include <future>
#include <map>
#include <memory>
#include <string>
#include <thread>
#include <vector>

namespace yc::app {

using io::MV;
using ui::S;
namespace cv = engine::cols;

namespace {

// the rows a spec shows: the filters it was made for, the rows they let through (in the data's order), and those
// rows as shown (sorted, or the same list)
struct DvResult {
  std::vector<cv::Pred> preds;
  cv::Rows filtered, order;
};
using DvFuture = std::shared_future<std::shared_ptr<const DvResult>>;

struct DvSpec {
  std::vector<std::string> filters;
  int sort_col = -1;
  bool sort_desc = false;
};

struct DvStatsJob {  // one column's statistics over the rows shown, worked out beside the window
  int col = -1;
  uint64_t of = 0;  // the shown result's version it is for
  std::shared_future<cv::Stats> result;
};

struct DataView {
  int64_t id = 0;
  std::string title;
  std::shared_ptr<const cv::Table> table;
  std::vector<std::array<char, 96>> filter;  // the filter row's boxes
  int sort_col = -1;
  bool sort_desc = false;
  bool open = true;
  bool dirty = true;                          // the spec changed since the work running or done began
  std::shared_ptr<const DvResult> shown;      // the last finished work (null before the first)
  DvFuture running;                           // the work under way, if any
  std::shared_ptr<std::atomic<bool>> cancel;  // tells the work under way that a newer spec waits
  int stats_col = 0;
  DvStatsJob stats;
  uint64_t shown_version = 0;  // bumped whenever `shown` changes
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

bool Same(const std::vector<cv::Pred>& a, const std::vector<cv::Pred>& b) {
  if (a.size() != b.size()) return false;
  for (size_t i = 0; i < a.size(); ++i) {
    if (!cv::Narrows(a[i], b[i]) || !cv::Narrows(b[i], a[i])) return false;
  }
  return true;
}

// the work, on a thread of its own: the filters (only the rows shown before when they only narrow), then the sorted
// order the column keeps, cut to those rows. Null when a newer spec cancelled it
std::shared_ptr<const DvResult> Compute(const std::shared_ptr<const cv::Table>& t, const DvSpec& spec, const std::shared_ptr<const DvResult>& prev,
                                        const std::atomic<bool>* cancel) {
  auto res = std::make_shared<DvResult>();
  for (size_t c = 0; c < t->cols.size(); ++c) res->preds.push_back(cv::Compile(t->cols[c], c < spec.filters.size() ? spec.filters[c] : std::string()));
  if (prev && Same(res->preds, prev->preds)) res->filtered = prev->filtered;
  else res->filtered = cv::Filter(*t, res->preds, prev ? prev->filtered : nullptr, prev ? &prev->preds : nullptr, cancel);
  if (!res->filtered) return nullptr;
  if (spec.sort_col >= 0 && static_cast<size_t>(spec.sort_col) < t->cols.size()) {
    const cv::Rows sorted = cv::Sorted(t->cols[static_cast<size_t>(spec.sort_col)], spec.sort_desc, cancel);
    res->order = cv::Keep(sorted, res->filtered, t->rows, cancel);
    if (!res->order) return nullptr;
  } else {
    res->order = res->filtered;
  }
  return res;
}

// starts the work for the view's spec when none runs; a running one is told to stop and the spec waits for it
void StartWork(DataView& v) {
  if (!v.dirty) return;
  if (v.running.valid()) {
    if (v.cancel) v.cancel->store(true);
    return;
  }
  DvSpec spec;
  for (const auto& f : v.filter) spec.filters.emplace_back(f.data());
  spec.sort_col = v.sort_col;
  spec.sort_desc = v.sort_desc;
  auto promise = std::make_shared<std::promise<std::shared_ptr<const DvResult>>>();
  v.running = promise->get_future().share();
  v.cancel = std::make_shared<std::atomic<bool>>(false);
  v.dirty = false;
  std::thread([table = v.table, spec = std::move(spec), prev = v.shown, cancel = v.cancel, promise] {
    try {
      promise->set_value(Compute(table, spec, prev, cancel.get()));
    } catch (...) {  // out of memory over hundreds of millions of rows: the rows shown stay
      promise->set_exception(std::current_exception());
    }
  }).detach();
}

// takes the finished work's rows (unless cancelled), and starts the next spec's
void PollWork(DataView& v) {
  if (v.running.valid() && v.running.wait_for(std::chrono::seconds(0)) == std::future_status::ready) {
    try {
      if (auto r = v.running.get()) v.shown = std::move(r), ++v.shown_version;
    } catch (...) {
    }
    v.running = DvFuture();
    v.cancel.reset();
  }
  StartWork(v);
}

bool Busy(const DataView& v) { return v.running.valid() || v.dirty; }

// the shown rows (at most 1,048,576) on a new sheet
void ToSheet(AppState& s, const DataView& v) {
  if (!v.shown) return;
  const cv::Table& t = *v.table;
  const std::vector<uint32_t>& order = *v.shown->order;
  const size_t n = std::min<size_t>(order.size(), 1048575);
  const uint32_t ncols = static_cast<uint32_t>(t.cols.size());
  std::vector<core::Value> vals;
  vals.reserve((n + 1) * ncols);
  for (const auto& c : t.cols) vals.push_back(core::Value::String(c.name));
  for (size_t i = 0; i < n; ++i) {
    const size_t r = order[i];
    for (const auto& c : t.cols) {
      if (c.Missing(r)) vals.push_back(core::Value());
      else if (c.IsText()) vals.push_back(core::Value::String(cv::Text(c, r)));
      else vals.push_back(core::Value::Number(c.IsTime() ? c.Number(r) / 86400.0 + 25569.0 : c.Number(r)));
    }
  }
  std::vector<std::pair<uint32_t, bool>> date_cols;  // a column, and whether it shows fractions of a second
  for (uint32_t k = 0; k < ncols; ++k) {
    if (t.cols[k].IsTime()) date_cols.emplace_back(k, t.cols[k].digits > 0);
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

// dataview.open {title, + the columns LoadViewTable read: given as `table`} / dataview.close {id} / dataview.filter
// {id, column, filter} / dataview.sort {id, column, descending} / dataview.state {id}. A filter, a sort or a state the
// work hasn't caught up with yet sets *wait: the caller waits for it off the UI thread and asks dataview.state again.
io::MV DataViewRequest(AppState& /*s*/, const std::string& m, const io::MV& p, std::string* err, std::function<void()>* wait,
                       std::shared_ptr<const engine::cols::Table> table) {
  auto& views = Views();
  if (m == "dataview.open") {
    if (!table) {
      *err = "No columns";
      return MV();
    }
    DataView v;
    v.id = g_next_view++;
    v.title = p.GetStr("title", "Data");
    v.filter.resize(table->cols.size());
    for (auto& f : v.filter) f.fill(0);
    v.table = std::move(table);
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
    for (size_t c = 0; c < v.table->cols.size(); ++c) {
      if (engine::Lower(v.table->cols[c].name) == engine::Lower(name)) return static_cast<int>(c);
    }
    return -1;
  };
  ui::RequestRedrawIn(0.0);
  if (m == "dataview.close") {
    if (v.cancel) v.cancel->store(true);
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
    const std::string col = p.GetStr("column");
    v.sort_col = col.empty() ? -1 : col_index(col);
    if (!col.empty() && v.sort_col < 0) {
      *err = "No column " + col;
      return MV();
    }
    v.sort_desc = p.GetBool("descending", false);
    v.dirty = true;
  } else if (m != "dataview.state") {
    *err = "Unknown data view request: " + m;
    return MV();
  }
  PollWork(v);
  if (Busy(v) || !v.shown) {  // the answer is the work's: wait for it (off this thread), then ask again
    if (wait && v.running.valid()) *wait = [f = v.running] { f.wait(); };
    return MV();
  }
  if (m != "dataview.state") return MV::Int(static_cast<int64_t>(v.shown->order->size()));
  const std::vector<uint32_t>& order = *v.shown->order;
  MV x = MV::Map();
  x.Set("rows", MV::Int(static_cast<int64_t>(v.table->rows)));
  x.Set("shown", MV::Int(static_cast<int64_t>(order.size())));
  MV first = MV::Array();  // the first shown row numbers (0-based in the data), for checks
  MV cells = MV::Array();  // and the texts they show, a list a row
  for (size_t i = 0; i < order.size() && i < 20; ++i) {
    first.Push(MV::Int(order[i]));
    MV row = MV::Array();
    for (const auto& c : v.table->cols) row.Push(MV::Str(cv::Text(c, order[i])));
    cells.Push(std::move(row));
  }
  x.Set("first", std::move(first));
  x.Set("cells", std::move(cells));
  MV types = MV::Array();  // each column's type as read, for checks
  static const char* kNames[] = {"i1", "i2", "i4", "i8", "u1", "u2", "u4", "u8", "f4", "f8", "b1", "time", "dict"};
  for (const auto& c : v.table->cols) types.Push(MV::Str(kNames[static_cast<int>(c.type)]));
  x.Set("types", std::move(types));
  return x;
}

// Earlier versions of yc.data.view wrote a DataFrame's columns into the temporary folder's ycview_<pid>_... and
// deleted the folder once YCGrid had read them; a process that ended first (a crash) left it, up to gigabytes. Such
// folders go at the next start, once their process is gone (the columns go through shared memory now). save_columns'
// folders (yccols_...) hold the caller's files and are never touched.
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
      if (v.cancel) v.cancel->store(true);
      it = views.erase(it);
      continue;
    }
    PollWork(v);
    if (Busy(v)) ui::RequestRedrawIn(0.05);  // until the work comes back
    const cv::Table& t = *v.table;
    static const std::vector<uint32_t> kNone;
    const std::vector<uint32_t>& order = v.shown ? *v.shown->order : kNone;
    ImGui::SetNextWindowSize(ImVec2(S(900), S(560)), ImGuiCond_FirstUseEver);
    PlaceNewWindow(WindowPlace::Center);
    const std::string title = v.title + "  (" + Grouped(t.rows) + TR(" rows") + ")###yc_view" + std::to_string(v.id);
    if (ImGui::Begin(title.c_str(), &v.open, ImGuiWindowFlags_NoSavedSettings)) {
      // the footer: shown rows, statistics of one column, actions
      const float footer = ImGui::GetFrameHeightWithSpacing() * 1.6f;
      const ImGuiTableFlags tf = ImGuiTableFlags_ScrollX | ImGuiTableFlags_ScrollY | ImGuiTableFlags_RowBg | ImGuiTableFlags_BordersInnerV |
                                 ImGuiTableFlags_Resizable | ImGuiTableFlags_Sortable | ImGuiTableFlags_SortTristate | ImGuiTableFlags_Hideable;
      const int ncols = static_cast<int>(t.cols.size()) + 1;
      if (ImGui::BeginTable("##data", ncols, tf, ImVec2(0, -footer))) {
        ImGui::TableSetupScrollFreeze(1, 2);
        ImGui::TableSetupColumn("#", ImGuiTableColumnFlags_NoSort | ImGuiTableColumnFlags_WidthFixed, S(70));
        for (const auto& c : t.cols) {
          if (c.IsTime()) {  // wide enough for its whole time (cut to "2026-01-" at the default width)
            const std::string sample = cv::WallText(0, 0, c.digits);
            ImGui::TableSetupColumn(c.name.c_str(), ImGuiTableColumnFlags_PreferSortDescending | ImGuiTableColumnFlags_WidthFixed,
                                    ImGui::CalcTextSize(sample.c_str()).x + ImGui::GetStyle().CellPadding.x * 2 + S(4));
          } else {
            ImGui::TableSetupColumn(c.name.c_str(), c.IsText() ? ImGuiTableColumnFlags_None : ImGuiTableColumnFlags_PreferSortDescending);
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
        for (size_t c = 0; c < t.cols.size(); ++c) {
          ImGui::TableNextColumn();
          ImGui::SetNextItemWidth(-1);
          ImGui::PushID(static_cast<int>(c));
          const char* hint = t.cols[c].IsText() ? TR("contains") : t.cols[c].IsTime() ? ">2026-01-02 09:00" : ">x  <x  a..b";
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
            for (const auto& c : t.cols) {
              ImGui::TableNextColumn();
              const std::string txt = cv::Text(c, r);
              if (!c.IsText()) {  // numbers to the right
                const float w = ImGui::CalcTextSize(txt.c_str()).x;
                ImGui::SetCursorPosX(ImGui::GetCursorPosX() + std::max(0.0f, ImGui::GetContentRegionAvail().x - w));
              }
              ImGui::TextUnformatted(txt.c_str());
            }
          }
        }
        ImGui::EndTable();
      }
      ImGui::Text("%s %s / %s", TR("Rows shown:"), Grouped(order.size()).c_str(), Grouped(t.rows).c_str());
      if (Busy(v)) {
        ImGui::SameLine();
        ImGui::TextDisabled("%s", TR("Working..."));
      }
      ImGui::SameLine();
      ImGui::SetNextItemWidth(S(160));
      std::vector<const char*> names;
      for (const auto& c : t.cols) names.push_back(c.name.c_str());
      ui::Combo("##stat", &v.stats_col, names.data(), static_cast<int>(names.size()));
      ImGui::SameLine();
      if (ImGui::Button(TR("To Sheet"))) ToSheet(s, v);
      ImGui::SetItemTooltip("%s", TR("Write the shown rows (at most 1,048,575) to a new sheet."));
      if (v.shown && v.stats_col >= 0 && static_cast<size_t>(v.stats_col) < t.cols.size() && !t.cols[static_cast<size_t>(v.stats_col)].IsText()) {
        // the statistics of the column picked over the rows shown, worked out beside the window
        if (v.stats.col != v.stats_col || v.stats.of != v.shown_version) {
          v.stats.col = v.stats_col, v.stats.of = v.shown_version;
          auto promise = std::make_shared<std::promise<cv::Stats>>();
          v.stats.result = promise->get_future().share();
          std::thread([table = v.table, col = static_cast<size_t>(v.stats_col), rows = v.shown->filtered, promise] {
            try {
              promise->set_value(cv::StatsOf(table->cols[col], rows));
            } catch (...) {
              promise->set_exception(std::current_exception());
            }
          }).detach();
        }
        const auto& c = t.cols[static_cast<size_t>(v.stats_col)];
        ImGui::SameLine();
        if (v.stats.result.wait_for(std::chrono::seconds(0)) != std::future_status::ready) {
          ui::RequestRedrawIn(0.05);
        } else {
          cv::Stats st{};
          try {
            st = v.stats.result.get();
          } catch (...) {
          }
          if (st.n)
            ImGui::TextDisabled("n %s   %s %s   %s %s   %s %s", Grouped(st.n).c_str(), TR("mean"), cv::NumberText(c, st.mean).c_str(), TR("min"),
                                cv::NumberText(c, st.lo).c_str(), TR("max"), cv::NumberText(c, st.hi).c_str());
        }
      }
    }
    ImGui::End();
    ++it;
  }
}

}  // namespace yc::app
