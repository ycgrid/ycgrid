// SPDX-License-Identifier: Apache-2.0
// links_ui.cpp - links to other workbooks: reading their values (when the workbook opens and when a source is saved),
// Data > Edit Links (Update Values, Change Source, Open Source, Break Link)
#include "app_state.h"
#include "core/i18n.h"
#include "workers.h"

#include "commands/command_registry.h"
#include "engine/external.h"
#include "engine/tile_iter.h"
#include "frame/frame_context.h"
#include "icons/yc_icons.h"
#include "io/csv.h"
#include "io/xlsx.h"
#include "io/ycg.h"

#include "imgui.h"

#include <windows.h>
#include <commdlg.h>

#include <ctime>
#include <filesystem>
#include <map>

namespace yc::app {

using engine::Document;
using ui::S;
namespace fs = std::filesystem;

namespace {

// What each source's file was when it was last read (the link's path and its number of sheets -> the file's time), for
// the window and for the file thread that looks at the files. A source that wasn't found is kept as the earliest time
// there is: said once, and read when it is there.
struct Seen {
  std::mutex mu;
  std::map<std::string, fs::file_time_type> times;
};
const std::shared_ptr<Seen> g_seen = std::make_shared<Seen>();
std::string g_seen_book;  // the workbook the times belong to
int g_sel = 0;

std::string SeenKey(const std::string& path, size_t sheets) { return path + "\n" + std::to_string(sheets); }

std::string Lower(std::string s) {
  for (char& c : s) c = static_cast<char>(std::tolower(static_cast<unsigned char>(c)));
  return s;
}

// where a source is: its path, else the same name next to the workbook (`book`: its file). Any thread.
std::wstring ResolveSource(const std::wstring& book, const std::string& path) {
  std::error_code ec;
  const std::wstring w = FromUtf8(path);
  if (!w.empty() && fs::exists(w, ec)) return fs::absolute(w, ec).wstring();
  const std::wstring name = fs::path(w).filename().wstring();
  if (!book.empty()) {
    const fs::path here = fs::path(book).parent_path() / name;
    if (fs::exists(here, ec)) return here.wstring();
  }
  return {};
}

// a link's source as it was read
struct LinkRead {
  std::string from;  // the link's path, and the sheets asked for
  size_t sheets = 0;
  std::wstring src;  // the file found for it ("": none)
  fs::file_time_type time = fs::file_time_type::min();  // the file's, before it was read
  std::string error;
  std::vector<std::map<uint64_t, core::Value>> values;
};

// Reads a link's source: the values of the sheets the workbook's formulas name. Any thread (nothing of the window).
LinkRead ReadLink(const std::wstring& book, const std::string& path, const std::vector<std::string>& sheets) {
  LinkRead out;
  out.from = path;
  out.sheets = sheets.size();
  out.src = ResolveSource(book, path);
  out.values.resize(sheets.size());
  if (out.src.empty()) {
    out.error = TR("The source wasn't found: ") + path;
    return out;
  }
  const std::wstring& src = out.src;
  std::error_code ec;
  out.time = fs::last_write_time(src, ec);
  model::Workbook wb;
  bool ok = false;
  try {
    if (io::IsXlsxPath(src)) {
      ok = io::ImportXlsx(src, &wb, &out.error, nullptr);
    } else if (Lower(ToUtf8(fs::path(src).extension().wstring())) == ".csv") {
      ok = io::ImportCsv(src, &wb, &out.error);
      if (ok && !wb.sheets.empty()) wb.sheets[0].mut().name = ToUtf8(fs::path(src).stem().wstring());  // a CSV's one sheet has the file's name
    } else {
      io::LoadResult r = io::LoadYcg(src);
      ok = r.ok;
      if (r.needs_password) out.error = TR("The source is encrypted: open it in YCGrid to read it");
      else if (!r.ok) out.error = r.error;
      wb = std::move(r.wb);
    }
  } catch (const std::exception& e) {  // a crafted source (sizes that don't fit in memory): an error, not a crash
    ok = false;
    out.error = TR("The file can't be read: ") + std::string(e.what());
  }
  if (!ok) return out;
  for (size_t si = 0; si < sheets.size(); ++si) {
    const int32_t idx = wb.FindSheet(sheets[si]);
    if (idx < 0) continue;
    const model::Sheet& sh = *wb.sheets[static_cast<size_t>(idx)];
    if (!sh.has_used) continue;
    size_t n = 0;
    engine::ForEachValueRowMajor(sh, sh.used, [&](uint32_t r, uint32_t c, const core::Value& v) {
      if (c < 0x10000) out.values[si][(uint64_t{r} << 16) | c] = v;
      return ++n < 4000000;
    });
  }
  return out;
}

// what was read goes to the engine, and its file's time is the one seen
void ApplyLink(AppState& s, size_t link, LinkRead&& r) {
  {
    std::lock_guard<std::mutex> lk(g_seen->mu);
    g_seen->times[SeenKey(r.from, r.sheets)] = r.time;
  }
  const std::string resolved = r.src.empty() ? std::string() : ToUtf8(r.src);
  const double now = static_cast<double>(std::time(nullptr));
  s.engine->Post([link, values = std::move(r.values), now, error = std::move(r.error), resolved, from = std::move(r.from)](Document& d) mutable {
    d.SetExternalValues(link, std::move(values), now, error, resolved, &from);
  });
}

}  // namespace

// read a link's source and hand its values to the engine; false with *err
bool UpdateLink(AppState& s, size_t link, std::string* err) {
  if (!s.snap || link >= s.snap->wb.external_links->size()) return false;
  const model::ExternalLink& l = (*s.snap->wb.external_links)[link];
  if (l.path.empty()) return false;  // a broken link
  LinkRead r = ReadLink(s.file_path, l.path, l.sheets);
  const std::string error = r.error;
  ApplyLink(s, link, std::move(r));
  if (err) *err = error;
  return error.empty();
}

bool UpdateAllLinks(AppState& s, std::string* first_err) {
  bool all = true;
  const size_t n = s.snap ? s.snap->wb.external_links->size() : 0;
  for (size_t i = 0; i < n; ++i) {
    if ((*s.snap->wb.external_links)[i].path.empty()) continue;
    std::string e;
    if (!UpdateLink(s, i, &e)) {
      all = false;
      if (first_err && first_err->empty()) *first_err = e;
    }
  }
  return all;
}

void UpdateLinksUi(AppState& s) {
  if (!s.snap) return;
  const auto& links = *s.snap->wb.external_links;
  // Another workbook (opened, or new): none of its sources has been read. The look below reads each once, as it reads
  // one that was saved again; until then the cells show what the workbook was saved with.
  const std::string book = ToUtf8(s.file_path);
  if (book != g_seen_book) {
    g_seen_book = book;
    std::lock_guard<std::mutex> lk(g_seen->mu);
    g_seen->times.clear();
  }
  // A source saved again (also from another YCGrid window) is read again, like Excel's live links. A file thread looks
  // at the sources every two seconds and reads those that aren't as they were read (workers.h). Looked at and read on
  // this thread, a source on a network drive that had stopped answering held the window for twenty seconds, again and
  // again and when the workbook opened, and a large source held it for as long as it took to read.
  if (links.empty()) return;
  ui::RequestRedrawIn(2.0);  // an idle window still looks again
  struct Ask {
    std::string path;
    std::vector<std::string> sheets;
  };
  std::vector<Ask> asks;
  std::wstring key = s.file_path;
  for (const auto& l : links) {
    if (l.path.empty()) continue;
    asks.push_back({l.path, l.sheets});
    key += L"\n" + FromUtf8(l.path) + L"\n" + std::to_wstring(l.sheets.size());
  }
  static Looked<std::vector<LinkRead>> looked;
  static uint64_t acted_on = 0;
  uint64_t seq = 0;
  const auto found = looked.Get(
      key, 2.0,
      [asks = std::move(asks), book = s.file_path, seen = g_seen] {
        std::vector<LinkRead> out;
        for (const Ask& a : asks) {
          const std::wstring src = ResolveSource(book, a.path);
          std::error_code ec;
          const auto t = src.empty() ? fs::file_time_type::min() : fs::last_write_time(src, ec);
          if (ec) continue;  // can't tell now
          {
            std::lock_guard<std::mutex> lk(seen->mu);
            const auto it = seen->times.find(SeenKey(a.path, a.sheets.size()));
            if (it != seen->times.end() && it->second == t) continue;
          }
          out.push_back(ReadLink(book, a.path, a.sheets));
        }
        return out;
      },
      &seq);
  if (!found || seq == acted_on) return;
  acted_on = seq;
  for (LinkRead& r : *found) {
    for (size_t i = 0; i < links.size(); ++i) {
      if (links[i].path != r.from || links[i].sheets.size() != r.sheets) continue;
      ApplyLink(s, i, std::move(r));
      break;
    }
  }
  found->clear();
}

void RegisterLinkCommands(AppState& s) {
  ui::Command c;
  c.id = "EditLinks";
  c.label = TR("Edit\nLinks");
  c.icon = ui::icon::Link;
  c.tip_desc = TR("See and update the workbooks this workbook's formulas refer to.");
  ui::Commands().Add(std::move(c)).execute = [&s](ui::Command&) { s.OpenDialog(Dialog::EditLinks); };
}

void DrawLinksDialog(AppState& s) {
  if (auto* c = ui::Commands().Find("EditLinks")) {
    bool any = false;
    if (s.snap) {
      for (const auto& l : *s.snap->wb.external_links) any = any || !l.path.empty();
    }
    c->enabled = any;
  }
  if (s.dialog != Dialog::EditLinks) return;
  const char* title = TR("Edit Links");
  if (s.dialog_open_request) {
    ImGui::OpenPopup(title);
    s.dialog_open_request = false;
  }
  ImGui::SetNextWindowPos(ImGui::GetMainViewport()->GetCenter(), ImGuiCond_Appearing, ImVec2(0.5f, 0.5f));
  // the list (560) and the buttons beside it (150), with the dialog's margins: a fitted width left no right margin
  ImGui::SetNextWindowSize(ImVec2(S(760), 0), ImGuiCond_Appearing);
  bool open = true;
  if (!BeginModal(title, &open, ImGuiWindowFlags_NoSavedSettings | ImGuiWindowFlags_AlwaysAutoResize)) return;
  const auto& links = *s.snap->wb.external_links;
  std::vector<size_t> rows;
  for (size_t i = 0; i < links.size(); ++i) {
    if (!links[i].path.empty()) rows.push_back(i);
  }
  g_sel = std::clamp(g_sel, 0, std::max(0, static_cast<int>(rows.size()) - 1));
  if (ImGui::BeginTable("##links", 4, ImGuiTableFlags_Borders | ImGuiTableFlags_RowBg | ImGuiTableFlags_ScrollY, ImVec2(S(560), S(260)))) {
    ImGui::TableSetupColumn(TR("Source"), ImGuiTableColumnFlags_WidthStretch, 2.0f);
    ImGui::TableSetupColumn(TR("Type"), ImGuiTableColumnFlags_WidthFixed, S(80));
    ImGui::TableSetupColumn(TR("Updated"), ImGuiTableColumnFlags_WidthFixed, S(130));
    ImGui::TableSetupColumn(TR("Status"), ImGuiTableColumnFlags_WidthStretch, 1.0f);
    ImGui::TableHeadersRow();
    for (size_t k = 0; k < rows.size(); ++k) {
      const auto& l = links[rows[k]];
      ImGui::TableNextRow();
      ImGui::TableSetColumnIndex(0);
      ImGui::PushID(static_cast<int>(k));
      if (ImGui::Selectable(ToUtf8(fs::path(FromUtf8(l.path)).filename().wstring()).c_str(), g_sel == static_cast<int>(k), ImGuiSelectableFlags_SpanAllColumns))
        g_sel = static_cast<int>(k);
      if (ImGui::IsItemHovered()) ImGui::SetTooltip("%s", l.path.c_str());
      ImGui::PopID();
      ImGui::TableSetColumnIndex(1);
      ImGui::TextUnformatted(TR("Worksheet"));
      ImGui::TableSetColumnIndex(2);
      if (l.updated > 0) {
        const std::time_t tt = static_cast<std::time_t>(l.updated);
        std::tm lt{};
        localtime_s(&lt, &tt);
        char b[32];
        std::strftime(b, sizeof b, "%Y-%m-%d %H:%M", &lt);
        ImGui::TextUnformatted(b);
      } else {
        ImGui::TextDisabled("%s", TR("Never"));
      }
      ImGui::TableSetColumnIndex(3);
      if (l.error.empty()) ImGui::TextUnformatted(l.updated > 0 ? TR("OK") : TR("Unknown"));
      else ImGui::TextColored(ImVec4(0.75f, 0.2f, 0.2f, 1), "%s", l.error.c_str());
    }
    ImGui::EndTable();
  }
  ImGui::SameLine();
  ImGui::BeginGroup();
  const bool has = !rows.empty();
  const size_t cur = has ? rows[static_cast<size_t>(g_sel)] : 0;
  ImGui::BeginDisabled(!has);
  const ImVec2 bw(S(150), 0);
  if (ImGui::Button(TR("Update Values"), bw)) {
    std::string e;
    if (!UpdateLink(s, cur, &e)) s.ShowMessage("YCGrid", e);
  }
  if (ImGui::Button(TR("Change Source..."), bw)) {
    wchar_t file[MAX_PATH * 4] = L"";
    OPENFILENAMEW ofn{sizeof(ofn)};
    ofn.hwndOwner = s.hwnd;
    ofn.lpstrFilter = L"Workbooks (*.ycg;*.xlsx;*.xlsm;*.csv)\0*.ycg;*.xlsx;*.xlsm;*.csv\0All files\0*.*\0";
    ofn.lpstrFile = file;
    ofn.nMaxFile = static_cast<DWORD>(std::size(file));
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_NOCHANGEDIR;
    std::wstring answer;
    const bool hidden = NoFileDialog(s.hwnd, TR("Change Source"), &answer);
    if (hidden ? !answer.empty() : ::GetOpenFileNameW(&ofn) != 0) {
      const std::string p = ToUtf8(hidden ? answer : std::wstring(file));
      s.engine->Call([&](Document& d) { d.ChangeLinkSource(cur, p); });
      s.engine->Sync();
      s.snap = s.engine->Current();
      std::string e;
      if (!UpdateLink(s, cur, &e)) s.ShowMessage("YCGrid", e);
    }
  }
  if (ImGui::Button(TR("Open Source"), bw)) {
    const std::wstring src = ResolveSource(s.file_path, links[cur].path);
    if (src.empty()) s.ShowError("YCGrid", TR("The source wasn't found: ") + links[cur].path);
    else OpenInNewWindow(src);
  }
  if (ImGui::Button(TR("Break Link"), bw)) {
    s.engine->PostUser(TR("Break Link"), [cur](Document& d) { d.BreakLink(cur); });
  }
  ImGui::EndDisabled();
  ImGui::EndGroup();
  ImGui::Separator();
  ImGui::TextDisabled("%s", TR("Values are read when the workbook opens and whenever a source is saved."));
  ImGui::SameLine(ImGui::GetStyle().WindowPadding.x + S(560) + ImGui::GetStyle().ItemSpacing.x + S(150) - S(96));  // under the buttons
  bool close = !open || ImGui::IsKeyPressed(ImGuiKey_Escape);
  if (ImGui::Button(TR("Close"), ImVec2(S(96), 0))) close = true;
  if (close) {
    ImGui::CloseCurrentPopup();
    s.dialog = Dialog::None;
  }
  ImGui::EndPopup();
}

}  // namespace yc::app
