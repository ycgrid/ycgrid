// SPDX-License-Identifier: Apache-2.0
// document_rules.cpp - model operations for conditional formatting, data validation and AutoFilter (engine thread)
#include "engine/document.h"
#include "engine/navigate.h"
#include "engine/tile_iter.h"
#include "engine/rule_eval.h"
#include "model/ref_texts.h"

#include "formula/collate.h"
#include "formula/datetime.h"
#include "formula/fn_util.h"
#include "formula/functions.h"
#include "formula/numfmt.h"
#include "formula/parser.h"

#include <algorithm>
#include <tuple>
#include <cctype>
#include <cmath>
#include <cstdlib>
#include <functional>

namespace yc::engine {

using model::Sheet;

std::vector<Rect> SubtractRect(const Rect& a, const Rect& b) {
  if (!a.Intersects(b)) return {a};
  std::vector<Rect> out;
  const Rect i{std::max(a.r0, b.r0), std::max(a.c0, b.c0), std::min(a.r1, b.r1), std::min(a.c1, b.c1)};
  if (a.r0 < i.r0) out.push_back(Rect{a.r0, a.c0, i.r0 - 1, a.c1});               // up
  if (i.r1 < a.r1) out.push_back(Rect{i.r1 + 1, a.c0, a.r1, a.c1});               // down
  if (a.c0 < i.c0) out.push_back(Rect{i.r0, a.c0, i.r1, i.c0 - 1});               // left
  if (i.c1 < a.c1) out.push_back(Rect{i.r0, i.c1 + 1, i.r1, a.c1});               // right
  return out;
}

// (one sweep down each area: subtracted tail by tail, every merged cell copied the whole list of areas, and a column of
// 500,000 merged cells Ctrl+D had made under B9:C10 froze the window at Ctrl+Enter; basics seq820340)
std::vector<Rect> WithoutMergedTails(const model::Sheet& s, std::vector<Rect> areas) {
  std::vector<Rect> tails;  // the cells of each merged cell after its first, that the areas meet
  for (const Rect& m : *s.merges) {
    if (m.IsCell() || std::none_of(areas.begin(), areas.end(), [&](const Rect& a) { return a.Intersects(m); })) continue;
    if (m.c1 > m.c0) tails.push_back(Rect{m.r0, m.c0 + 1, m.r0, m.c1});
    if (m.r1 > m.r0) tails.push_back(Rect{m.r0 + 1, m.c0, m.r1, m.c1});
  }
  if (tails.empty()) return areas;
  std::sort(tails.begin(), tails.end(), [](const Rect& x, const Rect& y) { return x.r0 < y.r0; });
  std::vector<Rect> out;
  for (const Rect& a : areas) {
    // the tails in this area, clipped to it, by their first row
    std::vector<Rect> in;
    for (const Rect& t : tails) {
      if (t.Intersects(a)) in.push_back(Rect{std::max(t.r0, a.r0), std::max(t.c0, a.c0), std::min(t.r1, a.r1), std::min(t.c1, a.c1)});
    }
    if (in.empty()) {
      out.push_back(a);
      continue;
    }
    // bands of rows between the tails' first and past-last rows: in each, the area's columns that no tail covers
    std::vector<uint64_t> edges{a.r0, uint64_t{a.r1} + 1};
    for (const Rect& t : in) edges.push_back(t.r0), edges.push_back(uint64_t{t.r1} + 1);
    std::sort(edges.begin(), edges.end());
    edges.erase(std::unique(edges.begin(), edges.end()), edges.end());
    std::vector<const Rect*> active;
    size_t next = 0;
    for (size_t e = 0; e + 1 < edges.size(); ++e) {
      const uint32_t b0 = static_cast<uint32_t>(edges[e]), b1 = static_cast<uint32_t>(edges[e + 1] - 1);
      if (b1 < a.r0 || b0 > a.r1) continue;
      std::erase_if(active, [&](const Rect* t) { return t->r1 < b0; });
      while (next < in.size() && in[next].r0 <= b0) active.push_back(&in[next++]);
      std::vector<std::pair<uint32_t, uint32_t>> cover;
      for (const Rect* t : active) cover.emplace_back(t->c0, t->c1);
      std::sort(cover.begin(), cover.end());
      uint64_t col = a.c0;
      for (const auto& [c0, c1] : cover) {
        if (c0 > col) out.push_back(Rect{b0, static_cast<uint32_t>(col), b1, c0 - 1});
        col = std::max<uint64_t>(col, uint64_t{c1} + 1);
      }
      if (col <= a.c1) out.push_back(Rect{b0, static_cast<uint32_t>(col), b1, a.c1});
    }
  }
  return out;
}

std::vector<Rect> WithoutCutMerges(const model::Sheet& sh, std::vector<Rect> areas) {
  auto cuts = [&](const Rect& m) { return std::any_of(areas.begin(), areas.end(), [&](const Rect& a) { return a.Intersects(m) && !a.Contains(m); }); };
  if (sh.merges->empty()) return areas;
  // the merged cells cut, at most 10,000 (C:D merged across a million rows and column C formatted: subtracting each
  // from pieces that grow with them is quadratic, so past that the format goes over them)
  std::vector<Rect> cut;
  for (const Rect& m : *sh.merges) {
    if (!cuts(m)) continue;
    if (cut.size() == 10000) return areas;
    cut.push_back(m);
  }
  for (const Rect& m : cut) {
    std::vector<Rect> next;
    for (const Rect& a : areas) {
      if (!a.Intersects(m) || a.Contains(m)) next.push_back(a);
      else for (const Rect& p : SubtractRect(a, m)) next.push_back(p);
    }
    areas = std::move(next);
    if (areas.size() > 100'000) break;
  }
  return areas;
}

namespace {

// Excel wildcards: * any text, ? one character, ~ escape: the formulas' matcher (a pattern's * meets a * in the text as
// a wildcard; ? is one UTF-8 character)
bool Glob(std::string_view p, std::string_view s) { return formula::fn::WildcardMatch(p, s); }

// a text without the spaces before and after it: AutoFilter compares texts so, the cell's and the criterion's (Excel 16,
// measured 2026-12-10: =AAPL and Array("AAPL") show `AAPL `, >a hides `a `, =a? doesn't show `a `; feature walk f3-2)
std::string_view TrimSpaces(std::string_view s) {
  while (!s.empty() && s.front() == ' ') s.remove_prefix(1);
  while (!s.empty() && s.back() == ' ') s.remove_suffix(1);
  return s;
}

}  // namespace

// a custom AutoFilter criterion as Excel 16 applies it (measured on 20 kinds of cells and 29 criteria):
// - equals compares what the cell shows, whatever it holds: =5 shows 5, 05 and the text 5; =1,000 only a number
//   shown 1,000, not one shown 1000; =05 shows nothing. A pattern (* ?) looks at texts only, and never at an empty
//   cell (an empty text is one); without * or ? a ~ is itself (~~ isn't a tilde)
// - does not equal hides a cell of the criterion's own kind and value: <>5 hides 5 and 05 but not the text 5, <>1000
//   hides 1000 shown 1,000 too, <>TRUE hides TRUE but not the text TRUE; with a pattern it hides texts only
// - greater / less than compare numbers with a number (2024/1/1 and 50% are numbers) and texts with a text, in
//   Excel's text order; every other cell is hidden (>=5 hides the text 5, TRUE and errors; <a hides numbers)
bool MatchCriterion(const std::string& crit, const core::Value& v, const std::string& text) {
  std::string_view c = crit;
  std::string op = "=";
  for (const char* o : {">=", "<=", "<>", ">", "<", "="}) {
    const size_t n = std::strlen(o);
    if (c.substr(0, n) == o) {
      op = o;
      c.remove_prefix(n);
      break;
    }
  }
  const bool blank = v.IsEmpty() || (v.IsString() && v.str().empty());
  if (c.empty()) return op == "=" ? blank : (op == "<>" ? !blank : false);
  const std::string operand(TrimSpaces(c));
  const bool pattern = operand.find_first_of("*?") != std::string::npos;
  const std::string a = formula::FoldCase(TrimSpaces(text)), b = formula::FoldCase(operand);
  if (op == "=" || op == "<>") {
    bool same;
    if (pattern) {
      same = v.IsString() && Glob(b, a);
    } else if (op == "=") {
      // (a number's shown text without the spaces its format pads it with: "=$5", "$5" and "=$5 " keep the $5 that
      // $#,##0_);[Red]($#,##0) shows as "$5 ", "=5" and "=$5.00" don't: Excel 16, measured 2026-12-08, data_diff seed 929)
      same = a == b;
    } else {
      const core::Value k = formula::ParseInput(operand).value;
      if (k.IsNumeric()) same = v.IsNumeric() && v.AsDouble() == k.AsDouble();
      else if (k.IsBool()) same = v.IsBool() && v.boolean() == k.boolean();
      else if (k.IsError()) same = v.IsError() && v.error() == k.error();
      else same = v.IsString() && formula::FoldCase(TrimSpaces(v.str())) == b;
    }
    return op == "=" ? same : !same;
  }
  if (v.IsEmpty()) return false;
  const core::Value k = formula::ParseInput(operand).value;
  int order;
  if (k.IsNumeric()) {
    if (!v.IsNumeric()) return false;
    const double x = v.AsDouble(), y = k.AsDouble();
    order = x < y ? -1 : x > y ? 1 : 0;
  } else {
    if (!v.IsString()) return false;
    order = formula::CollateLowered(a, b);  // Excel's text order (word sort)
  }
  if (op == ">") return order > 0;
  if (op == "<") return order < 0;
  if (op == ">=") return order >= 0;
  return order <= 0;
}

// ---- Notes and hyperlinks ----
// Read-only mode refuses each change of notes, comments, rules, validation and filters below (RefuseReadOnly);
// protection keeps its own checks where Excel has them

void Document::SetNote(uint32_t sheet, uint32_t r, uint32_t c, const std::string& author, const std::string& text, bool keep_empty) {
  // a note is one of the sheet's objects: protection refuses it unless editing objects is allowed (Excel 16, measured
  // 2026-11-20: AddComment raises on a protected sheet, locked cell or not)
  if (RefuseReadOnly(sheet) || Refuse(sheet, nullptr, Allow::Objects)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  const uint64_t key = (uint64_t{r} << 16) | c;
  if (text.empty() && !keep_empty) {
    s->notes.mut().erase(key);
  } else {
    auto it = s->notes->find(key);
    const bool shown = it != s->notes->end() && !it->second.threaded && it->second.visible;  // an edit keeps a shown note shown
    model::CellNote n{author, text};
    n.visible = shown;
    if (it != s->notes->end() && !it->second.threaded) n.look = it->second.look;  // and its box
    s->notes.mut()[key] = std::move(n);
  }
  wb_.dirty = true;
}

bool Document::SetNoteLook(uint32_t sheet, uint32_t r, uint32_t c, const model::CellNote::Look& look) {
  if (RefuseReadOnly(sheet)) return false;
  Sheet* s = M(sheet);
  if (!s) return false;
  const uint64_t key = (uint64_t{r} << 16) | c;
  auto it = s->notes->find(key);
  if (it == s->notes->end() || it->second.threaded) return false;
  NoteTouched();
  model::CellNote::Look lk = look;
  lk.w = std::max(0.0, lk.w), lk.h = std::max(0.0, lk.h);
  s->notes.mut()[key].look = lk;
  wb_.dirty = true;
  return true;
}

int Document::SetNotesVisible(uint32_t sheet, const Rect& area, bool visible) {
  if (RefuseReadOnly(sheet)) return 0;
  Sheet* s = M(sheet);
  if (!s || s->notes->empty()) return 0;
  int n = 0;
  for (const auto& [k, v] : *s->notes) {
    const uint32_t r = static_cast<uint32_t>(k >> 16), c = static_cast<uint32_t>(k & 0xFFFF);
    if (!v.threaded && v.visible != visible && area.Contains(r, c)) ++n;
  }
  if (n == 0) return 0;
  NoteTouched();
  for (auto& [k, v] : s->notes.mut()) {
    const uint32_t r = static_cast<uint32_t>(k >> 16), c = static_cast<uint32_t>(k & 0xFFFF);
    if (!v.threaded && area.Contains(r, c)) v.visible = visible;
  }
  wb_.dirty = true;
  return n;
}

void Document::SetRichText(uint32_t sheet, uint32_t r, uint32_t c, model::RichText rt) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  const uint64_t key = (uint64_t{r} << 16) | c;
  if (!model::Normalize(&rt)) s->rich.mut().erase(key);
  else s->rich.mut()[key] = std::move(rt);
  NoteRegion(sheet, Rect::Cell(r, c));
  changes_.push_back(CellChange{sheet, Rect::Cell(r, c), kSrcUser});
  wb_.dirty = true;
}

const model::RichText* Document::RichTextAt(uint32_t sheet, uint32_t r, uint32_t c) const {
  const Sheet* s = S(sheet);
  if (!s || s->rich->empty()) return nullptr;
  auto it = s->rich->find((uint64_t{r} << 16) | c);
  if (it == s->rich->end()) return nullptr;
  const Value& v = s->GetValue(r, c);
  return v.IsString() && v.str() == it->second.text ? &it->second : nullptr;
}

void Document::EraseRich(uint32_t sheet, const Rect& rect) {
  const Sheet* cs = S(sheet);
  if (!cs || cs->rich->empty()) return;
  bool any = false;
  for (const auto& [k, v] : *cs->rich) any = any || rect.Contains(static_cast<uint32_t>(k >> 16), static_cast<uint32_t>(k & 0xFFFF));
  if (!any) return;
  NoteTouched();
  auto& m = M(sheet)->rich.mut();
  for (auto it = m.begin(); it != m.end();) {
    if (rect.Contains(static_cast<uint32_t>(it->first >> 16), static_cast<uint32_t>(it->first & 0xFFFF))) it = m.erase(it);
    else ++it;
  }
}

namespace {
template <class M>
bool EraseInRect(M& m, const Rect& a) {
  bool any = false;
  for (auto it = m.begin(); it != m.end();) {
    const uint32_t r = static_cast<uint32_t>(it->first >> 16), c = static_cast<uint32_t>(it->first & 0xFFFF);
    if (a.Contains(r, c)) {
      it = m.erase(it);
      any = true;
    } else {
      ++it;
    }
  }
  return any;
}
}  // namespace

void Document::ClearNotes(uint32_t sheet, const Rect& area) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s || s->notes->empty()) return;
  NoteTouched();
  if (EraseInRect(s->notes.mut(), area)) wb_.dirty = true;
}

void Document::SetComment(uint32_t sheet, uint32_t r, uint32_t c, const std::string& author, const std::string& text, double date) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  const uint64_t key = (uint64_t{r} << 16) | c;
  if (text.empty()) {
    s->notes.mut().erase(key);
  } else {
    model::CellNote n;
    n.author = author;
    n.text = text;
    n.threaded = true;
    n.date = date;
    s->notes.mut()[key] = std::move(n);
  }
  wb_.dirty = true;
}

namespace {
model::CellNote* ThreadAt(model::Sheet* s, uint32_t r, uint32_t c) {
  if (!s) return nullptr;
  const uint64_t key = (uint64_t{r} << 16) | c;
  if (s->notes->find(key) == s->notes->end()) return nullptr;
  model::CellNote& n = s->notes.mut()[key];
  return n.threaded ? &n : nullptr;
}
}  // namespace

bool Document::AddCommentReply(uint32_t sheet, uint32_t r, uint32_t c, const std::string& author, const std::string& text, double date) {
  if (RefuseReadOnly(sheet)) return false;
  if (text.empty()) return false;
  NoteTouched();
  model::CellNote* n = ThreadAt(M(sheet), r, c);
  if (!n) return false;
  n->replies.push_back(model::NoteReply{author, text, date});
  n->resolved = false;  // a new reply reopens the thread, as in Excel
  wb_.dirty = true;
  return true;
}

bool Document::EditCommentPost(uint32_t sheet, uint32_t r, uint32_t c, int reply, const std::string& text) {
  if (RefuseReadOnly(sheet)) return false;
  if (text.empty()) return false;
  NoteTouched();
  model::CellNote* n = ThreadAt(M(sheet), r, c);
  if (!n || reply >= static_cast<int>(n->replies.size())) return false;
  (reply < 0 ? n->text : n->replies[static_cast<size_t>(reply)].text) = text;
  wb_.dirty = true;
  return true;
}

bool Document::DeleteCommentReply(uint32_t sheet, uint32_t r, uint32_t c, int reply) {
  if (RefuseReadOnly(sheet)) return false;
  NoteTouched();
  model::CellNote* n = ThreadAt(M(sheet), r, c);
  if (!n || reply < 0 || reply >= static_cast<int>(n->replies.size())) return false;
  n->replies.erase(n->replies.begin() + reply);
  wb_.dirty = true;
  return true;
}

bool Document::ResolveComment(uint32_t sheet, uint32_t r, uint32_t c, bool resolved) {
  if (RefuseReadOnly(sheet)) return false;
  NoteTouched();
  model::CellNote* n = ThreadAt(M(sheet), r, c);
  if (!n) return false;
  n->resolved = resolved;
  wb_.dirty = true;
  return true;
}

int Document::ConvertNotesToComments(uint32_t sheet, const Rect& area, double date) {
  if (RefuseReadOnly(sheet)) return 0;
  Sheet* s = M(sheet);
  if (!s || s->notes->empty()) return 0;
  NoteTouched();
  int n = 0;
  for (auto& [k, v] : s->notes.mut()) {
    const uint32_t r = static_cast<uint32_t>(k >> 16), c = static_cast<uint32_t>(k & 0xFFFF);
    if (v.threaded || !area.Contains(r, c)) continue;
    v.threaded = true;
    v.date = date;
    ++n;
  }
  if (n) wb_.dirty = true;
  return n;
}

bool Document::SetHyperlink(uint32_t sheet, uint32_t r, uint32_t c, const model::Hyperlink& link) {
  // the cell is asked too: AllowInsertingHyperlinks lets a link into an unlocked cell only (Excel 16, measured
  // 2026-12-10, feature walk f9-5: one on a locked A1 raised and was added all the same)
  const Rect cell = Rect::Cell(r, c);
  if (Refuse(sheet, &cell, Allow::InsertHyperlinks)) return false;
  Sheet* s = M(sheet);
  if (!s) return false;
  NoteTouched();
  const uint64_t key = (uint64_t{r} << 16) | c;
  if (link.address.empty() && link.sub_address.empty()) s->links.mut().erase(key);
  else s->links.mut()[key] = link;
  wb_.dirty = true;
  return true;
}

void Document::RemoveHyperlinks(uint32_t sheet, const Rect& area, bool formats) {
  const Sheet* s = S(sheet);
  if (!s || s->links->empty()) return;
  std::vector<Rect> cells;
  for (const auto& [k, l] : *s->links) {
    const uint32_t r = static_cast<uint32_t>(k >> 16), c = static_cast<uint32_t>(k & 0xFFFF);
    if (area.Contains(r, c)) cells.push_back(Rect::Cell(r, c));
  }
  for (const Rect& cell : cells) {
    if (Refuse(sheet, &cell)) return;  // a locked linked cell: nothing changes (it was raised and deleted anyway)
  }
  ClearHyperlinks(sheet, area);
  if (!formats) return;
  for (const Rect& cell : cells) {
    s = S(sheet);
    const model::Style was = wb_.styles->Get(s->GetStyle(cell.r0, cell.c0));
    ClearFormats(sheet, cell, false);
    if (Sheet* ms = M(sheet); ms && ms->protection->on) {
      model::Style st = wb_.styles->Get(ms->GetStyle(cell.r0, cell.c0));
      if (st.locked != was.locked || st.hidden != was.hidden) {
        st.locked = was.locked;
        st.hidden = was.hidden;
        const uint32_t id = wb_.styles.mut().Intern(st);
        M(sheet)->ShowStyle(cell.r0, cell.c0, id);
      }
    }
  }
}

void Document::ClearHyperlinks(uint32_t sheet, const Rect& area) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s || s->links->empty()) return;
  NoteTouched();
  if (EraseInRect(s->links.mut(), area)) wb_.dirty = true;
}

// a cell emptied loses its hyperlink and keeps its formats (Excel 16, measured 2026-11-28: Delete, Backspace and Enter,
// Range.ClearContents, Value = "" or Empty, Formula = ""); a value written over it keeps the link. A paste or a fill
// takes the links under it away too, the copied cells' own put in their place (PutLinks)
void Document::EraseLinksIn(uint32_t sheet, const Rect& rect) {
  const Sheet* s = S(sheet);
  if (!s || s->links->empty()) return;
  const bool hit = std::any_of(s->links->begin(), s->links->end(), [&](const auto& kv) {
    return rect.Contains(static_cast<uint32_t>(kv.first >> 16), static_cast<uint32_t>(kv.first & 0xFFFF));
  });
  if (!hit) return;
  NoteTouched();
  if (EraseInRect(M(sheet)->links.mut(), rect)) wb_.dirty = true;
}

ClipLines Document::LinesOf(uint32_t sheet, bool rows, uint32_t a, uint32_t b) const {
  ClipLines out;
  const Sheet* s = S(sheet);
  if (!s || b < a) return out;
  const auto& d = rows ? *s->rows : *s->cols;
  std::map<uint32_t, ClipLines::Line> at;
  for (const model::DimIndex::Entry& e : d.Entries()) {
    if (e.index < int64_t{a} || e.index > int64_t{b}) continue;
    ClipLines::Line& l = at[static_cast<uint32_t>(e.index) - a];
    l.sized = true;
    l.size = e.size;
    l.saved = e.saved;
  }
  for (auto it = d.Levels().lower_bound(a); it != d.Levels().end() && it->first <= int64_t{b}; ++it) {
    if (it->second) at[static_cast<uint32_t>(it->first) - a].level = it->second;
  }
  const auto& styles = rows ? *s->row_styles : *s->col_styles;
  for (auto it = styles.lower_bound(a); it != styles.end() && it->first <= b; ++it) at[it->first - a].style = it->second;
  out.count = b - a + 1;
  out.lines.reserve(at.size());
  for (auto& [off, l] : at) {
    l.off = off;
    out.lines.push_back(l);
  }
  return out;
}

void Document::PutLines(uint32_t sheet, bool rows, uint32_t at, const ClipLines& in, bool sizes, bool styles) {
  Sheet* s = M(sheet);
  if (!s || in.count == 0 || s->protection->on) return;
  const uint64_t limit = rows ? s->row_limit : s->col_limit;
  if (at >= limit) return;
  const uint32_t b = static_cast<uint32_t>(std::min<uint64_t>(uint64_t{at} + in.count, limit) - 1);
  NoteDims(sheet, rows, at, b);
  if (sizes) {
    const auto& now = rows ? *s->rows : *s->cols;
    std::vector<model::DimIndex::Entry> entries;
    bool levels = false, sized = false;
    for (const ClipLines::Line& l : in.lines) {
      if (uint64_t{at} + l.off > b) break;
      if (l.sized) entries.push_back({int64_t{at} + l.off, l.size, l.saved});
      levels = levels || l.level != 0;
    }
    for (const model::DimIndex::Entry& e : now.Entries()) {
      if (e.index >= int64_t{at} && e.index <= int64_t{b}) sized = true;
    }
    auto lv = now.Levels().lower_bound(at);
    levels = levels || (lv != now.Levels().end() && lv->first <= int64_t{b});
    if (sized || !entries.empty()) {
      (rows ? s->rows.mut() : s->cols.mut()).PutRange(at, b, entries);
      if (rows) MarkRowsColsChanged(sheet, Rect{at, 0, b, core::kMaxCols - 1});  // SUBTOTAL 101-111 reads hidden rows
    }
    if (levels) {
      NoteTouched();
      auto& d = rows ? s->rows.mut() : s->cols.mut();
      std::map<int64_t, uint8_t> next = d.Levels();
      next.erase(next.lower_bound(at), next.upper_bound(b));
      for (const ClipLines::Line& l : in.lines) {
        if (uint64_t{at} + l.off > b) break;
        if (l.level) next[int64_t{at} + l.off] = l.level;
      }
      d.LoadLevels(std::move(next));
    }
  }
  if (styles) {
    auto& m = rows ? s->row_styles.mut() : s->col_styles.mut();
    m.erase(m.lower_bound(at), m.upper_bound(b));
    for (const ClipLines::Line& l : in.lines) {
      if (uint64_t{at} + l.off > b) break;
      if (l.style) m[at + l.off] = l.style;
    }
    // a row without a format of its own shows Normal over the columns that have one
    if (rows && !s->col_styles->empty() && in.count <= 65536) {
      for (uint32_t r = at; r <= b; ++r) m.emplace(r, model::kStyleOwnNormal);
    }
  }
  changes_.push_back(CellChange{sheet, rows ? Rect{at, 0, b, core::kMaxCols - 1} : Rect{0, at, s->row_limit - 1, b}, kSrcUser});
  wb_.dirty = true;
}

void Document::FillLineSizes(uint32_t sheet, bool rows, uint32_t src0, uint32_t src1, uint32_t a, uint32_t b) {
  if (b < a || src1 < src0) return;
  const ClipLines from = LinesOf(sheet, rows, src0, src1);
  ClipLines to;
  to.count = b - a + 1;
  if (!from.lines.empty()) {
    std::vector<const ClipLines::Line*> by(from.count, nullptr);
    for (const ClipLines::Line& l : from.lines) by[l.off] = &l;
    for (uint32_t k = 0; k < to.count; ++k) {
      const int64_t n = from.count, d = (int64_t{a} + k - src0) % n;
      const ClipLines::Line* l = by[static_cast<size_t>(d < 0 ? d + n : d)];
      if (!l || (!l->sized && !l->level)) continue;
      to.lines.push_back(*l);
      to.lines.back().off = k;
    }
  }
  PutLines(sheet, rows, a, to, true, false);
}

void Document::PutLinks(uint32_t sheet, const std::vector<std::pair<uint64_t, model::Hyperlink>>& links) {
  if (links.empty() || !S(sheet)) return;
  NoteTouched();
  auto& m = M(sheet)->links.mut();
  for (const auto& [k, l] : links) {
    if (m.size() >= kMaxSheetLinks && !m.count(k)) break;  // Excel's limit a worksheet
    m[k] = l;
  }
  wb_.dirty = true;
}

// ---- Conditional formatting ----

uint32_t Document::AddCondFormat(uint32_t sheet, model::CfRule rule) {
  if (RefuseReadOnly(sheet)) return 0;
  Sheet* s = M(sheet);
  if (!s) return 0;
  NoteTouched();
  if (!rule.fmt.numfmt.empty()) wb_.styles.mut().InternString(rule.fmt.numfmt);  // drawn by its id
  s = M(sheet);
  rule.id = wb_.next_object_id++;
  auto& v = s->cond_formats.mut();
  if (rule.priority < 0) {
    // a negative priority asks for the last place: Excel's FormatConditions.Add appends (Priority = Count)
    int last = -1;
    for (const auto& r : v) last = std::max(last, r.priority);
    rule.priority = last + 1;
    const uint32_t id = rule.id;
    v.push_back(std::move(rule));
    wb_.dirty = true;
    return id;
  }
  // new rules first (like Excel's UI: a new rule goes on top)
  for (auto& r : v) ++r.priority;
  rule.priority = 0;
  v.insert(v.begin(), std::move(rule));
  wb_.dirty = true;
  return v.front().id;
}

bool Document::UpdateCondFormat(uint32_t sheet, uint32_t id, const std::function<void(model::CfRule&)>& fn) {
  // a protected sheet keeps its rules as they are, as it takes no new one (Excel 16, measured 2026-12-12, finder
  // f26-14: FormatConditions.Delete and a rule's Interior.Color raise, on unlocked cells too)
  if (RefuseReadOnly(sheet) || Refuse(sheet, nullptr, Allow::Never)) return false;
  Sheet* s = M(sheet);
  if (!s) return false;
  for (auto& r : s->cond_formats.mut()) {
    if (r.id != id) continue;
    NoteTouched();
    fn(r);
    if (!r.fmt.numfmt.empty()) wb_.styles.mut().InternString(r.fmt.numfmt);  // drawn by its id
    wb_.dirty = true;
    return true;
  }
  return false;
}

bool Document::DeleteCondFormat(uint32_t sheet, uint32_t id) {
  // a protected sheet keeps its rules as they are, as it takes no new one (Excel 16, measured 2026-12-12, finder
  // f26-14: FormatConditions.Delete and a rule's Interior.Color raise, on unlocked cells too)
  if (RefuseReadOnly(sheet) || Refuse(sheet, nullptr, Allow::Never)) return false;
  Sheet* s = M(sheet);
  if (!s) return false;
  auto& v = s->cond_formats.mut();
  const size_t n = v.size();
  v.erase(std::remove_if(v.begin(), v.end(), [&](const model::CfRule& r) { return r.id == id; }), v.end());
  if (v.size() == n) return false;
  NoteTouched();
  wb_.dirty = true;
  return true;
}

void Document::SetCondFormats(uint32_t sheet, std::vector<model::CfRule> rules) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  rules.erase(std::remove_if(rules.begin(), rules.end(), [](const model::CfRule& r) { return r.ranges.empty(); }), rules.end());
  for (size_t i = 0; i < rules.size(); ++i) {
    if (!rules[i].id) rules[i].id = wb_.next_object_id++;
    rules[i].priority = static_cast<int>(i);
    if (!rules[i].fmt.numfmt.empty()) wb_.styles.mut().InternString(rules[i].fmt.numfmt);  // drawn by its id
  }
  s->cond_formats.mut() = std::move(rules);
  for (const auto& r : *s->cond_formats) {
    for (const Rect& x : r.ranges) changes_.push_back(CellChange{sheet, x, kSrcUser});
  }
  wb_.dirty = true;
}

namespace {

// ranges without the cells of areas. A few areas: each taken out of every range in turn. Many (the runs of rows a filter
// shows): the areas by their first rows, and for each range the areas that meet its rows, the pieces an area leaves
// above it done with: the pieces of a range stay a handful where a pass an area walked every piece the others had left
std::vector<Rect> WithoutAreas(const std::vector<Rect>& ranges, const std::vector<Rect>& areas) {
  std::vector<Rect> out;
  if (areas.size() <= 16) {
    out = ranges;
    for (const Rect& a : areas) {
      std::vector<Rect> next;
      for (const Rect& x : out) {
        for (const Rect& y : SubtractRect(x, a)) next.push_back(y);
      }
      out = std::move(next);
    }
    return out;
  }
  std::vector<Rect> sorted = areas;
  std::sort(sorted.begin(), sorted.end(), [](const Rect& a, const Rect& b) { return a.r0 < b.r0; });
  std::vector<uint32_t> reach(sorted.size());  // the last row the areas up to each one hold
  uint32_t deepest = 0;
  for (size_t k = 0; k < sorted.size(); ++k) reach[k] = deepest = std::max(deepest, sorted[k].r1);
  // a piece under the last one of its columns makes that one longer: the cells left beside areas that lie under each
  // other (Merge Across's rows, each row's cells after the first) are one range a side, not one a row
  std::unordered_map<uint64_t, size_t> last_of;
  const auto keep = [&](const Rect& piece) {
    const auto [it, fresh] = last_of.try_emplace(uint64_t{piece.c0} << 32 | piece.c1, out.size());
    if (!fresh && uint64_t{out[it->second].r1} + 1 == piece.r0) {
      out[it->second].r1 = piece.r1;
      return;
    }
    it->second = out.size();
    out.push_back(piece);
  };
  std::vector<Rect> open, next;
  for (const Rect& x : ranges) {
    open.assign(1, x);
    for (size_t k = static_cast<size_t>(std::lower_bound(reach.begin(), reach.end(), x.r0) - reach.begin()); k < sorted.size() && sorted[k].r0 <= x.r1; ++k) {
      const Rect& a = sorted[k];
      next.clear();
      for (const Rect& piece : open) {
        if (piece.r1 < a.r0) {
          keep(piece);  // (no later area reaches up to it)
        } else {
          for (const Rect& y : SubtractRect(piece, a)) next.push_back(y);
        }
      }
      open.swap(next);
    }
    for (const Rect& piece : open) keep(piece);
  }
  return out;
}

}  // namespace

void Document::ClearCondFormats(uint32_t sheet, const Rect& area) { ClearCondFormats(sheet, std::vector<Rect>{area}); }

void Document::ClearCondFormats(uint32_t sheet, const std::vector<Rect>& areas) {
  if (rules_cleared_ || areas.empty() || RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s || s->cond_formats->empty()) return;
  NoteTouched();
  auto& v = s->cond_formats.mut();
  for (auto& r : v) {
    std::vector<Rect> next = WithoutAreas(r.ranges, areas);
    // the rule's formulas are written for its first cell: a new first cell gets them rewritten for it, so the cells left
    // read what they read, as a validation rule's (below). =$B2>5 over A2:B10 with the formats of A2:B3 cleared stayed
    // =$B2>5 over A4:B10: row 4 read row 2, and rows that were red weren't
    if (!r.ranges.empty() && !next.empty() && (next.front().r0 != r.ranges.front().r0 || next.front().c0 != r.ranges.front().c0)) {
      const core::CellPos from{r.ranges.front().r0, r.ranges.front().c0}, to{next.front().r0, next.front().c0};
      model::ForEachCfRefText(r, [&](std::string& text) { text = MovedRuleFormula(text, from, to); });
    }
    r.ranges = std::move(next);
  }
  v.erase(std::remove_if(v.begin(), v.end(), [](const model::CfRule& r) { return r.ranges.empty(); }), v.end());
  wb_.dirty = true;
}

void Document::ClearAreas(uint32_t sheet, const std::vector<Rect>& areas, int what, uint8_t src) {
  // the rules of every area first, together, where no area can be refused on its own (a protected sheet, a PivotTable
  // report or an array a part of which an area holds): Clear Formats over the rows a filter shows of a 300,000-row
  // list with a conditional format never ended
  const Sheet* s = S(sheet);
  const bool together = what != 0 && areas.size() > 16 && s && !ProtectionApplies(sheet) && s->pivots->empty() &&
                        std::none_of(s->spills->begin(), s->spills->end(), [](const auto& x) { return x.second.cse; });
  struct Cleared {  // (put back whatever a clear throws: left on, no rule would ever be cleared again)
    bool& on;
    ~Cleared() { on = false; }
  } cleared{rules_cleared_};
  if (together) {
    ClearCondFormats(sheet, areas);
    if (what == 2) ClearValidation(sheet, areas);
    rules_cleared_ = true;
  }
  for (const Rect& a : areas) {
    if (what == 0) ClearContents(sheet, a, src);
    else if (what == 1) ClearFormats(sheet, a);
    else ClearAll(sheet, a, src, /*everything=*/true);
  }
}

// ---- Data validation ----

void Document::SetValidation(uint32_t sheet, const Rect& area, const model::DvRule& rule) {
  // a protected sheet takes no validation rule, locked cells or not (Excel 16, measured 2026-11-20: Validation.Add raises)
  if (RefuseReadOnly(sheet) || Refuse(sheet, nullptr, Allow::Never)) return;
  ClearValidation(sheet, area);
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  model::DvRule r = rule;
  r.ranges = {area};
  s->validations.mut().push_back(std::move(r));
  wb_.dirty = true;
}

void Document::SetValidationAreas(uint32_t sheet, const std::vector<Rect>& areas, const model::DvRule& rule) {
  if (areas.empty() || RefuseReadOnly(sheet) || Refuse(sheet, nullptr, Allow::Never)) return;
  ClearValidation(sheet, areas);
  Sheet* s = M(sheet);
  if (!s) return;
  NoteTouched();
  model::DvRule r = rule;
  r.ranges = areas;
  s->validations.mut().push_back(std::move(r));
  wb_.dirty = true;
}

// Fill Down / Right / Up / Left and the fill handle carry data validation as a copy does, and no notes (Excel 16,
// measured 2026-11-19: FillRight, FillDown and AutoFill of a cell with a list rule and a note give the list and no
// note; a source without a rule takes the destination's away; two source cells, one with a rule, repeat that way; a
// relative list =G1:G2 filled from H1 to H3 is =G3:G4 there). Each filled cell takes the rule of the source cell it
// repeats: the rule grows by the cells it reaches (no new rules, so relative formulas keep their meaning from the
// rule's first cell), and the lanes that take it join. src: the source lines; target: the cells filled, beyond src
// along the fill (reverse: up or left); n source cells a lane.
void Document::FillValidations(uint32_t sheet, const Rect& src_in, const Rect& target_in, bool vertical, bool reverse) {
  if (validation_fills_) {  // (a fill over many runs: written for all of them at its end, RunsRules)
    validation_fills_->push_back(ValidationFill{src_in, target_in, vertical, reverse});
    return;
  }
  FillValidationsMany(sheet, {ValidationFill{src_in, target_in, vertical, reverse}});
}

void Document::FillCondFormatsMany(uint32_t sheet, const std::vector<ValidationFill>& fills_in) {
  // every filled cell takes the rules of the source cell it repeats: the rule grows by it, its formulas being written
  // for each cell from the rule's first (the cells have made way already, RunsRules)
  Sheet* s = M(sheet);
  if (!s || s->cond_formats->empty()) return;
  const auto& rules = *s->cond_formats;
  std::vector<AreaLookup> where;
  where.reserve(rules.size());
  for (const model::CfRule& r : rules) where.emplace_back(r.ranges);
  std::vector<std::vector<Rect>> grown(rules.size());
  bool vertical = false;
  for (ValidationFill f : fills_in) {
    for (Rect* x : {&f.src, &f.target}) {
      x->r1 = std::min(x->r1, s->row_limit - 1);
      x->c1 = std::min<uint32_t>(x->c1, core::kMaxCols - 1);
    }
    if (f.target.r0 > f.target.r1 || f.target.c0 > f.target.c1 || f.src.r0 > f.src.r1 || f.src.c0 > f.src.c1) continue;
    vertical = f.vertical;
    const uint32_t n = vertical ? static_cast<uint32_t>(f.src.Rows()) : static_cast<uint32_t>(f.src.Cols());
    const uint32_t lanes = vertical ? static_cast<uint32_t>(f.src.Cols()) : static_cast<uint32_t>(f.src.Rows());
    const uint32_t t0 = vertical ? f.target.r0 : f.target.c0, t1 = vertical ? f.target.r1 : f.target.c1;
    for (uint32_t l = 0; l < lanes; ++l) {
      for (uint32_t p = t0; p <= t1; ++p) {
        const uint32_t t = f.reverse ? t1 - p : p - t0;
        const uint32_t k = f.reverse ? (n - 1) - (t % n) : t % n;
        const uint32_t sr = vertical ? f.src.r0 + k : f.src.r0 + l, sc = vertical ? f.src.c0 + l : f.src.c0 + k;
        const Rect cell = vertical ? Rect{p, f.src.c0 + l, p, f.src.c0 + l} : Rect{f.src.r0 + l, p, f.src.r0 + l, p};
        for (size_t i = 0; i < where.size(); ++i) {
          if (!where[i].Contains(sr, sc)) continue;
          auto& v = grown[i];
          Rect* last = v.empty() ? nullptr : &v.back();
          if (last && vertical && last->c0 == cell.c0 && last->c1 == cell.c1 && uint64_t{last->r1} + 1 == cell.r0) last->r1 = cell.r1;
          else if (last && !vertical && last->r0 == cell.r0 && last->r1 == cell.r1 && uint64_t{last->c1} + 1 == cell.c0) last->c1 = cell.c1;
          else v.push_back(cell);
        }
      }
    }
  }
  bool any = false;
  for (const auto& v : grown) any = any || !v.empty();
  if (!any) return;
  where.clear();  // (they read the ranges written below)
  NoteTouched();
  auto& mv = s->cond_formats.mut();
  for (size_t i = 0; i < grown.size(); ++i) {
    auto& v = grown[i];
    // lanes side by side with the same span join (rows of a run filled right: one range a run)
    std::sort(v.begin(), v.end(), [&](const Rect& a, const Rect& b) {
      return vertical ? std::tie(a.r0, a.r1, a.c0) < std::tie(b.r0, b.r1, b.c0) : std::tie(a.c0, a.c1, a.r0) < std::tie(b.c0, b.c1, b.r0);
    });
    for (const Rect& x : v) {
      Rect* last = mv[i].ranges.empty() ? nullptr : &mv[i].ranges.back();
      if (last && vertical && last->r0 == x.r0 && last->r1 == x.r1 && uint64_t{last->c1} + 1 == x.c0) last->c1 = x.c1;
      else if (last && !vertical && last->c0 == x.c0 && last->c1 == x.c1 && uint64_t{last->r1} + 1 == x.r0) last->r1 = x.r1;
      else mv[i].ranges.push_back(x);
    }
  }
  wb_.dirty = true;
}

void Document::FillValidationsMany(uint32_t sheet, const std::vector<ValidationFill>& fills_in) {
  const Sheet* s0 = S(sheet);
  if (!s0 || s0->validations->empty()) return;
  // whole columns (rows) end at the sheet's last row (column): the end marker made 2^32 lanes, which wrapped to 0, and
  // B:B filled right to D took no validation (Excel 16 repeats it, measured 2026-11-29 by excel_diff's rules state)
  std::vector<ValidationFill> fills;
  std::vector<Rect> targets;
  for (ValidationFill f : fills_in) {
    for (Rect* x : {&f.src, &f.target}) {
      x->r1 = std::min(x->r1, s0->row_limit - 1);
      x->c1 = std::min<uint32_t>(x->c1, core::kMaxCols - 1);
    }
    if (f.target.r0 > f.target.r1 || f.target.c0 > f.target.c1 || f.src.r0 > f.src.r1 || f.src.c0 > f.src.c1) continue;
    fills.push_back(f);
  }
  if (fills.empty()) return;
  {
    // a fill whose cells are under their source's rule already, or under none as their source, changes nothing and is
    // left out: filled down its own list, a rule stays the range it is (made to go and taken in again for each run of
    // rows a filter shows, it was left a range for every run, which every later copy of a cell under it took)
    std::vector<AreaLookup> held;
    held.reserve(s0->validations->size());
    for (const model::DvRule& r : *s0->validations) held.emplace_back(r.ranges);
    const auto as_it_is = [&](const ValidationFill& f) {
      if ((f.vertical ? f.src.Rows() : f.src.Cols()) != 1) return false;  // (a pattern of several source cells)
      const uint32_t lanes = f.vertical ? static_cast<uint32_t>(f.src.Cols()) : static_cast<uint32_t>(f.src.Rows());
      for (uint32_t l = 0; l < lanes; ++l) {
        const uint32_t sr = f.vertical ? f.src.r0 : f.src.r0 + l, sc = f.vertical ? f.src.c0 + l : f.src.c0;
        const Rect lane = f.vertical ? Rect{f.target.r0, sc, f.target.r1, sc} : Rect{sr, f.target.c0, sr, f.target.c1};
        bool ruled = false;
        for (const AreaLookup& h : held) {
          if (h.Contains(sr, sc)) {
            if (!h.Holds(lane)) return false;
            ruled = true;
            break;
          }
        }
        if (!ruled && std::any_of(held.begin(), held.end(), [&](const AreaLookup& h) { return h.Meets(lane); })) return false;
      }
      return true;
    };
    fills.erase(std::remove_if(fills.begin(), fills.end(), as_it_is), fills.end());
  }
  if (fills.empty()) return;
  for (const ValidationFill& f : fills) targets.push_back(f.target);
  ClearValidation(sheet, targets);
  Sheet* s = M(sheet);
  if (!s || s->validations->empty()) return;
  const auto& rules = *s->validations;
  // (the rule a source cell is under: each rule's ranges by their first rows. The fills of the runs a filter shows
  // asked every range for every source cell, and cleared their cells out of every range, the square of the runs)
  std::vector<AreaLookup> where;
  where.reserve(rules.size());
  for (const model::DvRule& r : rules) where.emplace_back(r.ranges);
  auto rule_at = [&](uint32_t r, uint32_t c) -> int {
    for (size_t i = 0; i < where.size(); ++i) {
      if (where[i].Contains(r, c)) return static_cast<int>(i);
    }
    return -1;
  };
  const bool vertical = fills.front().vertical;
  std::vector<std::vector<Rect>> grown(rules.size());
  uint64_t cells = 0;
  for (const ValidationFill& f : fills) {
    const Rect& src = f.src;
    const Rect& target = f.target;
    const bool reverse = f.reverse;
    const uint32_t n = vertical ? static_cast<uint32_t>(src.Rows()) : static_cast<uint32_t>(src.Cols());
    const uint32_t lanes = vertical ? static_cast<uint32_t>(src.Cols()) : static_cast<uint32_t>(src.Rows());
    // the span of the target a lane covers, along the fill
    const uint32_t t0 = vertical ? target.r0 : target.c0, t1 = vertical ? target.r1 : target.c1;
    for (uint32_t l = 0; l < lanes; ++l) {
      std::vector<int> ri(n);
      bool one = true;
      for (uint32_t k = 0; k < n; ++k) {
        ri[k] = vertical ? rule_at(src.r0 + k, src.c0 + l) : rule_at(src.r0 + l, src.c0 + k);
        one = one && ri[k] == ri[0];
      }
      auto lane_rect = [&](uint32_t a, uint32_t b) {
        return vertical ? Rect{a, src.c0 + l, b, src.c0 + l} : Rect{src.r0 + l, a, src.r0 + l, b};
      };
      if (one) {  // the whole lane takes one rule (one source cell, or a source all under the same rule)
        if (ri[0] >= 0) grown[static_cast<size_t>(ri[0])].push_back(lane_rect(t0, t1));
        continue;
      }
      // a pattern: each cell the rule of the source cell it repeats, counted from the source outward
      for (uint32_t p = t0; p <= t1 && cells < 1'000'000; ++p) {
        const uint32_t t = reverse ? t1 - p : p - t0;
        const uint32_t k = reverse ? (n - 1) - (t % n) : t % n;
        if (ri[k] < 0) continue;
        auto& v = grown[static_cast<size_t>(ri[k])];
        const Rect cell = lane_rect(p, p);
        Rect* last = v.empty() ? nullptr : &v.back();
        if (last && (vertical ? (last->c0 == cell.c0 && uint64_t{last->r1} + 1 == cell.r0) : (last->r0 == cell.r0 && uint64_t{last->c1} + 1 == cell.c0))) {
          if (vertical) last->r1 = cell.r1;
          else last->c1 = cell.c1;
        } else {
          v.push_back(cell);
          ++cells;
        }
      }
    }
  }
  bool any = false;
  for (const auto& v : grown) any = any || !v.empty();
  if (!any) return;
  where.clear();  // (they read the ranges written below)
  NoteTouched();
  auto& mv = s->validations.mut();
  for (size_t i = 0; i < grown.size(); ++i) {
    auto& v = grown[i];
    // lanes side by side with the same span join (Fill Right of a column of a million rows: one range)
    std::sort(v.begin(), v.end(), [&](const Rect& a, const Rect& b) {
      return vertical ? std::tie(a.r0, a.r1, a.c0) < std::tie(b.r0, b.r1, b.c0) : std::tie(a.c0, a.c1, a.r0) < std::tie(b.c0, b.c1, b.r0);
    });
    std::vector<Rect> joined;
    for (const Rect& x : v) {
      Rect* last = joined.empty() ? nullptr : &joined.back();
      if (last && vertical && last->r0 == x.r0 && last->r1 == x.r1 && uint64_t{last->c1} + 1 == x.c0) last->c1 = x.c1;
      else if (last && !vertical && last->c0 == x.c0 && last->c1 == x.c1 && uint64_t{last->r1} + 1 == x.r0) last->r1 = x.r1;
      else joined.push_back(x);
    }
    mv[i].ranges.insert(mv[i].ranges.end(), joined.begin(), joined.end());
  }
  wb_.dirty = true;
}

void Document::ClearValidation(uint32_t sheet, const Rect& area) { ClearValidation(sheet, std::vector<Rect>{area}); }

void Document::ClearValidation(uint32_t sheet, const std::vector<Rect>& areas) {
  if (rules_cleared_ || areas.empty() || RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s || s->validations->empty()) return;
  NoteTouched();
  auto& v = s->validations.mut();
  for (auto& r : v) {
    std::vector<Rect> next = WithoutAreas(r.ranges, areas);
    // the rule's formulas are written for its first cell: a new first cell gets them rewritten for it, so the cells left
    // read what they read (Excel 16, measured 2026-12-12, finder f34-11: =E1>0 over D1:D6 with D1:D3 pasted over had D6
    // read E3)
    if (!r.ranges.empty() && !next.empty() && (next.front().r0 != r.ranges.front().r0 || next.front().c0 != r.ranges.front().c0)) {
      RebaseValidation(r, core::CellPos{r.ranges.front().r0, r.ranges.front().c0}, core::CellPos{next.front().r0, next.front().c0});
    }
    r.ranges = std::move(next);
  }
  v.erase(std::remove_if(v.begin(), v.end(), [](const model::DvRule& r) { return r.ranges.empty(); }), v.end());
  wb_.dirty = true;
}

void Document::RebaseValidation(model::DvRule& r, core::CellPos from, core::CellPos to) {
  model::ForEachDvRefText(r, [&](std::string& text, bool constants_ok) {
    std::string_view tv = text;
    const bool eq = !tv.empty() && tv[0] == '=';
    if (!eq && constants_ok) return;  // (a typed list: Buy,Sell)
    if (eq) tv.remove_prefix(1);
    formula::ParseResult pr = formula::Parse(tv, from, this);
    if (pr.ok) text = (eq ? "=" : "") + formula::ToA1(pr.root, to, this);
  });
}

// ---- AutoFilter ----

bool Document::SetAutoFilter(uint32_t sheet, const Rect& range_in, bool exact, uint32_t base_end) {
  if (Refuse(sheet, nullptr, Allow::AutoFilter)) return false;
  Sheet* s = M(sheet);
  if (!s) return false;
  // whole columns come with an end marker: the sheet's last row (kept as it was, AutoFilter.Range read $B:$B, Excel's B1:B6)
  const Rect range{range_in.r0, range_in.c0, std::min(range_in.r1, s->row_limit - 1), std::min(range_in.c1, core::kMaxCols - 1)};
  // a table's buttons that use the sheet's AutoFilter keep their criteria and hidden rows as the table's own, and the
  // sheet's AutoFilter is free for the new list (Excel: one AutoFilter a sheet, besides every table's buttons)
  uint32_t owner = 0;
  for (const auto& t : *s->tables) {
    const bool same = range.r0 == t.range.r0 && range.c0 == t.range.c0 && range.c1 == t.range.c1;
    if (t.header && t.filter_button && !same && TableOwnsSheetFilter(*s, t)) owner = t.id;
  }
  if (owner) {
    NoteTouched();
    const model::AutoFilter was = *s->autofilter;
    for (auto& t : s->tables.mut()) {
      if (t.id != owner) continue;
      t.filter = was;
      t.filter.on = true;
      t.filter.adv_range = {};
    }
    s->autofilter.mut() = model::AutoFilter{};
  } else if (s->autofilter->on) {
    ClearAutoFilter(sheet);
  } else if (!s->autofilter->hidden.empty()) {
    // an Advanced Filter in place: the AutoFilter replaces it, from every row (Excel 16, measured 2026-12-10, feature
    // walk f8-33); dropped with its record, the rows it hid stayed hidden for good
    ShowAllData(sheet);
  }
  NoteTouched();
  auto& af = s->autofilter.mut();
  af = model::AutoFilter{};
  af.on = true;
  // as far as the data, as Excel's: Range("3:4").AutoFilter reads A3:H7 over data in A1:H7 (Excel 16, measured
  // 2026-11-16), not the whole rows, whose buttons went to XFD and refused a table over the list (basics seq19);
  // a table's buttons are its own range
  const bool for_table = std::any_of(s->tables->begin(), s->tables->end(), [&](const model::Table& t) {
    return range.r0 == t.range.r0 && range.c0 == t.range.c0 && range.c1 == t.range.c1;
  });
  // (exact: the rows as given, the columns still cut to the last one holding a value: a row outlined by Ctrl+Shift+7 has
  // a border in XFD, and kept so the filter took G in when a value was typed there later, key_diff case 2957)
  af.range = for_table ? range : AutoFilterExtent(*s, range);
  if (exact && !for_table) af.range = Rect{range.r0, range.c0, range.r1, af.range.c1};
  af.fixed_end = exact && !for_table && AutoFilterExtent(*s, af.range).r1 != af.range.r1;
  // the end Excel keeps, read down from (AutoFilterExtent): the rows given, cut to the data's last row
  if (!for_table) {
    const uint32_t base = std::clamp(std::min(base_end, range.r1), af.range.r0, af.range.r1);
    if (base < af.range.r1) af.base_end = base;
  }
  wb_.dirty = true;
  return true;
}

void Document::ClearAutoFilter(uint32_t sheet) {
  if (Refuse(sheet, nullptr, Allow::AutoFilter)) return;
  Sheet* s = M(sheet);
  if (!s || !s->autofilter->on) return;
  ShowAllData(sheet);
  NoteTouched();
  s->autofilter.mut() = model::AutoFilter{};
  wb_.dirty = true;
}

void Document::SetFilterColumn(uint32_t sheet, const model::FilterColumn& col) {
  if (Refuse(sheet, nullptr, Allow::AutoFilter)) return;
  Sheet* s = M(sheet);
  if (!s || !s->autofilter->on) return;
  NoteTouched();
  auto& cols = s->autofilter.mut().columns;
  cols.erase(std::remove_if(cols.begin(), cols.end(), [&](const model::FilterColumn& c) { return c.field == col.field; }), cols.end());
  if (col.kind != 0) cols.push_back(col);
  ApplyAutoFilter(sheet);
}

void Document::ShowAllData(uint32_t sheet) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s || (s->autofilter->hidden.empty() && s->autofilter->columns.empty())) return;  // Clear also drops criteria that hide nothing
  NoteTouched();
  auto& af = s->autofilter.mut();
  auto& d = s->rows.mut();
  uint32_t lo = UINT32_MAX, hi = 0;
  for (const auto& [r, sz] : af.hidden) {
    d.Hide(r, false);
    lo = std::min(lo, r);
    hi = std::max(hi, r);
  }
  // a filter with a criterion owns every row of its list: showing all shows the rows hidden by hand or by an outline
  // too (Excel 16, measured 2026-12-10: Rows(4) hidden, a criterion, ShowAllData shows row 4; feature walks f1-30,
  // f2-29); a filter without one leaves them
  if (!af.columns.empty() && af.range.r1 > af.range.r0) {
    const uint32_t r0 = af.range.r0 + 1, r1 = FilterLastRow(*s, af.range);
    std::vector<uint32_t> shown;
    for (const auto& e : s->rows->Entries()) {
      if (e.size == 0 && e.index >= int64_t{r0} && e.index <= int64_t{r1}) shown.push_back(static_cast<uint32_t>(e.index));
    }
    for (const uint32_t r : shown) {
      d.Hide(r, false);
      lo = std::min(lo, r);
      hi = std::max(hi, r);
    }
  }
  af.hidden.clear();
  af.columns.clear();
  if (lo <= hi) MarkChanged(sheet, Rect{lo, 0, hi, core::kMaxCols - 1}, kSrcCalc | kSrcNoEvents);
  wb_.dirty = true;
  // rows a table's own filter hides stay hidden
  bool tables = false;
  for (const auto& t : *s->tables) tables = tables || !t.filter.columns.empty();
  if (tables) ApplyAutoFilter(sheet);
}

Rect AutoFilterExtent(const model::Sheet& s, const Rect& range) {
  Rect r = range;
  // a table's filter is the table's data rows, never what stands right under it (Excel 16, measured 2026-12-02: a filter on
  // the table in A1:C5 over more values in A6:C7 hid those too)
  for (const auto& t : *s.tables) {
    if (r.r0 == t.range.r0 && r.c0 == t.range.c0 && r.c1 == t.range.c1) return TableFilterRange(t);
  }
  if (!s.has_used) return r;
  if (s.autofilter->fixed_end && r == s.autofilter->range) return r;
  // the sheet's list is read down from the end Excel keeps for it, so it gives back the rows under it once they are
  // cleared (never above a row the filter hides: those would be shown by nothing)
  if (s.autofilter->on && r == s.autofilter->range && s.autofilter->base_end < r.r1) {
    uint32_t end = std::max(s.autofilter->base_end, r.r0);
    if (!s.autofilter->hidden.empty()) end = std::max(end, std::min(r.r1, s.autofilter->hidden.rbegin()->first));
    r.r1 = end;
  }
  // up to the sheet's last cell, a range given as whole columns or by its cells (Range("A1:A11").AutoFilter over A1:A8
  // reads A1:A8, with C10 filled A1:A10: Excel 16, measured 2026-12-08 on fresh sheets, data_diff seed 930)
  if (r.r1 > s.used.r1) r.r1 = std::max(r.r0, s.used.r1);
  // a range to the sheet's last row (the region of a merged whole column, which the estimate counts whole) goes as far
  // as the used range Excel reads, a merged whole column in its first row: A:A merged beside A1:E6 filters A1:E6 (Excel
  // 16, measured 2026-12-19, macro_diff seed 717; it took A:E)
  if (r.r1 >= s.row_limit - 1 && r.r1 > r.r0) {
    Rect u;
    if (UsedArea(s, &u)) r.r1 = std::max(r.r0, std::min(r.r1, u.r1));
  }
  // whole rows: up to the data's last column, formats not counted (Excel 16, measured by keys: a row outlined by
  // Ctrl+Shift+7, whose last cell has a border of its own, and filtered is A2:F6)
  if (r.c1 > s.used.c1 || r.c1 >= core::kMaxCols - 1) {
    uint32_t last = r.c0;
    s.values.ForEach([&](uint32_t, uint32_t tc, const model::ValueTile& t) {
      for (uint32_t c = model::kTileCols; c-- > 0;) {
        const uint32_t col = tc * model::kTileCols + c;
        if (col <= last) break;
        bool any = false;
        for (uint32_t k = 0; k < model::kTileRows && !any; ++k) any = t.Occupied(model::TileIndex(k, c));
        if (any) last = col;
        if (any) break;
      }
    });
    const bool whole_rows = r.c0 == 0 && r.c1 >= core::kMaxCols - 1;
    r.c1 = std::min(r.c1, std::max(r.c0, last));
    // whole rows go down to the later of their last row holding data and the end of the region around the used range's
    // first column in their last row (none when that cell is blank with nothing around it; B2 for a row inserted above
    // a list in B3:E7 is B2:E7, key_diff case 3987), and no further whatever stands under them
    // (Excel 16, measured by keys 2026-12-07, key_diff seed 7941: 1:7 over A1:D6 is A1:D6, 2:4 is A2:D6; with =A1 down
    // the whole of F, 1:7 is A1:F7 and 2:4 A2:F6, and with E4 joining the list to F A:F and A2:F1048576, but A1:F7 again
    // once the list ends at row 5; Range("3:4") over A1:H7 is A3:H7). Grown by what stood under them, the filter took
    // F's million rows
    if (whole_rows) {
      // (the region's last row holding something: a blank A7 adds its own row to the region around it)
      const uint32_t end = std::max(r.r0, std::min(r.r1, s.used.r1));
      const Rect reg = CurrentRegion(s, r.r1, s.used.c0);
      uint32_t low = end;
      ForEachCellInTiles(s.values, reg, [&](uint32_t rr, uint32_t, const model::ValueTile& t, uint32_t i) { if (rr > low && t.Occupied(i)) low = rr; });
      ForEachCellInTiles(s.meta, reg, [&](uint32_t rr, uint32_t, const model::MetaTile& t, uint32_t i) { if (rr > low && t.formula[i]) low = rr; });
      r.r1 = low;
      return r;
    }
  }
  // the rows under it as far as its region goes: a value beside the list, in the column next to it or touching its corner,
  // takes its row in too (Excel 16, measured 2026-12-01: D7 and E8 under A1:C6 make it A1:C8)
  // (a merged cell that holds something fills all its cells, as in CurrentRegion: C6:D9 merged with x beside A1:A6 takes
  // rows 7:9 in; Excel 16, macro_diff seed 809)
  std::vector<Rect> filled;
  for (const Rect& m : *s.merges) {
    if (m.r1 > r.r1 && m.r1 < s.row_limit - 1 && filled.size() < 1000 && !s.IsEmptyCell(m.r0, m.c0)) filled.push_back(m);
  }
  auto holds = [&](const Rect& x) {
    bool any = std::any_of(filled.begin(), filled.end(), [&](const Rect& m) { return m.Intersects(x); });
    ForEachCellInTiles(s.values, x, [&](uint32_t, uint32_t, const model::ValueTile& t, uint32_t idx) { any = any || t.Occupied(idx); });
    return any;
  };
  Rect reg = r;
  // (a column beside the list that a table's columns hold is the table's, not the list's neighbour: D1:F6 right of a
  // table in A1:C5, whose old rows stand in A6:C7, ends at row 6; Excel 16, measured 2026-12-18, macro_diff seed 713)
  auto tables_col = [&](uint32_t col) {
    return std::any_of(s.tables->begin(), s.tables->end(), [&](const model::Table& t) {
      return t.range.c0 <= col && col <= t.range.c1 && t.range.r0 <= reg.r1 && reg.r0 <= t.range.r1;
    });
  };
  while (reg.r1 < s.used.r1 && reg.r1 + 1 < s.row_limit) {
    uint32_t c0 = reg.c0 ? reg.c0 - 1 : 0, c1 = std::min(reg.c1 + 1, core::kMaxCols - 1);
    if (c0 < reg.c0 && tables_col(c0)) c0 = reg.c0;
    if (c1 > reg.c1 && tables_col(c1)) c1 = reg.c1;
    if (holds(Rect{reg.r1 + 1, c0, reg.r1 + 1, c1})) {
      ++reg.r1;
      continue;
    }
    if (!holds(Rect{reg.r1 + 1, s.used.c0, reg.r1 + 1, s.used.c1})) break;  // (nothing in that row at all: the usual end)
    bool grew = false;
    if (c1 > reg.c1 && holds(Rect{reg.r0, c1, reg.r1, c1})) reg.c1 = c1, grew = true;
    if (c0 < reg.c0 && holds(Rect{reg.r0, c0, reg.r1, c0})) reg.c0 = c0, grew = true;
    if (!grew) break;
  }
  r.r1 = reg.r1;
  return r;
}

FilterTester::FilterTester(const model::Workbook& wb, const model::Sheet& s, const model::AutoFilter& af, const Rect& range)
    : wb_(wb), s_(s), af_(af), rg_(range) {
  rg_.r1 = FilterLastRow(s, rg_);
  today_ = std::floor(formula::NowSerial());
  formula::SerialToYmd(today_, &ty_, &tm_, &td_);
  // top N: compute the threshold first (and the average for above / below average)
  thresholds_.assign(af.columns.size(), 0.0);
  values_.resize(af.columns.size());
  for (size_t i = 0; i < af.columns.size(); ++i) {
    if (af.columns[i].kind != 1) continue;
    for (const std::string& v : af.columns[i].values) values_[i].insert(Lower(std::string(TrimSpaces(v))));
    // a value with * or ? among them is a pattern (Excel 16, measured 2026-12-12, finder f19-1: Criteria1:=Array("A*")
    // with xlFilterValues shows AAPL and AMZN; it looked for the text "A*")
    if (wild_values_.size() < values_.size()) wild_values_.resize(values_.size());
    for (const std::string& v : values_[i]) {
      if (v.find_first_of("*?") != std::string::npos) wild_values_[i].push_back(v);
    }
  }
  for (size_t i = 0; i < af.columns.size(); ++i) {
    const auto& fc = af.columns[i];
    if (fc.kind != 6 || (fc.dynamic != 33 && fc.dynamic != 34)) continue;
    double sum = 0;
    size_t n = 0;
    for (uint32_t r = rg_.r0 + 1; r <= rg_.r1; ++r) {
      const core::Value& v = s.GetValue(r, rg_.c0 + fc.field);
      if (v.IsNumeric()) sum += v.AsDouble(), ++n;
    }
    thresholds_[i] = n ? sum / static_cast<double>(n) : 0.0;
  }
  // Filter by Cell Icon: the icons conditional formatting shows in those columns
  icons_.assign(af.columns.size(), {});
  bool any_icon = false;
  for (const auto& fc : af.columns) any_icon = any_icon || fc.kind == 7;
  if (any_icon && rg_.r1 > rg_.r0) {
    CondFormatEval ev(wb, s.id);
    for (size_t i = 0; i < af.columns.size(); ++i) {
      if (af.columns[i].kind != 7) continue;
      auto& col = icons_[i];
      col.assign(rg_.r1 - rg_.r0, -1);
      for (uint32_t r = rg_.r0 + 1; r <= rg_.r1; ++r) {
        CfVisual v;
        if (!ev.Empty() && ev.Eval(r, rg_.c0 + af.columns[i].field, &v) && v.icon >= 0) col[r - rg_.r0 - 1] = (int{v.icon_style} << 8) | v.icon;
      }
    }
  }
  // Filter by Color: the color a conditional format shows counts, as Excel's (Excel 16, measured 2026-12-10, feature
  // walk f3-21: a rule's red fill over 8 and 9, filtered by red, shows them; the cell's own fill alone hid every row)
  shown_colors_.assign(af.columns.size(), {});
  bool any_color = false;
  for (const auto& fc : af.columns) any_color = any_color || fc.kind == 4 || fc.kind == 5;
  if (any_color && rg_.r1 > rg_.r0) {
    CondFormatEval ev(wb, s.id);
    for (size_t i = 0; i < af.columns.size() && !ev.Empty(); ++i) {
      const int kind = af.columns[i].kind;
      if (kind != 4 && kind != 5) continue;
      const uint32_t c = rg_.c0 + af.columns[i].field;
      auto& col = shown_colors_[i];
      col.assign(rg_.r1 - rg_.r0, 0);
      for (uint32_t r = rg_.r0 + 1; r <= rg_.r1; ++r) {
        const model::Style& st = wb.styles->Get(s.GetStyle(r, c));
        uint32_t have = kind == 4 ? st.fill_color : st.font_color;
        CfVisual v;
        if (ev.Eval(r, c, &v)) {
          if (kind == 4 && v.has_fill) have = v.fill;
          if (kind == 5 && v.has_font) have = v.font;
        }
        col[r - rg_.r0 - 1] = have;
      }
    }
  }
  for (size_t i = 0; i < af.columns.size(); ++i) {
    const auto& fc = af.columns[i];
    if (fc.kind != 3) continue;
    std::vector<double> nums;
    for (uint32_t r = rg_.r0 + 1; r <= rg_.r1; ++r) {
      const core::Value& v = s.GetValue(r, rg_.c0 + fc.field);
      if (v.IsNumeric()) nums.push_back(v.AsDouble());
    }
    if (nums.empty()) continue;
    // Top 10 Percent shows the whole part of that share of the numbers, at least one, and the ties of the last one
    // (Excel 16, measured 2026-11-28: 25% of 11 numbers shows 2, 9% shows 1, 55% shows 6)
    size_t n = fc.percent ? nums.size() * static_cast<size_t>(std::clamp(fc.count, 0, 100)) / 100 : static_cast<size_t>(std::max(0, fc.count));
    n = std::clamp<size_t>(n, 1, nums.size());
    std::sort(nums.begin(), nums.end());
    thresholds_[i] = fc.top ? nums[nums.size() - n] : nums[n - 1];
  }
}

bool FilterTester::Passes(uint32_t r, int except_field) const {
  const auto& tbl = *wb_.styles;
  auto text_of = [&](uint32_t c) { return DisplayTextOf(s_.GetValue(r, c), tbl.NumberFormat(tbl.Get(s_.GetStyle(r, c)))); };
  // a date filter (Today, This Month, a quarter...) takes dates: a plain number whose value falls in the period is
  // hidden (46366 in General on 2026-12-10, Excel 16, measured; feature walk f3-13)
  auto is_date = [&](uint32_t c) { return formula::IsDateFormat(tbl.NumberFormat(tbl.Get(s_.GetStyle(r, c)))); };
  // dynamic date ranges [lo, hi)
  const double today = today_;
  const int ty = ty_, tm = tm_;
  auto dyn_range = [&](int code, double* lo2, double* hi2) {
    const int wd = formula::Weekday(today);  // 1 = Sunday
    const double week0 = today - (wd - 1);
    const int q = (tm - 1) / 3;
    switch (code) {
      case 1: *lo2 = today, *hi2 = today + 1; return true;
      case 2: *lo2 = today - 1, *hi2 = today; return true;
      case 3: *lo2 = today + 1, *hi2 = today + 2; return true;
      case 4: *lo2 = week0, *hi2 = week0 + 7; return true;
      case 5: *lo2 = week0 - 7, *hi2 = week0; return true;
      case 6: *lo2 = week0 + 7, *hi2 = week0 + 14; return true;
      case 7: *lo2 = formula::DateSerial(ty, tm, 1), *hi2 = formula::DateSerial(ty, tm + 1, 1); return true;
      case 8: *lo2 = formula::DateSerial(ty, tm - 1, 1), *hi2 = formula::DateSerial(ty, tm, 1); return true;
      case 9: *lo2 = formula::DateSerial(ty, tm + 1, 1), *hi2 = formula::DateSerial(ty, tm + 2, 1); return true;
      case 10: *lo2 = formula::DateSerial(ty, q * 3 + 1, 1), *hi2 = formula::DateSerial(ty, q * 3 + 4, 1); return true;
      case 11: *lo2 = formula::DateSerial(ty, q * 3 - 2, 1), *hi2 = formula::DateSerial(ty, q * 3 + 1, 1); return true;
      case 12: *lo2 = formula::DateSerial(ty, q * 3 + 4, 1), *hi2 = formula::DateSerial(ty, q * 3 + 7, 1); return true;
      case 13: *lo2 = formula::DateSerial(ty, 1, 1), *hi2 = formula::DateSerial(ty + 1, 1, 1); return true;
      case 14: *lo2 = formula::DateSerial(ty - 1, 1, 1), *hi2 = formula::DateSerial(ty, 1, 1); return true;
      case 15: *lo2 = formula::DateSerial(ty + 1, 1, 1), *hi2 = formula::DateSerial(ty + 2, 1, 1); return true;
      case 16: *lo2 = formula::DateSerial(ty, 1, 1), *hi2 = today + 1; return true;
      default: return false;
    }
  };
  bool show = true;
  for (size_t i = 0; i < af_.columns.size() && show; ++i) {
    const auto& fc = af_.columns[i];
    if (static_cast<int>(fc.field) == except_field) continue;
    const uint32_t c = rg_.c0 + fc.field;
    const core::Value& v = s_.GetValue(r, c);
    if (fc.kind == 1) {
      const std::string t = text_of(c);
      if (t.empty()) show = fc.blanks;
      else {
        const std::string low = Lower(std::string(TrimSpaces(t)));
        show = values_[i].count(low) != 0;
        if (!show && i < wild_values_.size()) {
          size_t at = 0, len = 0;
          for (const std::string& w : wild_values_[i]) {
            if (WildFind(w, low, 0, true, &at, &len)) {
              show = true;
              break;
            }
          }
        }
      }
    } else if (fc.kind == 2) {
      const std::string t = text_of(c);
      const bool a = fc.crit1.empty() || MatchCriterion(fc.crit1, v, t);
      if (fc.crit2.empty()) show = a;
      else {
        const bool b = MatchCriterion(fc.crit2, v, t);
        show = fc.or_op ? (a || b) : (a && b);
      }
    } else if (fc.kind == 3) {
      show = v.IsNumeric() && (fc.top ? v.AsDouble() >= thresholds_[i] : v.AsDouble() <= thresholds_[i]);
    } else if (fc.kind == 4 || fc.kind == 5) {
      const model::Style& st = tbl.Get(s_.GetStyle(r, c));
      const auto& shown = shown_colors_[i];
      const uint32_t have = r > rg_.r0 && r - rg_.r0 - 1 < shown.size() ? shown[r - rg_.r0 - 1] : fc.kind == 4 ? st.fill_color : st.font_color;
      const bool none = (have >> 24) == 0, want_none = (fc.color >> 24) == 0;
      show = none ? want_none : (!want_none && (have & 0xFFFFFF) == (fc.color & 0xFFFFFF));
    } else if (fc.kind == 6) {
      if (fc.dynamic == 33 || fc.dynamic == 34) {
        show = v.IsNumeric() && (fc.dynamic == 33 ? v.AsDouble() > thresholds_[i] : v.AsDouble() < thresholds_[i]);
      } else if (fc.dynamic >= 17 && fc.dynamic <= 32) {
        int y = 0, m = 0, dd = 0;
        show = v.IsNumeric() && is_date(c) && formula::SerialToYmd(v.AsDouble(), &y, &m, &dd) &&
               (fc.dynamic <= 20 ? (m - 1) / 3 == fc.dynamic - 17 : m == fc.dynamic - 20);
      } else {
        double lo2 = 0, hi2 = 0;
        show = v.IsNumeric() && is_date(c) && dyn_range(fc.dynamic, &lo2, &hi2) && v.AsDouble() >= lo2 && v.AsDouble() < hi2;
      }
    } else if (fc.kind == 8) {
      // date groups, as the filter menu's date tree records them (Criteria2:=Array(1, "2026/2/3")): "d<level>:<serial>"
      // shows the cells in that year (0), month (1), day (2), hour (3), minute (4) or second (5); "t:<text>" a value as
      // kind 1 (Excel 16, measured 2026-12-10; feature walks f8-1, f3-20: the call filtered nothing)
      show = false;
      const std::string t = Lower(std::string(TrimSpaces(text_of(c))));
      for (const std::string& item : fc.values) {
        if (item.size() > 2 && item[0] == 't' && item[1] == ':') {
          show = !t.empty() && t == Lower(std::string(TrimSpaces(std::string_view(item).substr(2))));
        } else if (item.size() > 3 && item[0] == 'd' && item[2] == ':' && v.IsNumeric() && v.AsDouble() >= 0) {
          const int level = item[1] - '0';
          const double g = std::strtod(item.c_str() + 3, nullptr), x = v.AsDouble();
          int y1 = 0, m1 = 0, d1 = 0, y2 = 0, m2 = 0, d2 = 0;
          if (!formula::SerialToYmd(std::floor(x), &y1, &m1, &d1) || !formula::SerialToYmd(std::floor(g), &y2, &m2, &d2)) continue;
          const double per = level >= 3 ? (level == 3 ? 24.0 : level == 4 ? 1440.0 : 86400.0) : 1.0;
          show = y1 == y2 && (level < 1 || m1 == m2) && (level < 2 || d1 == d2) &&
                 (level < 3 || std::floor((x - std::floor(x)) * per + 1e-7) == std::floor((g - std::floor(g)) * per + 1e-7));
        }
        if (show) break;
      }
    } else if (fc.kind == 7) {
      // Filter by Cell Icon: the icon conditional formatting shows in the cell (none: No Cell Icon)
      const auto& col = icons_[i];
      const int got = r > rg_.r0 && r - rg_.r0 - 1 < col.size() ? col[r - rg_.r0 - 1] : -1;
      show = fc.icon_set == 0 ? got < 0 : got == ((fc.icon_set << 8) | fc.icon);
    }
  }
  return show;
}

void Document::SetFilterSort(uint32_t sheet, const std::vector<model::SortLevel>& levels) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s || !s->autofilter->on || s->autofilter->sort_levels == levels) return;
  NoteTouched();
  s->autofilter.mut().sort_levels = levels;
  wb_.dirty = true;
}

void Document::ApplyAutoFilter(uint32_t sheet, bool resort) {
  if (RefuseReadOnly(sheet)) return;
  ApplyAutoFilter(sheet);
  const Sheet* s = S(sheet);
  if (!resort || !s || !s->autofilter->on || s->autofilter->sort_levels.empty()) return;
  // Reapply: the list is sorted again by its recorded levels (the visible rows among themselves)
  const model::AutoFilter& af = *s->autofilter;
  std::vector<SortKey> keys;
  for (const auto& l : af.sort_levels) {
    if (af.range.c0 + l.col <= af.range.c1) keys.push_back(SortKey{af.range.c0 + l.col, l.desc});
  }
  const Rect range = af.range;
  if (!keys.empty()) Sort(sheet, range, keys, true);
}

bool TableOwnsSheetFilter(const model::Sheet& s, const model::Table& t) {
  const model::AutoFilter& af = *s.autofilter;
  return af.on && af.range.r0 == t.range.r0 && af.range.c0 == t.range.c0 && af.range.c1 == t.range.c1;
}

bool TableHasOwnFilter(const model::Sheet& s, const model::Table& t) { return t.filter_button && t.header && !TableOwnsSheetFilter(s, t); }

Rect TableFilterRange(const model::Table& t) {
  Rect r = t.range;
  if (t.totals && r.r1 > r.r0) --r.r1;
  return r;
}

bool FilterHidRow(const model::Sheet& s, uint32_t r) {
  if (s.autofilter->hidden.count(r)) return true;
  for (const auto& t : *s.tables) {
    if (t.filter.hidden.count(r)) return true;
  }
  return false;
}

void Document::ApplyAutoFilter(uint32_t sheet) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  const bool sheet_on = s->autofilter->on;
  bool tables = false;
  for (const auto& t : *s->tables) tables = tables || !t.filter.columns.empty() || !t.filter.hidden.empty();
  if (!sheet_on && !tables) return;
  NoteTouched();
  auto& d = s->rows.mut();
  uint32_t lo = UINT32_MAX, hi = 0;
  auto note = [&](uint32_t r) { lo = std::min(lo, r), hi = std::max(hi, r); };
  // show what the filters hid, then filter again: the sheet's AutoFilter, then each table's own (Excel: one per table)
  if (sheet_on) {
    auto& af = s->autofilter.mut();
    af.range = AutoFilterExtent(*s, af.range);  // rows typed below the list belong to it
    for (const auto& [r, sz] : af.hidden) d.Hide(r, false), note(r);
    af.hidden.clear();
  }
  if (tables) {
    for (auto& t : s->tables.mut()) {
      for (const auto& [r, sz] : t.filter.hidden) d.Hide(r, false), note(r);
      t.filter.hidden.clear();
    }
  }
  if (sheet_on) {
    auto& af = s->autofilter.mut();
    Rect rg = af.range;
    // the blank rows a range given by its cells holds past the data are filtered too (Range("A1:A11").AutoFilter over
    // data in A1:A9 hides A10:A11 when blanks don't pass; Excel 16, measured 2026-12-08, data_diff seed 928); only a
    // range far past the data is cut to it (a tail of a hundred thousand blank rows would be as many hidden rows)
    rg.r1 = FilterLastRow(*s, rg);
    if (rg.r1 > rg.r0) {
      const FilterTester test(wb_, *s, af, rg);
      // a last row with a SUBTOTAL formula is the list's total: the filter never hides it (Excel 16, measured
      // 2026-12-02: Subtotal's grand total, or =SUBTOTAL(9,B2:B6) typed under a list, stays; SUM and AGGREGATE don't)
      bool total_row = false;
      ForEachCellInTiles(s->meta, Rect{rg.r1, rg.c0, rg.r1, rg.c1}, [&](uint32_t, uint32_t, const model::MetaTile& t, uint32_t idx) {
        if (total_row || !t.formula[idx]) return;
        const formula::CompiledFormula* f = Formula(t.formula[idx]);
        std::function<bool(const formula::Node&)> calls = [&](const formula::Node& n) {
          if (n.kind == formula::NK::Func && n.str == "SUBTOTAL") return true;
          return std::any_of(n.kids.begin(), n.kids.end(), [&](const formula::Node& k) { return calls(k); });
        };
        total_row = f && calls(f->root);
      });
      // a criterion decides every row of the list: one that passes is shown though a person or an outline hid it, one
      // that fails is the filter's to show again (Excel 16, measured 2026-12-10: rows 3:4 hidden, a criterion row 3
      // passes shows row 3; ShowAllData then shows row 4 too; feature walk f2-29 left both hidden)
      const bool owns = !af.columns.empty();
      for (uint32_t r = rg.r0 + 1; r <= rg.r1; ++r) {
        if (total_row && r == rg.r1) continue;
        const bool passes = test.Passes(r), hidden = s->rows->IsHidden(r);
        if (!passes && (!hidden || owns)) {
          if (!hidden) d.Hide(r, true), note(r);
          af.hidden[r] = 0;
        } else if (passes && hidden && owns && !FilterHidRow(*s, r)) {
          d.Hide(r, false);
          note(r);
        }
      }
    }
  }
  if (tables) {
    for (auto& t : s->tables.mut()) {
      if (t.filter.columns.empty() || !TableHasOwnFilter(*s, t)) continue;
      Rect rg = TableFilterRange(t);
      if (rg.r1 <= rg.r0) continue;
      const FilterTester test(wb_, *s, t.filter, rg);
      for (uint32_t r = rg.r0 + 1; r <= rg.r1; ++r) {
        if (test.Passes(r)) continue;
        const bool by_sheet = s->autofilter->hidden.count(r) != 0;
        if (!s->rows->IsHidden(r)) d.Hide(r, true), note(r);
        else if (!by_sheet) continue;  // hidden by hand: not the filter's
        t.filter.hidden[r] = 0;
      }
    }
  }
  if (lo <= hi) MarkChanged(sheet, Rect{lo, 0, hi, core::kMaxCols - 1}, kSrcCalc | kSrcNoEvents);
  wb_.dirty = true;
}

void Document::SetTableFilterColumn(uint32_t sheet, uint32_t id, const model::FilterColumn& col) {
  if (Refuse(sheet, nullptr, Allow::AutoFilter)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  for (auto& t : s->tables.mut()) {
    if (t.id != id) continue;
    NoteTouched();
    auto& cols = t.filter.columns;
    cols.erase(std::remove_if(cols.begin(), cols.end(), [&](const model::FilterColumn& c) { return c.field == col.field; }), cols.end());
    if (col.kind != 0) cols.push_back(col);
    t.filter.on = true;
    ApplyAutoFilter(sheet);
    return;
  }
}

void Document::ClearTableFilter(uint32_t sheet, uint32_t id) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  for (auto& t : s->tables.mut()) {
    if (t.id != id || (t.filter.columns.empty() && t.filter.hidden.empty() && t.filter.sort_levels.empty())) continue;
    NoteTouched();
    t.filter.columns.clear();
    t.filter.sort_levels.clear();
    auto& d = s->rows.mut();
    uint32_t lo = UINT32_MAX, hi = 0;
    for (const auto& [r, sz] : t.filter.hidden) {
      if (!s->autofilter->hidden.count(r)) d.Hide(r, false);
      lo = std::min(lo, r), hi = std::max(hi, r);
    }
    t.filter.hidden.clear();
    if (lo <= hi) MarkChanged(sheet, Rect{lo, 0, hi, core::kMaxCols - 1}, kSrcCalc | kSrcNoEvents);
    wb_.dirty = true;
    return;
  }
}

void Document::SetTableFilterSort(uint32_t sheet, uint32_t id, const std::vector<model::SortLevel>& levels) {
  if (RefuseReadOnly(sheet)) return;
  Sheet* s = M(sheet);
  if (!s) return;
  for (auto& t : s->tables.mut()) {
    if (t.id != id || t.filter.sort_levels == levels) continue;
    NoteTouched();
    t.filter.sort_levels = levels;
    wb_.dirty = true;
    return;
  }
}

void Document::SetTableFilterButton(uint32_t sheet, uint32_t id, bool on) {
  if (RefuseReadOnly(sheet)) return;
  const Sheet* s = S(sheet);
  const model::Table* t = TableById(sheet, id);
  if (!s || !t) return;
  const Rect range = t->range;
  const bool owns = TableOwnsSheetFilter(*s, *t);
  UpdateTable(sheet, id, [&](model::Table& x) { x.filter_button = on; });
  if (on) {
    // the sheet's AutoFilter when it is free (as Excel's first table); otherwise the table's own buttons
    if (!s->autofilter->on) SetAutoFilter(sheet, range);
  }
  // off, the buttons hide and the filter stays: the rows it hid stay hidden and ShowAutoFilter reads True (Excel 16,
  // measured 2026-12-12: ShowAutoFilterDropDown = False over a filtered table; finder f18-28 cleared the filter)
  (void)owns;
}

}  // namespace yc::engine
