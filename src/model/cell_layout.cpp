// SPDX-License-Identifier: Apache-2.0
#include "model/cell_layout.h"

#include <algorithm>

namespace yc::model {

namespace {

// a character that stands alone in a line (CJK): lines break and spread between such characters
bool Alone(const std::string& ch) {
  const unsigned char b = static_cast<unsigned char>(ch[0]);
  if (b < 0xE2) return false;
  if (b >= 0xF0) return true;
  const unsigned cp = ((b & 0x0Fu) << 12) | ((static_cast<unsigned char>(ch[1]) & 0x3Fu) << 6) | (static_cast<unsigned char>(ch[2]) & 0x3Fu);
  return cp >= 0x2E80 && cp != 0xFEFF;
}

struct Tok {
  std::string text;
  float w = 0;
  bool space = false;  // a space before it
};

}  // namespace

std::vector<CellPiece> LayoutCell(const std::string& text, const CellLayoutOptions& o, const std::function<float(const std::string&)>& measure) {
  const bool spread = o.halign == HAlign::Justify || o.halign == HAlign::Distributed;
  const float in_l = o.halign == HAlign::Right ? 0.0f : o.indent, in_r = o.halign == HAlign::Distributed || o.halign == HAlign::Right ? o.indent : 0.0f;
  const float room = std::max(1.0f, o.width - in_l - in_r);
  const float space = measure(" ");
  struct Line {
    std::vector<Tok> toks;
    float w = 0;
    bool last = true;  // of its paragraph
  };
  std::vector<Line> lines(1);
  auto width_with = [&](const Line& l, const Tok& t) { return l.toks.empty() ? t.w : l.w + (t.space ? space : 0) + t.w; };
  auto add = [&](Tok t) {
    t.w = measure(t.text);
    if (!lines.back().toks.empty() && width_with(lines.back(), t) > room + 0.5f) {
      lines.back().last = false;
      lines.emplace_back();
    }
    if (lines.back().toks.empty()) t.space = false;
    lines.back().w = width_with(lines.back(), t);
    lines.back().toks.push_back(std::move(t));
  };
  Tok cur;
  bool space_before = false;
  auto flush = [&] {
    if (cur.text.empty()) return;
    add(std::move(cur));
    cur = Tok{};
  };
  for (size_t i = 0; i < text.size();) {
    const unsigned char b = static_cast<unsigned char>(text[i]);
    const size_t n = std::min<size_t>(b < 0x80 ? 1 : b < 0xE0 ? 2 : b < 0xF0 ? 3 : 4, text.size() - i);
    const std::string ch = text.substr(i, n);
    i += n;
    if (ch == "\r") continue;
    if (ch == "\n") {
      flush();
      space_before = false;
      lines.emplace_back();
      continue;
    }
    if (ch == " ") {
      flush();
      space_before = true;
      continue;
    }
    if (n >= 3 && Alone(ch)) {
      flush();
      cur.text = ch;
      cur.space = space_before;
      space_before = false;
      flush();
      continue;
    }
    if (cur.text.empty()) cur.space = space_before, space_before = false;
    cur.text += ch;
  }
  flush();

  std::vector<CellPiece> out;
  const size_t n = lines.size();
  const float total = o.line * static_cast<float>(n);
  float y = 0, step = o.line;
  switch (o.valign) {
    case VAlign::Top: break;
    case VAlign::Center: y = (o.height - total) * 0.5f; break;
    case VAlign::Justify:
    case VAlign::Distributed:
      if (n > 1) step = std::max(o.line, (o.height - o.line) / static_cast<float>(n - 1));
      else if (o.valign == VAlign::Distributed) y = (o.height - total) * 0.5f;
      break;
    default: y = o.height - total; break;
  }
  for (const Line& l : lines) {
    const size_t k = l.toks.size();
    // the lines of a paragraph spread to both edges, a justified one's last as it is; one word alone is centered
    const bool stretch = spread && (o.halign == HAlign::Distributed || !l.last) && k > 1;
    float x = in_l, gap = 0;
    if (stretch) {
      const float extra = std::max(0.0f, room - l.w);
      gap = extra / static_cast<float>(o.last_line && o.halign == HAlign::Distributed ? k : k - 1);
      if (o.last_line && o.halign == HAlign::Distributed) x += gap * 0.5f;
    } else if (o.halign == HAlign::Distributed || o.halign == HAlign::Center || o.halign == HAlign::CenterAcross) {
      x = in_l + (room - l.w) * 0.5f;
    } else if (o.halign == HAlign::Right) {
      x = o.width - in_r - l.w;
    }
    CellPiece piece;
    for (size_t i = 0; i < k; ++i) {
      const Tok& t = l.toks[i];
      if (i > 0) x += (t.space ? space : 0) + (stretch ? gap : 0);
      if (stretch || piece.text.empty()) {
        if (!piece.text.empty()) out.push_back(piece);
        piece = CellPiece{t.text, x, y, t.w};
      } else {
        // a line that isn't spread is drawn as one piece
        piece.text += (t.space ? " " : "") + t.text;
        piece.w = x + t.w - piece.x;
      }
      x += t.w;
    }
    if (!piece.text.empty()) out.push_back(piece);
    y += step;
  }
  return out;
}

}  // namespace yc::model
