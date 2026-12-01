// SPDX-License-Identifier: Apache-2.0
// Where the lines and words of a justified or distributed cell go (Format Cells > Alignment > Justify, Distributed, both
// horizontally and vertically): the same for the screen and for printing, each measuring text its own way.
#pragma once

#include "model/style.h"

#include <functional>
#include <string>
#include <vector>

namespace yc::model {

struct CellPiece {
  std::string text;
  float x = 0, y = 0, w = 0;  // from the upper-left corner of the cell's inside
};

struct CellLayoutOptions {
  HAlign halign = HAlign::Left;  // General resolved
  VAlign valign = VAlign::Bottom;
  float width = 0, height = 0;  // the cell's inside
  float line = 0;               // a line's height
  float indent = 0;             // on both sides when distributed, on the one aligned to otherwise
  bool last_line = false;       // Justify distributed: room at both ends of each line
};

// whether a cell needs this layout: its text is broken into lines to fit and spread (no other alignment does both)
inline bool SpreadsText(const Style& st) {
  return st.halign == HAlign::Justify || st.halign == HAlign::Distributed || st.valign == VAlign::Justify || st.valign == VAlign::Distributed;
}

std::vector<CellPiece> LayoutCell(const std::string& text, const CellLayoutOptions& o, const std::function<float(const std::string&)>& measure);

}  // namespace yc::model
