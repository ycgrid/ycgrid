// SPDX-License-Identifier: Apache-2.0
// The shapes of a conditional format's icons (Conditional Formatting > Icon Sets): the same for the screen and for printing.
#pragma once

#include <cstdint>
#include <vector>

namespace yc::model {

struct IconPoint {
  float x = 0, y = 0;
};
struct IconPart {
  std::vector<IconPoint> points;  // a filled polygon, x and y from -1 to 1 around the icon's center
  uint32_t color = 0;                           // 0xAARRGGBB
  bool convex = true;
};

// the parts of one icon, the lowest icon of the set is 0
std::vector<IconPart> CfIconParts(int style, int index);

}  // namespace yc::model
