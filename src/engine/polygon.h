// SPDX-License-Identifier: Apache-2.0
// Simple polygons (no holes) cut into triangles, for the screen: ImGui's own cut goes wrong on some concave outlines (a
// block arrow pointing down was filled as a house).
#pragma once

#include "engine/shape_geometry.h"

#include <array>
#include <cstddef>
#include <vector>

namespace yc::engine {

// the triangles of a polygon, as indices of its points; they cover it once, whatever way round it goes
std::vector<std::array<size_t, 3>> Triangulate(const std::vector<ShapePt>& pts);

}  // namespace yc::engine
