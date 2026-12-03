// SPDX-License-Identifier: Apache-2.0
#include "engine/polygon.h"

#include <algorithm>
#include <cmath>
#include <limits>

namespace yc::engine {

namespace {

double Cross(const ShapePt& a, const ShapePt& b, const ShapePt& c) { return (b.x - a.x) * (c.y - a.y) - (b.y - a.y) * (c.x - a.x); }

}  // namespace

std::vector<std::array<size_t, 3>> Triangulate(const std::vector<ShapePt>& pts) {
  std::vector<std::array<size_t, 3>> out;
  std::vector<size_t> at;  // the points left
  for (size_t i = 0; i < pts.size(); ++i) {
    if (std::isfinite(pts[i].x) && std::isfinite(pts[i].y)) at.push_back(i);
  }
  if (at.size() < 3) return out;
  double area = 0, size = 0;
  for (size_t i = 0; i < at.size(); ++i) {
    const ShapePt &a = pts[at[i]], &b = pts[at[(i + 1) % at.size()]];
    area += a.x * b.y - b.x * a.y;
    size = std::max({size, std::fabs(a.x - pts[at[0]].x), std::fabs(a.y - pts[at[0]].y)});
  }
  const double side = area < 0 ? -1.0 : 1.0, eps = 1e-9 * size * size;
  out.reserve(at.size());
  size_t from = 0;  // the cut goes on round the polygon, so a fan doesn't grow from one corner
  while (at.size() > 3) {
    const size_t n = at.size();
    bool cut = false;
    for (size_t k = 0; k < n && !cut; ++k) {
      const size_t i = (from + k) % n, ip = (i + n - 1) % n, in = (i + 1) % n;
      const ShapePt &a = pts[at[ip]], &b = pts[at[i]], &c = pts[at[in]];
      const double turn = Cross(a, b, c) * side;
      if (turn <= eps && turn >= -eps) {  // on a line with its neighbors (or the same point): it bounds nothing
        at.erase(at.begin() + static_cast<ptrdiff_t>(i));
        from = i % at.size();
        cut = true;
        break;
      }
      if (turn < 0) continue;  // a corner that goes in
      bool empty = true;
      for (size_t q = 0; q < n && empty; ++q) {
        if (q == i || q == ip || q == in) continue;
        const ShapePt& p = pts[at[q]];
        if ((p.x == a.x && p.y == a.y) || (p.x == b.x && p.y == b.y) || (p.x == c.x && p.y == c.y)) continue;
        // only a corner that goes in can be inside an ear first
        const double w0 = Cross(a, b, p) * side, w1 = Cross(b, c, p) * side, w2 = Cross(c, a, p) * side;
        empty = !(w0 >= -eps && w1 >= -eps && w2 >= -eps);
      }
      if (!empty) continue;
      out.push_back({at[ip], at[i], at[in]});
      at.erase(at.begin() + static_cast<ptrdiff_t>(i));
      from = i % at.size();
      cut = true;
    }
    if (!cut) {
      // the outline crosses itself: the flattest corner goes, so the rest still shows
      size_t best = 0;
      double least = std::numeric_limits<double>::max();
      for (size_t i = 0; i < n; ++i) {
        const double t = std::fabs(Cross(pts[at[(i + n - 1) % n]], pts[at[i]], pts[at[(i + 1) % n]]));
        if (t < least) least = t, best = i;
      }
      out.push_back({at[(best + n - 1) % n], at[best], at[(best + 1) % n]});
      at.erase(at.begin() + static_cast<ptrdiff_t>(best));
      from = 0;
    }
  }
  if (std::fabs(Cross(pts[at[0]], pts[at[1]], pts[at[2]])) > eps) out.push_back({at[0], at[1], at[2]});
  return out;
}

}  // namespace yc::engine
