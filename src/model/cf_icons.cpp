// SPDX-License-Identifier: Apache-2.0
#include "model/cf_icons.h"

#include "model/rules.h"

#include <cmath>
#include <utility>

namespace yc::model {

namespace {

using Pt = IconPoint;
constexpr float kPi = 3.14159265f;

struct Parts {
  std::vector<IconPart> out;
  void Poly(std::vector<Pt> p, uint32_t color, bool convex = true) { out.push_back(IconPart{std::move(p), color, convex}); }
  void Box(float x0, float y0, float x1, float y1, uint32_t color) { Poly({{x0, y0}, {x1, y0}, {x1, y1}, {x0, y1}}, color); }
  // part of a disc (all of it by default)
  void Disc(float x, float y, float r, uint32_t color, float a0 = 0, float a1 = 2 * kPi) {
    std::vector<Pt> p;
    const bool whole = a1 - a0 >= 2 * kPi - 0.001f;
    if (!whole) p.push_back(Pt{x, y});
    const int n = 32;
    for (int i = 0; i < n + (whole ? 0 : 1); ++i) {
      const float a = a0 + (a1 - a0) * static_cast<float>(i) / static_cast<float>(n);
      p.push_back(Pt{x + std::cos(a) * r, y + std::sin(a) * r});
    }
    Poly(std::move(p), color, whole || a1 - a0 <= kPi + 0.001f);
  }
  void Ring(float x, float y, float r, float w, uint32_t color) {
    for (int i = 0; i < 32; ++i) {
      const float a = 2 * kPi * static_cast<float>(i) / 32.0f, b = 2 * kPi * static_cast<float>(i + 1) / 32.0f;
      Poly({{x + std::cos(a) * r, y + std::sin(a) * r}, {x + std::cos(b) * r, y + std::sin(b) * r}, {x + std::cos(b) * (r - w), y + std::sin(b) * (r - w)}, {x + std::cos(a) * (r - w), y + std::sin(a) * (r - w)}}, color);
    }
  }
  void Line(float x0, float y0, float x1, float y1, float w, uint32_t color) {
    const float d = std::hypot(x1 - x0, y1 - y0);
    if (d <= 0) return;
    const float nx = -(y1 - y0) / d * w / 2, ny = (x1 - x0) / d * w / 2;
    Poly({{x0 + nx, y0 + ny}, {x1 + nx, y1 + ny}, {x1 - nx, y1 - ny}, {x0 - nx, y0 - ny}}, color);
  }
};

}  // namespace

std::vector<IconPart> CfIconParts(int style, int index) {
  const int n = IconSetCount(style);
  // (the colors and shapes of Excel 16's icons, read from a PDF of every set)
  const uint32_t red = 0xFFD65532, yellow = 0xFFEAC282, green = 0xFF68A490, gray = 0xFF7F7F7F, black = 0xFF505050, pink = 0xFFEDADA0, blue = 0xFF3F7AB5,
                 off = 0xFFB1B1B1, white = 0xFFFFFFFF;
  // color from red (lowest) to green (highest)
  auto ryg = [&](int i) { return n == 3 ? (i == 0 ? red : i == 1 ? yellow : green) : (i == 0 ? red : i == n - 1 ? green : yellow); };
  Parts p;
  switch (style) {
    case kIcon3Arrows: case kIcon3ArrowsGray: case kIcon4Arrows: case kIcon4ArrowsGray: case kIcon5Arrows: case kIcon5ArrowsGray: {
      const bool g = style == kIcon3ArrowsGray || style == kIcon4ArrowsGray || style == kIcon5ArrowsGray;
      const float ang = n == 3 ? (index == 0 ? kPi / 2 : index == 1 ? 0.0f : -kPi / 2) : (kPi / 2 - kPi * static_cast<float>(index) / static_cast<float>(n - 1));
      const uint32_t col = g ? gray : ryg(index);
      const float dx = std::cos(ang), dy = std::sin(ang);
      // a shaft and a head of two thick strokes, turned from pointing right
      auto at = [&](float x, float y) { return Pt{x * dx - y * dy, x * dy + y * dx}; };
      p.Poly({at(1, 0), at(0.1f, -0.9f), at(-0.35f, -0.9f), at(-0.35f, -0.62f), at(-0.02f, -0.27f), at(-1, -0.27f), at(-1, 0.27f), at(-0.02f, 0.27f), at(-0.35f, 0.62f),
              at(-0.35f, 0.9f), at(0.1f, 0.9f)},
             col, false);
      break;
    }
    case kIcon3Flags:
      p.Line(-0.6f, -1, -0.6f, 1, 0.15f, off);
      p.Poly({{-0.5f, -0.9f}, {0.8f, -0.4f}, {-0.5f, 0.1f}}, ryg(index));
      break;
    case kIcon3TrafficLights1: case kIcon3TrafficLights2: case kIcon4TrafficLights: case kIcon4RedToBlack: {
      uint32_t col = ryg(index);
      if (style == kIcon4TrafficLights) col = index == 0 ? black : index == 1 ? red : index == 2 ? yellow : green;
      if (style == kIcon4RedToBlack) col = index == 0 ? black : index == 1 ? off : index == 2 ? pink : red;
      if (style == kIcon3TrafficLights2) p.Box(-1, -1, 1, 1, black);
      p.Disc(0, 0, style == kIcon3TrafficLights2 ? 0.72f : 0.95f, col);
      break;
    }
    case kIcon3Signs:
      if (index == 2) p.Disc(0, 0, 0.95f, green);
      else if (index == 1) p.Poly({{0, -1}, {1, 0.85f}, {-1, 0.85f}}, yellow);
      else p.Poly({{0, -1}, {1, 0}, {0, 1}, {-1, 0}}, red);
      break;
    case kIcon3Symbols: case kIcon3Symbols2: {
      const bool circled = style == kIcon3Symbols;
      const uint32_t col = ryg(index), mark = circled ? white : col;
      if (circled) p.Disc(0, 0, 0.95f, col);
      const float w = circled ? 0.28f : 0.42f, k = circled ? 0.45f : 0.75f;
      if (index == 2) {
        p.Line(-k, 0, -k * 0.2f, k * 0.8f, w, mark);
        p.Line(-k * 0.2f, k * 0.8f, k, -k * 0.8f, w, mark);
      } else if (index == 1) {
        p.Line(0, -k, 0, k * 0.3f, w, mark);
        p.Disc(0, k * 0.85f, w * 0.6f, mark);
      } else {
        p.Line(-k, -k, k, k, w, mark);
        p.Line(-k, k, k, -k, w, mark);
      }
      break;
    }
    case kIcon4Ratings: case kIcon5Ratings: {
      // four signal bars: one to four of them in the set of four, none to four in the set of five
      const int bars = 4, on = style == kIcon4Ratings ? index + 1 : index;
      for (int i = 0; i < bars; ++i) {
        const float x0 = -1 + 0.5f * static_cast<float>(i), h = 2.0f * static_cast<float>(i + 1) / static_cast<float>(bars);
        p.Box(x0, 1 - h, x0 + 0.42f, 1, i < on ? blue : off);
      }
      break;
    }
    case kIcon5Quarters:
      p.Ring(0, 0, 0.95f, 0.12f, black);
      for (int q = 0; q < index && index < 4; ++q) p.Disc(0, 0, 0.9f, black, -kPi / 2 + kPi / 2 * static_cast<float>(q), kPi / 2 * static_cast<float>(q));
      if (index >= 4) p.Disc(0, 0, 0.9f, black);
      break;
    case kIcon3Stars: {
      const uint32_t gold = yellow;
      std::vector<Pt> pts;
      for (int i = 0; i < 10; ++i) {
        const float a = -kPi / 2 + kPi * static_cast<float>(i) / 5.0f, rr = i % 2 ? 0.42f : 1.0f;
        pts.push_back(Pt{std::cos(a) * rr, std::sin(a) * rr});
      }
      if (index == 2) p.Poly(pts, gold, false);
      if (index == 1) {  // the left half
        std::vector<Pt> half;
        half.push_back(Pt{0.0f, -1.0f});
        half.push_back(Pt{0.0f, 0.42f});
        for (int i = 6; i < 10; ++i) half.push_back(pts[static_cast<size_t>(i)]);
        p.Poly(std::move(half), gold, false);
      }
      for (size_t i = 0; i < 10; ++i) p.Line(pts[i].x, pts[i].y, pts[(i + 1) % 10].x, pts[(i + 1) % 10].y, 0.12f, gold);
      break;
    }
    case kIcon3Triangles:
      if (index == 2) p.Poly({{0, -0.5f}, {1, 0.45f}, {-1, 0.45f}}, green);
      else if (index == 1) p.Box(-0.9f, -0.22f, 0.9f, 0.22f, yellow);
      else p.Poly({{-1, -0.45f}, {1, -0.45f}, {0, 0.5f}}, red);
      break;
    case kIcon5Boxes:
      for (int i = 0; i < 4; ++i) {  // filled from the lower left one on
        const float x0 = i % 2 ? 0.06f : -0.95f, y0 = i / 2 ? -0.95f : 0.06f;
        p.Box(x0, y0, x0 + 0.89f, y0 + 0.89f, i < index ? blue : off);
      }
      break;
    default: p.Disc(0, 0, 0.9f, ryg(index)); break;
  }
  return std::move(p.out);
}

}  // namespace yc::model
