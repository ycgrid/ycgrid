// SPDX-License-Identifier: Apache-2.0
// Justify and Distributed alignment (Excel 16, read from its PDF 2026-12-01): which words go where.
#include <catch2/catch_test_macros.hpp>

#include "model/cell_layout.h"
#include "model/cf_icons.h"
#include "model/rules.h"

#include <cmath>

using namespace yc::model;

namespace {
// 10 a character, 20 a CJK one
float W(const std::string& t) {
  float w = 0;
  for (size_t i = 0; i < t.size();) {
    const unsigned char b = static_cast<unsigned char>(t[i]);
    const size_t n = b < 0x80 ? 1 : b < 0xE0 ? 2 : b < 0xF0 ? 3 : 4;
    w += n >= 3 ? 20.0f : 10.0f;
    i += n;
  }
  return w;
}
std::vector<CellPiece> Lay(const std::string& t, HAlign h, VAlign v, float width, float height = 100, bool last = false, float indent = 0) {
  CellLayoutOptions o;
  o.halign = h;
  o.valign = v;
  o.width = width;
  o.height = height;
  o.line = 10;
  o.last_line = last;
  o.indent = indent;
  return LayoutCell(t, o, W);
}
}  // namespace

TEST_CASE("cell layout: distributed words reach both edges, one word is centered") {
  auto p = Lay("one two", HAlign::Distributed, VAlign::Top, 100);
  REQUIRE(p.size() == 2);
  CHECK(p[0].x == 0);
  CHECK(p[1].x + p[1].w == 100);
  p = Lay("one", HAlign::Distributed, VAlign::Top, 100);
  REQUIRE(p.size() == 1);
  CHECK(p[0].x == 35);
  // CJK characters spread one by one, an indent on both sides
  p = Lay("\xE4\xB8\xAD\xE6\x96\x87\xE5\xAD\x97", HAlign::Distributed, VAlign::Top, 120, 100, false, 10);
  REQUIRE(p.size() == 3);
  CHECK(p[0].x == 10);
  CHECK(p[1].x == 50);
  CHECK(p[2].x + p[2].w == 110);
  // Justify distributed leaves half a gap at each end
  p = Lay("a b", HAlign::Distributed, VAlign::Top, 60, 100, true);
  REQUIRE(p.size() == 2);
  CHECK(p[0].x == 7.5f);
  CHECK(p[1].x + p[1].w == 52.5f);
}

TEST_CASE("cell layout: justified lines reach both edges but the last") {
  const auto p = Lay("the quick brown fox", HAlign::Justify, VAlign::Bottom, 100, 50);
  // "the quick" / "brown fox"
  REQUIRE(p.size() == 3);
  CHECK(p[0].text == "the");
  CHECK(p[1].x + p[1].w == 100);
  CHECK(p[2].text == "brown fox");
  CHECK(p[2].x == 0);
  CHECK(p[2].y == 40);
  CHECK(p[0].y == 30);
}

TEST_CASE("cell layout: lines spread over the height, one line at the top or in the middle") {
  auto p = Lay("one two six", HAlign::Left, VAlign::Justify, 40, 100);
  REQUIRE(p.size() == 3);
  CHECK(p[0].y == 0);
  CHECK(p[1].y == 45);
  CHECK(p[2].y == 90);
  CHECK(Lay("one", HAlign::Left, VAlign::Justify, 40)[0].y == 0);
  CHECK(Lay("one", HAlign::Left, VAlign::Distributed, 40)[0].y == 45);
  CHECK(Lay("", HAlign::Justify, VAlign::Justify, 40).empty());
}

TEST_CASE("An icon set's icons: each set has shapes of its own, filled as Excel 16 fills them") {
  using namespace yc::model;
  auto filled = [](int style, int index, uint32_t color) {
    int n = 0;
    for (const IconPart& p : CfIconParts(style, index)) n += p.color == color;
    return n;
  };
  const uint32_t blue = 0xFF3F7AB5;
  for (int i = 0; i < 4; ++i) CHECK(filled(kIcon4Ratings, i, blue) == i + 1);
  for (int i = 0; i < 5; ++i) CHECK(filled(kIcon5Ratings, i, blue) == i);
  for (int i = 0; i < 5; ++i) CHECK(filled(kIcon5Boxes, i, blue) == i);
  for (int style = kIcon3Arrows; style <= kIcon5Boxes; ++style) {
    for (int i = 0; i < IconSetCount(style); ++i) {
      const auto parts = CfIconParts(style, i);
      REQUIRE_FALSE(parts.empty());
      for (const IconPart& p : parts) {
        REQUIRE(p.points.size() >= 3);
        for (const auto& [x, y] : p.points) CHECK((x >= -1.2f && x <= 1.2f && y >= -1.2f && y <= 1.2f));
      }
    }
  }
}
