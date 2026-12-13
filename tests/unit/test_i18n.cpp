// SPDX-License-Identifier: Apache-2.0
// UI language: translation lookup (properties that hold whatever the current language is)
#include <catch2/catch_test_macros.hpp>

#include "core/i18n.h"
#include "model/shape_effects.h"
#include "model/theme.h"

#include <cstring>
#include <string>
#include <string_view>
#include <vector>

namespace {
struct ZhPair {
  const char* en;
  const char* zh;
};
constexpr ZhPair kZhAll[] = {
#include "core/i18n_zh.inc"
};

// strict UTF-8: no stray continuation byte, no cut sequence, no overlong form
bool ValidUtf8(std::string_view s) {
  for (size_t i = 0; i < s.size();) {
    const auto b = static_cast<unsigned char>(s[i]);
    const size_t n = b < 0x80 ? 1 : (b >> 5) == 0x6 ? 2 : (b >> 4) == 0xE ? 3 : (b >> 3) == 0x1E ? 4 : 0;
    if (n == 0 || i + n > s.size() || (n == 2 && b < 0xC2)) return false;
    for (size_t k = 1; k < n; ++k) {
      if ((static_cast<unsigned char>(s[i + k]) & 0xC0) != 0x80) return false;
    }
    i += n;
  }
  return true;
}
}  // namespace

TEST_CASE("Every Chinese translation is valid UTF-8") {
  // zh-TW.json's values are C string literals: a single backslash before a Chinese comma became the escape \343
  // followed by two stray bytes, and every ui.state() in the Chinese UI failed to decode after Alt+F11 made a project
  for (const ZhPair& p : kZhAll) {
    INFO(p.en);
    CHECK(ValidUtf8(p.zh));
  }
}

TEST_CASE("TR: ImGui's ##id is kept, text without a translation comes back unchanged") {
  const char* a = TR("確定##yc_test_ok");
  REQUIRE(a != nullptr);
  CHECK(std::string_view(a).ends_with("##yc_test_ok"));
  CHECK(std::strcmp(TR("確定##yc_test_ok"), a) == 0);
  const char* raw = "這段文字沒有翻譯 12345";
  CHECK(std::strcmp(TR(raw), raw) == 0);
  CHECK(TR(nullptr) == nullptr);
  CHECK(std::wstring_view(TRW(L"沒有翻譯的寬字元")) == L"沒有翻譯的寬字元");
  CHECK(std::string_view(yc::i18n::LangCode(yc::i18n::Lang::En)) == "en");
}

TEST_CASE("SourceOf: a translation's English text, for the letters of a KeyTip") {
  // a Chinese label has no Latin letter: menu entries without Excel's fixed KeyTip got none in the Chinese UI
  yc::i18n::SetCurrent(yc::i18n::Lang::ZhTW);
  const char* zh = TR("Greater Than");
  CHECK(std::strcmp(zh, "Greater Than") != 0);
  CHECK(std::string_view(yc::i18n::SourceOf(zh)) == "Greater Than");
  CHECK(std::string_view(yc::i18n::SourceOf("not a translation")) == "not a translation");
  yc::i18n::SetCurrent(yc::i18n::Lang::En);
  CHECK(std::string_view(yc::i18n::SourceOf("Greater Than")) == "Greater Than");
}

TEST_CASE("The Data tab's Outline group and a border's Outline are two words in Chinese") {
  // feature walk f12-5: one key served both, and the group read as a shape's outline
  yc::i18n::SetCurrent(yc::i18n::Lang::ZhTW);
  const std::string group = TR("Outline##ctx_group"), border = TR("Outline");
  yc::i18n::SetCurrent(yc::i18n::Lang::En);
  CHECK(group == "\xe5\xa4\xa7\xe7\xb6\xb1");
  CHECK(border != group);
  CHECK(std::string_view(TR("Outline##ctx_group")) == "Outline");
}

TEST_CASE("finder f12-6: the theme colors, theme effects and 3-D rotations read in Chinese in the Chinese UI") {
  yc::i18n::SetCurrent(yc::i18n::Lang::ZhTW);
  std::vector<std::string> left;
  auto check = [&](const std::string& name) {
    if (name.rfind("Office", 0) == 0) return;  // (Office's own names stay as Excel shows them)
    if (name == TR(name.c_str())) left.push_back(name);
  };
  for (const auto& c : yc::model::BuiltinThemeColors()) check(c.name);
  for (const auto& e : yc::model::BuiltinThemeEffects()) check(e.name);
  for (const auto& r : yc::model::Rotations3D()) check(r.name);
  for (const char* s : {"Offset: Bottom Right", "Perspective: Below", "Relaxed Inset", "Art Deco", "Colored Outline", "Black, Dark 1"}) check(s);
  yc::i18n::SetCurrent(yc::i18n::Lang::En);
  CHECK(left.empty());
}
