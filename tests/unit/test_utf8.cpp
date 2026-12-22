// SPDX-License-Identifier: Apache-2.0
// Text cut by characters, never in the middle of a UTF-8 sequence (sheet names, undo labels, previews)
#include <catch2/catch_test_macros.hpp>

#include "core/utf8.h"
#include "io/msgvalue.h"

#include <string>

using namespace yc::core;

namespace {
const std::string kTsmc = "\xE5\x8F\xB0\xE7\xA9\x8D\xE9\x9B\xBB";  // three CJK characters, 9 bytes
}

TEST_CASE("UTF-8: characters are counted, not bytes") {
  CHECK(Utf8Length("") == 0);
  CHECK(Utf8Length("abc") == 3);
  CHECK(Utf8Length(kTsmc) == 3);
  CHECK(Utf8Length("a" + kTsmc + "b") == 5);
  CHECK(Utf8Length("\xC3\xA9") == 1);          // é (2 bytes)
  CHECK(Utf8Length("\xF0\x9F\x98\x80") == 1);  // an emoji (4 bytes)
}

TEST_CASE("UTF-8: a prefix by bytes ends on a character boundary") {
  const std::string mixed = "x" + kTsmc + kTsmc;  // 1 + 18 bytes
  CHECK(Utf8Prefix(mixed, 100) == mixed);
  CHECK(Utf8Prefix(mixed, 19) == mixed);
  CHECK(Utf8Prefix(mixed, 18) == "x" + kTsmc + kTsmc.substr(0, 6));  // byte 18 is inside the last character: it goes
  CHECK(Utf8Prefix(mixed, 17) == "x" + kTsmc + kTsmc.substr(0, 6));
  CHECK(Utf8Prefix(mixed, 16) == "x" + kTsmc + kTsmc.substr(0, 6));
  CHECK(Utf8Prefix(mixed, 4) == "x" + kTsmc.substr(0, 3));
  CHECK(Utf8Prefix(mixed, 3) == "x");
  CHECK(Utf8Prefix(mixed, 1) == "x");
  CHECK(Utf8Prefix(mixed, 0).empty());
  CHECK(Utf8Prefix("abcdef", 3) == "abc");
  // every prefix is complete UTF-8: no continuation byte is left without its lead
  for (size_t n = 0; n <= mixed.size(); ++n) {
    const std::string_view p = Utf8Prefix(mixed, n);
    CHECK(p.size() <= Utf8Length(p) * 3);
    CHECK((p.empty() || Utf8Lead(static_cast<unsigned char>(mixed[p.size() < mixed.size() ? p.size() : 0]))));
  }
}

TEST_CASE("UTF-8: the first n characters") {
  const std::string mixed = "a" + kTsmc + "b";
  CHECK(Utf8First(mixed, 0).empty());
  CHECK(Utf8First(mixed, 1) == "a");
  CHECK(Utf8First(mixed, 2) == "a" + kTsmc.substr(0, 3));
  CHECK(Utf8First(mixed, 4) == "a" + kTsmc);
  CHECK(Utf8First(mixed, 5) == mixed);
  CHECK(Utf8First(mixed, 50) == mixed);
}

TEST_CASE("A caret lands on a character's first byte (chaos seed 8851)") {
  const std::string t = "=)(" + kTsmc + "!C27";  // the first CJK character is bytes 3..5
  CHECK(Utf8Caret(t, 3) == 3);
  CHECK(Utf8Caret(t, 4) == 3);
  CHECK(Utf8Caret(t, 5) == 3);
  CHECK(Utf8Caret(t, 6) == 6);
  CHECK(Utf8Caret(t, -2) == 0);
  CHECK(Utf8Caret(t, 999) == static_cast<int>(t.size()));
}

TEST_CASE("Text from outside is made valid UTF-8, and a message can't claim more than it holds") {
  using yc::core::Utf8Valid;
  const std::string fffd = "\xEF\xBF\xBD";
  CHECK(Utf8Valid("abc") == "abc");
  CHECK(Utf8Valid("\xE4\xB8\xAD\xF0\x9F\x98\x80") == "\xE4\xB8\xAD\xF0\x9F\x98\x80");
  CHECK(Utf8Valid("\xFF\xFE") == fffd + fffd);
  CHECK(Utf8Valid(std::string("a\0b\0", 4)) == "ab");
  CHECK(Utf8Valid("a\xE4\xB8") == "a" + fffd + fffd);              // half a character
  CHECK(Utf8Valid("\xED\xA0\x80x") == fffd + fffd + fffd + "x");  // a surrogate
  CHECK(Utf8Valid("\xC0\x80") == fffd + fffd);                     // an overlong form
  // [0xFFFFFFFF items] in five bytes
  yc::io::MV v;
  const std::string claims("\xDD\xFF\xFF\xFF\xFF", 5), map("\xDF\xFF\xFF\xFF\xFF\x00\x00", 7);
  yc::io::MsgReader r(claims), r2(map);
  CHECK_FALSE(yc::io::Decode(r, &v));
  CHECK_FALSE(yc::io::Decode(r2, &v));
  yc::io::MV list = yc::io::MV::Array();
  list.Push(yc::io::MV::Int(5));
  const yc::io::MV& c = list;
  CHECK(c.a[0].i == 5);
  CHECK(c.a[3].IsNil());
  CHECK_THROWS(list.a[3].i = 1);
}
