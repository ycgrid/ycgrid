// SPDX-License-Identifier: Apache-2.0
// utf8.h - cutting and counting UTF-8 text by characters, never in the middle of one: a string cut by bytes
// (substr(0, n)) can end with half a Chinese character, which no reader decodes (the UI shows a broken glyph, and a
// client reading it over YCP fails on every later call).
#pragma once

#include <cstddef>
#include <cstdint>
#include <string>
#include <string_view>

namespace yc::core {

// true for a byte that starts a character (ASCII, or the lead byte of a sequence); continuation bytes are 10xxxxxx
inline bool Utf8Lead(unsigned char b) { return (b & 0xC0) != 0x80; }

// the number of characters (code points) in s
inline size_t Utf8Length(std::string_view s) {
  size_t n = 0;
  for (const char ch : s) n += Utf8Lead(static_cast<unsigned char>(ch)) ? 1 : 0;
  return n;
}

// the length of the character that starts at s[i], 0 when the bytes there are none (a stray or cut sequence, an
// overlong form, a surrogate)
inline size_t Utf8CharAt(std::string_view s, size_t i) {
  const auto b = [&](size_t k) { return i + k < s.size() ? static_cast<unsigned char>(s[i + k]) : 0u; };
  const auto tail = [&](size_t k) { return (b(k) & 0xC0) == 0x80; };
  const unsigned c = b(0);
  if (c < 0x80) return 1;
  if (c >= 0xC2 && c <= 0xDF) return tail(1) ? 2 : 0;
  if (c >= 0xE0 && c <= 0xEF) return tail(1) && tail(2) && !(c == 0xE0 && b(1) < 0xA0) && !(c == 0xED && b(1) > 0x9F) ? 3 : 0;
  if (c >= 0xF0 && c <= 0xF4) return tail(1) && tail(2) && tail(3) && !(c == 0xF0 && b(1) < 0x90) && !(c == 0xF4 && b(1) > 0x8F) ? 4 : 0;
  return 0;
}

// s as valid UTF-8, each byte that is no character's replaced by U+FFFD: what comes from outside as text (a request's
// text, bytes given as a cell's value) goes through it, or every later answer that holds it can't be decoded. NULs go:
// a C string ends there, and a window whose title began with one had no name at all, which ends ImGui
inline std::string Utf8Valid(std::string s) {
  std::erase(s, '\0');
  size_t i = 0;
  while (i < s.size()) {
    const size_t n = Utf8CharAt(s, i);
    if (!n) break;
    i += n;
  }
  if (i == s.size()) return s;
  std::string out = s.substr(0, i);
  while (i < s.size()) {
    const size_t n = Utf8CharAt(s, i);
    if (n) out.append(s, i, n);
    else out += "\xEF\xBF\xBD";
    i += n ? n : 1;
  }
  return out;
}

// the longest prefix of s that is at most max_bytes long and ends on a character boundary
inline std::string_view Utf8Prefix(std::string_view s, size_t max_bytes) {
  if (s.size() <= max_bytes) return s;
  size_t n = max_bytes;
  while (n > 0 && !Utf8Lead(static_cast<unsigned char>(s[n]))) --n;
  return s.substr(0, n);
}

// the first max_chars characters of s
inline std::string_view Utf8First(std::string_view s, size_t max_chars) {
  size_t seen = 0;
  for (size_t i = 0; i < s.size(); ++i) {
    if (!Utf8Lead(static_cast<unsigned char>(s[i]))) continue;
    if (seen == max_chars) return s.substr(0, i);
    ++seen;
  }
  return s;
}

// the longest prefix of s of at most max_units UTF-16 units (Excel's characters: one past U+FFFF is two)
inline std::string_view Utf16First(std::string_view s, size_t max_units) {
  if (s.size() <= max_units) return s;
  size_t units = 0;
  for (size_t i = 0; i < s.size(); ++i) {
    const unsigned char b = static_cast<unsigned char>(s[i]);
    if (!Utf8Lead(b)) continue;
    units += b >= 0xF0 ? 2 : 1;
    if (units > max_units) return s.substr(0, i);
  }
  return s;
}

// a caret in s: clamped to it and on a character's first byte (a caret kept from an older text fell inside a Chinese
// character, and text typed there made the entry invalid UTF-8: chaos seed 8851)
inline int Utf8Caret(std::string_view s, int pos) {
  int p = pos < 0 ? 0 : pos > static_cast<int>(s.size()) ? static_cast<int>(s.size()) : pos;
  while (p > 0 && p < static_cast<int>(s.size()) && !Utf8Lead(static_cast<unsigned char>(s[static_cast<size_t>(p)]))) --p;
  return p;
}

}  // namespace yc::core
