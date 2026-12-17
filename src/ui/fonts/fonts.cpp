// SPDX-License-Identifier: Apache-2.0
#include "fonts/fonts.h"

#include <windows.h>
#include <dwrite.h>
#include <shlobj.h>

#include <algorithm>
#include <cstdio>
#include <cstring>
#include <filesystem>

#pragma comment(lib, "dwrite.lib")

namespace yc::ui {
namespace {

std::string FontsDir() {
  wchar_t* path = nullptr;
  std::string out = "C:\\Windows\\Fonts\\";
  if (SUCCEEDED(::SHGetKnownFolderPath(FOLDERID_Fonts, 0, nullptr, &path)) && path) {
    out = std::filesystem::path(path).string() + "\\";
  }
  if (path) ::CoTaskMemFree(path);
  return out;
}

bool Exists(const std::string& p) {
  std::error_code ec;
  return std::filesystem::exists(p, ec);
}

uint32_t Be32(const unsigned char* p) { return (uint32_t{p[0]} << 24) | (uint32_t{p[1]} << 16) | (uint32_t{p[2]} << 8) | p[3]; }
uint16_t Be16(const unsigned char* p) { return static_cast<uint16_t>((p[0] << 8) | p[1]); }

}  // namespace

float ImGuiLineHeightPerEm(const std::string& path, int font_no) {
  // ImGui (stb_truetype) gives a font of size S the line ascent - descent = S from the 'hhea' table, so its em is
  // S / ((ascender - descender) / unitsPerEm): 0.75 S for Segoe UI, 1.0 S for Calibri
  FILE* fp = nullptr;
  if (fopen_s(&fp, path.c_str(), "rb") != 0 || !fp) return 1.0f;
  std::vector<unsigned char> b;
  unsigned char buf[65536];
  for (size_t n; (n = fread(buf, 1, sizeof buf, fp)) > 0 && b.size() < (64u << 20);) b.insert(b.end(), buf, buf + n);
  fclose(fp);
  auto has = [&](size_t at, size_t len) { return at <= b.size() && len <= b.size() - at; };
  size_t base = 0;
  if (has(0, 16) && std::memcmp(b.data(), "ttcf", 4) == 0) {  // a collection: the font_no'th font's table directory
    const uint32_t count = Be32(&b[8]);
    if (font_no < 0 || static_cast<uint32_t>(font_no) >= count || !has(12 + size_t(font_no) * 4, 4)) return 1.0f;
    base = Be32(&b[12 + size_t(font_no) * 4]);
  }
  if (!has(base, 12)) return 1.0f;
  const uint16_t tables = Be16(&b[base + 4]);
  int64_t upem = 0, asc = 0, desc = 0;
  for (uint16_t i = 0; i < tables; ++i) {
    const size_t rec = base + 12 + size_t(i) * 16;
    if (!has(rec, 16)) return 1.0f;
    const uint32_t off = Be32(&b[rec + 8]);
    if (std::memcmp(&b[rec], "head", 4) == 0 && has(off, 20)) upem = Be16(&b[off + 18]);
    if (std::memcmp(&b[rec], "hhea", 4) == 0 && has(off, 8)) {
      asc = static_cast<int16_t>(Be16(&b[off + 4]));
      desc = static_cast<int16_t>(Be16(&b[off + 6]));
    }
  }
  if (upem <= 0 || asc - desc <= 0) return 1.0f;
  return std::clamp(static_cast<float>(asc - desc) / static_cast<float>(upem), 0.5f, 3.0f);
}

namespace {

// load a "Latin font + CJK fallback" combination; files that don't exist are skipped. ImGui's embedded fonts are
// compiled out (yc_imconfig.h), so a missing Latin font falls back to other fonts every Windows has; nullptr = none.
// ratio given (the UI's fonts): the fallbacks are drawn at the first font's em, as Windows' font linking does, and
// *ratio is that font's line height per em; the cells' font keeps ImGui's own sizes (its widths are measured)
ImFont* AddCombo(const std::string& dir, const char* latin, const char* cjk, int cjk_index, float* ratio = nullptr) {
  ImGuiIO& io = ImGui::GetIO();
  ImFont* font = nullptr;
  float main = 1.0f;
  for (const char* file : {latin, "tahoma.ttf", "arial.ttf"}) {
    if (Exists(dir + file)) font = io.Fonts->AddFontFromFileTTF((dir + file).c_str(), 0.0f);
    if (font) {
      main = ImGuiLineHeightPerEm(dir + file, 0);
      break;
    }
  }
  if (ratio) *ratio = main;
  if (cjk && Exists(dir + cjk)) {
    ImFontConfig cfg;
    cfg.MergeMode = font != nullptr;
    cfg.FontNo = cjk_index;
    if (font && ratio) cfg.ExtraSizeScale = ImGuiLineHeightPerEm(dir + cjk, cjk_index) / main;
    ImFont* added = io.Fonts->AddFontFromFileTTF((dir + cjk).c_str(), 0.0f, &cfg);
    if (!font) {
      font = added;
      if (ratio) *ratio = ImGuiLineHeightPerEm(dir + cjk, cjk_index);
    }
  }
  // symbol fallback (e.g. check marks, crosses, arrows)
  if (font && Exists(dir + "seguisym.ttf")) {
    ImFontConfig cfg;
    cfg.MergeMode = true;
    if (ratio) cfg.ExtraSizeScale = ImGuiLineHeightPerEm(dir + "seguisym.ttf", 0) / main;
    io.Fonts->AddFontFromFileTTF((dir + "seguisym.ttf").c_str(), 0.0f, &cfg);
  }
  return font;
}

}  // namespace

Fonts& F() {
  static Fonts fonts;
  return fonts;
}

bool LoadFonts(int icon_resource_id) {
  const std::string dir = FontsDir();
  Fonts& f = F();
  // msjh.ttc: index 0 = Microsoft JhengHei, 1 = Microsoft JhengHei UI
  float ratio = 1.0f;
  f.ui = AddCombo(dir, "segoeui.ttf", "msjh.ttc", 1, &ratio);
  [[maybe_unused]] float bold_ratio = 1.0f;  // (asked for: its fallbacks at its em)
  f.ui_bold = AddCombo(dir, "segoeuib.ttf", "msjhbd.ttc", 1, &bold_ratio);
  // the UI's text is Excel's: Segoe UI and Microsoft JhengHei UI at 9 pt, an em of 12 px at 96 DPI, on a line of 16 px.
  // ImGui's size is the line (ascent + descent), so 12 px drew an em of 9 px (6.8 pt), a quarter smaller than Excel's
  // ribbon, menus and dialogs, hard to read (reported 2026-12-17)
  f.ui_size = 12.0f * ratio;
  f.ui_small = 11.0f * ratio;
  f.grid = AddCombo(dir, "calibri.ttf", "msjh.ttc", 0);

  // Fluent icon font: the resource memory stays valid until the process exits, so the atlas doesn't take ownership.
  HRSRC res = ::FindResourceW(nullptr, MAKEINTRESOURCEW(icon_resource_id), MAKEINTRESOURCEW(10) /*RT_RCDATA*/);
  if (res) {
    HGLOBAL handle = ::LoadResource(nullptr, res);
    void* data = handle ? ::LockResource(handle) : nullptr;
    const DWORD size = ::SizeofResource(nullptr, res);
    if (data && size > 0) {
      ImFontConfig cfg;
      cfg.FontDataOwnedByAtlas = false;
      f.icons = ImGui::GetIO().Fonts->AddFontFromMemoryTTF(data, static_cast<int>(size), 0.0f, &cfg);
    }
  }
  if (!f.icons) f.icons = f.ui;
  ImGui::GetIO().FontDefault = f.ui;
  return f.ui != nullptr;
}

const std::vector<std::string>& SystemFontFamilies() {
  static std::vector<std::string> families;
  static bool loaded = false;
  if (loaded) return families;
  loaded = true;

  IDWriteFactory* factory = nullptr;
  if (FAILED(::DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory),
                                   reinterpret_cast<IUnknown**>(&factory)))) {
    return families;
  }
  IDWriteFontCollection* collection = nullptr;
  if (SUCCEEDED(factory->GetSystemFontCollection(&collection, FALSE)) && collection) {
    const UINT32 count = collection->GetFontFamilyCount();
    families.reserve(count);
    for (UINT32 i = 0; i < count; ++i) {
      IDWriteFontFamily* family = nullptr;
      if (FAILED(collection->GetFontFamily(i, &family)) || !family) continue;
      IDWriteLocalizedStrings* names = nullptr;
      if (SUCCEEDED(family->GetFamilyNames(&names)) && names) {
        UINT32 index = 0;
        BOOL exists = FALSE;
        names->FindLocaleName(L"zh-tw", &index, &exists);
        if (!exists) names->FindLocaleName(L"en-us", &index, &exists);
        if (!exists) index = 0;
        UINT32 len = 0;
        if (SUCCEEDED(names->GetStringLength(index, &len))) {
          std::wstring w(len + 1, L'\0');
          if (SUCCEEDED(names->GetString(index, w.data(), len + 1))) {
            w.resize(len);
            const int n = ::WideCharToMultiByte(CP_UTF8, 0, w.c_str(), static_cast<int>(w.size()), nullptr, 0, nullptr, nullptr);
            std::string s(static_cast<size_t>(n), '\0');
            ::WideCharToMultiByte(CP_UTF8, 0, w.c_str(), static_cast<int>(w.size()), s.data(), n, nullptr, nullptr);
            if (!s.empty() && s[0] != '@') families.push_back(std::move(s));  // names starting with '@' are vertical fonts
          }
        }
        names->Release();
      }
      family->Release();
    }
    collection->Release();
  }
  factory->Release();
  std::sort(families.begin(), families.end());
  families.erase(std::unique(families.begin(), families.end()), families.end());
  return families;
}

}  // namespace yc::ui
