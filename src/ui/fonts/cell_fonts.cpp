// SPDX-License-Identifier: Apache-2.0
#include "fonts/cell_fonts.h"

#include "fonts/fonts.h"

#include <imgui.h>
#include <misc/freetype/imgui_freetype.h>

#include <windows.h>
#include <dwrite.h>

#include <algorithm>
#include <filesystem>
#include <unordered_map>
#include <vector>

namespace yc::ui {
namespace {

struct Key {
  std::string family;
  bool bold, italic;
  bool operator==(const Key& o) const { return family == o.family && bold == o.bold && italic == o.italic; }
};
struct KeyHash {
  size_t operator()(const Key& k) const { return std::hash<std::string>()(k.family) ^ (k.bold ? 0x9e37 : 0) ^ (k.italic ? 0x7f4a1 : 0); }
};

std::unordered_map<Key, ImFont*, KeyHash> g_loaded;
std::vector<Key> g_pending;

std::wstring Wide(const std::string& s) {
  const int n = ::MultiByteToWideChar(CP_UTF8, 0, s.c_str(), static_cast<int>(s.size()), nullptr, 0);
  std::wstring w(static_cast<size_t>(n), L'\0');
  ::MultiByteToWideChar(CP_UTF8, 0, s.c_str(), static_cast<int>(s.size()), w.data(), n);
  return w;
}
std::string Narrow(const std::wstring& w) {
  const int n = ::WideCharToMultiByte(CP_UTF8, 0, w.c_str(), static_cast<int>(w.size()), nullptr, 0, nullptr, nullptr);
  std::string s(static_cast<size_t>(n), '\0');
  ::WideCharToMultiByte(CP_UTF8, 0, w.c_str(), static_cast<int>(w.size()), s.data(), n, nullptr, nullptr);
  return s;
}

// DirectWrite: family name + bold/italic -> font file path and .ttc index
// (sim: the styles the family has no face for, which the caller draws itself: 1 bold, 2 italic)
bool FindFontFile(const std::string& family, bool bold, bool italic, std::string* path, int* index, int* sim = nullptr) {
  IDWriteFactory* factory = nullptr;
  if (FAILED(::DWriteCreateFactory(DWRITE_FACTORY_TYPE_SHARED, __uuidof(IDWriteFactory), reinterpret_cast<IUnknown**>(&factory)))) return false;
  bool ok = false;
  IDWriteFontCollection* coll = nullptr;
  if (SUCCEEDED(factory->GetSystemFontCollection(&coll, FALSE)) && coll) {
    UINT32 idx = 0;
    BOOL exists = FALSE;
    coll->FindFamilyName(Wide(family).c_str(), &idx, &exists);
    IDWriteFontFamily* fam = nullptr;
    if (exists && SUCCEEDED(coll->GetFontFamily(idx, &fam)) && fam) {
      IDWriteFont* font = nullptr;
      if (SUCCEEDED(fam->GetFirstMatchingFont(bold ? DWRITE_FONT_WEIGHT_BOLD : DWRITE_FONT_WEIGHT_NORMAL, DWRITE_FONT_STRETCH_NORMAL,
                                              italic ? DWRITE_FONT_STYLE_ITALIC : DWRITE_FONT_STYLE_NORMAL, &font)) &&
          font) {
        const DWRITE_FONT_SIMULATIONS ds = font->GetSimulations();
        if (sim) *sim = (ds & DWRITE_FONT_SIMULATIONS_BOLD ? 1 : 0) | (ds & DWRITE_FONT_SIMULATIONS_OBLIQUE ? 2 : 0);
        IDWriteFontFace* face = nullptr;
        if (SUCCEEDED(font->CreateFontFace(&face)) && face) {
          UINT32 nfiles = 1;
          IDWriteFontFile* file = nullptr;
          if (SUCCEEDED(face->GetFiles(&nfiles, &file)) && file) {
            const void* key = nullptr;
            UINT32 key_size = 0;
            IDWriteFontFileLoader* loader = nullptr;
            IDWriteLocalFontFileLoader* local = nullptr;
            if (SUCCEEDED(file->GetReferenceKey(&key, &key_size)) && SUCCEEDED(file->GetLoader(&loader)) && loader &&
                SUCCEEDED(loader->QueryInterface(__uuidof(IDWriteLocalFontFileLoader), reinterpret_cast<void**>(&local))) && local) {
              UINT32 len = 0;
              if (SUCCEEDED(local->GetFilePathLengthFromKey(key, key_size, &len))) {
                std::wstring w(len + 1, L'\0');
                if (SUCCEEDED(local->GetFilePathFromKey(key, key_size, w.data(), len + 1))) {
                  w.resize(len);
                  *path = Narrow(w);
                  *index = static_cast<int>(face->GetIndex());
                  ok = true;
                }
              }
              local->Release();
            }
            if (loader) loader->Release();
            file->Release();
          }
          face->Release();
        }
        font->Release();
      }
      fam->Release();
    }
    coll->Release();
  }
  factory->Release();
  return ok;
}

ImFont* Load(const Key& k) {
  std::string path;
  int index = 0, sim = 0;
  if (!FindFontFile(k.family, k.bold, k.italic, &path, &index, &sim)) return nullptr;
  // a family without a bold or italic face (the Chinese ones have no italic) is emboldened or slanted, as Excel draws it:
  // Chinese text in italics stood upright
  auto style_flags = [](int sm) {
    return (sm & 1 ? static_cast<unsigned int>(ImGuiFreeTypeLoaderFlags_Bold) : 0u) | (sm & 2 ? static_cast<unsigned int>(ImGuiFreeTypeLoaderFlags_Oblique) : 0u);
  };
  ImGuiIO& io = ImGui::GetIO();
  ImFontConfig cfg;
  cfg.FontNo = index;
  cfg.FontLoaderFlags = io.Fonts->FontLoaderFlags | style_flags(sim);
  ImFont* f = io.Fonts->AddFontFromFileTTF(path.c_str(), 0.0f, &cfg);
  if (!f) return nullptr;
  // CJK fallback (bold uses the bold face)
  std::string cjk_path;
  int cjk_index = 0, cjk_sim = 0;
  if (FindFontFile("Microsoft JhengHei", k.bold, k.italic, &cjk_path, &cjk_index, &cjk_sim) && cjk_path != path) {
    ImFontConfig m;
    m.MergeMode = true;
    m.FontNo = cjk_index;
    m.FontLoaderFlags = io.Fonts->FontLoaderFlags | style_flags(cjk_sim);
    io.Fonts->AddFontFromFileTTF(cjk_path.c_str(), 0.0f, &m);
  }
  std::string sym;
  int sym_index = 0;
  if (FindFontFile("Segoe UI Symbol", false, false, &sym, &sym_index)) {
    ImFontConfig m;
    m.MergeMode = true;
    m.FontNo = sym_index;
    io.Fonts->AddFontFromFileTTF(sym.c_str(), 0.0f, &m);
  }
  return f;
}

}  // namespace

ImFont* CellFont(const std::string& family, bool bold, bool italic) {
  Key k{family.empty() ? std::string("Calibri") : family, bold, italic};
  auto it = g_loaded.find(k);
  if (it != g_loaded.end()) return it->second ? it->second : (bold ? F().ui_bold : F().grid);
  if (std::find(g_pending.begin(), g_pending.end(), k) == g_pending.end()) g_pending.push_back(k); // lesson-ok: find-push the fonts waiting to load
  return bold ? F().ui_bold : F().grid;
}

bool LoadPendingCellFonts() {
  if (g_pending.empty()) return false;
  for (const Key& k : g_pending) {
    ImFont* f = Load(k);
    // the default font (Calibri regular) reuses the grid font already loaded, so it isn't loaded twice
    if (!f && k.family == "Calibri" && !k.bold && !k.italic) f = F().grid;
    g_loaded[k] = f;
  }
  g_pending.clear();
  return true;
}

}  // namespace yc::ui
