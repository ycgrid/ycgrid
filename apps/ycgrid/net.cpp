// SPDX-License-Identifier: Apache-2.0
// net.cpp - downloads for WEBSERVICE and IMAGE (WinHTTP, on at most 4 background threads)
#include "net.h"

#include "app_state.h"
#include "engine/engine.h"

#include <windows.h>
#include <winhttp.h>

#include <deque>
#include <fstream>
#include <functional>
#include <iterator>
#include <map>
#include <mutex>
#include <system_error>
#include <thread>

namespace yc::app {
namespace {

std::wstring Widen(const std::string& s) {
  if (s.empty()) return {};
  const int n = ::MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), nullptr, 0);
  std::wstring w(static_cast<size_t>(n), L'\0');
  ::MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), w.data(), n);
  return w;
}

// The downloads wait in one list, and at most four threads take from it. A thread for every download, each waiting for
// its turn, was 20,000 threads and 2.8 GB for a WEBSERVICE formula filled down 20,000 rows.
struct Downloads {
  std::mutex mu;
  std::deque<std::function<void()>> waiting;
  int threads = 0;
};

void Download(std::function<void()> job) {
  static Downloads* const all = new Downloads;  // never freed: its threads may outlive everything else
  std::lock_guard<std::mutex> lk(all->mu);
  all->waiting.push_back(std::move(job));
  if (all->threads >= 4) return;
  ++all->threads;
  try {
    std::thread([] {
      for (;;) {
        std::function<void()> next;
        {
          std::lock_guard<std::mutex> lk2(all->mu);
          if (all->waiting.empty()) {
            --all->threads;
            return;
          }
          next = std::move(all->waiting.front());
          all->waiting.pop_front();
        }
        next();
      }
    }).detach();
  } catch (const std::system_error&) {
    --all->threads;  // no thread to be had now: the next download asks for one again
  }
}

}  // namespace

bool HttpGet(const std::string& url, std::string* body, std::string* error, size_t max_bytes) {
  body->clear();
  // file: URLs (IMAGE of a local picture)
  if (url.rfind("file:", 0) == 0) {
    std::string path = url.substr(5);
    while (!path.empty() && path[0] == '/') path.erase(0, 1);
    std::ifstream f(Widen(path), std::ios::binary);
    if (!f) {
      *error = "The file can't be read";
      return false;
    }
    body->assign(std::istreambuf_iterator<char>(f), std::istreambuf_iterator<char>());
    return true;
  }
  const std::wstring wurl = Widen(url);
  URL_COMPONENTS uc{};
  uc.dwStructSize = sizeof(uc);
  wchar_t host[256] = {}, path[4096] = {};
  uc.lpszHostName = host;
  uc.dwHostNameLength = 256;
  uc.lpszUrlPath = path;
  uc.dwUrlPathLength = 4096;
  if (!::WinHttpCrackUrl(wurl.c_str(), 0, 0, &uc)) {
    *error = "Invalid URL";
    return false;
  }
  HINTERNET ses = ::WinHttpOpen(L"YCGrid", WINHTTP_ACCESS_TYPE_AUTOMATIC_PROXY, WINHTTP_NO_PROXY_NAME, WINHTTP_NO_PROXY_BYPASS, 0);
  if (!ses) {
    *error = "Network unavailable";
    return false;
  }
  ::WinHttpSetTimeouts(ses, 10000, 10000, 15000, 30000);
  bool ok = false;
  HINTERNET con = ::WinHttpConnect(ses, host, uc.nPort, 0);
  HINTERNET req = con ? ::WinHttpOpenRequest(con, L"GET", path, nullptr, WINHTTP_NO_REFERER, WINHTTP_DEFAULT_ACCEPT_TYPES,
                                             uc.nScheme == INTERNET_SCHEME_HTTPS ? WINHTTP_FLAG_SECURE : 0)
                      : nullptr;
  if (req && ::WinHttpSendRequest(req, WINHTTP_NO_ADDITIONAL_HEADERS, 0, WINHTTP_NO_REQUEST_DATA, 0, 0, 0) && ::WinHttpReceiveResponse(req, nullptr)) {
    DWORD status = 0, len = sizeof(status);
    ::WinHttpQueryHeaders(req, WINHTTP_QUERY_STATUS_CODE | WINHTTP_QUERY_FLAG_NUMBER, WINHTTP_HEADER_NAME_BY_INDEX, &status, &len, WINHTTP_NO_HEADER_INDEX);
    if (status >= 200 && status < 300) {
      ok = true;
      for (;;) {
        DWORD avail = 0;
        if (!::WinHttpQueryDataAvailable(req, &avail) || avail == 0) break;
        std::string chunk(avail, '\0');
        DWORD read = 0;
        if (!::WinHttpReadData(req, chunk.data(), avail, &read) || read == 0) break;
        body->append(chunk.data(), read);
        if (body->size() > max_bytes) {
          ok = false;
          *error = "The response is too large";
          break;
        }
      }
    } else {
      *error = "HTTP " + std::to_string(status);
    }
  } else {
    *error = "The request failed";
  }
  if (req) ::WinHttpCloseHandle(req);
  if (con) ::WinHttpCloseHandle(con);
  ::WinHttpCloseHandle(ses);
  return ok;
}

// ---- WEBSERVICE ----

NetFetcher::NetFetcher(engine::Engine* eng) : state_(std::make_shared<State>()) { state_->eng = eng; }
NetFetcher::~NetFetcher() { Shutdown(); }

void NetFetcher::Shutdown() {
  std::lock_guard<std::mutex> lk(state_->mu);
  state_->eng = nullptr;
}

void NetFetcher::Fetch(const std::string& key, const std::string& url) {
  Download([st = state_, key, url] {
    {
      std::lock_guard<std::mutex> lk(st->mu);
      if (!st->eng) return;  // YCGrid is closing: nobody waits for what is still in the list
    }
    std::string body, err;
    core::Value v;
    if (HttpGet(url, &body, &err, 4 << 20)) v = core::Value::String(body);
    else v = core::Value::Error(core::Err::Value);
    std::lock_guard<std::mutex> lk(st->mu);
    if (st->eng) st->eng->Post([key, v](engine::Document& d) { d.SetUdfResult(key, v); });
  });
}

// ---- IMAGE ----

struct ImageCache::Entry {
  bool done = false, failed = false;
  std::string bytes;
  ImTextureID tex{};
  int w = 0, h = 0;
};

ImageCache::~ImageCache() {
  for (auto& [url, e] : items_) {
    if (e->tex) ReleaseTexture(e->tex);
  }
}

ImTextureID ImageCache::Get(const std::string& url, ImVec2* size) {
  std::shared_ptr<Entry> e;
  {
    std::lock_guard<std::mutex> lk(*mu_);
    static uint32_t epoch = TextureEpoch();
    if (TexturesLost(&epoch)) {  // the pictures are fetched again: their bytes weren't kept
      for (auto& [u, x] : items_) {
        if (x->tex) ReleaseTexture(x->tex);
        x->tex = ImTextureID{};
      }
      items_.clear();
    }
    auto& slot = items_[url];
    if (!slot) {
      slot = std::make_shared<Entry>();
      std::shared_ptr<Entry> job = slot;
      HWND hwnd = hwnd_;
      // (the lock goes with the download: the cache may be gone, YCGrid closing, before a slow server has answered)
      Download([job, url, hwnd, mu = mu_] {
        std::string body, err;
        const bool ok = HttpGet(url, &body, &err, 32 << 20);
        {
          std::lock_guard<std::mutex> lk(*mu);
          job->bytes = std::move(body);
          job->failed = !ok;
          job->done = true;
        }
        if (hwnd) ::PostMessageW(hwnd, WM_NULL, 0, 0);  // wake the UI to draw it
      });
    }
    e = slot;
    if (!e->done || e->failed) return ImTextureID{};
  }
  if (!e->tex && !e->bytes.empty()) {
    e->tex = TextureFromImage(e->bytes, &e->w, &e->h);
    e->bytes.clear();
    if (!e->tex) e->failed = true;
  }
  if (size) *size = ImVec2(static_cast<float>(e->w), static_cast<float>(e->h));
  return e->tex;
}

}  // namespace yc::app
