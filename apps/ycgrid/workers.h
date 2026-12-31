// SPDX-License-Identifier: Apache-2.0
// workers.h - a few threads for what waits for something outside YCGrid (a download, a network drive), and what the
// window asks the file system again and again, answered there
#pragma once

#include <chrono>
#include <condition_variable>
#include <cstdint>
#include <deque>
#include <functional>
#include <memory>
#include <mutex>
#include <string>
#include <system_error>
#include <thread>
#include <utility>

namespace yc::app {

// Jobs wait in one line for one of `limit` threads, which end when the line is empty: a thread for every job, each waiting
// for its turn, was 20,000 threads for a WEBSERVICE formula filled down 20,000 rows. Made with new and never freed: a
// thread may still be inside a job when everything else is gone, so a job holds what it needs by value or shared_ptr
// and touches nothing of the window.
void NameThisThread(const wchar_t* name);  // as a debugger and scripts\ui_sampler.py show it (main.cpp)

class Workers {
 public:
  Workers(int limit, const wchar_t* name) : limit_(limit), name_(name) {}

  void Run(std::function<void()> job) {
    std::lock_guard<std::mutex> lk(mu_);
    waiting_.push_back(std::move(job));
    if (threads_ >= limit_) return;
    ++threads_;
    try {
      std::thread([this] {
        NameThisThread(name_);
        for (;;) {
          std::function<void()> next;
          {
            std::lock_guard<std::mutex> lk2(mu_);
            if (waiting_.empty()) {
              --threads_;
              return;
            }
            next = std::move(waiting_.front());
            waiting_.pop_front();
          }
          next();
        }
      }).detach();
    } catch (const std::system_error&) {
      --threads_;  // no thread to be had now: the next job asks for one again
    }
  }

 private:
  std::mutex mu_;
  std::deque<std::function<void()>> waiting_;
  int threads_ = 0;
  const int limit_;
  const wchar_t* const name_;
};

// The threads that ask the file system what the window wants to know by itself (has the project's code changed? was a
// linked workbook saved?). A network drive that has stopped answering holds one question for about twenty seconds, and
// a slow one makes every question a round trip: asked on the thread that draws, the window stood still for as long.
inline void AskFiles(std::function<void()> job) {
  static Workers* const files = new Workers(4, L"yc-files");
  files->Run(std::move(job));
}

void WakeWindow();  // any thread: the window draws a frame soon (main.cpp)

// What a look at the file system found, for the thread that draws: Get() gives the latest answer and never waits for one.
template <class T>
class Looked {
 public:
  // The answer of the last look for `key` (null before the first is back), and its number in *seq (it grows with every
  // answer). `look` runs on a file thread, again once the last answer is `every` seconds old, and holds what it needs
  // by value. first_wait: this thread waits that many seconds, at most, for the first answer of a key (what is in the
  // folder shows with the workbook that was just opened from it). The look itself is never made here: the first frame
  // can come seconds after the workbook was read, and the drive may have stopped answering meanwhile.
  std::shared_ptr<T> Get(const std::wstring& key, double every, std::function<T()> look, uint64_t* seq = nullptr, double first_wait = 0.0) {
    const std::shared_ptr<State> st = st_;
    std::unique_lock<std::mutex> lk(st->mu);
    bool first = false;
    if (!st->keyed || st->key != key) {  // another workbook or folder: what was found is about the last one
      st->keyed = true;
      st->key = key;
      st->value.reset();
      st->asking = false;
      st->due = {};
      ++st->gen;
      first = true;
    }
    if (!st->asking && std::chrono::steady_clock::now() >= st->due) {
      st->asking = true;
      AskFiles([st, gen = st->gen, every, look = std::move(look)] {
        std::shared_ptr<T> v;
        try {
          v = std::make_shared<T>(look());
        } catch (...) {  // (the last answer stays)
        }
        {
          std::lock_guard<std::mutex> lk2(st->mu);
          if (st->gen != gen) return;  // asked about what the window has left since
          st->asking = false;
          st->due = std::chrono::steady_clock::now() + Span(every);
          if (v) {
            st->value = std::move(v);
            ++st->seq;
          }
        }
        st->answered.notify_all();
        WakeWindow();
      });
    }
    if (first && first_wait > 0.0) {
      st->answered.wait_for(lk, Span(first_wait), [&st, gen = st->gen] { return st->gen != gen || !st->asking; });
    }
    if (seq) *seq = st->seq;
    return st->value;
  }

 private:
  static std::chrono::steady_clock::duration Span(double seconds) {
    return std::chrono::duration_cast<std::chrono::steady_clock::duration>(std::chrono::duration<double>(seconds));
  }
  struct State {
    std::mutex mu;
    std::condition_variable answered;
    bool keyed = false, asking = false;
    std::wstring key;
    std::shared_ptr<T> value;
    uint64_t gen = 0, seq = 0;
    std::chrono::steady_clock::time_point due{};
  };
  std::shared_ptr<State> st_ = std::make_shared<State>();
};

}  // namespace yc::app
