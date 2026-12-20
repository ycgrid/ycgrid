// SPDX-License-Identifier: Apache-2.0
// npy.h - reading NumPy .npy column files (yc.data.save_columns): numbers, dates, booleans and fixed-width text,
// straight from disk into C++ (plots and the Data View don't pass through Python or the data channel)
#pragma once

#include <cstdint>
#include <string>
#include <utility>
#include <vector>

namespace yc::app {

// what a column is read for: a plot (dates as Unix seconds of their local wall-clock time, like yc.plot's naive
// times) or the Data View (dates exact, as the wall-clock time they hold)
enum class NpyUse { Plot, View };

struct NpyColumn {
  bool text = false, date = false;
  std::vector<double> num;  // numbers (NaN = missing); dates read for a plot
  // dates read for the Data View: ticks of tick_ns nanoseconds of the wall-clock time numpy's naive datetime64 holds
  // (INT64_MIN: missing), and the digits of a second they need (0, 3, 6 or 9): a tick's milliseconds were lost
  std::vector<int64_t> ticks;
  int64_t tick_ns = 1'000'000'000;
  int digits = 0;
  // text: each row's index into dict, one entry a distinct value (B / S over fifty million rows is two strings)
  std::vector<uint32_t> codes;
  std::vector<std::string> dict;

  size_t rows() const { return text ? codes.size() : date && !ticks.empty() ? ticks.size() : num.size(); }
  const std::string& str(size_t r) const { return dict[codes[r]]; }
  std::vector<std::string> Strings() const;  // every row's text
  double Seconds(size_t r) const;            // a View date as seconds (NaN when missing)
};

// a 1-D array (or a column of a 2-D C-order array: column = its index); false with the reason on failure. A column
// preloaded by an NpyPreload of this path is taken from memory instead of the disk.
bool ReadNpy(const std::wstring& path, NpyColumn* out, std::string* error, int column = -1, NpyUse use = NpyUse::Plot);

// days since 1970-01-01 to a civil date
void NpyCivil(int64_t days, int* y, int* m, int* d);

// Reads files on the calling thread (a request's connection thread) before the request goes to the UI thread, so
// opening twenty million rows doesn't stop the screen; ReadNpy there takes them. Load reads every file added side by
// side. What isn't taken is dropped when the scope ends.
class NpyPreload {
 public:
  NpyPreload() = default;
  NpyPreload(const NpyPreload&) = delete;
  NpyPreload& operator=(const NpyPreload&) = delete;
  ~NpyPreload();
  void Add(const std::wstring& path, int column = -1, NpyUse use = NpyUse::Plot);
  void Load();

 private:
  struct Key {
    std::wstring path;
    int column;
    NpyUse use;
  };
  std::vector<Key> keys_;
};

}  // namespace yc::app
