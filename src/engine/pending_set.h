// SPDX-License-Identifier: Apache-2.0
// pending_set.h - the formula cells that wait for a calculation
//
// A bit a cell, in the tiles (256 rows x 16 columns) that hold some: marking a cell and taking it back allocate
// nothing and ask no hash while the cells come tile by tile, as the cells of a list do. A hash set of the cells, with
// a count for each tile and column beside it, was three hash operations and an allocation for every cell: most of the
// time of a paste beside 900,000 formulas. The tiles and the columns that hold a waiting cell are known, for the reads
// that ask whether a range waits.
//
// Like a standard container: any number of threads may read while none changes it.
#pragma once

#include <array>
#include <bit>
#include <cstddef>
#include <cstdint>
#include <iterator>
#include <unordered_map>
#include <vector>

namespace yc::engine {

class PendingSet {
 public:
  PendingSet() = default;
  PendingSet(const PendingSet&) = delete;  // (it remembers where it wrote last)
  PendingSet& operator=(const PendingSet&) = delete;

  struct Tile {
    uint64_t key = 0;    // (sheet << 48) | (row / 256 << 16) | (col / 16), as Document::TileKeyOf
    uint32_t count = 0;  // 0: the slot is free
    std::array<uint64_t, 64> bits{};  // column-major inside the tile: four words a column, a bit a row
  };

  // a cell key is (sheet << 48) | (row << 16) | col (core::CellKey)
  bool insert(uint64_t key) {  // true: it wasn't waiting
    Tile& t = tiles_[SlotFor(TileKey(key))];
    uint64_t& w = t.bits[Word(key)];
    const uint64_t bit = Bit(key);
    if (w & bit) return false;
    w |= bit;
    ++t.count;
    ++size_;
    ++ColFor(ColKey(key));
    return true;
  }

  bool erase(uint64_t key) {  // true: it was waiting
    if (size_ == 0) return false;
    const uint64_t tk = TileKey(key);
    if (tk != last_key_ || last_slot_ >= tiles_.size() || tiles_[last_slot_].key != tk || tiles_[last_slot_].count == 0) {
      const auto it = index_.find(tk);
      if (it == index_.end()) return false;
      last_key_ = tk;
      last_slot_ = it->second;
    }
    Tile& t = tiles_[last_slot_];
    uint64_t& w = t.bits[Word(key)];
    const uint64_t bit = Bit(key);
    if (!(w & bit)) return false;
    w &= ~bit;
    --size_;
    --ColFor(ColKey(key));
    if (--t.count == 0) {  // the slot is free for another tile
      index_.erase(tk);
      free_.push_back(last_slot_);
      last_key_ = kNone;
    }
    if (size_ == 0) clear();
    return true;
  }

  size_t count(uint64_t key) const {
    if (size_ == 0) return 0;
    const auto it = index_.find(TileKey(key));
    return it != index_.end() && (tiles_[it->second].bits[Word(key)] & Bit(key)) ? 1 : 0;
  }
  size_t size() const { return size_; }
  bool empty() const { return size_ == 0; }
  void reserve(size_t) {}
  void clear() {
    tiles_.clear();
    free_.clear();
    index_.clear();
    cols_.clear();
    size_ = 0;
    last_key_ = last_col_key_ = kNone;
    last_col_ = nullptr;
  }

  // the tiles that hold a waiting cell (a slot whose count is 0 holds none), and how many they are
  const std::vector<Tile>& tiles() const { return tiles_; }
  size_t tile_count() const { return index_.size(); }
  bool HasTile(uint64_t tile_key) const { return index_.count(tile_key) != 0; }
  // whether a cell of the column waits
  bool HasCol(uint32_t sheet, uint32_t col) const {
    if (size_ == 0) return false;
    const auto it = cols_.find((uint64_t{sheet} << 32) | col);
    return it != cols_.end() && it->second != 0;
  }

  // the waiting cells' keys: tile by tile, and inside a tile down each column
  class const_iterator {
   public:
    using iterator_category = std::forward_iterator_tag;
    using value_type = uint64_t;
    using difference_type = std::ptrdiff_t;
    using pointer = const uint64_t*;
    using reference = uint64_t;
    const_iterator() = default;
    uint64_t operator*() const {
      const Tile& t = (*tiles_)[slot_];
      const uint32_t bit = word_ * 64 + static_cast<uint32_t>(std::countr_zero(left_));
      const uint64_t sheet = t.key >> 48, rt = (t.key >> 16) & 0xFFFFFFFFu, ct = t.key & 0xFFFF;
      return (sheet << 48) | ((rt * 256 + bit % 256) << 16) | (ct * 16 + bit / 256);
    }
    const_iterator& operator++() {
      left_ &= left_ - 1;
      Settle();
      return *this;
    }
    const_iterator operator++(int) {
      const const_iterator was = *this;
      ++*this;
      return was;
    }
    bool operator==(const const_iterator& o) const { return slot_ == o.slot_ && word_ == o.word_ && left_ == o.left_; }
    bool operator!=(const const_iterator& o) const { return !(*this == o); }

   private:
    friend class PendingSet;
    const_iterator(const std::vector<Tile>* tiles, size_t slot) : tiles_(tiles), slot_(slot) {
      if (slot_ < tiles_->size()) {
        left_ = (*tiles_)[slot_].bits[0];
        Settle();
      }
    }
    void Settle() {  // to the next set bit, or the end
      while (left_ == 0) {
        if (++word_ == 64 || (*tiles_)[slot_].count == 0) {
          word_ = 0;
          do {
            ++slot_;
          } while (slot_ < tiles_->size() && (*tiles_)[slot_].count == 0);
          if (slot_ >= tiles_->size()) {
            slot_ = tiles_->size();
            return;
          }
        }
        left_ = (*tiles_)[slot_].bits[word_];
      }
    }
    const std::vector<Tile>* tiles_ = nullptr;
    size_t slot_ = 0;
    uint32_t word_ = 0;
    uint64_t left_ = 0;  // the bits of the word not passed yet
  };
  using iterator = const_iterator;
  const_iterator begin() const { return const_iterator(&tiles_, 0); }
  const_iterator end() const { return const_iterator(&tiles_, tiles_.size()); }

 private:
  static constexpr uint64_t kNone = ~uint64_t{0};
  static uint64_t TileKey(uint64_t key) {
    return (key & (uint64_t{0xFFFF} << 48)) | ((((key >> 16) & 0xFFFFFFFFu) / 256) << 16) | ((key & 0xFFFF) / 16);
  }
  static uint64_t ColKey(uint64_t key) { return ((key >> 48) << 32) | (key & 0xFFFF); }
  static uint32_t Word(uint64_t key) { return static_cast<uint32_t>((key & 0xF) * 4 + ((key >> 16) & 0xFF) / 64); }
  static uint64_t Bit(uint64_t key) { return uint64_t{1} << ((key >> 16) & 63); }

  size_t SlotFor(uint64_t tk) {
    if (tk == last_key_) return last_slot_;
    const auto [it, made] = index_.try_emplace(tk, size_t{0});
    if (made) {
      if (free_.empty()) {
        it->second = tiles_.size();
        tiles_.emplace_back();
      } else {
        it->second = free_.back();
        free_.pop_back();
        tiles_[it->second].bits.fill(0);
      }
      tiles_[it->second].key = tk;
    }
    last_key_ = tk;
    last_slot_ = it->second;
    return last_slot_;
  }
  uint32_t& ColFor(uint64_t ck) {
    if (ck != last_col_key_) {
      last_col_key_ = ck;
      last_col_ = &cols_[ck];  // (a node of the map: it stays where it is)
    }
    return *last_col_;
  }

  std::vector<Tile> tiles_;
  std::vector<size_t> free_;                   // the slots of tiles_ that hold no cell
  std::unordered_map<uint64_t, size_t> index_;  // tile key -> its slot
  std::unordered_map<uint64_t, uint32_t> cols_;  // (sheet << 32) | col -> the cells of the column that wait
  size_t size_ = 0;
  uint64_t last_key_ = kNone;  // the tile asked last, by the calls that change the set
  size_t last_slot_ = 0;
  uint64_t last_col_key_ = kNone;
  uint32_t* last_col_ = nullptr;
};

}  // namespace yc::engine
