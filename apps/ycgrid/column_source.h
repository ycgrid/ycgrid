// SPDX-License-Identifier: Apache-2.0
// column_source.h - [YC] where a Data View's columns come from, without copying them: a shared memory section a
// Python process wrote them into (yc.data.view of a DataFrame, an Arrow table) or .npy files mapped into memory
// (yc.data.save_columns). The columns point into the mapping, which they keep open.
#pragma once

#include "engine/column_view.h"
#include "io/msgvalue.h"

#include <memory>
#include <string>

namespace yc::app {

// dataview.open's columns: {shm, size, columns: [{name, type, offset, rows, valid, tick_ns, dict_count,
// dict_offsets, dict_data}]} or {columns: [{name, path, column}]}; null with the reason when a column can't be used
std::shared_ptr<engine::cols::Table> LoadViewTable(const io::MV& p, std::string* why);

// one column of a .npy file mapped into memory (numbers, booleans and datetime64 read where they are; text, float16
// and a column of a 2-D array made once into a column of their own)
bool MapNpyColumn(const std::wstring& path, int column, engine::cols::Column* out, std::string* why);

}  // namespace yc::app
