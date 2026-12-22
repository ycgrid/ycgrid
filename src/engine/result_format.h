// SPDX-License-Identifier: Apache-2.0
// result_format.h - the number format a formula's result takes when it is entered into a General cell
#pragma once

#include "core/geometry.h"
#include "formula/ast.h"

#include <cstdint>
#include <functional>
#include <optional>
#include <string>

namespace yc::engine {

// what the inference asks of the workbook
struct FormatSources {
  // a cell's own format code ("" = General); sheet -1 is the formula's own
  std::function<std::string(int32_t sheet, uint32_t r, uint32_t c)> format_at;
  // the first cell a table reference names (false: none)
  std::function<bool(const formula::Node&, int32_t* sheet, uint32_t* r, uint32_t* c)> struct_at;
  // the number part of the formula gives: nullopt while a cell it reads waits for its value, NaN for a text or an error
  std::function<std::optional<double>(const formula::Node&)> value;
};

// "" = General. typed: entered by a person; Range.Formula infers less (measured apart: a product written by code is
// General whatever its factors show, a typed one isn't)
std::string InferResultFormat(const formula::Node& root, core::CellPos at, const FormatSources& src, bool typed);

// today's format (with_time: NOW's) as the system writes dates
std::string DateFormatCode(bool with_time);

}  // namespace yc::engine
