// SPDX-License-Identifier: Apache-2.0
// clip_bytes.h - copied cells as bytes: what one YCGrid window gives another through Windows' clipboard
//
// Every workbook is a process of its own, so a copy pasted into another workbook crosses the clipboard. As text it came
// back as what the cells showed, typed again: 1234.5678 shown with two decimals was 1234.57, the text 0050 was the
// number 50, a formula its value, and no format came along. The bytes hold the copy as a paste inside one window has
// it: the values with every digit and their kinds, the formulas that read only their own sheet, the formats.
#pragma once

#include "engine/document.h"
#include "formula/parser.h"

#include <memory>
#include <string>
#include <string_view>
#include <vector>

namespace yc::io {

// what the copied cells need of their workbook besides themselves
struct ClipSource {
  std::shared_ptr<const model::StyleTable> styles;  // the fonts and number formats the cells' formats name
  // defined names and tables: a formula that reads one, or another sheet, goes across as its value, since those aren't
  // the destination's (Excel links such a formula to the source workbook)
  std::vector<std::string> names;
  // the workbook's own sheets: set, every formula goes across as it is, for a reader that gives the same workbook's
  // (tests/fuzz/doc_fuzz --clip: a copy read from its bytes must paste as the copy itself does)
  const formula::SheetResolver* sheets = nullptr;
};
ClipSource ClipSourceOf(const model::Workbook& wb);

std::string ClipToBytes(const engine::ClipData& clip, const ClipSource& from);

// the copy for a paste into the workbook whose formats `styles` are: fonts and number formats are added to it. false
// when the bytes are damaged or need a later YCGrid; then the clipboard's text is pasted, as from any other program
bool ClipFromBytes(std::string_view bytes, model::StyleTable& styles, engine::ClipData* out, const formula::SheetResolver* sheets = nullptr);

// where the copy came from and how large it is, without its cells (they are read on the engine's thread, when it pastes
// them): what the checks before a paste ask (PasteSize, TilePaste, PasteRunsOffSheet). false as ClipFromBytes
bool ClipDimsFromBytes(std::string_view bytes, engine::ClipData* out);

}  // namespace yc::io
