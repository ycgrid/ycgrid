// SPDX-License-Identifier: Apache-2.0
// yc_ui_items.h - [YC] tests: every labelled control drawn in the last frame (buttons, check boxes, radio buttons, text
// boxes, menu items, tree nodes...) with its window and position, through Dear ImGui's test engine hooks
// (IMGUI_ENABLE_TEST_ENGINE in yc_imconfig.h). Off unless a test turns it on (ui.items over YCP), so it costs nothing.
#pragma once

#include "imgui.h"
#include "imgui_internal.h"

#include <string>
#include <tuple>
#include <type_traits>
#include <utility>
#include <vector>

namespace yc::ui {

struct UiItem {
  std::string label;   // as written, "##id" parts removed ("Replace All", "OK")
  std::string id;      // the whole label with its "##id" part (a swatch "##c3" has only this)
  std::string window;  // the window it is in (its title, "##id" parts removed)
  ImRect rect;         // window pixels
  bool disabled = false;
  int checked = -1;  // a check box or a checkable menu item: 0 empty, 1 ticked, 2 mixed; -1 not one
};

void RecordUiItems(bool on);
bool RecordingUiItems();
// drawn in the last frame; unlabelled ones too (color swatches, custom drawn buttons) when all is set
std::vector<UiItem> UiItems(bool all = false);
// a control drawn by hand (a status bar chip) that a test can find by its label like the others
void NoteUiItem(const char* label, const ImRect& rect);
// a cell's text drawn by hand, recorded as it is ("C##1" keeps its ## part, which labels lose)
void NoteUiText(const char* text, const ImRect& rect);
// a window's title as drawn last frame: ImGui keeps the name a "###id" window was created with, the title bar shows
// the current one (Format Chart Area, then Format Shape). The name itself when nothing was recorded.
std::string LiveWindowTitle(const char* name);
// a window whose title changes (the Format pane) gives it here every frame: ImGui keeps the first one as its name
void NoteWindowTitle(const std::string& title);
// the label of an item ImGui added without reporting one (a combo box: BeginCombo reports none), by its id
void NameUiItem(ImGuiID id, const char* label);
// whether an item ImGui added without saying it can be checked (an option button) is chosen, by its id
void NoteItemChecked(ImGuiID id, bool checked);

// a closed combo box that has the keyboard takes Windows' keys, as Excel's dialogs do: Down / Up step through the
// choices, Alt+Down opens the list, a letter goes to the next choice that starts with it (feature walk f10-5: only the
// mouse changed one, and Data Validation's Allow couldn't be set from the keyboard). True when the choice changed
bool ComboKeys(ImGuiID id, int* current, const char* const* items, int count);
bool ComboKeysZ(ImGuiID id, int* current, const char* items_separated_by_zeros);

// ImGui's combo boxes, listed in ui.items by their label ("##type" by its id): ImGui::BeginCombo tells the test hooks
// no label, and the Data Validation dialog's Allow box, like most others, was a nameless control tests couldn't find.
// Every combo box in the app goes through these (check_lessons.py's combo-name)
template <typename... A>
bool Combo(const char* label, A&&... args) {
  const ImGuiID id = ImGui::GetID(label);
  bool changed = ImGui::Combo(label, args...);  // lesson-ok: combo-name the wrapper itself
  NameUiItem(id, label);
  if constexpr (sizeof...(A) >= 2) {
    using T1 = std::decay_t<std::tuple_element_t<1, std::tuple<A...>>>;
    auto all = std::forward_as_tuple(args...);
    if constexpr (sizeof...(A) >= 3 && std::is_convertible_v<T1, const char* const*>) {
      changed = ComboKeys(id, std::get<0>(all), std::get<1>(all), static_cast<int>(std::get<2>(all))) || changed;
    } else if constexpr (std::is_convertible_v<T1, const char*>) {
      changed = ComboKeysZ(id, std::get<0>(all), std::get<1>(all)) || changed;
    }
  }
  return changed;
}
inline bool BeginCombo(const char* label, const char* preview, ImGuiComboFlags flags = 0) {
  const ImGuiID id = ImGui::GetID(label);
  const bool open = ImGui::BeginCombo(label, preview, flags);  // lesson-ok: combo-name the wrapper itself
  NameUiItem(id, label);
  return open;
}

// ImGui's option buttons, listed in ui.items with checked (True for the one chosen): ImGui::RadioButton tells the test
// hooks nothing about its state, so no test could read which option a dialog had. Every option button goes through
// these (check_lessons.py's radio-state)
inline bool RadioButton(const char* label, bool active) {
  const ImGuiID id = ImGui::GetID(label);
  const bool pressed = ImGui::RadioButton(label, active);  // lesson-ok: radio-state the wrapper itself
  NoteItemChecked(id, active);
  return pressed;
}
inline bool RadioButton(const char* label, int* v, int v_button) {
  const ImGuiID id = ImGui::GetID(label);
  const bool on = *v == v_button;
  const bool pressed = ImGui::RadioButton(label, v, v_button);  // lesson-ok: radio-state the wrapper itself
  NoteItemChecked(id, on);
  return pressed;
}

}  // namespace yc::ui
