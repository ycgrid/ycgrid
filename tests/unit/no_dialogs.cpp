// SPDX-License-Identifier: Apache-2.0
// The unit tests' main is Catch2's: an assertion of a debug build's runtime goes to stderr from the start
// (no_dialogs.h), not into a dialog on the desktop.
#include "../no_dialogs.h"

namespace {
const yctest::NoDialogsFromStart g_no_dialogs;
}  // namespace
