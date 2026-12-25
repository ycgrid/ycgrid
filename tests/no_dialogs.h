// SPDX-License-Identifier: Apache-2.0
// A test program never opens a window. In a debug build an assertion of the C runtime (an index past a string's end,
// an iterator of another container) is a dialog that waits for a click, on the desktop of whoever runs the tests:
// here its text goes to stderr and the program ends there, as on a failed check.
#pragma once

#if defined(_MSC_VER)
#include <crtdbg.h>
#include <cstdlib>
#include <windows.h>
#endif

namespace yctest {

inline void NoDialogs() {
#if defined(_MSC_VER)
  // (in a release build these are empty)
  _CrtSetReportMode(_CRT_WARN, _CRTDBG_MODE_FILE);
  _CrtSetReportFile(_CRT_WARN, _CRTDBG_FILE_STDERR);
  _CrtSetReportMode(_CRT_ERROR, _CRTDBG_MODE_FILE);
  _CrtSetReportFile(_CRT_ERROR, _CRTDBG_FILE_STDERR);
  _CrtSetReportMode(_CRT_ASSERT, _CRTDBG_MODE_FILE);
  _CrtSetReportFile(_CRT_ASSERT, _CRTDBG_FILE_STDERR);
  _set_abort_behavior(0, _WRITE_ABORT_MSG | _CALL_REPORTFAULT);
  SetErrorMode(SEM_FAILCRITICALERRORS | SEM_NOGPFAULTERRORBOX);
#endif
}

// (for a program whose main isn't its own: one of these at namespace scope)
struct NoDialogsFromStart {
  NoDialogsFromStart() { NoDialogs(); }
};

}  // namespace yctest
