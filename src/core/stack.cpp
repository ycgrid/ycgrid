// SPDX-License-Identifier: Apache-2.0
#include "core/stack.h"

#include <windows.h>

#include <cstdint>

namespace yc::core {

size_t StackLeft() {
  thread_local const uintptr_t low = [] {
    ULONG_PTR lo = 0, hi = 0;
    GetCurrentThreadStackLimits(&lo, &hi);
    return static_cast<uintptr_t>(lo);
  }();
  char here = 0;
  const uintptr_t at = reinterpret_cast<uintptr_t>(&here);
  return at > low ? at - low : 0;
}

}  // namespace yc::core
