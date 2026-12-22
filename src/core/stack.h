// SPDX-License-Identifier: Apache-2.0
#pragma once

#include <cstddef>

namespace yc::core {

// the bytes this thread's stack still has under the caller: what a recursive walk asks before it goes deeper, so that a
// formula nested or a LAMBDA calling itself too deeply is an error and not the end of the process. Counted in levels, the
// guard held only for the frame size and the stack it was tried with
size_t StackLeft();

}  // namespace yc::core
