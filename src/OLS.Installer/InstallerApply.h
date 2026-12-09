#pragma once
#include <windows.h>

namespace ols {
// Burn requires a live parent HWND even for quiet/passive installations. The
// message-loop window is kept hidden in those modes; no visible UI is needed.
template<typename Apply>
HRESULT ApplyInstallerPlan(HRESULT planned, HWND window, Apply apply) {
    if (FAILED(planned)) return planned;
    if (!window || !IsWindow(window)) return HRESULT_FROM_WIN32(ERROR_INVALID_WINDOW_HANDLE);
    return apply(window);
}
}
