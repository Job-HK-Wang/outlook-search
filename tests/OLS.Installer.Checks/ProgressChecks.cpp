#include "../../src/OLS.Installer/InstallerProgress.h"
#include <iostream>
#include <stdexcept>

using namespace ols;

static HWND CreateTestWindow() {
    // Offscreen, without activating or opening a taskbar entry on the user's desktop.
    return CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE, L"STATIC", L"OLS Progress Checks",
        WS_POPUP | WS_VISIBLE, -4000, -4000, 1300, 510,
        nullptr, nullptr, GetModuleHandleW(nullptr), nullptr);
}

static void Require(bool condition, const char* message) {
    if (!condition) throw std::runtime_error(message);
}

static std::wstring Label(HWND label) {
    wchar_t buffer[192] = {};
    GetWindowTextW(label, buffer, ARRAYSIZE(buffer));
    return buffer;
}

static void CheckLayout(InstallerProgress& view, HWND window, HWND label, HWND meter, UINT dpi) {
    SetWindowPos(window, nullptr, 0, 0, InstallerPixels(644, dpi), InstallerPixels(250, dpi),
        SWP_NOMOVE | SWP_NOACTIVATE | SWP_NOZORDER);
    view.Layout(dpi, reinterpret_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT)));
    RECT text{}, bar{}, client{};
    GetWindowRect(label, &text);
    GetWindowRect(meter, &bar);
    MapWindowPoints(HWND_DESKTOP, window, reinterpret_cast<POINT*>(&text), 2);
    MapWindowPoints(HWND_DESKTOP, window, reinterpret_cast<POINT*>(&bar), 2);
    GetClientRect(window, &client);
    Require(text.left == bar.left && text.bottom <= bar.top &&
        bar.right <= client.right && bar.bottom <= client.bottom, "The label overlaps or clips the native progress bar.");
    Require(bar.bottom - bar.top == InstallerPixels(19, dpi), "The progress bar height did not scale.");
}

int main() {
    INITCOMMONCONTROLSEX classes{sizeof(classes), ICC_PROGRESS_CLASS};
    const HWND window = CreateTestWindow();
    const HWND fallbackWindow = CreateTestWindow();
    try {
        Require(FindResourceW(nullptr, MAKEINTRESOURCEW(1), RT_MANIFEST) != nullptr,
            "Expected the Common Controls dependency inside the executable.");
        Require(InitCommonControlsEx(&classes) && window && fallbackWindow, "Win32 controls could not initialize.");
        InstallerProgress view;
        Require(view.Create(window, true), "The actual Win32 progress class failed to create.");
        const HWND label = GetDlgItem(window, InstallerProgress::LabelId);
        const HWND meter = GetDlgItem(window, InstallerProgress::MeterId);
        CheckLayout(view, window, label, meter, 96);
        Require(!IsWindowVisible(meter), "The progress bar appeared before installation began.");
        view.Stage(InstallStage::Planning);
        UpdateWindow(window);
        UpdateWindow(meter);
        Require(IsWindowVisible(label) && IsWindowVisible(meter), "The first installation frame has no visible progress.");
        Require((GetWindowLongPtrW(meter, GWL_STYLE) & PBS_MARQUEE) && Label(label) == InstallStageText(InstallStage::Planning),
            "Planning must show activity immediately without a guessed percent.");
        Require(SendMessageW(meter, PBM_SETMARQUEE, TRUE, 35) != 0,
            "The native control did not start its marquee timer; verify the embedded Common Controls v6 manifest.");

        for (UINT dpi : {96u, 144u, 192u}) CheckLayout(view, window, label, meter, dpi);
        for (auto state : {InstallStage::Elevation, InstallStage::Extracting, InstallStage::CheckingPackages,
                InstallStage::Prerequisite, InstallStage::Installing, InstallStage::Repairing, InstallStage::Removing}) {
            view.Stage(state);
            Require(IsWindowVisible(meter) && Label(label) == InstallStageText(state),
                "A package phase was missing its status or activity.");
        }
        view.Stage(InstallStage::Installing);
        view.Overall(42);
        Require(SendMessageW(meter, PBM_GETPOS, 0, 0) == 42 && Label(label).find(L"42%") != std::wstring::npos &&
            !(GetWindowLongPtrW(meter, GWL_STYLE) & PBS_MARQUEE), "Actual Burn progress was not shown.");
        view.Overall(13);
        Require(SendMessageW(meter, PBM_GETPOS, 0, 0) == 42, "Late callbacks moved overall progress backwards.");
        view.Overall(100);
        Require(SendMessageW(meter, PBM_GETPOS, 0, 0) == 99, "Progress reached 100% before registration was verified.");
        view.Stage(InstallStage::Verifying);
        Require((GetWindowLongPtrW(meter, GWL_STYLE) & PBS_MARQUEE) && Label(label) == InstallStageText(InstallStage::Verifying),
            "Verification must show a distinct activity state.");
        view.Stage(InstallStage::Complete);
        Require(SendMessageW(meter, PBM_GETPOS, 0, 0) == 100 && Label(label).find(L"100%") != std::wstring::npos,
            "Successful completion did not reach 100%.");

        for (auto state : {InstallStage::Restart, InstallStage::Failed}) {
            InstallerProgress interrupted;
            Require(interrupted.Create(fallbackWindow, true), "Terminal test controls failed to create.");
            const HWND terminalLabel = GetDlgItem(fallbackWindow, InstallerProgress::LabelId);
            const HWND terminalMeter = GetDlgItem(fallbackWindow, InstallerProgress::MeterId);
            interrupted.Stage(InstallStage::RollingBack);
            Require(IsWindowVisible(terminalMeter) && Label(terminalLabel) == InstallStageText(InstallStage::RollingBack),
                "Rollback activity was not shown.");
            interrupted.Stage(state);
            interrupted.Overall(100);
            Require(!IsWindowVisible(terminalMeter) && Label(terminalLabel) == InstallStageText(state),
                "A failed or interrupted operation was shown as complete.");
            DestroyWindow(terminalLabel);
            DestroyWindow(terminalMeter);
        }

        InstallerProgress unavailable;
        Require(!unavailable.Create(fallbackWindow, false), "Missing common controls were not reported.");
        unavailable.Stage(InstallStage::Extracting);
        const HWND fallbackLabel = GetDlgItem(fallbackWindow, InstallerProgress::LabelId);
        Require(fallbackLabel && IsWindowVisible(fallbackLabel) && Label(fallbackLabel) == InstallStageText(InstallStage::Extracting),
            "The status label did not survive progress-control initialization failure.");
        std::cout << "PASS Win32 first frame, 100/150/200% layouts, package phases, live percentage, "
            "verification, restart and failure, and text fallback.\n";
    } catch (const std::exception& error) {
        std::cerr << error.what() << '\n';
        return 1;
    }
    DestroyWindow(fallbackWindow);
    DestroyWindow(window);
    return 0;
}
