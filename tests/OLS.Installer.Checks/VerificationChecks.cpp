#include "../../src/OLS.Installer/InstallerApply.h"
#include "../../src/OLS.Installer/InstallationVerification.h"
#include <iostream>
#include <stdexcept>

using namespace ols;

static void Require(bool condition, const char* message) {
    if (!condition) throw std::runtime_error(message);
}

static void CheckApplyParent() {
    // Full, passive and quiet all use the same real parent; only visibility
    // differs. Nothing is installed, and no desktop window is activated.
    for (int mode = 0; mode < 3; ++mode) {
        const HWND window = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
            L"STATIC", L"OLS Apply Check", WS_POPUP, -4000, -4000, 20, 20,
            nullptr, nullptr, GetModuleHandleW(nullptr), nullptr);
        Require(window != nullptr, "Could not create the synthetic parent window.");
        if (mode == 0) ShowWindow(window, SW_SHOWNOACTIVATE);
        const bool visible = IsWindowVisible(window) != FALSE;
        int calls = 0;
        const auto apply = [&](HWND parent) {
            ++calls;
            Require(parent == window && IsWindow(parent), "Burn did not receive the real parent.");
            return S_OK;
        };
        Require(ApplyInstallerPlan(S_OK, window, apply) == S_OK && calls == 1,
            "A display mode did not reach Apply with a valid HWND.");
        Require((IsWindowVisible(window) != FALSE) == visible,
            "Applying a plan changed parent visibility.");
        Require(ApplyInstallerPlan(E_FAIL, window, apply) == E_FAIL && calls == 1,
            "A failed plan invoked Apply.");
        Require(FAILED(ApplyInstallerPlan(S_OK, nullptr, apply)) && calls == 1,
            "A null parent invoked Apply.");
        Require(ApplyInstallerPlan(S_OK, window, [](HWND) { return E_UNEXPECTED; }) == E_UNEXPECTED,
            "An engine failure was lost.");
        DestroyWindow(window);
        Require(FAILED(ApplyInstallerPlan(S_OK, window, apply)) && calls == 1,
            "A destroyed parent invoked Apply.");
    }
}

static void CheckRegistrationReasons() {
    const wstring expected = L"file:///C:/OLS/OLS.AddIn.vsto|vstolocal";
    InstalledRegistration good;
    good.manifest = expected;
    good.behavior = 3;
    Require(CheckInstalledRegistration(good, expected).Passed(), "Valid registration was rejected.");
    auto value = good;
    value.machineKey = ERROR_PATH_NOT_FOUND;
    Require(CheckInstalledRegistration(value, expected).Passed(), "A missing machine parent was rejected.");
    Require(CheckInstalledRegistration(good, L"").check == InstallationCheck::InstallPath,
        "An unknown install path was accepted.");
    value = good;
    value.currentUser = ERROR_ACCESS_DENIED;
    auto result = CheckInstalledRegistration(value, expected);
    Require(result.check == InstallationCheck::CurrentUser && result.error == ERROR_ACCESS_DENIED,
        "User-context access failure was swallowed.");
    value = good;
    value.machineKey = ERROR_SUCCESS;
    Require(CheckInstalledRegistration(value, expected).check == InstallationCheck::MachineRegistration,
        "A machine registration conflict was accepted.");
    value.machineKey = ERROR_ACCESS_DENIED;
    result = CheckInstalledRegistration(value, expected);
    Require(result.check == InstallationCheck::MachineRegistration && result.error == ERROR_ACCESS_DENIED,
        "An unreadable machine registration was treated as absent.");
    for (const auto error : {ERROR_FILE_NOT_FOUND, ERROR_ACCESS_DENIED, ERROR_UNSUPPORTED_TYPE}) {
        value = good;
        value.manifestRead = error;
        result = CheckInstalledRegistration(value, expected);
        Require(result.check == InstallationCheck::ManifestRead && result.error == error,
            "A missing/unreadable/wrong-type manifest did not retain its error.");
        value = good;
        value.behaviorRead = error;
        result = CheckInstalledRegistration(value, expected);
        Require(result.check == InstallationCheck::BehaviorRead && result.error == error,
            "A missing/unreadable/wrong-type LoadBehavior did not retain its error.");
    }
    value = good;
    value.manifest = L"file:///D:/old/OLS.AddIn.vsto|vstolocal";
    Require(CheckInstalledRegistration(value, expected).check == InstallationCheck::ManifestMismatch,
        "A stale/other view was incorrectly accepted.");
    value = good;
    value.behavior = 2;
    Require(CheckInstalledRegistration(value, expected).check == InstallationCheck::BehaviorMismatch,
        "A disabled add-in was accepted.");
    Require(wcscmp(InstallationCheckName(InstallationCheck::ManifestMismatch), L"manifest_mismatch") == 0 &&
        wcscmp(InstallationCheckName(InstallationCheck::Payload), L"payload_hash") == 0,
        "Fixed diagnostic reason codes changed.");
}

int wmain(int argc, wchar_t** argv) {
    if (argc == 2 && wcscmp(argv[1], L"--read-registration") == 0) {
        // Explicit opt-in, read-only diagnostic. It never installs, writes a
        // registry value, creates a mailbox COM object or changes Outlook.
        const auto value = ReadInstalledRegistration();
        const auto result = CheckInstalledRegistration(value, ManifestUri(InstallPath()));
        std::wcout << L"{\"Reason\":\"" << InstallationCheckName(result.check) << L"\",\"Win32\":"
            << result.error << L",\"MachineStatus\":" << value.machineKey << L",\"CurrentUserStatus\":"
            << value.currentUser << L",\"RegistrationMatches\":" << (result.Passed() ? L"true" : L"false") << L"}\n";
        return 0;
    }
    try {
        Require(argc == 1, "Unexpected check arguments.");
        CheckApplyParent();
        CheckRegistrationReasons();
        std::cout << "PASS full/passive/quiet real HWND, rejected null/destroyed HWND and failed plans; "
            "typed registration errors, stale views, conflicts and fixed privacy-safe reason codes.\n";
        return 0;
    } catch (const std::exception& error) {
        std::cerr << error.what() << '\n';
        return 1;
    }
}
