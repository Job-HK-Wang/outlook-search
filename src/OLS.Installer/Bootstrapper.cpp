#include "Registration.h"
#include "InstallerProgress.h"
#include "InstallerApply.h"
#include "InstallerVersion.h"
#include "PrerequisiteFailure.h"

#ifndef OLS_EXTERNAL_PREREQUISITES
#define OLS_EXTERNAL_PREREQUISITES 0
#endif
#include <shellapi.h>
#include <atomic>
#include "dutil.h"
#include "dictutil.h"
#include "BootstrapperApplicationBase.h"
#include "BootstrapperApplication.h"

using namespace ols;

namespace {
constexpr int startButton = 100, removeButton = 101, closeButton = 102, launchBox = 103;
constexpr UINT discovered = WM_APP + 1, finished = WM_APP + 2, progressUpdate = WM_APP + 3;
constexpr UINT quitUi = WM_APP + 4, stageUpdate = WM_APP + 5, planned = WM_APP + 6, verified = WM_APP + 7;
constexpr auto title = L"OLS 本機搜尋 " OLS_PILOT_VERSION
#if !OLS_EXTERNAL_PREREQUISITES
    L" Pilot"
#endif
    ;

wstring Explain(DWORD code) {
    switch (code) {
    case 2001: return L"找不到已安裝的 64 位元傳統 Outlook。";
    case 2002: return L"目前只找到新版 Outlook。請先安裝 64 位元傳統 Outlook。";
    case 2003: return L"目前的傳統 Outlook 為 32 位元。";
    case 2004: return L"請儲存草稿並正常關閉 Outlook。安裝程式會繼續等待。";
    case 2005: return L"偵測到另一份整機的 OLS 登錄。請先移除原安裝。";
    case 2006: return L"公司原則阻擋 OLS 增益集。請聯絡管理員。";
    case 2007: return L"現有 OLS 登錄無法核對，請先從原安裝流程完成移除。";
    case 2008: return L"OLS 檔案或 Outlook 登錄驗證失敗。請使用同版已驗簽安裝檔修復。";
    case 2009: return L"本安裝檔需要 Windows x64 與 x64 傳統 Outlook。";
    case 2011: return L"有中央清單篩選待還原。請開啟 Outlook 並回到原資料夾，還原清單後再解除安裝。";
    case 2012: return L"OLS 索引仍在使用，或上次未完成正常退場。請用相容版本啟動並正常退場，再重試。";
    case 3010: return L"需要重新啟動 Windows。重新登入同一個帳號後會接續安裝。";
    case 1641: return L"Windows 正在重新啟動。請登入同一個帳號以繼續安裝。";
    case ERROR_INSTALL_USEREXIT: return L"安裝已取消。";
    default: return L"安裝作業失敗。錯誤碼 " + std::to_wstring(code) + L"。";
    }
}

DWORD ErrorCode(HRESULT status) {
    return HRESULT_FACILITY(status) == FACILITY_WIN32 ? HRESULT_CODE(status) : static_cast<DWORD>(status);
}

bool MayLaunchOutlook() {
    HANDLE token = nullptr;
    TOKEN_ELEVATION elevation = {};
    DWORD length = 0;
    const bool valid = OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, &token) &&
        GetTokenInformation(token, TokenElevation, &elevation, sizeof(elevation), &length);
    if (token) CloseHandle(token);
    return valid && !elevation.TokenIsElevated;
}

class Installer final : public CBootstrapperApplicationBase {
public:
    STDMETHODIMP OnCreate(IBootstrapperEngine* engine, BOOTSTRAPPER_COMMAND* command) override {
        auto status = CBootstrapperApplicationBase::OnCreate(engine, command);
        if (FAILED(status)) return status;
        interactive = command->display == BOOTSTRAPPER_DISPLAY_FULL;
        action = command->action;
        resuming = command->resumeType == BOOTSTRAPPER_RESUME_TYPE_REBOOT ||
            command->resumeType == BOOTSTRAPPER_RESUME_TYPE_INTERRUPTED;
        const wstring args = command->wzCommandLine ? command->wzCommandLine : L"";
        int count = 0;
        LPWSTR* words = CommandLineToArgvW((L"setup " + args).c_str(), &count);
        if (words) {
            for (int i = 1; i < count; ++i) {
                if (_wcsicmp(words[i], L"--auto") == 0 || _wcsicmp(words[i], L"AUTOINSTALL=1") == 0) automatic = true;
                if (_wcsicmp(words[i], L"LAUNCHOUTLOOK=0") == 0) launch = false;
            }
            LocalFree(words);
        }
        launch = launch && interactive;
        return S_OK;
    }

    STDMETHODIMP OnStartup() override {
        thread = CreateThread(nullptr, 0, StartUi, this, 0, nullptr);
        return thread ? S_OK : HRESULT_FROM_WIN32(GetLastError());
    }

    STDMETHODIMP OnDestroy(BOOL) override {
        if (thread) {
            stopping = true;
            Post(quitUi);
            WaitForSingleObject(thread, INFINITE);
            CloseHandle(thread);
        }
        return S_OK;
    }

    STDMETHODIMP OnDetectComplete(HRESULT status, BOOL) override {
        Post(discovered, static_cast<WPARAM>(status));
        return S_OK;
    }

    STDMETHODIMP OnDetectRelatedMsiPackage(LPCWSTR package, LPCWSTR family, LPCWSTR product,
        BOOL perMachine, LPCWSTR version, BOOTSTRAPPER_RELATED_OPERATION operation, BOOL* cancel) override {
        if (package && family && !perMachine && wcscmp(package, L"OlsMainMsi") == 0 &&
            _wcsicmp(family, upgradeCode) == 0 && operation == BOOTSTRAPPER_RELATED_OPERATION_MAJOR_UPGRADE)
            upgrading.store(true);
        return CBootstrapperApplicationBase::OnDetectRelatedMsiPackage(package, family, product, perMachine, version,
            operation, cancel);
    }

    STDMETHODIMP OnPlanComplete(HRESULT status) override {
        Post(planned, static_cast<WPARAM>(status));
        return S_OK;
    }

    STDMETHODIMP OnProgress(DWORD, DWORD overall, BOOL*) override {
        if (interactive) Post(progressUpdate, overall);
        return S_OK;
    }

    STDMETHODIMP OnElevateBegin(BOOL* cancel) override {
        PostStage(InstallStage::Elevation);
        return CBootstrapperApplicationBase::OnElevateBegin(cancel);
    }

    STDMETHODIMP OnElevateComplete(HRESULT status) override {
        if (SUCCEEDED(status)) PostStage(InstallStage::Planning);
        return CBootstrapperApplicationBase::OnElevateComplete(status);
    }

    STDMETHODIMP OnCacheBegin(BOOL* cancel) override {
        PostStage(InstallStage::Extracting);
        return CBootstrapperApplicationBase::OnCacheBegin(cancel);
    }

    STDMETHODIMP OnCachePackageBegin(LPCWSTR package, DWORD payloads, DWORD64 size, BOOL vital, BOOL* cancel) override {
        PostStage(InstallStage::Extracting);
        return CBootstrapperApplicationBase::OnCachePackageBegin(package, payloads, size, vital, cancel);
    }

    STDMETHODIMP OnCacheAcquireResolving(LPCWSTR package, LPCWSTR payload, LPCWSTR* paths,
        DWORD count, BOOL local, DWORD recommendedPath, LPCWSTR url, LPCWSTR container,
        BOOTSTRAPPER_CACHE_RESOLVE_OPERATION recommendation, DWORD* chosenPath,
        BOOTSTRAPPER_CACHE_RESOLVE_OPERATION* result, BOOL* cancel) override {
        if (OLS_EXTERNAL_PREREQUISITES && PrerequisiteFailure::Index(package) &&
            !local && url && recommendation == BOOTSTRAPPER_CACHE_RESOLVE_DOWNLOAD) {
            // Burn resolves the cache and local sources before the version-pinned URL.
            PostStage(InstallStage::DownloadingPrerequisite);
        }
        return CBootstrapperApplicationBase::OnCacheAcquireResolving(package, payload, paths, count,
            local, recommendedPath, url, container, recommendation, chosenPath, result, cancel);
    }

    STDMETHODIMP OnCacheAcquireComplete(LPCWSTR package, LPCWSTR payload, HRESULT status,
        BOOTSTRAPPER_CACHEACQUIRECOMPLETE_ACTION recommendation,
        BOOTSTRAPPER_CACHEACQUIRECOMPLETE_ACTION* result) override {
        if (OLS_EXTERNAL_PREREQUISITES && FAILED(status) && ErrorCode(status) != ERROR_INSTALL_USEREXIT) {
            prereqFailure.Mark(package, PrerequisiteError::Unavailable);
            LogPrerequisite(package, L"unavailable", status);
        }
        return CBootstrapperApplicationBase::OnCacheAcquireComplete(package, payload, status, recommendation, result);
    }

    STDMETHODIMP OnCacheVerifyComplete(LPCWSTR package, LPCWSTR payload, HRESULT status,
        BOOTSTRAPPER_CACHEVERIFYCOMPLETE_ACTION recommendation,
        BOOTSTRAPPER_CACHEVERIFYCOMPLETE_ACTION* result) override {
        const auto base = CBootstrapperApplicationBase::OnCacheVerifyComplete(package, payload, status, recommendation, result);
        if (OLS_EXTERNAL_PREREQUISITES && PrerequisiteFailure::Index(package)) {
            if (SUCCEEDED(status)) prereqFailure.Clear(package);
            else if (ErrorCode(status) != ERROR_INSTALL_USEREXIT) {
                prereqFailure.Clear(package);
                prereqFailure.Mark(package, PrerequisiteError::Integrity);
                *result = BOOTSTRAPPER_CACHEVERIFYCOMPLETE_ACTION_NONE;
                LogPrerequisite(package, L"integrity", status);
            }
        }
        return base;
    }

    STDMETHODIMP OnCacheVerifyBegin(LPCWSTR package, LPCWSTR payload, BOOL* cancel) override {
        PostStage(InstallStage::CheckingPackages);
        return CBootstrapperApplicationBase::OnCacheVerifyBegin(package, payload, cancel);
    }

    STDMETHODIMP OnExecutePackageBegin(LPCWSTR package, BOOL execute, BOOTSTRAPPER_ACTION_STATE operation,
        INSTALLUILEVEL level, BOOL disableExternalUiHandler, BOOL* cancel) override {
        auto stage = InstallStage::Installing;
        if (!execute) stage = InstallStage::RollingBack;
        else if (operation == BOOTSTRAPPER_ACTION_STATE_UNINSTALL) stage = InstallStage::Removing;
        else if (operation == BOOTSTRAPPER_ACTION_STATE_REPAIR) stage = InstallStage::Repairing;
        else if (package && (wcscmp(package, L"Framework48") == 0 || wcscmp(package, L"VstoRuntime") == 0 ||
            wcscmp(package, L"NetRuntime10") == 0)) stage = InstallStage::Prerequisite;
        PostStage(stage);
        return CBootstrapperApplicationBase::OnExecutePackageBegin(package, execute, operation,
            level, disableExternalUiHandler, cancel);
    }

    STDMETHODIMP OnApplyComplete(HRESULT status, BOOTSTRAPPER_APPLY_RESTART restart,
        BOOTSTRAPPER_APPLYCOMPLETE_ACTION, BOOTSTRAPPER_APPLYCOMPLETE_ACTION* result) override {
        // Let /norestart callers and interactive users choose when to reboot.
        *result = BOOTSTRAPPER_APPLYCOMPLETE_ACTION_NONE;
        const DWORD code = FAILED(status) ? ErrorCode(status) : restart == BOOTSTRAPPER_APPLY_RESTART_REQUIRED
            ? 3010 : restart == BOOTSTRAPPER_APPLY_RESTART_INITIATED ? 1641 : 0;
        Post(finished, code);
        return S_OK;
    }

private:
    HANDLE thread = nullptr, verification = nullptr;
    HWND window = nullptr, details = nullptr, start = nullptr, remove = nullptr, launchOption = nullptr, close = nullptr;
    HFONT font = nullptr;
    InstallerProgress progress;
    PrerequisiteFailure prereqFailure;
    std::atomic<HWND> target{nullptr};
    std::atomic<bool> stopping{false};
    std::atomic<bool> upgrading{false};
    bool interactive = false, automatic = false, resuming = false, launch = true;
    bool waiting = false, applying = false, installed = false;
    bool executing = false, finishing = false;
    fs::path outlook;
    BOOTSTRAPPER_ACTION action = BOOTSTRAPPER_ACTION_INSTALL;

    void LogPrerequisite(LPCWSTR package, LPCWSTR reason, HRESULT status) {
        const auto id = PrerequisiteFailure::Index(package);
        if (!id) return;
        const auto& pin = prerequisites[id - 1];
        const wstring message = wstring(L"OLS prerequisite: ") + pin.id + L"; file=" + pin.file +
            L"; reason=" + reason + L"; code=" + std::to_wstring(ErrorCode(status));
        m_pEngine->Log(BOOTSTRAPPER_LOG_LEVEL_STANDARD, message.c_str());
    }

    static DWORD WINAPI StartUi(void* data) { return static_cast<Installer*>(data)->Run(); }

    void Post(UINT message, WPARAM value = 0) const {
        if (auto recipient = target.load()) PostMessageW(recipient, message, value, 0);
    }

    void PostStage(InstallStage stage) const {
        if (interactive) Post(stageUpdate, static_cast<WPARAM>(stage));
    }

    static LRESULT CALLBACK Dispatch(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam) {
        if (message == WM_NCCREATE) {
            const auto create = reinterpret_cast<CREATESTRUCTW*>(lparam);
            SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(create->lpCreateParams));
        }
        const auto self = reinterpret_cast<Installer*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
        if (self) return self->Handle(hwnd, message, wparam, lparam);
        return DefWindowProcW(hwnd, message, wparam, lparam);
    }

    HWND Control(PCWSTR cls, PCWSTR text, DWORD style, int id = 0) {
        return CreateWindowExW(0, cls, text, WS_CHILD | style, 0, 0, 0, 0, window,
            reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)), GetModuleHandleW(nullptr), nullptr);
    }

    void Layout(UINT dpi, const RECT* anchor = nullptr) {
        if (!dpi) dpi = USER_DEFAULT_SCREEN_DPI;
        const auto scaled = [dpi](int value) { return InstallerPixels(value, dpi); };
        RECT outer{0, 0, scaled(644), scaled(250)};
        AdjustWindowRectExForDpi(&outer, WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU, FALSE, 0, dpi);
        SetWindowPos(window, nullptr, anchor ? anchor->left : 0, anchor ? anchor->top : 0,
            outer.right - outer.left, outer.bottom - outer.top,
            SWP_NOZORDER | SWP_NOACTIVATE | (anchor ? 0 : SWP_NOMOVE));

        NONCLIENTMETRICSW metrics{};
        metrics.cbSize = sizeof(metrics);
        HFONT replacement = SystemParametersInfoForDpi(SPI_GETNONCLIENTMETRICS, sizeof(metrics), &metrics, 0, dpi)
            ? CreateFontIndirectW(&metrics.lfMessageFont) : nullptr;
        const auto layoutFont = replacement ? replacement : reinterpret_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT));
        const auto place = [scaled, layoutFont](HWND control, int x, int y, int width, int height) {
            SendMessageW(control, WM_SETFONT, reinterpret_cast<WPARAM>(layoutFont), TRUE);
            MoveWindow(control, scaled(x), scaled(y), scaled(width), scaled(height), TRUE);
        };
        place(details, 20, 18, 604, 120);
        place(launchOption, 20, 206, 270, 31);
        place(start, 330, 206, 96, 31);
        place(remove, 435, 206, 96, 31);
        place(close, 540, 206, 84, 31);
        progress.Layout(dpi, layoutFont);
        if (font) DeleteObject(font);
        font = replacement;
    }

    DWORD Run() {
        INITCOMMONCONTROLSEX common = {sizeof(common), ICC_PROGRESS_CLASS};
        const bool progressAvailable = InitCommonControlsEx(&common) != FALSE;
        const HINSTANCE module = GetModuleHandleW(nullptr);
        WNDCLASSW cls = {};
        cls.hInstance = module;
        cls.lpfnWndProc = Dispatch;
        cls.hCursor = LoadCursorW(nullptr, IDC_ARROW);
        cls.hbrBackground = reinterpret_cast<HBRUSH>(COLOR_WINDOW + 1);
        cls.lpszClassName = L"OlsPilotInstaller";
        RegisterClassW(&cls);
        window = CreateWindowExW(0, cls.lpszClassName, title, WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU,
            CW_USEDEFAULT, CW_USEDEFAULT, 660, 255, nullptr, nullptr, module, this);
        if (!window) { m_pEngine->Quit(ErrorCode(HRESULT_FROM_WIN32(GetLastError()))); return 0; }
        target = window;
        details = Control(L"STATIC", L"安裝程式正在檢查 Outlook 與所需執行環境。", WS_VISIBLE | SS_NOPREFIX);
        if (interactive && !progress.Create(window, progressAvailable, details))
            m_pEngine->Log(BOOTSTRAPPER_LOG_LEVEL_STANDARD, L"OLS progress: common control could not be created; using status text.");
        launchOption = Control(L"BUTTON", L"完成後啟動傳統 Outlook", WS_TABSTOP | BS_AUTOCHECKBOX,
            launchBox);
        SendMessageW(launchOption, BM_SETCHECK, launch ? BST_CHECKED : BST_UNCHECKED, 0);
        start = Control(L"BUTTON", action == BOOTSTRAPPER_ACTION_UNINSTALL ? L"解除安裝" : L"開始安裝",
            WS_VISIBLE | WS_TABSTOP | BS_DEFPUSHBUTTON | WS_DISABLED,
            startButton);
        remove = Control(L"BUTTON", L"解除安裝", WS_TABSTOP | BS_PUSHBUTTON | WS_DISABLED,
            removeButton);
        close = Control(L"BUTTON", L"關閉", WS_VISIBLE | WS_TABSTOP | BS_PUSHBUTTON, closeButton);
        Layout(GetDpiForWindow(window));
        if (stopping) {
            DestroyWindow(window);
            if (font) DeleteObject(font);
            target = nullptr;
            return 0;
        }
        if (interactive) ShowWindow(window, SW_SHOW);
        m_pEngine->CloseSplashScreen();
        Detect();
        MSG message;
        while (GetMessageW(&message, nullptr, 0, 0) > 0) {
            if (!IsDialogMessageW(window, &message)) {
                TranslateMessage(&message);
                DispatchMessageW(&message);
            }
        }
        if (verification) {
            WaitForSingleObject(verification, INFINITE);
            CloseHandle(verification);
        }
        DestroyWindow(window);
        if (font) DeleteObject(font);
        target = nullptr;
        return 0;
    }

    void Detect() {
        upgrading.store(false);
        if (interactive) {
            progress.Preflight(InstallStage::Detecting, start, remove);
            RedrawWindow(window, nullptr, nullptr, RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW);
        }
        const auto present = DetectPrerequisites();
        if (FAILED(m_pEngine->SetVariableNumeric(L"OlsNetFxPresent", present.framework)) ||
            FAILED(m_pEngine->SetVariableNumeric(L"OlsVstoPresent", present.vsto)) ||
            FAILED(m_pEngine->SetVariableNumeric(L"OlsRuntimePresent", present.runtime))) {
            Complete(2008);
            return;
        }
        const auto status = m_pEngine->Detect(interactive ? window : nullptr);
        if (FAILED(status)) Complete(ErrorCode(status));
    }

    void Prepare() {
        SYSTEM_INFO info;
        GetNativeSystemInfo(&info);
        if (info.wProcessorArchitecture != PROCESSOR_ARCHITECTURE_AMD64) { Complete(2009); return; }

        LONGLONG present = 0;
        m_pEngine->GetVariableNumeric(L"WixBundleInstalled", &present);
        installed = present != 0;
        const bool removing = action == BOOTSTRAPPER_ACTION_UNINSTALL;
        const auto path = InstallPath();
        const auto manifest = path.empty() ? wstring{} : ManifestUri(path);
        const int conflict = RegistrationConflict(manifest, removing,
            !removing && (installed || action == BOOTSTRAPPER_ACTION_REPAIR) && CurrentUserOlsInstalled());
        if (manifest.empty() || conflict) { Complete(conflict ? conflict : 2008); return; }

        const auto processes = InspectProcesses();
        Prerequisites prerequisites = {};
        if (!removing) {
            if (PolicyBlocksAddin()) { Complete(2006); return; }
            const auto found = LocateOutlook(processes);
            if (found.error) { Complete(found.error); return; }
            outlook = found.path;
            prerequisites = DetectPrerequisites();
        }

        if (processes.running && !interactive) { Complete(2004); return; }
        wstring needs;
        if (!prerequisites.framework) needs += L".NET Framework 4.8　";
        if (!prerequisites.vsto) needs += L"VSTO Runtime　";
        if (!prerequisites.runtime) needs += L".NET 10 x64 Runtime";
        wstring content = removing ? L"解除安裝目前帳號的 OLS。\n個人索引及來源設定會保留。" :
            L"已找到 64 位元傳統 Outlook " + VersionField(outlook, L"FileVersion") +
            L"\n" + outlook.wstring() + L"\n只為我安裝　" + path.wstring() +
            L"\n待補元件　" + (needs.empty() ? L"執行環境已齊備" : needs);

        if (!removing && !needs.empty()) content += L"\n補裝執行環境可能需要管理員權限。";
        const bool upgrade = !removing && !installed && upgrading.load();
        if (upgrade) content += L"\n將原地升級已安裝的 Pilot，並保留個人設定與索引。";
        SetWindowTextW(start, removing ? L"解除安裝" : installed ? L"修復" : upgrade ? L"開始升級" : L"開始安裝");
        if (processes.running) {
            WaitForOutlook(content, automatic || resuming || waiting);
            return;
        }
        SetWindowTextW(details, content.c_str());
        KillTimer(window, 1);
        waiting = false;
        if (automatic || !interactive || resuming) { Begin(action); return; }
        progress.Preflight(InstallStage::Ready, start, remove);
        if (installed && !removing) ShowWindow(remove, SW_SHOW);
        if (!removing) ShowWindow(launchOption, SW_SHOW);
    }

    void WaitForOutlook(const wstring& summary, bool continueAutomatically) {
        const auto next = continueAutomatically ? L"關閉後會自動接續。" : L"關閉後，下方按鈕就能使用。";
        SetWindowTextW(details, (summary + L"\n請先儲存草稿，並正常關閉 Outlook。" + next).c_str());
        progress.Preflight(InstallStage::WaitingForOutlook, start, remove);
        SetTimer(window, 1, 1500, nullptr);
    }

    void Begin(BOOTSTRAPPER_ACTION requested) {
        if (applying) return;
        action = requested;
        const auto processes = InspectProcesses();
        if (processes.running) {
            if (!interactive) { Complete(2004); return; }
            waiting = true;
            WaitForOutlook(L"作業已準備就緒。", true);
            return;
        }
        if (processes.worker || !IndexFilesIdle(KnownFolder(FOLDERID_LocalAppData),
            action == BOOTSTRAPPER_ACTION_UNINSTALL)) { Complete(2012); return; }
        if (action == BOOTSTRAPPER_ACTION_UNINSTALL &&
            !CanRemoveWithoutPendingViewRecovery(KnownFolder(FOLDERID_LocalAppData))) { Complete(2011); return; }
        applying = true;
        launch = launch && SendMessageW(launchOption, BM_GETCHECK, 0, 0) == BST_CHECKED;
        EnableWindow(start, FALSE);
        EnableWindow(remove, FALSE);
        EnableWindow(launchOption, FALSE);
        EnableWindow(GetDlgItem(window, closeButton), FALSE);
        if (interactive) {
            SetWindowTextW(details, L"安裝程式處理中，請保持此視窗開啟。");
            progress.Stage(InstallStage::Planning);
            RedrawWindow(window, nullptr, nullptr, RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW);
            m_pEngine->Log(BOOTSTRAPPER_LOG_LEVEL_STANDARD, L"OLS progress: planning view displayed.");
        }
        const auto status = m_pEngine->Plan(action);
        if (FAILED(status)) Complete(ErrorCode(status));
    }

    void FinishApply(DWORD code) {
        finishing = true;
        if (code) { Complete(code); return; }
        if (interactive) {
            progress.Stage(InstallStage::Verifying);
            m_pEngine->Log(BOOTSTRAPPER_LOG_LEVEL_STANDARD, L"OLS progress: verifying installed files and registration.");
        }
        verification = CreateThread(nullptr, 0, CheckInstallation, this, 0, nullptr);
        if (!verification) Complete(2008);
    }

    static DWORD WINAPI CheckInstallation(void* data) {
        DWORD code = 2008;
        auto installer = static_cast<Installer*>(data);
        try {
            const auto path = InstallPath();
            InstallationVerification result;
            if (installer->action == BOOTSTRAPPER_ACTION_UNINSTALL) {
                if (!VerifyRemoved(path)) result = {InstallationCheck::Removal, ERROR_INVALID_DATA};
            } else result = VerifyInstalledDetailed(path);
            // Fixed reason codes and Win32 status only; no paths, manifest
            // contents, certificate keys or mailbox data enter this record.
            const wstring message = wstring(L"OLS verification: reason=") + InstallationCheckName(result.check) +
                L"; win32=" + std::to_wstring(result.error);
            installer->m_pEngine->Log(BOOTSTRAPPER_LOG_LEVEL_STANDARD, message.c_str());
            if (result.Passed()) code = 0;
        } catch (...) {
            installer->m_pEngine->Log(BOOTSTRAPPER_LOG_LEVEL_STANDARD, L"OLS verification: reason=exception");
        }
        static_cast<Installer*>(data)->Post(verified, code);
        return 0;
    }

    void ShowStage(InstallStage stage) {
        if (!applying || finishing) return;
        // Burn can cache the next package while executing the current one.
        if (stage == InstallStage::Planning || stage == InstallStage::Elevation ||
            stage == InstallStage::Extracting || stage == InstallStage::DownloadingPrerequisite ||
            stage == InstallStage::CheckingPackages) {
            if (executing) return;
        } else {
            executing = true;
        }
        progress.Stage(stage);
    }

    void Complete(DWORD code) {
        finishing = true;
        if (interactive) {
            if (applying || code) {
                progress.Stage(!code ? InstallStage::Complete : code == 3010 || code == 1641
                    ? InstallStage::Restart : InstallStage::Failed);
                RedrawWindow(window, nullptr, nullptr, RDW_INVALIDATE | RDW_ALLCHILDREN | RDW_UPDATENOW);
            }
            if (!code && action == BOOTSTRAPPER_ACTION_UNINSTALL &&
                MessageBoxW(window, L"OLS 已解除安裝。是否另行移除本機 OLS 資料？選「否」可供之後重裝使用。",
                    title, MB_YESNO | MB_DEFBUTTON2 | MB_ICONQUESTION) == IDYES &&
                MessageBoxW(window, L"這會清除本帳號的索引、來源設定、單封核准、診斷及本機快照。確定移除？",
                    title, MB_YESNO | MB_DEFBUTTON2 | MB_ICONWARNING) == IDYES)
            {
                bool removed = false;
                try { removed = RemoveOwnedData(KnownFolder(FOLDERID_LocalAppData)); } catch (...) {}
                MessageBoxW(window, removed ? L"本帳號的 OLS 資料已移除。" :
                    L"部分資料無法確認或清除。請保留剩餘資料，查明原因後再處理。",
                    title, MB_OK | (removed ? MB_ICONINFORMATION : MB_ICONWARNING));
                m_pEngine->Quit(removed ? 0 : 2013);
                PostQuitMessage(0);
                return;
            }
            const unsigned failure = prereqFailure.Snapshot();
            const auto package = code && code != ERROR_INSTALL_USEREXIT
                ? PrerequisiteFailure::Package(failure) : nullptr;
            if (package) {
                const bool integrity = PrerequisiteFailure::Error(failure) == PrerequisiteError::Integrity;
                const wstring message = wstring(integrity ? L"先決元件的內容驗證失敗。" :
                    L"找不到先決元件，或無法連到 Microsoft 下載站。") +
                    L"\n\n檔案 " + package->file +
                    L"\n請將官方原檔放在本安裝程式同一資料夾，再重新雙擊。"
                    L"\n\n是否開啟 Microsoft 官方下載？";
                if (MessageBoxW(window, message.c_str(), title,
                    MB_YESNO | MB_DEFBUTTON2 | MB_ICONERROR) == IDYES) {
                    ShellExecuteW(window, L"open", package->url, nullptr, nullptr, SW_SHOWNORMAL);
                }
                m_pEngine->Quit(code);
                PostQuitMessage(0);
                return;
            }
            const wstring message = code ? Explain(code) : action == BOOTSTRAPPER_ACTION_UNINSTALL
                ? wstring(L"OLS 已解除安裝。個人索引及設定已保留。")
                : action == BOOTSTRAPPER_ACTION_REPAIR
                ? wstring(L"OLS 檔案與本機登錄已修復。請重新開啟 Outlook。") + RepairResiliencyAdvice()
                : L"OLS 已安裝，檔案與 Outlook 登錄驗證通過。";
            MessageBoxW(window, message.c_str(), title,
                MB_OK | (code && code != 3010 && code != 1641 ? MB_ICONERROR : MB_ICONINFORMATION));
        }
        if (!code && action != BOOTSTRAPPER_ACTION_UNINSTALL && launch && MayLaunchOutlook() &&
            !InspectProcesses().running) {
            const auto fresh = LocateOutlook(InspectProcesses());
            if (!fresh.error && fresh.path == outlook) ShellExecuteW(window, L"open", outlook.c_str(), nullptr, nullptr, SW_SHOWNORMAL);
        }
        m_pEngine->Quit(code);
        PostQuitMessage(0);
    }

    LRESULT Handle(HWND hwnd, UINT message, WPARAM wparam, LPARAM lparam) {
        switch (message) {
        case discovered:
            if (FAILED(static_cast<HRESULT>(wparam))) Complete(ErrorCode(static_cast<HRESULT>(wparam)));
            else Prepare();
            return 0;
        case planned: {
            const auto status = ApplyInstallerPlan(static_cast<HRESULT>(wparam), window,
                [this](HWND parent) { return m_pEngine->Apply(parent); });
            if (FAILED(status)) Complete(ErrorCode(status));
            return 0;
        }
        case finished: FinishApply(static_cast<DWORD>(wparam)); return 0;
        case verified: Complete(static_cast<DWORD>(wparam)); return 0;
        case progressUpdate: if (applying && !finishing) progress.Overall(static_cast<DWORD>(wparam)); return 0;
        case stageUpdate: ShowStage(static_cast<InstallStage>(wparam)); return 0;
        case quitUi: PostQuitMessage(0); return 0;
        case WM_DPICHANGED:
            if (window && details) Layout(HIWORD(wparam), reinterpret_cast<const RECT*>(lparam));
            return 0;
        case WM_TIMER:
            if (!InspectProcesses().running) {
                KillTimer(hwnd, 1);
                // Detect again so Burn uses the post-wait prerequisite state.
                if (waiting) automatic = true;
                Detect();
            }
            return 0;
        case WM_COMMAND:
            switch (LOWORD(wparam)) {
            case startButton: Begin(action == BOOTSTRAPPER_ACTION_UNINSTALL ? action :
                installed || action == BOOTSTRAPPER_ACTION_REPAIR ? BOOTSTRAPPER_ACTION_REPAIR : BOOTSTRAPPER_ACTION_INSTALL); return 0;
            case removeButton: Begin(BOOTSTRAPPER_ACTION_UNINSTALL); return 0;
            case closeButton: if (!applying) Complete(ERROR_INSTALL_USEREXIT); return 0;
            }
            break;
        case WM_CLOSE: if (!applying) Complete(ERROR_INSTALL_USEREXIT); return 0;
        }
        return DefWindowProcW(hwnd, message, wparam, lparam);
    }
};
}

int WINAPI wWinMain(HINSTANCE, HINSTANCE, PWSTR, int) {
    SetProcessDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);
    auto app = new Installer();
    const auto status = BootstrapperApplicationRun(app);
    app->Release();
    return FAILED(status) ? static_cast<int>(ErrorCode(status)) : 0;
}
