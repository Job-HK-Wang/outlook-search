#pragma once
#include <windows.h>
#include <commctrl.h>
#include <string>

// Marquee progress is implemented by the version 6 common-controls class.
#pragma comment(linker, "/manifestdependency:\"type='win32' name='Microsoft.Windows.Common-Controls' version='6.0.0.0' processorArchitecture='*' publicKeyToken='6595b64144ccf1df' language='*'\"")

namespace ols {
enum class InstallStage : UINT {
    Detecting, WaitingForOutlook, Ready, Planning, Elevation, Extracting, DownloadingPrerequisite, CheckingPackages, Prerequisite,
    Installing, Repairing, Removing, RollingBack, Verifying, Complete, Restart, Failed
};

inline const wchar_t* InstallStageText(InstallStage stage) {
    switch (stage) {
    case InstallStage::Detecting: return L"正在檢查安裝條件…";
    case InstallStage::WaitingForOutlook: return L"等待 Outlook 關閉 · 安裝尚未開始";
    case InstallStage::Ready: return L"環境檢查完成 · 可按下方按鈕繼續";
    case InstallStage::Planning: return L"正在準備安裝作業…";
    case InstallStage::Elevation: return L"正在等待管理員確認…";
    case InstallStage::Extracting: return L"正在解包安裝檔…";
    case InstallStage::DownloadingPrerequisite: return L"正在從 Microsoft 下載所需執行環境…";
    case InstallStage::CheckingPackages: return L"正在核對安裝檔…";
    case InstallStage::Prerequisite: return L"正在安裝所需的 Microsoft 執行環境…";
    case InstallStage::Installing: return L"正在安裝 OLS…";
    case InstallStage::Repairing: return L"正在修復 OLS…";
    case InstallStage::Removing: return L"正在解除安裝 OLS…";
    case InstallStage::RollingBack: return L"正在復原安裝變更…";
    case InstallStage::Verifying: return L"正在核對 OLS 檔案與 Outlook 登錄…";
    case InstallStage::Complete: return L"作業完成";
    case InstallStage::Restart: return L"等待重新啟動 Windows";
    case InstallStage::Failed: return L"作業未完成";
    }
    return L"正在處理 OLS…";
}

inline int InstallerPixels(int value, UINT dpi) { return MulDiv(value, dpi, USER_DEFAULT_SCREEN_DPI); }

class InstallerProgress {
public:
    static constexpr int LabelId = 104;
    static constexpr int MeterId = 105;

    bool Create(HWND parent, bool commonControlsAvailable, HWND fallbackLabel = nullptr) {
        fallback_ = fallbackLabel;
        label_ = CreateWindowExW(0, L"STATIC", L"", WS_CHILD | SS_NOPREFIX,
            0, 0, 0, 0, parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(LabelId)),
            GetModuleHandleW(nullptr), nullptr);
        if (commonControlsAvailable) {
            meter_ = CreateWindowExW(0, PROGRESS_CLASSW, L"", WS_CHILD,
                0, 0, 0, 0, parent, reinterpret_cast<HMENU>(static_cast<INT_PTR>(MeterId)),
                GetModuleHandleW(nullptr), nullptr);
            if (meter_) SendMessageW(meter_, PBM_SETRANGE32, 0, 100);
        }
        return label_ && meter_;
    }

    void Layout(UINT dpi, HFONT font) const {
        if (label_) {
            SendMessageW(label_, WM_SETFONT, reinterpret_cast<WPARAM>(font), TRUE);
            MoveWindow(label_, InstallerPixels(20, dpi), InstallerPixels(142, dpi),
                InstallerPixels(604, dpi), InstallerPixels(23, dpi), TRUE);
        }
        if (meter_) MoveWindow(meter_, InstallerPixels(20, dpi), InstallerPixels(167, dpi),
            InstallerPixels(604, dpi), InstallerPixels(19, dpi), TRUE);
    }

    void Stage(InstallStage stage) {
        if (active_ && stage_ == stage) return;
        stage_ = stage;
        active_ = true;
        Render();
    }

    void Preflight(InstallStage stage, HWND start, HWND remove = nullptr) {
        const bool ready = stage == InstallStage::Ready;
        ShowWindow(start, SW_SHOWNA);
        EnableWindow(start, ready);
        if (remove) EnableWindow(remove, ready);
        Stage(stage);
    }

    void Overall(DWORD percent) {
        if (!active_ || BeforePlan() || IsFinalStage()) return;
        int value = static_cast<int>(percent < 99 ? percent : 99);
        if (value > overall_) {
            overall_ = value;
            Render();
        }
    }

private:
    HWND label_ = nullptr, meter_ = nullptr, fallback_ = nullptr;
    InstallStage stage_ = InstallStage::Planning;
    int overall_ = 0;
    bool active_ = false, marquee_ = false;

    bool IsFinalStage() const {
        return stage_ == InstallStage::Complete || stage_ == InstallStage::Restart || stage_ == InstallStage::Failed;
    }

    bool BeforePlan() const {
        return stage_ == InstallStage::Detecting || stage_ == InstallStage::WaitingForOutlook || stage_ == InstallStage::Ready;
    }

    void Render() {
        const bool visiblePercent = stage_ == InstallStage::Complete ||
            (overall_ > 0 && !BeforePlan() && !IsFinalStage() && stage_ != InstallStage::Planning &&
                stage_ != InstallStage::Elevation && stage_ != InstallStage::Verifying &&
                stage_ != InstallStage::RollingBack);
        const int percent = stage_ == InstallStage::Complete ? 100 : overall_;
        std::wstring message = InstallStageText(stage_);
        if (visiblePercent) message += L"　" + std::to_wstring(percent) + L"%";
        if (const auto label = label_ ? label_ : fallback_) {
            SetWindowTextW(label, message.c_str());
            ShowWindow(label, SW_SHOWNA);
        }
        if (!meter_) return;
        const bool animate = !visiblePercent && !IsFinalStage() && stage_ != InstallStage::Ready;
        if (animate != marquee_) {
            if (marquee_) SendMessageW(meter_, PBM_SETMARQUEE, FALSE, 0);
            LONG_PTR style = GetWindowLongPtrW(meter_, GWL_STYLE);
            SetWindowLongPtrW(meter_, GWL_STYLE, animate ? style | PBS_MARQUEE : style & ~PBS_MARQUEE);
            SetWindowPos(meter_, nullptr, 0, 0, 0, 0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED);
            if (animate) SendMessageW(meter_, PBM_SETMARQUEE, TRUE, 35);
            marquee_ = animate;
        }
        if (visiblePercent) SendMessageW(meter_, PBM_SETPOS, percent, 0);
        ShowWindow(meter_, animate || visiblePercent ? SW_SHOWNA : SW_HIDE);
    }
};
}
