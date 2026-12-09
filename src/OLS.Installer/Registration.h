#pragma once
#include "Environment.h"
#include "InstallationVerification.h"
#include "PayloadHashes.h"
#include <wincrypt.h>

namespace ols {
inline bool KnownDevelopmentRegistration(const wstring& manifest) {
    if (manifest.size() <= wcslen(suffix) ||
        manifest.substr(manifest.size() - wcslen(suffix)) != suffix) return false;
    const wstring url = manifest.substr(0, manifest.size() - wcslen(suffix));
    wchar_t buffer[32768];
    DWORD capacity = ARRAYSIZE(buffer);
    if (FAILED(PathCreateFromUrlW(url.c_str(), buffer, &capacity, 0))) return false;
    const fs::path path(buffer);
    constexpr auto tail = LR"(\src\OLS.AddIn\bin\Release\OLS.AddIn.vsto)";
    const auto filename = path.wstring();
    const auto folder = path.parent_path();
    const auto build = folder.parent_path().parent_path();
    const auto directory = folder.filename().wstring();
    const bool versioned = path.filename() == L"OLS.AddIn.vsto" &&
        build.filename() == L"local-probe" && build.parent_path().filename() == L".build" &&
        directory.size() == 39 && directory.compare(0, 7, L"signed-") == 0 &&
        directory.find_first_not_of(L"0123456789abcdef", 7) == wstring::npos;
    const bool legacy = filename.size() > wcslen(tail) &&
        _wcsicmp(filename.c_str() + filename.size() - wcslen(tail), tail) == 0;
    return (versioned || legacy) &&
        Sha256(path) == AcceptedDevelopmentManifest &&
        Sha256(folder / L"OLS.AddIn.dll") == AcceptedDevelopmentAddIn;
}

inline bool JournalProvesNoPendingViews(std::string envelope) {
    envelope.erase(std::remove_if(envelope.begin(), envelope.end(), [](char c) {
        return c == ' ' || c == '\t' || c == '\r' || c == '\n';
    }), envelope.end());
    constexpr char opening[] = "{\"Ciphertext\":\"";
    constexpr char closing[] = "\",\"Version\":1}";
    constexpr size_t first = sizeof(opening) - 1, last = sizeof(closing) - 1;
    if (envelope.size() <= first + last || envelope.compare(0, first, opening) != 0 ||
        envelope.compare(envelope.size() - last, last, closing) != 0) return false;
    auto base64 = envelope.substr(first, envelope.size() - first - last);
    for (size_t pos = 0; (pos = base64.find("\\/", pos)) != std::string::npos; ++pos)
        base64.erase(pos, 1);
    if (base64.find_first_not_of("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/=") !=
        std::string::npos) return false;
    const auto length = static_cast<DWORD>(base64.size());
    DWORD size = 0;
    if (!CryptStringToBinaryA(base64.c_str(), length, CRYPT_STRING_BASE64 | CRYPT_STRING_STRICT,
        nullptr, &size, nullptr, nullptr) || !size) return false;
    std::vector<BYTE> ciphertext(size);
    if (!CryptStringToBinaryA(base64.c_str(), length, CRYPT_STRING_BASE64 | CRYPT_STRING_STRICT,
        ciphertext.data(), &size, nullptr, nullptr)) return false;
    DATA_BLOB input{size, ciphertext.data()}, plain{};
    if (!CryptUnprotectData(&input, nullptr, nullptr, nullptr, nullptr, CRYPTPROTECT_UI_FORBIDDEN, &plain))
        return false;
    const bool clear = plain.cbData == 2 && plain.pbData[0] == '[' && plain.pbData[1] == ']';
    SecureZeroMemory(plain.pbData, plain.cbData);
    LocalFree(plain.pbData);
    return clear;
}

inline bool CanRemoveWithoutPendingViewRecovery(const fs::path& local) {
    if (local.empty()) return false;
    const auto path = local / L"OutlookLocalSearch" / L"active-view-filters.json";
    const DWORD attributes = GetFileAttributesW(path.c_str());
    if (attributes == INVALID_FILE_ATTRIBUTES) {
        const auto error = GetLastError();
        return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
    }
    if (attributes & (FILE_ATTRIBUTE_REPARSE_POINT | FILE_ATTRIBUTE_DIRECTORY)) return false;
    std::ifstream file(path, std::ios::binary | std::ios::ate);
    const auto size = file.tellg();
    if (size <= 0 || size > 4 * 1024 * 1024) return false;
    std::string envelope(static_cast<size_t>(size), '\0');
    file.seekg(0);
    if (!file.read(envelope.data(), static_cast<std::streamsize>(size))) return false;
    return JournalProvesNoPendingViews(std::move(envelope));
}

inline bool IndexFilesIdle(const fs::path& local, bool requireCleanWal = true) {
    if (local.empty()) return false;
    const auto profiles = local / L"OutlookLocalSearch" / L"Profiles";
    const DWORD attributes = GetFileAttributesW(profiles.c_str());
    if (attributes == INVALID_FILE_ATTRIBUTES) {
        const auto error = GetLastError();
        return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
    }
    if (!(attributes & FILE_ATTRIBUTE_DIRECTORY) || (attributes & FILE_ATTRIBUTE_REPARSE_POINT)) return false;
    for (const auto& profile : fs::directory_iterator(profiles)) {
        const DWORD flags = GetFileAttributesW(profile.path().c_str());
        if (flags == INVALID_FILE_ATTRIBUTES || (flags & FILE_ATTRIBUTE_REPARSE_POINT)) return false;
        if (!(flags & FILE_ATTRIBUTE_DIRECTORY)) continue;
        for (const auto name : {L"writer-session.lock", L"open_gate.lock", L"index.db-wal"}) {
            // Repair and upgrade preserve the WAL for SQLCipher recovery. They
            // must not require the broken application to checkpoint first.
            if (!requireCleanWal && wcscmp(name, L"index.db-wal") == 0) continue;
            const auto file = profile.path() / name;
            const DWORD fileFlags = GetFileAttributesW(file.c_str());
            if (fileFlags != INVALID_FILE_ATTRIBUTES && (fileFlags & (FILE_ATTRIBUTE_REPARSE_POINT | FILE_ATTRIBUTE_DIRECTORY)))
                return false;
            HANDLE handle = CreateFileW(file.c_str(), GENERIC_READ, 0, nullptr, OPEN_EXISTING,
                FILE_FLAG_OPEN_REPARSE_POINT, nullptr);
            if (handle == INVALID_HANDLE_VALUE) {
                const auto error = GetLastError();
                if (error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND) continue;
                return false;
            }
            LARGE_INTEGER length = {};
            const bool valid = wcscmp(name, L"index.db-wal") != 0 || (GetFileSizeEx(handle, &length) && length.QuadPart == 0);
            CloseHandle(handle);
            if (!valid) return false;
        }
    }
    return true;
}

inline bool VerifyRemoved(const fs::path& path) {
    if (path.empty() || HasKey(HKEY_CURRENT_USER, addinKey) ||
        ReadString(HKEY_CURRENT_USER, versionKey, L"InstallerFamily") == upgradeCode) return false;
    for (const auto& entry : PayloadHashes) {
        const auto file = path / entry.file;
        if (GetFileAttributesW(file.c_str()) != INVALID_FILE_ATTRIBUTES) return false;
        const auto error = GetLastError();
        if (error != ERROR_FILE_NOT_FOUND && error != ERROR_PATH_NOT_FOUND) return false;
    }
    return true;
}

enum class DataArea { Root, Profiles, Profile, Recovery, Snapshot, Runtime, Diagnostics, Measurements };

inline bool HexId(const wstring& text) {
    return text.size() == 32 && text.find_first_not_of(L"0123456789abcdefABCDEF") == wstring::npos;
}

inline bool NumberedReceipt(const wstring& file, const wstring& prefix) {
    constexpr size_t suffixLength = 5; // .json
    if (file.size() <= prefix.size() + suffixLength || file.compare(0, prefix.size(), prefix) != 0 ||
        file.compare(file.size() - suffixLength, suffixLength, L".json") != 0) return false;
    const auto id = file.substr(prefix.size(), file.size() - prefix.size() - suffixLength);
    return prefix == L"session-exit-" ? id.find_first_not_of(L"0123456789") == wstring::npos : HexId(id);
}

inline bool StartupArtifact(const wstring& name) {
    constexpr size_t baseLength = 45; // startup-<32 hex>.json
    if (name.size() < baseLength || !NumberedReceipt(name.substr(0, baseLength), L"startup-")) return false;
    const auto tail = name.substr(baseLength);
    if (tail.empty() || tail == L".lock" || tail == L".corrupt") return true;
    if (tail.size() == 37 && tail.front() == L'.' && tail.substr(33) == L".tmp")
        return HexId(tail.substr(1, 32));
    if (tail.size() != 65 || tail.compare(0, 9, L".corrupt-") != 0 || tail[32] != L'-' ||
        !HexId(tail.substr(33))) return false;
    auto stamp = tail.substr(9, 23);
    if (stamp[8] != L'T' || stamp[22] != L'Z') return false;
    stamp.erase(22, 1);
    stamp.erase(8, 1);
    return stamp.find_first_not_of(L"0123456789") == wstring::npos;
}

inline bool OwnedDataFile(DataArea area, const wstring& name) {
    switch (area) {
    case DataArea::Root:
        return name == L"active-view-filters.json" || name == L"label-policy.json";
    case DataArea::Profile:
        return name == L"index.db" || name == L"index.db-wal" || name == L"index.db-shm" ||
            name == L"key.dpapi" || name == L"sources.json" || name == L"pending-store-clears.json" ||
            name == L"search-folder-scope.json" || name == L"floating-search-position.txt" ||
            name == L"open_gate.lock" || name == L"writer-session.lock" || name == L"clean_shutdown.state" ||
            name == L"worker-shutdown.json" || name == L"worker-shutdown.json.tmp" || name == L"shutdown-timeout.txt";
    case DataArea::Snapshot:
        return name == L"index.db" || name == L"key.dpapi" || name == L"sources.json" || name == L"snapshot.json";
    case DataArea::Runtime:
        return StartupArtifact(name) || NumberedReceipt(name, L"") || name == L"next-session.txt";
    case DataArea::Diagnostics:
        return NumberedReceipt(name, L"denied-") || NumberedReceipt(name, L"session-exit-") ||
            name == L"sync-errors.jsonl" || name == L"sync-errors.previous.jsonl" ||
            name == L"sync-slice-timing.jsonl" || name == L"navigation-timing.jsonl" ||
            name == L"navigation-failures.jsonl" || name == L"view-filter-timing.jsonl" ||
            name == L"sync-cadence-timing.jsonl" || name == L"header-probe-timing.jsonl" ||
            name == L"sync-folder-recheck.jsonl" || name == L"focus-trace.jsonl" ||
            name == L"sync-folder-recheck.enabled" || name == L"sync-cadence-timing.enabled" ||
            name == L"cold-preview-select.enabled" || name == L"focus-trace.enabled" ||
            name == L"sync-slice-timing.enabled" || name == L"view-filter-batch-verify.enabled" ||
            name == L"navigation-timing.enabled" ||
            name == L"idle-memory-trial.txt" || name == L"idle-reader-cache-trial.txt";
    case DataArea::Measurements:
        return NumberedReceipt(name, L"") || name == L"active.txt";
    default:
        return false;
    }
}

inline bool CollectOwnedData(const fs::path& folder, DataArea area, std::vector<fs::path>& entries) {
    const DWORD flags = GetFileAttributesW(folder.c_str());
    if (flags == INVALID_FILE_ATTRIBUTES || !(flags & FILE_ATTRIBUTE_DIRECTORY) ||
        (flags & FILE_ATTRIBUTE_REPARSE_POINT)) return false;
    for (const auto& child : fs::directory_iterator(folder)) {
        const DWORD attributes = GetFileAttributesW(child.path().c_str());
        if (attributes == INVALID_FILE_ATTRIBUTES || (attributes & FILE_ATTRIBUTE_REPARSE_POINT)) return false;
        const auto name = child.path().filename().wstring();
        if (!(attributes & FILE_ATTRIBUTE_DIRECTORY)) {
            if (!OwnedDataFile(area, name)) return false;
            entries.push_back(child.path());
            continue;
        }

        DataArea next;
        if (area == DataArea::Root && name == L"Profiles") next = DataArea::Profiles;
        else if (area == DataArea::Root && name == L"Runtime") next = DataArea::Runtime;
        else if (area == DataArea::Root && name == L"Diagnostics") next = DataArea::Diagnostics;
        else if (area == DataArea::Root && name == L"PaneMeasurements") next = DataArea::Measurements;
        else if (area == DataArea::Profiles && HexId(name)) next = DataArea::Profile;
        else if (area == DataArea::Profile && name == L"UpgradeRecovery") next = DataArea::Recovery;
        else if (area == DataArea::Recovery && name.compare(0, 3, L"v1-") == 0 &&
            (HexId(name.substr(3)) || (name.size() == 39 && name.substr(35) == L".tmp" && HexId(name.substr(3, 32)))))
            next = DataArea::Snapshot;
        else return false;
        if (!CollectOwnedData(child.path(), next, entries)) return false;
    }
    entries.push_back(folder);
    return true;
}

inline bool OwnedLocksIdle(const std::vector<fs::path>& entries) {
    for (const auto& entry : entries) {
        if (entry.extension() != L".lock") continue;
        HANDLE handle = CreateFileW(entry.c_str(), GENERIC_READ | GENERIC_WRITE, 0, nullptr,
            OPEN_EXISTING, FILE_FLAG_OPEN_REPARSE_POINT, nullptr);
        if (handle == INVALID_HANDLE_VALUE) return false;
        CloseHandle(handle);
    }
    return true;
}

inline bool RemoveOwnedData(const fs::path& local) {
    const auto processes = InspectProcesses();
    if (local.empty() || processes.running || processes.worker || !VerifyRemoved(InstallPath()) ||
        !CanRemoveWithoutPendingViewRecovery(local) || !IndexFilesIdle(local)) return false;
    const auto root = local / L"OutlookLocalSearch";
    if (GetFileAttributesW(root.c_str()) == INVALID_FILE_ATTRIBUTES) {
        const auto error = GetLastError();
        return error == ERROR_FILE_NOT_FOUND || error == ERROR_PATH_NOT_FOUND;
    }
    std::vector<fs::path> entries;
    if (!CollectOwnedData(root, DataArea::Root, entries) || !OwnedLocksIdle(entries)) return false;
    for (const auto& path : entries) {
        for (auto parent = path; parent != local; parent = parent.parent_path()) {
            const DWORD flags = GetFileAttributesW(parent.c_str());
            if (flags == INVALID_FILE_ATTRIBUTES || (flags & FILE_ATTRIBUTE_REPARSE_POINT)) return false;
        }
        std::error_code error;
        if (!fs::remove(path, error) || error) return false;
    }
    return true;
}

inline bool CanRepairRegistration(bool installedForCurrentUser, const wstring& family) {
    return installedForCurrentUser && (family.empty() || _wcsicmp(family.c_str(), upgradeCode) == 0);
}

inline bool CurrentUserOlsInstalled() {
    wchar_t product[39];
    for (DWORD i = 0; i < 1024; ++i) {
        const auto result = MsiEnumRelatedProductsW(upgradeCode, 0, i, product);
        if (result == ERROR_NO_MORE_ITEMS) return false;
        if (result != ERROR_SUCCESS) return false;
        for (const auto context : {MSIINSTALLCONTEXT_USERUNMANAGED, MSIINSTALLCONTEXT_USERMANAGED}) {
            wchar_t state[16];
            DWORD size = ARRAYSIZE(state);
            if (MsiGetProductInfoExW(product, nullptr, context, INSTALLPROPERTY_PRODUCTSTATE, state, &size) == ERROR_SUCCESS &&
                wcscmp(state, L"5") == 0) return true;
        }
    }
    return false;
}

inline int RegistrationConflict(const wstring& expected, bool removing, bool repairingOwnedProduct = false) {
    if (!removing && HasKey(HKEY_LOCAL_MACHINE, addinKey)) return 2005;
    if (!HasKey(HKEY_CURRENT_USER, addinKey)) return 0;
    const auto manifest = ReadString(HKEY_CURRENT_USER, addinKey, L"Manifest");
    DWORD familyBytes = 0;
    const auto familyStatus = RegGetValueW(HKEY_CURRENT_USER, versionKey, L"InstallerFamily",
        RRF_RT_REG_SZ | RRF_SUBKEY_WOW6464KEY, nullptr, nullptr, &familyBytes);
    if (familyStatus != ERROR_SUCCESS && familyStatus != ERROR_FILE_NOT_FOUND &&
        familyStatus != ERROR_PATH_NOT_FOUND) return 2007;
    const auto family = ReadString(HKEY_CURRENT_USER, versionKey, L"InstallerFamily");
    // An existing per-user MSI product is independent ownership evidence even
    // when its registry key path or family marker needs repair. Never override
    // an explicit foreign family or an HKLM add-in registration.
    if (!removing && CanRepairRegistration(repairingOwnedProduct, family)) return 0;
    if (manifest == expected) {
        constexpr auto marker = L"InstallerFamily";
        if (ReadString(HKEY_CURRENT_USER, versionKey, marker) == upgradeCode || removing) return 0;
    }
    if (!removing && KnownDevelopmentRegistration(manifest)) return 0;
    return 2007;
}

struct ResiliencyEvidence { bool ols = false, unknown = false; };

inline bool ResiliencyValueMentionsOls(const wchar_t* name, const std::vector<BYTE>& value) {
    constexpr wchar_t wide[] = L"OLS.AddIn";
    constexpr char narrow[] = "OLS.AddIn";
    const auto first = reinterpret_cast<const BYTE*>(wide);
    const auto last = first + sizeof(wide) - sizeof(wchar_t);
    const auto same = [](BYTE a, BYTE b) {
        const auto lower = [](BYTE c) { return c >= 'A' && c <= 'Z' ? static_cast<BYTE>(c + ('a' - 'A')) : c; };
        return lower(a) == lower(b);
    };
    return _wcsicmp(name, wide) == 0 ||
        std::search(value.begin(), value.end(), first, last, same) != value.end() ||
        std::search(value.begin(), value.end(), narrow, narrow + sizeof(narrow) - 1, same) != value.end();
}

inline ResiliencyEvidence InspectResiliencyKey(HKEY hive, const wstring& key) {
    ResiliencyEvidence evidence;
    HKEY opened = nullptr;
    const auto result = RegOpenKeyExW(hive, key.c_str(), 0, KEY_QUERY_VALUE | KEY_WOW64_64KEY, &opened);
    if (result == ERROR_FILE_NOT_FOUND || result == ERROR_PATH_NOT_FOUND) return evidence;
    if (result != ERROR_SUCCESS) { evidence.unknown = true; return evidence; }
    for (DWORD i = 0; i < 256; ++i) {
        wchar_t name[512];
        DWORD nameSize = ARRAYSIZE(name), bytes = 65536, type = 0;
        std::vector<BYTE> value(bytes);
        const auto status = RegEnumValueW(opened, i, name, &nameSize, nullptr, &type, value.data(), &bytes);
        if (status == ERROR_NO_MORE_ITEMS) { RegCloseKey(opened); return evidence; }
        if (status != ERROR_SUCCESS) { evidence.unknown = true; continue; }
        value.resize(bytes);
        const bool match = ResiliencyValueMentionsOls(name, value);
        evidence.ols |= match;
        evidence.unknown |= !match;
    }
    evidence.unknown = true;
    RegCloseKey(opened);
    return evidence;
}

inline wstring RepairResiliencyAdvice() {
    ResiliencyEvidence disabled, crashing;
    for (const auto version : {L"16.0", L"15.0"}) {
        const wstring base = wstring(L"Software\\Microsoft\\Office\\") + version + L"\\Outlook\\Resiliency\\";
        const auto d = InspectResiliencyKey(HKEY_CURRENT_USER, base + L"DisabledItems");
        const auto c = InspectResiliencyKey(HKEY_CURRENT_USER, base + L"CrashingAddinList");
        disabled.ols |= d.ols; disabled.unknown |= d.unknown;
        crashing.ols |= c.ols; crashing.unknown |= c.unknown;
    }
    wstring advice;
    if (disabled.ols || crashing.ols) advice = L"\n偵測到可能對應 OLS 的停用或當機記錄。";
    else if (disabled.unknown || crashing.unknown) advice = L"\n部分停用或當機記錄無法確認是否屬於 OLS。";
    else advice = L"\n未發現可識別的 OLS 停用或當機記錄。";
    return advice + L"若仍被停用，請到「檔案 → 選項 → 增益集 → 停用的項目」確認並重新啟用 OLS；原則限制請洽管理人員。安裝程式未清除 Outlook 停用記錄。";
}

inline InstallationVerification VerifyInstalledDetailed(const fs::path& path) {
    if (path.empty()) return {InstallationCheck::InstallPath, ERROR_INVALID_NAME};
    const auto registration = CheckInstalledRegistration(ReadInstalledRegistration(), ManifestUri(path));
    if (!registration.Passed()) return registration;
    for (const auto& entry : PayloadHashes) {
        if (Sha256(path / entry.file) != entry.digest) return {InstallationCheck::Payload, ERROR_INVALID_DATA};
    }
    return {};
}

inline bool VerifyInstalled(const fs::path& path) {
    return VerifyInstalledDetailed(path).Passed();
}
}
