#pragma once
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <appmodel.h>
#include <tlhelp32.h>
#include <shlobj.h>
#include <shlwapi.h>
#include <wintrust.h>
#include <softpub.h>
#include <msi.h>
#include <bcrypt.h>
#include <algorithm>
#include <filesystem>
#include <fstream>
#include <string>
#include <vector>

namespace ols {
using std::wstring;
namespace fs = std::filesystem;
constexpr auto addinKey = LR"(Software\Microsoft\Office\Outlook\Addins\OLS.AddIn)";
constexpr auto upgradeCode = L"{49CD2721-716E-4BBB-99C2-F473EF73D3ED}";
constexpr auto versionKey = LR"(Software\OutlookLocalSearch\Setup)";
constexpr auto suffix = L"|vstolocal";

inline wstring ReadString(HKEY hive, const wstring& key, PCWSTR value, bool x86 = false) {
    wchar_t buffer[32768];
    DWORD bytes = sizeof(buffer);
    DWORD flags = RRF_RT_REG_SZ | RRF_RT_REG_EXPAND_SZ |
        (x86 ? RRF_SUBKEY_WOW6432KEY : RRF_SUBKEY_WOW6464KEY);
    return RegGetValueW(hive, key.c_str(), value, flags, nullptr, buffer, &bytes) == ERROR_SUCCESS
        ? buffer : L"";
}

inline DWORD ReadNumber(HKEY hive, const wstring& key, PCWSTR value) {
    DWORD number = 0, bytes = sizeof(number);
    RegGetValueW(hive, key.c_str(), value, RRF_RT_REG_DWORD | RRF_SUBKEY_WOW6464KEY,
        nullptr, &number, &bytes);
    return number;
}

inline bool HasKey(HKEY hive, PCWSTR key) {
    HKEY handle = nullptr;
    LONG result = RegOpenKeyExW(hive, key, 0, KEY_READ | KEY_WOW64_64KEY, &handle);
    if (handle) RegCloseKey(handle);
    return result != ERROR_FILE_NOT_FOUND && result != ERROR_PATH_NOT_FOUND;
}

inline fs::path KnownFolder(REFKNOWNFOLDERID id) {
    PWSTR value = nullptr;
    if (FAILED(SHGetKnownFolderPath(id, KF_FLAG_DONT_VERIFY, nullptr, &value))) return {};
    fs::path path(value);
    CoTaskMemFree(value);
    return path;
}

inline fs::path InstallPath() {
    const auto local = KnownFolder(FOLDERID_LocalAppData);
    return local.empty() ? fs::path{} : local / L"Programs" / L"OutlookLocalSearch";
}

inline bool IsFile(const fs::path& path) {
    std::error_code error;
    return fs::is_regular_file(path, error);
}

inline wstring ManifestUri(const fs::path& folder) {
    wstring path = (folder / L"OLS.AddIn.vsto").wstring();
    std::replace(path.begin(), path.end(), L'\\', L'/');
    if (path.size() < 3 || path[1] != L':' || path[2] != L'/') return {};
    const int bytes = WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS,
        path.data(), static_cast<int>(path.size()), nullptr, 0, nullptr, nullptr);
    if (!bytes) return {};
    std::string utf8(bytes, '\0');
    WideCharToMultiByte(CP_UTF8, WC_ERR_INVALID_CHARS, path.data(),
        static_cast<int>(path.size()), utf8.data(), bytes, nullptr, nullptr);
    wstring result = L"file:///";
    constexpr wchar_t hex[] = L"0123456789ABCDEF";
    for (unsigned char c : utf8) {
        if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') ||
            c == '-' || c == '_' || c == '.' || c == '~' || c == '/' || c == ':') result += c;
        else { result += L'%'; result += hex[c >> 4]; result += hex[c & 15]; }
    }
    return result + suffix;
}

struct OutlookProcesses {
    bool running = false;
    bool modern = false, worker = false;
    std::vector<fs::path> paths;
};

inline std::vector<BYTE> ProcessUser(HANDLE process) {
    HANDLE token = nullptr;
    if (!OpenProcessToken(process, TOKEN_QUERY, &token)) return {};
    DWORD size = 0;
    GetTokenInformation(token, TokenUser, nullptr, 0, &size);
    std::vector<BYTE> user(size);
    if (!size || !GetTokenInformation(token, TokenUser, user.data(), size, &size)) user.clear();
    CloseHandle(token);
    return user;
}

inline OutlookProcesses InspectProcesses() {
    OutlookProcesses found;
    const HANDLE snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
    if (snapshot == INVALID_HANDLE_VALUE) { found.running = true; return found; }
    PROCESSENTRY32W entry = {};
    entry.dwSize = sizeof(entry);
    DWORD session = 0;
    ProcessIdToSessionId(GetCurrentProcessId(), &session);
    const auto user = ProcessUser(GetCurrentProcess());
    if (Process32FirstW(snapshot, &entry)) do {
        const bool classic = _wcsicmp(entry.szExeFile, L"OUTLOOK.EXE") == 0;
        const bool worker = _wcsicmp(entry.szExeFile, L"OLS.Worker.exe") == 0;
        const bool modern = _wcsicmp(entry.szExeFile, L"olk.exe") == 0;
        if (!classic && !worker && !modern) continue;
        DWORD targetSession = 0;
        const bool sameSession = ProcessIdToSessionId(entry.th32ProcessID, &targetSession) && targetSession == session;
        const HANDLE process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, entry.th32ProcessID);
        const auto owner = process ? ProcessUser(process) : std::vector<BYTE>{};
        const bool sameUser = !user.empty() && !owner.empty() ?
            EqualSid(reinterpret_cast<const TOKEN_USER*>(user.data())->User.Sid,
                reinterpret_cast<const TOKEN_USER*>(owner.data())->User.Sid) != FALSE : sameSession;
        if (sameUser) {
            found.running |= classic;
            found.worker |= worker;
            found.modern |= modern;
            if (classic && sameSession && process) {
                wchar_t path[32768];
                DWORD length = ARRAYSIZE(path);
                if (QueryFullProcessImageNameW(process, 0, path, &length)) found.paths.emplace_back(path);
            }
        }
        if (process) CloseHandle(process);
    } while (Process32NextW(snapshot, &entry));
    CloseHandle(snapshot);
    return found;
}

inline WORD ReadMachine(const fs::path& path) {
    std::ifstream file(path, std::ios::binary);
    IMAGE_DOS_HEADER dos = {};
    file.read(reinterpret_cast<char*>(&dos), sizeof(dos));
    if (!file || dos.e_magic != IMAGE_DOS_SIGNATURE || dos.e_lfanew < static_cast<LONG>(sizeof(dos))) return 0;
    file.seekg(dos.e_lfanew);
    DWORD signature = 0;
    IMAGE_FILE_HEADER header = {};
    file.read(reinterpret_cast<char*>(&signature), sizeof(signature));
    file.read(reinterpret_cast<char*>(&header), sizeof(header));
    return file && signature == IMAGE_NT_SIGNATURE ? header.Machine : 0;
}

inline wstring VersionField(const fs::path& path, const wstring& field) {
    const DWORD length = GetFileVersionInfoSizeW(path.c_str(), nullptr);
    if (!length || length > 1024 * 1024) return {};
    std::vector<BYTE> version(length);
    if (!GetFileVersionInfoW(path.c_str(), 0, length, version.data())) return {};
    struct Translation { WORD language, codePage; };
    Translation* codes = nullptr;
    UINT bytes = 0;
    if (!VerQueryValueW(version.data(), LR"(\VarFileInfo\Translation)",
        reinterpret_cast<void**>(&codes), &bytes)) return {};
    for (UINT i = 0; i < bytes / sizeof(Translation); ++i) {
        wchar_t prefix[64];
        swprintf_s(prefix, LR"(\StringFileInfo\%04x%04x\)", codes[i].language, codes[i].codePage);
        PWSTR text = nullptr;
        UINT count = 0;
        if (VerQueryValueW(version.data(), (prefix + field).c_str(),
            reinterpret_cast<void**>(&text), &count) && count > 1) return text;
    }
    return {};
}

inline bool MicrosoftSigned(const fs::path& path) {
    WINTRUST_FILE_INFO file = { sizeof(file), path.c_str() };
    WINTRUST_DATA data = {};
    data.cbStruct = sizeof(data);
    data.dwUIChoice = WTD_UI_NONE;
    data.dwUnionChoice = WTD_CHOICE_FILE;
    data.pFile = &file;
    data.dwStateAction = WTD_STATEACTION_VERIFY;
    data.dwProvFlags = WTD_CACHE_ONLY_URL_RETRIEVAL;
    GUID policy = WINTRUST_ACTION_GENERIC_VERIFY_V2;
    const auto noWindow = reinterpret_cast<HWND>(INVALID_HANDLE_VALUE);
    const LONG result = WinVerifyTrust(noWindow, &policy, &data);
    bool microsoft = false;
    if (result == ERROR_SUCCESS) {
        const auto provider = WTHelperProvDataFromStateData(data.hWVTStateData);
        const auto signer = provider ? WTHelperGetProvSignerFromChain(provider, 0, FALSE, 0) : nullptr;
        if (signer && signer->csCertChain) {
            wchar_t organization[128] = {};
            CertGetNameStringW(signer->pasCertChain[0].pCert, CERT_NAME_ATTR_TYPE, 0,
                const_cast<char*>(szOID_ORGANIZATION_NAME), organization, ARRAYSIZE(organization));
            microsoft = _wcsicmp(organization, L"Microsoft Corporation") == 0;
        }
    }
    data.dwStateAction = WTD_STATEACTION_CLOSE;
    WinVerifyTrust(noWindow, &policy, &data);
    return microsoft;
}

struct OutlookLocation { fs::path path; WORD machine = 0; int error = 2001; };

inline bool HasNewOutlook() {
    const auto local = KnownFolder(FOLDERID_LocalAppData);
    if (!local.empty() && IsFile(local / LR"(Microsoft\WindowsApps\olk.exe)")) return true;
    // App execution aliases can be disabled independently of package registration.
    UINT32 count = 0, bytes = 0;
    return GetPackagesByPackageFamily(L"Microsoft.OutlookForWindows_8wekyb3d8bbwe",
        &count, nullptr, &bytes, nullptr) == ERROR_INSUFFICIENT_BUFFER && count > 0;
}

inline OutlookLocation LocateOutlook(const OutlookProcesses& processes) {
    std::vector<fs::path> candidates = processes.paths;
    constexpr auto appPaths = LR"(Software\Microsoft\Windows\CurrentVersion\App Paths\OUTLOOK.EXE)";
    candidates.emplace_back(ReadString(HKEY_CURRENT_USER, appPaths, nullptr));
    for (bool x86 : {false, true}) {
        candidates.emplace_back(ReadString(HKEY_LOCAL_MACHINE, appPaths, nullptr, x86));
    }
    const auto click = ReadString(HKEY_LOCAL_MACHINE, LR"(Software\Microsoft\Office\ClickToRun\Configuration)",
        L"InstallationPath");
    if (!click.empty()) {
        candidates.emplace_back(fs::path(click) / LR"(root\Office16\OUTLOOK.EXE)");
        candidates.emplace_back(fs::path(click) / LR"(Office16\OUTLOOK.EXE)");
    }
    for (auto version : {L"16.0", L"15.0"}) for (bool x86 : {false, true}) {
        for (auto feature : {L"Outlook", L"Common"}) {
            const auto root = ReadString(HKEY_LOCAL_MACHINE, wstring(LR"(Software\Microsoft\Office\)") +
                version + L"\\" + feature + LR"(\InstallRoot)", L"Path", x86);
            if (!root.empty()) candidates.emplace_back(fs::path(root) / L"OUTLOOK.EXE");
        }
    }
    for (const auto& directory : {KnownFolder(FOLDERID_ProgramFilesX64), KnownFolder(FOLDERID_ProgramFilesX86)}) {
        if (directory.empty()) continue;
        for (auto office : {LR"(root\Office16)", L"Office16", L"Office15"}) {
            candidates.emplace_back(directory / L"Microsoft Office" / office / L"OUTLOOK.EXE");
        }
    }

    OutlookLocation unsupported;
    for (const auto& candidate : candidates) {
        if (!candidate.has_root_name() || candidate.root_name().native().size() != 2 ||
            !candidate.is_absolute() || !IsFile(candidate)) continue;
        std::error_code error;
        const auto path = fs::canonical(candidate, error);
        if (error || path.root_name().native().size() != 2 ||
            _wcsicmp(path.filename().c_str(), L"OUTLOOK.EXE") != 0) continue;
        const WORD machine = ReadMachine(path);
        if (!machine || _wcsicmp(VersionField(path, L"OriginalFilename").c_str(), L"OUTLOOK.EXE") != 0 ||
            !MicrosoftSigned(path)) continue;
        if (machine == IMAGE_FILE_MACHINE_AMD64) return {path, machine, 0};
        unsupported = {path, machine, machine == IMAGE_FILE_MACHINE_I386 ? 2003 : 2009};
    }
    if (unsupported.machine) return unsupported;
    return {{}, 0, processes.modern || HasNewOutlook() ? 2002 : 2001};
}

struct Prerequisites {
    bool framework;
    bool vsto;
    bool runtime;
};

inline Prerequisites DetectPrerequisites() {
    Prerequisites result = {};
    result.framework = ReadNumber(HKEY_LOCAL_MACHINE,
        LR"(SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full)", L"Release") >= 528040;
    const auto common = KnownFolder(FOLDERID_ProgramFilesCommonX64);
    bool supportedVsto = false;
    for (bool x86 : {false, true}) for (auto edition : {L"v4R", L"v4"}) {
        const auto version = ReadString(HKEY_LOCAL_MACHINE,
            wstring(LR"(Software\Microsoft\VSTO Runtime Setup\)") + edition, L"Version", x86);
        unsigned major = 0, minor = 0, patch = 0;
        if (swscanf_s(version.c_str(), L"%u.%u.%u", &major, &minor, &patch) == 3 &&
            (major > 10 || (major == 10 && patch >= 60828))) supportedVsto = true;
    }
    result.vsto = supportedVsto && !common.empty() &&
        IsFile(common / LR"(Microsoft Shared\VSTO\VSTOEE.dll)") &&
        IsFile(common / LR"(Microsoft Shared\VSTO\10.0\VSTOLoader.dll)");
    const auto dotnet = KnownFolder(FOLDERID_ProgramFilesX64) / LR"(dotnet)";
    const auto framework = dotnet / LR"(shared\Microsoft.NETCore.App)";
    std::error_code error;
    if (ReadMachine(dotnet / L"dotnet.exe") == IMAGE_FILE_MACHINE_AMD64) {
        for (fs::directory_iterator it(framework, error), end; !error && it != end; it.increment(error)) {
            const auto version = it->path().filename().wstring();
            if (version.rfind(L"10.0.", 0) == 0 && version.find_first_not_of(L"0123456789", 5) == wstring::npos &&
                IsFile(it->path() / L"System.Private.CoreLib.dll") &&
                ReadMachine(it->path() / L"coreclr.dll") == IMAGE_FILE_MACHINE_AMD64) result.runtime = true;
        }
    }
    return result;
}

inline bool PolicyBlocksAddin() {
    for (const auto hive : {HKEY_LOCAL_MACHINE, HKEY_CURRENT_USER}) {
        for (const auto version : {L"16.0", L"15.0"}) {
            const wstring base = wstring(LR"(Software\Policies\Microsoft\Office\)") + version +
                LR"(\Outlook\Resiliency)";
            const auto rule = ReadString(hive, base + LR"(\AddinList)", L"OLS.AddIn");
            if (rule == L"0" || (ReadNumber(hive, base, L"RestrictToList") && rule != L"1" && rule != L"2"))
                return true;
        }
    }
    return false;
}

inline wstring Sha256(const fs::path& path) {
    std::ifstream file(path, std::ios::binary);
    if (!file) return {};
    BCRYPT_ALG_HANDLE algorithm = nullptr;
    BCRYPT_HASH_HANDLE hash = nullptr;
    BYTE digest[32];
    char bytes[65536];
    bool ok = BCryptOpenAlgorithmProvider(&algorithm, BCRYPT_SHA256_ALGORITHM, nullptr, 0) >= 0 &&
        BCryptCreateHash(algorithm, &hash, nullptr, 0, nullptr, 0, 0) >= 0;
    while (ok && file.read(bytes, sizeof(bytes)).gcount()) {
        ok = BCryptHashData(hash, reinterpret_cast<BYTE*>(bytes), static_cast<ULONG>(file.gcount()), 0) >= 0;
    }
    ok = ok && !file.bad() && BCryptFinishHash(hash, digest, sizeof(digest), 0) >= 0;
    if (hash) BCryptDestroyHash(hash);
    if (algorithm) BCryptCloseAlgorithmProvider(algorithm, 0);
    if (!ok) return {};
    wstring result;
    for (auto value : digest) {
        constexpr wchar_t hex[] = L"0123456789ABCDEF";
        result += hex[value >> 4];
        result += hex[value & 15];
    }
    return result;
}
}
