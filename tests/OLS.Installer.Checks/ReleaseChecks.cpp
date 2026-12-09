#include "Registration.h"
#include <iostream>

static std::string Envelope(const char* plain, DWORD size) {
    DATA_BLOB input{size, reinterpret_cast<BYTE*>(const_cast<char*>(plain))}, output{};
    if (!CryptProtectData(&input, nullptr, nullptr, nullptr, nullptr, CRYPTPROTECT_UI_FORBIDDEN, &output))
        throw std::runtime_error("Could not protect synthetic test data.");
    DWORD length = 0;
    const DWORD flags = CRYPT_STRING_BASE64 | CRYPT_STRING_NOCRLF;
    if (!CryptBinaryToStringA(output.pbData, output.cbData, flags, nullptr, &length) || !length) {
        LocalFree(output.pbData);
        throw std::runtime_error("Could not size synthetic test ciphertext.");
    }
    std::string encoded(length, '\0');
    const auto ok = CryptBinaryToStringA(output.pbData, output.cbData, flags, encoded.data(), &length);
    LocalFree(output.pbData);
    if (!ok) throw std::runtime_error("Could not encode synthetic test ciphertext.");
    encoded.resize(strlen(encoded.c_str()));
    for (size_t pos = 0; (pos = encoded.find('/', pos)) != std::string::npos; pos += 2)
        encoded.insert(pos, 1, '\\'); // DataContractJsonSerializer escapes forward slashes.
    return "{\"Ciphertext\":\"" + encoded + "\",\"Version\":1}";
}

int wmain() {
    if (!ols::JournalProvesNoPendingViews(Envelope("[]",2)) ||
        ols::JournalProvesNoPendingViews(Envelope("[{}]",4)) ||
        ols::JournalProvesNoPendingViews("{\"Ciphertext\":\"AA==\",\"Version\":1}") ||
        ols::JournalProvesNoPendingViews("{}")) {
        std::wcerr << L"Synthetic native journal guard failed.\n";
        return 1;
    }
    std::wcout << L"PASS native DPAPI guard allows a proven empty journal and blocks pending or unreadable data.\n";
    const auto local = ols::fs::current_path() / L"uninstall-fixture";
    const auto root = local / L"OutlookLocalSearch";
    const auto profile = root / L"Profiles" / L"0123456789abcdef0123456789abcdef";
    ols::fs::create_directories(profile);
    std::ofstream(profile / L"index.db") << "synthetic";
    const auto lock = profile / L"writer-session.lock";
    HANDLE worker = CreateFileW(lock.c_str(), GENERIC_READ | GENERIC_WRITE, 0, nullptr, CREATE_NEW, 0, nullptr);
    if (worker == INVALID_HANDLE_VALUE) return 2;
    const bool activeWorkerBlocked = !ols::IndexFilesIdle(local) && !ols::IndexFilesIdle(local, false);
    CloseHandle(worker);
    if (!activeWorkerBlocked || !ols::IndexFilesIdle(local)) return 3;
    std::ofstream(profile / L"index.db-wal") << "synthetic dirty WAL";
    if (ols::IndexFilesIdle(local)) return 4;
    const auto walSize = ols::fs::file_size(profile / L"index.db-wal");
    if (!ols::IndexFilesIdle(local, false) || ols::fs::file_size(profile / L"index.db-wal") != walSize) return 11;
    const auto gate = profile / L"open_gate.lock";
    worker = CreateFileW(gate.c_str(), GENERIC_READ | GENERIC_WRITE, 0, nullptr, CREATE_NEW, 0, nullptr);
    if (worker == INVALID_HANDLE_VALUE) return 12;
    const bool openGateBlocked = !ols::IndexFilesIdle(local, false);
    CloseHandle(worker);
    if (!openGateBlocked || !ols::IndexFilesIdle(local, false)) return 13;
    if (!ols::CanRepairRegistration(true, L"") || !ols::CanRepairRegistration(true, ols::upgradeCode) ||
        ols::CanRepairRegistration(false, L"") || ols::CanRepairRegistration(true, L"foreign-family")) return 14;
    const wchar_t wide[] = L"path\\OLS.AddIn.dll";
    const auto bytes = reinterpret_cast<const BYTE*>(wide);
    const std::vector<BYTE> binary(bytes, bytes + sizeof(wide));
    const std::vector<BYTE> text = {'O','L','S','.','A','d','d','I','n'};
    if (!ols::ResiliencyValueMentionsOls(L"ols.addin", {}) ||
        !ols::ResiliencyValueMentionsOls(L"opaque", binary) ||
        !ols::ResiliencyValueMentionsOls(L"opaque", text) ||
        ols::ResiliencyValueMentionsOls(L"other-addin", {0,1,2,3})) return 15;
    const wchar_t lowerWide[] = L"path\\ols.addin.vsto";
    const auto lowerBytes = reinterpret_cast<const BYTE*>(lowerWide);
    const std::vector<BYTE> lowerBinary(lowerBytes, lowerBytes + sizeof(lowerWide));
    const std::vector<BYTE> lowerText = {'o','l','s','.','a','d','d','i','n'};
    if (!ols::ResiliencyValueMentionsOls(L"opaque", lowerBinary) ||
        !ols::ResiliencyValueMentionsOls(L"opaque", lowerText)) return 16;
    std::vector<ols::fs::path> entries;
    const auto runtime = root / L"Runtime";
    const auto diagnostics = root / L"Diagnostics";
    ols::fs::create_directories(runtime);
    ols::fs::create_directories(diagnostics);
    const ols::wstring marker = L"startup-0123456789abcdef0123456789abcdef.json";
    const std::vector<ols::wstring> runtimeNames = { marker, marker + L".lock", marker + L".corrupt",
        marker + L".aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa.tmp",
        marker + L".corrupt-20261204T1200000000000Z-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" };
    for (const auto& name : runtimeNames) {
        if (!ols::OwnedDataFile(ols::DataArea::Runtime, name)) return 7;
        std::ofstream(runtime / name) << "synthetic";
    }
    const std::vector<ols::wstring> diagnosticNames = {
        L"sync-cadence-timing.jsonl", L"header-probe-timing.jsonl", L"sync-folder-recheck.jsonl", L"focus-trace.jsonl",
        L"sync-folder-recheck.enabled", L"sync-cadence-timing.enabled", L"cold-preview-select.enabled",
        L"focus-trace.enabled", L"sync-slice-timing.enabled", L"view-filter-batch-verify.enabled", L"navigation-timing.enabled" };
    for (const auto& name : diagnosticNames) std::ofstream(diagnostics / name) << "synthetic";
    std::ofstream(profile / L"worker-shutdown.json.tmp") << "synthetic";
    if (ols::OwnedDataFile(ols::DataArea::Runtime, marker + L".corrupt-user.txt") ||
        ols::OwnedDataFile(ols::DataArea::Runtime, marker + L".corrupt-20261204T1200000000000Z-nothex") ||
        ols::OwnedDataFile(ols::DataArea::Diagnostics, L"user.enabled")) return 8;
    if (!ols::CollectOwnedData(root, ols::DataArea::Root, entries)) return 5;
    worker = CreateFileW((runtime / (marker + L".lock")).c_str(), GENERIC_READ | GENERIC_WRITE, 0, nullptr, OPEN_EXISTING, 0, nullptr);
    if (worker == INVALID_HANDLE_VALUE) return 9;
    const bool runtimeLockBlocked = !ols::OwnedLocksIdle(entries);
    CloseHandle(worker);
    if (!runtimeLockBlocked || !ols::OwnedLocksIdle(entries)) return 10;
    std::ofstream(profile / L"user-created.txt") << "foreign fixture file";
    entries.clear();
    if (ols::CollectOwnedData(root, ols::DataArea::Root, entries)) return 6;
    std::wcout << L"PASS native uninstall ownership, active writer and nonempty WAL guards.\n";
    std::wcout << L"PASS repair/upgrade preserves a dirty WAL, blocks active locks and requires independent MSI ownership.\n";
    std::wcout << L"PASS startup lock, corrupt backup, temporary file and explicit diagnostic flag ownership.\n";
    return 0;
}
