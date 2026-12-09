#pragma once
#include "Environment.h"

namespace ols {
enum class InstallationCheck {
    Complete, InstallPath, CurrentUser, MachineRegistration, ManifestRead,
    ManifestMismatch, BehaviorRead, BehaviorMismatch, Payload, Removal
};

struct InstallationVerification {
    InstallationCheck check = InstallationCheck::Complete;
    LONG error = ERROR_SUCCESS;
    bool Passed() const { return check == InstallationCheck::Complete; }
};

inline PCWSTR InstallationCheckName(InstallationCheck check) {
    switch (check) {
    case InstallationCheck::Complete: return L"ok";
    case InstallationCheck::InstallPath: return L"install_path";
    case InstallationCheck::CurrentUser: return L"current_user_open";
    case InstallationCheck::MachineRegistration: return L"machine_registration";
    case InstallationCheck::ManifestRead: return L"manifest_read";
    case InstallationCheck::ManifestMismatch: return L"manifest_mismatch";
    case InstallationCheck::BehaviorRead: return L"load_behavior_read";
    case InstallationCheck::BehaviorMismatch: return L"load_behavior_mismatch";
    case InstallationCheck::Payload: return L"payload_hash";
    case InstallationCheck::Removal: return L"removal_unconfirmed";
    }
    return L"unknown";
}

struct InstalledRegistration {
    LONG currentUser = ERROR_SUCCESS;
    LONG machineKey = ERROR_FILE_NOT_FOUND;
    LONG manifestRead = ERROR_SUCCESS;
    wstring manifest;
    LONG behaviorRead = ERROR_SUCCESS;
    DWORD behavior = 0;
};

inline InstallationVerification CheckInstalledRegistration(const InstalledRegistration& value,
    const wstring& expected) {
    if (expected.empty()) return {InstallationCheck::InstallPath, ERROR_INVALID_NAME};
    if (value.currentUser != ERROR_SUCCESS) return {InstallationCheck::CurrentUser, value.currentUser};
    if (value.machineKey != ERROR_FILE_NOT_FOUND && value.machineKey != ERROR_PATH_NOT_FOUND)
        return {InstallationCheck::MachineRegistration, value.machineKey};
    if (value.manifestRead != ERROR_SUCCESS) return {InstallationCheck::ManifestRead, value.manifestRead};
    if (value.manifest != expected) return {InstallationCheck::ManifestMismatch, ERROR_INVALID_DATA};
    if (value.behaviorRead != ERROR_SUCCESS) return {InstallationCheck::BehaviorRead, value.behaviorRead};
    if (value.behavior != 3) return {InstallationCheck::BehaviorMismatch, ERROR_INVALID_DATA};
    return {};
}

inline InstalledRegistration ReadInstalledRegistration() {
    InstalledRegistration result;
    HKEY machine = nullptr;
    result.machineKey = RegOpenKeyExW(HKEY_LOCAL_MACHINE, addinKey, 0,
        KEY_QUERY_VALUE | KEY_WOW64_64KEY, &machine);
    if (machine) RegCloseKey(machine);
    // Resolve the current thread's user explicitly; HKCU's predefined handle
    // can otherwise be cached across token/context changes in a process.
    HKEY user = nullptr;
    result.currentUser = RegOpenCurrentUser(KEY_READ | KEY_WOW64_64KEY, &user);
    if (result.currentUser != ERROR_SUCCESS) return result;
    wchar_t manifest[32768] = {};
    DWORD bytes = sizeof(manifest);
    result.manifestRead = RegGetValueW(user, addinKey, L"Manifest",
        RRF_RT_REG_SZ | RRF_SUBKEY_WOW6464KEY, nullptr, manifest, &bytes);
    if (result.manifestRead == ERROR_SUCCESS) result.manifest = manifest;
    bytes = sizeof(result.behavior);
    result.behaviorRead = RegGetValueW(user, addinKey, L"LoadBehavior",
        RRF_RT_REG_DWORD | RRF_SUBKEY_WOW6464KEY, nullptr, &result.behavior, &bytes);
    RegCloseKey(user);
    return result;
}
}
