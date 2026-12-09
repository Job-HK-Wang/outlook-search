#include "Registration.h"
#include <msiquery.h>

using namespace ols;

static wstring Property(MSIHANDLE session, PCWSTR name) {
    wchar_t dummy = L'\0';
    DWORD size = 0;
    if (MsiGetPropertyW(session, name, &dummy, &size) != ERROR_MORE_DATA) return {};
    wstring value(++size, L'\0');
    if (MsiGetPropertyW(session, name, value.data(), &size) != ERROR_SUCCESS) return {};
    value.resize(size);
    return value;
}

static UINT Fail(MSIHANDLE session, UINT code) {
    const MSIHANDLE record = MsiCreateRecord(1);
    if (record) {
        MsiRecordSetStringW(record, 0, L"Outlook Local Search setup check failed ([1]).");
        MsiRecordSetInteger(record, 1, code);
        MsiProcessMessage(session, INSTALLMESSAGE_ERROR, record);
        MsiCloseHandle(record);
    }
    return ERROR_INSTALL_FAILURE;
}

extern "C" __declspec(dllexport) UINT __stdcall PrepareOlsRegistration(MSIHANDLE session) {
    try {
        const bool removing = Property(session, L"REMOVE") == L"ALL";
        const bool upgradeRemoval = removing && !Property(session, L"UPGRADINGPRODUCTCODE").empty();
        const auto path = InstallPath();
        auto target = fs::path(Property(session, L"INSTALLFOLDER")).lexically_normal();
        if (target.has_relative_path() && target.filename().empty()) target = target.parent_path();
        if (path.empty() || _wcsicmp(path.c_str(), target.c_str()) != 0 ||
            !Property(session, L"ALLUSERS").empty()) return Fail(session, 2005);
        const auto processes = InspectProcesses();
        if (processes.running) return Fail(session, 2004);
        if (processes.worker || !IndexFilesIdle(KnownFolder(FOLDERID_LocalAppData), removing && !upgradeRemoval))
            return Fail(session, 2012);
        const auto manifest = ManifestUri(path);
        const bool repairing = !removing && (!Property(session, L"Installed").empty() ||
            !Property(session, L"WIX_UPGRADE_DETECTED").empty()) && CurrentUserOlsInstalled();
        const int conflict = RegistrationConflict(manifest, removing, repairing);
        if (conflict) return Fail(session, conflict);
        if (removing) {
            // The related-product removal in a major upgrade preserves the journal and the new AddIn can recover it.
            if (Property(session, L"UPGRADINGPRODUCTCODE").empty() &&
                !CanRemoveWithoutPendingViewRecovery(KnownFolder(FOLDERID_LocalAppData))) return Fail(session, 2011);
            return ERROR_SUCCESS;
        }
        if (PolicyBlocksAddin()) return Fail(session, 2006);
        const auto outlook = LocateOutlook(InspectProcesses());
        if (outlook.error) return Fail(session, outlook.error);
        const auto p = DetectPrerequisites();
        if (!p.framework || !p.vsto || !p.runtime) return Fail(session, 2010);

        // The MSI registry table journals the existing values and restores them on rollback.
        if (MsiSetPropertyW(session, L"OlsManifestUri", manifest.c_str()) != ERROR_SUCCESS ||
            MsiSetPropertyW(session, L"VerifyOlsInstallation", path.c_str()) != ERROR_SUCCESS)
            return Fail(session, 2008);
        return ERROR_SUCCESS;
    } catch (...) { return Fail(session, 2008); }
}

extern "C" __declspec(dllexport) UINT __stdcall VerifyOlsInstallation(MSIHANDLE session) {
    try {
        const auto result = VerifyInstalledDetailed(Property(session, L"CustomActionData"));
        const MSIHANDLE record = MsiCreateRecord(2);
        if (record) {
            MsiRecordSetStringW(record, 0, L"OLS verification: reason=[1]; win32=[2]");
            MsiRecordSetStringW(record, 1, InstallationCheckName(result.check));
            MsiRecordSetInteger(record, 2, result.error);
            MsiProcessMessage(session, INSTALLMESSAGE_INFO, record);
            MsiCloseHandle(record);
        }
        return result.Passed() ? ERROR_SUCCESS : Fail(session, 2008);
    } catch (...) { return Fail(session, 2008); }
}
