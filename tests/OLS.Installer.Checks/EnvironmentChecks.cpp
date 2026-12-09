#include "../../src/OLS.Installer/Environment.h"
#include <iostream>

using namespace ols;

int wmain(int argc, wchar_t** argv) {
    if (argc != 2) return 1;
    const fs::path testFile(argv[1]);
    const IMAGE_FILE_HEADER amd64 = {IMAGE_FILE_MACHINE_AMD64};
    IMAGE_FILE_HEADER entry = amd64;
    IMAGE_DOS_HEADER dos = {};
    dos.e_magic = IMAGE_DOS_SIGNATURE;
    dos.e_lfanew = sizeof(dos);
    const DWORD signature = IMAGE_NT_SIGNATURE;
    for (const WORD machine : { IMAGE_FILE_MACHINE_AMD64, IMAGE_FILE_MACHINE_I386, IMAGE_FILE_MACHINE_ARM64 }) {
        {
            std::ofstream out(testFile, std::ios::binary);
            entry.Machine = machine;
            out.write(reinterpret_cast<const char*>(&dos), sizeof(dos));
            out.write(reinterpret_cast<const char*>(&signature), sizeof(signature));
            out.write(reinterpret_cast<const char*>(&entry), sizeof(entry));
        }
        if (ReadMachine(testFile) != machine) return 2;
    }
    {
        std::ofstream out(testFile, std::ios::binary);
        out << "Invalid PE header";
    }
    if (ReadMachine(testFile) != 0) return 3;
    if (ManifestUri(LR"(D:\郵件 1#%\OLS)") != L"file:///D:/%E9%83%B5%E4%BB%B6%201%23%25/OLS/OLS.AddIn.vsto|vstolocal") return 4;
    if (!ManifestUri(LR"(\\server\share\OLS)").empty()) return 5;

    const auto outlook = LocateOutlook(InspectProcesses());
    const auto runtime = DetectPrerequisites();
    std::cout << "{\"PeChecks\":4,\"UriChecks\":2,\"OutlookPreflightCode\":" << outlook.error
        << ",\"Framework48\":" << runtime.framework << ",\"VstoRuntime\":" << runtime.vsto
        << ",\"NetRuntime10\":" << runtime.runtime << "}\n";
    return 0;
}
