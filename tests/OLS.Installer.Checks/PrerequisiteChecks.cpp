#include "PrerequisiteFailure.h"
#include <iostream>

int main() {
    using namespace ols;
    PrerequisiteFailure failure;
    if (failure.Snapshot() || PrerequisiteFailure::Index(nullptr) ||
        PrerequisiteFailure::Index(L"OlsMainMsi")) return 1;
    failure.Mark(L"NetRuntime10", PrerequisiteError::Unavailable);
    const auto first = failure.Snapshot();
    if (PrerequisiteFailure::Error(first) != PrerequisiteError::Unavailable ||
        std::wcscmp(PrerequisiteFailure::Package(first)->file, L"dotnet-runtime-10.0.15-win-x64.exe") != 0) return 2;
    failure.Mark(L"VstoRuntime", PrerequisiteError::Integrity);
    failure.Clear(L"VstoRuntime");
    if (failure.Snapshot() != first) return 3;
    failure.Clear(L"NetRuntime10");
    failure.Mark(L"VstoRuntime", PrerequisiteError::Integrity);
    const auto next = failure.Snapshot();
    if (PrerequisiteFailure::Error(next) != PrerequisiteError::Integrity ||
        std::wcscmp(PrerequisiteFailure::Package(next)->file, L"vstor_redist.exe") != 0) return 4;
    failure.Clear(L"VstoRuntime");
    if (failure.Snapshot()) return 5;
    std::cout << "PASS prerequisite retry state and privacy-safe error identifiers\n";
}
