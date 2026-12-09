#pragma once
#include "PrerequisitePins.h"
#include <atomic>
#include <cwchar>

namespace ols {
enum class PrerequisiteError : unsigned { None, Unavailable, Integrity };

class PrerequisiteFailure {
public:
    static unsigned Index(const wchar_t* package) {
        if (package) {
            for (unsigned i = 0; i < sizeof(prerequisites) / sizeof(prerequisites[0]); ++i) {
                if (std::wcscmp(package, prerequisites[i].id) == 0) return i + 1;
            }
        }
        return 0;
    }

    void Mark(const wchar_t* package, PrerequisiteError error) {
        const unsigned index = Index(package);
        if (index && error != PrerequisiteError::None) {
            const unsigned value = (index << 8) | static_cast<unsigned>(error);
            unsigned empty = 0;
            failure.compare_exchange_strong(empty, value);
        }
    }

    void Clear(const wchar_t* package) {
        const unsigned index = Index(package);
        unsigned current = failure.load();
        if (index && (current >> 8) == index) failure.compare_exchange_strong(current, 0);
    }

    unsigned Snapshot() const { return failure.load(); }
    static const Prerequisite* Package(unsigned snapshot) {
        const unsigned index = snapshot >> 8;
        return index && index <= sizeof(prerequisites) / sizeof(prerequisites[0])
            ? &prerequisites[index - 1] : nullptr;
    }
    static PrerequisiteError Error(unsigned snapshot) {
        return static_cast<PrerequisiteError>(snapshot & 0xff);
    }

private:
    std::atomic<unsigned> failure{0};
};
}
