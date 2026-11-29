#pragma once

#include <cstddef>
#include <filesystem>
#include <optional>
#include <regex>
#include <string>
#include <vector>

namespace RenamerCore {

enum class OperationStatus {
    Unchanged,
    WillRename,
    DuplicateTarget,
    ExistingConflict
};

struct RenameOperation {
    std::filesystem::path oldPath;
    std::filesystem::path newPath;
    std::wstring oldName;
    std::wstring newName;
    bool isDirectory = false;
    OperationStatus status = OperationStatus::Unchanged;
};

struct CollectResult {
    std::vector<RenameOperation> operations;
    std::wstring status;
    std::size_t totalCount = 0;
    std::size_t changedCount = 0;
    std::size_t conflictCount = 0;
    bool regexInvalid = false;
};

enum class ExecuteStatus {
    Success,
    NoChanges,
    Error
};

struct ExecuteResult {
    ExecuteStatus status;
    std::wstring message;
    std::size_t renamedCount;
};

struct CompiledRegex {
    std::wregex expression;
    bool ignoreCase = false;
    std::size_t markCount = 0;
};

struct RegexMatchSpan {
    std::size_t position = 0;
    std::size_t length = 0;
    bool matched = false;
};

std::wstring ToLowerCopy(const std::wstring& text);
std::optional<CompiledRegex> CompileRegex(const std::wstring& pattern, bool ignoreCase);
bool RegexSearch(const std::wstring& text, const CompiledRegex& regex,
                 std::vector<RegexMatchSpan>* groups = nullptr);
std::wstring RegexReplace(const std::wstring& text, const CompiledRegex& regex,
                          const std::wstring& replacement, std::size_t counter = 0,
                          bool evaluateCounters = false);

CollectResult CollectOperations(
    const std::wstring& folderText,
    const std::wstring& pattern,
    const std::wstring& replacement,
    bool useRegex,
    bool ignoreCase,
    std::size_t maxOperations = 0
);

ExecuteResult ExecuteRename(const std::vector<RenameOperation>& operations);

} // namespace RenamerCore
