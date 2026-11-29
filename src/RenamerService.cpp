#include "RenamerService.h"

#include <windows.h>
#include <objbase.h>
#include <shlwapi.h>

#include <algorithm>
#include <cwctype>
#include <map>
#include <set>

#pragma comment(lib, "Shlwapi.lib")

namespace fs = std::filesystem;

namespace {
struct EntryInfo {
    std::wstring name;
    bool isDirectory;
};

struct FoldedText {
    std::wstring text;
    std::vector<std::size_t> origOffsets; // size == text.size() + 1
};

FoldedText FoldWithIndexMap(const std::wstring& input) {
    FoldedText result;
    result.text = RenamerCore::ToLowerCopy(input);
    if (result.text.size() == input.size()) {
        result.origOffsets.resize(result.text.size() + 1);
        for (std::size_t i = 0; i <= result.text.size(); ++i) {
            result.origOffsets[i] = i;
        }
        return result;
    }

    result.text.clear();
    result.origOffsets.clear();
    result.text.reserve(input.size());
    result.origOffsets.reserve(input.size() + 1);
    for (std::size_t i = 0; i < input.size(); ++i) {
        const std::wstring piece = RenamerCore::ToLowerCopy(input.substr(i, 1));
        for (wchar_t ch : piece) {
            result.text.push_back(ch);
            result.origOffsets.push_back(i);
        }
    }
    result.origOffsets.push_back(input.size());
    return result;
}

bool IsRegexEscapeCode(wchar_t ch) {
    switch (ch) {
    case L'd': case L'D':
    case L'w': case L'W':
    case L's': case L'S':
    case L'b': case L'B':
    case L'n': case L'r': case L't': case L'v': case L'f': case L'0':
    case L'x': case L'u': case L'c':
        return true;
    default:
        return false;
    }
}

// Lowercase literal characters in a regex pattern while preserving regex escape
// tokens (\D, \S, \W, \B, \xHH, \uHHHH, \cX) so case folding never alters semantics.
std::wstring FoldRegexPattern(const std::wstring& pattern) {
    std::wstring folded;
    folded.reserve(pattern.size());
    for (std::size_t i = 0; i < pattern.size();) {
        if (pattern[i] == L'\\' && i + 1 < pattern.size()) {
            const wchar_t next = pattern[i + 1];
            folded.push_back(L'\\');
            if (IsRegexEscapeCode(next)) {
                folded.push_back(next);
                i += 2;
                std::size_t extra = 0;
                if (next == L'x') extra = 2;
                else if (next == L'u') extra = 4;
                else if (next == L'c') extra = 1;
                while (extra > 0 && i < pattern.size()) {
                    folded.push_back(pattern[i++]);
                    --extra;
                }
            } else {
                folded += RenamerCore::ToLowerCopy(pattern.substr(i + 1, 1));
                i += 2;
            }
        } else {
            folded += RenamerCore::ToLowerCopy(pattern.substr(i, 1));
            ++i;
        }
    }
    return folded;
}

std::wstring FormatMatchSegmentFromSpans(const std::wstring& segment, const std::wstring& original,
                                         const std::vector<RenamerCore::RegexMatchSpan>& spans) {
    std::wstring output;
    output.reserve(segment.size());
    const std::size_t maxGroup = spans.empty() ? 0 : spans.size() - 1;
    for (std::size_t i = 0; i < segment.size();) {
        if (segment[i] == L'$' && i + 1 < segment.size()) {
            const wchar_t next = segment[i + 1];
            if (next == L'$') {
                output.push_back(L'$');
                i += 2;
                continue;
            }
            if (next == L'&' && !spans.empty() && spans[0].matched) {
                output.append(original, spans[0].position, spans[0].length);
                i += 2;
                continue;
            }
            if (next == L'`' && !spans.empty() && spans[0].matched) {
                output.append(original, 0, spans[0].position);
                i += 2;
                continue;
            }
            if (next == L'\'' && !spans.empty() && spans[0].matched) {
                const std::size_t tail = spans[0].position + spans[0].length;
                if (tail <= original.size()) output.append(original, tail, original.size() - tail);
                i += 2;
                continue;
            }
            if (next >= L'0' && next <= L'9') {
                std::size_t groupIndex = static_cast<std::size_t>(next - L'0');
                std::size_t consumed = 2;
                if (i + 2 < segment.size() && segment[i + 2] >= L'0' && segment[i + 2] <= L'9') {
                    const std::size_t twoDigit = groupIndex * 10 + static_cast<std::size_t>(segment[i + 2] - L'0');
                    if (twoDigit >= 1 && twoDigit <= maxGroup) {
                        groupIndex = twoDigit;
                        consumed = 3;
                    }
                }
                if (groupIndex >= 1 && groupIndex <= maxGroup) {
                    if (spans[groupIndex].matched) {
                        output.append(original, spans[groupIndex].position, spans[groupIndex].length);
                    }
                    i += consumed;
                    continue;
                }
            }
        }
        output.push_back(segment[i++]);
    }
    return output;
}

// Format the segments on either side of counters separately: $1{n} must not
// turn into $11, and captured filenames containing {n} must remain literal data.
std::wstring FormatReplacement(const std::wstring& text, std::size_t number, bool* hasCounter = nullptr,
                               const std::wsmatch* match = nullptr,
                               const std::wstring* original = nullptr,
                               const std::vector<RenamerCore::RegexMatchSpan>* spans = nullptr,
                               bool evaluateCounters = true) {
    auto formatSegment = [&](const std::wstring& segment) -> std::wstring {
        if (spans && original) return FormatMatchSegmentFromSpans(segment, *original, *spans);
        if (match) return match->format(segment);
        return segment;
    };

    if (!evaluateCounters) {
        return formatSegment(text);
    }

    std::wstring result;
    std::size_t segmentStart = 0;
    for (std::size_t i = 0; i < text.size();) {
        std::size_t length = 0;
        std::size_t width = 0;
        if (text.compare(i, 3, L"{n}") == 0) {
            length = 3;
        } else if (text.compare(i, 4, L"{n:0") == 0) {
            std::size_t end = i + 4;
            while (end < text.size() && end < i + 6 && text[end] >= L'0' && text[end] <= L'9') {
                width = width * 10 + static_cast<std::size_t>(text[end++] - L'0');
            }
            if (end > i + 4 && end < text.size() && text[end] == L'}' && width >= 1 && width <= 32) {
                length = end - i + 1;
            }
        }
        if (length) {
            const auto segment = text.substr(segmentStart, i - segmentStart);
            result += formatSegment(segment);
            if (hasCounter) *hasCounter = true;
            std::wstring digits = std::to_wstring(number);
            if (width > digits.size()) digits.insert(0, width - digits.size(), L'0');
            result += digits;
            i += length;
            segmentStart = i;
        } else {
            ++i;
        }
    }
    const auto segment = text.substr(segmentStart);
    result += formatSegment(segment);
    return result;
}

std::wstring Trim(const std::wstring& text) {
    std::size_t begin = 0;
    while (begin < text.size() && std::iswspace(text[begin])) {
        ++begin;
    }

    std::size_t end = text.size();
    while (end > begin && std::iswspace(text[end - 1])) {
        --end;
    }

    return text.substr(begin, end - begin);
}

std::wstring ReplaceAll(const std::wstring& text, const std::wstring& pattern, const std::wstring& replacement) {
    if (pattern.empty()) {
        return text;
    }

    std::wstring result = text;
    std::size_t position = 0;

    while ((position = result.find(pattern, position)) != std::wstring::npos) {
        result.replace(position, pattern.size(), replacement);
        position += replacement.size();
    }

    return result;
}

std::size_t FindCaseInsensitive(const std::wstring& text, const std::wstring& pattern, std::size_t start = 0) {
    if (pattern.empty() || start >= text.size()) {
        return std::wstring::npos;
    }

    const std::wstring lowerText = RenamerCore::ToLowerCopy(text);
    const std::wstring lowerPattern = RenamerCore::ToLowerCopy(pattern);
    return lowerText.find(lowerPattern, start);
}

std::wstring ReplaceAllCaseInsensitive(const std::wstring& text, const std::wstring& pattern, const std::wstring& replacement) {
    if (pattern.empty()) {
        return text;
    }

    const std::wstring lowerText = RenamerCore::ToLowerCopy(text);
    const std::wstring lowerPattern = RenamerCore::ToLowerCopy(pattern);

    std::wstring result;
    result.reserve(text.size());

    std::size_t sourcePos = 0;
    while (sourcePos < text.size()) {
        const std::size_t foundPos = lowerText.find(lowerPattern, sourcePos);
        if (foundPos == std::wstring::npos) {
            result.append(text.substr(sourcePos));
            break;
        }

        result.append(text.substr(sourcePos, foundPos - sourcePos));
        result.append(replacement);
        sourcePos = foundPos + pattern.size();
    }

    return result;
}

std::wstring PathKey(const fs::path& path) {
    std::error_code absoluteEc;
    const fs::path absolutePath = fs::absolute(path, absoluteEc);
    std::wstring key = absoluteEc ? path.wstring() : absolutePath.lexically_normal().wstring();
    return RenamerCore::ToLowerCopy(key);
}

std::wstring MakeTempSuffix() {
    GUID guid = {};
    if (FAILED(CoCreateGuid(&guid))) {
        return L".renamer_tmp_fallback_" + std::to_wstring(GetTickCount64());
    }

    wchar_t guidBuffer[64] = {};
    StringFromGUID2(guid, guidBuffer, 64);

    std::wstring token = guidBuffer;
    token.erase(
        std::remove_if(token.begin(), token.end(), [](wchar_t ch) {
            return ch == L'{' || ch == L'}' || ch == L'-';
        }),
        token.end()
    );

    return L".renamer_tmp_" + token;
}

std::vector<RenamerCore::RegexMatchSpan> MapMatchSpans(const std::wsmatch& match,
                                                       const std::vector<std::size_t>& origOffsets) {
    std::vector<RenamerCore::RegexMatchSpan> spans(match.size());
    for (std::size_t i = 0; i < match.size(); ++i) {
        if (!match[i].matched) continue;
        const std::size_t fStart = static_cast<std::size_t>(match.position(i));
        const std::size_t fEnd = fStart + static_cast<std::size_t>(match.length(i));
        if (fStart < origOffsets.size() && fEnd < origOffsets.size()) {
            spans[i].position = origOffsets[fStart];
            spans[i].length = origOffsets[fEnd] - origOffsets[fStart];
            spans[i].matched = true;
        }
    }
    return spans;
}

} // namespace

namespace RenamerCore {

std::wstring ToLowerCopy(const std::wstring& text) {
    if (text.empty()) {
        return text;
    }

    const int required = LCMapStringEx(
        LOCALE_NAME_INVARIANT,
        LCMAP_LOWERCASE | LCMAP_LINGUISTIC_CASING,
        text.c_str(),
        -1,
        nullptr,
        0,
        nullptr,
        nullptr,
        0
    );
    if (required > 1) {
        std::wstring lowered(static_cast<std::size_t>(required), L'\0');
        const int written = LCMapStringEx(
            LOCALE_NAME_INVARIANT,
            LCMAP_LOWERCASE | LCMAP_LINGUISTIC_CASING,
            text.c_str(),
            -1,
            lowered.data(),
            required,
            nullptr,
            nullptr,
            0
        );
        if (written > 0) {
            lowered.resize(static_cast<std::size_t>(written - 1));
            return lowered;
        }
    }

    std::wstring lowered = text;
    std::transform(lowered.begin(), lowered.end(), lowered.begin(), [](wchar_t ch) {
        return static_cast<wchar_t>(std::towlower(ch));
    });
    return lowered;
}

std::optional<CompiledRegex> CompileRegex(const std::wstring& pattern, bool ignoreCase) {
    try {
        CompiledRegex compiled;
        compiled.ignoreCase = ignoreCase;
        const std::wstring effectivePattern = ignoreCase ? FoldRegexPattern(pattern) : pattern;
        compiled.expression = std::wregex(effectivePattern, std::regex_constants::ECMAScript);
        compiled.markCount = compiled.expression.mark_count();
        return compiled;
    } catch (const std::regex_error&) {
        return std::nullopt;
    }
}

bool RegexSearch(const std::wstring& text, const CompiledRegex& regex,
                 std::vector<RegexMatchSpan>* groups) {
    if (!regex.ignoreCase) {
        std::wsmatch match;
        if (!std::regex_search(text, match, regex.expression)) {
            return false;
        }
        if (groups) {
            groups->assign(match.size(), {});
            for (std::size_t i = 0; i < match.size(); ++i) {
                if (match[i].matched) {
                    (*groups)[i] = {
                        static_cast<std::size_t>(match.position(i)),
                        static_cast<std::size_t>(match.length(i)),
                        true
                    };
                }
            }
        }
        return true;
    }

    const FoldedText folded = FoldWithIndexMap(text);
    std::wsmatch match;
    if (!std::regex_search(folded.text, match, regex.expression)) {
        return false;
    }
    if (groups) {
        *groups = MapMatchSpans(match, folded.origOffsets);
    }
    return true;
}

std::wstring RegexReplace(const std::wstring& text, const CompiledRegex& regex,
                          const std::wstring& replacement, std::size_t counter,
                          bool evaluateCounters) {
    if (!regex.ignoreCase) {
        if (!evaluateCounters) {
            return std::regex_replace(text, regex.expression, replacement);
        }
        std::wstring result;
        std::size_t suffixStart = 0;
        for (std::wsregex_iterator it(text.begin(), text.end(), regex.expression), end; it != end; ++it) {
            const auto& match = *it;
            result += match.prefix().str();
            result += FormatReplacement(replacement, counter, nullptr, &match, nullptr, nullptr, true);
            suffixStart = static_cast<std::size_t>(match.position() + match.length());
        }
        result += text.substr(suffixStart);
        return result;
    }

    const FoldedText folded = FoldWithIndexMap(text);
    std::wstring result;
    std::size_t suffixStart = 0;
    for (std::wsregex_iterator it(folded.text.begin(), folded.text.end(), regex.expression), end; it != end; ++it) {
        const auto& match = *it;
        const auto spans = MapMatchSpans(match, folded.origOffsets);
        const std::size_t matchStart = spans[0].position;
        const std::size_t matchEnd = matchStart + spans[0].length;
        if (matchStart >= suffixStart) {
            result.append(text, suffixStart, matchStart - suffixStart);
        }
        result += FormatReplacement(replacement, counter, nullptr, nullptr, &text, &spans, evaluateCounters);
        suffixStart = matchEnd;
    }
    if (suffixStart <= text.size()) {
        result.append(text, suffixStart, text.size() - suffixStart);
    }
    return result;
}

CollectResult CollectOperations(
    const std::wstring& folderText,
    const std::wstring& pattern,
    const std::wstring& replacement,
    bool useRegex,
    bool ignoreCase,
    std::size_t maxOperations
) {
    CollectResult result;

    const std::wstring folder = Trim(folderText);
    const bool hasPattern = !pattern.empty();
    bool hasCounter = false;
    FormatReplacement(replacement, 1, &hasCounter);

    if (folder.empty()) {
        result.status = L"Укажите папку.";
        return result;
    }

    fs::path folderPath(folder);
    std::error_code ec;
    if (!fs::exists(folderPath, ec) || !fs::is_directory(folderPath, ec)) {
        result.status = L"Папка не найдена.";
        return result;
    }

    std::optional<CompiledRegex> regexPattern;
    if (hasPattern && useRegex) {
        regexPattern = CompileRegex(pattern, ignoreCase);
        if (!regexPattern) {
            result.regexInvalid = true;
            result.status = L"Ошибка regex: некорректный шаблон.";
            return result;
        }
    }

    std::vector<EntryInfo> entries;
    for (fs::directory_iterator it(folderPath, ec), end; it != end; it.increment(ec)) {
        if (ec) {
            result.status = L"Не удалось прочитать содержимое папки.";
            return result;
        }

        std::error_code typeEc;
        const bool isDirectory = it->is_directory(typeEc);
        if (typeEc) {
            continue;
        }

        const bool isRegularFile = it->is_regular_file(typeEc);
        if (typeEc) {
            continue;
        }

        if (!isRegularFile && !isDirectory) {
            continue;
        }

        entries.push_back({ it->path().filename().wstring(), isDirectory });
    }

    std::sort(entries.begin(), entries.end(), [](const EntryInfo& left, const EntryInfo& right) {
        const int compareResult = StrCmpLogicalW(left.name.c_str(), right.name.c_str());
        if (compareResult != 0) {
            return compareResult < 0;
        }
        return left.name < right.name;
    });

    std::vector<RenameOperation> allOps;
    allOps.reserve(entries.size());

    auto finalize = [&]() {
        result.totalCount = allOps.size();

        std::map<std::wstring, std::size_t> targetCounts;
        std::set<std::wstring> movingOldKeys;
        for (const auto& op : allOps) {
            if (op.oldPath != op.newPath) {
                ++targetCounts[PathKey(op.newPath)];
                movingOldKeys.insert(PathKey(op.oldPath));
            }
        }

        for (auto& op : allOps) {
            if (op.oldPath == op.newPath) {
                op.status = OperationStatus::Unchanged;
                continue;
            }
            ++result.changedCount;
            const std::wstring newKey = PathKey(op.newPath);
            if (targetCounts[newKey] > 1) {
                op.status = OperationStatus::DuplicateTarget;
                ++result.conflictCount;
            } else {
                std::error_code existsEc;
                if (fs::exists(op.newPath, existsEc) && movingOldKeys.find(newKey) == movingOldKeys.end()) {
                    op.status = OperationStatus::ExistingConflict;
                    ++result.conflictCount;
                } else {
                    op.status = OperationStatus::WillRename;
                }
            }
        }

        const std::size_t keepCount = (maxOperations == 0) ? allOps.size() : (std::min)(allOps.size(), maxOperations);
        result.operations.assign(
            std::make_move_iterator(allOps.begin()),
            std::make_move_iterator(allOps.begin() + static_cast<std::ptrdiff_t>(keepCount))
        );
    };

    if (hasPattern) {
        for (const EntryInfo& entry : entries) {
            const std::wstring& name = entry.name;
            std::wstring newName;
            const std::size_t itemNumber = allOps.size() + 1;
            const std::wstring itemReplacement = FormatReplacement(replacement, itemNumber);

            if (useRegex) {
                if (!RegexSearch(name, *regexPattern)) {
                    continue;
                }
                newName = RegexReplace(name, *regexPattern, replacement, itemNumber, hasCounter);
            } else {
                if (ignoreCase) {
                    if (FindCaseInsensitive(name, pattern) == std::wstring::npos) {
                        continue;
                    }
                    newName = ReplaceAllCaseInsensitive(name, pattern, itemReplacement);
                } else {
                    if (name.find(pattern) == std::wstring::npos) {
                        continue;
                    }
                    newName = ReplaceAll(name, pattern, itemReplacement);
                }
            }

            allOps.push_back({
                folderPath / name,
                folderPath / newName,
                name,
                newName,
                entry.isDirectory,
                OperationStatus::Unchanged
            });
        }

        finalize();
        result.status = L"Найдено совпадений: " + std::to_wstring(result.totalCount);
        return result;
    }

    const bool isPrefixMode = !replacement.empty() && replacement.front() == L'<';
    const bool isSuffixMode = !replacement.empty() && replacement.front() == L'>';

    if (isPrefixMode || isSuffixMode || hasCounter) {
        for (const EntryInfo& entry : entries) {
            const std::wstring& name = entry.name;
            std::wstring newName;
            const std::wstring itemReplacement = FormatReplacement(replacement, allOps.size() + 1);
            if (isPrefixMode) {
                newName = itemReplacement.substr(1) + name;
            } else {
                const std::wstring text = isSuffixMode ? itemReplacement.substr(1) : itemReplacement;
                if (entry.isDirectory) {
                    newName = (isSuffixMode ? name : L"") + text;
                } else {
                    const fs::path filePath(name);
                    const std::wstring stem = filePath.stem().wstring();
                    const std::wstring ext = filePath.extension().wstring();
                    newName = (isSuffixMode ? stem : L"") + text + ext;
                }
            }

            allOps.push_back({
                folderPath / name,
                folderPath / newName,
                name,
                newName,
                entry.isDirectory,
                OperationStatus::Unchanged
            });
        }

        finalize();
        result.status = L"Паттерн пустой: массовый режим, элементов: " + std::to_wstring(result.totalCount);
        return result;
    }

    for (const EntryInfo& entry : entries) {
        const std::wstring& name = entry.name;
        allOps.push_back({
            folderPath / name,
            folderPath / name,
            name,
            name,
            entry.isDirectory,
            OperationStatus::Unchanged
        });
    }

    finalize();
    result.status = L"Паттерн пустой: показаны все элементы (" + std::to_wstring(result.totalCount) + L")";
    return result;
}

ExecuteResult ExecuteRename(const std::vector<RenameOperation>& operations) {
    std::vector<RenameOperation> toRename;
    toRename.reserve(operations.size());
    for (const RenameOperation& operation : operations) {
        if (operation.oldPath != operation.newPath) {
            toRename.push_back(operation);
        }
    }

    if (toRename.empty()) {
        return { ExecuteStatus::NoChanges, L"Изменений нет: имена уже соответствуют шаблону.", 0 };
    }

    std::set<std::wstring> uniqueNewPaths;
    for (const RenameOperation& operation : toRename) {
        const std::wstring key = PathKey(operation.newPath);
        if (!uniqueNewPaths.insert(key).second) {
            return { ExecuteStatus::Error, L"После замены есть дублирующиеся имена.", 0 };
        }
    }

    std::set<std::wstring> oldPathKeys;
    for (const RenameOperation& operation : toRename) {
        oldPathKeys.insert(PathKey(operation.oldPath));
    }

    std::vector<fs::path> conflicts;
    for (const RenameOperation& operation : toRename) {
        std::error_code existsEc;
        if (fs::exists(operation.newPath, existsEc) && oldPathKeys.find(PathKey(operation.newPath)) == oldPathKeys.end()) {
            conflicts.push_back(operation.newPath);
        }
    }

    if (!conflicts.empty()) {
        std::wstring message = L"Эти элементы уже существуют:\n";
        const std::size_t shown = (std::min)(conflicts.size(), static_cast<std::size_t>(10));
        for (std::size_t index = 0; index < shown; ++index) {
            message += conflicts[index].filename().wstring();
            if (index + 1 < shown) {
                message += L"\n";
            }
        }

        return { ExecuteStatus::Error, message, 0 };
    }

    struct TempMapping {
        fs::path tempPath;
        fs::path oldPath;
        fs::path targetPath;
    };

    std::vector<TempMapping> tempMapping;
    tempMapping.reserve(toRename.size());

    std::wstring errorMessage;
    bool failed = false;

    for (const RenameOperation& operation : toRename) {
        const fs::path tempPath = fs::path(operation.oldPath.wstring() + MakeTempSuffix());

        std::error_code renameEc;
        fs::rename(operation.oldPath, tempPath, renameEc);
        if (renameEc) {
            failed = true;
            errorMessage = L"Не удалось переименовать временный файл: " + operation.oldName;
            break;
        }

        tempMapping.push_back({ tempPath, operation.oldPath, operation.newPath });
    }

    if (!failed) {
        for (const TempMapping& mapping : tempMapping) {
            std::error_code renameEc;
            fs::rename(mapping.tempPath, mapping.targetPath, renameEc);
            if (renameEc) {
                failed = true;
                errorMessage = L"Не удалось завершить переименование: " + mapping.targetPath.filename().wstring();
                break;
            }
        }
    }

    if (failed) {
        bool rollbackFailed = false;

        for (auto it = tempMapping.rbegin(); it != tempMapping.rend(); ++it) {
            const TempMapping& mapping = *it;
            std::error_code targetExistsEc;
            const bool targetExists = fs::exists(mapping.targetPath, targetExistsEc);
            std::error_code tempExistsEc;
            const bool tempExists = fs::exists(mapping.tempPath, tempExistsEc);
            if (targetExists && !tempExists) {
                std::error_code rollbackEc;
                fs::rename(mapping.targetPath, mapping.tempPath, rollbackEc);
                if (rollbackEc) {
                    rollbackFailed = true;
                }
            }
        }

        for (auto it = tempMapping.rbegin(); it != tempMapping.rend(); ++it) {
            const TempMapping& mapping = *it;
            std::error_code existsEc;
            if (fs::exists(mapping.tempPath, existsEc)) {
                std::error_code rollbackEc;
                fs::rename(mapping.tempPath, mapping.oldPath, rollbackEc);
                if (rollbackEc) {
                    rollbackFailed = true;
                }
            }
        }

        if (rollbackFailed) {
            errorMessage += L" Rollback was only partially completed.";
        }

        return { ExecuteStatus::Error, errorMessage, 0 };
    }

    return { ExecuteStatus::Success, L"", toRename.size() };
}

} // namespace RenamerCore
