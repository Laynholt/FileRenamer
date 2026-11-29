#include "RenameSuggestions.h"

#include <algorithm>
#include <cwctype>
#include <filesystem>
#include <map>
#include <set>

namespace RenamerCore {
namespace {

constexpr const wchar_t* EXT_GROUP = LR"((\.(?!download$|part$|crdownload$|tmp$)[^.]+)$)";
constexpr const wchar_t* OPT_ID_TAG = LR"((?:\s*\[[A-Za-z0-9_-]{6,16}\])?)";
constexpr const wchar_t* STRICT_ID_CLEANUP =
    LR"(\s*\[(?=[A-Za-z0-9_-]{6,16}\])(?=[A-Za-z0-9_-]*[A-Za-z])(?=[A-Za-z0-9_-]*[0-9])[A-Za-z0-9_-]{6,16}\](?=\.(?!download$|part$|crdownload$|tmp$)[^.]+$))";

enum class SlotKind {
    None,
    LeadingBracket,
    TrailingBracket,
    KeywordNumber,
    TrailingNumber,
    TrailingParens
};

enum class PriorityRank {
    TitleCluster = 0,
    SeasonEpisode = 1,
    BracketNumber = 2,
    TrailingNumber = 3,
    IdCleanup = 4,
    InferredSkeleton = 5,
    GenericCleanup = 6
};

struct RankedSuggestion {
    RenameSuggestion suggestion;
    PriorityRank rank = PriorityRank::GenericCleanup;
    size_t order = 0;
};

std::wstring EscapeRegex(const std::wstring& text) {
    std::wstring escaped;
    escaped.reserve(text.size() + 8);
    for (wchar_t ch : text) {
        if (std::wstring(L"\\^$.|?*+()[]{}").find(ch) != std::wstring::npos) {
            escaped += L'\\';
        }
        escaped += ch;
    }
    return escaped;
}

bool IsSeparator(wchar_t ch) {
    return ch == L' ' || ch == L'.' || ch == L'_' || ch == L'-';
}

bool IsIncompleteDownload(const std::wstring& extension) {
    const std::wstring lower = ToLowerCopy(extension);
    return lower == L".download" || lower == L".part" || lower == L".crdownload" || lower == L".tmp";
}

bool IsVideoIdToken(const std::wstring& inner) {
    if (inner.size() < 6 || inner.size() > 16) return false;
    bool hasLetter = false;
    bool hasDigit = false;
    for (wchar_t ch : inner) {
        if ((ch >= L'A' && ch <= L'Z') || (ch >= L'a' && ch <= L'z')) {
            hasLetter = true;
        } else if (ch >= L'0' && ch <= L'9') {
            hasDigit = true;
        } else if (ch != L'_' && ch != L'-') {
            return false;
        }
    }
    return hasLetter && hasDigit;
}

bool IsNumberOrRange(const std::wstring& text, bool* isRange = nullptr) {
    if (text.empty()) return false;
    size_t dashPos = std::wstring::npos;
    for (size_t i = 0; i < text.size(); ++i) {
        if (text[i] == L'-') {
            if (dashPos != std::wstring::npos || i == 0 || i + 1 == text.size()) return false;
            dashPos = i;
        } else if (text[i] < L'0' || text[i] > L'9') {
            return false;
        }
    }
    if (isRange) *isRange = (dashPos != std::wstring::npos);
    return true;
}

std::wstring TrimTrailingSeparators(const std::wstring& text, const wchar_t* extra = L"") {
    size_t begin = 0;
    while (begin < text.size() && (std::iswspace(text[begin]) || text[begin] == L'_' || text[begin] == L'-')) {
        ++begin;
    }
    size_t end = text.size();
    const std::wstring extraChars(extra);
    while (end > begin && (std::iswspace(text[end - 1]) || text[end - 1] == L'_' ||
           text[end - 1] == L'-' || extraChars.find(text[end - 1]) != std::wstring::npos)) {
        --end;
    }
    return text.substr(begin, end - begin);
}

std::wstring CollapseSeparators(const std::wstring& text) {
    std::wstring out;
    out.reserve(text.size());
    bool prevSep = false;
    for (wchar_t ch : text) {
        if (IsSeparator(ch)) {
            if (!prevSep && !out.empty()) {
                out.push_back(L' ');
                prevSep = true;
            }
        } else {
            out.push_back(ch);
            prevSep = false;
        }
    }
    if (!out.empty() && out.back() == L' ') out.pop_back();
    return out;
}

std::wstring TitleToRegex(const std::wstring& rawTitle) {
    std::wstring pattern;
    pattern.reserve(rawTitle.size() * 2);
    for (size_t i = 0; i < rawTitle.size();) {
        if (IsSeparator(rawTitle[i])) {
            do { ++i; } while (i < rawTitle.size() && IsSeparator(rawTitle[i]));
            pattern += L"[ ._-]+";
        } else {
            pattern += EscapeRegex(rawTitle.substr(i++, 1));
        }
    }
    return pattern;
}

std::wstring TruncateDisplay(const std::wstring& text, size_t maxLen) {
    if (text.size() <= maxLen) return text;
    return text.substr(0, maxLen - 1) + L"…";
}

struct ParsedEntry {
    size_t entryIndex = 0;
    bool isDirectory = false;
    bool isIncompleteDownload = false;
    bool hasTrailingId = false;
    bool hasRange = false;
    SlotKind slot = SlotKind::None;
    std::wstring rawTitle;
    std::wstring normalizedTitle;
    std::wstring rawKeyword;
    std::wstring keyword;
    std::wstring extension;
};

ParsedEntry ParseEntry(const RenameOperation& entry, size_t index) {
    ParsedEntry parsed;
    parsed.entryIndex = index;
    parsed.isDirectory = entry.isDirectory;

    const std::filesystem::path path(entry.oldName);
    std::wstring stem = entry.isDirectory ? entry.oldName : path.stem().wstring();
    parsed.extension = entry.isDirectory ? L"" : path.extension().wstring();
    parsed.isIncompleteDownload = !entry.isDirectory && IsIncompleteDownload(parsed.extension);
    if (parsed.isIncompleteDownload) {
        return parsed;
    }

    // Strip trailing [video_id] if present (e.g. [79725d87], [dQw4w9WgXcQ]).
    while (!stem.empty() && stem.back() == L']') {
        const size_t open = stem.rfind(L'[');
        if (open == std::wstring::npos) break;
        const std::wstring inner = stem.substr(open + 1, stem.size() - open - 2);
        if (!IsVideoIdToken(inner)) break;
        parsed.hasTrailingId = true;
        stem.resize(open);
        while (!stem.empty() && std::iswspace(stem.back())) stem.pop_back();
    }

    // 1. Leading bracket number/range: [9]Title or [3] Title
    if (!stem.empty() && stem.front() == L'[') {
        const size_t close = stem.find(L']');
        if (close != std::wstring::npos && close > 1) {
            const std::wstring inner = stem.substr(1, close - 1);
            bool isRange = false;
            if (IsNumberOrRange(inner, &isRange)) {
                std::wstring rest = stem.substr(close + 1);
                while (!rest.empty() && std::iswspace(rest.front())) rest.erase(rest.begin());
                if (!rest.empty()) {
                    parsed.slot = SlotKind::LeadingBracket;
                    parsed.hasRange = isRange;
                    parsed.rawTitle = TrimTrailingSeparators(rest);
                    parsed.normalizedTitle = ToLowerCopy(CollapseSeparators(parsed.rawTitle));
                    return parsed;
                }
            }
        }
    }

    // 2. Trailing bracket number/range: Title [14] or Title [1-20]
    if (!stem.empty() && stem.back() == L']') {
        const size_t open = stem.rfind(L'[');
        if (open != std::wstring::npos && open > 0) {
            const std::wstring inner = stem.substr(open + 1, stem.size() - open - 2);
            bool isRange = false;
            if (IsNumberOrRange(inner, &isRange)) {
                std::wstring title = TrimTrailingSeparators(stem.substr(0, open));
                if (!title.empty()) {
                    parsed.slot = SlotKind::TrailingBracket;
                    parsed.hasRange = isRange;
                    parsed.rawTitle = title;
                    parsed.normalizedTitle = ToLowerCopy(CollapseSeparators(title));
                    return parsed;
                }
            }
        }
    }

    // 3. Explicit keyword + number near end (часть 2, ч. 2, серия 5, глава 10, ep 3, part 4)
    static const auto keywordRegex = CompileRegex(
        LR"(^(.*?)[ ._\-!,:]+(часть|ч\.?|серия|сер\.?|эпизод|эп\.?|глава|гл\.?|выпуск|ep\.?|episode|part|pt\.?)\s*[#№]?\s*([0-9]+(?:-[0-9]+)?)$)",
        true);
    if (keywordRegex) {
        std::vector<RegexMatchSpan> groups;
        if (RegexSearch(stem, *keywordRegex, &groups) && groups.size() >= 4 &&
            groups[1].matched && groups[2].matched && groups[3].matched) {
            const std::wstring title = stem.substr(groups[1].position, groups[1].length);
            const std::wstring kw = stem.substr(groups[2].position, groups[2].length);
            const std::wstring num = stem.substr(groups[3].position, groups[3].length);
            if (!title.empty()) {
                parsed.slot = SlotKind::KeywordNumber;
                parsed.hasRange = num.find(L'-') != std::wstring::npos;
                parsed.rawKeyword = kw;
                parsed.keyword = ToLowerCopy(kw);
                parsed.rawTitle = title;
                parsed.normalizedTitle = ToLowerCopy(CollapseSeparators(title));
                return parsed;
            }
        }
    }

    // 4. Trailing parentheses number: Title (14)
    if (!stem.empty() && stem.back() == L')') {
        const size_t open = stem.rfind(L'(');
        if (open != std::wstring::npos && open > 0) {
            const std::wstring inner = stem.substr(open + 1, stem.size() - open - 2);
            bool isRange = false;
            if (IsNumberOrRange(inner, &isRange)) {
                std::wstring title = stem.substr(0, open);
                while (!title.empty() && std::iswspace(title.back())) title.pop_back();
                if (!title.empty()) {
                    parsed.slot = SlotKind::TrailingParens;
                    parsed.hasRange = isRange;
                    parsed.rawTitle = title;
                    parsed.normalizedTitle = ToLowerCopy(CollapseSeparators(title));
                    return parsed;
                }
            }
        }
    }

    // 5. Trailing standalone number after separator/punctuation: Title! 5, Title_12, Title 14
    size_t numEnd = stem.size();
    size_t numStart = numEnd;
    while (numStart > 0 && stem[numStart - 1] >= L'0' && stem[numStart - 1] <= L'9') {
        --numStart;
    }
    if (numStart < numEnd && numStart > 0) {
        size_t sepStart = numStart;
        while (sepStart > 0 && std::wstring(L" ._-!#№").find(stem[sepStart - 1]) != std::wstring::npos) {
            --sepStart;
        }
        if (sepStart < numStart && sepStart > 0) {
            const std::wstring title = stem.substr(0, sepStart);
            if (!title.empty()) {
                parsed.slot = SlotKind::TrailingNumber;
                parsed.rawTitle = title;
                parsed.normalizedTitle = ToLowerCopy(CollapseSeparators(title));
                return parsed;
            }
        }
    }

    parsed.rawTitle = TrimTrailingSeparators(stem);
    parsed.normalizedTitle = ToLowerCopy(CollapseSeparators(parsed.rawTitle));
    return parsed;
}

bool Measure(RenameSuggestion& suggestion, const std::vector<RenameOperation>& entries, bool ignoreCase) {
    const auto compiled = CompileRegex(suggestion.pattern, ignoreCase || suggestion.requiresIgnoreCase);
    if (!compiled) return false;
    suggestion.totalCount = entries.size();
    suggestion.matchCount = 0;
    suggestion.exampleBefore.clear();
    suggestion.exampleAfter.clear();
    suggestion.unmatchedExample.clear();

    const bool hasCounter = suggestion.replacement.find(L"{n") != std::wstring::npos;
    for (const auto& entry : entries) {
        if (RegexSearch(entry.oldName, *compiled)) {
            ++suggestion.matchCount;
            if (suggestion.exampleBefore.empty()) {
                suggestion.exampleBefore = entry.oldName;
                suggestion.exampleAfter = RegexReplace(entry.oldName, *compiled, suggestion.replacement,
                                                       suggestion.matchCount, hasCounter);
            }
        } else if (suggestion.unmatchedExample.empty()) {
            suggestion.unmatchedExample = entry.oldName;
        }
    }
    return suggestion.matchCount != 0;
}

const wchar_t* SlotLabel(SlotKind kind) {
    switch (kind) {
    case SlotKind::LeadingBracket: return L" [номер] в начале";
    case SlotKind::TrailingBracket: return L" [номер]";
    case SlotKind::KeywordNumber: return L" (серия/часть)";
    case SlotKind::TrailingNumber: return L" (номер)";
    case SlotKind::TrailingParens: return L" (номер)";
    default: return L"";
    }
}

} // namespace

std::vector<RenameSuggestion> SuggestPatterns(const std::vector<RenameOperation>& entries, bool ignoreCase) {
    std::vector<RenameSuggestion> result;
    if (entries.empty()) return result;

    std::vector<RankedSuggestion> candidates;
    std::set<std::pair<std::wstring, std::wstring>> seenPairs;
    size_t orderCounter = 0;

    auto addCandidate = [&](RenameSuggestion s, PriorityRank rank) {
        if (!seenPairs.insert({ s.pattern, s.replacement }).second) return;
        if (Measure(s, entries, ignoreCase)) {
            candidates.push_back({ std::move(s), rank, orderCounter++ });
        }
    };

    // Parse entries for smart title-block clustering (bounded for speed, measured on all entries).
    const size_t scanLimit = (std::min)(entries.size(), static_cast<size_t>(256));
    std::vector<ParsedEntry> parsedEntries;
    parsedEntries.reserve(scanLimit);
    bool folderHasAnyId = false;
    size_t validCount = 0;

    for (size_t i = 0; i < scanLimit; ++i) {
        if (entries[i].oldName.size() > 300) continue;
        ParsedEntry p = ParseEntry(entries[i], i);
        if (p.isIncompleteDownload) continue;
        ++validCount;
        if (p.hasTrailingId) folderHasAnyId = true;
        parsedEntries.push_back(std::move(p));
    }

    struct TitleKey {
        std::wstring normalizedTitle;
        bool isDirectory;

        bool operator<(const TitleKey& other) const {
            if (normalizedTitle != other.normalizedTitle) return normalizedTitle < other.normalizedTitle;
            return isDirectory < other.isDirectory;
        }
    };

    std::map<TitleKey, std::vector<const ParsedEntry*>> titleGroups;
    for (const auto& p : parsedEntries) {
        if (p.normalizedTitle.empty()) continue;
        titleGroups[{ p.normalizedTitle, p.isDirectory }].push_back(&p);
    }

    size_t singleClustersAdded = 0;
    auto isTrailingStyle = [](SlotKind k) {
        return k == SlotKind::TrailingBracket || k == SlotKind::TrailingParens || k == SlotKind::TrailingNumber;
    };

    auto emitNumberedCluster = [&](const std::vector<const ParsedEntry*>& members, bool isDirectory,
                                   SlotKind uniformSlot, bool mixedTrailing) {
        if (members.empty()) return;
        const bool isSingle = (members.size() < 2);
        const bool worthySingle = !isDirectory && singleClustersAdded < 4 &&
            (members.front()->hasTrailingId || members.front()->rawTitle.size() >= 18 || validCount <= 4);
        if (isSingle && !worthySingle) return;
        if (isSingle) ++singleClustersAdded;

        bool hasMixedCase = false;
        bool hasRange = false;
        bool clusterHasId = folderHasAnyId;
        const std::wstring firstCollapsed = CollapseSeparators(members.front()->rawTitle);
        for (const auto* m : members) {
            if (CollapseSeparators(m->rawTitle) != firstCollapsed) hasMixedCase = true;
            if (m->rawKeyword != members.front()->rawKeyword) hasMixedCase = true;
            if (m->hasRange) hasRange = true;
            if (m->hasTrailingId) clusterHasId = true;
        }

        const std::wstring numGroup = hasRange ? L"([0-9]+(?:-[0-9]+)?)" : L"([0-9]+)";
        const std::wstring titleRegex = TitleToRegex(members.front()->rawTitle);
        const std::wstring idPart = clusterHasId ? OPT_ID_TAG : L"";
        const std::wstring extPart = isDirectory ? L"$" : EXT_GROUP;

        RenameSuggestion s;
        s.title = L"Блок: «" + TruncateDisplay(firstCollapsed, 38) + L"»" +
                  (mixedTrailing ? L" (номер)" : SlotLabel(uniformSlot));
        s.requiresIgnoreCase = !ignoreCase && hasMixedCase;

        if (mixedTrailing) {
            s.pattern = L"^" + titleRegex + L"[ ._\\-!#№]*[\\[\\(]?" + numGroup + L"[\\]\\)]?" + idPart + extPart;
        } else {
            switch (uniformSlot) {
            case SlotKind::LeadingBracket:
                s.pattern = L"^\\[" + numGroup + L"\\][ ._-]*" + titleRegex + idPart + extPart;
                break;
            case SlotKind::TrailingBracket:
                s.pattern = L"^" + titleRegex + L"[ ._-]*\\[" + numGroup + L"\\]" + idPart + extPart;
                break;
            case SlotKind::KeywordNumber:
                s.pattern = L"^" + titleRegex + L"[ ._\\-!,:]+(?:" + EscapeRegex(members.front()->rawKeyword) +
                            L")\\s*[#№]?\\s*" + numGroup + idPart + extPart;
                break;
            case SlotKind::TrailingParens:
                s.pattern = L"^" + titleRegex + L"[ ._-]*\\(" + numGroup + L"\\)" + idPart + extPart;
                break;
            case SlotKind::TrailingNumber:
                s.pattern = L"^" + titleRegex + L"[ ._\\-!#№]+" + numGroup + idPart + extPart;
                break;
            case SlotKind::None:
                return;
            }
        }

        if (isDirectory) {
            s.groups = { L"Номер" };
            s.replacement = L"Название $1";
        } else {
            s.groups = { L"Номер", L"Расширение" };
            s.replacement = L"Название $1$2";
        }

        s.description = L"Группа файлов с общим заголовком. $1 — номер серии";
        if (!isDirectory) s.description += L", $2 — расширение";
        if (clusterHasId) s.description += L". Случайный [ID] в конце удаляется автоматически";
        if (s.requiresIgnoreCase) s.description += L". Автоматически включит «Игнорировать регистр»";
        s.description += L". Замените слово «Название» своим.";

        addCandidate(std::move(s), PriorityRank::TitleCluster);
    };

    for (const auto& [key, members] : titleGroups) {
        std::vector<const ParsedEntry*> numbered;
        std::vector<const ParsedEntry*> unnumbered;
        for (const auto* m : members) {
            if (m->slot == SlotKind::None) unnumbered.push_back(m);
            else numbered.push_back(m);
        }

        if (!numbered.empty()) {
            bool allSameSlot = true;
            bool allTrailing = true;
            const SlotKind firstSlot = numbered.front()->slot;
            const std::wstring firstKw = numbered.front()->keyword;
            for (const auto* m : numbered) {
                if (m->slot != firstSlot || m->keyword != firstKw) allSameSlot = false;
                if (!isTrailingStyle(m->slot)) allTrailing = false;
            }

            if (allSameSlot) {
                emitNumberedCluster(numbered, key.isDirectory, firstSlot, false);
            } else if (allTrailing) {
                emitNumberedCluster(numbered, key.isDirectory, SlotKind::None, true);
            } else {
                std::map<std::pair<SlotKind, std::wstring>, std::vector<const ParsedEntry*>> sub;
                for (const auto* m : numbered) sub[{ m->slot, m->keyword }].push_back(m);
                for (const auto& [sk, subMembers] : sub) {
                    emitNumberedCluster(subMembers, key.isDirectory, sk.first, false);
                }
            }
        }

        if (!unnumbered.empty() && !key.isDirectory) {
            const bool isSingle = (unnumbered.size() < 2);
            const bool worthySingle = singleClustersAdded < 4 &&
                (unnumbered.front()->hasTrailingId || unnumbered.front()->rawTitle.size() >= 18);
            if (!isSingle || worthySingle) {
                if (isSingle) ++singleClustersAdded;
                bool hasMixedCase = false;
                bool clusterHasId = folderHasAnyId;
                const std::wstring firstCollapsed = CollapseSeparators(unnumbered.front()->rawTitle);
                for (const auto* m : unnumbered) {
                    if (CollapseSeparators(m->rawTitle) != firstCollapsed) hasMixedCase = true;
                    if (m->hasTrailingId) clusterHasId = true;
                }

                const std::wstring titleRegex = TitleToRegex(unnumbered.front()->rawTitle);
                const std::wstring idPart = clusterHasId ? OPT_ID_TAG : L"";
                const std::wstring basePattern = L"^" + titleRegex + idPart + EXT_GROUP;
                const std::wstring shortTitle = TruncateDisplay(firstCollapsed, 36);

                if (unnumbered.size() == 1) {
                    RenameSuggestion noNum;
                    noNum.title = L"Блок: «" + shortTitle + L"» (без номера)";
                    noNum.pattern = basePattern;
                    noNum.replacement = L"Название$1";
                    noNum.groups = { L"Расширение" };
                    noNum.requiresIgnoreCase = !ignoreCase && hasMixedCase;
                    noNum.description = L"Заменяет длинное название целиком (удобно для сборника без номера), сохраняя расширение $1 и убирая [ID]. Введите короткое имя вместо «Название».";
                    addCandidate(std::move(noNum), PriorityRank::TitleCluster);

                    RenameSuggestion ep01;
                    ep01.title = L"Блок: «" + shortTitle + L"» (1-я серия: 01)";
                    ep01.pattern = basePattern;
                    ep01.replacement = L"Название 01$1";
                    ep01.groups = { L"Расширение" };
                    ep01.requiresIgnoreCase = !ignoreCase && hasMixedCase;
                    ep01.description = L"Заменяет длинное название и подставляет номер первой серии 01, сохраняя расширение $1 и убирая [ID]. Введите короткое имя вместо «Название».";
                    addCandidate(std::move(ep01), PriorityRank::TitleCluster);
                } else {
                    RenameSuggestion multi;
                    multi.title = L"Блок: «" + shortTitle + L"» (счётчик)";
                    multi.pattern = basePattern;
                    multi.replacement = L"Название {n}$1";
                    multi.groups = { L"Расширение" };
                    multi.requiresIgnoreCase = !ignoreCase && hasMixedCase;
                    multi.description = L"Заменяет длинное название на короткое со счётчиком {n}, сохраняя расширение $1 и убирая [ID].";
                    addCandidate(std::move(multi), PriorityRank::TitleCluster);
                }
            }
        }
    }

    // Standard season/episode and structural patterns (exclude incomplete downloads, strip optional [ID]).
    const std::vector<std::wstring> episodeGroups = { L"Название", L"Номер сезона", L"Номер серии", L"Расширение" };
    auto addStatic = [&](std::wstring title, std::wstring pattern, std::wstring replacement,
                         std::wstring description, std::vector<std::wstring> groups, PriorityRank rank) {
        RenameSuggestion s;
        s.title = std::move(title);
        s.pattern = std::move(pattern);
        s.replacement = std::move(replacement);
        s.description = std::move(description);
        s.groups = std::move(groups);
        addCandidate(std::move(s), rank);
    };

    addStatic(L"Сезон и серия: S02E03",
        std::wstring(LR"(^(.*?)[ ._-]*[sS]([0-9]{1,3})[ ._-]*[eE]([0-9]{1,4})(?:[ ._-].*)?)") + EXT_GROUP,
        L"Название — сезон $2, серия $3$4",
        L"$2 — сезон, $3 — серия, $4 — расширение. Убирает качество и прочий хвост. Замените слово «Название» своим.",
        episodeGroups, PriorityRank::SeasonEpisode);

    addStatic(L"Сезон и серия: 2x03",
        std::wstring(LR"(^(.*?)[ ._-]*([0-9]{1,3})[xX]([0-9]{1,4})(?:[ ._-].*)?)") + EXT_GROUP,
        L"Название — сезон $2, серия $3$4",
        L"$2 — сезон, $3 — серия, $4 — расширение. Убирает хвост после номера серии. Замените слово «Название» своим.",
        episodeGroups, PriorityRank::SeasonEpisode);

    addStatic(L"Номер в скобках в конце: … [14]",
        std::wstring(LR"(^(.*?)\s*\[([0-9]+(?:-[0-9]+)?)\])") + OPT_ID_TAG + EXT_GROUP,
        L"Название $2$3",
        L"$2 — номер/диапазон в квадратных скобках в конце, $3 — расширение. Автоматически убирает [ID] в конце. Замените слово «Название» своим.",
        { L"Название", L"Номер", L"Расширение" }, PriorityRank::BracketNumber);

    addStatic(L"Номер в скобках в начале: [14]…",
        std::wstring(LR"(^\[([0-9]+(?:-[0-9]+)?)\][ ._-]*(.*?))") + OPT_ID_TAG + EXT_GROUP,
        L"Название $1$3",
        L"$1 — номер в квадратных скобках в начале (слитно или через пробел), $3 — расширение. Автоматически убирает [ID] в конце. Замените слово «Название» своим.",
        { L"Номер", L"Название", L"Расширение" }, PriorityRank::BracketNumber);

    addStatic(L"Номер в круглых скобках: … (14)",
        std::wstring(LR"(^(.*?)[ ._-]*\(([0-9]+(?:-[0-9]+)?)\))") + OPT_ID_TAG + EXT_GROUP,
        L"Название $2$3",
        L"$2 — номер в круглых скобках в конце, $3 — расширение. Автоматически убирает [ID] в конце. Замените слово «Название» своим.",
        { L"Название", L"Номер", L"Расширение" }, PriorityRank::BracketNumber);

    addStatic(L"Номер в конце имени",
        std::wstring(LR"(^(.*?)[ ._\-!#№]+([0-9]+))") + OPT_ID_TAG + EXT_GROUP,
        L"Название $2$3",
        L"$2 — номер в конце имени, $3 — расширение. Сохраняет номер и убирает опциональный [ID]. Замените слово «Название» своим.",
        { L"Название", L"Номер", L"Расширение" }, PriorityRank::TrailingNumber);

    addStatic(L"Убрать [ID] в конце",
        STRICT_ID_CLEANUP,
        L"",
        L"Удаляет случайный идентификатор ролика в скобках (например, [79725d87]) перед расширением, не трогая номера серий [14] и годы [2024].",
        {}, PriorityRank::IdCleanup);

    // Fallback digit-skeleton inference for multi-number structures not covered by single-slot clusters.
    std::set<std::wstring> skeletonSeen;
    size_t skeletonAdded = 0;
    for (size_t index = 0; index < entries.size() && index < 128 && skeletonAdded < 4; ++index) {
        const auto& entry = entries[index];
        if (entry.oldName.size() > 260) continue;
        const std::filesystem::path path(entry.oldName);
        const std::wstring stem = entry.isDirectory ? entry.oldName : path.stem().wstring();
        const std::wstring extension = entry.isDirectory ? L"" : path.extension().wstring();
        if (!entry.isDirectory && IsIncompleteDownload(extension)) continue;

        RenameSuggestion s;
        s.title = L"Общий шаблон: " + TruncateDisplay(stem, 40);
        s.pattern = L"^";
        s.replacement = L"Название";
        for (size_t i = 0; i < stem.size();) {
            if (stem[i] >= L'0' && stem[i] <= L'9') {
                do { ++i; } while (i < stem.size() && stem[i] >= L'0' && stem[i] <= L'9');
                s.pattern += L"([0-9]+)";
                s.groups.push_back(L"Число " + std::to_wstring(s.groups.size() + 1));
                s.replacement += L" $" + std::to_wstring(s.groups.size());
            } else if (IsSeparator(stem[i])) {
                do { ++i; } while (i < stem.size() && IsSeparator(stem[i]));
                s.pattern += L"[ ._-]+";
            } else {
                s.pattern += EscapeRegex(stem.substr(i++, 1));
            }
        }
        if (s.groups.size() < 2 || s.groups.size() > 4) continue;
        if (!extension.empty()) {
            s.pattern += L"(" + EscapeRegex(extension) + L")";
            s.groups.push_back(L"Расширение");
            s.replacement += L"$" + std::to_wstring(s.groups.size());
        }
        s.pattern += L"$";
        if (!skeletonSeen.insert(s.pattern).second) continue;
        s.description = L"Общий текст остаётся в паттерне, числа становятся группами $1, $2… В замене задайте своё название; числа и расширение сохраняются.";
        if (seenPairs.find({ s.pattern, s.replacement }) == seenPairs.end() && Measure(s, entries, ignoreCase) && s.matchCount >= 2) {
            seenPairs.insert({ s.pattern, s.replacement });
            candidates.push_back({ std::move(s), PriorityRank::InferredSkeleton, orderCounter++ });
            ++skeletonAdded;
        }
    }

    addStatic(L"Убрать текст в квадратных скобках", LR"([ _-]*\[[^\]\r\n]*\](?=\.)|\[[^\]\r\n]*\][ _-]*)", L"",
        L"Удаляет квадратные скобки вместе с содержимым и прилегающим пробелом. Точки и расширение сохраняются.",
        {}, PriorityRank::GenericCleanup);
    addStatic(L"Убрать номер в начале", LR"(^[0-9]+[ ._-]+)", L"",
        L"Удаляет начальный номер и следующий разделитель. Остальная часть имени остаётся прежней.",
        {}, PriorityRank::GenericCleanup);
    addStatic(L"Заменить разделители пробелом", LR"([_-]+| {2,})", L" ",
        L"Заменяет подчёркивания, дефисы и повторяющиеся пробелы одним пробелом. Точки сохраняются.",
        {}, PriorityRank::GenericCleanup);
    addStatic(L"Выделить числа", LR"(([0-9]+))", L"$1",
        L"Каждая последовательность цифр — группа $1. По умолчанию оставляет числа; измените замену, чтобы их заменить или удалить.",
        { L"Число" }, PriorityRank::GenericCleanup);

    // Sort primary rename patterns (blocks, episodes, ID cleanup) by matchCount DESC first,
    // keeping generic character-level cleanups (spaces/digits/brackets) below them so they
    // never bury real episode blocks.
    std::stable_sort(candidates.begin(), candidates.end(), [](const RankedSuggestion& a, const RankedSuggestion& b) {
        const bool aGeneric = (a.rank == PriorityRank::GenericCleanup);
        const bool bGeneric = (b.rank == PriorityRank::GenericCleanup);
        if (aGeneric != bGeneric) {
            return !aGeneric;
        }
        if (a.suggestion.matchCount != b.suggestion.matchCount) {
            return a.suggestion.matchCount > b.suggestion.matchCount;
        }
        if (a.rank != b.rank) {
            return static_cast<int>(a.rank) < static_cast<int>(b.rank);
        }
        return a.order < b.order;
    });

    const size_t limit = (std::min)(candidates.size(), static_cast<size_t>(14));
    result.reserve(limit);
    for (size_t i = 0; i < limit; ++i) {
        result.push_back(std::move(candidates[i].suggestion));
    }
    return result;
}

std::vector<RenameSuggestion> SuggestReplacements(const std::wstring& pattern, bool useRegex, bool ignoreCase,
    const std::vector<RenameOperation>& entries, const std::vector<std::wstring>& groupLabels) {
    std::vector<RenameSuggestion> result;

    auto addFullTemplate = [&](std::wstring title, std::wstring value, std::wstring description,
                               std::wstring exBefore = L"", std::wstring exAfter = L"") {
        RenameSuggestion s;
        s.title = std::move(title);
        s.replacement = std::move(value);
        s.description = std::move(description);
        s.exampleBefore = std::move(exBefore);
        s.exampleAfter = std::move(exAfter);
        s.replaceWholeField = true;
        result.push_back(std::move(s));
    };

    auto addToken = [&](const std::wstring& title, const std::wstring& value, const std::wstring& description,
                        std::wstring exBefore = L"", std::wstring exAfter = L"") {
        RenameSuggestion s;
        s.title = title + L" — " + value;
        s.replacement = value;
        s.description = description;
        s.exampleBefore = std::move(exBefore);
        s.exampleAfter = std::move(exAfter);
        s.replaceWholeField = false;
        result.push_back(std::move(s));
    };

    std::optional<CompiledRegex> compiled;
    const RenameOperation* matchedEntry = nullptr;
    std::vector<RegexMatchSpan> matchedGroups;

    if (useRegex && !pattern.empty()) {
        compiled = CompileRegex(pattern, ignoreCase);
        if (compiled) {
            for (const auto& entry : entries) {
                if (RegexSearch(entry.oldName, *compiled, &matchedGroups)) {
                    matchedEntry = &entry;
                    break;
                }
            }
        }
    }

    // 1. Ready-to-use templates first (full field replacement).
    if (compiled && compiled->markCount > 0) {
        size_t titleIdx = 0;
        size_t seasonIdx = 0;
        size_t episodeIdx = 0;
        size_t numberIdx = 0;
        size_t extIdx = 0;

        for (size_t i = 1; i <= compiled->markCount; ++i) {
            const std::wstring label = i <= groupLabels.size() ? groupLabels[i - 1] : L"";
            if (label == L"Название" && !titleIdx) titleIdx = i;
            else if (label == L"Номер сезона" && !seasonIdx) seasonIdx = i;
            else if (label == L"Номер серии" && !episodeIdx) episodeIdx = i;
            else if ((label == L"Номер" || label == L"Число" || label == L"Число 1") && !numberIdx) numberIdx = i;
            else if (label == L"Расширение" && !extIdx) extIdx = i;
        }

        // Heuristic fallback when user typed a custom regex without known group labels.
        if (!numberIdx && !seasonIdx && matchedEntry && matchedGroups.size() > 1) {
            for (size_t i = 1; i < matchedGroups.size(); ++i) {
                if (!matchedGroups[i].matched) continue;
                const std::wstring val = matchedEntry->oldName.substr(matchedGroups[i].position, matchedGroups[i].length);
                if (!extIdx && val.size() >= 2 && val.front() == L'.' && val.find(L' ') == std::wstring::npos) {
                    extIdx = i;
                } else if (!numberIdx && IsNumberOrRange(val)) {
                    numberIdx = i;
                }
            }
        }

        const std::wstring extTok = extIdx ? (L"$" + std::to_wstring(extIdx)) : L"";
        auto makePreview = [&](const std::wstring& tpl) -> std::pair<std::wstring, std::wstring> {
            if (!matchedEntry) return { L"", L"" };
            const bool hasCounter = tpl.find(L"{n") != std::wstring::npos;
            return { matchedEntry->oldName, RegexReplace(matchedEntry->oldName, *compiled, tpl, 1, hasCounter) };
        };

        if (seasonIdx && episodeIdx) {
            const std::wstring sTok = L"$" + std::to_wstring(seasonIdx);
            const std::wstring eTok = L"$" + std::to_wstring(episodeIdx);
            const std::wstring t1 = L"Название S" + sTok + L"E" + eTok + extTok;
            auto [b1, a1] = makePreview(t1);
            addFullTemplate(L"Короткое имя: S01E02", t1,
                L"Короткий компактный формат с сезоном и серией. Замените «Название» своим.", b1, a1);

            const std::wstring t2 = L"Название — сезон " + sTok + L", серия " + eTok + extTok;
            auto [b2, a2] = makePreview(t2);
            addFullTemplate(L"Название — сезон, серия", t2,
                L"Читаемый русский формат с сезоном и серией.", b2, a2);
        } else if (numberIdx) {
            const std::wstring nTok = L"$" + std::to_wstring(numberIdx);
            const std::wstring t1 = L"Название " + nTok + extTok;
            auto [b1, a1] = makePreview(t1);
            addFullTemplate(L"Короткое имя и номер", t1,
                L"Ваш базовый формат: короткое название + исходный номер серии. Слово «Название» выделится сразу.", b1, a1);

            const std::wstring t2 = L"Название [" + nTok + L"]" + extTok;
            auto [b2, a2] = makePreview(t2);
            addFullTemplate(L"Короткое имя и [номер]", t2,
                L"Короткое название с номером/диапазоном в квадратных скобках.", b2, a2);

            const std::wstring t3 = L"Название {n}" + extTok;
            auto [b3, a3] = makePreview(t3);
            addFullTemplate(L"Короткое имя и счётчик 1, 2…", t3,
                L"Заново пронумеровать совпавшие файлы по порядку с 1.", b3, a3);

            const std::wstring t4 = L"Название {n:02}" + extTok;
            auto [b4, a4] = makePreview(t4);
            addFullTemplate(L"Короткое имя и счётчик 01, 02…", t4,
                L"Пронумеровать с ведущим нулём (01, 02, 03…).", b4, a4);

            if (titleIdx) {
                const std::wstring t5 = L"$" + std::to_wstring(titleIdx) + L" " + nTok + extTok;
                auto [b5, a5] = makePreview(t5);
                addFullTemplate(L"Оставить заголовок и номер", t5,
                    L"Сохраняет исходный заголовок и номер, убирая лишние скобки и [ID].", b5, a5);
            }
        } else if (extIdx) {
            const std::wstring t1 = L"Название" + extTok;
            auto [b1, a1] = makePreview(t1);
            addFullTemplate(L"Короткое имя (без номера / сборник)", t1,
                L"Заменяет имя целиком без номера (для сборника или одиночного ролика), сохраняя расширение.", b1, a1);

            const std::wstring t2 = L"Название 01" + extTok;
            auto [b2, a2] = makePreview(t2);
            addFullTemplate(L"Короткое имя — 1-я серия (01)", t2,
                L"Подставляет номер первой серии 01 и сохраняет расширение.", b2, a2);

            const std::wstring t3 = L"Название 1" + extTok;
            auto [b3, a3] = makePreview(t3);
            addFullTemplate(L"Короткое имя — 1-я серия (1)", t3,
                L"Подставляет номер первой серии 1 и сохраняет расширение.", b3, a3);

            const std::wstring t4 = L"Название {n}" + extTok;
            auto [b4, a4] = makePreview(t4);
            addFullTemplate(L"Короткое имя и счётчик 1, 2…", t4,
                L"Пронумеровать совпавшие файлы по порядку с 1.", b4, a4);
        }
    } else if (!useRegex && pattern.empty()) {
        std::wstring sampleBefore;
        std::wstring sampleStem = L"file";
        std::wstring sampleExt = L".mp4";
        if (!entries.empty()) {
            sampleBefore = entries.front().oldName;
            const std::filesystem::path p(sampleBefore);
            sampleStem = entries.front().isDirectory ? sampleBefore : p.stem().wstring();
            sampleExt = entries.front().isDirectory ? L"" : p.extension().wstring();
        }
        addFullTemplate(L"Короткое имя и счётчик 1, 2…", L"Название {n}",
            L"Заменяет имена всех файлов на «Название 1», «Название 2»…, автоматически сохраняя расширение.",
            sampleBefore, sampleBefore.empty() ? L"" : L"Название 1" + sampleExt);
        addFullTemplate(L"Короткое имя и 01, 02…", L"Название {n:02}",
            L"Заменяет имена с ведущим нулём (01, 02…), автоматически сохраняя расширение.",
            sampleBefore, sampleBefore.empty() ? L"" : L"Название 01" + sampleExt);
        addFullTemplate(L"Добавить префикс в начало", L"<Префикс ",
            L"Символ «<» в начале добавляет текст перед текущим именем каждого файла.",
            sampleBefore, sampleBefore.empty() ? L"" : L"Префикс " + sampleBefore);
        addFullTemplate(L"Добавить суффикс перед расширением", L"> суффикс",
            L"Символ «>» в начале добавляет текст в конец имени перед расширением.",
            sampleBefore, sampleBefore.empty() ? L"" : sampleStem + L" суффикс" + sampleExt);
    }

    // 2. Individual tokens (inserted at caret / complete active $ or { token).
    addToken(L"Порядковый номер", L"{n}",
        L"1, 2, 3… в порядке списка, только среди подходящих элементов. С пустым паттерном заменяет имя, сохраняя расширение файла.");
    addToken(L"Номер из двух цифр", L"{n:02}",
        L"01, 02, 03… Начинается с 1; после 99 продолжает 100, 101…");
    addToken(L"Номер из трёх цифр", L"{n:03}",
        L"001, 002, 003… Например: Название {n:03}. С пустым паттерном расширение сохраняется автоматически.");

    if (compiled) {
        for (size_t i = 1; i <= compiled->markCount && i <= 99; ++i) {
            const std::wstring label = i <= groupLabels.size() ? groupLabels[i - 1] : L"Группа " + std::to_wstring(i);
            std::wstring before;
            std::wstring after;
            if (matchedEntry && i < matchedGroups.size() && matchedGroups[0].matched && matchedGroups[i].matched) {
                before = matchedEntry->oldName.substr(matchedGroups[0].position, matchedGroups[0].length);
                after = matchedEntry->oldName.substr(matchedGroups[i].position, matchedGroups[i].length);
            }
            addToken(label, L"$" + std::to_wstring(i),
                L"Вставляет текст из группы " + std::to_wstring(i) + L" текущего regex. Это часть исходного имени, а не счётчик.",
                std::move(before), std::move(after));
        }
        addToken(L"Всё совпадение", L"$&", L"Вставляет весь фрагмент имени, найденный регулярным выражением.");
        addToken(L"Символ доллара", L"$$", L"В режиме regex вставляет один буквальный знак $.");
    }

    return result;
}

} // namespace RenamerCore
