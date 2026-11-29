#include "RenamerService.h"
#include "RenameSuggestions.h"
#include "UpdateService.h"
#include <windows.h>
#include <filesystem>
#include <fstream>
#include <iostream>
#include <stdexcept>
#include <algorithm>

namespace fs = std::filesystem;
using namespace RenamerCore;

void Require(bool condition, const char* message) {
    if (!condition) throw std::runtime_error(message);
}

struct Fixture {
    fs::path path = fs::temp_directory_path() / (L"FileRenamer-tests-" +
        std::to_wstring(GetCurrentProcessId()) + L"-" + std::to_wstring(GetTickCount64()));
    Fixture() { Require(fs::create_directory(path), "create isolated test directory"); }
    ~Fixture() { std::error_code ec; fs::remove_all(path, ec); }
    void File(const wchar_t* name) { std::ofstream(path / name) << "test"; }
    CollectResult Collect(const wchar_t* pattern, const wchar_t* replacement, bool regex = false,
                          size_t limit = 0) {
        return CollectOperations(path.wstring(), pattern, replacement, regex, false, limit);
    }
};

void CounterTests() {
    Fixture f;
    f.File(L"episode10.mkv");
    f.File(L"episode2.mkv");
    f.File(L"notes.txt");
    auto all = f.Collect(L"", L"Название {n:03}");
    Require(all.operations.size() == 3, "counter includes all items with empty pattern");
    Require(all.operations[0].oldName == L"episode2.mkv", "natural ordering");
    Require(all.operations[0].newName == L"Название 001.mkv", "counter replaces stem and preserves extension");
    Require(all.operations[1].newName == L"Название 002.mkv", "counter increments once per item");
    Require(all.operations[2].newName == L"Название 003.txt", "counter preserves different extensions");
    auto preview = f.Collect(L"", L"Название {n:03}", false, 1);
    Require(preview.totalCount == 3 && preview.operations[0].newName == all.operations[0].newName,
            "preview limit must not change numbering");
    auto regex = f.Collect(L"episode([0-9]+)", L"Серия {n} (исходная $1)", true);
    Require(regex.operations.size() == 2, "only matching items receive numbers");
    Require(regex.operations[1].newName == L"Серия 2 (исходная 10).mkv", "counter and capture groups coexist");
    auto prefix = f.Collect(L"", L"<{n}-");
    Require(prefix.operations[1].newName == L"2-episode10.mkv", "counter in prefix mode");
    auto suffix = f.Collect(L"", L">-{n:02}");
    Require(suffix.operations[0].newName == L"episode2-01.mkv", "counter in suffix mode");
    auto literal = f.Collect(L"episode", L"{n}-{n}");
    Require(literal.operations[1].newName == L"2-210.mkv", "repeated tokens use same item number");
    auto invalid = f.Collect(L"episode", L"{n:999999999999}");
    Require(invalid.operations[0].newName == L"{n:999999999999}2.mkv", "malformed counter stays literal");
    auto outcome = ExecuteRename(regex.operations);
    Require(outcome.status == ExecuteStatus::Success && fs::exists(f.path / L"Серия 2 (исходная 10).mkv"),
            "execute produces the names shown in preview");
}

void SuggestionTests() {
    Fixture f;
    f.File(L"Show.S02E03.1080p.mkv");
    f.File(L"Show S02E04 720p.mkv");
    f.File(L"Show_s02e05.mkv");
    f.File(L"notes.txt");
    const auto entries = f.Collect(L"", L"").operations;
    const auto suggestions = SuggestPatterns(entries, false);
    Require(!suggestions.empty(), "suggest actual patterns from filenames");
    auto season = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.groups.size() == 4 && s.groups[1] == L"Номер сезона";
    });
    Require(season != suggestions.end(), "recognize season and episode across separator variants");
    Require(season->matchCount == 3 && season->totalCount == 4, "report actual coverage");
    Require(season->unmatchedExample == L"notes.txt", "show an excluded filename");
    const auto applied = f.Collect(season->pattern.c_str(), season->replacement.c_str(), true);
    Require(applied.operations.size() == 3, "suggested coverage agrees with rename engine");
    for (const auto& op : applied.operations) {
        Require(op.newName.find(L"сезон 02, серия 0") != std::wstring::npos, "preserve season and episode values");
        Require(fs::path(op.newName).extension() == L".mkv", "suggestions preserve extension");
        Require(op.newName.find(L"1080p") == std::wstring::npos, "suggestions remove quality suffix");
    }
    auto tokens = SuggestReplacements(season->pattern, true, false, entries, season->groups);
    auto group = std::find_if(tokens.begin(), tokens.end(), [](const auto& s) { return s.replacement == L"$3"; });
    Require(group != tokens.end() && group->title.find(L"Номер серии") != std::wstring::npos,
            "replacement capture explains its meaning");
    Require(!group->exampleAfter.empty(), "capture suggestion includes real matched text");
    auto invalid = SuggestReplacements(L"[", true, false, entries);
    Require(invalid.size() >= 2 && std::none_of(invalid.begin(), invalid.end(), [](const auto& s) {
        return s.replacement.find(L'$') != std::wstring::npos;
    }), "invalid regex keeps counters available without inventing captures");
    auto plain = SuggestReplacements(L"", false, false, {});
    Require(std::any_of(plain.begin(), plain.end(), [](const auto& s) { return s.replacement == L"{n:03}"; }),
            "counter suggestions available without regex or folder");
}

void InferredPatternTests() {
    Fixture f;
    f.File(L"Мой [проект]+_12.txt");
    f.File(L"Мой [проект]+_13.txt");
    f.File(L"Иной.txt");
    auto suggestions = SuggestPatterns(f.Collect(L"", L"").operations, false);
    auto common = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title.find(L"Блок:") == 0 || s.title.find(L"Общий шаблон") == 0;
    });
    Require(common != suggestions.end() && common->matchCount == 2, "infer common structure and escape regex punctuation");
    auto applied = f.Collect(common->pattern.c_str(), common->replacement.c_str(), true);
    Require(applied.operations[0].newName == L"Название 12.txt", "inferred replacement preserves variable number and extension");
}

void CounterEdgeTests() {
    Fixture f;
    f.File(L"a{n}.txt");
    f.File(L"b.txt");
    f.File(L"c");
    fs::create_directory(f.path / L"folder.with.dots");
    auto captured = f.Collect(L"^(.+)\\.txt$", L"$1-{n}.txt", true);
    Require(captured.operations[0].newName == L"a{n}-1.txt", "captured data is not evaluated as a counter");
    auto adjacent = f.Collect(L"^(.+)\\.txt$", L"$1{n}.txt", true);
    Require(adjacent.operations[0].newName == L"a{n}1.txt", "adjacent capture and counter must not become group 11");
    auto dollar = f.Collect(L"^(.+)\\.txt$", L"${n}.txt", true);
    Require(dollar.operations[0].newName == L"$1.txt", "literal dollar before counter must not become a capture");
    auto plain = f.Collect(L"", L"Item {n}");
    Require(plain.operations[2].newName == L"Item 3", "extensionless file remains extensionless");
    Require(plain.operations[3].newName == L"Item 4", "directory dots are not a file extension");
    auto unchanged = f.Collect(L"", L"Just text");
    Require(unchanged.operations[0].newName == L"a{n}.txt", "empty-pattern behavior without counter unchanged");
    auto perItem = f.Collect(L"[at]", L"{n}", true);
    Require(perItem.operations[0].newName == L"1{n}.1x1", "all regex matches within one item share its number");
    auto collision = f.Collect(L"^.*\\.txt$", L"same.txt", true);
    Require(ExecuteRename(collision.operations).status == ExecuteStatus::Error && fs::exists(f.path / L"b.txt"),
            "duplicate generated names rejected without renaming sources");
}

void CleanupSuggestionTests() {
    Fixture f;
    f.File(L"[Group] Show 2x03 1080p.mkv");
    f.File(L"[Other] Show 2x04.mkv");
    const auto suggestions = SuggestPatterns(f.Collect(L"", L"").operations, true);
    for (const auto& s : suggestions) {
        const auto applied = f.Collect(s.pattern.c_str(), s.replacement.c_str(), true);
        Require(s.matchCount == applied.totalCount, "each suggested coverage agrees with execution");
        Require(s.exampleAfter == applied.operations.front().newName, "each suggestion example uses the same regex semantics");
    }
    const auto bracket = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title == L"Убрать текст в квадратных скобках";
    });
    Require(bracket != suggestions.end(), "bracket cleanup is offered");
    Require(bracket->exampleAfter.find(L'[') == std::wstring::npos, "bracket cleanup removes tag");
    const auto season = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title == L"Сезон и серия: 2x03";
    });
    Require(season != suggestions.end() && season->matchCount == 2, "recognize alternative season notation");
    const auto numbers = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title == L"Выделить числа";
    });
    Require(numbers != suggestions.end(), "numeric capture suggestion exists");
    const auto captures = SuggestReplacements(numbers->pattern, true, true, f.Collect(L"", L"").operations, numbers->groups);
    Require(std::none_of(captures.begin(), captures.end(), [](const auto& s) { return s.replacement == L"$2"; }),
            "numeric suggestion has exactly one captured group");
}

void RegexCounterBoundaryTests() {
    Fixture f;
    f.File(L"aba.txt");
    struct Case { const wchar_t* pattern; const wchar_t* replacement; const wchar_t* expected; };
    const Case cases[] = {
        {L"^", L"{n}", L"1aba.txt"},
        {L"$", L"{n}", L"aba.txt1"},
        {L".*", L"{n}", L"11"},
        {L"a", L"$&-{n}", L"a-1ba-1.txt"},
        {L"(?=a)", L"N{n}", L"N1abN1a.txt"},
        {L"a", L"$${n}", L"$1b$1.txt"},
        {L"^(.*)$", L"$1{n}{n:03}", L"aba.txt1001"},
    };
    for (const auto& c : cases) {
        auto result = f.Collect(c.pattern, c.replacement, true);
        Require(result.operations.size() == 1 && result.operations[0].newName == c.expected,
                "counter formatting preserves zero-width and repeated regex matches");
    }
}

void CyrillicRegexTests() {
    Fixture f;
    f.File(L"КЛОНЫ [14].mp4");
    f.File(L"Клоны [15].mp4");
    f.File(L"ЁЖИК 1.mp4");
    f.File(L"ёжик 2.mp4");

    auto res = CollectOperations(f.path.wstring(), L"^(клоны)\\s*\\[([0-9]+)\\](\\..+)$", L"$1 $2$3", true, true);
    Require(!res.regexInvalid, "valid cyrillic regex must not be flagged invalid");
    Require(res.operations.size() == 2, "ignoreCase regex matches both КЛОНЫ and Клоны");
    Require(res.operations[0].newName == L"КЛОНЫ 14.mp4", "capture preserves original uppercase Cyrillic");
    Require(res.operations[1].newName == L"Клоны 15.mp4", "capture preserves original mixed-case Cyrillic");

    auto yo = CollectOperations(f.path.wstring(), L"^ёжик ([0-9]+)(\\..+)$", L"Еж $1$2", true, true);
    Require(yo.operations.size() == 2, "ignoreCase regex matches both ЁЖИК and ёжик");

    auto esc = CollectOperations(f.path.wstring(), L"^(\\D+)([0-9]+)(\\D*\\.mp4)$", L"[$2].mp4", true, true);
    Require(esc.operations.size() == 4, "\\D escape stays non-digit under ignoreCase");
    Require(esc.operations[0].newName == L"[1].mp4" && esc.operations[2].newName == L"[14].mp4",
            "\\D+ stops before digits under ignoreCase");

    auto bad = CollectOperations(f.path.wstring(), L"([unclosed", L"x", true, true);
    Require(bad.regexInvalid && bad.operations.empty(), "invalid regex sets regexInvalid flag");
}

void PreviewConflictTests() {
    Fixture f;
    f.File(L"a1.mp4");
    f.File(L"a2.mp4");
    f.File(L"taken.mp4");
    f.File(L"other.mp4");

    auto dup = CollectOperations(f.path.wstring(), L"^a([0-9]+)\\.mp4$", L"same.mp4", true, false);
    Require(dup.changedCount == 2 && dup.conflictCount == 2, "duplicate targets counted");
    Require(dup.operations[0].status == OperationStatus::DuplicateTarget &&
            dup.operations[1].status == OperationStatus::DuplicateTarget, "duplicate status set");

    auto exist = CollectOperations(f.path.wstring(), L"^other\\.mp4$", L"TAKEN.mp4", true, false);
    Require(exist.conflictCount == 1 && exist.operations[0].status == OperationStatus::ExistingConflict,
            "existing file collision flagged case-insensitively");

    auto limited = CollectOperations(f.path.wstring(), L"^a([0-9]+)\\.mp4$", L"same.mp4", true, false, 1);
    Require(limited.operations.size() == 1 && limited.conflictCount == 2 &&
            limited.operations[0].status == OperationStatus::DuplicateTarget,
            "preview limit does not hide duplicate conflict");
}

void SmartSuggestionTests() {
    Fixture f;
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [14] [79725d87].mp4");
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [15] [a1b2c3d4].mp4");
    f.File(L"он живёт лучшую жизнь пока клоны работают! [16] [9f0e1d2c].mp4");
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [17].mp4");
    f.File(L"[9]ОН СТАЛ ГЛАВОЙ ПРЕСТУПНОГО МИРА [aa11bb22].mp4");
    f.File(L"[10]ОН СТАЛ ГЛАВОЙ ПРЕСТУПНОГО МИРА [cc33dd44].mp4");
    f.File(L"Землю захватили монстры! 5.mp4");
    f.File(L"Фильм [2024].mp4");
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [18] [37ec10b8].mp4.download");

    const auto entries = f.Collect(L"", L"").operations;
    const auto suggestions = SuggestPatterns(entries, false);
    Require(!suggestions.empty(), "smart suggestions generated");

    // Primary suggestions (blocks, structural patterns) are sorted descending by matchCount
    // and appear before generic character-level cleanups.
    auto isGeneric = [](const RenameSuggestion& s) {
        return s.title == L"Убрать текст в квадратных скобках" ||
               s.title == L"Убрать номер в начале" ||
               s.title == L"Заменить разделители пробелом" ||
               s.title == L"Выделить числа";
    };
    bool seenGeneric = false;
    for (size_t i = 0; i < suggestions.size(); ++i) {
        const bool curGen = isGeneric(suggestions[i]);
        if (curGen) {
            seenGeneric = true;
        } else {
            Require(!seenGeneric, "primary episode/block suggestions appear before generic cleanups");
            if (i > 0 && !isGeneric(suggestions[i - 1])) {
                Require(suggestions[i - 1].matchCount >= suggestions[i].matchCount,
                        "primary suggestions are sorted from largest matchCount to smallest");
            }
        }
    }
    Require(suggestions.front().title.find(L"Блок:") == 0 || suggestions.front().matchCount >= 4,
            "largest real episode group leads suggestions");

    auto block1 = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title.find(L"Блок:") == 0 && s.matchCount == 4;
    });
    Require(block1 != suggestions.end(), "cluster groups 4 files despite varying hex IDs and mixed case");
    Require(block1->requiresIgnoreCase, "mixed-case cluster flags requiresIgnoreCase");
    auto applied1 = CollectOperations(f.path.wstring(), block1->pattern, block1->replacement,
                                      true, block1->requiresIgnoreCase);
    Require(applied1.totalCount == 4, "block 1 coverage agrees with CollectOperations");
    Require(applied1.operations[0].newName == L"Название 14.mp4", "block 1 produces short name + number");
    for (const auto& op : applied1.operations) {
        Require(op.oldName.find(L".download") == std::wstring::npos, "block 1 excludes .mp4.download");
    }

    auto block2 = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title.find(L"Блок:") == 0 && s.matchCount == 2;
    });
    Require(block2 != suggestions.end(), "cluster groups glued leading-bracket files");
    auto applied2 = CollectOperations(f.path.wstring(), block2->pattern, block2->replacement,
                                      true, block2->requiresIgnoreCase);
    Require(applied2.operations[0].newName == L"Название 9.mp4", "leading bracket extracts number cleanly");

    auto idCleanup = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title.find(L"[ID]") != std::wstring::npos;
    });
    Require(idCleanup != suggestions.end(), "ID cleanup template offered");
    auto appliedId = CollectOperations(f.path.wstring(), idCleanup->pattern, idCleanup->replacement, true, false);
    for (const auto& op : appliedId.operations) {
        Require(op.oldName != L"Фильм [2024].mp4", "4-digit year [2024] is not treated as video ID");
        Require(op.oldName.find(L".download") == std::wstring::npos, "ID cleanup skips .download");
    }

    for (const auto& s : suggestions) {
        const auto check = CollectOperations(f.path.wstring(), s.pattern, s.replacement, true, s.requiresIgnoreCase);
        Require(check.totalCount == s.matchCount, "every suggestion matchCount agrees with CollectOperations");
        Require(!check.operations.empty() && check.operations.front().newName == s.exampleAfter,
                "every suggestion exampleAfter agrees with CollectOperations");
    }
}

void SmartReplacementTemplateTests() {
    Fixture f;
    f.File(L"ОН ЖИВЁТ! [14] [79725d87].mp4");
    f.File(L"ОН ЖИВЁТ! [15] [a1b2c3d4].mp4");
    const auto entries = f.Collect(L"", L"").operations;
    const auto patterns = SuggestPatterns(entries, false);
    Require(!patterns.empty(), "need pattern for replacement test");
    auto block = std::find_if(patterns.begin(), patterns.end(), [](const auto& s) {
        return s.title.find(L"Блок:") == 0;
    });
    Require(block != patterns.end(), "block pattern found for replacement test");

    const auto reps = SuggestReplacements(block->pattern, true, block->requiresIgnoreCase, entries, block->groups);
    auto shortTpl = std::find_if(reps.begin(), reps.end(), [](const auto& r) {
        return r.replaceWholeField && r.exampleAfter == L"Название 14.mp4";
    });
    auto bracketTpl = std::find_if(reps.begin(), reps.end(), [](const auto& r) {
        return r.replaceWholeField && r.exampleAfter == L"Название [14].mp4";
    });
    auto token = std::find_if(reps.begin(), reps.end(), [](const auto& r) {
        return !r.replaceWholeField && r.replacement == L"$1";
    });
    Require(shortTpl != reps.end(), "ready-to-use short template offered");
    Require(bracketTpl != reps.end(), "ready-to-use bracketed template offered");
    Require(token != reps.end(), "individual tokens still offered");
    Require(std::distance(reps.begin(), shortTpl) < std::distance(reps.begin(), token),
            "full templates appear before individual tokens");

    const auto massReps = SuggestReplacements(L"", false, false, entries);
    Require(std::any_of(massReps.begin(), massReps.end(), [](const auto& r) {
        return r.replaceWholeField && r.replacement == L"Название {n}";
    }), "mass mode offers ready-to-use short counter template");
}

void ReviewFixRegressionTests() {
    // 1. Uppercase and mixed-case episode keywords (ЧАСТЬ / Часть + часть) must cluster cleanly.
    {
        Fixture f;
        f.File(L"БЕРСЕРК ЧАСТЬ 1.mp4");
        f.File(L"БЕРСЕРК ЧАСТЬ 2.mp4");
        f.File(L"Аниме Часть 1.mp4");
        f.File(L"Аниме часть 2.mp4");
        const auto suggestions = SuggestPatterns(f.Collect(L"", L"").operations, false);
        auto berserk = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок: «БЕРСЕРК»") == 0 && s.matchCount == 2;
        });
        Require(berserk != suggestions.end(), "uppercase keyword cluster (БЕРСЕРК ЧАСТЬ) is detected");
        auto anime = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок: «Аниме»") == 0 && s.matchCount == 2 && s.requiresIgnoreCase;
        });
        Require(anime != suggestions.end(), "mixed-case keyword cluster (Часть/часть) sets requiresIgnoreCase");
    }

    // 2. Leading/trailing brackets with '-' or '_' separators must not fall out of their cluster.
    {
        Fixture f;
        f.File(L"[9]-Show.mp4");
        f.File(L"[10]-Show.mp4");
        f.File(L"Series [1].mp4");
        f.File(L"Series_[2].mp4");
        const auto suggestions = SuggestPatterns(f.Collect(L"", L"").operations, false);
        auto lead = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок: «Show»") == 0 && s.matchCount == 2;
        });
        Require(lead != suggestions.end(), "leading bracket with dash separator clusters cleanly");
        auto trail = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок: «Series»") == 0 && s.matchCount == 2;
        });
        Require(trail != suggestions.end(), "trailing bracket with space/underscore separator clusters cleanly");
    }

    // 3. Bracket cleanup must preserve the dot before file extension on Boosty [ID].mp4 files.
    {
        Fixture f;
        f.File(L"Заголовок [14] [79725d87].mp4");
        const auto suggestions = SuggestPatterns(f.Collect(L"", L"").operations, false);
        auto bracket = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title == L"Убрать текст в квадратных скобках";
        });
        Require(bracket != suggestions.end(), "bracket cleanup exists");
        Require(bracket->exampleAfter.size() >= 4 &&
                bracket->exampleAfter.substr(bracket->exampleAfter.size() - 4) == L".mp4",
                "bracket cleanup preserves file extension dot");
    }
}

void UnnumberedAndMixedFormatSuggestionTests() {
    // 1. Single unnumbered Boosty file with [ID] gets both (без номера) and (1-я серия: 01),
    //    no-op space replacement is not offered, and bracket cleanup leaves no dangling space.
    {
        Fixture f;
        f.File(L"ИНЖЕНЕР СОЗДАЛ ЯДЕРКУ В СРЕДНЕВЕКОВЬЕ С ПОМОЩЬЮ ВЕДЬМ! [37ec10b8].mp4");
        fs::create_directory(f.path / L"thumbnails");
        const auto entries = f.Collect(L"", L"").operations;
        const auto suggestions = SuggestPatterns(entries, false);

        auto noNum = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок:") == 0 && s.exampleAfter == L"Название.mp4";
        });
        Require(noNum != suggestions.end(), "unnumbered title offers compilation/no-number replacement");

        auto ep01 = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок:") == 0 && s.exampleAfter == L"Название 01.mp4";
        });
        Require(ep01 != suggestions.end(), "unnumbered title offers 01 first-episode replacement");

        auto noopSpaces = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title == L"Заменить разделители пробелом";
        });
        Require(noopSpaces == suggestions.end(), "no-op space replacement is not offered when no _/- or double spaces exist");

        auto bracket = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title == L"Убрать текст в квадратных скобках";
        });
        Require(bracket != suggestions.end(), "bracket cleanup offered");
        Require(bracket->exampleAfter == L"ИНЖЕНЕР СОЗДАЛ ЯДЕРКУ В СРЕДНЕВЕКОВЬЕ С ПОМОЩЬЮ ВЕДЬМ!.mp4",
                "bracket cleanup removes space before [ID] cleanly without dangling space");

        // Replacement suggestions for unnumbered pattern include compilation, 01, and 1 templates.
        const auto reps = SuggestReplacements(noNum->pattern, true, noNum->requiresIgnoreCase, entries, noNum->groups);
        Require(std::any_of(reps.begin(), reps.end(), [](const auto& r) {
            return r.replaceWholeField && r.exampleAfter == L"Название.mp4";
        }), "unnumbered replacement offers Название.mp4");
        Require(std::any_of(reps.begin(), reps.end(), [](const auto& r) {
            return r.replaceWholeField && r.exampleAfter == L"Название 01.mp4";
        }), "unnumbered replacement offers Название 01.mp4");
    }

    // 2. Mixed number formats ([1], (2), plain 3) for the same title cluster into ONE 3-file block.
    {
        Fixture f;
        f.File(L"Перерождение героя [1] [aa11bb22].mp4");
        f.File(L"Перерождение героя (2) [cc33dd44].mp4");
        f.File(L"Перерождение героя 3.mp4");
        const auto entries = f.Collect(L"", L"").operations;
        const auto suggestions = SuggestPatterns(entries, false);

        auto mixed = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
            return s.title.find(L"Блок: «Перерождение героя»") == 0 && s.matchCount == 3;
        });
        Require(mixed != suggestions.end(), "mixed [1]/(2)/3 formats cluster into one 3-file block");
        auto applied = CollectOperations(f.path.wstring(), mixed->pattern, mixed->replacement,
                                         true, mixed->requiresIgnoreCase);
        std::vector<std::wstring> gotNames;
        for (const auto& op : applied.operations) gotNames.push_back(op.newName);
        std::sort(gotNames.begin(), gotNames.end());
        Require(gotNames.size() == 3 &&
                gotNames[0] == L"Название 1.mp4" &&
                gotNames[1] == L"Название 2.mp4" &&
                gotNames[2] == L"Название 3.mp4",
                "mixed cluster preserves numbers across brackets, parens, and plain numbers");
    }
}

void UpdateHashTests() {
    Fixture f;
    {
        const fs::path abcPath = f.path / L"abc.bin";
        {
            std::ofstream out(abcPath, std::ios::binary);
            out.write("abc", 3);
        }
        std::wstring hash;
        std::wstring err;
        Require(UpdateService::ComputeFileSha256(abcPath.wstring(), hash, err), "SHA-256 of abc succeeds");
        Require(hash == L"ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
                "SHA-256 of abc matches NIST vector");
    }
    {
        const fs::path emptyPath = f.path / L"empty.bin";
        {
            std::ofstream out(emptyPath, std::ios::binary);
        }
        std::wstring hash;
        std::wstring err;
        Require(UpdateService::ComputeFileSha256(emptyPath.wstring(), hash, err), "SHA-256 of empty file succeeds");
        Require(hash == L"e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855",
                "SHA-256 of empty file matches NIST vector");
    }
    {
        const std::string standard =
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad  FileRenamer.exe\n";
        Require(UpdateService::ParseExpectedSha256(standard) ==
                L"ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
                "parse standard SHA256SUMS.txt");

        const std::string bomUpperMulti =
            "\xEF\xBB\xBF"
            "0000000000000000000000000000000000000000000000000000000000000000  other.zip\r\n"
            "BA7816BF8F01CFEA414140DE5DAE2223B00361A396177A9CB410FF61F20015AD *filerenamer.exe\r\n";
        Require(UpdateService::ParseExpectedSha256(bomUpperMulti) ==
                L"ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
                "parse UTF-8 BOM, uppercase, binary asterisk, and case-insensitive filename");

        const std::string pathPrefix =
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad  ./bin/FileRenamer.exe\n";
        Require(UpdateService::ParseExpectedSha256(pathPrefix) ==
                L"ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad",
                "parse entry with relative path prefix");

        Require(UpdateService::ParseExpectedSha256("not-a-hash  FileRenamer.exe\n").empty(),
                "reject malformed hash");
        Require(UpdateService::ParseExpectedSha256(
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad  Other.exe\n").empty(),
                "reject checksum file missing target filename");
    }
}

int main() {
    try {
        CounterTests();
        SuggestionTests();
        InferredPatternTests();
        CounterEdgeTests();
        CleanupSuggestionTests();
        RegexCounterBoundaryTests();
        CyrillicRegexTests();
        PreviewConflictTests();
        SmartSuggestionTests();
        SmartReplacementTemplateTests();
        ReviewFixRegressionTests();
        UnnumberedAndMixedFormatSuggestionTests();
        UpdateHashTests();
        std::cout << "All renamer tests passed\n";
        return 0;
    } catch (const std::exception& error) {
        std::cerr << "FAIL: " << error.what() << '\n';
        return 1;
    }
}
