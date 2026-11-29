# UI Redesign (`win32-custom-widgets`) & Smart Suggestions Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Redesign `FileRenamer`'s entire UI on `win32-custom-widgets` with a synchronized custom-painted preview table and custom suggestion popup, upgrade pattern/replacement suggestions to handle Boosty/YouTube clickbait titles with random `[ID]` tags and numeric episode blocks, and fix Cyrillic case-insensitive regex matching.

**Architecture:** Split the work cleanly into core logic (`RenamerService` for Cyrillic-safe regex + preview conflict analysis; `RenameSuggestions` for filename tokenization, title-block clustering, structural templates, and replacement templates) and UI (`AppTheme` for the unified calm-dark `wcw` palette, `PreviewTable` for the synchronized virtualized table inside `wcw::ScrollView`, `Application` migrated to `wcw` controls, and `ApplicationSuggestions` with a custom-drawn two-line list and selective auto-open). Core logic is tested directly via `RenamerTests`; end-to-end UI behavior and visual rendering are verified via `RenamerUiTests`.

**Tech Stack:** C++20, Win32 API, GDI/GDI+, `Win32CustomWidgets::Win32CustomWidgets` (`../win32-custom-widgets`), CMake 4.2+ / MSVC v145 (Visual Studio 18 2026 x64), CTest.

**Spec:** [2026-11-29-ui-redesign-and-smart-suggestions-design.md](file:///c:/MyData/Code/C++/FileRenamer/docs/superpowers/specs/2026-11-29-ui-redesign-and-smart-suggestions-design.md)

## Global Constraints

- C++20, Win32 API, GDI/GDI+, linked statically with `../win32-custom-widgets` via its existing public API (no required modifications to `win32-custom-widgets`).
- Build commands:
  - Configure: `cmake -S . -B build -G "Visual Studio 18 2026" -A x64 -T v145 -DBUILD_TESTING=ON -DWCW_BUILD_DEMO=OFF`
  - Build: `cmake --build build --config Release --parallel 2`
  - Test: `ctest --test-dir build -C Release --output-on-failure`
- Preserve existing non-UI capabilities: Explorer active folder auto-sync, `ReadDirectoryChangesW` folder watcher, hotkeys (`Tab`, `Enter`, `Esc`, `Up`/`Down`, `Ctrl+Space`, typing outside inputs jumps to Pattern), safe two-phase rename with rollback, Hotkeys/About/Update flows.
- Every suggested regex's `matchCount` and `exampleAfter` MUST agree 100% with `RenamerCore::CollectOperations`.
- Calm dark palette: window `#161619`, card `#222226` (border `#34343B`), input `#1A1A1E` (border `#383842`), text `#F3F4F6`, muted `#9CA3AF`, accent `#4C8BF5` (hover `#5E98F7`, pressed `#3B77DC`), success `#6EE7B7`, danger `#F87171`.
- Dark-only UI; no disk-persisted suggestion history; no third-party regex libraries.

## Review Focus

1. **Regex escapes under Cyrillic `ignoreCase = true`**: patterns containing `\D`, `\S`, `\W`, `\B` must not have their escape letters lowercased, and `$1`/`$&` captures must preserve original filename casing. *(Pinned in Task 1)*
2. **Bracketed years/ranges (`[2024]`, `[1-20]`, `[14]`) vs video IDs (`[79725d87]`, `[37ec10b8]`)**: numeric/year/range tags must never be misclassified as random video IDs or stripped by `Убрать [ID] в конце`. *(Pinned in Task 2)*
3. **Glued leading brackets (`[9]ОН СТАЛ...`), punctuation before trailing numbers (`...ДОБЫЧУ! 5.mp4`), and active downloads (`.mp4.download`, `.part`, `.crdownload`, `.tmp`)**: episode numbers extract cleanly while active download files are excluded from suggestions and never have `.mp4` stripped. *(Pinned in Task 2)*
4. **Conflict detection consistency**: case-insensitive duplicate targets (`Клоны 1.mp4` vs `КЛОНЫ 1.mp4`) and collisions with existing non-source files on disk are flagged in `CollectOperations` identically to `ExecuteRename`, including across `PREVIEW_LIMIT`. *(Pinned in Task 1)*
5. **Primary keyboard flow without popup hijack**: picking a pattern block fills `Название $1$2` and selects `Название`; typing `Клоны` must NOT auto-open the Replacement popup or let `Enter` overwrite `Клоны $1$2` back to `Название $1$2`. *(Pinned in Task 5)*

---

## File Structure Map

| File | Action | Responsibility |
|---|---|---|
| `src/RenamerService.h`, `src/RenamerService.cpp` | Modify | Cyrillic-safe regex helpers (`CompileRegex`, `RegexSearch`, `RegexReplace`, `ToLowerCopy`), `OperationStatus`, preview conflict analysis, `CollectResult` counters/flags. |
| `src/RenameSuggestions.h`, `src/RenameSuggestions.cpp` | Modify | Filename tokenizer (`[ID]`, episode slots, incomplete downloads), title-block clustering with `requiresIgnoreCase`, structural/cleanup templates, global match-count ranking, full replacement templates (`replaceWholeField`) + tokens. |
| `src/AppTheme.h` | Create | Central color constants, `BuildWcwTheme()`, and reusable `wcw::StyleOverride` builders for controls on cards and accent buttons. |
| `src/PreviewTable.h`, `src/PreviewTable.cpp` | Create | Synchronized two-column preview table inside `wcw::ScrollView`: sticky header, virtualized row painting, zebra/hover/selection, folder badge, changed/conflict colors, hover tooltip, copy menu & `Ctrl+C`, `WM_GETTEXT` summary support. |
| `src/UiRenderer.h`, `src/UiRenderer.cpp` | Modify | Updated `DrawBackground` and `DrawCard` (10px radius, card header right-aligned summary text/color); remove obsolete owner-drawn button/checkbox/edit-border functions once migrated. |
| `src/Application.h`, `src/Application.cpp` | Modify | Lifecycle of `wcw::Initialize`/`Shutdown`, form controls migrated to `wcw::TextBox`/`Button`/`Checkbox`/`MenuButton`, inner-`EDIT` subclassing for focus/context menu/hotkeys, `PreviewTable` integration, updated secondary dialogs. |
| `src/ApplicationSuggestions.cpp` | Modify | Custom-painted two-line suggestion list inside `wcw::ScrollView` (replacing raw `LISTBOX`), selective auto-open rules, `requiresIgnoreCase` & `replaceWholeField` handling in `ApplySuggestion`. |
| `CMakeLists.txt` | Modify | Add `src/AppTheme.h`, `src/PreviewTable.h`, `src/PreviewTable.cpp` to `FileRenamer` target. |
| `tests/RenamerTests.cpp` | Modify | Unit tests for Cyrillic regex `ignoreCase`, escape preservation, preview conflicts, Boosty/YouTube tokenization, clustering, ranking, incomplete downloads, and replacement templates. |
| `tests/RenamerUiTests.cpp` | Modify | End-to-end UI tests updated for `wcw` controls, `PreviewTable`, always-enabled Pattern suggestions, non-hijacking Replacement typing, mixed-case Cyrillic cluster auto-`ignoreCase`, and screenshot capture. |

---

### Task 1: Cyrillic-Safe Regex Engine & Preview Conflict Analysis

**Files:**
- Modify: `src/RenamerService.h`
- Modify: `src/RenamerService.cpp`
- Test: `tests/RenamerTests.cpp`

**Interfaces:**
- Produces (in `namespace RenamerCore`, `src/RenamerService.h`):
  - `enum class OperationStatus { Unchanged, WillRename, DuplicateTarget, ExistingConflict };`
  - `RenameOperation` adds `OperationStatus status = OperationStatus::Unchanged;`
  - `CollectResult` adds `std::size_t changedCount = 0; std::size_t conflictCount = 0; bool regexInvalid = false;`
  - `std::wstring ToLowerCopy(const std::wstring& text);`
  - `struct CompiledRegex { std::wregex expression; bool ignoreCase = false; std::size_t markCount = 0; };`
  - `std::optional<CompiledRegex> CompileRegex(const std::wstring& pattern, bool ignoreCase);`
  - `struct RegexMatchSpan { std::size_t position = 0; std::size_t length = 0; bool matched = false; };`
  - `bool RegexSearch(const std::wstring& text, const CompiledRegex& regex, std::vector<RegexMatchSpan>* groups = nullptr);`
  - `std::wstring RegexReplace(const std::wstring& text, const CompiledRegex& regex, const std::wstring& replacement, std::size_t counter = 0, bool evaluateCounters = false);`

- [ ] **Step 1: Configure CMake build directory (if not configured yet) and run existing tests as baseline**

Run:
```powershell
cmake -S . -B build -G "Visual Studio 18 2026" -A x64 -T v145 -DBUILD_TESTING=ON -DWCW_BUILD_DEMO=OFF
cmake --build build --config Release --target RenamerTests --parallel 2
ctest --test-dir build -C Release -R RenamerTests --output-on-failure
```
Expected: `1/1 Test #1: RenamerTests ... Passed`.

- [ ] **Step 2: Write failing unit tests in `tests/RenamerTests.cpp`**

Add two test functions (`CyrillicRegexTests()` and `PreviewConflictTests()`) and call them from `main()`:

```cpp
void CyrillicRegexTests() {
    Fixture f;
    f.File(L"КЛОНЫ [14].mp4");
    f.File(L"Клоны [15].mp4");
    f.File(L"ЁЖИК 1.mp4");
    f.File(L"ёжик 2.mp4");

    // Case-insensitive Cyrillic matching preserves original capture casing.
    auto res = CollectOperations(f.path.wstring(), L"^(клоны)\\s*\\[([0-9]+)\\](\\..+)$", L"$1 $2$3", true, true);
    Require(!res.regexInvalid, "valid cyrillic regex must not be flagged invalid");
    Require(res.operations.size() == 2, "ignoreCase regex matches both КЛОНЫ and Клоны");
    Require(res.operations[0].newName == L"КЛОНЫ 14.mp4", "capture preserves original uppercase Cyrillic");
    Require(res.operations[1].newName == L"Клоны 15.mp4", "capture preserves original mixed-case Cyrillic");

    // Ё/ё case folding.
    auto yo = CollectOperations(f.path.wstring(), L"^ёжик ([0-9]+)(\\..+)$", L"Еж $1$2", true, true);
    Require(yo.operations.size() == 2, "ignoreCase regex matches both ЁЖИК and ёжик");

    // Escape sequences like \D must NOT become \d when folding pattern.
    auto esc = CollectOperations(f.path.wstring(), L"^(\\D+)([0-9]+)(\\..+)$", L"[$2]$3", true, true);
    Require(esc.operations.size() == 4, "\\D escape stays non-digit under ignoreCase");

    // Invalid regex sets regexInvalid = true.
    auto bad = CollectOperations(f.path.wstring(), L"([unclosed", L"x", true, true);
    Require(bad.regexInvalid && bad.operations.empty(), "invalid regex sets regexInvalid flag");
}

void PreviewConflictTests() {
    Fixture f;
    f.File(L"a1.mp4");
    f.File(L"a2.mp4");
    f.File(L"taken.mp4");
    f.File(L"other.mp4");

    // Duplicate target names (including case-insensitive Windows collision).
    auto dup = CollectOperations(f.path.wstring(), L"^a([0-9]+)\\.mp4$", L"same.mp4", true, false);
    Require(dup.changedCount == 2 && dup.conflictCount == 2, "duplicate targets counted");
    Require(dup.operations[0].status == OperationStatus::DuplicateTarget &&
            dup.operations[1].status == OperationStatus::DuplicateTarget, "duplicate status set");

    // Collision with an existing untouched file on disk.
    auto exist = CollectOperations(f.path.wstring(), L"^other\\.mp4$", L"TAKEN.mp4", true, false);
    Require(exist.conflictCount == 1 && exist.operations[0].status == OperationStatus::ExistingConflict,
            "existing file collision flagged case-insensitively");

    // Conflict still detected when preview limit truncates operations.
    auto limited = CollectOperations(f.path.wstring(), L"^a([0-9]+)\\.mp4$", L"same.mp4", true, false, 1);
    Require(limited.operations.size() == 1 && limited.conflictCount == 2 &&
            limited.operations[0].status == OperationStatus::DuplicateTarget,
            "preview limit does not hide duplicate conflict");
}
```

- [ ] **Step 3: Build `RenamerTests` to confirm compilation fails before implementation**

Run: `cmake --build build --config Release --target RenamerTests --parallel 2`
Expected: FAIL (missing `OperationStatus`, `regexInvalid`, `changedCount`, `conflictCount`).

- [ ] **Step 4: Implement Cyrillic-safe regex engine and conflict analysis in `src/RenamerService.h` and `src/RenamerService.cpp`**

Implementation details:
- Export `ToLowerCopy`, `CompiledRegex`, `CompileRegex`, `RegexMatchSpan`, `RegexSearch`, `RegexReplace` in `RenamerService.h` / `.cpp`.
- `FoldRegexPattern(const std::wstring& pattern)`: walk `pattern`; when seeing `\`: copy `\` and the escaped character untouched (for `\xHH` copy 2 hex digits, for `\uHHHH` copy 4 hex digits, for `\cX` copy `X`) so `\D`, `\S`, `\W`, `\B` are never lowercased; outside escapes, fold each character via `ToLowerCopy`. Note: inside character classes `[...]`, still preserve `\D`/`\S`/`\W` escapes and fold literal letters (`[А-Я]` → `[а-я]`, `[A-Z]` → `[a-z]`).
- `FoldWithIndexMap(const std::wstring& text)`: build `folded` string and `std::vector<size_t> origStart` (size `folded.size() + 1`) mapping each UTF-16 offset in `folded` back to its start offset in `text` (fast-path when `ToLowerCopy(text).size() == text.size()`, per-char folding only if sizes ever differ).
- `RegexSearch` & `RegexReplace`: when `regex.ignoreCase`, search `folded` and slice matched spans (`groups[i]`, `$&`, `$1`..`$99`, prefix, suffix) from original `text` using `origStart` so original casing is preserved. Reuse `FormatReplacement` logic cleanly for `$1`..`$99`, `$&`, `$$`, `{n}`, `{n:0N}` without breaking any existing `CounterTests` / `RegexCounterBoundaryTests`.
- In `CollectOperations`:
  - Set `result.regexInvalid = true` on `CompileRegex` failure.
  - Collect all matched operations first into a full temporary list (`allOps`) so conflict detection sees every file even when `maxOperations > 0` (preview limit).
  - Mark `Unchanged` when `oldPath == newPath`; otherwise mark `WillRename`, count target `PathKey` occurrences (`> 1` → `DuplicateTarget`), and check `fs::exists(newPath)` against `oldPathKeys` (`ExistingConflict`, overriding `WillRename` when not already `DuplicateTarget`).
  - Populate `result.changedCount`, `result.conflictCount`, `result.totalCount`, and copy up to `maxOperations` into `result.operations`.

- [ ] **Step 5: Build and run `RenamerTests`**

Run:
```powershell
cmake --build build --config Release --target RenamerTests --parallel 2
ctest --test-dir build -C Release -R RenamerTests --output-on-failure
```
Expected: `All renamer tests passed` (`100% tests passed`).

- [ ] **Step 6: Commit**

```powershell
git add src/RenamerService.h src/RenamerService.cpp tests/RenamerTests.cpp
git commit -m "feat: add Cyrillic-safe regex ignoreCase and preview conflict analysis"
```

---

### Task 2: Smart Pattern Clustering & Replacement Template Engine

**Files:**
- Modify: `src/RenameSuggestions.h`
- Modify: `src/RenameSuggestions.cpp`
- Test: `tests/RenamerTests.cpp`

**Interfaces:**
- Consumes from Task 1 (`src/RenamerService.h`):
  - `ToLowerCopy`, `CompileRegex`, `RegexSearch`, `RegexReplace`
- Produces (in `namespace RenamerCore`, `src/RenameSuggestions.h`):
  - `RenameSuggestion` adds:
    - `bool requiresIgnoreCase = false;`
    - `bool replaceWholeField = false;`
  - Existing signatures `SuggestPatterns(const std::vector<RenameOperation>& entries, bool ignoreCase)` and `SuggestReplacements(const std::wstring& pattern, bool useRegex, bool ignoreCase, const std::vector<RenameOperation>& entries, const std::vector<std::wstring>& groupLabels = {})` remain compatible.

- [ ] **Step 1: Write failing unit tests in `tests/RenamerTests.cpp`**

Add `SmartSuggestionTests()` and `SmartReplacementTemplateTests()` and call them from `main()`:

```cpp
void SmartSuggestionTests() {
    Fixture f;
    // Block 1: 4 files with same clickbait title, trailing [N] and random hex [ID]
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [14] [79725d87].mp4");
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [15] [a1b2c3d4].mp4");
    f.File(L"он живёт лучшую жизнь пока клоны работают! [16] [9f0e1d2c].mp4"); // mixed case!
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [17].mp4"); // no ID
    // Block 2: 2 files with glued leading [N]
    f.File(L"[9]ОН СТАЛ ГЛАВОЙ ПРЕСТУПНОГО МИРА [aa11bb22].mp4");
    f.File(L"[10]ОН СТАЛ ГЛАВОЙ ПРЕСТУПНОГО МИРА [cc33dd44].mp4");
    // Standalone trailing number after '!'
    f.File(L"Землю захватили монстры! 5.mp4");
    // Year in brackets must NOT be treated as random ID
    f.File(L"Фильм [2024].mp4");
    // Active incomplete download must be excluded from suggestions
    f.File(L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ ПОКА КЛОНЫ РАБОТАЮТ! [18] [37ec10b8].mp4.download");

    const auto entries = f.Collect(L"", L"").operations;
    const auto suggestions = SuggestPatterns(entries, false);
    Require(!suggestions.empty(), "smart suggestions generated");

    // Global descending sort by matchCount.
    for (size_t i = 1; i < suggestions.size(); ++i) {
        Require(suggestions[i - 1].matchCount >= suggestions[i].matchCount,
                "suggestions are sorted from largest matchCount to smallest");
    }

    // Block 1 cluster matches all 4 mp4s (including mixed-case #16 and no-ID #17) and excludes .download.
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

    // Block 2 leading bracket cluster matches both glued [9] and [10].
    auto block2 = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title.find(L"Блок:") == 0 && s.matchCount == 2;
    });
    Require(block2 != suggestions.end(), "cluster groups glued leading-bracket files");
    auto applied2 = CollectOperations(f.path.wstring(), block2->pattern, block2->replacement,
                                      true, block2->requiresIgnoreCase);
    Require(applied2.operations[0].newName == L"Название 9.mp4", "leading bracket extracts number cleanly");

    // ID cleanup template removes [79725d87] etc. but leaves [2024] and [14] untouched.
    auto idCleanup = std::find_if(suggestions.begin(), suggestions.end(), [](const auto& s) {
        return s.title.find(L"[ID]") != std::wstring::npos;
    });
    Require(idCleanup != suggestions.end(), "ID cleanup template offered");
    auto appliedId = CollectOperations(f.path.wstring(), idCleanup->pattern, idCleanup->replacement, true, false);
    for (const auto& op : appliedId.operations) {
        Require(op.oldName != L"Фильм [2024].mp4", "4-digit year [2024] is not treated as video ID");
        Require(op.oldName.find(L".download") == std::wstring::npos, "ID cleanup skips .download");
    }

    // Verify every single suggestion agrees 100% with CollectOperations.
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
    const auto& best = patterns.front();

    const auto reps = SuggestReplacements(best.pattern, true, best.requiresIgnoreCase, entries, best.groups);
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

    // Empty pattern mass-mode templates.
    const auto massReps = SuggestReplacements(L"", false, false, entries);
    Require(std::any_of(massReps.begin(), massReps.end(), [](const auto& r) {
        return r.replaceWholeField && r.replacement == L"Название {n}";
    }), "mass mode offers ready-to-use short counter template");
}
```

- [ ] **Step 2: Build `RenamerTests` to verify failure**

Run: `cmake --build build --config Release --target RenamerTests --parallel 2`
Expected: FAIL (`requiresIgnoreCase`, `replaceWholeField` not declared).

- [ ] **Step 3: Implement smart pattern & replacement engine in `src/RenameSuggestions.h` and `src/RenameSuggestions.cpp`**

Key details to pin cleanly:
- Add `bool requiresIgnoreCase = false;` and `bool replaceWholeField = false;` to `RenameSuggestion`.
- Extension guard constant for non-incomplete downloads:
  `EXT_GROUP = LR"((\.(?!download$|part$|crdownload$|tmp$)[^.]+)$)"`
  and helper `IsIncompleteDownload(const std::wstring& lowerExt)` checking `.download`, `.part`, `.crdownload`, `.tmp`.
- Trailing `[ID]` detection helper `IsVideoIdToken(const std::wstring& inner)`:
  - Length 6..16, all chars in `[A-Za-z0-9_-]`, AND contains at least one ASCII letter (`A-Z`/`a-z`) AND at least one digit (`0-9`) — so `[79725d87]`, `[37ec10b8]`, `[dQw4w9WgXcQ]` return `true`, while `[14]`, `[1-20]`, `[2024]`, `[1080p]` (5 chars), `[FullHD]` (no digits) return `false`!
  - Corresponding ECMAScript regex fragment (valid in MSVC `std::wregex`):
    `ID_TAG_OPT = LR"((?:\s*\[(?=[A-Za-z0-9_-]{6,16}\])(?=[A-Za-z0-9_-]*[A-Za-z])(?=[A-Za-z0-9_-]*[0-9])[A-Za-z0-9_-]{6,16}\])?)"`
    and non-optional `ID_TAG_REQ` for `Убрать [ID] в конце`.
- `ParseEntry`: extract `isDirectory`, `extension`, `isIncompleteDownload`, strip trailing `[ID]` if present (`hasTrailingId`), detect episode slot in priority order:
  1. `LeadingBracket` (`^\[([0-9]+(?:-[0-9]+)?)\]\s*`)
  2. `TrailingBracket` (`\s*\[([0-9]+(?:-[0-9]+)?)\]$`)
  3. `KeywordNumber` (`(?:часть|ч\.?|серия|сер\.?|эпизод|эп\.?|глава|гл\.?|выпуск|ep\.?|episode|part|pt\.?)\s*[#№]?\s*([0-9]+(?:-[0-9]+)?)`)
  4. `TrailingNumber` (`[ ._\-!#№]+([0-9]+)$`)
  5. `TrailingParens` (`\s*\(([0-9]+(?:-[0-9]+)?)\)$`)
  Then normalize remaining `titleCore` (trim separators, collapse `[ ._-]+` to single space, lowercase via `ToLowerCopy`).
- Cluster generation:
  - Group non-incomplete entries with non-empty `titleCore` and a detected slot by `(lowerTitleCore, slotKind, isDirectory)` (also fall back to existing digit-skeleton inference for patterns like `Мой [проект]+_12.txt` where separators/symbols vary, so existing `InferredPatternTests` keeps passing!).
  - Emit cluster for size ≥ 2 (or size 1 if total non-incomplete files ≤ 2 and `hasTrailingId || hasSlot`).
  - Set `requiresIgnoreCase = !ignoreCase && clusterHasMixedCase`.
  - Generate safe linear regex matching the cluster's title core (whitespace/separator runs → `[ ._-]+`), episode number/range capture (`([0-9]+(?:-[0-9]+)?)` if any member has a range, else `([0-9]+)`), `ID_TAG_OPT` if any member or folder has trailing IDs, and `EXT_GROUP` (for files) / `$` (for directories).
- Structural & cleanup templates:
  - `Сезон и серия: S02E03`, `Сезон и серия: 2x03` (keep `groups = {L"Название", L"Номер сезона", L"Номер серии", L"Расширение"}` and preserve existing `SuggestionTests`/`CleanupSuggestionTests` expectations!)
  - `Номер в скобках в конце: … [14]`
  - `Номер в скобках в начале: [14]…`
  - `Номер в конце имени` (updated separator class `[ ._\-!#№]+` + `ID_TAG_OPT` + `EXT_GROUP`)
  - `Убрать [ID] в конце`
  - `Убрать текст в квадратных скобках`, `Убрать номер в начале`, `Заменить разделители пробелом`, `Выделить числа`.
- `Measure(...)`: uses `RenamerCore::CompileRegex(s.pattern, ignoreCase || s.requiresIgnoreCase)`, `RegexSearch`, and `RegexReplace` so every suggestion matches `CollectOperations` 100%.
- Deduplicate by `pattern`, sort globally by `(matchCount DESC, priorityRank ASC)`, cap at 14 (keep all existing test-verified suggestions reachable!).
- `SuggestReplacements`:
  - Emit ready-to-use templates (`replaceWholeField = true`) first (with computed `exampleBefore`/`exampleAfter` using `RegexReplace` / counter 1):
    - Regex mode with recognized groups (`Номер`, `Расширение`, optional `Название` / `Номер сезона` / `Номер серии`): `Короткое имя и номер` (`Название $N$E`), `Короткое имя и [номер]` (`Название [$N]$E`), `Короткое имя и счётчик` (`Название {n}$E`), `Короткое имя и счётчик 01, 02…` (`Название {n:02}$E`), plus `Оставить название и номер` (`$T $N$E`) if a `Название` group exists, and `Сезон и серия (коротко)` (`Название S$SE$Ep$E`) if season+episode exist.
    - Empty pattern mass mode: `Короткое имя и счётчик` (`Название {n}`), `Короткое имя и 01, 02…` (`Название {n:02}`), `Добавить префикс` (`<Префикс `), `Добавить суффикс` (`> суффикс`).
  - Then emit individual tokens (`replaceWholeField = false`): `{n}`, `{n:02}`, `{n:03}`, capture groups `$1`..`$k` (using `RegexSearch` to extract real matched substrings!), `$&`, `$$`.

- [ ] **Step 4: Build and run `RenamerTests`**

Run:
```powershell
cmake --build build --config Release --target RenamerTests --parallel 2
ctest --test-dir build -C Release -R RenamerTests --output-on-failure
```
Expected: `All renamer tests passed` (all old AND new tests pass!).

- [ ] **Step 5: Commit**

```powershell
git add src/RenameSuggestions.h src/RenameSuggestions.cpp tests/RenamerTests.cpp
git commit -m "feat: add smart title-block clustering, ID stripping, and replacement templates"
```

---

### Task 3: Unified App Theme & Synchronized `PreviewTable` Widget

**Files:**
- Create: `src/AppTheme.h`
- Create: `src/PreviewTable.h`
- Create: `src/PreviewTable.cpp`
- Modify: `src/UiRenderer.h`
- Modify: `src/UiRenderer.cpp`
- Modify: `CMakeLists.txt`

**Interfaces:**
- Produces (`src/AppTheme.h`, `namespace AppTheme`):
  - Color constants matching the spec (`WindowBg`, `CardBg`, `CardBorder`, `InputBg`, `InputBorder`, `TextPrimary`, `TextMuted`, `Accent`, `AccentHover`, `AccentPressed`, `Success`, `Danger`, `RowEven`, `RowOdd`, `RowHover`, `RowSelected`, `ConflictBg`) + `ToColorRef(wcw::Color)` + `ToGdiPlus(wcw::Color)`.
  - `wcw::Theme BuildWcwTheme();`
  - `wcw::StyleOverride TextBoxOnCard();`
  - `wcw::StyleOverride SecondaryButtonOnCard();`
  - `wcw::StyleOverride AccentButtonOnCard();`
  - `wcw::StyleOverride CheckboxOnCard();`
  - `wcw::StyleOverride ScrollViewInCard();`
- Produces (`src/PreviewTable.h`, `class PreviewTable`):
  - `bool Create(HWND parent, int id, HINSTANCE hInstance, HFONT uiFont, HFONT monoFont);`
  - `void Destroy();`
  - `void SetBounds(int x, int y, int width, int height);`
  - `void SetData(std::vector<RenamerCore::RenameOperation> operations, std::wstring emptyMessage, std::size_t hiddenCount);`
  - `HWND GetHwnd() const;`
  - `HWND GetScrollView() const;`
  - `int GetRowCount() const;`
  - `int GetSelectedIndex() const;`
  - `void CopySelected(CopyMode mode) const;` (`OldName`, `NewName`, `Both`)
  - Responds to `WM_GETTEXTLENGTH` / `WM_GETTEXT` on its outer container `HWND` by returning the newline-joined `newName` list (or `emptyMessage` when empty) for accessibility and `RenamerUiTests`.
- Produces (`src/UiRenderer.h`):
  - `DrawBackground(HDC hdc, const RECT& rect)` updated to `AppTheme::WindowBg`.
  - `DrawCard(HDC hdc, const RECT& rect, const std::wstring& title = L"", const std::wstring& badgeText = L"", COLORREF badgeColor = RGB(156, 163, 175))` with 10px radius and right-aligned status pill/text.

- [ ] **Step 1: Create `src/AppTheme.h`**

Define the palette constants from the spec and `wcw::Theme` / `wcw::StyleOverride` builders (`surface = CardBg` for `TextBox`/`Button`/`MenuButton`; `background = CardBg` for `Checkbox` per `BooleanControl.cpp:82`).

- [ ] **Step 2: Update `src/UiRenderer.h` and `src/UiRenderer.cpp`**

Update `DrawBackground` and `DrawCard` (10px rounded dark bubble `#222226` with subtle `#34343B` border, optional left title and optional right-aligned summary text/badge). Keep `DrawCustomButton`/`DrawCustomCheckbox`/`DrawEditBorder` temporarily only until Task 4 removes their last callers in `Application.cpp`, OR remove them in Task 4 so Task 3 compiles cleanly standalone.

- [ ] **Step 3: Implement `src/PreviewTable.h` and `src/PreviewTable.cpp`**

Implement `PreviewTable` as an outer container window (`FileRenamerPreviewTable`) owning:
- A sticky column header strip (28dip height, painted with `"Было"` left, `"После замены"` right, subtle divider line).
- A `wcw::ScrollView` filling the remaining height below the header.
- A custom content child window (`FileRenamerPreviewContent`) parented to `wcw::GetScrollContentWindow(m_scrollView)`:
  - Row height `30` DIP (DPI-scaled via `wcw::DipToPx`).
  - Virtualized `WM_PAINT`: compute `firstRow = ps.rcPaint.top / rowHeightPx`, `lastRow = min(rowCount - 1, ps.rcPaint.bottom / rowHeightPx)` and draw only visible rows using double-buffered `HDC` + GDI+.
  - Row visuals:
    - Alternating `RowEven` / `RowOdd`, `RowHover` on hovered row, `RowSelected` on selected row, `ConflictBg` tint on `DuplicateTarget`/`ExistingConflict`.
    - Small drawn folder glyph (gold-muted rounded folder outline) + `\` suffix for `isDirectory`; crisp spacing for files.
    - Left column (`oldName`, `DT_END_ELLIPSIS`), center `→` arrow (`TextMuted` for `Unchanged`, `Accent` for `WillRename`, `Danger` for conflicts), right column (`newName`, `Success` for `WillRename`, `TextMuted` for `Unchanged`, `Danger` + `!` marker for conflicts).
    - Optional final summary row `... и ещё N элементов` when `hiddenCount > 0`.
  - Hover tracking (`WM_MOUSEMOVE` / `WM_MOUSELEAVE`) updating hover row and dynamically updating a `ToolTip` (or `wcw::AttachTooltip` / `ToolTip` class) with the full `oldName → newName` + conflict reason when hovered row is truncated or has a conflict.
  - Mouse wheel forwarded to `m_scrollView` (`WM_MOUSEWHEEL`).
  - Left-click selects row; right-click selects row and opens `wcw::ShowContextMenu` (`Копировать старое имя`, `Копировать новое имя`, `Копировать «Было → Стало»`); `Ctrl+C` copies selected row's new name (or old name if unchanged).
  - Outer container handles `WM_GETTEXTLENGTH` / `WM_GETTEXT` returning newline-joined `newName`s (matching old `m_hResultPreview` semantics for accessibility and UI tests).

- [ ] **Step 4: Register `src/AppTheme.h`, `src/PreviewTable.h`, `src/PreviewTable.cpp` in `CMakeLists.txt` and build**

Run: `cmake --build build --config Release --target FileRenamer --parallel 2`
Expected: Compiles cleanly with zero warnings at `/W4`.

- [ ] **Step 5: Commit**

```powershell
git add CMakeLists.txt src/AppTheme.h src/PreviewTable.h src/PreviewTable.cpp src/UiRenderer.h src/UiRenderer.cpp
git commit -m "feat: add AppTheme palette and synchronized PreviewTable widget"
```

---

### Task 4: Migrate Main Window & Secondary Dialogs to `win32-custom-widgets`

**Files:**
- Modify: `src/Application.h`
- Modify: `src/Application.cpp`
- Modify: `src/UiRenderer.h`
- Modify: `src/UiRenderer.cpp`

**Interfaces:**
- Consumes from Task 1 (`RenamerService`): `CollectResult::changedCount`, `conflictCount`, `regexInvalid`, `OperationStatus`.
- Consumes from Task 3 (`AppTheme`, `PreviewTable`, `UiRenderer`): `BuildWcwTheme`, `TextBoxOnCard`, `SecondaryButtonOnCard`, `AccentButtonOnCard`, `CheckboxOnCard`, `PreviewTable`, `DrawCard` with badge.
- Produces (for Task 5 `ApplicationSuggestions.cpp`):
  - `HWND GetInnerEdit(HWND textBox) const;` — returns `GetWindow(textBox, GW_CHILD)` for `m_hFolderEdit`, `m_hPatternEdit`, `m_hReplacementEdit`.
  - `HWND ResolveTextBox(HWND control) const;` — maps either a `wcw::TextBox` or its inner `EDIT` back to the outer `wcw::TextBox` (`m_hFolderEdit` / `m_hPatternEdit` / `m_hReplacementEdit`).
  - `void SetUseRegex(bool enabled);` and `void SetIgnoreCase(bool enabled);` — update `m_useRegex`/`m_ignoreCase` and sync `wcw::SetChecked` on checkboxes.
  - `GetEditText(HWND)` / `SetEditText(HWND, text)` work seamlessly on `wcw::TextBox` (via `wcw::GetTextBoxText`/`wcw::SetTextBoxText`) AND on standard `EDIT` controls (e.g. `m_hSuggestionDetails`).

- [ ] **Step 1: Initialize `wcw` in `Application::Initialize` and tear down cleanly in `Application::Shutdown`**

- Call `wcw::Initialize(m_hInstance)` and `wcw::SetTheme(AppTheme::BuildWcwTheme())` in `Application::Initialize` before `CreateControls()`.
- In `Application::Shutdown()`, destroy `m_previewTable`, `m_hSuggestionWindow`, secondary windows, and main window (if still alive) BEFORE calling `wcw::Shutdown()`.
- Update `m_hBackgroundBrush` and `m_hCardBrush` to `AppTheme::WindowBg` and `AppTheme::CardBg`.

- [ ] **Step 2: Replace form controls with `wcw` controls and wire `PreviewTable` in `Application::CreateControls`, `OnResize`, `OnPaint`, `HandleMessage`, `OnCommand`, `UpdatePreview`**

- Replace `m_hFolderEdit`, `m_hPatternEdit`, `m_hReplacementEdit` with `wcw::CreateTextBox` (`ID_FOLDER_EDIT = 1001`, `ID_PATTERN_EDIT = 1003`, `ID_REPLACEMENT_EDIT = 1004`), with Russian placeholders from the spec and `AppTheme::TextBoxOnCard()`. Subclass each inner `EDIT` (`GetWindow(tb, GW_CHILD)`) with `TextEditSubclassProc` so `WM_SETFOCUS` / `WM_KILLFOCUS` trigger suggestion lifecycle, `WM_CONTEXTMENU` shows `wcw::ShowContextMenu` (Копировать / Вставить / Выделить всё), and `WM_KEYDOWN`/`WM_CHAR` routing in `Run()` works identically to before (`Tab`, `Enter`, `Esc`, `Up`/`Down`, `Ctrl+Space`, type-anywhere-to-Pattern).
- Replace buttons with `wcw::CreateButton`: `Обзор…` (`1002`), `Подсказки` × 2 (`1011`, `1012` — **both always enabled!**), `Переименовать` (`1007`, `AppTheme::AccentButtonOnCard()`).
- Replace `Справка` (`1010`) with `wcw::CreateMenuButton` holding `{ID_MENU_HELP_HOTKEYS, L"Горячие клавиши"}`, separator, `{ID_MENU_HELP_ABOUT, L"О программе"}`. Handle its `WM_COMMAND` (remember `wcw::MenuButton` sends `WM_COMMAND` with `LOWORD(wParam) == itemId` and `lParam == menuButton`!). Remove `m_hHelpMenu`, `CreateHelpMenu`, `ShowHelpMenu`, and owner-draw `HMENU` boilerplate.
- Replace checkboxes with `wcw::CreateCheckbox` (`ID_REGEX_CHECKBOX = 1005`, `ID_IGNORE_CASE_CHECKBOX = 1006`, `AppTheme::CheckboxOnCard()`). Handle `WM_NOTIFY` via `wcw::DecodeCheckChangedNotification` (and also support `WM_COMMAND` `BN_CLICKED` fallback if helpful, or update tests to click/toggle properly).
- Replace `m_hCurrentLabel`/`m_hResultLabel`/`m_hCurrentPreview`/`m_hResultPreview` with `PreviewTable m_previewTable` (`ID_PREVIEW_TABLE = 1008`, with `ID_RESULT_PREVIEW = 1009` alias or `1008` in `RenamerUiTests`).
- Update `UpdatePreview()`:
  - Call `wcw::SetValidationError(m_hPatternEdit, result.regexInvalid)`.
  - Update card header badge (`m_previewBadgeText`, `m_previewBadgeColor`): e.g. `L"2 конфликта"` in `Danger` when `conflictCount > 0`, `L"14 изменятся"` in `Success` when `changedCount > 0`, else empty.
  - Update `m_statusIsError = result.regexInvalid || result.conflictCount > 0` so `WM_CTLCOLORSTATIC` renders error status in `Danger`.
  - Pass `result.operations`, `result.status`, `hiddenCount` to `m_previewTable.SetData(...)` and invalidate the preview card header region.
- Update `InfoWindowProc` and `MessageWindowProc` to use `AppTheme` colors and `wcw::CreateButton` (`Закрыть`, `Проверить обновления`, primary/secondary dialog buttons).
- Remove dead manual hover/press tracking (`m_hoveredControl`, `m_pressedControl`, `m_buttonHoverAlpha`, `UpdateHoverState`, `IsPointInControl`, `HandlePreviewMouseWheel`) and dead `UiRenderer::DrawCustomButton`, `DrawCustomCheckbox`, `DrawEditBorder`.

- [ ] **Step 3: Build `FileRenamer` and `RenamerTests` to verify clean compilation and unit tests**

Run:
```powershell
cmake --build build --config Release --parallel 2
ctest --test-dir build -C Release -R RenamerTests --output-on-failure
```
Expected: Clean Release build (0 warnings/errors) and `RenamerTests` passes.

- [ ] **Step 4: Commit**

```powershell
git add src/Application.h src/Application.cpp src/UiRenderer.h src/UiRenderer.cpp
git commit -m "feat: migrate main window, preview, and dialogs to win32-custom-widgets"
```

---

### Task 5: Redesigned Suggestion Popup, Selective Auto-Open & End-to-End UI Tests

**Files:**
- Modify: `src/Application.h`
- Modify: `src/ApplicationSuggestions.cpp`
- Modify: `tests/RenamerUiTests.cpp`

**Interfaces:**
- Consumes from Task 2 (`RenameSuggestions`): `RenameSuggestion::requiresIgnoreCase`, `replaceWholeField`, sorted suggestions, replacement templates.
- Consumes from Task 3 (`AppTheme`): dark palette colors & `ScrollViewInCard()`.
- Consumes from Task 4 (`Application`): `GetInnerEdit`, `ResolveTextBox`, `SetUseRegex`, `SetIgnoreCase`, `GetEditText`, `SetEditText`.

- [ ] **Step 1: Redesign `src/ApplicationSuggestions.cpp`**

Implement all spec requirements cleanly:
- **Selective auto-open (`ScheduleSuggestions`):**
  - Identify target `wcw::TextBox` via `ResolveTextBox(GetFocus())`.
  - In `m_hPatternEdit`: auto-schedule ONLY when `m_useRegex == true` (when regex is OFF, user can still open suggestions anytime via the «Подсказки» button or `Ctrl+Space`!).
  - In `m_hReplacementEdit`: auto-schedule ONLY when `TokenStart(text, start, end) < start` (i.e. cursor is actively completing a `$` or `{` token — typing `Клоны` does NOT open the popup!).
- **Explicit open (`ShowSuggestions(HWND target, bool explicitTrigger)`):**
  - Works for `m_hPatternEdit` even when `m_useRegex == false`!
  - For `m_hReplacementEdit`, when user is completing a `$`/`{` token, filter out `replaceWholeField` templates and match prefix against tokens (`$1`, `{n:02}`, …). When not completing a token (explicit open), show ready-to-use templates on top and tokens below.
- **Custom-painted two-line suggestion list (`FileRenamerSuggestionList`):**
  - Replaces raw Win32 `LISTBOX` inside `m_hSuggestionListScroll`'s content window (keep control ID `2301` so UI tests can locate it cleanly).
  - Row height `46` DIP (DPI-scaled):
    - Line 1: `s.title` (left, `DT_END_ELLIPSIS`, bright text) + pill badge on right (`14 из 22` for patterns; `Шаблон` or token text like `$1`/`{n:02}` for replacements).
    - Line 2: muted preview `s.exampleBefore + L" → " + s.exampleAfter` (or `s.description` snippet if no example).
    - Hover highlight + selected row highlight (`AppTheme::RowSelected` with left 3px `Accent` indicator bar).
  - Supports single-click select, double-click apply, wheel forwarding to `m_hSuggestionListScroll`, `WM_MOUSEACTIVATE -> MA_NOACTIVATE`.
  - Keep `m_hSuggestionDetails` (ID `2302`) inside `m_hSuggestionDetailsScroll` (ID `2304`), styled with `AppTheme::CardBg` / `AppTheme::TextPrimary` and `wcw::ScrollView` (`AppTheme::ScrollViewInCard()`).
  - Add helper messages or methods so keyboard `Up`/`Down` (with wrap + auto-scroll into view) updates selection & details cleanly.
- **Smart `ApplySuggestion`:**
  - Pattern target:
    - Always ensure `SetUseRegex(true)`!
    - If `s.requiresIgnoreCase`, call `SetIgnoreCase(true)`!
    - Fill `m_hPatternEdit` and `m_hReplacementEdit`, save `m_groupLabelPattern` & `m_groupLabels`.
    - Focus `m_hReplacementEdit` (its inner `EDIT`) and select `Название` (0..8) if `s.replacement` starts with `Название`.
    - Do NOT auto-open Replacement popup.
  - Replacement target:
    - If `s.replaceWholeField`: replace entire Replacement text with `s.replacement`, and if it starts with `Название`, select `0..8`.
    - Otherwise: complete/insert token at caret in inner `EDIT` (`EM_GETSEL` / `EM_SETSEL` / `EM_REPLACESEL`), preserving all existing edge-case behavior (`$9` → `$2`, `X$&`, `X$$`, `{n:03}`).
  - Call `HideSuggestions()`, reset `m_applyingSuggestion = false`, call `UpdatePreview()`.

- [ ] **Step 2: Update & expand `tests/RenamerUiTests.cpp`**

Update control interaction helpers for `wcw` (`SetTextBox` via inner `EDIT` `GetWindow(control, GW_CHILD)`, checkbox toggle via click/Space, preview check via `PreviewTable` `WM_GETTEXT`), and test all critical flows:
1. **Boosty/clickbait workflow with regex initially OFF:**
   - Fixture contains:
     - `ОН ЖИВЁТ! [14] [79725d87].mp4`
     - `ОН ЖИВЁТ! [15] [a1b2c3d4].mp4`
     - `он живёт! [16] [9f0e1d2c].mp4` (mixed case!)
     - `ОН ЖИВЁТ! [17] [37ec10b8].mp4.download` (incomplete download!)
     - `notes.txt`
   - Click Pattern «Подсказки» button (`1011`) **while regex is OFF** → popup opens immediately, top item is the 3-file block, details mention `Не подходит: notes.txt` (or `.download`).
   - Capture screenshots: `ui-artifacts/main.bmp` and `ui-artifacts/suggestions.bmp`.
   - Press `Enter` → popup closes, regex checkbox is now checked, ignore-case checkbox is now checked (because of mixed-case #16!), Replacement is `Название $1$2` with `Название` selected, preview shows `Название 14.mp4`, `Название 15.mp4`, `Название 16.mp4` (and NOT `.download`), and files on disk are NOT renamed yet.
   - Send held `Enter` (`1LL << 30`) → still does NOT rename.
2. **Primary typing flow does NOT hijack `Enter`:**
   - Type `Клоны` into Replacement (replaces selected `Название` → `Клоны $1$2`).
   - Wait 300ms → verify Replacement popup did **NOT** auto-open!
   - Preview now shows `Клоны 14.mp4`, `Клоны 15.mp4`, `Клоны 16.mp4`.
3. **Replacement popup (explicit templates + `$` / `{n:` token completion + scrollbar drag):**
   - Click Replacement «Подсказки» (`1012`) → popup opens showing full templates (`Название [$1]$2`, etc.) + tokens; test scrollbar overflow, mouse wheel, scrollbar drag preserving focus and keeping popup open!
   - Type `$9` with caret at 7, trigger suggestions → filters to capture groups, `Up`/`Down` wraps and scrolls list, `Enter` replaces `$9` with `$2`.
   - Verify `X$&`, `X$$`, `{n:03}` completion and `Escape` dismissal.
4. **Validation error & conflict preview:**
   - Type invalid regex `[` in Pattern → verify preview shows error status and no crash.
   - Type pattern matching all `.mp4` with replacement `same.mp4` → verify preview displays conflict state without crashing.

- [ ] **Step 3: Build everything and run full CTest suite**

Run:
```powershell
cmake --build build --config Release --parallel 2
ctest --test-dir build -C Release --output-on-failure
```
Expected: `2/2` tests pass (`RenamerTests` + `RenamerUiTests`).

- [ ] **Step 4: Visually inspect captured screenshots**

Run `build\bin\Release\RenamerUiTests.exe build\bin\Release\FileRenamer.exe` (or check `build/ui-artifacts/main.bmp` and `build/ui-artifacts/suggestions.bmp`) and inspect both images via `read_file` to verify alignment, readability, colors, dark scrollbars, badges, and zero visual glitches.

- [ ] **Step 5: Commit**

```powershell
git add src/Application.h src/ApplicationSuggestions.cpp tests/RenamerUiTests.cpp
git commit -m "feat: redesign suggestion popup with two-line rows and selective auto-open"
```

---

## Final Verification Checklist

- [ ] `cmake --build build --config Release --parallel 2` succeeds with zero warnings/errors.
- [ ] `ctest --test-dir build -C Release --output-on-failure` passes 100% (`RenamerTests` + `RenamerUiTests`).
- [ ] Visual inspection of rendered main window and suggestion popup screenshots confirms clean layout, readable contrast, synchronized preview table, and badges.
- [ ] All spec goals and review focus items verified; no stray temporary files in `git status`.
