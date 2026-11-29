#include <windows.h>
#include <filesystem>
#include <fstream>
#include <functional>
#include <iostream>
#include <stdexcept>
#include <string>
#include <vector>

namespace fs = std::filesystem;
bool captureOnDesktop = false;

void Require(bool ok, const char* message) {
    if (!ok) throw std::runtime_error(message);
}

void Wait(const std::function<bool()>& ready, const char* message) {
    for (int i = 0; i < 150; ++i) {
        if (ready()) return;
        Sleep(20);
    }
    Require(false, message);
}

std::wstring Text(HWND window) {
    const auto length = SendMessageW(window, WM_GETTEXTLENGTH, 0, 0);
    std::wstring text(static_cast<size_t>(length) + 1, L'\0');
    SendMessageW(window, WM_GETTEXT, text.size(), reinterpret_cast<LPARAM>(text.data()));
    text.resize(wcslen(text.c_str()));
    return text;
}

HWND InnerEdit(HWND textBox) {
    HWND child = GetWindow(textBox, GW_CHILD);
    return child ? child : textBox;
}

HWND FindControl(HWND parent, int id) {
    struct Search { int id; HWND found = nullptr; } search{ id };
    EnumChildWindows(parent, [](HWND child, LPARAM data) -> BOOL {
        auto& s = *reinterpret_cast<Search*>(data);
        if (GetDlgCtrlID(child) == s.id) { s.found = child; return FALSE; }
        return TRUE;
    }, reinterpret_cast<LPARAM>(&search));
    return search.found;
}

int ClientWidth(HWND window) { RECT r = {}; GetClientRect(window, &r); return r.right; }
int ClientHeight(HWND window) { RECT r = {}; GetClientRect(window, &r); return r.bottom; }

int ContentTop(HWND content) {
    RECT r = {};
    GetWindowRect(content, &r);
    MapWindowPoints(nullptr, GetParent(content), reinterpret_cast<POINT*>(&r), 2);
    return r.top;
}

int ContentLeft(HWND content) {
    RECT r = {};
    GetWindowRect(content, &r);
    MapWindowPoints(nullptr, GetParent(content), reinterpret_cast<POINT*>(&r), 2);
    return r.left;
}

struct WindowSearch { DWORD processId; const wchar_t* className; HWND result = nullptr; };
HWND FindProcessWindow(DWORD processId, const wchar_t* className) {
    WindowSearch search{ processId, className };
    EnumWindows([](HWND window, LPARAM data) -> BOOL {
        auto& s = *reinterpret_cast<WindowSearch*>(data);
        DWORD pid = 0;
        GetWindowThreadProcessId(window, &pid);
        wchar_t name[128] = {};
        GetClassNameW(window, name, 128);
        if (pid == s.processId && wcscmp(name, s.className) == 0) { s.result = window; return FALSE; }
        return TRUE;
    }, reinterpret_cast<LPARAM>(&search));
    return search.result;
}

void Capture(HWND window, const fs::path& path) {
    RECT rect = {};
    GetWindowRect(window, &rect);
    const int width = rect.right - rect.left, height = rect.bottom - rect.top;
    if (width <= 0 || height <= 0) return;
    HDC screen = GetDC(nullptr), memory = CreateCompatibleDC(screen);
    BITMAPINFO info = {};
    info.bmiHeader.biSize = sizeof(BITMAPINFOHEADER);
    info.bmiHeader.biWidth = width;
    info.bmiHeader.biHeight = -height;
    info.bmiHeader.biPlanes = 1;
    info.bmiHeader.biBitCount = 32;
    void* pixels = nullptr;
    HBITMAP bitmap = CreateDIBSection(screen, &info, DIB_RGB_COLORS, &pixels, nullptr, 0);
    HGDIOBJ previous = SelectObject(memory, bitmap);
    if (captureOnDesktop) {
        RedrawWindow(window, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
        HDC source = GetWindowDC(window);
        BitBlt(memory, 0, 0, width, height, source, 0, 0, SRCCOPY);
        ReleaseDC(window, source);
    } else {
        PrintWindow(window, memory, 2);
    }
    BITMAPFILEHEADER header = {};
    header.bfType = 0x4d42;
    header.bfOffBits = sizeof(header) + sizeof(BITMAPINFOHEADER);
    header.bfSize = header.bfOffBits + width * height * 4;
    std::ofstream out(path, std::ios::binary);
    out.write(reinterpret_cast<const char*>(&header), sizeof(header));
    out.write(reinterpret_cast<const char*>(&info.bmiHeader), sizeof(BITMAPINFOHEADER));
    out.write(static_cast<const char*>(pixels), static_cast<std::streamsize>(width) * height * 4);
    SelectObject(memory, previous);
    DeleteObject(bitmap);
    DeleteDC(memory);
    ReleaseDC(nullptr, screen);
}

int wmain(int argc, wchar_t** argv) {
    PROCESS_INFORMATION process = {};
    const auto fixture = fs::temp_directory_path() / (L"FileRenamer-ui-" + std::to_wstring(GetCurrentProcessId()));
    HWND main = nullptr;
    bool fixtureCreated = false;
    const HDESK originalDesktop = GetThreadDesktop(GetCurrentThreadId());
    HDESK testDesktop = nullptr;
    int outcome = 0;

    try {
        captureOnDesktop = argc == 3 && std::wstring(argv[2]) == L"--capture-on-desktop";
        Require(argc == 2 || captureOnDesktop, "application path required");
        fixtureCreated = fs::create_directory(fixture);
        Require(fixtureCreated, "create unique test folder");

        std::ofstream(fixture / L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ! [14] [79725d87].mp4") << "test";
        std::ofstream(fixture / L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ! [15] [a1b2c3d4].mp4") << "test";
        std::ofstream(fixture / L"он живёт лучшую жизнь! [16] [9f0e1d2c].mp4") << "test";
        std::ofstream(fixture / L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ! [17] [37ec10b8].mp4.download") << "test";
        std::ofstream(fixture / L"ИНЖЕНЕР СОЗДАЛ ЯДЕРКУ В СРЕДНЕВЕКОВЬЕ С ПОМОЩЬЮ ВЕДЬМ И ЗАХВАТИЛ ВСЮ ИМПЕРИЮ!.mp4") << "test";
        std::ofstream(fixture / L"notes.txt") << "test";
        fs::create_directory(fixture / L"thumbnails");

        std::wstring desktopName = L"FileRenamerTest-" + std::to_wstring(GetCurrentProcessId());
        if (!captureOnDesktop) {
            testDesktop = CreateDesktopW(desktopName.c_str(), nullptr, nullptr, 0, GENERIC_ALL, nullptr);
            Require(testDesktop && SetThreadDesktop(testDesktop), "create isolated test desktop");
        }

        STARTUPINFOW startup = {};
        startup.cb = sizeof(startup);
        startup.dwFlags = STARTF_USESHOWWINDOW;
        startup.wShowWindow = SW_SHOWNOACTIVATE;
        startup.lpDesktop = captureOnDesktop ? nullptr : desktopName.data();
        std::wstring command = L"\"" + std::wstring(argv[1]) + L"\"";
        Require(CreateProcessW(nullptr, command.data(), nullptr, nullptr, FALSE, 0, nullptr, nullptr, &startup, &process),
                "launch application");
        WaitForInputIdle(process.hProcess, 5000);
        Wait([&] {
            main = FindProcessWindow(process.dwProcessId, L"FileRenamerWinApiClass");
            return main != nullptr && IsWindowVisible(main) && GetDlgItem(main, 1008) != nullptr;
        }, "main window is visible and initialized");
        // Round-trip a message so wWinMain finishes initial RedrawWindow + uncloak before capture.
        SendMessageW(main, WM_NULL, 0, 0);
        fs::create_directories(L"ui-artifacts");
        Capture(main, L"ui-artifacts/startup.bmp");

        auto control = [&](int id) { return GetDlgItem(main, id); };
        HWND folderEdit = InnerEdit(control(1001));
        HWND patternEdit = InnerEdit(control(1003));
        HWND replacementEdit = InnerEdit(control(1004));
        HWND previewTable = control(1008);
        Require(folderEdit && patternEdit && replacementEdit && previewTable, "core WCW controls exist");

        // 1. Pattern suggestions work immediately even while regex checkbox is OFF.
        Require(IsWindowEnabled(control(1011)) != FALSE, "pattern suggestions button is enabled without regex");
        SendMessageW(folderEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(fixture.c_str()));
        Wait([&] { return Text(previewTable).find(L"notes.txt") != std::wstring::npos; }, "folder preview populated");

        // Verify PreviewTable exposes horizontal scrollbar for very long filenames and scrolls cleanly.
        HWND previewScroll = FindControl(previewTable, 2401);
        Require(previewScroll != nullptr, "preview ScrollView exists");
        HWND previewViewport = GetWindow(previewScroll, GW_CHILD);
        HWND previewContent = previewViewport ? GetWindow(previewViewport, GW_CHILD) : nullptr;
        Require(previewViewport && previewContent, "preview scroll viewport and content exist");
        Require(ClientHeight(previewScroll) > ClientHeight(previewViewport),
                "long filenames reveal horizontal scrollbar in preview table");
        SendMessageW(previewScroll, WM_MOUSEWHEEL, MAKEWPARAM(MK_SHIFT, static_cast<WORD>(-WHEEL_DELTA)), 0);
        Wait([&] { return ContentLeft(previewContent) < 0; }, "Shift+Wheel scrolls preview table horizontally");
        Capture(main, L"ui-artifacts/preview-hscroll.bmp");
        SendMessageW(previewScroll, WM_MOUSEWHEEL, MAKEWPARAM(MK_SHIFT, static_cast<WORD>(WHEEL_DELTA)), 0);

        SendMessageW(main, WM_COMMAND, MAKEWPARAM(1011, BN_CLICKED), reinterpret_cast<LPARAM>(control(1011)));
        HWND popup = nullptr;
        Wait([&] { popup = FindProcessWindow(process.dwProcessId, L"FileRenamerSuggestions"); return popup && IsWindowVisible(popup); },
             "pattern suggestions button opens popup even with regex off");

        HWND list = FindControl(popup, 2301);
        HWND details = FindControl(popup, 2302);
        HWND listScroll = FindControl(popup, 2303);
        HWND detailsScroll = FindControl(popup, 2304);
        Require(list && details && listScroll && detailsScroll, "suggestion controls exist");
        Require((GetWindowLongPtrW(details, GWL_STYLE) & WS_VSCROLL) == 0,
                "suggestion details must not show a native light scrollbar");
        Require((GetWindowLongPtrW(list, GWL_STYLE) & WS_VSCROLL) == 0,
                "suggestion list must not show a native light scrollbar");

        // Verify custom scrollbar hides/reveals and drag preserves focus.
        HWND detailsContent = GetParent(details);
        HWND detailsViewport = GetParent(detailsContent);
        RECT scrollBounds = {};
        GetWindowRect(detailsScroll, &scrollBounds);
        MapWindowPoints(nullptr, popup, reinterpret_cast<POINT*>(&scrollBounds), 2);
        MoveWindow(detailsScroll, scrollBounds.left, scrollBounds.top,
                   scrollBounds.right - scrollBounds.left, 44, TRUE);
        Require(ClientWidth(detailsScroll) > ClientWidth(detailsViewport), "overflow reveals custom scrollbar");
        SendMessageW(details, WM_MOUSEWHEEL, MAKEWPARAM(0, static_cast<WORD>(-WHEEL_DELTA)), 0);
        Require(ContentTop(detailsContent) < 0, "wheel moves description in custom viewport");
        const int barX = ClientWidth(detailsScroll) - 6;
        SendMessageW(detailsScroll, WM_LBUTTONDOWN, MK_LBUTTON, MAKELPARAM(barX, 8));
        SendMessageW(detailsScroll, WM_MOUSEMOVE, MK_LBUTTON, MAKELPARAM(barX, 38));
        SendMessageW(detailsScroll, WM_LBUTTONUP, 0, MAKELPARAM(barX, 38));
        Require(IsWindowVisible(popup) && ContentTop(detailsContent) < 0, "scrollbar drag keeps completion popup open");
        GUITHREADINFO gui = { sizeof(GUITHREADINFO) };
        GetGUIThreadInfo(GetWindowThreadProcessId(main, nullptr), &gui);
        Require(gui.hwndFocus == patternEdit, "scrollbar drag preserves edit focus");
        MoveWindow(detailsScroll, scrollBounds.left, scrollBounds.top,
                   scrollBounds.right - scrollBounds.left, scrollBounds.bottom - scrollBounds.top, TRUE);

        Require(Text(details).find(L"ОН ЖИВЁТ") != std::wstring::npos, "suggestion includes actual filename");
        fs::create_directories(L"ui-artifacts");
        Capture(popup, L"ui-artifacts/suggestions.bmp");

        // Scroll suggestion list slightly down and capture to verify pills/rows stay aligned.
        SendMessageW(list, WM_MOUSEWHEEL, MAKEWPARAM(0, static_cast<WORD>(-WHEEL_DELTA)), 0);
        Capture(popup, L"ui-artifacts/suggestions-scrolled.bmp");
        SendMessageW(list, WM_MOUSEWHEEL, MAKEWPARAM(0, static_cast<WORD>(WHEEL_DELTA)), 0);

        // 2. Enter applies top block suggestion: auto-enables regex AND ignoreCase for mixed-case cluster.
        PostMessageW(patternEdit, WM_KEYDOWN, VK_RETURN, 0);
        Wait([&] { return !IsWindowVisible(popup); }, "Enter closes popup after applying");
        Require(Text(replacementEdit) == L"Название $1$2", "Enter fills short replacement template");
        Wait([&] {
            const auto t = Text(previewTable);
            return t.find(L"Название 14.mp4") != std::wstring::npos &&
                   t.find(L"Название 15.mp4") != std::wstring::npos &&
                   t.find(L"Название 16.mp4") != std::wstring::npos;
        }, "preview shows all 3 matched episodes including mixed-case Cyrillic");
        Require(Text(previewTable).find(L".download") == std::wstring::npos,
                "incomplete .mp4.download excluded from cluster match");
        Require(fs::exists(fixture / L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ! [14] [79725d87].mp4"),
                "Enter in popup must not rename files");

        // Held Enter must not rename after applying suggestion.
        PostMessageW(replacementEdit, WM_KEYDOWN, VK_RETURN, static_cast<LPARAM>(1LL << 30));
        Sleep(80);
        Require(fs::exists(fixture / L"ОН ЖИВЁТ ЛУЧШУЮ ЖИЗНЬ! [14] [79725d87].mp4"),
                "held Enter must not rename after applying suggestion");

        // 3. Typing a short name ("Клоны") replaces pre-selected "Название" and does NOT auto-open popup!
        SendMessageW(replacementEdit, EM_REPLACESEL, TRUE, reinterpret_cast<LPARAM>(L"Клоны"));
        Wait([&] { return Text(replacementEdit) == L"Клоны $1$2"; }, "typing replaces selected Название placeholder");
        Sleep(320);
        Require(!IsWindowVisible(popup), "typing normal text in Replacement must not auto-open popup");
        Wait([&] {
            const auto t = Text(previewTable);
            return t.find(L"Клоны 14.mp4") != std::wstring::npos &&
                   t.find(L"Клоны 16.mp4") != std::wstring::npos;
        }, "preview reflects short Russian name with original numbers");
        Capture(main, L"ui-artifacts/main.bmp");

        // 4. Replacement suggestions via button: ready-to-use templates + $ token completion + keyboard wrap.
        SendMessageW(replacementEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L"Серия $9"));
        SendMessageW(replacementEdit, EM_SETSEL, 7, 7);
        SendMessageW(main, WM_COMMAND, MAKEWPARAM(1012, BN_CLICKED), reinterpret_cast<LPARAM>(control(1012)));
        Wait([&] { return IsWindowVisible(popup); }, "replacement suggestions open");
        Require(Text(details).find(L"группы 1") != std::wstring::npos, "typed dollar filters to capture groups");
        PostMessageW(replacementEdit, WM_KEYDOWN, VK_DOWN, 0);
        Wait([&] { return Text(details).find(L"группы 2") != std::wstring::npos; }, "Down selects second capture group");
        PostMessageW(replacementEdit, WM_KEYDOWN, VK_RETURN, 0);
        Wait([&] { return !IsWindowVisible(popup) && Text(replacementEdit) == L"Серия $2"; },
             "completion inside a token replaces it cleanly");

        // Explicit Replacement suggestions without active token show ready-to-use templates first.
        SendMessageW(replacementEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L""));
        SendMessageW(replacementEdit, EM_SETSEL, 0, 0);
        SendMessageW(main, WM_COMMAND, MAKEWPARAM(1012, BN_CLICKED), reinterpret_cast<LPARAM>(control(1012)));
        Wait([&] { return IsWindowVisible(popup); }, "explicit replacement popup opens");
        Require(Text(details).find(L"Шаблон: Название $1$2") != std::wstring::npos,
                "explicit replacement popup leads with ready-to-use short template");
        const HWND listContent = GetParent(list);
        Require(ClientWidth(listScroll) > ClientWidth(GetParent(listContent)),
                "long suggestion list uses custom scrollbar");
        PostMessageW(replacementEdit, WM_KEYDOWN, VK_UP, 0);
        Wait([&] { return ContentTop(listContent) < 0; }, "keyboard wrap scrolls last suggestion into view");
        PostMessageW(replacementEdit, WM_KEYDOWN, VK_DOWN, 0);
        Wait([&] { return ContentTop(listContent) == 0; }, "wrapping back scrolls to top");
        PostMessageW(replacementEdit, WM_KEYDOWN, VK_ESCAPE, 0);
        Wait([&] { return !IsWindowVisible(popup); }, "Escape closes popup");

        // 5. Special dollar tokens ($&, $$) complete without duplication.
        for (const auto* value : { L"X$&", L"X$$" }) {
            SendMessageW(replacementEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(value));
            SendMessageW(replacementEdit, EM_SETSEL, 3, 3);
            SendMessageW(main, WM_COMMAND, MAKEWPARAM(1012, BN_CLICKED), reinterpret_cast<LPARAM>(control(1012)));
            Wait([&] { return IsWindowVisible(popup); }, "special dollar popup opens");
            PostMessageW(replacementEdit, WM_KEYDOWN, VK_RETURN, 0);
            Wait([&] { return !IsWindowVisible(popup); }, "special dollar completion closes popup");
            Require(Text(replacementEdit) == value, "special dollar token completed without duplication");
        }

        // 6. Conflict preview & invalid regex validation error do not crash.
        SendMessageW(patternEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L"^.*\\.mp4$"));
        SendMessageW(replacementEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L"same.mp4"));
        Wait([&] { return Text(previewTable).find(L"same.mp4") != std::wstring::npos; }, "conflict preview renders");
        Capture(main, L"ui-artifacts/conflict.bmp");

        SendMessageW(patternEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L"[invalid"));
        Wait([&] { return Text(previewTable).empty(); }, "invalid regex clears preview cleanly");

        // 7. Real rename shows non-blocking animated toast (no modal MessageBox) and renames file.
        SendMessageW(patternEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L"^notes\\.txt$"));
        SendMessageW(replacementEdit, WM_SETTEXT, 0, reinterpret_cast<LPARAM>(L"notes_renamed.txt"));
        Wait([&] { return Text(previewTable).find(L"notes_renamed.txt") != std::wstring::npos; },
             "rename target appears in preview");
        SendMessageW(main, WM_COMMAND, MAKEWPARAM(1007, BN_CLICKED), reinterpret_cast<LPARAM>(control(1007)));
        HWND toast = nullptr;
        Wait([&] {
            toast = FindProcessWindow(process.dwProcessId, L"FileRenamerToast");
            return toast && IsWindowVisible(toast);
        }, "successful rename shows animated toast notification");
        Require(IsWindowEnabled(main) != FALSE, "toast does not disable or block main window");
        Require(fs::exists(fixture / L"notes_renamed.txt"), "file was renamed on disk");
        Sleep(220); // let fade-in finish before capture
        Capture(toast, L"ui-artifacts/toast.bmp");

        std::cout << "All UI smoke checks passed\n";
    } catch (const std::exception& error) {
        std::cerr << "FAIL: " << error.what() << '\n';
        outcome = 1;
    }

    if (main) PostMessageW(main, WM_CLOSE, 0, 0);
    if (process.hProcess) {
        if (WaitForSingleObject(process.hProcess, 2000) == WAIT_TIMEOUT) TerminateProcess(process.hProcess, 1);
        CloseHandle(process.hProcess);
        CloseHandle(process.hThread);
    }
    std::error_code ec;
    if (fixtureCreated) fs::remove_all(fixture, ec);
    if (testDesktop) {
        SetThreadDesktop(originalDesktop);
        CloseDesktop(testDesktop);
    }
    return outcome;
}
