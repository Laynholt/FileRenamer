#include "Application.h"

#include "AppTheme.h"
#include "ExplorerPathProvider.h"
#include "RenamerService.h"
#include "ToolTip.h"
#include "UiRenderer.h"
#include "UpdateService.h"
#include "resource.h"

#include <wcw/Controls.h>
#include <wcw/Geometry.h>
#include <wcw/Runtime.h>

#include <windowsx.h>
#include <commctrl.h>
#include <dwmapi.h>
#include <objidl.h>
#include <gdiplus.h>
#include <objbase.h>
#include <shellapi.h>
#include <shobjidl.h>

#include <algorithm>
#include <array>
#include <cstdint>
#include <cwctype>
#include <filesystem>

#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "gdiplus.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")
#pragma comment(lib, "shell32.lib")

namespace fs = std::filesystem;

namespace {
const wchar_t* WINDOW_CLASS_NAME = L"FileRenamerWinApiClass";
const wchar_t* INFO_WINDOW_CLASS_NAME = L"FileRenamerInfoWindowClass";
const wchar_t* MESSAGE_WINDOW_CLASS_NAME = L"FileRenamerMessageWindowClass";
const wchar_t* APP_VERSION = L"1.2.1";

enum ControlId {
    ID_FOLDER_EDIT = 1001,
    ID_BROWSE_BUTTON = 1002,
    ID_PATTERN_EDIT = 1003,
    ID_REPLACEMENT_EDIT = 1004,
    ID_REGEX_CHECKBOX = 1005,
    ID_IGNORE_CASE_CHECKBOX = 1006,
    ID_RENAME_BUTTON = 1007,
    ID_PREVIEW_TABLE = 1008,
    ID_HELP_BUTTON = 1010,
    ID_PATTERN_SUGGESTIONS = 1011,
    ID_REPLACEMENT_SUGGESTIONS = 1012
};

enum MenuId {
    ID_MENU_HELP_HOTKEYS = 2001,
    ID_MENU_HELP_ABOUT = 2002,
    ID_MENU_CONTEXT_COPY = 2004,
    ID_MENU_CONTEXT_PASTE = 2005,
    ID_MENU_CONTEXT_SELECT_ALL = 2006
};

enum InfoControlId {
    ID_INFO_TEXT = 2101,
    ID_INFO_CLOSE = 2102,
    ID_INFO_CHECK_UPDATES = 2103
};

enum MessageControlId {
    ID_MESSAGE_TEXT = 2201,
    ID_MESSAGE_PRIMARY = 2202,
    ID_MESSAGE_SECONDARY = 2203
};

struct InfoWindowState {
    Application* owner;
    int kind;
    HWND closeButton;
    HWND checkUpdatesButton;
    HFONT headingFont;
    HFONT sectionFont;
    HFONT bodyFont;
    HFONT smallFont;
    HFONT keyFont;
    HICON appIcon;
    RECT linkRect;
    bool linkHovered;
    bool trackingMouse;
};

struct MessageWindowState {
    Application* owner;
    HWND textControl;
    HWND primaryButton;
    HWND secondaryButton;
    HFONT font;
    HBRUSH editBrush;
    std::wstring text;
    std::wstring primaryButtonText;
    std::wstring secondaryButtonText;
    bool hasSecondaryButton;
    int result;
    int* resultOut;
};

constexpr UINT_PTR TEXT_CONTEXT_SUBCLASS_ID = 1;
constexpr UINT WM_APP_FOLDER_CONTENT_CHANGED = WM_APP + 1;
constexpr UINT WM_APP_UPDATE_CHECK_COMPLETED = WM_APP + 2;
constexpr UINT WM_APP_UPDATE_INSTALL_COMPLETED = WM_APP + 3;
constexpr UINT WM_APP_SYNC_EXPLORER = WM_APP + 4;
constexpr UINT WM_APP_UPDATE_PROGRESS = WM_APP + 5;

struct UpdateInstallResult {
    bool success;
    bool canceled;
    std::wstring errorMessage;
};

std::wstring Trim(const std::wstring& text) {
    size_t begin = 0;
    while (begin < text.size() && std::iswspace(text[begin])) {
        ++begin;
    }

    size_t end = text.size();
    while (end > begin && std::iswspace(text[end - 1])) {
        --end;
    }

    return text.substr(begin, end - begin);
}

std::wstring PathCompareKey(const std::wstring& rawPath) {
    if (rawPath.empty()) {
        return L"";
    }

    std::error_code absoluteEc;
    const fs::path absolutePath = fs::absolute(fs::path(rawPath), absoluteEc);
    const std::wstring key = absoluteEc
        ? fs::path(rawPath).lexically_normal().wstring()
        : absolutePath.lexically_normal().wstring();
    return RenamerCore::ToLowerCopy(key);
}

void CopyEditSelectionToClipboard(HWND editControl) {
    if (!editControl || !IsWindow(editControl)) return;
    const int textLength = GetWindowTextLengthW(editControl);
    if (textLength <= 0) return;

    std::wstring controlText(static_cast<size_t>(textLength) + 1, L'\0');
    GetWindowTextW(editControl, controlText.data(), textLength + 1);
    controlText.resize(static_cast<size_t>(textLength));

    DWORD selectionStart = 0;
    DWORD selectionEnd = 0;
    SendMessageW(editControl, EM_GETSEL, reinterpret_cast<WPARAM>(&selectionStart), reinterpret_cast<LPARAM>(&selectionEnd));

    std::wstring textToCopy = controlText;
    if (selectionEnd > selectionStart) {
        const size_t start = (std::min)(static_cast<size_t>(selectionStart), controlText.size());
        const size_t end = (std::min)(static_cast<size_t>(selectionEnd), controlText.size());
        if (end > start) {
            textToCopy = controlText.substr(start, end - start);
        }
    }

    HWND host = GetAncestor(editControl, GA_ROOT);
    if (OpenClipboard(host ? host : editControl)) {
        EmptyClipboard();
        const size_t bytes = (textToCopy.size() + 1) * sizeof(wchar_t);
        HGLOBAL memory = GlobalAlloc(GMEM_MOVEABLE, bytes);
        if (memory) {
            void* memoryData = GlobalLock(memory);
            if (memoryData) {
                wcscpy_s(static_cast<wchar_t*>(memoryData), textToCopy.size() + 1, textToCopy.c_str());
                GlobalUnlock(memory);
                if (!SetClipboardData(CF_UNICODETEXT, memory)) {
                    GlobalFree(memory);
                }
            } else {
                GlobalFree(memory);
            }
        }
        CloseClipboard();
    }
}

HWND g_activeContextEdit = nullptr;

constexpr DWORD kDwmUseImmersiveDarkMode = 20;
constexpr wchar_t kRepoDisplayText[] = L"github.com/Laynholt/FileRenamer";
constexpr wchar_t kRepoUrl[] = L"https://github.com/Laynholt/FileRenamer";

void EnableDarkTitleBar(HWND hwnd) {
    if (!hwnd) return;
    const BOOL darkMode = TRUE;
    DwmSetWindowAttribute(hwnd, kDwmUseImmersiveDarkMode, &darkMode, sizeof(darkMode));
}

void AddInfoRoundedPath(Gdiplus::GraphicsPath& path, float x, float y, float w, float h, float r) {
    if (w <= 0.0f || h <= 0.0f) return;
    r = (std::min)(r, (std::min)(w, h) * 0.5f);
    if (r <= 0.0f) {
        path.AddRectangle(Gdiplus::RectF(x, y, w, h));
        return;
    }
    const float d = r * 2.0f;
    path.AddArc(x, y, d, d, 180.0f, 90.0f);
    path.AddArc(x + w - d, y, d, d, 270.0f, 90.0f);
    path.AddArc(x + w - d, y + h - d, d, d, 0.0f, 90.0f);
    path.AddArc(x, y + h - d, d, d, 90.0f, 90.0f);
    path.CloseFigure();
}

void FillAndStrokeRounded(Gdiplus::Graphics& g, float x, float y, float w, float h, float r,
                          wcw::Color fill, wcw::Color border, bool drawBorder = true) {
    g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
    g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);
    const float inset = drawBorder ? 0.5f : 0.0f;
    Gdiplus::GraphicsPath path;
    AddInfoRoundedPath(path, x + inset, y + inset, w - inset * 2.0f, h - inset * 2.0f,
                       (std::max)(0.0f, r - inset));
    Gdiplus::SolidBrush brush(AppTheme::ToGdiPlus(fill));
    g.FillPath(&brush, &path);
    if (drawBorder) {
        Gdiplus::Pen pen(AppTheme::ToGdiPlus(border), 1.0f);
        pen.SetAlignment(Gdiplus::PenAlignmentCenter);
        g.DrawPath(&pen, &path);
    }
}

void DrawKeycapChip(HDC memDC, HFONT font, int& cursorX, int centerY, const wchar_t* label, bool accentStyle = false) {
    HGDIOBJ oldFont = SelectObject(memDC, font);
    SIZE sz = {};
    GetTextExtentPoint32W(memDC, label, static_cast<int>(wcslen(label)), &sz);
    const int chipW = (std::max)(24, static_cast<int>(sz.cx) + 14);
    const int chipH = 22;
    const int chipY = centerY - chipH / 2;

    {
        Gdiplus::Graphics g(memDC);
        const wcw::Color fill = accentStyle ? AppTheme::BadgeBg : wcw::Color::FromRgb(0x2A, 0x2C, 0x36);
        const wcw::Color border = accentStyle ? wcw::Color::FromRgb(0x3D, 0x4E, 0x6E) : wcw::Color::FromRgb(0x45, 0x48, 0x58);
        FillAndStrokeRounded(g, static_cast<float>(cursorX), static_cast<float>(chipY),
                             static_cast<float>(chipW), static_cast<float>(chipH), 5.0f, fill, border, true);
    }

    SetBkMode(memDC, TRANSPARENT);
    SelectObject(memDC, font);
    SetTextColor(memDC, AppTheme::ToColorRef(accentStyle ? AppTheme::BadgeText : AppTheme::TextPrimary));
    RECT textRc = { cursorX, chipY, cursorX + chipW, chipY + chipH };
    DrawTextW(memDC, label, -1, &textRc, DT_SINGLELINE | DT_VCENTER | DT_CENTER | DT_NOPREFIX);
    SelectObject(memDC, oldFont);
    cursorX += chipW;
}

void DrawInlineSeparator(HDC memDC, HFONT font, int& cursorX, int centerY, const wchar_t* sep) {
    HGDIOBJ oldFont = SelectObject(memDC, font);
    SIZE sz = {};
    GetTextExtentPoint32W(memDC, sep, static_cast<int>(wcslen(sep)), &sz);
    const int w = sz.cx + 8;
    SetBkMode(memDC, TRANSPARENT);
    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
    RECT rc = { cursorX, centerY - 10, cursorX + w, centerY + 10 };
    DrawTextW(memDC, sep, -1, &rc, DT_SINGLELINE | DT_VCENTER | DT_CENTER | DT_NOPREFIX);
    SelectObject(memDC, oldFont);
    cursorX += w;
}

} // namespace

Application::Application() = default;

Application::~Application() {
    Shutdown();
}

bool Application::Initialize(HINSTANCE hInstance) {
    m_hInstance = hInstance;

    Gdiplus::GdiplusStartupInput gdiplusStartupInput;
    if (Gdiplus::GdiplusStartup(&m_gdiplusToken, &gdiplusStartupInput, nullptr) != Gdiplus::Ok) {
        MessageBox(nullptr, L"Не удалось инициализировать GDI+", L"Ошибка", MB_OK | MB_ICONERROR);
        return false;
    }

    const HRESULT comResult = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (SUCCEEDED(comResult)) {
        m_comInitialized = true;
    }

    INITCOMMONCONTROLSEX icex = {};
    icex.dwSize = sizeof(icex);
    icex.dwICC = ICC_WIN95_CLASSES;
    InitCommonControlsEx(&icex);

    if (!wcw::Initialize(m_hInstance)) {
        MessageBox(nullptr, L"Не удалось инициализировать виджеты интерфейса", L"Ошибка", MB_OK | MB_ICONERROR);
        return false;
    }
    m_widgetsInitialized = true;
    wcw::SetTheme(AppTheme::BuildWcwTheme());

    m_hBackgroundBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::WindowBg));
    m_hCardBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::CardBg));

    WNDCLASSEX wcex = {};
    wcex.cbSize = sizeof(wcex);
    wcex.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    wcex.lpfnWndProc = WindowProc;
    wcex.hInstance = m_hInstance;
    wcex.hIcon = LoadIcon(m_hInstance, MAKEINTRESOURCE(IDI_MAIN_ICON));
    wcex.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wcex.hbrBackground = m_hBackgroundBrush;
    wcex.lpszClassName = WINDOW_CLASS_NAME;
    wcex.hIconSm = LoadIcon(m_hInstance, MAKEINTRESOURCE(IDI_MAIN_ICON));

    if (!RegisterClassEx(&wcex) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
        MessageBox(nullptr, L"Не удалось зарегистрировать класс окна", L"Ошибка", MB_OK | MB_ICONERROR);
        return false;
    }

    const int windowWidth = 980;
    const int windowHeight = 640;
    const int x = (GetSystemMetrics(SM_CXSCREEN) - windowWidth) / 2;
    const int y = (GetSystemMetrics(SM_CYSCREEN) - windowHeight) / 2;

    m_hWnd = CreateWindowEx(
        0,
        WINDOW_CLASS_NAME,
        Application::WINDOW_TITLE,
        WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
        x,
        y,
        windowWidth,
        windowHeight,
        nullptr,
        nullptr,
        m_hInstance,
        this
    );

    if (!m_hWnd) {
        MessageBox(nullptr, L"Не удалось создать главное окно", L"Ошибка", MB_OK | MB_ICONERROR);
        return false;
    }
    EnableDarkTitleBar(m_hWnd);
    SetWindowTextW(m_hWnd, Application::WINDOW_TITLE);

    CreateControls();
    if (!RegisterInfoWindowClass()) {
        MessageBox(nullptr, L"Не удалось зарегистрировать класс информационного окна", L"Ошибка", MB_OK | MB_ICONERROR);
        return false;
    }
    if (!RegisterMessageWindowClass()) {
        MessageBox(nullptr, L"Не удалось зарегистрировать класс диалога сообщений", L"Ошибка", MB_OK | MB_ICONERROR);
        return false;
    }

    RECT clientRect = {};
    GetClientRect(m_hWnd, &clientRect);
    OnResize(clientRect.right - clientRect.left, clientRect.bottom - clientRect.top);

    PrefillFolderFromExplorer();
    UpdatePreview();
    SetTimer(m_hWnd, EXPLORER_SYNC_TIMER_ID, EXPLORER_SYNC_INTERVAL_MS, nullptr);
    return true;
}

int Application::Run() {
    MSG msg = {};
    while (GetMessage(&msg, nullptr, 0, 0)) {
        if (msg.message == WM_LBUTTONDOWN && m_hSuggestionWindow && IsWindowVisible(m_hSuggestionWindow)) {
            const HWND targetEdit = GetInnerEdit(m_suggestionTarget);
            const bool insidePopup = msg.hwnd == m_hSuggestionWindow || IsChild(m_hSuggestionWindow, msg.hwnd);
            const bool insideTarget = msg.hwnd == m_suggestionTarget || (targetEdit && msg.hwnd == targetEdit);
            const bool onTriggerBtn = msg.hwnd == m_hPatternSuggestionsButton || msg.hwnd == m_hReplacementSuggestionsButton;
            if (!insidePopup && !insideTarget && !onTriggerBtn) {
                HideSuggestions();
            }
        }
        if (m_tooltil) {
            m_tooltil->RelayEvent(msg);
        }

        bool handled = false;
        if ((msg.message == WM_KEYDOWN || msg.message == WM_CHAR) &&
            (msg.hwnd == m_hWnd || (m_hWnd && IsChild(m_hWnd, msg.hwnd)))) {
            const HWND focused = GetFocus();
            const HWND focusedBox = ResolveTextBox(focused);

            if (msg.message == WM_KEYDOWN) {
                if (HandleSuggestionKey(msg.wParam)) continue;
                switch (msg.wParam) {
                case VK_TAB:
                    SelectFolder();
                    handled = true;
                    break;
                case VK_RETURN:
                    if (!(msg.lParam & (1LL << 30))) RenameFiles();
                    handled = true;
                    break;
                case VK_ESCAPE:
                    if (focusedBox) {
                        SetFocus(m_hWnd);
                        handled = true;
                    }
                    break;
                case VK_DOWN:
                    if (focusedBox == m_hPatternEdit) {
                        FocusTextBox(m_hReplacementEdit);
                        const HWND edit = GetInnerEdit(m_hReplacementEdit);
                        const int replacementLen = GetWindowTextLengthW(edit);
                        SendMessageW(edit, EM_SETSEL, replacementLen, replacementLen);
                        handled = true;
                    }
                    break;
                case VK_UP:
                    if (focusedBox == m_hReplacementEdit) {
                        FocusTextBox(m_hPatternEdit);
                        const HWND edit = GetInnerEdit(m_hPatternEdit);
                        const int patternLen = GetWindowTextLengthW(edit);
                        SendMessageW(edit, EM_SETSEL, patternLen, patternLen);
                        handled = true;
                    }
                    break;
                default:
                    break;
                }
            } else if (msg.message == WM_CHAR) {
                const wchar_t ch = static_cast<wchar_t>(msg.wParam);
                const bool inEditableInput = focusedBox != nullptr || ResolveTextBox(msg.hwnd) != nullptr;
                if (!inEditableInput && IsCharAlphaNumericW(ch) != FALSE) {
                    FocusTextBox(m_hPatternEdit);
                    const HWND edit = GetInnerEdit(m_hPatternEdit);
                    const int patternLen = GetWindowTextLengthW(edit);
                    SendMessageW(edit, EM_SETSEL, patternLen, patternLen);
                    SendMessageW(edit, WM_CHAR, msg.wParam, msg.lParam);
                    handled = true;
                }
            }
        }

        if (handled) {
            continue;
        }

        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }

    return static_cast<int>(msg.wParam);
}

void Application::Shutdown() {
    StopFolderWatcher();
    HideSuggestions();

    if (m_hWnd && IsWindow(m_hWnd)) {
        KillTimer(m_hWnd, EXPLORER_SYNC_TIMER_ID);
        KillTimer(m_hWnd, FOLDER_WATCH_DEBOUNCE_TIMER_ID);
        KillTimer(m_hWnd, SUGGESTION_TIMER_ID);
    }

    if (m_hHotkeysWindow && IsWindow(m_hHotkeysWindow)) DestroyWindow(m_hHotkeysWindow);
    m_hHotkeysWindow = nullptr;
    if (m_hAboutWindow && IsWindow(m_hAboutWindow)) DestroyWindow(m_hAboutWindow);
    m_hAboutWindow = nullptr;
    if (m_hSuggestionWindow && IsWindow(m_hSuggestionWindow)) DestroyWindow(m_hSuggestionWindow);
    m_hSuggestionWindow = nullptr;

    if (m_updateCancelFlag) {
        m_updateCancelFlag->store(true, std::memory_order_relaxed);
    }
    m_updateDialog.Destroy();
    m_toast.Destroy();
    m_previewTable.Destroy();

    if (m_hWnd && IsWindow(m_hWnd)) {
        DestroyWindow(m_hWnd);
    }
    m_hWnd = nullptr;

    if (m_widgetsInitialized) {
        wcw::Shutdown();
        m_widgetsInitialized = false;
    }

    m_tooltil.reset();

    if (m_hFont) { DeleteObject(m_hFont); m_hFont = nullptr; }
    if (m_hMonoFont) { DeleteObject(m_hMonoFont); m_hMonoFont = nullptr; }
    if (m_hBoldFont) { DeleteObject(m_hBoldFont); m_hBoldFont = nullptr; }
    if (m_hSmallFont) { DeleteObject(m_hSmallFont); m_hSmallFont = nullptr; }
    if (m_hCardBrush) { DeleteObject(m_hCardBrush); m_hCardBrush = nullptr; }
    if (m_hBackgroundBrush) { DeleteObject(m_hBackgroundBrush); m_hBackgroundBrush = nullptr; }

    if (m_gdiplusToken != 0) {
        Gdiplus::GdiplusShutdown(m_gdiplusToken);
        m_gdiplusToken = 0;
    }

    if (m_comInitialized) {
        CoUninitialize();
        m_comInitialized = false;
    }
}

LRESULT CALLBACK Application::WindowProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam) {
    Application* app = reinterpret_cast<Application*>(GetWindowLongPtr(hWnd, GWLP_USERDATA));

    if (message == WM_NCCREATE) {
        const CREATESTRUCT* createStruct = reinterpret_cast<CREATESTRUCT*>(lParam);
        app = static_cast<Application*>(createStruct->lpCreateParams);
        SetWindowLongPtr(hWnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(app));
        if (app) {
            app->m_hWnd = hWnd;
        }
        return TRUE;
    }

    if (app) {
        return app->HandleMessage(message, wParam, lParam);
    }

    return DefWindowProc(hWnd, message, wParam, lParam);
}

LRESULT Application::HandleMessage(UINT message, WPARAM wParam, LPARAM lParam) {
    switch (message) {
    case WM_APP_FOLDER_CONTENT_CHANGED:
        m_folderWatchRefreshPosted.store(false);
        if (m_hWnd && IsWindow(m_hWnd)) {
            SetTimer(m_hWnd, FOLDER_WATCH_DEBOUNCE_TIMER_ID, FOLDER_WATCH_DEBOUNCE_INTERVAL_MS, nullptr);
        }
        return 0;

    case WM_APP_UPDATE_CHECK_COMPLETED:
        {
            std::unique_ptr<UpdateCheckResult> result(reinterpret_cast<UpdateCheckResult*>(lParam));
            if (result) {
                HandleUpdateCheckCompleted(*result);
            }
        }
        return 0;

    case WM_APP_UPDATE_PROGRESS:
        {
            std::unique_ptr<UpdateDownloadProgress> progress(reinterpret_cast<UpdateDownloadProgress*>(lParam));
            if (progress) {
                HandleUpdateProgress(*progress);
            }
        }
        return 0;

    case WM_APP_UPDATE_INSTALL_COMPLETED:
        {
            std::unique_ptr<UpdateInstallResult> result(reinterpret_cast<UpdateInstallResult*>(lParam));
            if (result) {
                HandleUpdateInstallationCompleted(result->success, result->canceled, result->errorMessage);
            }
        }
        return 0;

    case WM_APP_SYNC_EXPLORER:
        SyncFolderFromExplorer();
        return 0;

    case WM_COMMAND:
        {
            HWND source = reinterpret_cast<HWND>(lParam);
            if (source == nullptr || source == m_hHelpButton) {
                OnMenuCommand(LOWORD(wParam));
            } else {
                OnCommand(LOWORD(wParam), HIWORD(wParam), source);
            }
        }
        return 0;

    case WM_NOTIFY:
        if (const auto* regexChange = wcw::DecodeCheckChangedNotification(lParam, m_hRegexCheckbox)) {
            m_useRegex = regexChange->checked;
            UpdatePreview();
            if (m_useRegex) {
                FocusTextBox(m_hPatternEdit);
                ShowSuggestions(m_hPatternEdit, true);
            } else {
                HideSuggestions();
            }
            return 0;
        }
        if (const auto* caseChange = wcw::DecodeCheckChangedNotification(lParam, m_hIgnoreCaseCheckbox)) {
            m_ignoreCase = caseChange->checked;
            UpdatePreview();
            HideSuggestions();
            return 0;
        }
        break;

    case WM_CTLCOLORSTATIC:
        {
            HDC hdc = reinterpret_cast<HDC>(wParam);
            HWND ctl = reinterpret_cast<HWND>(lParam);
            if (ctl == m_hStatusLabel) {
                SetTextColor(hdc, AppTheme::ToColorRef(m_statusIsError ? AppTheme::Danger : AppTheme::TextMuted));
            } else {
                SetTextColor(hdc, AppTheme::ToColorRef(AppTheme::TextMuted));
            }
            SetBkColor(hdc, AppTheme::ToColorRef(AppTheme::CardBg));
            return reinterpret_cast<INT_PTR>(m_hCardBrush);
        }

    case WM_ERASEBKGND:
        return 1;

    case WM_PAINT:
        OnPaint();
        return 0;

    case WM_SIZE:
        HideSuggestions();
        OnResize(LOWORD(lParam), HIWORD(lParam));
        m_toast.Reposition();
        return 0;

    case WM_MOVE:
        HideSuggestions();
        m_toast.Reposition();
        break;

    case WM_ACTIVATE:
        if (LOWORD(wParam) != WA_INACTIVE) {
            if (m_initialActivationDone) {
                PostMessageW(m_hWnd, WM_APP_SYNC_EXPLORER, 0, 0);
            } else {
                m_initialActivationDone = true;
            }
        } else if (!m_applyingSuggestion) {
            HideSuggestions();
        }
        return 0;

    case WM_TIMER:
        if (wParam == SUGGESTION_TIMER_ID) {
            KillTimer(m_hWnd, SUGGESTION_TIMER_ID);
            ShowSuggestions(ResolveTextBox(GetFocus()), false);
            return 0;
        }
        if (wParam == EXPLORER_SYNC_TIMER_ID) {
            SyncFolderFromExplorer();
            return 0;
        }
        if (wParam == FOLDER_WATCH_DEBOUNCE_TIMER_ID) {
            KillTimer(m_hWnd, FOLDER_WATCH_DEBOUNCE_TIMER_ID);
            UpdatePreview();
            if (m_hSuggestionWindow && IsWindowVisible(m_hSuggestionWindow)) ScheduleSuggestions();
        }
        return 0;

    case WM_GETMINMAXINFO:
        {
            MINMAXINFO* mmi = reinterpret_cast<MINMAXINFO*>(lParam);
            mmi->ptMinTrackSize.x = MIN_WINDOW_WIDTH;
            mmi->ptMinTrackSize.y = MIN_WINDOW_HEIGHT;
        }
        return 0;

    case WM_DESTROY:
        StopFolderWatcher();
        HideSuggestions();
        PostQuitMessage(0);
        return 0;
    }

    return DefWindowProc(m_hWnd, message, wParam, lParam);
}

void Application::CreateControls() {
    m_hFont = CreateFontW(-14, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
    m_hBoldFont = CreateFontW(-14, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
    m_hSmallFont = CreateFontW(-12, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
    m_hMonoFont = CreateFontW(-14, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        FIXED_PITCH | FF_MODERN, L"Consolas");

    auto makeLabel = [&](const wchar_t* text) {
        HWND lbl = CreateWindowExW(0, L"STATIC", text, WS_VISIBLE | WS_CHILD | SS_CENTERIMAGE,
            0, 0, 0, 0, m_hWnd, nullptr, m_hInstance, nullptr);
        SendMessageW(lbl, WM_SETFONT, reinterpret_cast<WPARAM>(m_hFont), FALSE);
        return lbl;
    };

    m_hFolderLabel = makeLabel(L"Папка:");
    m_hPatternLabel = makeLabel(L"Паттерн:");
    m_hReplacementLabel = makeLabel(L"Замена:");
    m_hStatusLabel = makeLabel(L"");

    auto makeTextBox = [&](int id, const wchar_t* placeholder, const wchar_t* accName) {
        wcw::TextBoxOptions opts;
        opts.parent = m_hWnd;
        opts.id = id;
        opts.style = WS_VISIBLE;
        opts.placeholder = placeholder;
        opts.accessibleName = accName;
        opts.appearance = AppTheme::TextBoxOnCard();
        HWND tb = wcw::CreateTextBox(opts);
        if (HWND inner = GetInnerEdit(tb)) {
            SetWindowSubclass(inner, TextEditSubclassProc, TEXT_CONTEXT_SUBCLASS_ID, reinterpret_cast<DWORD_PTR>(this));
        }
        return tb;
    };

    m_hFolderEdit = makeTextBox(ID_FOLDER_EDIT, L"Путь к папке...", L"Папка");
    m_hPatternEdit = makeTextBox(ID_PATTERN_EDIT, L"Текст или regex (Ctrl+Space — подсказки)", L"Паттерн");
    m_hReplacementEdit = makeTextBox(ID_REPLACEMENT_EDIT, L"Шаблон замены, например: Клоны $1$2", L"Шаблон замены");

    auto makeButton = [&](int id, const wchar_t* text, const wcw::StyleOverride& style) {
        wcw::ButtonOptions opts;
        opts.parent = m_hWnd;
        opts.id = id;
        opts.style = WS_VISIBLE;
        opts.text = text;
        opts.appearance = style;
        return wcw::CreateButton(opts);
    };

    m_hBrowseButton = makeButton(ID_BROWSE_BUTTON, L"Обзор…", AppTheme::SecondaryButtonOnCard());
    m_hPatternSuggestionsButton = makeButton(ID_PATTERN_SUGGESTIONS, L"Подсказки", AppTheme::SecondaryButtonOnCard());
    m_hReplacementSuggestionsButton = makeButton(ID_REPLACEMENT_SUGGESTIONS, L"Подсказки", AppTheme::SecondaryButtonOnCard());
    m_hRenameButton = makeButton(ID_RENAME_BUTTON, L"Переименовать", AppTheme::AccentButtonOnCard());

    wcw::MenuButtonOptions helpOpts;
    helpOpts.parent = m_hWnd;
    helpOpts.id = ID_HELP_BUTTON;
    helpOpts.style = WS_VISIBLE;
    helpOpts.text = L"Справка";
    helpOpts.appearance = AppTheme::SecondaryButtonOnCard();
    helpOpts.items = {
        { ID_MENU_HELP_HOTKEYS, L"Горячие клавиши", L"" },
        { 0, L"", L"", {}, {}, true, false, true },
        { ID_MENU_HELP_ABOUT, L"О программе", L"" }
    };
    m_hHelpButton = wcw::CreateMenuButton(helpOpts);

    auto makeCheckbox = [&](int id, const wchar_t* text) {
        wcw::CheckableOptions opts;
        opts.parent = m_hWnd;
        opts.id = id;
        opts.style = WS_VISIBLE;
        opts.text = text;
        opts.checked = false;
        opts.appearance = AppTheme::CheckboxOnCard();
        return wcw::CreateCheckbox(opts);
    };

    m_hRegexCheckbox = makeCheckbox(ID_REGEX_CHECKBOX, L"Использовать regex");
    m_hIgnoreCaseCheckbox = makeCheckbox(ID_IGNORE_CASE_CHECKBOX, L"Игнорировать регистр");

    m_previewTable.Create(m_hWnd, ID_PREVIEW_TABLE, m_hInstance, m_hFont, m_hMonoFont);

    auto attachTip = [](HWND target, const wchar_t* text) {
        if (!target) return;
        wcw::TooltipOptions tip;
        tip.text = text;
        tip.maxWidthDip = 380;
        wcw::AttachTooltip(target, tip);
    };

    attachTip(m_hPatternSuggestionsButton, L"Умный подбор шаблона по файлам в папке (Ctrl+Space). Regex включится автоматически.");
    attachTip(m_hReplacementSuggestionsButton, L"Готовые шаблоны замены, счётчики {n} и группы regex (Ctrl+Space).");
    attachTip(m_hPatternEdit, L"Текст или regex-шаблон. Нажмите «Подсказки» или Ctrl+Space для автоподбора по файлам в папке.");
    attachTip(m_hReplacementEdit,
        L"Текст замены. Оставьте пустым, чтобы удалить найденный паттерн.\n"
        L"{n} — счётчик с 1, {n:02} — 01, 02…; $1 — группа regex. Ctrl+Space — шаблоны и токены.");
}

void Application::OnResize(int width, int height) {
    if (width <= 0 || height <= 0) {
        return;
    }

    const int outerMargin = 14;
    const int cardPadding = 16;
    const int cardGap = 12;

    const int formCardTop = outerMargin;
    const int formCardHeight = 232;
    const int formCardBottom = formCardTop + formCardHeight;
    const int previewCardTop = formCardBottom + cardGap;
    const int previewCardBottom = height - outerMargin;

    const int contentLeft = outerMargin + cardPadding;
    const int contentRight = width - outerMargin - cardPadding;
    const int labelWidth = 104;
    const int controlLeft = contentLeft + labelWidth;
    const int rowSpacing = 42;
    const int rowTop = formCardTop + 18;
    const int controlHeight = 32;

    const int sideBtnWidth = 114;
    const int sideBtnGap = 10;
    const int sideBtnLeft = contentRight - sideBtnWidth;
    const int inputWidth = (std::max)(160, sideBtnLeft - sideBtnGap - controlLeft);

    MoveWindow(m_hFolderLabel, contentLeft, rowTop, labelWidth - 8, controlHeight, TRUE);
    MoveWindow(m_hFolderEdit, controlLeft, rowTop, inputWidth, controlHeight, TRUE);
    MoveWindow(m_hBrowseButton, sideBtnLeft, rowTop, sideBtnWidth, controlHeight, TRUE);

    MoveWindow(m_hPatternLabel, contentLeft, rowTop + rowSpacing, labelWidth - 8, controlHeight, TRUE);
    MoveWindow(m_hPatternEdit, controlLeft, rowTop + rowSpacing, inputWidth, controlHeight, TRUE);
    MoveWindow(m_hPatternSuggestionsButton, sideBtnLeft, rowTop + rowSpacing, sideBtnWidth, controlHeight, TRUE);

    MoveWindow(m_hReplacementLabel, contentLeft, rowTop + rowSpacing * 2, labelWidth - 8, controlHeight, TRUE);
    MoveWindow(m_hReplacementEdit, controlLeft, rowTop + rowSpacing * 2, inputWidth, controlHeight, TRUE);
    MoveWindow(m_hReplacementSuggestionsButton, sideBtnLeft, rowTop + rowSpacing * 2, sideBtnWidth, controlHeight, TRUE);

    const int actionRowY = rowTop + rowSpacing * 3 + 2;
    MoveWindow(m_hRegexCheckbox, contentLeft, actionRowY + 2, 188, 28, TRUE);
    MoveWindow(m_hIgnoreCaseCheckbox, contentLeft + 198, actionRowY + 2, 204, 28, TRUE);

    const int renameBtnWidth = 152;
    const int helpBtnWidth = 114;
    MoveWindow(m_hRenameButton, contentRight - renameBtnWidth, actionRowY, renameBtnWidth, controlHeight, TRUE);
    MoveWindow(m_hHelpButton, contentRight - renameBtnWidth - 10 - helpBtnWidth, actionRowY, helpBtnWidth, controlHeight, TRUE);

    MoveWindow(m_hStatusLabel, contentLeft, actionRowY + 42, contentRight - contentLeft, 22, TRUE);

    const int previewTop = previewCardTop + 40;
    const int previewHeight = (std::max)(120, previewCardBottom - cardPadding - previewTop);
    m_previewTable.SetBounds(contentLeft, previewTop, contentRight - contentLeft, previewHeight);

    InvalidateRect(m_hWnd, nullptr, TRUE);
}

void Application::OnPaint() {
    PAINTSTRUCT ps = {};
    HDC hdc = BeginPaint(m_hWnd, &ps);

    RECT clientRect = {};
    GetClientRect(m_hWnd, &clientRect);
    const int width = clientRect.right - clientRect.left;
    const int height = clientRect.bottom - clientRect.top;
    if (width <= 0 || height <= 0) {
        EndPaint(m_hWnd, &ps);
        return;
    }

    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP memBitmap = CreateCompatibleBitmap(hdc, width, height);
    HGDIOBJ oldBitmap = SelectObject(memDC, memBitmap);

    UiRenderer::DrawBackground(memDC, clientRect);

    const int outerMargin = 14;
    const int formCardHeight = 232;
    const int formCardTop = outerMargin;
    const int formCardBottom = formCardTop + formCardHeight;
    const int previewCardTop = formCardBottom + 12;

    RECT formCard = {
        outerMargin,
        formCardTop,
        clientRect.right - outerMargin,
        formCardBottom
    };

    RECT previewCard = {
        outerMargin,
        previewCardTop,
        clientRect.right - outerMargin,
        clientRect.bottom - outerMargin
    };

    UiRenderer::DrawCard(memDC, formCard);
    UiRenderer::DrawCard(memDC, previewCard, L"Предпросмотр", m_previewBadgeText, m_previewBadgeColor);

    BitBlt(hdc, 0, 0, width, height, memDC, 0, 0, SRCCOPY);
    SelectObject(memDC, oldBitmap);
    DeleteObject(memBitmap);
    DeleteDC(memDC);

    EndPaint(m_hWnd, &ps);
}

void Application::OnCommand(UINT controlId, UINT notifyCode, HWND sourceControl) {
    UNREFERENCED_PARAMETER(sourceControl);
    if (m_applyingSuggestion) return;

    if (notifyCode == EN_CHANGE) {
        if (controlId == ID_FOLDER_EDIT || controlId == ID_PATTERN_EDIT || controlId == ID_REPLACEMENT_EDIT) {
            UpdatePreview();
            ScheduleSuggestions();
        }
        return;
    }

    if (notifyCode != BN_CLICKED) {
        return;
    }

    switch (controlId) {
    case ID_PATTERN_SUGGESTIONS:
    case ID_REPLACEMENT_SUGGESTIONS:
        {
            HWND target = controlId == ID_PATTERN_SUGGESTIONS ? m_hPatternEdit : m_hReplacementEdit;
            FocusTextBox(target);
            ShowSuggestions(target, true);
        }
        break;
    case ID_BROWSE_BUTTON:
        SelectFolder();
        break;
    case ID_REGEX_CHECKBOX:
        SetUseRegex(!m_useRegex);
        UpdatePreview();
        if (m_useRegex) {
            FocusTextBox(m_hPatternEdit);
            ShowSuggestions(m_hPatternEdit, true);
        } else {
            HideSuggestions();
        }
        break;
    case ID_IGNORE_CASE_CHECKBOX:
        SetIgnoreCase(!m_ignoreCase);
        UpdatePreview();
        HideSuggestions();
        break;
    case ID_RENAME_BUTTON:
        RenameFiles();
        break;
    default:
        break;
    }
}

void Application::OnMenuCommand(UINT menuId) {
    switch (menuId) {
    case ID_MENU_HELP_HOTKEYS:
        ShowHotkeysWindow();
        break;
    case ID_MENU_HELP_ABOUT:
        ShowAboutWindow();
        break;
    case ID_MENU_CONTEXT_COPY:
        if (g_activeContextEdit) CopyEditSelectionToClipboard(g_activeContextEdit);
        break;
    case ID_MENU_CONTEXT_PASTE:
        if (g_activeContextEdit) SendMessageW(g_activeContextEdit, WM_PASTE, 0, 0);
        break;
    case ID_MENU_CONTEXT_SELECT_ALL:
        if (g_activeContextEdit) SendMessageW(g_activeContextEdit, EM_SETSEL, 0, -1);
        break;
    default:
        break;
    }
}

bool Application::RegisterInfoWindowClass() {
    if (m_infoWindowClassRegistered) return true;

    WNDCLASSEX wcex = {};
    wcex.cbSize = sizeof(wcex);
    wcex.style = CS_HREDRAW | CS_VREDRAW;
    wcex.lpfnWndProc = InfoWindowProc;
    wcex.hInstance = m_hInstance;
    wcex.hIcon = LoadIcon(m_hInstance, MAKEINTRESOURCE(IDI_MAIN_ICON));
    wcex.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wcex.hbrBackground = nullptr;
    wcex.lpszClassName = INFO_WINDOW_CLASS_NAME;
    wcex.hIconSm = LoadIcon(m_hInstance, MAKEINTRESOURCE(IDI_MAIN_ICON));

    if (!RegisterClassEx(&wcex) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
        return false;
    }

    m_infoWindowClassRegistered = true;
    return true;
}

bool Application::RegisterMessageWindowClass() {
    if (m_messageWindowClassRegistered) return true;

    WNDCLASSEX wcex = {};
    wcex.cbSize = sizeof(wcex);
    wcex.style = CS_HREDRAW | CS_VREDRAW;
    wcex.lpfnWndProc = MessageWindowProc;
    wcex.hInstance = m_hInstance;
    wcex.hIcon = LoadIcon(m_hInstance, MAKEINTRESOURCE(IDI_MAIN_ICON));
    wcex.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wcex.hbrBackground = nullptr;
    wcex.lpszClassName = MESSAGE_WINDOW_CLASS_NAME;
    wcex.hIconSm = LoadIcon(m_hInstance, MAKEINTRESOURCE(IDI_MAIN_ICON));

    if (!RegisterClassEx(&wcex) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
        return false;
    }

    m_messageWindowClassRegistered = true;
    return true;
}

void Application::ShowTextContextMenu(HWND targetControl, LPARAM lParam) {
    if (!targetControl || !IsWindow(targetControl)) return;

    const bool isReadOnly = (GetWindowLongPtrW(targetControl, GWL_STYLE) & ES_READONLY) != 0;
    const bool hasText = GetWindowTextLengthW(targetControl) > 0;

    POINT popupPoint = { GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
    if (popupPoint.x == -1 && popupPoint.y == -1) {
        if (!GetCaretPos(&popupPoint)) {
            RECT controlRect = {};
            GetWindowRect(targetControl, &controlRect);
            popupPoint.x = controlRect.left + 10;
            popupPoint.y = controlRect.top + 10;
        } else {
            ClientToScreen(targetControl, &popupPoint);
        }
    }

    wcw::ContextMenuOptions menu;
    menu.items.push_back({ ID_MENU_CONTEXT_COPY, L"Копировать", L"Ctrl+C", {}, {}, hasText });
    if (!isReadOnly) {
        menu.items.push_back({ ID_MENU_CONTEXT_PASTE, L"Вставить", L"Ctrl+V", {}, {}, IsClipboardFormatAvailable(CF_UNICODETEXT) != FALSE });
    }
    menu.items.push_back({ ID_MENU_CONTEXT_SELECT_ALL, L"Выделить всё", L"Ctrl+A", {}, {}, hasText });

    HWND owner = GetAncestor(targetControl, GA_ROOT);
    if (!owner || !IsWindow(owner)) owner = m_hWnd;
    g_activeContextEdit = targetControl;
    wcw::ShowContextMenu(owner, popupPoint, menu);
    g_activeContextEdit = nullptr;
}

void Application::ShowHotkeysWindow() {
    const std::wstring hotkeysText =
        L"Горячие клавиши:\r\n\r\n"
        L"Ctrl+Space\t— подсказки в паттерне / замене (работают и без regex)\r\n"
        L"В подсказках: ↑/↓ — выбор; Enter / двойной щелчок — вставить; Esc — закрыть\r\n"
        L"{n} — счётчик с 1; {n:02} — 01, 02…; $1 — первая группа regex\r\n\r\n"
        L"Tab\t— открыть выбор папки\r\n"
        L"Enter\t— запустить переименование\r\n"
        L"Esc\t— снять фокус с поля ввода\r\n"
        L"Down\t— из поля Паттерн перейти в Замену\r\n"
        L"Up\t— из поля Замена перейти в Паттерн\r\n"
        L"Ctrl+C в таблице предпросмотра — скопировать выбранное имя\r\n"
        L"Буква/цифра вне полей\t— фокус в Паттерн и ввод символа";

    CreateOrActivateInfoWindow(InfoWindowKind::Hotkeys, m_hHotkeysWindow, L"Горячие клавиши", hotkeysText);
}

void Application::ShowAboutWindow() {
    std::wstring aboutText;
    aboutText.reserve(256);
    aboutText += L"FileRenamer\r\n";
    aboutText += L"Версия: ";
    aboutText += APP_VERSION;
    aboutText += L"\r\n";
    aboutText += L"Автор: laynholt\r\n\r\n";
    aboutText += L"Приложение для массового переименования файлов и папок ";
    aboutText += L"по строке или regex с умными подсказками и предпросмотром результата.";

    CreateOrActivateInfoWindow(InfoWindowKind::About, m_hAboutWindow, L"О программе", aboutText);
}

void Application::CreateOrActivateInfoWindow(InfoWindowKind kind, HWND& targetHandle, const wchar_t* title, const std::wstring& bodyText) {
    UNREFERENCED_PARAMETER(bodyText);
    const wchar_t* effectiveTitle = (title && title[0] != L'\0') ? title : L"Справка";

    if (targetHandle && IsWindow(targetHandle)) {
        SetWindowTextW(targetHandle, effectiveTitle);
        ShowWindow(targetHandle, SW_SHOWNORMAL);
        SetForegroundWindow(targetHandle);
        return;
    }

    const int clientW = (kind == InfoWindowKind::Hotkeys) ? 596 : 472;
    const int clientH = (kind == InfoWindowKind::Hotkeys) ? 464 : 316;
    const DWORD style = WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN;
    RECT adjustRc = { 0, 0, clientW, clientH };
    AdjustWindowRectEx(&adjustRc, style, FALSE, WS_EX_DLGMODALFRAME);
    const int windowWidth = adjustRc.right - adjustRc.left;
    const int windowHeight = adjustRc.bottom - adjustRc.top;

    RECT parentRect = {};
    GetWindowRect(m_hWnd, &parentRect);
    int x = (std::max)(40L, parentRect.left + ((parentRect.right - parentRect.left) - windowWidth) / 2);
    int y = (std::max)(40L, parentRect.top + ((parentRect.bottom - parentRect.top) - windowHeight) / 2);

    auto* state = new InfoWindowState{};
    state->owner = this;
    state->kind = static_cast<int>(kind);

    targetHandle = CreateWindowEx(
        WS_EX_DLGMODALFRAME,
        INFO_WINDOW_CLASS_NAME,
        effectiveTitle,
        style,
        x, y, windowWidth, windowHeight,
        m_hWnd, nullptr, m_hInstance, state
    );

    if (!targetHandle) {
        delete state;
        SetStatusText(L"Не удалось открыть окно справки");
        return;
    }

    EnableDarkTitleBar(targetHandle);
    SetWindowTextW(targetHandle, effectiveTitle);
    ShowWindow(targetHandle, SW_SHOW);
    UpdateWindow(targetHandle);
}

void Application::OnInfoWindowClosed(InfoWindowKind kind) {
    if (kind == InfoWindowKind::Hotkeys) {
        m_hHotkeysWindow = nullptr;
    } else {
        m_hAboutWindow = nullptr;
    }
}

int Application::ShowStyledMessageDialog(const wchar_t* title,
                                         const std::wstring& bodyText,
                                         const wchar_t* primaryButtonText,
                                         const wchar_t* secondaryButtonText) {
    if (!m_hWnd || !IsWindow(m_hWnd)) {
        return IDCANCEL;
    }

    if (!RegisterMessageWindowClass()) {
        const UINT fallbackType = (secondaryButtonText && secondaryButtonText[0] != L'\0') ? MB_YESNO : MB_OK;
        return MessageBoxW(m_hWnd, bodyText.c_str(), title ? title : L"", fallbackType | MB_ICONINFORMATION);
    }

    int result = IDCANCEL;
    auto* state = new MessageWindowState{
        this, nullptr, nullptr, nullptr, m_hFont, nullptr, bodyText,
        (primaryButtonText && primaryButtonText[0] != L'\0') ? primaryButtonText : L"Закрыть",
        (secondaryButtonText ? secondaryButtonText : L""),
        (secondaryButtonText && secondaryButtonText[0] != L'\0'),
        IDCANCEL,
        &result
    };

    const int windowWidth = 560;
    const int windowHeight = state->hasSecondaryButton ? 320 : 290;
    RECT parentRect = {};
    GetWindowRect(m_hWnd, &parentRect);
    int x = (std::max)(50L, parentRect.left + ((parentRect.right - parentRect.left) - windowWidth) / 2);
    int y = (std::max)(50L, parentRect.top + ((parentRect.bottom - parentRect.top) - windowHeight) / 2);

    HWND dialogWindow = CreateWindowEx(
        WS_EX_DLGMODALFRAME,
        MESSAGE_WINDOW_CLASS_NAME,
        (title && title[0] != L'\0') ? title : L"",
        WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN,
        x, y, windowWidth, windowHeight,
        m_hWnd, nullptr, m_hInstance, state
    );

    if (!dialogWindow) {
        const UINT fallbackType = state->hasSecondaryButton ? MB_YESNO : MB_OK;
        delete state;
        return MessageBoxW(m_hWnd, bodyText.c_str(), title ? title : L"", fallbackType | MB_ICONINFORMATION);
    }

    EnableDarkTitleBar(dialogWindow);
    EnableWindow(m_hWnd, FALSE);
    ShowWindow(dialogWindow, SW_SHOW);
    UpdateWindow(dialogWindow);
    SetForegroundWindow(dialogWindow);

    MSG msg = {};
    while (IsWindow(dialogWindow)) {
        const BOOL getMessageResult = GetMessage(&msg, nullptr, 0, 0);
        if (getMessageResult == -1) break;
        if (getMessageResult == 0) {
            PostQuitMessage(static_cast<int>(msg.wParam));
            break;
        }
        if (!IsDialogMessage(dialogWindow, &msg)) {
            TranslateMessage(&msg);
            DispatchMessage(&msg);
        }
    }

    EnableWindow(m_hWnd, TRUE);
    SetForegroundWindow(m_hWnd);
    SetFocus(m_hWnd);
    return result;
}

void Application::ShowStyledMessage(const std::wstring& title, const std::wstring& message) {
    ShowStyledMessageDialog(title.c_str(), message, L"ОК");
}

void Application::CheckForUpdates() {
    if (m_updateBusy) {
        if (m_updateDialog.GetHwnd()) {
            ShowWindow(m_updateDialog.GetHwnd(), SW_SHOWNORMAL);
            SetForegroundWindow(m_updateDialog.GetHwnd());
        }
        return;
    }

    UpdateDialog::Callbacks callbacks;
    callbacks.onInstall = [this]() {
        if (!m_pendingUpdateTag.empty()) {
            StartUpdateInstallation(m_pendingUpdateTag);
        }
    };
    callbacks.onRetry = [this]() {
        if (!m_pendingUpdateTag.empty()) {
            StartUpdateInstallation(m_pendingUpdateTag);
        } else {
            CheckForUpdates();
        }
    };
    callbacks.onCancel = [this]() {
        if (m_updateCancelFlag) {
            m_updateCancelFlag->store(true, std::memory_order_relaxed);
        }
    };
    callbacks.onClose = [this]() {
        if (!m_updateBusy) {
            m_pendingUpdateTag.clear();
            m_pendingUpdateVersion.clear();
        }
    };
    m_updateDialog.SetCallbacks(std::move(callbacks));

    SetUpdateBusy(true);
    SetStatusText(L"Проверка обновлений...");
    m_updateDialog.ShowChecking(m_hWnd, m_hInstance, APP_VERSION);

    const HWND targetWindow = m_hWnd;
    std::thread([targetWindow]() {
        auto* result = new UpdateCheckResult(UpdateService().CheckForUpdates(APP_VERSION));
        if (!targetWindow || !IsWindow(targetWindow) ||
            !PostMessageW(targetWindow, WM_APP_UPDATE_CHECK_COMPLETED, 0, reinterpret_cast<LPARAM>(result))) {
            delete result;
        }
    }).detach();
}

void Application::StartUpdateInstallation(const std::wstring& releaseTag) {
    if (releaseTag.empty()) return;

    SetUpdateBusy(true);
    SetStatusText(L"Загрузка обновления...");
    m_updateCancelFlag = std::make_shared<std::atomic_bool>(false);
    const auto cancelFlag = m_updateCancelFlag;

    UpdateDownloadProgress initialProgress;
    initialProgress.stage = UpdateDownloadProgress::Stage::FetchingChecksum;
    initialProgress.attempt = 1;
    initialProgress.maxAttempts = 2;
    m_updateDialog.ShowDownloading(m_hWnd, m_hInstance, m_pendingUpdateVersion, initialProgress);

    const HWND targetWindow = m_hWnd;
    std::thread([targetWindow, releaseTag, cancelFlag]() {
        auto postProgress = [targetWindow](const UpdateDownloadProgress& progress) {
            auto* copy = new UpdateDownloadProgress(progress);
            if (!targetWindow || !IsWindow(targetWindow) ||
                !PostMessageW(targetWindow, WM_APP_UPDATE_PROGRESS, 0, reinterpret_cast<LPARAM>(copy))) {
                delete copy;
            }
        };

        auto postResult = [targetWindow](UpdateInstallResult* result) {
            if (!targetWindow || !IsWindow(targetWindow) ||
                !PostMessageW(targetWindow, WM_APP_UPDATE_INSTALL_COMPLETED, 0, reinterpret_cast<LPARAM>(result))) {
                delete result;
            }
        };

        auto* result = new UpdateInstallResult{ false, false, L"" };
        UpdateService updateService;

        wchar_t tempPath[MAX_PATH] = {};
        const DWORD tempPathLength = GetTempPathW(MAX_PATH, tempPath);
        if (tempPathLength == 0 || tempPathLength >= MAX_PATH) {
            result->errorMessage = L"Не удалось определить временную папку Windows.";
            postResult(result);
            return;
        }

        std::wstring downloadedExePath = tempPath;
        if (!downloadedExePath.empty() && downloadedExePath.back() != L'\\') {
            downloadedExePath.push_back(L'\\');
        }
        downloadedExePath += L"FileRenamer_update.exe";

        ULONGLONG lastTick = 0;
        UpdateDownloadProgress::Stage lastStage = UpdateDownloadProgress::Stage::FetchingChecksum;
        auto onProgress = [&](const UpdateDownloadProgress& progress) {
            const ULONGLONG now = GetTickCount64();
            const bool stageChanged = progress.stage != lastStage;
            const bool completed = progress.totalBytes > 0 && progress.bytesDownloaded >= progress.totalBytes;
            if (stageChanged || completed || lastTick == 0 || (now - lastTick) >= 65) {
                lastTick = now;
                lastStage = progress.stage;
                postProgress(progress);
            }
        };

        if (!updateService.DownloadAndVerifyRelease(
                releaseTag, downloadedExePath, result->errorMessage, onProgress, cancelFlag.get(), 2)) {
            result->canceled = cancelFlag->load(std::memory_order_relaxed);
            postResult(result);
            return;
        }

        postProgress(UpdateDownloadProgress{
            UpdateDownloadProgress::Stage::Launching, 100, 100, 1, 1
        });

        wchar_t currentExePath[MAX_PATH] = {};
        const DWORD currentExePathLength = GetModuleFileNameW(nullptr, currentExePath, MAX_PATH);
        if (currentExePathLength == 0 || currentExePathLength >= MAX_PATH) {
            DeleteFileW(downloadedExePath.c_str());
            result->errorMessage = L"Не удалось определить путь к текущему исполняемому файлу.";
            postResult(result);
            return;
        }

        if (!updateService.LaunchUpdaterProcess(GetCurrentProcessId(), downloadedExePath, currentExePath, result->errorMessage)) {
            DeleteFileW(downloadedExePath.c_str());
            postResult(result);
            return;
        }

        result->success = true;
        postResult(result);
    }).detach();
}

void Application::HandleUpdateCheckCompleted(const UpdateCheckResult& checkResult) {
    SetUpdateBusy(false);

    if (!checkResult.success) {
        m_pendingUpdateTag.clear();
        m_pendingUpdateVersion.clear();
        m_updateDialog.ShowError(m_hWnd, m_hInstance, L"Ошибка проверки обновлений", checkResult.errorMessage, true);
        SetStatusText(L"Не удалось проверить обновления");
        return;
    }

    const std::wstring latestVersion = checkResult.latestVersion.empty() ? checkResult.latestTag : checkResult.latestVersion;
    if (!checkResult.updateAvailable) {
        m_pendingUpdateTag.clear();
        m_pendingUpdateVersion.clear();
        m_updateDialog.ShowUpToDate(m_hWnd, m_hInstance, APP_VERSION, latestVersion);
        SetStatusText(L"Установлена последняя версия");
        return;
    }

    m_pendingUpdateTag = checkResult.latestTag;
    m_pendingUpdateVersion = latestVersion;
    m_updateDialog.ShowAvailable(m_hWnd, m_hInstance, APP_VERSION, latestVersion);
    SetStatusText(L"Доступно обновление: " + latestVersion);
}

void Application::HandleUpdateProgress(const UpdateDownloadProgress& progress) {
    m_updateDialog.UpdateProgress(progress);
}

void Application::HandleUpdateInstallationCompleted(bool success, bool canceled, const std::wstring& errorMessage) {
    m_updateCancelFlag.reset();

    if (canceled) {
        SetUpdateBusy(false);
        m_updateDialog.Close();
        SetStatusText(L"Обновление отменено");
        m_toast.Show(m_hWnd, m_hInstance, ToastNotification::Kind::Info,
                     L"Обновление отменено", L"Текущая версия сохранена без изменений");
        return;
    }

    if (!success) {
        SetUpdateBusy(false);
        m_updateDialog.ShowError(m_hWnd, m_hInstance, L"Не удалось установить обновление", errorMessage, true);
        SetStatusText(L"Ошибка обновления");
        return;
    }

    SetStatusText(L"Запуск установщика обновления...");
    m_updateDialog.Destroy();
    DestroyWindow(m_hWnd);
}

void Application::SetUpdateBusy(bool busy) {
    m_updateBusy = busy;
    if (m_hAboutWindow && IsWindow(m_hAboutWindow)) {
        HWND checkUpdatesButton = GetDlgItem(m_hAboutWindow, ID_INFO_CHECK_UPDATES);
        if (checkUpdatesButton) {
            EnableWindow(checkUpdatesButton, !busy);
            InvalidateRect(checkUpdatesButton, nullptr, TRUE);
        }
    }
}

LRESULT CALLBACK Application::InfoWindowProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* state = reinterpret_cast<InfoWindowState*>(GetWindowLongPtr(hWnd, GWLP_USERDATA));

    auto paintInfoWindow = [&](HDC targetDc) {
        if (!state) return;
        RECT clientRect = {};
        GetClientRect(hWnd, &clientRect);
        const int w = clientRect.right - clientRect.left;
        const int h = clientRect.bottom - clientRect.top;
        if (w <= 0 || h <= 0) return;

        HDC memDC = CreateCompatibleDC(targetDc);
        HBITMAP bmp = CreateCompatibleBitmap(targetDc, w, h);
        HGDIOBJ oldBmp = SelectObject(memDC, bmp);

        UiRenderer::DrawBackground(memDC, clientRect);
        RECT cardRect = { 12, 12, w - 12, h - 12 };
        UiRenderer::DrawCard(memDC, cardRect);

        const InfoWindowKind infoKind = static_cast<InfoWindowKind>(state->kind);
        SetBkMode(memDC, TRANSPARENT);
        HGDIOBJ oldFont = SelectObject(memDC, state->bodyFont);

        if (infoKind == InfoWindowKind::About) {
            // Header: app icon inside rounded dark-accent tile + title + version badge + subtitle
            const int iconBoxX = 32;
            const int iconBoxY = 30;
            const int iconBoxSize = 52;

            {
                Gdiplus::Graphics g(memDC);
                FillAndStrokeRounded(g, static_cast<float>(iconBoxX), static_cast<float>(iconBoxY),
                                     static_cast<float>(iconBoxSize), static_cast<float>(iconBoxSize), 12.0f,
                                     wcw::Color::FromRgb(0x23, 0x31, 0x4A),
                                     wcw::Color::FromRgb(0x3B, 0x5A, 0x8C), true);
            }

            if (state->appIcon) {
                DrawIconEx(memDC, iconBoxX + 10, iconBoxY + 10, state->appIcon, 32, 32, 0, nullptr, DI_NORMAL);
            }

            const int textX = iconBoxX + iconBoxSize + 16;
            SelectObject(memDC, state->headingFont);
            const std::wstring appTitle = L"FileRenamer";
            SIZE titleSz = {};
            GetTextExtentPoint32W(memDC, appTitle.c_str(), static_cast<int>(appTitle.size()), &titleSz);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
            RECT titleRc = { textX, iconBoxY + 2, w - 32, iconBoxY + 28 };
            DrawTextW(memDC, appTitle.c_str(), -1, &titleRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

            // Version pill next to title
            const std::wstring verBadge = std::wstring(L"v") + APP_VERSION;
            SelectObject(memDC, state->keyFont);
            SIZE verSz = {};
            GetTextExtentPoint32W(memDC, verBadge.c_str(), static_cast<int>(verBadge.size()), &verSz);
            const int badgeX = textX + titleSz.cx + 10;
            const int badgeY = iconBoxY + 6;
            const int badgeW = verSz.cx + 14;
            const int badgeH = 20;
            {
                Gdiplus::Graphics g(memDC);
                FillAndStrokeRounded(g, static_cast<float>(badgeX), static_cast<float>(badgeY),
                                     static_cast<float>(badgeW), static_cast<float>(badgeH), 5.0f,
                                     AppTheme::BadgeBg, wcw::Color::FromRgb(0x3D, 0x4E, 0x6E), true);
            }
            SetBkMode(memDC, TRANSPARENT);
            SelectObject(memDC, state->keyFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::BadgeText));
            RECT badgeRc = { badgeX, badgeY, badgeX + badgeW, badgeY + badgeH };
            DrawTextW(memDC, verBadge.c_str(), -1, &badgeRc, DT_SINGLELINE | DT_VCENTER | DT_CENTER | DT_NOPREFIX);

            SelectObject(memDC, state->smallFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            RECT subRc = { textX, iconBoxY + 29, w - 32, iconBoxY + 50 };
            DrawTextW(memDC, L"Массовое переименование файлов и папок", -1, &subRc,
                      DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);

            // Inset info card
            const int boxX = 32;
            const int boxY = 100;
            const int boxW = w - 64;
            const int rowH = 32;
            const int boxH = rowH * 4 + 4;

            {
                Gdiplus::Graphics g(memDC);
                FillAndStrokeRounded(g, static_cast<float>(boxX), static_cast<float>(boxY),
                                     static_cast<float>(boxW), static_cast<float>(boxH), 8.0f,
                                     AppTheme::InputBg, AppTheme::RowHairline, true);
            }

            struct AboutRow { const wchar_t* label; const wchar_t* value; bool isLink; };
            const AboutRow rows[4] = {
                { L"Автор",        L"laynholt",                       false },
                { L"Стек",         L"C++20 · WinAPI · WCW",           false },
                { L"Обновления",   L"GitHub Releases · SHA-256",      false },
                { L"Репозиторий",  kRepoDisplayText,                  true  }
            };

            HPEN rowPen = CreatePen(PS_SOLID, 1, AppTheme::ToColorRef(AppTheme::RowHairline));
            for (int i = 0; i < 4; ++i) {
                const int ry = boxY + 2 + i * rowH;
                if (i > 0) {
                    HGDIOBJ oldPen = SelectObject(memDC, rowPen);
                    MoveToEx(memDC, boxX + 14, ry, nullptr);
                    LineTo(memDC, boxX + boxW - 14, ry);
                    SelectObject(memDC, oldPen);
                }

                SelectObject(memDC, state->bodyFont);
                SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
                RECT labelRc = { boxX + 14, ry, boxX + 132, ry + rowH };
                DrawTextW(memDC, rows[i].label, -1, &labelRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

                if (rows[i].isLink) {
                    SIZE linkSz = {};
                    GetTextExtentPoint32W(memDC, rows[i].value, static_cast<int>(wcslen(rows[i].value)), &linkSz);
                    const int linkRight = boxX + boxW - 14;
                    const int linkLeft = (std::max)(boxX + 136, linkRight - static_cast<int>(linkSz.cx));
                    state->linkRect = { linkLeft, ry + 4, linkRight, ry + rowH - 4 };

                    SetTextColor(memDC, AppTheme::ToColorRef(state->linkHovered ? AppTheme::AccentHover : AppTheme::Accent));
                    RECT valRc = { linkLeft, ry, linkRight, ry + rowH };
                    DrawTextW(memDC, rows[i].value, -1, &valRc, DT_SINGLELINE | DT_VCENTER | DT_RIGHT | DT_NOPREFIX);
                    if (state->linkHovered) {
                        HPEN underPen = CreatePen(PS_SOLID, 1, AppTheme::ToColorRef(AppTheme::AccentHover));
                        HGDIOBJ oldPen = SelectObject(memDC, underPen);
                        MoveToEx(memDC, linkLeft, ry + rowH - 7, nullptr);
                        LineTo(memDC, linkRight, ry + rowH - 7);
                        SelectObject(memDC, oldPen);
                        DeleteObject(underPen);
                    }
                } else {
                    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
                    RECT valRc = { boxX + 136, ry, boxX + boxW - 14, ry + rowH };
                    DrawTextW(memDC, rows[i].value, -1, &valRc, DT_SINGLELINE | DT_VCENTER | DT_RIGHT | DT_NOPREFIX);
                }
            }
            DeleteObject(rowPen);
        } else {
            // Hotkeys window
            const int iconX = 32;
            const int iconY = 28;
            const int iconSize = 38;
            {
                Gdiplus::Graphics g(memDC);
                g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
                g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);

                Gdiplus::SolidBrush badgeBg(AppTheme::ToGdiPlus(AppTheme::Accent, 34));
                g.FillEllipse(&badgeBg, iconX, iconY, iconSize, iconSize);

                // Minimalist keyboard outline glyph
                Gdiplus::Pen kbPen(AppTheme::ToGdiPlus(AppTheme::Accent, 240), 1.6f);
                Gdiplus::GraphicsPath kbPath;
                AddInfoRoundedPath(kbPath, static_cast<float>(iconX + 9), static_cast<float>(iconY + 12), 20.0f, 14.0f, 3.0f);
                g.DrawPath(&kbPen, &kbPath);
                Gdiplus::SolidBrush keyDot(AppTheme::ToGdiPlus(AppTheme::Accent, 235));
                for (int k = 0; k < 4; ++k) {
                    g.FillRectangle(&keyDot, static_cast<float>(iconX + 12 + k * 4), static_cast<float>(iconY + 16), 2.2f, 2.2f);
                }
                g.FillRectangle(&keyDot, static_cast<float>(iconX + 14), static_cast<float>(iconY + 21), 10.0f, 2.0f);
            }

            const int headTextX = iconX + iconSize + 14;
            SelectObject(memDC, state->headingFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
            RECT hTitleRc = { headTextX, iconY, w - 32, iconY + 22 };
            DrawTextW(memDC, L"Горячие клавиши", -1, &hTitleRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

            SelectObject(memDC, state->smallFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            RECT hSubRc = { headTextX, iconY + 22, w - 32, iconY + 40 };
            DrawTextW(memDC, L"Быстрая навигация, подсказки и шаблоны замены", -1, &hSubRc,
                      DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

            // Section 1: Navigation & Actions
            SelectObject(memDC, state->sectionFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            RECT sec1Rc = { 34, 78, w - 34, 94 };
            DrawTextW(memDC, L"НАВИГАЦИЯ И ДЕЙСТВИЯ", -1, &sec1Rc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

            const int cardX = 32;
            const int cardW = w - 64;
            const int sec1Y = 98;
            const int rowH = 32;
            const int sec1H = rowH * 6 + 4;
            {
                Gdiplus::Graphics g(memDC);
                FillAndStrokeRounded(g, static_cast<float>(cardX), static_cast<float>(sec1Y),
                                     static_cast<float>(cardW), static_cast<float>(sec1H), 8.0f,
                                     AppTheme::InputBg, AppTheme::RowHairline, true);
            }

            const int descX = cardX + 212;
            HPEN rowPen = CreatePen(PS_SOLID, 1, AppTheme::ToColorRef(AppTheme::RowHairline));

            struct HotkeyRow {
                std::vector<std::pair<const wchar_t*, const wchar_t*>> chips; // {label, trailingSep}
                const wchar_t* desc;
            };
            const HotkeyRow navRows[6] = {
                { {{L"Ctrl", L"+"}, {L"Space", nullptr}},                      L"Подсказки для поля «Паттерн» или «Замена»" },
                { {{L"↑", L"/"}, {L"↓", L" "}, {L"Enter", nullptr}},           L"Выбрать и применить подсказку из списка" },
                { {{L"Tab", nullptr}},                                         L"Открыть выбор папки (Обзор...)" },
                { {{L"Enter", nullptr}},                                       L"Запустить переименование" },
                { {{L"↓", L"/"}, {L"↑", nullptr}},                             L"Переход между полями «Паттерн» и «Замена»" },
                { {{L"Ctrl", L"+"}, {L"C", L"·"}, {L"Esc", nullptr}},          L"Копировать имя в таблице · снять фокус" }
            };

            for (int i = 0; i < 6; ++i) {
                const int ry = sec1Y + 2 + i * rowH;
                if (i > 0) {
                    HGDIOBJ oldPen = SelectObject(memDC, rowPen);
                    MoveToEx(memDC, cardX + 12, ry, nullptr);
                    LineTo(memDC, cardX + cardW - 12, ry);
                    SelectObject(memDC, oldPen);
                }
                int cx = cardX + 12;
                const int cy = ry + rowH / 2;
                for (const auto& chip : navRows[i].chips) {
                    DrawKeycapChip(memDC, state->keyFont, cx, cy, chip.first, false);
                    if (chip.second) {
                        if (chip.second[0] == L' ') cx += 6;
                        else DrawInlineSeparator(memDC, state->smallFont, cx, cy, chip.second);
                    }
                }
                SelectObject(memDC, state->bodyFont);
                SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
                RECT dRc = { descX, ry, cardX + cardW - 12, ry + rowH };
                DrawTextW(memDC, navRows[i].desc, -1, &dRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);
            }

            // Section 2: Replacement tokens
            const int sec2LabelY = sec1Y + sec1H + 14;
            SelectObject(memDC, state->sectionFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            RECT sec2Rc = { 34, sec2LabelY, w - 34, sec2LabelY + 16 };
            DrawTextW(memDC, L"ШАБЛОНЫ ЗАМЕНЫ", -1, &sec2Rc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

            const int sec2Y = sec2LabelY + 20;
            const int sec2H = rowH * 2 + 4;
            {
                Gdiplus::Graphics g(memDC);
                FillAndStrokeRounded(g, static_cast<float>(cardX), static_cast<float>(sec2Y),
                                     static_cast<float>(cardW), static_cast<float>(sec2H), 8.0f,
                                     AppTheme::InputBg, AppTheme::RowHairline, true);
            }

            const HotkeyRow tplRows[2] = {
                { {{L"{n}", L" "}, {L"{n:02}", nullptr}},                      L"Счётчик с 1 (1, 2… или 01, 02…)" },
                { {{L"$1", L" "}, {L"<текст", L" "}, {L">текст", nullptr}},    L"Группа regex · префикс / суффикс без паттерна" }
            };

            for (int i = 0; i < 2; ++i) {
                const int ry = sec2Y + 2 + i * rowH;
                if (i > 0) {
                    HGDIOBJ oldPen = SelectObject(memDC, rowPen);
                    MoveToEx(memDC, cardX + 12, ry, nullptr);
                    LineTo(memDC, cardX + cardW - 12, ry);
                    SelectObject(memDC, oldPen);
                }
                int cx = cardX + 12;
                const int cy = ry + rowH / 2;
                for (const auto& chip : tplRows[i].chips) {
                    DrawKeycapChip(memDC, state->keyFont, cx, cy, chip.first, true);
                    if (chip.second) cx += 6;
                }
                SelectObject(memDC, state->bodyFont);
                SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
                RECT dRc = { descX, ry, cardX + cardW - 12, ry + rowH };
                DrawTextW(memDC, tplRows[i].desc, -1, &dRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);
            }
            DeleteObject(rowPen);

            // Bottom left hint
            SelectObject(memDC, state->smallFont);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            RECT hintRc = { 34, h - 60, w - 160, h - 26 };
            DrawTextW(memDC, L"Esc — закрыть окно", -1, &hintRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);
        }

        SelectObject(memDC, oldFont);
        BitBlt(targetDc, 0, 0, w, h, memDC, 0, 0, SRCCOPY);
        SelectObject(memDC, oldBmp);
        DeleteObject(bmp);
        DeleteDC(memDC);
    };

    switch (message) {
    case WM_NCCREATE:
        SetWindowLongPtr(hWnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(reinterpret_cast<CREATESTRUCT*>(lParam)->lpCreateParams));
        return TRUE;

    case WM_CREATE:
        if (state) {
            const InfoWindowKind infoKind = static_cast<InfoWindowKind>(state->kind);
            state->headingFont = CreateFontW(-19, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
            state->sectionFont = CreateFontW(-11, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
            state->bodyFont = CreateFontW(-13, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
            state->smallFont = CreateFontW(-12, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
            state->keyFont = CreateFontW(-12, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_MODERN, L"Consolas");

            if (infoKind == InfoWindowKind::About && state->owner) {
                state->appIcon = static_cast<HICON>(LoadImageW(
                    state->owner->m_hInstance, MAKEINTRESOURCEW(IDI_MAIN_ICON), IMAGE_ICON, 32, 32, 0));
            }

            wcw::ButtonOptions closeOpts;
            closeOpts.parent = hWnd;
            closeOpts.id = ID_INFO_CLOSE;
            closeOpts.style = WS_VISIBLE;
            closeOpts.text = L"Закрыть";
            closeOpts.isDefault = true;
            closeOpts.isCancel = true;
            closeOpts.appearance = AppTheme::AccentButtonOnCard();
            state->closeButton = wcw::CreateButton(closeOpts);

            if (infoKind == InfoWindowKind::About) {
                wcw::ButtonOptions updOpts;
                updOpts.parent = hWnd;
                updOpts.id = ID_INFO_CHECK_UPDATES;
                updOpts.style = WS_VISIBLE;
                updOpts.text = L"Проверить обновления";
                updOpts.appearance = AppTheme::SecondaryButtonOnCard();
                state->checkUpdatesButton = wcw::CreateButton(updOpts);
                if (state->checkUpdatesButton && state->owner) {
                    EnableWindow(state->checkUpdatesButton, !state->owner->m_updateBusy);
                }
            }
        }
        return 0;

    case WM_SIZE:
        if (state) {
            const int width = LOWORD(lParam);
            const int height = HIWORD(lParam);
            const int sideMargin = 32;
            const int bottomMargin = 28;
            const int buttonWidth = 114;
            const int buttonHeight = 34;
            const int checkUpdatesWidth = 196;

            MoveWindow(state->closeButton, width - sideMargin - buttonWidth, height - bottomMargin - buttonHeight,
                       buttonWidth, buttonHeight, TRUE);
            if (state->checkUpdatesButton) {
                MoveWindow(state->checkUpdatesButton, sideMargin, height - bottomMargin - buttonHeight,
                           checkUpdatesWidth, buttonHeight, TRUE);
            }
        }
        return 0;

    case WM_ERASEBKGND:
        return 1;

    case WM_PAINT:
        {
            PAINTSTRUCT ps = {};
            HDC hdc = BeginPaint(hWnd, &ps);
            paintInfoWindow(hdc);
            EndPaint(hWnd, &ps);
        }
        return 0;

    case WM_PRINTCLIENT:
        paintInfoWindow(reinterpret_cast<HDC>(wParam));
        return 0;

    case WM_MOUSEMOVE:
        if (state && static_cast<InfoWindowKind>(state->kind) == InfoWindowKind::About) {
            if (!state->trackingMouse) {
                TRACKMOUSEEVENT tme = { sizeof(tme), TME_LEAVE, hWnd, 0 };
                TrackMouseEvent(&tme);
                state->trackingMouse = true;
            }
            const POINT pt = { GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            const bool hovered = PtInRect(&state->linkRect, pt) != FALSE;
            if (hovered != state->linkHovered) {
                state->linkHovered = hovered;
                InvalidateRect(hWnd, &state->linkRect, FALSE);
            }
        }
        return 0;

    case WM_MOUSELEAVE:
        if (state) {
            state->trackingMouse = false;
            if (state->linkHovered) {
                state->linkHovered = false;
                InvalidateRect(hWnd, &state->linkRect, FALSE);
            }
        }
        return 0;

    case WM_SETCURSOR:
        if (state && state->linkHovered && LOWORD(lParam) == HTCLIENT) {
            SetCursor(LoadCursor(nullptr, IDC_HAND));
            return TRUE;
        }
        break;

    case WM_LBUTTONUP:
        if (state && static_cast<InfoWindowKind>(state->kind) == InfoWindowKind::About) {
            const POINT pt = { GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
            if (PtInRect(&state->linkRect, pt)) {
                ShellExecuteW(hWnd, L"open", kRepoUrl, nullptr, nullptr, SW_SHOWNORMAL);
                return 0;
            }
        }
        break;

    case WM_KEYDOWN:
        if (wParam == VK_ESCAPE || wParam == VK_RETURN) {
            DestroyWindow(hWnd);
            return 0;
        }
        break;

    case WM_COMMAND:
        if (LOWORD(wParam) == ID_INFO_CHECK_UPDATES && state && state->owner) {
            state->owner->CheckForUpdates();
            return 0;
        }
        if (LOWORD(wParam) == ID_INFO_CLOSE || LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL) {
            DestroyWindow(hWnd);
            return 0;
        }
        break;

    case WM_CLOSE:
        DestroyWindow(hWnd);
        return 0;

    case WM_NCDESTROY:
        if (state) {
            if (state->headingFont) DeleteObject(state->headingFont);
            if (state->sectionFont) DeleteObject(state->sectionFont);
            if (state->bodyFont) DeleteObject(state->bodyFont);
            if (state->smallFont) DeleteObject(state->smallFont);
            if (state->keyFont) DeleteObject(state->keyFont);
            if (state->appIcon) DestroyIcon(state->appIcon);
            if (state->owner) {
                state->owner->OnInfoWindowClosed(static_cast<InfoWindowKind>(state->kind));
            }
            delete state;
            SetWindowLongPtr(hWnd, GWLP_USERDATA, 0);
        }
        return DefWindowProc(hWnd, message, wParam, lParam);
    }

    return DefWindowProc(hWnd, message, wParam, lParam);
}

LRESULT CALLBACK Application::MessageWindowProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* state = reinterpret_cast<MessageWindowState*>(GetWindowLongPtr(hWnd, GWLP_USERDATA));

    switch (message) {
    case WM_NCCREATE:
        SetWindowLongPtr(hWnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(reinterpret_cast<CREATESTRUCT*>(lParam)->lpCreateParams));
        return TRUE;

    case WM_CREATE:
        if (state) {
            state->editBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::CardBg));
            state->textControl = CreateWindowExW(
                0, L"EDIT", state->text.c_str(),
                WS_CHILD | WS_VISIBLE | ES_MULTILINE | ES_WANTRETURN | ES_READONLY,
                12, 12, 100, 100,
                hWnd, reinterpret_cast<HMENU>(ID_MESSAGE_TEXT), GetModuleHandle(nullptr), nullptr
            );
            SetWindowSubclass(state->textControl, TextEditSubclassProc, TEXT_CONTEXT_SUBCLASS_ID, reinterpret_cast<DWORD_PTR>(state->owner));
            if (state->font) {
                SendMessageW(state->textControl, WM_SETFONT, reinterpret_cast<WPARAM>(state->font), FALSE);
            }

            wcw::ButtonOptions primOpts;
            primOpts.parent = hWnd;
            primOpts.id = ID_MESSAGE_PRIMARY;
            primOpts.style = WS_VISIBLE;
            primOpts.text = state->primaryButtonText;
            primOpts.isDefault = true;
            primOpts.appearance = AppTheme::AccentButtonOnCard();
            state->primaryButton = wcw::CreateButton(primOpts);

            if (state->hasSecondaryButton) {
                wcw::ButtonOptions secOpts;
                secOpts.parent = hWnd;
                secOpts.id = ID_MESSAGE_SECONDARY;
                secOpts.style = WS_VISIBLE;
                secOpts.text = state->secondaryButtonText;
                secOpts.isCancel = true;
                secOpts.appearance = AppTheme::SecondaryButtonOnCard();
                state->secondaryButton = wcw::CreateButton(secOpts);
            }
        }
        return 0;

    case WM_SIZE:
        if (state) {
            const int width = LOWORD(lParam);
            const int height = HIWORD(lParam);
            const int margin = 22;
            const int buttonWidth = 136;
            const int buttonHeight = 32;
            const int buttonGap = 10;

            MoveWindow(state->textControl, margin, margin, width - (margin * 2), height - (margin * 3) - buttonHeight, TRUE);
            const int buttonY = height - margin - buttonHeight;
            if (state->hasSecondaryButton && state->secondaryButton) {
                const int primaryX = width - margin - buttonWidth;
                const int secondaryX = primaryX - buttonGap - buttonWidth;
                MoveWindow(state->secondaryButton, secondaryX, buttonY, buttonWidth, buttonHeight, TRUE);
                MoveWindow(state->primaryButton, primaryX, buttonY, buttonWidth, buttonHeight, TRUE);
            } else {
                MoveWindow(state->primaryButton, width - margin - buttonWidth, buttonY, buttonWidth, buttonHeight, TRUE);
            }
        }
        return 0;

    case WM_ERASEBKGND:
        return 1;

    case WM_PAINT:
        {
            PAINTSTRUCT ps = {};
            HDC hdc = BeginPaint(hWnd, &ps);
            RECT clientRect = {};
            GetClientRect(hWnd, &clientRect);
            UiRenderer::DrawBackground(hdc, clientRect);
            RECT cardRect = { 10, 10, clientRect.right - 10, clientRect.bottom - 10 };
            UiRenderer::DrawCard(hdc, cardRect);
            EndPaint(hWnd, &ps);
        }
        return 0;

    case WM_CTLCOLORSTATIC:
    case WM_CTLCOLOREDIT:
        if (state && state->editBrush) {
            HDC hdcControl = reinterpret_cast<HDC>(wParam);
            SetTextColor(hdcControl, AppTheme::ToColorRef(AppTheme::TextPrimary));
            SetBkColor(hdcControl, AppTheme::ToColorRef(AppTheme::CardBg));
            return reinterpret_cast<INT_PTR>(state->editBrush);
        }
        break;

    case WM_COMMAND:
        if (LOWORD(wParam) == ID_MENU_CONTEXT_COPY && g_activeContextEdit) {
            CopyEditSelectionToClipboard(g_activeContextEdit);
            return 0;
        }
        if (LOWORD(wParam) == ID_MENU_CONTEXT_SELECT_ALL && g_activeContextEdit) {
            SendMessageW(g_activeContextEdit, EM_SETSEL, 0, -1);
            return 0;
        }
        if (state) {
            const UINT commandId = LOWORD(wParam);
            if (commandId == ID_MESSAGE_PRIMARY || commandId == IDOK) {
                state->result = state->hasSecondaryButton ? IDYES : IDOK;
                DestroyWindow(hWnd);
                return 0;
            }
            if (commandId == ID_MESSAGE_SECONDARY || commandId == IDCANCEL) {
                state->result = state->hasSecondaryButton ? IDNO : IDCANCEL;
                DestroyWindow(hWnd);
                return 0;
            }
        }
        break;

    case WM_CLOSE:
        if (state) {
            state->result = state->hasSecondaryButton ? IDNO : IDCANCEL;
        }
        DestroyWindow(hWnd);
        return 0;

    case WM_NCDESTROY:
        if (state) {
            if (state->editBrush) {
                DeleteObject(state->editBrush);
                state->editBrush = nullptr;
            }
            if (state->resultOut) {
                *state->resultOut = state->result;
            }
            delete state;
            SetWindowLongPtr(hWnd, GWLP_USERDATA, 0);
        }
        return DefWindowProc(hWnd, message, wParam, lParam);
    }

    return DefWindowProc(hWnd, message, wParam, lParam);
}

LRESULT CALLBACK Application::TextEditSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData) {
    UNREFERENCED_PARAMETER(uIdSubclass);
    auto* app = reinterpret_cast<Application*>(dwRefData);

    if (uMsg == WM_CONTEXTMENU && app) {
        app->ShowTextContextMenu(hWnd, lParam);
        return 0;
    }

    if (uMsg == WM_SETFOCUS && app) {
        const LRESULT res = DefSubclassProc(hWnd, uMsg, wParam, lParam);
        const HWND box = app->ResolveTextBox(hWnd);
        if (box == app->m_hPatternEdit || box == app->m_hReplacementEdit) {
            app->ScheduleSuggestions();
        }
        return res;
    }

    if (uMsg == WM_KILLFOCUS && app) {
        const LRESULT res = DefSubclassProc(hWnd, uMsg, wParam, lParam);
        const HWND box = app->ResolveTextBox(hWnd);
        if ((box == app->m_hPatternEdit || box == app->m_hReplacementEdit) && !app->m_applyingSuggestion) {
            app->HideSuggestions();
        }
        return res;
    }

    return DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

void Application::UpdatePreview() {
    const std::wstring folderText = Trim(GetEditText(m_hFolderEdit));
    const std::wstring pattern = GetEditText(m_hPatternEdit);
    const std::wstring replacement = GetEditText(m_hReplacementEdit);
    UpdateFolderWatcher(folderText);

    RenamerCore::CollectResult result = RenamerCore::CollectOperations(
        folderText, pattern, replacement, m_useRegex, m_ignoreCase, PREVIEW_LIMIT
    );

    wcw::SetValidationError(m_hPatternEdit, result.regexInvalid);

    const size_t visibleCount = result.operations.size();
    const size_t hiddenCount = result.totalCount > visibleCount ? (result.totalCount - visibleCount) : 0;

    std::wstring status = result.status;
    if (result.conflictCount > 0) {
        status += L" · Конфликтов: " + std::to_wstring(result.conflictCount);
    } else if (result.changedCount > 0) {
        status += L" · Изменятся: " + std::to_wstring(result.changedCount);
    }
    if (hiddenCount > 0) {
        status += L" (показано " + std::to_wstring(visibleCount) + L" из " + std::to_wstring(result.totalCount) + L")";
    }

    m_statusIsError = result.regexInvalid || result.conflictCount > 0;
    SetStatusText(status);

    if (result.conflictCount > 0) {
        m_previewBadgeText = L"Конфликтов: " + std::to_wstring(result.conflictCount);
        m_previewBadgeColor = AppTheme::ToColorRef(AppTheme::Danger);
    } else if (result.changedCount > 0) {
        m_previewBadgeText = L"Изменятся: " + std::to_wstring(result.changedCount);
        m_previewBadgeColor = AppTheme::ToColorRef(AppTheme::Success);
    } else if (result.totalCount > 0) {
        m_previewBadgeText = L"Элементов: " + std::to_wstring(result.totalCount);
        m_previewBadgeColor = AppTheme::ToColorRef(AppTheme::TextMuted);
    } else {
        m_previewBadgeText.clear();
        m_previewBadgeColor = AppTheme::ToColorRef(AppTheme::TextMuted);
    }

    const std::wstring emptyMsg = result.operations.empty() ? result.status : L"";
    m_previewTable.SetData(std::move(result.operations), emptyMsg, hiddenCount);

    if (m_hWnd) {
        RECT headerStrip = {};
        GetClientRect(m_hWnd, &headerStrip);
        headerStrip.top = 250;
        headerStrip.bottom = 300;
        InvalidateRect(m_hWnd, &headerStrip, FALSE);
    }
}

void Application::RenameFiles() {
    HideSuggestions();
    const std::wstring folderText = Trim(GetEditText(m_hFolderEdit));
    const std::wstring pattern = GetEditText(m_hPatternEdit);
    const std::wstring replacement = GetEditText(m_hReplacementEdit);
    RenamerCore::CollectResult collectResult = RenamerCore::CollectOperations(
        folderText, pattern, replacement, m_useRegex, m_ignoreCase
    );

    if (collectResult.operations.empty()) {
        m_toast.Show(m_hWnd, m_hInstance, ToastNotification::Kind::Info,
                     L"Нет совпадений", collectResult.status);
        return;
    }

    const size_t totalInFolder = RenamerCore::CollectOperations(folderText, L"", L"", false, false).totalCount;
    const fs::path folderPath(folderText);
    std::wstring folderDisplay = folderPath.filename().wstring();
    if (folderDisplay.empty()) folderDisplay = folderText;

    const RenamerCore::ExecuteResult executeResult = RenamerCore::ExecuteRename(collectResult.operations);
    if (executeResult.status == RenamerCore::ExecuteStatus::NoChanges) {
        m_toast.Show(m_hWnd, m_hInstance, ToastNotification::Kind::Info,
                     L"Изменений нет", L"Имена уже соответствуют шаблону");
        return;
    }

    if (executeResult.status == RenamerCore::ExecuteStatus::Error) {
        ShowStyledMessage(L"Ошибка", executeResult.message);
        UpdatePreview();
        return;
    }

    const size_t denom = (std::max)(totalInFolder, executeResult.renamedCount);
    const std::wstring title = L"Переименовано " + std::to_wstring(executeResult.renamedCount) +
                               L" из " + std::to_wstring(denom);
    const std::wstring subtitle = L"Папка: " + folderDisplay;
    m_toast.Show(m_hWnd, m_hInstance, ToastNotification::Kind::Success, title, subtitle);
    UpdatePreview();
}

void Application::SelectFolder() {
    const std::wstring selectedFolder = BrowseForFolder();
    if (!selectedFolder.empty()) {
        m_lastExplorerFolder = selectedFolder;
        SetEditText(m_hFolderEdit, selectedFolder);
        UpdatePreview();
    }
}

std::wstring Application::BrowseForFolder() const {
    IFileOpenDialog* dialog = nullptr;
    HRESULT hr = CoCreateInstance(CLSID_FileOpenDialog, nullptr, CLSCTX_INPROC_SERVER, IID_PPV_ARGS(&dialog));
    if (FAILED(hr) || !dialog) return L"";

    DWORD options = 0;
    dialog->GetOptions(&options);
    dialog->SetOptions(options | FOS_PICKFOLDERS | FOS_FORCEFILESYSTEM | FOS_PATHMUSTEXIST);
    dialog->SetTitle(L"Выберите папку");

    std::wstring selectedFolder;
    if (dialog->Show(m_hWnd) == S_OK) {
        IShellItem* item = nullptr;
        if (SUCCEEDED(dialog->GetResult(&item)) && item) {
            PWSTR folderPath = nullptr;
            if (SUCCEEDED(item->GetDisplayName(SIGDN_FILESYSPATH, &folderPath)) && folderPath) {
                selectedFolder = folderPath;
                CoTaskMemFree(folderPath);
            }
            item->Release();
        }
    }

    dialog->Release();
    return selectedFolder;
}

void Application::PrefillFolderFromExplorer() {
    std::wstring folder = ExplorerPathProvider::GetActiveExplorerPath(false);
    if (folder.empty()) {
        std::error_code currentEc;
        folder = fs::current_path(currentEc).wstring();
    }

    if (!folder.empty()) {
        std::error_code dirEc;
        if (fs::is_directory(folder, dirEc)) {
            m_lastExplorerFolder = folder;
            SetEditText(m_hFolderEdit, folder);
        }
    }
}

void Application::SyncFolderFromExplorer() {
    const std::wstring folder = ExplorerPathProvider::GetActiveExplorerPath(true);
    if (folder.empty()) return;

    if (PathCompareKey(folder) == PathCompareKey(m_lastExplorerFolder)) return;

    m_lastExplorerFolder = folder;
    if (PathCompareKey(GetEditText(m_hFolderEdit)) != PathCompareKey(folder)) {
        SetEditText(m_hFolderEdit, folder);
        UpdatePreview();
    }
}

void Application::UpdateFolderWatcher(const std::wstring& folderText) {
    const std::wstring folder = Trim(folderText);
    const std::wstring folderKey = PathCompareKey(folder);
    if (folderKey.empty()) {
        StopFolderWatcher();
        return;
    }

    std::error_code ec;
    if (!fs::is_directory(fs::path(folder), ec)) {
        StopFolderWatcher();
        return;
    }

    if (folderKey == m_watchedFolderKey && m_folderWatchThread.joinable()) return;

    StopFolderWatcher();

    HANDLE directoryHandle = CreateFileW(
        folder.c_str(),
        FILE_LIST_DIRECTORY,
        FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
        nullptr,
        OPEN_EXISTING,
        FILE_FLAG_BACKUP_SEMANTICS | FILE_FLAG_OVERLAPPED,
        nullptr
    );
    if (directoryHandle == INVALID_HANDLE_VALUE) return;

    HANDLE stopEvent = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    if (!stopEvent) {
        CloseHandle(directoryHandle);
        return;
    }

    m_watchedFolderKey = folderKey;
    m_folderWatchDirectoryHandle = directoryHandle;
    m_folderWatchStopEvent = stopEvent;
    m_folderWatchRefreshPosted.store(false);
    m_folderWatchThread = std::thread(&Application::FolderWatcherThreadProc, this, directoryHandle, stopEvent);
}

void Application::StopFolderWatcher() {
    m_watchedFolderKey.clear();
    m_folderWatchRefreshPosted.store(false);
    if (m_hWnd && IsWindow(m_hWnd)) {
        KillTimer(m_hWnd, FOLDER_WATCH_DEBOUNCE_TIMER_ID);
    }

    if (m_folderWatchStopEvent) SetEvent(m_folderWatchStopEvent);
    if (m_folderWatchDirectoryHandle != INVALID_HANDLE_VALUE) CancelIoEx(m_folderWatchDirectoryHandle, nullptr);
    if (m_folderWatchThread.joinable()) m_folderWatchThread.join();

    if (m_folderWatchDirectoryHandle != INVALID_HANDLE_VALUE) {
        CloseHandle(m_folderWatchDirectoryHandle);
        m_folderWatchDirectoryHandle = INVALID_HANDLE_VALUE;
    }
    if (m_folderWatchStopEvent) {
        CloseHandle(m_folderWatchStopEvent);
        m_folderWatchStopEvent = nullptr;
    }
}

void Application::FolderWatcherThreadProc(HANDLE directoryHandle, HANDLE stopEvent) {
    std::array<std::uint8_t, 16 * 1024> buffer = {};
    HANDLE ioEvent = CreateEventW(nullptr, TRUE, FALSE, nullptr);
    if (!ioEvent) return;

    const DWORD notifyFilter = FILE_NOTIFY_CHANGE_FILE_NAME | FILE_NOTIFY_CHANGE_DIR_NAME;

    for (;;) {
        if (WaitForSingleObject(stopEvent, 0) == WAIT_OBJECT_0) break;

        OVERLAPPED overlapped = {};
        overlapped.hEvent = ioEvent;
        ResetEvent(ioEvent);

        BOOL readStarted = ReadDirectoryChangesW(
            directoryHandle, buffer.data(), static_cast<DWORD>(buffer.size()),
            FALSE, notifyFilter, nullptr, &overlapped, nullptr
        );

        if (!readStarted && GetLastError() != ERROR_IO_PENDING) break;

        HANDLE waitHandles[2] = { stopEvent, ioEvent };
        const DWORD waitResult = WaitForMultipleObjects(2, waitHandles, FALSE, INFINITE);
        if (waitResult != (WAIT_OBJECT_0 + 1)) {
            CancelIoEx(directoryHandle, &overlapped);
            break;
        }

        DWORD bytesTransferred = 0;
        if (!GetOverlappedResult(directoryHandle, &overlapped, &bytesTransferred, FALSE)) {
            const DWORD resultError = GetLastError();
            if (resultError == ERROR_NOTIFY_ENUM_DIR) {
                PostFolderWatcherRefresh();
                continue;
            }
            break;
        }

        if (bytesTransferred > 0) {
            PostFolderWatcherRefresh();
        }
    }

    CloseHandle(ioEvent);
}

void Application::PostFolderWatcherRefresh() {
    if (m_folderWatchRefreshPosted.exchange(true)) return;
    HWND targetWindow = m_hWnd;
    if (!targetWindow || !IsWindow(targetWindow)) {
        m_folderWatchRefreshPosted.store(false);
        return;
    }
    if (!PostMessageW(targetWindow, WM_APP_FOLDER_CONTENT_CHANGED, 0, 0)) {
        m_folderWatchRefreshPosted.store(false);
    }
}

HWND Application::GetInnerEdit(HWND textBox) const {
    if (!textBox) return nullptr;
    if (textBox == m_hFolderEdit || textBox == m_hPatternEdit || textBox == m_hReplacementEdit) {
        return GetWindow(textBox, GW_CHILD);
    }
    return textBox;
}

HWND Application::ResolveTextBox(HWND control) const {
    if (!control) return nullptr;
    if (control == m_hFolderEdit || control == m_hPatternEdit || control == m_hReplacementEdit) {
        return control;
    }
    HWND parent = GetParent(control);
    if (parent == m_hFolderEdit || parent == m_hPatternEdit || parent == m_hReplacementEdit) {
        return parent;
    }
    return nullptr;
}

void Application::FocusTextBox(HWND textBox) {
    if (textBox && IsWindow(textBox)) {
        SetFocus(textBox);
    }
}

void Application::SetUseRegex(bool enabled) {
    m_useRegex = enabled;
    if (m_hRegexCheckbox) {
        wcw::SetChecked(m_hRegexCheckbox, enabled);
    }
}

void Application::SetIgnoreCase(bool enabled) {
    m_ignoreCase = enabled;
    if (m_hIgnoreCaseCheckbox) {
        wcw::SetChecked(m_hIgnoreCaseCheckbox, enabled);
    }
}

std::wstring Application::GetEditText(HWND control) const {
    if (!control) return L"";
    if (control == m_hFolderEdit || control == m_hPatternEdit || control == m_hReplacementEdit) {
        return wcw::GetTextBoxText(control);
    }

    const int len = GetWindowTextLengthW(control);
    if (len <= 0) return L"";

    std::wstring text(static_cast<size_t>(len) + 1, L'\0');
    GetWindowTextW(control, text.data(), len + 1);
    text.resize(wcslen(text.c_str()));
    return text;
}

void Application::SetEditText(HWND control, const std::wstring& text) {
    if (!control) return;
    if (control == m_hFolderEdit || control == m_hPatternEdit || control == m_hReplacementEdit) {
        wcw::SetTextBoxText(control, text);
        return;
    }
    SetWindowTextW(control, text.c_str());
}

void Application::SetStatusText(const std::wstring& text) {
    if (m_hStatusLabel) {
        SetWindowTextW(m_hStatusLabel, text.c_str());
        InvalidateRect(m_hStatusLabel, nullptr, TRUE);
    }
}
