#include "Application.h"

#include "AppTheme.h"

#include <commctrl.h>
#include <dwmapi.h>
#include <objidl.h>
#include <gdiplus.h>
#include <windowsx.h>
#include <wcw/Controls.h>
#include <wcw/Geometry.h>
#include <wcw/Runtime.h>

#include <algorithm>

namespace {
constexpr wchar_t SUGGESTION_CLASS[] = L"FileRenamerSuggestions";
constexpr wchar_t SUGGESTION_LIST_CLASS[] = L"FileRenamerSuggestionList";
constexpr int LIST_ID = 2301;
constexpr int DETAILS_ID = 2302;
constexpr int LIST_SCROLL_ID = 2303;
constexpr int DETAILS_SCROLL_ID = 2304;
constexpr float SCROLLBAR_WIDTH_DIP = 12.0f;
constexpr float ITEM_HEIGHT_DIP = 46.0f;

// Complete a partially typed token, but never replace unrelated text or a
// selection. Used both for filtering the list and for inserting its choice.
DWORD TokenStart(const std::wstring& text, DWORD start, DWORD end) {
    if (start != end || start == 0 || start > text.size()) return start;
    const auto brace = text.rfind(L'{', start - 1);
    const auto dollar = text.rfind(L'$', start - 1);
    if (brace != std::wstring::npos) {
        const auto prefix = text.substr(brace, start - brace);
        if (prefix == L"{" || prefix == L"{n" ||
            (prefix.rfind(L"{n:", 0) == 0 && prefix.find_first_not_of(L"0123456789", 3) == std::wstring::npos)) {
            return static_cast<DWORD>(brace);
        }
    }
    if (dollar != std::wstring::npos) {
        size_t runStart = dollar;
        while (runStart > 0 && text[runStart - 1] == L'$') --runStart;
        if ((dollar - runStart + 1) % 2 == 0) {
            if (start == dollar + 1) return static_cast<DWORD>(dollar - 1); // $$
        } else {
            const auto tail = text.substr(dollar + 1, start - dollar - 1);
            if (tail == L"&" || tail.find_first_not_of(L"0123456789") == std::wstring::npos) {
                return static_cast<DWORD>(dollar);
            }
        }
    }
    return start;
}

DWORD TokenEnd(const std::wstring& text, DWORD start, DWORD caret) {
    size_t end = caret;
    if (text[start] == L'$') {
        const auto prefix = text.substr(start + 1, caret - start - 1);
        if (prefix.empty() && end < text.size() && (text[end] == L'&' || text[end] == L'$')) {
            ++end;
        } else if (prefix.find_first_not_of(L"0123456789") == std::wstring::npos) {
            while (end < text.size() && text[end] >= L'0' && text[end] <= L'9') ++end;
        }
    } else {
        while (end < text.size() && std::wstring(L"n:0123456789").find(text[end]) != std::wstring::npos) ++end;
        end = end < text.size() && text[end] == L'}' ? end + 1 : caret;
    }
    return static_cast<DWORD>(end);
}

int SuggestionItemHeightPx(HWND hwnd) {
    const unsigned dpi = hwnd ? GetDpiForWindow(hwnd) : USER_DEFAULT_SCREEN_DPI;
    return (std::max)(38, wcw::DipToPx(ITEM_HEIGHT_DIP, dpi));
}

void DrawRoundedPill(Gdiplus::Graphics& g, float x, float y, float w, float h, float r, wcw::Color fill) {
    if (w <= 0.0f || h <= 0.0f) return;
    g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
    g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);
    Gdiplus::GraphicsPath path;
    r = (std::min)(r, (std::min)(w, h) * 0.5f);
    if (r <= 0.0f) {
        path.AddRectangle(Gdiplus::RectF(x, y, w, h));
    } else {
        const float d = r * 2.0f;
        path.AddArc(x, y, d, d, 180.0f, 90.0f);
        path.AddArc(x + w - d, y, d, d, 270.0f, 90.0f);
        path.AddArc(x + w - d, y + h - d, d, d, 0.0f, 90.0f);
        path.AddArc(x, y + h - d, d, d, 90.0f, 90.0f);
        path.CloseFigure();
    }
    Gdiplus::SolidBrush brush(AppTheme::ToGdiPlus(fill));
    g.FillPath(&brush, &path);
}

void PaintSuggestionWindowSurface(HWND window, HDC hdc, bool dwmRounded) {
    RECT rc = {};
    GetClientRect(window, &rc);
    const int width = rc.right - rc.left;
    const int height = rc.bottom - rc.top;
    if (width <= 0 || height <= 0) return;

    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP bmp = CreateCompatibleBitmap(hdc, width, height);
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);

    HBRUSH bgBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::CardBg));
    FillRect(memDC, &rc, bgBrush);
    DeleteObject(bgBrush);

    {
        Gdiplus::Graphics g(memDC);
        g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
        g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);

        DrawRoundedPill(g, 8.0f, 208.0f, static_cast<float>(width - 16),
                        static_cast<float>(height - 216), 6.0f, AppTheme::InputBg);

        Gdiplus::Pen dividerPen(AppTheme::ToGdiPlus(AppTheme::RowHairline), 1.0f);
        g.DrawLine(&dividerPen, 10.0f, 204.5f, static_cast<float>(width - 10), 204.5f);

        if (!dwmRounded) {
            Gdiplus::Pen borderPen(AppTheme::ToGdiPlus(AppTheme::InputBorder), 1.0f);
            borderPen.SetAlignment(Gdiplus::PenAlignmentCenter);
            g.DrawRectangle(&borderPen, 0.5f, 0.5f, static_cast<float>(width - 1), static_cast<float>(height - 1));
        }
    }

    BitBlt(hdc, 0, 0, width, height, memDC, 0, 0, SRCCOPY);
    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteDC(memDC);
}

bool g_suggestionDwmRounded = false;
} // namespace

void Application::ScheduleSuggestions() {
    if (m_applyingSuggestion) return;
    const HWND focusBox = ResolveTextBox(GetFocus());
    if (focusBox == m_hPatternEdit && m_useRegex) {
        SetTimer(m_hWnd, SUGGESTION_TIMER_ID, 220, nullptr);
        return;
    }
    if (focusBox == m_hReplacementEdit) {
        HWND edit = GetInnerEdit(m_hReplacementEdit);
        DWORD start = 0, end = 0;
        SendMessageW(edit, EM_GETSEL, reinterpret_cast<WPARAM>(&start), reinterpret_cast<LPARAM>(&end));
        const auto text = GetEditText(m_hReplacementEdit);
        if (TokenStart(text, start, end) < start) {
            SetTimer(m_hWnd, SUGGESTION_TIMER_ID, 220, nullptr);
            return;
        }
    }
    HideSuggestions();
}

void Application::HideSuggestions() {
    if (m_hWnd) KillTimer(m_hWnd, SUGGESTION_TIMER_ID);
    if (m_hSuggestionWindow) ShowWindow(m_hSuggestionWindow, SW_HIDE);
    m_suggestionTarget = nullptr;
    m_hoveredSuggestion = -1;
}

void Application::SelectSuggestionIndex(int index) {
    if (m_suggestions.empty()) {
        m_selectedSuggestion = -1;
    } else {
        const int count = static_cast<int>(m_suggestions.size());
        m_selectedSuggestion = ((index % count) + count) % count;
    }
    if (m_hSuggestionList) InvalidateRect(m_hSuggestionList, nullptr, FALSE);
    UpdateSuggestionDetails();
}

void Application::ShowSuggestions(HWND target, bool explicitTrigger) {
    KillTimer(m_hWnd, SUGGESTION_TIMER_ID);
    target = ResolveTextBox(target);
    if (m_applyingSuggestion || (target != m_hPatternEdit && target != m_hReplacementEdit)) {
        HideSuggestions();
        return;
    }
    const bool patterns = (target == m_hPatternEdit);
    if (!explicitTrigger && patterns && !m_useRegex) {
        HideSuggestions();
        return;
    }

    const auto entries = RenamerCore::CollectOperations(GetEditText(m_hFolderEdit), L"", L"", false, false);
    const auto pattern = GetEditText(m_hPatternEdit);

    bool filteringToken = false;
    std::wstring tokenPrefix;
    if (!patterns) {
        HWND edit = GetInnerEdit(target);
        DWORD start = 0, end = 0;
        SendMessageW(edit, EM_GETSEL, reinterpret_cast<WPARAM>(&start), reinterpret_cast<LPARAM>(&end));
        const auto text = GetEditText(target);
        const DWORD tokenStart = TokenStart(text, start, end);
        if (tokenStart < start) {
            filteringToken = true;
            tokenPrefix = text.substr(tokenStart, start - tokenStart);
        } else if (!explicitTrigger) {
            HideSuggestions();
            return;
        }
    }

    m_suggestions = patterns
        ? RenamerCore::SuggestPatterns(entries.operations, m_ignoreCase)
        : RenamerCore::SuggestReplacements(pattern, m_useRegex, m_ignoreCase, entries.operations,
            pattern == m_groupLabelPattern ? m_groupLabels : std::vector<std::wstring>{});

    if (filteringToken) {
        m_suggestions.erase(std::remove_if(m_suggestions.begin(), m_suggestions.end(), [&](const auto& s) {
            return s.replaceWholeField || s.replacement.rfind(tokenPrefix, 0) != 0;
        }), m_suggestions.end());
    }

    if (!m_hSuggestionWindow) {
        WNDCLASSW wc = {};
        wc.lpfnWndProc = SuggestionWindowProc;
        wc.hInstance = m_hInstance;
        wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
        wc.lpszClassName = SUGGESTION_CLASS;
        if (!RegisterClassW(&wc) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) return;

        WNDCLASSW listWc = {};
        listWc.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
        listWc.lpfnWndProc = SuggestionListProc;
        listWc.hInstance = m_hInstance;
        listWc.hCursor = LoadCursor(nullptr, IDC_ARROW);
        listWc.lpszClassName = SUGGESTION_LIST_CLASS;
        if (!RegisterClassW(&listWc) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) return;

        m_hSuggestionWindow = CreateWindowExW(WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE,
            SUGGESTION_CLASS, L"Подсказки переименования", WS_POPUP | WS_CLIPCHILDREN,
            0, 0, 0, 0, m_hWnd, nullptr, m_hInstance, this);
        if (!m_hSuggestionWindow) return;

        const DWM_WINDOW_CORNER_PREFERENCE cornerPref = DWMWCP_ROUND;
        g_suggestionDwmRounded = SUCCEEDED(DwmSetWindowAttribute(
            m_hSuggestionWindow, DWMWA_WINDOW_CORNER_PREFERENCE, &cornerPref, sizeof(cornerPref)));
        if (g_suggestionDwmRounded) {
            const COLORREF borderColor = AppTheme::ToColorRef(AppTheme::InputBorder);
            DwmSetWindowAttribute(m_hSuggestionWindow, DWMWA_BORDER_COLOR, &borderColor, sizeof(borderColor));
        }

        auto createScroll = [&](int id, wcw::Color bg) {
            wcw::ScrollViewOptions options;
            options.parent = m_hSuggestionWindow;
            options.id = id;
            options.style = WS_VISIBLE;
            AppTheme::ConfigureScrollView(options, bg);
            HWND scroll = wcw::CreateScrollView(options);
            SetWindowSubclass(scroll, SuggestionScrollProc, 1, reinterpret_cast<DWORD_PTR>(this));
            SetWindowSubclass(wcw::GetScrollContentWindow(scroll), SuggestionScrollProc, 1,
                reinterpret_cast<DWORD_PTR>(this));
            return scroll;
        };

        m_hSuggestionListScroll = createScroll(LIST_SCROLL_ID, AppTheme::CardBg);
        m_hSuggestionDetailsScroll = createScroll(DETAILS_SCROLL_ID, AppTheme::InputBg);
        if (!m_hSuggestionListScroll || !m_hSuggestionDetailsScroll) {
            DestroyWindow(m_hSuggestionWindow);
            m_hSuggestionWindow = nullptr;
            return;
        }

        m_hSuggestionList = CreateWindowExW(0, SUGGESTION_LIST_CLASS, L"",
            WS_CHILD | WS_VISIBLE,
            0, 0, 0, 0, wcw::GetScrollContentWindow(m_hSuggestionListScroll),
            reinterpret_cast<HMENU>(static_cast<INT_PTR>(LIST_ID)), m_hInstance, this);

        m_hSuggestionDetails = CreateWindowExW(0, L"EDIT", L"",
            WS_CHILD | WS_VISIBLE | ES_MULTILINE | ES_READONLY,
            0, 0, 0, 0, wcw::GetScrollContentWindow(m_hSuggestionDetailsScroll),
            reinterpret_cast<HMENU>(static_cast<INT_PTR>(DETAILS_ID)), m_hInstance, nullptr);

        SendMessageW(m_hSuggestionDetails, WM_SETFONT, reinterpret_cast<WPARAM>(m_hFont), FALSE);
        SetWindowSubclass(m_hSuggestionDetails, SuggestionDetailsProc, 1, reinterpret_cast<DWORD_PTR>(this));
    }

    m_suggestionTarget = target;
    m_hoveredSuggestion = -1;
    m_selectedSuggestion = m_suggestions.empty() ? -1 : 0;

    RECT anchor = {};
    GetWindowRect(target, &anchor);
    MONITORINFO monitor = { sizeof(MONITORINFO) };
    GetMonitorInfoW(MonitorFromWindow(target, MONITOR_DEFAULTTONEAREST), &monitor);
    const int width = (std::min)((std::max)(640, static_cast<int>(anchor.right - anchor.left + 124)),
        static_cast<int>(monitor.rcWork.right - monitor.rcWork.left));
    const int height = (std::min)(386, static_cast<int>(monitor.rcWork.bottom - monitor.rcWork.top));
    const int x = std::clamp(static_cast<int>(anchor.left), static_cast<int>(monitor.rcWork.left),
        static_cast<int>(monitor.rcWork.right) - width);
    const int y = std::clamp(static_cast<int>(anchor.bottom + 4), static_cast<int>(monitor.rcWork.top),
        static_cast<int>(monitor.rcWork.bottom) - height);

    const unsigned dpi = GetDpiForWindow(m_hSuggestionWindow);
    const int itemH = SuggestionItemHeightPx(m_hSuggestionWindow);
    const int listViewportH = 192;
    const int listHeight = (std::max)(1, static_cast<int>(m_suggestions.size())) * itemH;
    const int listBar = listHeight > listViewportH ? wcw::DipToPx(SCROLLBAR_WIDTH_DIP, dpi) : 0;

    MoveWindow(m_hSuggestionListScroll, 10, 10, width - 20, listViewportH, TRUE);
    MoveWindow(m_hSuggestionList, 0, 0, (std::max)(1, width - 20 - listBar), (std::max)(listViewportH, listHeight), TRUE);
    wcw::SetScrollContentExtent(m_hSuggestionListScroll, { 0.0f, wcw::PxToDip(listHeight, dpi) });
    wcw::SetScrollOffset(m_hSuggestionListScroll, {});

    MoveWindow(m_hSuggestionDetailsScroll, 12, listViewportH + 22, width - 24, height - listViewportH - 34, TRUE);
    UpdateSuggestionDetails();
    SetWindowPos(m_hSuggestionWindow, HWND_TOP, x, y, width, height, SWP_NOACTIVATE | SWP_SHOWWINDOW);
    InvalidateRect(m_hSuggestionWindow, nullptr, TRUE);
    InvalidateRect(m_hSuggestionList, nullptr, FALSE);
}

void Application::UpdateSuggestionDetails() {
    if (m_selectedSuggestion < 0 || static_cast<size_t>(m_selectedSuggestion) >= m_suggestions.size()) {
        SetEditText(m_hSuggestionDetails,
            L"Выберите папку с похожими файлами — приложение найдёт блоки и форматы номеров.\r\n"
            L"В поле замены: Ctrl+Space — готовые шаблоны, счётчики {n} и группы regex.\r\n\r\nEsc — закрыть.");
        LayoutSuggestionDetails();
        return;
    }

    const auto& s = m_suggestions[static_cast<size_t>(m_selectedSuggestion)];
    const bool patterns = (m_suggestionTarget == m_hPatternEdit);
    std::wstring text;
    if (patterns) {
        text = L"Enter / двойной щелчок — применить паттерн и шаблон замены; Esc — закрыть.\r\n";
    } else if (s.replaceWholeField) {
        text = L"Enter / двойной щелчок — подставить готовый шаблон замены; Esc — закрыть.\r\n";
    } else {
        text = L"Enter / двойной щелчок — вставить токен в позицию курсора; Esc — закрыть.\r\n";
    }

    text += s.description + L"\r\n\r\n";
    if (patterns) {
        text += L"Паттерн: " + s.pattern + L"\r\nЗамена: " +
            (s.replacement.empty() ? L"(пусто — удалить совпадение)" : s.replacement) + L"\r\n";
    } else if (s.replaceWholeField) {
        text += L"Шаблон: " + s.replacement + L"\r\n";
    }
    if (!s.exampleBefore.empty()) text += s.exampleBefore + L"  →  " + s.exampleAfter + L"\r\n";
    if (!s.unmatchedExample.empty()) text += L"Не подходит: " + s.unmatchedExample;

    SetEditText(m_hSuggestionDetails, text);
    LayoutSuggestionDetails();

    // Keep selected item scrolled into view in custom viewport.
    const unsigned dpi = GetDpiForWindow(m_hSuggestionListScroll);
    const int itemH = SuggestionItemHeightPx(m_hSuggestionListScroll);
    RECT viewport = {};
    GetClientRect(m_hSuggestionListScroll, &viewport);
    const auto offset = wcw::GetScrollOffset(m_hSuggestionListScroll).value_or(wcw::ScrollOffsetDip{});
    float y = offset.y;
    const float top = wcw::PxToDip(m_selectedSuggestion * itemH, dpi);
    const float bottom = top + wcw::PxToDip(itemH, dpi);
    const float page = wcw::PxToDip(viewport.bottom, dpi);
    if (top < y) y = top;
    else if (bottom > y + page) y = bottom - page;
    wcw::SetScrollOffset(m_hSuggestionListScroll, { 0.0f, y });
}

void Application::LayoutSuggestionDetails() {
    if (!m_hSuggestionDetails || !m_hSuggestionDetailsScroll) return;
    RECT bounds = {};
    GetClientRect(m_hSuggestionDetailsScroll, &bounds);
    if (bounds.right <= 0 || bounds.bottom <= 0) return;

    HDC dc = GetDC(m_hSuggestionDetails);
    const auto oldFont = SelectObject(dc, m_hFont);
    TEXTMETRICW metrics = {};
    GetTextMetricsW(dc, &metrics);
    SelectObject(dc, oldFont);
    ReleaseDC(m_hSuggestionDetails, dc);

    const unsigned dpi = GetDpiForWindow(m_hSuggestionDetailsScroll);
    int width = bounds.right;
    auto measure = [&] {
        MoveWindow(m_hSuggestionDetails, 0, 0, width, bounds.bottom, FALSE);
        return static_cast<int>(SendMessageW(m_hSuggestionDetails, EM_GETLINECOUNT, 0, 0)) *
            (std::max)(1L, metrics.tmHeight) + 6;
    };
    int contentHeight = measure();
    if (contentHeight > bounds.bottom) {
        width = (std::max)(1, width - wcw::DipToPx(SCROLLBAR_WIDTH_DIP, dpi));
        contentHeight = measure();
    }
    MoveWindow(m_hSuggestionDetails, 0, 0, width, (std::max)(static_cast<int>(bounds.bottom), contentHeight), TRUE);
    wcw::SetScrollContentExtent(m_hSuggestionDetailsScroll, { 0.0f, wcw::PxToDip(contentHeight, dpi) });
    wcw::SetScrollOffset(m_hSuggestionDetailsScroll, {});
}

void Application::ApplySuggestion() {
    if (m_selectedSuggestion < 0 || static_cast<size_t>(m_selectedSuggestion) >= m_suggestions.size()) {
        HideSuggestions();
        return;
    }

    const auto s = m_suggestions[static_cast<size_t>(m_selectedSuggestion)];
    const HWND target = m_suggestionTarget;
    m_applyingSuggestion = true;

    if (target == m_hPatternEdit) {
        SetUseRegex(true);
        if (s.requiresIgnoreCase) {
            SetIgnoreCase(true);
        }
        SetEditText(m_hPatternEdit, s.pattern);
        SetEditText(m_hReplacementEdit, s.replacement);
        m_groupLabelPattern = s.pattern;
        m_groupLabels = s.groups;
        FocusTextBox(m_hReplacementEdit);
        HWND repEdit = GetInnerEdit(m_hReplacementEdit);
        const size_t placeholder = s.replacement.rfind(L"Название", 0) == 0 ? 8 : 0;
        SendMessageW(repEdit, EM_SETSEL, 0, static_cast<LPARAM>(placeholder));
    } else if (target == m_hReplacementEdit) {
        HWND edit = GetInnerEdit(target);
        if (s.replaceWholeField) {
            SetEditText(target, s.replacement);
            FocusTextBox(target);
            const size_t placeholder = s.replacement.rfind(L"Название", 0) == 0 ? 8 : 0;
            SendMessageW(edit, EM_SETSEL, 0, static_cast<LPARAM>(placeholder));
        } else {
            DWORD start = 0, end = 0;
            SendMessageW(edit, EM_GETSEL, reinterpret_cast<WPARAM>(&start), reinterpret_cast<LPARAM>(&end));
            const auto text = GetEditText(target);
            const DWORD tokenStart = TokenStart(text, start, end);
            if (tokenStart < start) end = TokenEnd(text, tokenStart, start);
            start = tokenStart;
            SendMessageW(edit, EM_SETSEL, start, end);
            SendMessageW(edit, EM_REPLACESEL, TRUE, reinterpret_cast<LPARAM>(s.replacement.c_str()));
        }
    }

    HideSuggestions();
    m_applyingSuggestion = false;
    UpdatePreview();
}

bool Application::HandleSuggestionKey(WPARAM key) {
    const HWND focusBox = ResolveTextBox(GetFocus());
    if (key == VK_SPACE && (GetKeyState(VK_CONTROL) & 0x8000) &&
        (focusBox == m_hPatternEdit || focusBox == m_hReplacementEdit)) {
        ShowSuggestions(focusBox, true);
        return true;
    }
    if (!m_hSuggestionWindow || !IsWindowVisible(m_hSuggestionWindow) || focusBox != m_suggestionTarget) {
        return false;
    }
    if (key == VK_ESCAPE) {
        HideSuggestions();
        return true;
    }
    if (key == VK_RETURN) {
        ApplySuggestion();
        return true;
    }
    if (key == VK_UP || key == VK_DOWN) {
        const int count = static_cast<int>(m_suggestions.size());
        if (count > 0) {
            SelectSuggestionIndex(m_selectedSuggestion + (key == VK_DOWN ? 1 : -1));
        }
        return true;
    }
    if (key == VK_TAB) HideSuggestions();
    return false;
}

LRESULT CALLBACK Application::SuggestionWindowProc(HWND window, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* app = reinterpret_cast<Application*>(GetWindowLongPtrW(window, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        app = static_cast<Application*>(reinterpret_cast<CREATESTRUCTW*>(lParam)->lpCreateParams);
        SetWindowLongPtrW(window, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(app));
    }
    if (!app) return DefWindowProcW(window, message, wParam, lParam);

    switch (message) {
    case WM_MOUSEACTIVATE:
        return MA_NOACTIVATE;
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT:
        {
            PAINTSTRUCT ps = {};
            HDC hdc = BeginPaint(window, &ps);
            PaintSuggestionWindowSurface(window, hdc, g_suggestionDwmRounded);
            EndPaint(window, &ps);
            return 0;
        }
    case WM_PRINTCLIENT:
        PaintSuggestionWindowSurface(window, reinterpret_cast<HDC>(wParam), g_suggestionDwmRounded);
        return 0;
    case WM_CTLCOLOREDIT:
    case WM_CTLCOLORSTATIC:
        {
            static HBRUSH s_detailsBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::InputBg));
            SetTextColor(reinterpret_cast<HDC>(wParam), AppTheme::ToColorRef(AppTheme::TextPrimary));
            SetBkColor(reinterpret_cast<HDC>(wParam), AppTheme::ToColorRef(AppTheme::InputBg));
            return reinterpret_cast<LRESULT>(s_detailsBrush);
        }
    }
    return DefWindowProcW(window, message, wParam, lParam);
}

LRESULT CALLBACK Application::SuggestionListProc(HWND window, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* app = reinterpret_cast<Application*>(GetWindowLongPtrW(window, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        app = static_cast<Application*>(reinterpret_cast<CREATESTRUCTW*>(lParam)->lpCreateParams);
        SetWindowLongPtrW(window, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(app));
        return TRUE;
    }
    if (!app) return DefWindowProcW(window, message, wParam, lParam);

    switch (message) {
    case WM_MOUSEACTIVATE:
        return MA_NOACTIVATE;
    case WM_ERASEBKGND:
        return 1;
    case WM_MOUSEMOVE:
        {
            TRACKMOUSEEVENT tme = { sizeof(tme), TME_LEAVE, window, 0 };
            TrackMouseEvent(&tme);
            const int row = GET_Y_LPARAM(lParam) / SuggestionItemHeightPx(window);
            const int clamped = (row >= 0 && row < static_cast<int>(app->m_suggestions.size())) ? row : -1;
            if (clamped != app->m_hoveredSuggestion) {
                app->m_hoveredSuggestion = clamped;
                InvalidateRect(window, nullptr, FALSE);
            }
            return 0;
        }
    case WM_MOUSELEAVE:
        if (app->m_hoveredSuggestion != -1) {
            app->m_hoveredSuggestion = -1;
            InvalidateRect(window, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN:
    case WM_LBUTTONDBLCLK:
        {
            const int row = GET_Y_LPARAM(lParam) / SuggestionItemHeightPx(window);
            if (row >= 0 && row < static_cast<int>(app->m_suggestions.size())) {
                app->SelectSuggestionIndex(row);
                if (message == WM_LBUTTONDBLCLK) {
                    app->ApplySuggestion();
                }
            }
            return 0;
        }
    case WM_MOUSEWHEEL:
        if (app->m_hSuggestionListScroll) {
            SendMessageW(app->m_hSuggestionListScroll, message, wParam, lParam);
            return 0;
        }
        break;
    case WM_PRINTCLIENT:
    case WM_PAINT:
        {
            PAINTSTRUCT ps = {};
            const bool isPrint = (message == WM_PRINTCLIENT);
            HDC hdc = isPrint ? reinterpret_cast<HDC>(wParam) : BeginPaint(window, &ps);
            RECT rc = {};
            GetClientRect(window, &rc);
            const RECT dirty = isPrint ? rc : ps.rcPaint;
            const int width = rc.right - rc.left;
            const int dirtyW = dirty.right - dirty.left;
            const int dirtyH = dirty.bottom - dirty.top;
            if (width <= 0 || dirtyW <= 0 || dirtyH <= 0) {
                if (!isPrint) EndPaint(window, &ps);
                return 0;
            }

            HDC memDC = CreateCompatibleDC(hdc);
            HBITMAP bmp = CreateCompatibleBitmap(hdc, dirtyW, dirtyH);
            HGDIOBJ oldBmp = SelectObject(memDC, bmp);

            RECT localDirty = { 0, 0, dirtyW, dirtyH };
            HBRUSH bgBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::CardBg));
            FillRect(memDC, &localDirty, bgBrush);
            DeleteObject(bgBrush);

            SetBkMode(memDC, TRANSPARENT);
            const int ox = -dirty.left;
            const int oy = -dirty.top;

            if (app->m_suggestions.empty()) {
                SelectObject(memDC, app->m_hFont);
                SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
                RECT emptyRc = { ox + 12, oy + 12, ox + width - 12, oy + 56 };
                DrawTextW(memDC, L"Нет подходящих подсказок", -1, &emptyRc,
                          DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);
            } else {
                const int itemH = SuggestionItemHeightPx(window);
                const int count = static_cast<int>(app->m_suggestions.size());
                const int firstRow = (std::max)(0, static_cast<int>(dirty.top) / itemH);
                const int lastRow = (std::min)(count - 1, static_cast<int>(dirty.bottom) / itemH);
                const bool patterns = (app->m_suggestionTarget == app->m_hPatternEdit);

                HPEN hairlinePen = CreatePen(PS_SOLID, 1, AppTheme::ToColorRef(AppTheme::RowHairline));

                for (int row = firstRow; row <= lastRow; ++row) {
                    const auto& s = app->m_suggestions[static_cast<size_t>(row)];
                    const int y = oy + row * itemH;
                    const bool isSelected = (row == app->m_selectedSuggestion);
                    const bool isHovered = (row == app->m_hoveredSuggestion);

                    // Measure badge before entering isolated GDI+ scope.
                    const std::wstring badge = patterns
                        ? (std::to_wstring(s.matchCount) + L" из " + std::to_wstring(s.totalCount))
                        : (s.replaceWholeField ? L"Шаблон" : s.replacement);

                    SelectObject(memDC, app->m_hSmallFont);
                    SIZE badgeSize = {};
                    GetTextExtentPoint32W(memDC, badge.c_str(), static_cast<int>(badge.size()), &badgeSize);
                    const int pillW = badgeSize.cx + 16;
                    const int pillH = 20;
                    const int pillX = ox + width - 12 - pillW;
                    const int pillY = y + 6;

                    {
                        Gdiplus::Graphics g(memDC);
                        g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
                        g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);

                        if (isSelected || isHovered) {
                            const wcw::Color rowBg = isSelected ? AppTheme::RowSelected : AppTheme::RowHover;
                            DrawRoundedPill(g, static_cast<float>(ox + 4), static_cast<float>(y + 2),
                                            static_cast<float>(width - 8), static_cast<float>(itemH - 4),
                                            6.0f, rowBg);
                        }

                        if (isSelected) {
                            DrawRoundedPill(g, static_cast<float>(ox + 8), static_cast<float>(y + 9),
                                            3.0f, static_cast<float>(itemH - 18), 1.5f, AppTheme::Accent);
                        }

                        DrawRoundedPill(g, static_cast<float>(pillX), static_cast<float>(pillY),
                                        static_cast<float>(pillW), static_cast<float>(pillH), 5.0f,
                                        s.replaceWholeField ? wcw::Color::FromRgb(0x23, 0x3D, 0x34) : AppTheme::BadgeBg);
                    }

                    // Draw subtle divider only between two plain (non-highlighted) rows.
                    const bool nextHighlighted = (row + 1 == app->m_selectedSuggestion) ||
                                                 (row + 1 == app->m_hoveredSuggestion);
                    if (row + 1 < count && !isSelected && !isHovered && !nextHighlighted) {
                        HGDIOBJ oldPen = SelectObject(memDC, hairlinePen);
                        MoveToEx(memDC, ox + 12, y + itemH - 1, nullptr);
                        LineTo(memDC, ox + width - 12, y + itemH - 1);
                        SelectObject(memDC, oldPen);
                    }

                    SetBkMode(memDC, TRANSPARENT);
                    SelectObject(memDC, app->m_hSmallFont);
                    SetTextColor(memDC, AppTheme::ToColorRef(s.replaceWholeField ? AppTheme::Success : AppTheme::BadgeText));
                    RECT badgeRc = { pillX, pillY, pillX + pillW, pillY + pillH };
                    DrawTextW(memDC, badge.c_str(), -1, &badgeRc, DT_SINGLELINE | DT_VCENTER | DT_CENTER | DT_NOPREFIX);

                    // Line 1: title
                    const int textLeft = ox + 18;
                    SelectObject(memDC, app->m_hBoldFont);
                    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
                    RECT titleRc = { textLeft, y + 4, (std::max)(textLeft + 24, pillX - 10), y + 24 };
                    DrawTextW(memDC, s.title.c_str(), -1, &titleRc,
                              DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);

                    // Line 2: live example or description snippet
                    SelectObject(memDC, app->m_hSmallFont);
                    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
                    const std::wstring subtitle = !s.exampleBefore.empty()
                        ? (s.exampleBefore + L"  →  " + s.exampleAfter)
                        : s.description;
                    RECT subRc = { textLeft, y + 24, ox + width - 14, y + itemH - 4 };
                    DrawTextW(memDC, subtitle.c_str(), -1, &subRc,
                              DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);
                }

                DeleteObject(hairlinePen);
            }

            BitBlt(hdc, dirty.left, dirty.top, dirtyW, dirtyH, memDC, 0, 0, SRCCOPY);
            SelectObject(memDC, oldBmp);
            DeleteObject(bmp);
            DeleteDC(memDC);
            if (!isPrint) EndPaint(window, &ps);
            return 0;
        }
    }

    return DefWindowProcW(window, message, wParam, lParam);
}

LRESULT CALLBACK Application::SuggestionDetailsProc(HWND window, UINT message, WPARAM wParam, LPARAM lParam,
    UINT_PTR, DWORD_PTR data) {
    auto* app = reinterpret_cast<Application*>(data);
    if (message == WM_MOUSEACTIVATE) return MA_NOACTIVATE;
    if (message == WM_LBUTTONDOWN || message == WM_LBUTTONDBLCLK) {
        return 0;
    }
    if (message == WM_MOUSEWHEEL && app && app->m_hSuggestionDetailsScroll) {
        SendMessageW(app->m_hSuggestionDetailsScroll, message, wParam, lParam);
        return 0;
    }
    return DefSubclassProc(window, message, wParam, lParam);
}

LRESULT CALLBACK Application::SuggestionScrollProc(HWND window, UINT message, WPARAM wParam, LPARAM lParam,
    UINT_PTR, DWORD_PTR data) {
    auto* app = reinterpret_cast<Application*>(data);
    if (message == WM_MOUSEACTIVATE) return MA_NOACTIVATE;
    if (message == WM_CTLCOLOREDIT || message == WM_CTLCOLORSTATIC || message == WM_COMMAND) {
        return SendMessageW(app->m_hSuggestionWindow, message, wParam, lParam);
    }
    if (message == WM_LBUTTONDOWN &&
        (window == app->m_hSuggestionListScroll || window == app->m_hSuggestionDetailsScroll)) {
        // WCW focuses its scrollbar when dragging. Keep completion in the edit
        // field and suppress dismissal during this brief focus transfer.
        const bool wasApplying = app->m_applyingSuggestion;
        app->m_applyingSuggestion = true;
        const auto result = DefSubclassProc(window, message, wParam, lParam);
        if (app->m_suggestionTarget) app->FocusTextBox(app->m_suggestionTarget);
        app->m_applyingSuggestion = wasApplying;
        return result;
    }
    const auto result = DefSubclassProc(window, message, wParam, lParam);
    if (message == WM_SIZE && window == app->m_hSuggestionDetailsScroll) app->LayoutSuggestionDetails();
    return result;
}
