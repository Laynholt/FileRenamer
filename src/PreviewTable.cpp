#include "PreviewTable.h"

#include "AppTheme.h"

#include <commctrl.h>
#include <objidl.h>
#include <gdiplus.h>
#include <windowsx.h>
#include <wcw/Controls.h>
#include <wcw/Geometry.h>

#include <algorithm>
#include <cmath>

namespace {
constexpr wchar_t CONTAINER_CLASS[] = L"FileRenamerPreviewTable";
constexpr wchar_t CONTENT_CLASS[] = L"FileRenamerPreviewContent";
constexpr int SCROLL_VIEW_ID = 2401;
constexpr UINT_PTR SCROLL_HOST_SUBCLASS_ID = 1;
constexpr int CMD_COPY_OLD = 2411;
constexpr int CMD_COPY_NEW = 2412;
constexpr int CMD_COPY_BOTH = 2413;
constexpr float ROW_HEIGHT_DIP = 30.0f;
constexpr float HEADER_HEIGHT_DIP = 28.0f;
constexpr int ARROW_COL_WIDTH = 34;
constexpr int CELL_PAD_X = 12;
constexpr int CONFLICT_TAG_WIDTH = 104;

void DrawFolderGlyph(Gdiplus::Graphics& g, float x, float y, float size) {
    Gdiplus::Pen pen(AppTheme::ToGdiPlus(AppTheme::FolderGold), 1.3f);
    Gdiplus::SolidBrush fill(AppTheme::ToGdiPlus(AppTheme::FolderGold, 45));
    const float w = size;
    const float h = size * 0.78f;
    const float tabW = w * 0.42f;
    const float tabH = h * 0.24f;
    Gdiplus::PointF pts[] = {
        { x, y + tabH },
        { x, y },
        { x + tabW, y },
        { x + tabW + tabH, y + tabH },
        { x + w, y + tabH },
        { x + w, y + h },
        { x, y + h }
    };
    g.FillPolygon(&fill, pts, 7);
    g.DrawPolygon(&pen, pts, 7);
}
} // namespace

PreviewTable::~PreviewTable() {
    Destroy();
}

bool PreviewTable::Create(HWND parent, int id, HINSTANCE hInstance, HFONT uiFont, HFONT monoFont) {
    m_hInstance = hInstance;
    m_uiFont = uiFont;
    m_monoFont = monoFont;

    WNDCLASSW containerClass = {};
    containerClass.style = CS_HREDRAW | CS_VREDRAW;
    containerClass.lpfnWndProc = ContainerProc;
    containerClass.hInstance = hInstance;
    containerClass.hCursor = LoadCursor(nullptr, IDC_ARROW);
    containerClass.lpszClassName = CONTAINER_CLASS;
    if (!RegisterClassW(&containerClass) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
        return false;
    }

    WNDCLASSW contentClass = {};
    contentClass.style = CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS;
    contentClass.lpfnWndProc = ContentProc;
    contentClass.hInstance = hInstance;
    contentClass.hCursor = LoadCursor(nullptr, IDC_ARROW);
    contentClass.lpszClassName = CONTENT_CLASS;
    if (!RegisterClassW(&contentClass) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
        return false;
    }

    m_hwnd = CreateWindowExW(
        0,
        CONTAINER_CLASS,
        L"",
        WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN,
        0, 0, 100, 100,
        parent,
        reinterpret_cast<HMENU>(static_cast<INT_PTR>(id)),
        hInstance,
        this
    );
    if (!m_hwnd) {
        return false;
    }

    wcw::ScrollViewOptions scrollOptions;
    scrollOptions.parent = m_hwnd;
    scrollOptions.id = SCROLL_VIEW_ID;
    scrollOptions.style = WS_VISIBLE;
    AppTheme::ConfigureScrollView(scrollOptions, AppTheme::RowEven);
    m_scrollView = wcw::CreateScrollView(scrollOptions);
    if (!m_scrollView) {
        Destroy();
        return false;
    }

    HWND contentHost = wcw::GetScrollContentWindow(m_scrollView);
    SetWindowSubclass(contentHost, ScrollHostSubclassProc, SCROLL_HOST_SUBCLASS_ID, reinterpret_cast<DWORD_PTR>(this));

    m_contentWindow = CreateWindowExW(
        0,
        CONTENT_CLASS,
        L"",
        WS_CHILD | WS_VISIBLE | WS_TABSTOP,
        0, 0, 100, 100,
        contentHost,
        nullptr,
        hInstance,
        this
    );
    if (!m_contentWindow) {
        Destroy();
        return false;
    }

    m_tooltip = CreateWindowExW(
        WS_EX_TOPMOST,
        TOOLTIPS_CLASSW,
        nullptr,
        WS_POPUP | TTS_NOPREFIX | TTS_ALWAYSTIP,
        CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT, CW_USEDEFAULT,
        m_contentWindow,
        nullptr,
        hInstance,
        nullptr
    );
    if (m_tooltip) {
        SendMessageW(m_tooltip, TTM_SETMAXTIPWIDTH, 0, 620);
        SendMessageW(m_tooltip, TTM_SETDELAYTIME, TTDT_INITIAL, 350);
        TOOLINFOW ti = {};
        ti.cbSize = sizeof(ti);
        ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
        ti.hwnd = m_contentWindow;
        ti.uId = reinterpret_cast<UINT_PTR>(m_contentWindow);
        ti.lpszText = const_cast<wchar_t*>(L"");
        SendMessageW(m_tooltip, TTM_ADDTOOLW, 0, reinterpret_cast<LPARAM>(&ti));
    }

    return true;
}

void PreviewTable::Destroy() {
    if (m_scrollView && IsWindow(m_scrollView)) {
        if (HWND contentHost = wcw::GetScrollContentWindow(m_scrollView)) {
            RemoveWindowSubclass(contentHost, ScrollHostSubclassProc, SCROLL_HOST_SUBCLASS_ID);
        }
    }
    if (m_tooltip && IsWindow(m_tooltip)) {
        DestroyWindow(m_tooltip);
    }
    m_tooltip = nullptr;
    if (m_hwnd && IsWindow(m_hwnd)) {
        DestroyWindow(m_hwnd);
    }
    m_hwnd = nullptr;
    m_scrollView = nullptr;
    m_contentWindow = nullptr;
}

void PreviewTable::SetBounds(int x, int y, int width, int height) {
    if (!m_hwnd) return;
    MoveWindow(m_hwnd, x, y, (std::max)(1, width), (std::max)(1, height), TRUE);
    LayoutChildren();
}

void PreviewTable::SetData(std::vector<RenamerCore::RenameOperation> operations,
                           std::wstring emptyMessage,
                           std::size_t hiddenCount) {
    m_operations = std::move(operations);
    m_emptyMessage = std::move(emptyMessage);
    m_hiddenCount = hiddenCount;
    m_hoveredRow = -1;
    m_tooltipRow = -2;
    if (m_selectedRow >= static_cast<int>(m_operations.size())) {
        m_selectedRow = -1;
    }
    MeasureColumns();
    UpdateScrollExtent();
    if (m_scrollView) {
        wcw::SetScrollOffset(m_scrollView, { 0.0f, 0.0f });
    }
    m_lastHeaderScrollX = 0;
    if (m_contentWindow) {
        InvalidateRect(m_contentWindow, nullptr, FALSE);
    }
    if (m_hwnd) {
        InvalidateRect(m_hwnd, nullptr, FALSE);
    }
}

int PreviewTable::GetRowCount() const {
    if (m_operations.empty()) return 0;
    return static_cast<int>(m_operations.size()) + (m_hiddenCount > 0 ? 1 : 0);
}

int PreviewTable::RowHeightPx() const {
    const unsigned dpi = m_hwnd ? GetDpiForWindow(m_hwnd) : USER_DEFAULT_SCREEN_DPI;
    return (std::max)(24, wcw::DipToPx(ROW_HEIGHT_DIP, dpi));
}

int PreviewTable::HeaderHeightPx() const {
    const unsigned dpi = m_hwnd ? GetDpiForWindow(m_hwnd) : USER_DEFAULT_SCREEN_DPI;
    return (std::max)(24, wcw::DipToPx(HEADER_HEIGHT_DIP, dpi));
}

int PreviewTable::HorizontalScrollPx() const {
    if (!m_scrollView) return 0;
    const auto offset = wcw::GetScrollOffset(m_scrollView);
    if (!offset) return 0;
    const unsigned dpi = GetDpiForWindow(m_scrollView);
    return static_cast<int>(std::lround(wcw::DipToPx(offset->x, dpi)));
}

void PreviewTable::MeasureColumns() {
    m_measuredLeftWidthPx = 0;
    m_measuredRightWidthPx = 0;
    if (m_operations.empty() || !m_contentWindow) return;

    HDC hdc = GetDC(m_contentWindow);
    if (!hdc) return;
    HFONT mono = m_monoFont ? m_monoFont : static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT));
    HGDIOBJ oldFont = SelectObject(hdc, mono);

    for (const auto& op : m_operations) {
        const std::wstring suffix = op.isDirectory ? L"\\" : L"";
        const std::wstring oldDisplay = op.oldName + suffix;
        const std::wstring newDisplay = op.newName + suffix;

        SIZE oldSz = {};
        GetTextExtentPoint32W(hdc, oldDisplay.c_str(), static_cast<int>(oldDisplay.size()), &oldSz);
        const int leftNeed = CELL_PAD_X + (op.isDirectory ? 20 : 0) + oldSz.cx + 12;
        if (leftNeed > m_measuredLeftWidthPx) m_measuredLeftWidthPx = leftNeed;

        SIZE newSz = {};
        GetTextExtentPoint32W(hdc, newDisplay.c_str(), static_cast<int>(newDisplay.size()), &newSz);
        const bool isConflict = op.status == RenamerCore::OperationStatus::DuplicateTarget ||
                                op.status == RenamerCore::OperationStatus::ExistingConflict;
        const int rightNeed = newSz.cx + (isConflict ? CONFLICT_TAG_WIDTH : 0) + CELL_PAD_X + 12;
        if (rightNeed > m_measuredRightWidthPx) m_measuredRightWidthPx = rightNeed;
    }

    SelectObject(hdc, oldFont);
    ReleaseDC(m_contentWindow, hdc);
}

void PreviewTable::ComputeLayoutColumns(int viewportWidth, int& leftColW, int& rightColW, int& totalW) const {
    const int avail = (std::max)(200, viewportWidth);
    const int half = (std::max)(120, (avail - ARROW_COL_WIDTH) / 2);

    if (m_operations.empty()) {
        leftColW = half;
        rightColW = avail - ARROW_COL_WIDTH - leftColW;
        totalW = avail;
        return;
    }

    const int leftReq = m_measuredLeftWidthPx;
    const int rightReq = m_measuredRightWidthPx;

    if (leftReq <= half && rightReq <= half) {
        leftColW = half;
        rightColW = avail - ARROW_COL_WIDTH - leftColW;
        totalW = avail;
        return;
    }

    if (leftReq + ARROW_COL_WIDTH + rightReq <= avail) {
        // Both fit inside viewport without horizontal scrolling: borrow spare space cleanly.
        const int minRight = (std::max)(160, rightReq);
        const int minLeft = (std::max)(160, leftReq);
        if (leftReq > half) {
            leftColW = (std::min)(leftReq, avail - ARROW_COL_WIDTH - minRight);
            rightColW = avail - ARROW_COL_WIDTH - leftColW;
        } else {
            rightColW = (std::min)(rightReq, avail - ARROW_COL_WIDTH - minLeft);
            leftColW = avail - ARROW_COL_WIDTH - rightColW;
        }
        totalW = avail;
        return;
    }

    leftColW = (std::max)(half, leftReq);
    rightColW = (std::max)(half, rightReq);
    totalW = leftColW + ARROW_COL_WIDTH + rightColW;
}

void PreviewTable::LayoutChildren() {
    if (!m_hwnd || !m_scrollView) return;
    RECT rc = {};
    GetClientRect(m_hwnd, &rc);
    const int headerH = HeaderHeightPx();
    const int innerW = (std::max)(1, static_cast<int>(rc.right - rc.left) - 2);
    const int innerH = (std::max)(1, static_cast<int>(rc.bottom - rc.top) - headerH - 2);
    MoveWindow(m_scrollView, 1, headerH + 1, innerW, innerH, TRUE);
    UpdateScrollExtent();
}

void PreviewTable::UpdateScrollExtent() {
    if (!m_scrollView || !m_contentWindow) return;
    const unsigned dpi = GetDpiForWindow(m_scrollView);
    const int rows = GetRowCount();
    const int contentHeight = rows * RowHeightPx();

    RECT scrollRc = {};
    GetClientRect(m_scrollView, &scrollRc);
    const int barPx = wcw::DipToPx(12.0f, dpi);
    const bool needsVScroll = contentHeight > scrollRc.bottom;
    const int viewportW = (std::max)(1, static_cast<int>(scrollRc.right) - (needsVScroll ? barPx : 0));

    int totalW = viewportW;
    ComputeLayoutColumns(viewportW, m_layoutLeftColW, m_layoutRightColW, totalW);

    const float extentWDip = (totalW > viewportW) ? wcw::PxToDip(totalW, dpi) : 0.0f;
    wcw::SetScrollContentExtent(m_scrollView, { extentWDip, wcw::PxToDip(contentHeight, dpi) });

    HWND contentHost = wcw::GetScrollContentWindow(m_scrollView);
    RECT hostRc = {};
    GetClientRect(contentHost, &hostRc);
    const int finalW = (std::max)(static_cast<int>(hostRc.right - hostRc.left), totalW);
    const int finalH = (std::max)(static_cast<int>(hostRc.bottom - hostRc.top), contentHeight);
    MoveWindow(m_contentWindow, 0, 0, (std::max)(1, finalW), (std::max)(1, finalH), TRUE);
}

std::wstring PreviewTable::BuildSummaryText() const {
    if (m_operations.empty()) {
        return L"";
    }
    std::wstring out;
    for (std::size_t i = 0; i < m_operations.size(); ++i) {
        const auto& op = m_operations[i];
        out += op.newName;
        if (op.isDirectory) out += L"\\";
        if (i + 1 < m_operations.size()) out += L"\r\n";
    }
    if (m_hiddenCount > 0) {
        out += L"\r\n... и еще " + std::to_wstring(m_hiddenCount) + L" элементов";
    }
    return out;
}

LRESULT CALLBACK PreviewTable::ScrollHostSubclassProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam,
                                                      UINT_PTR, DWORD_PTR dwRefData) {
    const LRESULT res = DefSubclassProc(hwnd, message, wParam, lParam);
    if (message == WM_WINDOWPOSCHANGED) {
        auto* self = reinterpret_cast<PreviewTable*>(dwRefData);
        if (self && self->m_hwnd) {
            const int scrollX = self->HorizontalScrollPx();
            if (scrollX != self->m_lastHeaderScrollX) {
                self->m_lastHeaderScrollX = scrollX;
                RECT headerRc = { 0, 0, 0, self->HeaderHeightPx() + 2 };
                RECT rc = {};
                GetClientRect(self->m_hwnd, &rc);
                headerRc.right = rc.right;
                InvalidateRect(self->m_hwnd, &headerRc, FALSE);
            }
        }
    }
    return res;
}

LRESULT CALLBACK PreviewTable::ContainerProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* self = reinterpret_cast<PreviewTable*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        self = static_cast<PreviewTable*>(reinterpret_cast<CREATESTRUCTW*>(lParam)->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        if (self) self->m_hwnd = hwnd;
        return TRUE;
    }
    if (self) return self->HandleContainerMessage(message, wParam, lParam);
    return DefWindowProcW(hwnd, message, wParam, lParam);
}

LRESULT PreviewTable::HandleContainerMessage(UINT message, WPARAM wParam, LPARAM lParam) {
    switch (message) {
    case WM_SIZE:
        LayoutChildren();
        return 0;
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps = {};
        HDC hdc = BeginPaint(m_hwnd, &ps);
        PaintContainer(hdc);
        EndPaint(m_hwnd, &ps);
        return 0;
    }
    case WM_PRINTCLIENT:
        PaintContainer(reinterpret_cast<HDC>(wParam));
        return 0;
    case WM_GETTEXTLENGTH:
        return static_cast<LRESULT>(BuildSummaryText().size());
    case WM_GETTEXT: {
        const int maxChars = static_cast<int>(wParam);
        auto* buffer = reinterpret_cast<wchar_t*>(lParam);
        if (!buffer || maxChars <= 0) return 0;
        const std::wstring text = BuildSummaryText();
        const int copyCount = (std::min)(maxChars - 1, static_cast<int>(text.size()));
        if (copyCount > 0) {
            wmemcpy(buffer, text.data(), static_cast<std::size_t>(copyCount));
        }
        buffer[copyCount] = L'\0';
        return copyCount;
    }
    }
    return DefWindowProcW(m_hwnd, message, wParam, lParam);
}

void PreviewTable::PaintContainer(HDC hdc) {
    RECT rc = {};
    GetClientRect(m_hwnd, &rc);
    const int width = rc.right - rc.left;
    const int height = rc.bottom - rc.top;
    if (width <= 0 || height <= 0) return;

    const int headerH = HeaderHeightPx();

    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP bmp = CreateCompatibleBitmap(hdc, width, height);
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);

    HBRUSH bodyBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::RowEven));
    FillRect(memDC, &rc, bodyBrush);
    DeleteObject(bodyBrush);

    RECT headerRc = { 1, 1, width - 1, headerH + 1 };
    HBRUSH headerBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::TableHeaderBg));
    FillRect(memDC, &headerRc, headerBrush);
    DeleteObject(headerBrush);

    HPEN borderPen = CreatePen(PS_SOLID, 1, AppTheme::ToColorRef(AppTheme::InputBorder));
    HGDIOBJ oldPen = SelectObject(memDC, borderPen);
    HGDIOBJ oldBrush = SelectObject(memDC, GetStockObject(NULL_BRUSH));
    Rectangle(memDC, 0, 0, width, height);
    MoveToEx(memDC, 1, headerH, nullptr);
    LineTo(memDC, width - 1, headerH);
    SelectObject(memDC, oldBrush);
    SelectObject(memDC, oldPen);
    DeleteObject(borderPen);

    // Header labels track horizontal scroll so column headings stay aligned with rows.
    const int scrollX = HorizontalScrollPx();
    const int rightColStart = m_layoutLeftColW + ARROW_COL_WIDTH;

    HRGN clipRgn = CreateRectRgn(2, 1, width - 2, headerH);
    SelectClipRgn(memDC, clipRgn);

    HGDIOBJ oldFont = SelectObject(memDC, m_uiFont ? m_uiFont : static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT)));
    SetBkMode(memDC, TRANSPARENT);
    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));

    RECT leftLabelRc = { 1 + CELL_PAD_X - scrollX, 1, 1 + m_layoutLeftColW - scrollX, headerH };
    RECT rightLabelRc = { 1 + rightColStart - scrollX, 1, 1 + rightColStart + m_layoutRightColW - scrollX, headerH };
    DrawTextW(memDC, L"Было", -1, &leftLabelRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);
    DrawTextW(memDC, L"После замены", -1, &rightLabelRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

    SelectObject(memDC, oldFont);
    SelectClipRgn(memDC, nullptr);
    DeleteObject(clipRgn);

    BitBlt(hdc, 0, 0, width, height, memDC, 0, 0, SRCCOPY);
    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteDC(memDC);
}

LRESULT CALLBACK PreviewTable::ContentProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* self = reinterpret_cast<PreviewTable*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        self = static_cast<PreviewTable*>(reinterpret_cast<CREATESTRUCTW*>(lParam)->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        if (self) self->m_contentWindow = hwnd;
        return TRUE;
    }
    if (self) return self->HandleContentMessage(message, wParam, lParam);
    return DefWindowProcW(hwnd, message, wParam, lParam);
}

LRESULT PreviewTable::HandleContentMessage(UINT message, WPARAM wParam, LPARAM lParam) {
    switch (message) {
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps = {};
        HDC hdc = BeginPaint(m_contentWindow, &ps);
        PaintContent(hdc, ps.rcPaint);
        EndPaint(m_contentWindow, &ps);
        return 0;
    }
    case WM_PRINTCLIENT: {
        RECT rc = {};
        GetClientRect(m_contentWindow, &rc);
        PaintContent(reinterpret_cast<HDC>(wParam), rc);
        return 0;
    }
    case WM_MOUSEMOVE: {
        if (!m_trackingMouse) {
            TRACKMOUSEEVENT tme = { sizeof(tme), TME_LEAVE, m_contentWindow, 0 };
            TrackMouseEvent(&tme);
            m_trackingMouse = true;
        }
        UpdateHoverRow(GET_Y_LPARAM(lParam));
        return 0;
    }
    case WM_MOUSELEAVE:
        m_trackingMouse = false;
        if (m_hoveredRow != -1) {
            m_hoveredRow = -1;
            UpdateTooltipForRow(-1);
            InvalidateRect(m_contentWindow, nullptr, FALSE);
        }
        return 0;
    case WM_LBUTTONDOWN: {
        const int row = GET_Y_LPARAM(lParam) / RowHeightPx();
        if (row >= 0 && row < static_cast<int>(m_operations.size())) {
            m_selectedRow = row;
            SetFocus(m_contentWindow);
            InvalidateRect(m_contentWindow, nullptr, FALSE);
        }
        return 0;
    }
    case WM_RBUTTONDOWN: {
        const int row = GET_Y_LPARAM(lParam) / RowHeightPx();
        if (row >= 0 && row < static_cast<int>(m_operations.size())) {
            m_selectedRow = row;
            InvalidateRect(m_contentWindow, nullptr, FALSE);
        }
        return 0;
    }
    case WM_CONTEXTMENU: {
        POINT pt = { GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam) };
        if (pt.x == -1 && pt.y == -1) {
            RECT rc = {};
            GetWindowRect(m_contentWindow, &rc);
            pt = { rc.left + 20, rc.top + 20 };
        }
        ShowRowContextMenu(pt);
        return 0;
    }
    case WM_COMMAND:
        if (LOWORD(wParam) == CMD_COPY_OLD) { CopySelected(CopyMode::OldName); return 0; }
        if (LOWORD(wParam) == CMD_COPY_NEW) { CopySelected(CopyMode::NewName); return 0; }
        if (LOWORD(wParam) == CMD_COPY_BOTH) { CopySelected(CopyMode::Both); return 0; }
        break;
    case WM_KEYDOWN:
        if (wParam == 'C' && (GetKeyState(VK_CONTROL) & 0x8000)) {
            CopySelected(CopyMode::NewName);
            return 0;
        }
        if (m_scrollView && (wParam == VK_LEFT || wParam == VK_RIGHT || wParam == VK_UP || wParam == VK_DOWN ||
                             wParam == VK_PRIOR || wParam == VK_NEXT || wParam == VK_HOME || wParam == VK_END)) {
            SendMessageW(m_scrollView, message, wParam, lParam);
            return 0;
        }
        break;
    case WM_MOUSEWHEEL:
    case WM_MOUSEHWHEEL:
        if (m_scrollView) {
            SendMessageW(m_scrollView, message, wParam, lParam);
            return 0;
        }
        break;
    }
    return DefWindowProcW(m_contentWindow, message, wParam, lParam);
}

void PreviewTable::PaintContent(HDC hdc, const RECT& dirtyRect) {
    RECT rc = {};
    GetClientRect(m_contentWindow, &rc);
    const int width = rc.right - rc.left;
    const int dirtyW = dirtyRect.right - dirtyRect.left;
    const int dirtyH = dirtyRect.bottom - dirtyRect.top;
    if (width <= 0 || dirtyW <= 0 || dirtyH <= 0) return;

    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP bmp = CreateCompatibleBitmap(hdc, dirtyW, dirtyH);
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);

    RECT localDirty = { 0, 0, dirtyW, dirtyH };
    HBRUSH baseBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::RowEven));
    FillRect(memDC, &localDirty, baseBrush);
    DeleteObject(baseBrush);

    const int ox = -dirtyRect.left;
    const int oy = -dirtyRect.top;

    if (m_operations.empty()) {
        RECT viewportRc = {};
        GetClientRect(GetParent(m_contentWindow), &viewportRc);
        OffsetRect(&viewportRc, ox, oy);
        HGDIOBJ oldFont = SelectObject(memDC, m_uiFont ? m_uiFont : static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT)));
        SetBkMode(memDC, TRANSPARENT);
        SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
        const std::wstring msg = m_emptyMessage.empty() ? L"Нет элементов для отображения." : m_emptyMessage;
        DrawTextW(memDC, msg.c_str(), -1, &viewportRc, DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        SelectObject(memDC, oldFont);

        BitBlt(hdc, dirtyRect.left, dirtyRect.top, dirtyW, dirtyH, memDC, 0, 0, SRCCOPY);
        SelectObject(memDC, oldBmp);
        DeleteObject(bmp);
        DeleteDC(memDC);
        return;
    }

    const int rowH = RowHeightPx();
    const int totalRows = GetRowCount();
    const int firstRow = (std::max)(0, static_cast<int>(dirtyRect.top) / rowH);
    const int lastRow = (std::min)(totalRows - 1, static_cast<int>(dirtyRect.bottom) / rowH);

    const int leftColEnd = m_layoutLeftColW;
    const int rightColStart = leftColEnd + ARROW_COL_WIDTH;

    HPEN hairlinePen = CreatePen(PS_SOLID, 1, AppTheme::ToColorRef(AppTheme::RowHairline));
    HFONT mono = m_monoFont ? m_monoFont : static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT));
    HFONT ui = m_uiFont ? m_uiFont : mono;

    for (int row = firstRow; row <= lastRow; ++row) {
        const int y = oy + row * rowH;
        RECT rowRc = { ox, y, ox + width, y + rowH };

        if (row >= static_cast<int>(m_operations.size())) {
            HBRUSH footerBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::TableHeaderBg));
            FillRect(memDC, &rowRc, footerBrush);
            DeleteObject(footerBrush);
            SetBkMode(memDC, TRANSPARENT);
            SelectObject(memDC, ui);
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            const std::wstring moreText = L"… и ещё " + std::to_wstring(m_hiddenCount) + L" элементов (лимит предпросмотра)";
            RECT textRc = { ox + CELL_PAD_X, y, ox + width - CELL_PAD_X, y + rowH };
            DrawTextW(memDC, moreText.c_str(), -1, &textRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);
            continue;
        }

        const auto& op = m_operations[static_cast<std::size_t>(row)];
        const bool isConflict = op.status == RenamerCore::OperationStatus::DuplicateTarget ||
                                op.status == RenamerCore::OperationStatus::ExistingConflict;
        const bool isChanged = op.status == RenamerCore::OperationStatus::WillRename;

        wcw::Color bg = (row % 2 == 0) ? AppTheme::RowEven : AppTheme::RowOdd;
        if (isConflict) bg = AppTheme::ConflictBg;
        if (row == m_hoveredRow && !isConflict) bg = AppTheme::RowHover;
        if (row == m_selectedRow) bg = AppTheme::RowSelected;

        HBRUSH rowBrush = CreateSolidBrush(AppTheme::ToColorRef(bg));
        FillRect(memDC, &rowRc, rowBrush);
        DeleteObject(rowBrush);

        if (row == m_selectedRow || isConflict) {
            RECT barRc = { ox + 2, y + 3, ox + 5, y + rowH - 4 };
            HBRUSH barBrush = CreateSolidBrush(AppTheme::ToColorRef(isConflict ? AppTheme::Danger : AppTheme::Accent));
            FillRect(memDC, &barRc, barBrush);
            DeleteObject(barBrush);
        }

        HGDIOBJ oldPen = SelectObject(memDC, hairlinePen);
        MoveToEx(memDC, ox, y + rowH - 1, nullptr);
        LineTo(memDC, ox + width, y + rowH - 1);
        SelectObject(memDC, oldPen);

        const std::wstring dirSuffix = op.isDirectory ? L"\\" : L"";
        int leftTextX = ox + CELL_PAD_X;
        if (op.isDirectory) {
            const float iconSize = 13.0f;
            {
                Gdiplus::Graphics g(memDC);
                g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
                g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);
                DrawFolderGlyph(g, static_cast<float>(leftTextX),
                                static_cast<float>(y) + (rowH - iconSize * 0.78f) * 0.5f, iconSize);
            }
            leftTextX += 20;
        }

        SetBkMode(memDC, TRANSPARENT);
        SelectObject(memDC, mono);

        // Left column: full original name (scrollable horizontally if long).
        SetTextColor(memDC, AppTheme::ToColorRef(isChanged || isConflict ? AppTheme::TextPrimary : AppTheme::TextMuted));
        RECT leftRc = { leftTextX, y, ox + leftColEnd - 4, y + rowH };
        const std::wstring oldDisplay = op.oldName + dirSuffix;
        DrawTextW(memDC, oldDisplay.c_str(), -1, &leftRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);

        // Center arrow
        SelectObject(memDC, ui);
        const wcw::Color arrowColor = isConflict ? AppTheme::Danger
                                    : (isChanged ? AppTheme::Accent : AppTheme::TextMuted);
        SetTextColor(memDC, AppTheme::ToColorRef(arrowColor));
        RECT arrowRc = { ox + leftColEnd, y, ox + rightColStart, y + rowH };
        DrawTextW(memDC, L"→", -1, &arrowRc, DT_SINGLELINE | DT_VCENTER | DT_CENTER | DT_NOPREFIX);

        // Right column: full new name (+ conflict tag if needed).
        int rightLimit = ox + width - CELL_PAD_X;
        if (isConflict) {
            const wchar_t* tag = (op.status == RenamerCore::OperationStatus::DuplicateTarget)
                ? L"! Дубликат" : L"! Существует";
            RECT tagRc = { rightLimit - 96, y + 4, rightLimit, y + rowH - 4 };
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::Danger));
            DrawTextW(memDC, tag, -1, &tagRc, DT_SINGLELINE | DT_VCENTER | DT_RIGHT | DT_NOPREFIX);
            rightLimit -= CONFLICT_TAG_WIDTH;
        }

        SelectObject(memDC, mono);
        const wcw::Color newColor = isConflict ? AppTheme::Danger
                                  : (isChanged ? AppTheme::Success : AppTheme::TextMuted);
        SetTextColor(memDC, AppTheme::ToColorRef(newColor));
        RECT rightRc = { ox + rightColStart, y, (std::max)(ox + rightColStart + 20, rightLimit), y + rowH };
        const std::wstring newDisplay = op.newName + dirSuffix;
        DrawTextW(memDC, newDisplay.c_str(), -1, &rightRc, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);
    }

    DeleteObject(hairlinePen);

    BitBlt(hdc, dirtyRect.left, dirtyRect.top, dirtyW, dirtyH, memDC, 0, 0, SRCCOPY);
    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteDC(memDC);
}

void PreviewTable::UpdateHoverRow(int y) {
    const int row = (y >= 0 && !m_operations.empty()) ? (y / RowHeightPx()) : -1;
    const int clamped = (row >= 0 && row < static_cast<int>(m_operations.size())) ? row : -1;
    if (clamped != m_hoveredRow) {
        m_hoveredRow = clamped;
        UpdateTooltipForRow(clamped);
        InvalidateRect(m_contentWindow, nullptr, FALSE);
    }
}

void PreviewTable::UpdateTooltipForRow(int row) {
    if (!m_tooltip || row == m_tooltipRow) return;
    m_tooltipRow = row;
    if (row < 0 || row >= static_cast<int>(m_operations.size())) {
        m_tooltipText.clear();
    } else {
        const auto& op = m_operations[static_cast<std::size_t>(row)];
        const std::wstring suffix = op.isDirectory ? L"\\" : L"";
        m_tooltipText = op.oldName + suffix + L"  →  " + op.newName + suffix;
        if (op.status == RenamerCore::OperationStatus::DuplicateTarget) {
            m_tooltipText += L"\r\nКонфликт: несколько элементов получат одинаковое имя.";
        } else if (op.status == RenamerCore::OperationStatus::ExistingConflict) {
            m_tooltipText += L"\r\nКонфликт: элемент с таким именем уже существует в папке.";
        }
    }

    TOOLINFOW ti = {};
    ti.cbSize = sizeof(ti);
    ti.uFlags = TTF_IDISHWND | TTF_SUBCLASS;
    ti.hwnd = m_contentWindow;
    ti.uId = reinterpret_cast<UINT_PTR>(m_contentWindow);
    ti.lpszText = const_cast<wchar_t*>(m_tooltipText.c_str());
    SendMessageW(m_tooltip, TTM_UPDATETIPTEXTW, 0, reinterpret_cast<LPARAM>(&ti));
}

void PreviewTable::ShowRowContextMenu(POINT screenPoint) {
    if (m_selectedRow < 0 || m_selectedRow >= static_cast<int>(m_operations.size())) return;
    wcw::ContextMenuOptions menu;
    menu.items = {
        { CMD_COPY_OLD,  L"Копировать старое имя", L"" },
        { CMD_COPY_NEW,  L"Копировать новое имя",  L"Ctrl+C" },
        { CMD_COPY_BOTH, L"Копировать «Было → Стало»", L"" },
    };
    wcw::ShowContextMenu(m_contentWindow, screenPoint, menu);
}

void PreviewTable::CopySelected(CopyMode mode) const {
    if (m_selectedRow < 0 || m_selectedRow >= static_cast<int>(m_operations.size())) return;
    const auto& op = m_operations[static_cast<std::size_t>(m_selectedRow)];
    switch (mode) {
    case CopyMode::OldName:
        CopyTextToClipboard(op.oldName);
        break;
    case CopyMode::NewName:
        CopyTextToClipboard(op.newName);
        break;
    case CopyMode::Both:
        CopyTextToClipboard(op.oldName + L" → " + op.newName);
        break;
    }
}

void PreviewTable::CopyTextToClipboard(const std::wstring& text) const {
    if (text.empty()) return;
    if (!OpenClipboard(m_contentWindow ? m_contentWindow : m_hwnd)) return;
    EmptyClipboard();
    const std::size_t bytes = (text.size() + 1) * sizeof(wchar_t);
    HGLOBAL mem = GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (mem) {
        void* data = GlobalLock(mem);
        if (data) {
            wcscpy_s(static_cast<wchar_t*>(data), text.size() + 1, text.c_str());
            GlobalUnlock(mem);
            if (!SetClipboardData(CF_UNICODETEXT, mem)) {
                GlobalFree(mem);
            }
        } else {
            GlobalFree(mem);
        }
    }
    CloseClipboard();
}
