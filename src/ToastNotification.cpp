#include "ToastNotification.h"

#include "AppTheme.h"

#include <dwmapi.h>
#include <objidl.h>
#include <gdiplus.h>

#include <algorithm>
#include <cmath>

namespace {
constexpr wchar_t TOAST_CLASS[] = L"FileRenamerToast";

float EaseOutCubic(float t) {
    const float inv = 1.0f - std::clamp(t, 0.0f, 1.0f);
    return 1.0f - inv * inv * inv;
}
} // namespace

ToastNotification::~ToastNotification() {
    Destroy();
}

void ToastNotification::EnsureCreated(HWND owner, HINSTANCE hInstance) {
    m_owner = owner;
    if (m_hwnd && IsWindow(m_hwnd)) return;

    WNDCLASSW wc = {};
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.hCursor = LoadCursor(nullptr, IDC_HAND);
    wc.lpszClassName = TOAST_CLASS;
    if (!RegisterClassW(&wc) && GetLastError() != ERROR_CLASS_ALREADY_EXISTS) {
        return;
    }

    m_titleFont = CreateFontW(-14, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
    m_subFont = CreateFontW(-12, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_SWISS, L"Segoe UI");

    m_hwnd = CreateWindowExW(
        WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE | WS_EX_LAYERED,
        TOAST_CLASS,
        L"",
        WS_POPUP,
        0, 0, m_width, m_height,
        owner,
        nullptr,
        hInstance,
        this
    );
    if (m_hwnd) {
        const DWM_WINDOW_CORNER_PREFERENCE cornerPref = DWMWCP_ROUND;
        m_dwmRounded = SUCCEEDED(DwmSetWindowAttribute(
            m_hwnd, DWMWA_WINDOW_CORNER_PREFERENCE, &cornerPref, sizeof(cornerPref)));
        if (m_dwmRounded) {
            const COLORREF borderColor = RGB(0x3D, 0x42, 0x54);
            DwmSetWindowAttribute(m_hwnd, DWMWA_BORDER_COLOR, &borderColor, sizeof(borderColor));
        }
    }
}

void ToastNotification::ComputeSize() {
    if (!m_hwnd) return;
    HDC hdc = GetDC(m_hwnd);
    int textMaxW = 220;
    if (hdc) {
        HGDIOBJ old = SelectObject(hdc, m_titleFont);
        SIZE sz1 = {};
        if (!m_title.empty()) {
            GetTextExtentPoint32W(hdc, m_title.c_str(), static_cast<int>(m_title.size()), &sz1);
        }
        SelectObject(hdc, m_subFont);
        SIZE sz2 = {};
        if (!m_subtitle.empty()) {
            GetTextExtentPoint32W(hdc, m_subtitle.c_str(), static_cast<int>(m_subtitle.size()), &sz2);
        }
        SelectObject(hdc, old);
        ReleaseDC(m_hwnd, hdc);
        textMaxW = (std::max)(sz1.cx, sz2.cx);
    }

    int maxOwnerW = 460;
    if (m_owner && IsWindow(m_owner)) {
        RECT ownerRc = {};
        GetClientRect(m_owner, &ownerRc);
        maxOwnerW = (std::min)(460, (std::max)(260, static_cast<int>(ownerRc.right - ownerRc.left) - 48));
    }

    m_width = std::clamp(textMaxW + 76, 260, maxOwnerW);
    m_height = m_subtitle.empty() ? 48 : 62;

    if (!m_dwmRounded) {
        HRGN rgn = CreateRoundRectRgn(0, 0, m_width + 1, m_height + 1, 14, 14);
        if (rgn && !SetWindowRgn(m_hwnd, rgn, TRUE)) {
            DeleteObject(rgn);
        }
    }
}

void ToastNotification::Show(HWND owner, HINSTANCE hInstance, Kind kind,
                             const std::wstring& title, const std::wstring& subtitle,
                             UINT holdMs) {
    if (!owner || !IsWindow(owner)) return;
    EnsureCreated(owner, hInstance);
    if (!m_hwnd) return;

    m_kind = kind;
    m_title = title;
    m_subtitle = subtitle;
    m_holdMs = holdMs;
    m_holdProgress = 1.0f;

    ComputeSize();
    m_phase = Phase::FadeIn;
    m_phaseStartMs = GetTickCount64();

    UpdatePositionAndAlpha(12, 1);
    ShowWindow(m_hwnd, SW_SHOWNOACTIVATE);
    InvalidateRect(m_hwnd, nullptr, FALSE);
    SetTimer(m_hwnd, ANIM_TIMER_ID, ANIM_TICK_MS, nullptr);
}

void ToastNotification::Reposition() {
    if (!m_hwnd || m_phase == Phase::Hidden || !IsWindowVisible(m_hwnd)) return;
    const int offsetY = (m_phase == Phase::FadeIn) ? 4 : 0;
    const BYTE alpha = (m_phase == Phase::Hold) ? MAX_ALPHA : 220;
    UpdatePositionAndAlpha(offsetY, alpha);
}

void ToastNotification::Hide() {
    if (!m_hwnd) return;
    KillTimer(m_hwnd, ANIM_TIMER_ID);
    m_phase = Phase::Hidden;
    ShowWindow(m_hwnd, SW_HIDE);
}

void ToastNotification::Destroy() {
    if (m_hwnd && IsWindow(m_hwnd)) {
        KillTimer(m_hwnd, ANIM_TIMER_ID);
        DestroyWindow(m_hwnd);
    }
    m_hwnd = nullptr;
    m_owner = nullptr;
    m_phase = Phase::Hidden;
    if (m_titleFont) { DeleteObject(m_titleFont); m_titleFont = nullptr; }
    if (m_subFont) { DeleteObject(m_subFont); m_subFont = nullptr; }
}

void ToastNotification::UpdatePositionAndAlpha(int slideOffsetY, BYTE alpha) {
    if (!m_hwnd || !m_owner || !IsWindow(m_owner)) return;
    RECT client = {};
    GetClientRect(m_owner, &client);
    POINT bottomLeft = { 26, client.bottom - 26 - m_height + slideOffsetY };
    ClientToScreen(m_owner, &bottomLeft);

    SetLayeredWindowAttributes(m_hwnd, 0, alpha, LWA_ALPHA);
    SetWindowPos(m_hwnd, HWND_TOP, bottomLeft.x, bottomLeft.y, m_width, m_height,
                 SWP_NOACTIVATE | SWP_NOOWNERZORDER);
}

void ToastNotification::UpdateAnimation() {
    if (!m_hwnd || m_phase == Phase::Hidden) return;
    const ULONGLONG now = GetTickCount64();
    const ULONGLONG elapsed = now - m_phaseStartMs;

    if (m_phase == Phase::FadeIn) {
        const float t = (std::min)(1.0f, static_cast<float>(elapsed) / static_cast<float>(FADE_IN_MS));
        const float eased = EaseOutCubic(t);
        const int slide = static_cast<int>(std::lround((1.0f - eased) * 12.0f));
        const BYTE alpha = static_cast<BYTE>(std::lround(eased * static_cast<float>(MAX_ALPHA)));
        UpdatePositionAndAlpha(slide, (std::max)(static_cast<BYTE>(1), alpha));
        if (elapsed >= FADE_IN_MS) {
            m_phase = Phase::Hold;
            m_phaseStartMs = now;
            m_holdProgress = 1.0f;
            UpdatePositionAndAlpha(0, MAX_ALPHA);
            InvalidateRect(m_hwnd, nullptr, FALSE);
        }
    } else if (m_phase == Phase::Hold) {
        const float remaining = 1.0f - (std::min)(1.0f, static_cast<float>(elapsed) / static_cast<float>((std::max)(1U, m_holdMs)));
        m_holdProgress = remaining;
        InvalidateRect(m_hwnd, nullptr, FALSE);
        if (elapsed >= m_holdMs) {
            m_phase = Phase::FadeOut;
            m_phaseStartMs = now;
        }
    } else if (m_phase == Phase::FadeOut) {
        const float t = (std::min)(1.0f, static_cast<float>(elapsed) / static_cast<float>(FADE_OUT_MS));
        const float eased = EaseOutCubic(t);
        const int slide = static_cast<int>(std::lround(eased * 6.0f));
        const BYTE alpha = static_cast<BYTE>(std::lround((1.0f - eased) * static_cast<float>(MAX_ALPHA)));
        if (elapsed >= FADE_OUT_MS || alpha == 0) {
            Hide();
        } else {
            UpdatePositionAndAlpha(slide, alpha);
        }
    }
}

void ToastNotification::Paint(HDC hdc) {
    RECT rc = {};
    GetClientRect(m_hwnd, &rc);
    const int width = rc.right - rc.left;
    const int height = rc.bottom - rc.top;
    if (width <= 0 || height <= 0) return;

    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP bmp = CreateCompatibleBitmap(hdc, width, height);
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);

    const wcw::Color accentColor = (m_kind == Kind::Success) ? AppTheme::Success
                                 : (m_kind == Kind::Error)   ? AppTheme::Danger
                                                             : AppTheme::Accent;
    const wcw::Color toastBg = wcw::Color::FromRgb(0x26, 0x28, 0x32);
    const wcw::Color toastBorder = wcw::Color::FromRgb(0x3D, 0x42, 0x54);

    HBRUSH bgBrush = CreateSolidBrush(AppTheme::ToColorRef(toastBg));
    FillRect(memDC, &rc, bgBrush);
    DeleteObject(bgBrush);

    // Subtle countdown progress bar along the bottom edge.
    const int barW = static_cast<int>(std::lround(static_cast<float>(width) * std::clamp(m_holdProgress, 0.0f, 1.0f)));
    if (barW > 0) {
        RECT progRc = { 0, height - 3, barW, height };
        HBRUSH progBrush = CreateSolidBrush(AppTheme::ToColorRef(accentColor));
        FillRect(memDC, &progRc, progBrush);
        DeleteObject(progBrush);
    }

    // Isolated GDI+ scope for crisp circular status icon (+ fallback border on Win10).
    {
        Gdiplus::Graphics g(memDC);
        g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
        g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);

        if (!m_dwmRounded) {
            Gdiplus::GraphicsPath borderPath;
            const float r = 7.0f;
            const float d = r * 2.0f;
            borderPath.AddArc(0.5f, 0.5f, d, d, 180.0f, 90.0f);
            borderPath.AddArc(static_cast<float>(width) - d - 0.5f, 0.5f, d, d, 270.0f, 90.0f);
            borderPath.AddArc(static_cast<float>(width) - d - 0.5f, static_cast<float>(height) - d - 0.5f, d, d, 0.0f, 90.0f);
            borderPath.AddArc(0.5f, static_cast<float>(height) - d - 0.5f, d, d, 90.0f, 90.0f);
            borderPath.CloseFigure();
            Gdiplus::Pen borderPen(AppTheme::ToGdiPlus(toastBorder), 1.0f);
            g.DrawPath(&borderPen, &borderPath);
        }

        const float cx = 24.0f;
        const float cy = static_cast<float>(height - 2) * 0.5f;
        const float ir = 11.0f;
        Gdiplus::SolidBrush circleFill(AppTheme::ToGdiPlus(accentColor, 38));
        Gdiplus::Pen circlePen(AppTheme::ToGdiPlus(accentColor), 1.6f);
        g.FillEllipse(&circleFill, cx - ir, cy - ir, ir * 2.0f, ir * 2.0f);
        g.DrawEllipse(&circlePen, cx - ir, cy - ir, ir * 2.0f, ir * 2.0f);

        Gdiplus::Pen glyphPen(AppTheme::ToGdiPlus(accentColor), 2.0f);
        glyphPen.SetStartCap(Gdiplus::LineCapRound);
        glyphPen.SetEndCap(Gdiplus::LineCapRound);
        if (m_kind == Kind::Success) {
            g.DrawLine(&glyphPen, cx - 4.5f, cy + 0.5f, cx - 1.2f, cy + 4.0f);
            g.DrawLine(&glyphPen, cx - 1.2f, cy + 4.0f, cx + 5.0f, cy - 3.5f);
        } else if (m_kind == Kind::Error) {
            g.DrawLine(&glyphPen, cx, cy - 4.5f, cx, cy + 1.0f);
            Gdiplus::SolidBrush dot(AppTheme::ToGdiPlus(accentColor));
            g.FillEllipse(&dot, cx - 1.2f, cy + 3.2f, 2.4f, 2.4f);
        } else {
            Gdiplus::SolidBrush dot(AppTheme::ToGdiPlus(accentColor));
            g.FillEllipse(&dot, cx - 1.2f, cy - 5.2f, 2.4f, 2.4f);
            g.DrawLine(&glyphPen, cx, cy - 1.0f, cx, cy + 4.5f);
        }
    }

    SetBkMode(memDC, TRANSPARENT);
    const int textLeft = 46;
    const int textRight = width - 16;

    if (m_subtitle.empty()) {
        SelectObject(memDC, m_titleFont);
        SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
        RECT tr = { textLeft, 0, textRight, height - 3 };
        DrawTextW(memDC, m_title.c_str(), -1, &tr, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);
    } else {
        SelectObject(memDC, m_titleFont);
        SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
        RECT tr = { textLeft, 10, textRight, 31 };
        DrawTextW(memDC, m_title.c_str(), -1, &tr, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);

        SelectObject(memDC, m_subFont);
        SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
        RECT sr = { textLeft, 31, textRight, 52 };
        DrawTextW(memDC, m_subtitle.c_str(), -1, &sr, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_END_ELLIPSIS | DT_NOPREFIX);
    }

    BitBlt(hdc, 0, 0, width, height, memDC, 0, 0, SRCCOPY);
    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteDC(memDC);
}

LRESULT CALLBACK ToastNotification::WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* self = reinterpret_cast<ToastNotification*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        self = static_cast<ToastNotification*>(reinterpret_cast<CREATESTRUCTW*>(lParam)->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        if (self) self->m_hwnd = hwnd;
        return TRUE;
    }
    if (self) return self->HandleMessage(message, wParam, lParam);
    return DefWindowProcW(hwnd, message, wParam, lParam);
}

LRESULT ToastNotification::HandleMessage(UINT message, WPARAM wParam, LPARAM lParam) {
    switch (message) {
    case WM_MOUSEACTIVATE:
        return MA_NOACTIVATE;
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT: {
        PAINTSTRUCT ps = {};
        HDC hdc = BeginPaint(m_hwnd, &ps);
        Paint(hdc);
        EndPaint(m_hwnd, &ps);
        return 0;
    }
    case WM_PRINTCLIENT:
        Paint(reinterpret_cast<HDC>(wParam));
        return 0;
    case WM_TIMER:
        if (wParam == ANIM_TIMER_ID) {
            UpdateAnimation();
            return 0;
        }
        break;
    case WM_LBUTTONDOWN:
        if (m_phase != Phase::FadeOut && m_phase != Phase::Hidden) {
            m_phase = Phase::FadeOut;
            m_phaseStartMs = GetTickCount64();
        }
        return 0;
    }
    return DefWindowProcW(m_hwnd, message, wParam, lParam);
}
