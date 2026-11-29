#include "UiRenderer.h"
#include "AppTheme.h"

#include <objidl.h>
#include <gdiplus.h>

using namespace Gdiplus;

void UiRenderer::DrawBackground(HDC hdc, const RECT& rect) {
    HBRUSH bgBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::WindowBg));
    FillRect(hdc, &rect, bgBrush);
    DeleteObject(bgBrush);
}

void UiRenderer::DrawCard(HDC hdc, const RECT& rect, const std::wstring& title,
                          const std::wstring& badgeText, COLORREF badgeColor) {
    {
        Graphics graphics(hdc);
        graphics.SetSmoothingMode(SmoothingModeHighQuality);

        const Color cardBg = AppTheme::ToGdiPlus(AppTheme::CardBg);
        const Color borderColor = AppTheme::ToGdiPlus(AppTheme::CardBorder);

        GraphicsPath path;
        const int radius = 10;
        path.AddArc(rect.left, rect.top, radius * 2, radius * 2, 180, 90);
        path.AddArc(rect.right - radius * 2, rect.top, radius * 2, radius * 2, 270, 90);
        path.AddArc(rect.right - radius * 2, rect.bottom - radius * 2, radius * 2, radius * 2, 0, 90);
        path.AddArc(rect.left, rect.bottom - radius * 2, radius * 2, radius * 2, 90, 90);
        path.CloseFigure();

        GraphicsPath shadowPath;
        const int shadowOffset = 2;
        shadowPath.AddArc(rect.left + shadowOffset, rect.top + shadowOffset, radius * 2, radius * 2, 180, 90);
        shadowPath.AddArc(rect.right - radius * 2 + shadowOffset, rect.top + shadowOffset, radius * 2, radius * 2, 270, 90);
        shadowPath.AddArc(rect.right - radius * 2 + shadowOffset, rect.bottom - radius * 2 + shadowOffset, radius * 2, radius * 2, 0, 90);
        shadowPath.AddArc(rect.left + shadowOffset, rect.bottom - radius * 2 + shadowOffset, radius * 2, radius * 2, 90, 90);
        shadowPath.CloseFigure();

        SolidBrush shadowBrush(Color(64, 0, 0, 0));
        graphics.FillPath(&shadowBrush, &shadowPath);

        SolidBrush cardBrush(cardBg);
        graphics.FillPath(&cardBrush, &path);

        Pen borderPen(borderColor, 1.0f);
        graphics.DrawPath(&borderPen, &path);
    }

    // Use GDI DrawTextW instead of Gdiplus::FontFamily to avoid a ~1s cold font
    // collection scan during the first WM_PAINT and match ClearType widget text.
    if (!title.empty() || !badgeText.empty()) {
        SetBkMode(hdc, TRANSPARENT);
        RECT headerRect = {
            rect.left + 16,
            rect.top + 8,
            rect.right - 16,
            rect.top + 32
        };

        if (!title.empty()) {
            HFONT titleFont = CreateFontW(-16, 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
            HGDIOBJ oldFont = SelectObject(hdc, titleFont);
            SetTextColor(hdc, AppTheme::ToColorRef(AppTheme::TextPrimary));
            DrawTextW(hdc, title.c_str(), -1, &headerRect, DT_SINGLELINE | DT_VCENTER | DT_LEFT | DT_NOPREFIX);
            SelectObject(hdc, oldFont);
            DeleteObject(titleFont);
        }

        if (!badgeText.empty()) {
            HFONT badgeFont = CreateFontW(-13, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
                DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
                DEFAULT_PITCH | FF_SWISS, L"Segoe UI");
            HGDIOBJ oldFont = SelectObject(hdc, badgeFont);
            SetTextColor(hdc, badgeColor);
            DrawTextW(hdc, badgeText.c_str(), -1, &headerRect, DT_SINGLELINE | DT_VCENTER | DT_RIGHT | DT_NOPREFIX);
            SelectObject(hdc, oldFont);
            DeleteObject(badgeFont);
        }
    }
}
