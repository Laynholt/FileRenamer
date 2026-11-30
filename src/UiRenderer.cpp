#include "UiRenderer.h"
#include "AppTheme.h"

#include <objidl.h>
#include <gdiplus.h>

#include <algorithm>

using namespace Gdiplus;

void UiRenderer::DrawBackground(HDC hdc, const RECT& rect) {
    HBRUSH bgBrush = CreateSolidBrush(AppTheme::ToColorRef(AppTheme::WindowBg));
    FillRect(hdc, &rect, bgBrush);
    DeleteObject(bgBrush);
}

namespace {
void AddRoundedRect(GraphicsPath& path, float x, float y, float w, float h, float r) {
    if (w <= 0.0f || h <= 0.0f) return;
    r = (std::min)(r, (std::min)(w, h) * 0.5f);
    if (r <= 0.0f) {
        path.AddRectangle(RectF(x, y, w, h));
        return;
    }
    const float d = r * 2.0f;
    path.AddArc(x, y, d, d, 180.0f, 90.0f);
    path.AddArc(x + w - d, y, d, d, 270.0f, 90.0f);
    path.AddArc(x + w - d, y + h - d, d, d, 0.0f, 90.0f);
    path.AddArc(x, y + h - d, d, d, 90.0f, 90.0f);
    path.CloseFigure();
}
} // namespace

void UiRenderer::DrawCard(HDC hdc, const RECT& rect, const std::wstring& title,
                          const std::wstring& badgeText, COLORREF badgeColor) {
    {
        Graphics graphics(hdc);
        graphics.SetSmoothingMode(SmoothingModeHighQuality);
        graphics.SetPixelOffsetMode(PixelOffsetModeHighQuality);

        const Color cardBg = AppTheme::ToGdiPlus(AppTheme::CardBg);
        const Color borderColor = AppTheme::ToGdiPlus(AppTheme::CardBorder);

        const float x = static_cast<float>(rect.left);
        const float y = static_cast<float>(rect.top);
        const float w = static_cast<float>(rect.right - rect.left);
        const float h = static_cast<float>(rect.bottom - rect.top);
        const float radius = 10.0f;

        GraphicsPath shadowPath;
        AddRoundedRect(shadowPath, x + 1.0f, y + 2.0f, w, h, radius);
        SolidBrush shadowBrush(Color(52, 0, 0, 0));
        graphics.FillPath(&shadowBrush, &shadowPath);

        // Inset by 0.5px so fill never bleeds past the centered 1px anti-aliased border.
        GraphicsPath cardPath;
        AddRoundedRect(cardPath, x + 0.5f, y + 0.5f, w - 1.0f, h - 1.0f, radius - 0.5f);

        SolidBrush cardBrush(cardBg);
        graphics.FillPath(&cardBrush, &cardPath);

        Pen borderPen(borderColor, 1.0f);
        borderPen.SetAlignment(PenAlignmentCenter);
        graphics.DrawPath(&borderPen, &cardPath);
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
