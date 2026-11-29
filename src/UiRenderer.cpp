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
    Graphics graphics(hdc);
    graphics.SetSmoothingMode(SmoothingModeHighQuality);
    graphics.SetTextRenderingHint(TextRenderingHintClearTypeGridFit);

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

    if (!title.empty() || !badgeText.empty()) {
        FontFamily fontFamily(L"Segoe UI");
        if (!title.empty()) {
            Font font(&fontFamily, 11.5f, FontStyleBold, UnitPoint);
            SolidBrush textBrush(AppTheme::ToGdiPlus(AppTheme::TextPrimary));

            RectF titleRect(
                static_cast<REAL>(rect.left) + 16.0f,
                static_cast<REAL>(rect.top) + 8.0f,
                static_cast<REAL>(rect.right - rect.left - 32),
                24.0f
            );
            StringFormat stringFormat;
            stringFormat.SetAlignment(StringAlignmentNear);
            stringFormat.SetLineAlignment(StringAlignmentCenter);

            graphics.DrawString(title.c_str(), -1, &font, titleRect, &stringFormat, &textBrush);
        }

        if (!badgeText.empty()) {
            Font badgeFont(&fontFamily, 9.5f, FontStyleBold, UnitPoint);
            SolidBrush badgeBrush(Color(255, GetRValue(badgeColor), GetGValue(badgeColor), GetBValue(badgeColor)));

            RectF badgeRect(
                static_cast<REAL>(rect.left) + 16.0f,
                static_cast<REAL>(rect.top) + 8.0f,
                static_cast<REAL>(rect.right - rect.left - 32),
                24.0f
            );
            StringFormat rightFormat;
            rightFormat.SetAlignment(StringAlignmentFar);
            rightFormat.SetLineAlignment(StringAlignmentCenter);
            graphics.DrawString(badgeText.c_str(), -1, &badgeFont, badgeRect, &rightFormat, &badgeBrush);
        }
    }
}
