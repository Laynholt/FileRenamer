#pragma once

#include <wcw/Controls.h>
#include <wcw/Style.h>
#include <wcw/Theme.h>

#include <windows.h>
#include <objidl.h>
#include <gdiplus.h>

namespace AppTheme {

inline constexpr wcw::Color WindowBg      = wcw::Color::FromRgb(0x16, 0x16, 0x19);
inline constexpr wcw::Color CardBg        = wcw::Color::FromRgb(0x22, 0x22, 0x26);
inline constexpr wcw::Color CardBorder    = wcw::Color::FromRgb(0x34, 0x34, 0x3B);
inline constexpr wcw::Color InputBg       = wcw::Color::FromRgb(0x1A, 0x1A, 0x1E);
inline constexpr wcw::Color InputBorder   = wcw::Color::FromRgb(0x38, 0x38, 0x42);
inline constexpr wcw::Color TextPrimary   = wcw::Color::FromRgb(0xF3, 0xF4, 0xF6);
inline constexpr wcw::Color TextMuted     = wcw::Color::FromRgb(0x9C, 0xA3, 0xAF);
inline constexpr wcw::Color Accent        = wcw::Color::FromRgb(0x4C, 0x8B, 0xF5);
inline constexpr wcw::Color AccentHover   = wcw::Color::FromRgb(0x5E, 0x98, 0xF7);
inline constexpr wcw::Color AccentPressed = wcw::Color::FromRgb(0x3B, 0x77, 0xDC);
inline constexpr wcw::Color Success       = wcw::Color::FromRgb(0x6E, 0xE7, 0xB7);
inline constexpr wcw::Color Danger        = wcw::Color::FromRgb(0xF8, 0x71, 0x71);

inline constexpr wcw::Color TableHeaderBg = wcw::Color::FromRgb(0x1D, 0x1D, 0x22);
inline constexpr wcw::Color RowEven       = wcw::Color::FromRgb(0x1A, 0x1A, 0x1F);
inline constexpr wcw::Color RowOdd        = wcw::Color::FromRgb(0x1F, 0x1F, 0x25);
inline constexpr wcw::Color RowHover      = wcw::Color::FromRgb(0x29, 0x2D, 0x38);
inline constexpr wcw::Color RowSelected   = wcw::Color::FromRgb(0x26, 0x37, 0x54);
inline constexpr wcw::Color RowHairline   = wcw::Color::FromRgb(0x27, 0x27, 0x2F);
inline constexpr wcw::Color ConflictBg    = wcw::Color::FromRgb(0x36, 0x1F, 0x24);
inline constexpr wcw::Color FolderGold    = wcw::Color::FromRgb(0xE8, 0xB9, 0x62);
inline constexpr wcw::Color BadgeBg       = wcw::Color::FromRgb(0x2C, 0x35, 0x48);
inline constexpr wcw::Color BadgeText     = wcw::Color::FromRgb(0xBF, 0xDB, 0xFE);

inline constexpr COLORREF ToColorRef(wcw::Color c) {
    return RGB(c.r, c.g, c.b);
}

inline Gdiplus::Color ToGdiPlus(wcw::Color c, BYTE alpha = 255) {
    return Gdiplus::Color(alpha, c.r, c.g, c.b);
}

inline wcw::Theme BuildWcwTheme() {
    wcw::Theme theme = wcw::DarkTheme();
    theme.palette.window          = WindowBg;
    theme.palette.panel           = CardBg;
    theme.palette.input           = InputBg;
    theme.palette.text            = TextPrimary;
    theme.palette.mutedText       = TextMuted;
    theme.palette.border          = InputBorder;
    theme.palette.hover           = wcw::Color::FromRgb(0x32, 0x32, 0x3A);
    theme.palette.pressed         = wcw::Color::FromRgb(0x28, 0x28, 0x30);
    theme.palette.selected        = RowSelected;
    theme.palette.disabledSurface = wcw::Color::FromRgb(0x26, 0x26, 0x2B);
    theme.palette.disabledText    = wcw::Color::FromRgb(0x6B, 0x72, 0x80);
    theme.palette.focus           = Accent;
    theme.palette.accent          = Accent;
    theme.palette.accentHover     = AccentHover;
    theme.palette.accentPressed   = AccentPressed;
    theme.palette.danger          = Danger;
    theme.palette.success         = Success;

    theme.metrics.borderWidthDip   = 1.0f;
    theme.metrics.focusWidthDip    = 1.5f;
    theme.metrics.paddingXDip      = 10.0f;
    theme.metrics.paddingYDip      = 6.0f;
    theme.metrics.spacingDip       = 6.0f;
    theme.metrics.controlHeightDip = 32.0f;
    theme.metrics.cornerRadiusDip  = 6.0f;
    theme.metrics.indicatorSizeDip = 17.0f;

    theme.body.family  = L"Segoe UI";
    theme.body.sizeDip = 13.5f;
    theme.body.weight  = 400;

    theme.label.family  = L"Segoe UI";
    theme.label.sizeDip = 13.5f;
    theme.label.weight  = 500;
    return theme;
}

inline wcw::StyleOverride TextBoxOnCard() {
    wcw::StyleOverride s;
    s.background      = InputBg;
    s.border          = InputBorder;
    s.surface         = CardBg;
    s.focus           = Accent;
    s.danger          = Danger;
    s.cornerRadiusDip = 6.0f;
    s.paddingXDip     = 10.0f;
    return s;
}

inline wcw::StyleOverride SecondaryButtonOnCard() {
    wcw::StyleOverride s;
    s.background      = wcw::Color::FromRgb(0x2D, 0x2D, 0x34);
    s.hover           = wcw::Color::FromRgb(0x38, 0x38, 0x42);
    s.pressed         = wcw::Color::FromRgb(0x26, 0x26, 0x2C);
    s.border          = wcw::Color::FromRgb(0x42, 0x42, 0x4D);
    s.foreground      = TextPrimary;
    s.surface         = CardBg;
    s.cornerRadiusDip = 6.0f;
    return s;
}

inline wcw::StyleOverride AccentButtonOnCard() {
    wcw::StyleOverride s;
    s.background      = Accent;
    s.hover           = AccentHover;
    s.pressed         = AccentPressed;
    s.border          = Accent;
    s.borderWidthDip  = 0.0f;
    s.foreground      = wcw::Color::FromRgb(0xFF, 0xFF, 0xFF);
    s.surface         = CardBg;
    s.cornerRadiusDip = 6.0f;
    return s;
}

inline wcw::StyleOverride CheckboxOnCard() {
    wcw::StyleOverride s;
    s.background       = CardBg;
    s.surface          = CardBg;
    s.hover            = wcw::Color::FromRgb(0x2E, 0x2E, 0x36);
    s.pressed          = wcw::Color::FromRgb(0x27, 0x27, 0x2E);
    s.border           = wcw::Color::FromRgb(0x52, 0x52, 0x60);
    s.foreground       = TextPrimary;
    s.accent           = Accent;
    s.cornerRadiusDip  = 4.0f;
    s.indicatorSizeDip = 17.0f;
    return s;
}

inline void ConfigureScrollView(wcw::ScrollViewOptions& options, wcw::Color bg = RowEven) {
    options.appearance.background            = bg;
    options.appearance.surface               = bg;
    options.appearance.cornerRadiusDip       = 0.0f;
    options.appearance.focusWidthDip         = 0.0f;
    options.trackAppearance.background       = wcw::Color::FromRgb(0x26, 0x26, 0x2D);
    options.trackAppearance.trackThicknessDip = 4.0f;
    options.trackAppearance.cornerRadiusDip  = 2.0f;
    options.thumbAppearance.accent           = wcw::Color::FromRgb(0x5A, 0x5A, 0x68);
    options.thumbAppearance.thumbSizeDip     = 12.0f;
    options.thumbAppearance.cornerRadiusDip  = 4.0f;
}

} // namespace AppTheme
