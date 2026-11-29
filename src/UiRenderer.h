#pragma once

#include <windows.h>
#include <string>

class UiRenderer {
public:
    static void DrawBackground(HDC hdc, const RECT& rect);
    static void DrawCard(HDC hdc, const RECT& rect, const std::wstring& title = L"",
                         const std::wstring& badgeText = L"", COLORREF badgeColor = RGB(156, 163, 175));
};
