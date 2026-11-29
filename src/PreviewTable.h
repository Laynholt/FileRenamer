#pragma once

#ifndef NOMINMAX
#define NOMINMAX
#endif

#include <windows.h>

#include "RenamerService.h"

#include <cstddef>
#include <string>
#include <vector>

class PreviewTable {
public:
    enum class CopyMode {
        OldName,
        NewName,
        Both
    };

    PreviewTable() = default;
    ~PreviewTable();

    PreviewTable(const PreviewTable&) = delete;
    PreviewTable& operator=(const PreviewTable&) = delete;

    bool Create(HWND parent, int id, HINSTANCE hInstance, HFONT uiFont, HFONT monoFont);
    void Destroy();
    void SetBounds(int x, int y, int width, int height);
    void SetData(std::vector<RenamerCore::RenameOperation> operations,
                 std::wstring emptyMessage,
                 std::size_t hiddenCount);

    HWND GetHwnd() const { return m_hwnd; }
    HWND GetScrollView() const { return m_scrollView; }
    int GetRowCount() const;
    int GetSelectedIndex() const { return m_selectedRow; }
    void CopySelected(CopyMode mode) const;

private:
    static LRESULT CALLBACK ContainerProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK ContentProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK ScrollHostSubclassProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam,
                                                   UINT_PTR uIdSubclass, DWORD_PTR dwRefData);

    LRESULT HandleContainerMessage(UINT message, WPARAM wParam, LPARAM lParam);
    LRESULT HandleContentMessage(UINT message, WPARAM wParam, LPARAM lParam);

    void LayoutChildren();
    void MeasureColumns();
    void ComputeLayoutColumns(int viewportWidth, int& leftColW, int& rightColW, int& totalW) const;
    void UpdateScrollExtent();
    void PaintContainer(HDC hdc);
    void PaintContent(HDC hdc, const RECT& dirtyRect);
    void UpdateHoverRow(int y);
    void UpdateTooltipForRow(int row);
    void ShowRowContextMenu(POINT screenPoint);
    void CopyTextToClipboard(const std::wstring& text) const;
    std::wstring BuildSummaryText() const;
    int RowHeightPx() const;
    int HeaderHeightPx() const;
    int HorizontalScrollPx() const;

    HWND m_hwnd = nullptr;
    HWND m_scrollView = nullptr;
    HWND m_contentWindow = nullptr;
    HWND m_tooltip = nullptr;
    HINSTANCE m_hInstance = nullptr;
    HFONT m_uiFont = nullptr;
    HFONT m_monoFont = nullptr;

    std::vector<RenamerCore::RenameOperation> m_operations;
    std::wstring m_emptyMessage;
    std::size_t m_hiddenCount = 0;

    int m_measuredLeftWidthPx = 0;
    int m_measuredRightWidthPx = 0;
    int m_layoutLeftColW = 200;
    int m_layoutRightColW = 200;
    int m_lastHeaderScrollX = 0;

    int m_hoveredRow = -1;
    int m_selectedRow = -1;
    int m_tooltipRow = -2;
    std::wstring m_tooltipText;
    bool m_trackingMouse = false;
};
