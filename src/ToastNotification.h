#pragma once

#ifndef NOMINMAX
#define NOMINMAX
#endif

#include <windows.h>

#include <string>

class ToastNotification {
public:
    enum class Kind {
        Success,
        Info,
        Error
    };

    ToastNotification() = default;
    ~ToastNotification();

    ToastNotification(const ToastNotification&) = delete;
    ToastNotification& operator=(const ToastNotification&) = delete;

    void Show(HWND owner, HINSTANCE hInstance, Kind kind,
              const std::wstring& title, const std::wstring& subtitle,
              UINT holdMs = 3600);
    void Reposition();
    void Hide();
    void Destroy();

    HWND GetHwnd() const { return m_hwnd; }

private:
    enum class Phase {
        Hidden,
        FadeIn,
        Hold,
        FadeOut
    };

    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam);
    LRESULT HandleMessage(UINT message, WPARAM wParam, LPARAM lParam);

    void EnsureCreated(HWND owner, HINSTANCE hInstance);
    void UpdateAnimation();
    void UpdatePositionAndAlpha(int slideOffsetY, BYTE alpha);
    void Paint(HDC hdc);
    void ComputeSize();

    HWND m_hwnd = nullptr;
    HWND m_owner = nullptr;
    HFONT m_titleFont = nullptr;
    HFONT m_subFont = nullptr;

    Kind m_kind = Kind::Success;
    std::wstring m_title;
    std::wstring m_subtitle;

    Phase m_phase = Phase::Hidden;
    ULONGLONG m_phaseStartMs = 0;
    UINT m_holdMs = 3600;
    float m_holdProgress = 1.0f;

    int m_width = 340;
    int m_height = 64;
    bool m_dwmRounded = false;

    static constexpr UINT_PTR ANIM_TIMER_ID = 4101;
    static constexpr UINT ANIM_TICK_MS = 16;
    static constexpr UINT FADE_IN_MS = 180;
    static constexpr UINT FADE_OUT_MS = 260;
    static constexpr BYTE MAX_ALPHA = 246;
};
