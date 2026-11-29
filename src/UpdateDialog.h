#pragma once

#ifndef NOMINMAX
#define NOMINMAX
#endif

#include <windows.h>

#include "UpdateService.h"

#include <functional>
#include <string>

class UpdateDialog {
public:
    enum class State {
        Hidden,
        Checking,
        UpToDate,
        Available,
        Downloading,
        Error
    };

    struct Callbacks {
        std::function<void()> onInstall;
        std::function<void()> onRetry;
        std::function<void()> onCancel;
        std::function<void()> onClose;
    };

    UpdateDialog() = default;
    ~UpdateDialog();

    UpdateDialog(const UpdateDialog&) = delete;
    UpdateDialog& operator=(const UpdateDialog&) = delete;

    void SetCallbacks(Callbacks callbacks);

    void ShowChecking(HWND owner, HINSTANCE hInstance, const std::wstring& currentVersion);
    void ShowUpToDate(HWND owner, HINSTANCE hInstance,
                      const std::wstring& currentVersion,
                      const std::wstring& latestVersion);
    void ShowAvailable(HWND owner, HINSTANCE hInstance,
                       const std::wstring& currentVersion,
                       const std::wstring& latestVersion);
    void ShowDownloading(HWND owner, HINSTANCE hInstance,
                         const std::wstring& targetVersion,
                         const UpdateDownloadProgress& progress);
    void UpdateProgress(const UpdateDownloadProgress& progress);
    void ShowError(HWND owner, HINSTANCE hInstance,
                   const std::wstring& heading,
                   const std::wstring& message,
                   bool allowRetry);

    void Close();
    void Destroy();
    bool IsOpen() const;
    HWND GetHwnd() const { return m_hwnd; }

private:
    static LRESULT CALLBACK WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam);
    LRESULT HandleMessage(UINT message, WPARAM wParam, LPARAM lParam);

    void EnsureCreated(HWND owner, HINSTANCE hInstance);
    void LayoutControls();
    void ApplyStateVisuals();
    void Paint(HDC hdc);
    void TriggerPrimary();
    void TriggerSecondary();

    HWND m_hwnd = nullptr;
    HWND m_owner = nullptr;
    HWND m_progressBar = nullptr;
    HWND m_primaryButton = nullptr;
    HWND m_secondaryButton = nullptr;

    HFONT m_headingFont = nullptr;
    HFONT m_bodyFont = nullptr;
    HFONT m_metaFont = nullptr;

    State m_state = State::Hidden;
    Callbacks m_callbacks;

    std::wstring m_heading;
    std::wstring m_body;
    std::wstring m_detailLeft;
    std::wstring m_detailRight;
    std::wstring m_targetVersion;
    bool m_allowRetry = false;
    bool m_canceling = false;

    static constexpr int ID_BTN_PRIMARY = 4201;
    static constexpr int ID_BTN_SECONDARY = 4202;
    static constexpr int ID_PROGRESS = 4203;
    static constexpr int DIALOG_WIDTH = 468;
    static constexpr int DIALOG_HEIGHT = 236;
};
