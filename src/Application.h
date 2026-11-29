#pragma once

#ifndef NOMINMAX
#define NOMINMAX
#endif

#include <windows.h>

#include "PreviewTable.h"
#include "RenamerService.h"
#include "RenameSuggestions.h"
#include "ToastNotification.h"
#include "UpdateDialog.h"

#include <atomic>
#include <memory>
#include <string>
#include <thread>
#include <vector>

class ToolTip;
struct UpdateCheckResult;

class Application {
public:
    static constexpr const wchar_t* WINDOW_TITLE = L"FileRenamer";

    Application();
    ~Application();

    bool Initialize(HINSTANCE hInstance);
    int Run();
    void Shutdown();

    HWND GetMainWindow() const { return m_hWnd; }

private:
    enum class InfoWindowKind {
        Hotkeys,
        About
    };

    static LRESULT CALLBACK WindowProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam);
    LRESULT HandleMessage(UINT message, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK TextEditSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData);

    void CreateControls();
    void OnResize(int width, int height);
    void OnPaint();
    void OnCommand(UINT controlId, UINT notifyCode, HWND sourceControl);
    void OnMenuCommand(UINT menuId);

    void UpdatePreview();
    void RenameFiles();

    void ScheduleSuggestions();
    void ShowSuggestions(HWND target, bool explicitTrigger = false);
    void HideSuggestions();
    void UpdateSuggestionDetails();
    void LayoutSuggestionDetails();
    void ApplySuggestion();
    bool HandleSuggestionKey(WPARAM key);
    void SelectSuggestionIndex(int index);
    static LRESULT CALLBACK SuggestionWindowProc(HWND, UINT, WPARAM, LPARAM);
    static LRESULT CALLBACK SuggestionListProc(HWND, UINT, WPARAM, LPARAM);
    static LRESULT CALLBACK SuggestionDetailsProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);
    static LRESULT CALLBACK SuggestionScrollProc(HWND, UINT, WPARAM, LPARAM, UINT_PTR, DWORD_PTR);

    void SelectFolder();
    std::wstring BrowseForFolder() const;

    void PrefillFolderFromExplorer();
    void SyncFolderFromExplorer();
    void UpdateFolderWatcher(const std::wstring& folderText);
    void StopFolderWatcher();
    void FolderWatcherThreadProc(HANDLE directoryHandle, HANDLE stopEvent);
    void PostFolderWatcherRefresh();

    bool RegisterInfoWindowClass();
    bool RegisterMessageWindowClass();
    void ShowHotkeysWindow();
    void ShowAboutWindow();
    void CreateOrActivateInfoWindow(InfoWindowKind kind, HWND& targetHandle, const wchar_t* title, const std::wstring& bodyText);
    void OnInfoWindowClosed(InfoWindowKind kind);
    void CheckForUpdates();
    void StartUpdateInstallation(const std::wstring& releaseTag);
    void HandleUpdateCheckCompleted(const UpdateCheckResult& result);
    void HandleUpdateProgress(const UpdateDownloadProgress& progress);
    void HandleUpdateInstallationCompleted(bool success, bool canceled, const std::wstring& errorMessage);
    void SetUpdateBusy(bool busy);
    int ShowStyledMessageDialog(const wchar_t* title,
                                const std::wstring& bodyText,
                                const wchar_t* primaryButtonText,
                                const wchar_t* secondaryButtonText = nullptr);
    void ShowStyledMessage(const std::wstring& title, const std::wstring& message);
    void ShowTextContextMenu(HWND targetControl, LPARAM lParam);
    static LRESULT CALLBACK InfoWindowProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK MessageWindowProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam);

    HWND GetInnerEdit(HWND textBox) const;
    HWND ResolveTextBox(HWND control) const;
    void FocusTextBox(HWND textBox);
    void SetUseRegex(bool enabled);
    void SetIgnoreCase(bool enabled);

    std::wstring GetEditText(HWND control) const;
    void SetEditText(HWND control, const std::wstring& text);
    void SetStatusText(const std::wstring& text);

    HINSTANCE m_hInstance = nullptr;
    HWND m_hWnd = nullptr;

    HWND m_hFolderLabel = nullptr;
    HWND m_hFolderEdit = nullptr;
    HWND m_hBrowseButton = nullptr;

    HWND m_hPatternLabel = nullptr;
    HWND m_hPatternEdit = nullptr;

    HWND m_hReplacementLabel = nullptr;
    HWND m_hReplacementEdit = nullptr;
    HWND m_hPatternSuggestionsButton = nullptr;
    HWND m_hReplacementSuggestionsButton = nullptr;

    HWND m_hSuggestionWindow = nullptr;
    HWND m_hSuggestionList = nullptr;
    HWND m_hSuggestionDetails = nullptr;
    HWND m_hSuggestionListScroll = nullptr;
    HWND m_hSuggestionDetailsScroll = nullptr;
    bool m_widgetsInitialized = false;
    HWND m_suggestionTarget = nullptr;
    bool m_applyingSuggestion = false;
    std::vector<RenamerCore::RenameSuggestion> m_suggestions;
    int m_selectedSuggestion = 0;
    int m_hoveredSuggestion = -1;
    std::wstring m_groupLabelPattern;
    std::vector<std::wstring> m_groupLabels;

    HWND m_hRegexCheckbox = nullptr;
    HWND m_hIgnoreCaseCheckbox = nullptr;
    HWND m_hRenameButton = nullptr;
    HWND m_hHelpButton = nullptr;

    HWND m_hStatusLabel = nullptr;
    bool m_statusIsError = false;

    PreviewTable m_previewTable;
    ToastNotification m_toast;
    UpdateDialog m_updateDialog;
    std::wstring m_pendingUpdateTag;
    std::wstring m_pendingUpdateVersion;
    std::shared_ptr<std::atomic_bool> m_updateCancelFlag;
    std::wstring m_previewBadgeText;
    COLORREF m_previewBadgeColor = RGB(156, 163, 175);

    HWND m_hHotkeysWindow = nullptr;
    HWND m_hAboutWindow = nullptr;

    HBRUSH m_hBackgroundBrush = nullptr;
    HBRUSH m_hCardBrush = nullptr;

    HFONT m_hFont = nullptr;
    HFONT m_hMonoFont = nullptr;
    HFONT m_hBoldFont = nullptr;
    HFONT m_hSmallFont = nullptr;

    ULONG_PTR m_gdiplusToken = 0;
    bool m_comInitialized = false;
    bool m_useRegex = false;
    bool m_ignoreCase = false;
    bool m_infoWindowClassRegistered = false;
    bool m_messageWindowClassRegistered = false;
    bool m_updateBusy = false;
    bool m_initialActivationDone = false;

    std::unique_ptr<ToolTip> m_tooltil;

    std::wstring m_lastExplorerFolder;
    std::wstring m_watchedFolderKey;
    HANDLE m_folderWatchDirectoryHandle = INVALID_HANDLE_VALUE;
    HANDLE m_folderWatchStopEvent = nullptr;
    std::thread m_folderWatchThread;
    std::atomic_bool m_folderWatchRefreshPosted { false };

    static constexpr int PREVIEW_LIMIT = 400;
    static constexpr UINT_PTR EXPLORER_SYNC_TIMER_ID = 1;
    static constexpr UINT_PTR FOLDER_WATCH_DEBOUNCE_TIMER_ID = 2;
    static constexpr UINT_PTR SUGGESTION_TIMER_ID = 3;
    static constexpr UINT EXPLORER_SYNC_INTERVAL_MS = 300;
    static constexpr UINT FOLDER_WATCH_DEBOUNCE_INTERVAL_MS = 100;
    static constexpr int MIN_WINDOW_WIDTH = 860;
    static constexpr int MIN_WINDOW_HEIGHT = 620;
};
