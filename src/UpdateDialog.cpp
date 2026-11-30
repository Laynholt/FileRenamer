#include "UpdateDialog.h"

#include "AppTheme.h"
#include "UiRenderer.h"
#include "resource.h"

#include <wcw/Controls.h>

#include <dwmapi.h>
#include <objidl.h>
#include <gdiplus.h>

#include <algorithm>
#include <cmath>
#include <cstdio>
#include <iomanip>
#include <sstream>

namespace {
constexpr wchar_t kUpdateDialogClassName[] = L"FileRenamerUpdateDialogClass";
constexpr DWORD kDwmUseImmersiveDarkMode = 20;

HFONT CreateUiFont(int pixelHeight, int weight) {
    return CreateFontW(
        -pixelHeight, 0, 0, 0, weight, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS,
        CLEARTYPE_QUALITY, DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI"
    );
}

std::wstring FormatBytes(std::uint64_t bytes) {
    wchar_t buf[64] = {};
    if (bytes >= 1024ULL * 1024ULL) {
        const double mb = static_cast<double>(bytes) / (1024.0 * 1024.0);
        std::swprintf(buf, 64, L"%.2f МБ", mb);
        return buf;
    }
    if (bytes >= 1024ULL) {
        const double kb = static_cast<double>(bytes) / 1024.0;
        std::swprintf(buf, 64, L"%.0f КБ", kb);
        return buf;
    }
    std::swprintf(buf, 64, L"%llu Б", static_cast<unsigned long long>(bytes));
    return buf;
}

std::wstring StageText(const UpdateDownloadProgress& p) {
    switch (p.stage) {
    case UpdateDownloadProgress::Stage::FetchingChecksum:
        return L"Получаем контрольную сумму SHA-256...";
    case UpdateDownloadProgress::Stage::Downloading:
        if (p.attempt > 1) {
            return L"Повторная загрузка FileRenamer.exe...";
        }
        return L"Загружаем FileRenamer.exe...";
    case UpdateDownloadProgress::Stage::Verifying:
        return L"Проверяем контрольную сумму SHA-256...";
    case UpdateDownloadProgress::Stage::Retrying:
        return L"Контрольная сумма не совпала, пробуем снова...";
    case UpdateDownloadProgress::Stage::Launching:
        return L"Запускаем установку обновления...";
    }
    return L"Загрузка обновления...";
}

} // namespace

UpdateDialog::~UpdateDialog() {
    Destroy();
}

void UpdateDialog::SetCallbacks(Callbacks callbacks) {
    m_callbacks = std::move(callbacks);
}

bool UpdateDialog::IsOpen() const {
    return m_hwnd && IsWindow(m_hwnd) && IsWindowVisible(m_hwnd);
}

void UpdateDialog::EnsureCreated(HWND owner, HINSTANCE hInstance) {
    m_owner = owner;
    if (m_hwnd && IsWindow(m_hwnd)) {
        return;
    }

    WNDCLASSEXW wc = {};
    wc.cbSize = sizeof(wc);
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInstance;
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.hIcon = LoadIconW(hInstance, MAKEINTRESOURCEW(IDI_MAIN_ICON));
    wc.hIconSm = static_cast<HICON>(LoadImageW(hInstance, MAKEINTRESOURCEW(IDI_MAIN_ICON), IMAGE_ICON, 16, 16, 0));
    wc.lpszClassName = kUpdateDialogClassName;
    RegisterClassExW(&wc);

    if (!m_headingFont) m_headingFont = CreateUiFont(17, FW_SEMIBOLD);
    if (!m_bodyFont) m_bodyFont = CreateUiFont(14, FW_NORMAL);
    if (!m_metaFont) m_metaFont = CreateUiFont(13, FW_NORMAL);

    const DWORD style = WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_CLIPCHILDREN;
    RECT rc = { 0, 0, DIALOG_WIDTH, DIALOG_HEIGHT };
    AdjustWindowRectEx(&rc, style, FALSE, WS_EX_DLGMODALFRAME);
    const int winW = rc.right - rc.left;
    const int winH = rc.bottom - rc.top;

    int x = CW_USEDEFAULT;
    int y = CW_USEDEFAULT;
    if (owner && IsWindow(owner)) {
        RECT ownerRc = {};
        if (GetWindowRect(owner, &ownerRc)) {
            x = ownerRc.left + ((ownerRc.right - ownerRc.left) - winW) / 2;
            y = ownerRc.top + ((ownerRc.bottom - ownerRc.top) - winH) / 2;
        }
    }

    m_hwnd = CreateWindowExW(
        WS_EX_DLGMODALFRAME,
        kUpdateDialogClassName,
        L"Обновление FileRenamer",
        style,
        x, y, winW, winH,
        owner, nullptr, hInstance, this
    );

    if (!m_hwnd) {
        return;
    }

    const BOOL darkMode = TRUE;
    DwmSetWindowAttribute(m_hwnd, kDwmUseImmersiveDarkMode, &darkMode, sizeof(darkMode));

    wcw::ProgressBarOptions progOpts;
    progOpts.parent = m_hwnd;
    progOpts.id = ID_PROGRESS;
    progOpts.minimum = 0.0;
    progOpts.maximum = 100.0;
    progOpts.value = 0.0;
    progOpts.indeterminate = true;
    progOpts.appearance.background = wcw::Color::FromRgb(0x2D, 0x2D, 0x36);
    progOpts.appearance.border = wcw::Color::FromRgb(0x3D, 0x3D, 0x48);
    progOpts.appearance.accent = AppTheme::Accent;
    progOpts.appearance.surface = AppTheme::CardBg;
    progOpts.appearance.cornerRadiusDip = 4.0f;
    progOpts.appearance.trackThicknessDip = 8.0f;
    m_progressBar = wcw::CreateProgressBar(progOpts);

    wcw::ButtonOptions primaryOpts;
    primaryOpts.parent = m_hwnd;
    primaryOpts.id = ID_BTN_PRIMARY;
    primaryOpts.text = L"Готово";
    primaryOpts.isDefault = true;
    primaryOpts.appearance = AppTheme::AccentButtonOnCard();
    m_primaryButton = wcw::CreateButton(primaryOpts);

    wcw::ButtonOptions secondaryOpts;
    secondaryOpts.parent = m_hwnd;
    secondaryOpts.id = ID_BTN_SECONDARY;
    secondaryOpts.text = L"Отмена";
    secondaryOpts.isCancel = true;
    secondaryOpts.appearance = AppTheme::SecondaryButtonOnCard();
    m_secondaryButton = wcw::CreateButton(secondaryOpts);

    LayoutControls();
}

void UpdateDialog::ShowChecking(HWND owner, HINSTANCE hInstance, const std::wstring& currentVersion) {
    EnsureCreated(owner, hInstance);
    if (!m_hwnd) return;

    m_state = State::Checking;
    m_canceling = false;
    m_heading = L"Проверка обновлений";
    m_body = L"Подключаемся к GitHub Releases и проверяем последнюю версию...";
    m_detailLeft = L"Текущая версия: " + currentVersion;
    m_detailRight.clear();

    ApplyStateVisuals();
    ShowWindow(m_hwnd, SW_SHOWNORMAL);
    SetForegroundWindow(m_hwnd);
    InvalidateRect(m_hwnd, nullptr, FALSE);
}

void UpdateDialog::ShowUpToDate(HWND owner, HINSTANCE hInstance,
                                const std::wstring& currentVersion,
                                const std::wstring& latestVersion) {
    EnsureCreated(owner, hInstance);
    if (!m_hwnd) return;

    m_state = State::UpToDate;
    m_canceling = false;
    m_heading = L"Установлена последняя версия";
    m_body = L"Обновление не требуется — у вас уже актуальная сборка FileRenamer.";
    m_detailLeft = L"Текущая версия: " + currentVersion;
    m_detailRight = latestVersion.empty() ? L"" : (L"Релиз на GitHub: " + latestVersion);

    ApplyStateVisuals();
    ShowWindow(m_hwnd, SW_SHOWNORMAL);
    SetForegroundWindow(m_hwnd);
    InvalidateRect(m_hwnd, nullptr, FALSE);
}

void UpdateDialog::ShowAvailable(HWND owner, HINSTANCE hInstance,
                                 const std::wstring& currentVersion,
                                 const std::wstring& latestVersion) {
    EnsureCreated(owner, hInstance);
    if (!m_hwnd) return;

    m_state = State::Available;
    m_canceling = false;
    m_targetVersion = latestVersion;
    m_heading = L"Доступно обновление " + latestVersion;
    m_body = L"Новая версия готова к загрузке. Перед заменой файла будет проверена контрольная сумма SHA-256.";
    m_detailLeft = L"Текущая: " + currentVersion + L"   →   Новая: " + latestVersion;
    m_detailRight.clear();

    ApplyStateVisuals();
    ShowWindow(m_hwnd, SW_SHOWNORMAL);
    SetForegroundWindow(m_hwnd);
    InvalidateRect(m_hwnd, nullptr, FALSE);
}

void UpdateDialog::ShowDownloading(HWND owner, HINSTANCE hInstance,
                                   const std::wstring& targetVersion,
                                   const UpdateDownloadProgress& progress) {
    EnsureCreated(owner, hInstance);
    if (!m_hwnd) return;

    m_state = State::Downloading;
    m_canceling = false;
    m_targetVersion = targetVersion;
    m_heading = targetVersion.empty()
        ? L"Загрузка обновления"
        : (L"Загрузка версии " + targetVersion);

    UpdateProgress(progress);
    ApplyStateVisuals();
    ShowWindow(m_hwnd, SW_SHOWNORMAL);
    SetForegroundWindow(m_hwnd);
    InvalidateRect(m_hwnd, nullptr, FALSE);
}

void UpdateDialog::UpdateProgress(const UpdateDownloadProgress& progress) {
    if (!m_hwnd || m_state != State::Downloading) return;

    m_body = m_canceling ? L"Отменяем загрузку..." : StageText(progress);

    if (progress.stage == UpdateDownloadProgress::Stage::Downloading && progress.totalBytes > 0) {
        const double ratio = (std::min)(1.0, static_cast<double>(progress.bytesDownloaded) /
                                              static_cast<double>(progress.totalBytes));
        const int percent = static_cast<int>(std::lround(ratio * 100.0));
        if (m_progressBar) {
            wcw::SetProgressIndeterminate(m_progressBar, false);
            wcw::SetProgressValue(m_progressBar, ratio * 100.0);
        }
        m_detailLeft = FormatBytes(progress.bytesDownloaded) + L" из " + FormatBytes(progress.totalBytes);
        m_detailRight = std::to_wstring(percent) + L"%";
    } else if (progress.stage == UpdateDownloadProgress::Stage::Downloading && progress.bytesDownloaded > 0) {
        if (m_progressBar) {
            wcw::SetProgressIndeterminate(m_progressBar, true);
        }
        m_detailLeft = L"Загружено: " + FormatBytes(progress.bytesDownloaded);
        m_detailRight = progress.maxAttempts > 1
            ? (L"Попытка " + std::to_wstring(progress.attempt) + L" из " + std::to_wstring(progress.maxAttempts))
            : L"";
    } else {
        if (m_progressBar) {
            if (progress.stage == UpdateDownloadProgress::Stage::Launching) {
                wcw::SetProgressIndeterminate(m_progressBar, false);
                wcw::SetProgressValue(m_progressBar, 100.0);
            } else {
                wcw::SetProgressIndeterminate(m_progressBar, true);
            }
        }
        m_detailLeft = progress.maxAttempts > 1
            ? (L"Попытка " + std::to_wstring(progress.attempt) + L" из " + std::to_wstring(progress.maxAttempts))
            : L"";
        m_detailRight.clear();
    }

    InvalidateRect(m_hwnd, nullptr, FALSE);
}

void UpdateDialog::ShowError(HWND owner, HINSTANCE hInstance,
                             const std::wstring& heading,
                             const std::wstring& message,
                             bool allowRetry) {
    EnsureCreated(owner, hInstance);
    if (!m_hwnd) return;

    m_state = State::Error;
    m_canceling = false;
    m_allowRetry = allowRetry;
    m_heading = heading;
    m_body = message;
    m_detailLeft.clear();
    m_detailRight.clear();

    ApplyStateVisuals();
    ShowWindow(m_hwnd, SW_SHOWNORMAL);
    SetForegroundWindow(m_hwnd);
    InvalidateRect(m_hwnd, nullptr, FALSE);
}

void UpdateDialog::Close() {
    m_state = State::Hidden;
    if (m_hwnd && IsWindow(m_hwnd)) {
        ShowWindow(m_hwnd, SW_HIDE);
    }
}

void UpdateDialog::Destroy() {
    m_state = State::Hidden;
    if (m_hwnd && IsWindow(m_hwnd)) {
        DestroyWindow(m_hwnd);
    }
    m_hwnd = nullptr;
    m_progressBar = nullptr;
    m_primaryButton = nullptr;
    m_secondaryButton = nullptr;

    if (m_headingFont) { DeleteObject(m_headingFont); m_headingFont = nullptr; }
    if (m_bodyFont) { DeleteObject(m_bodyFont); m_bodyFont = nullptr; }
    if (m_metaFont) { DeleteObject(m_metaFont); m_metaFont = nullptr; }
}

void UpdateDialog::LayoutControls() {
    if (!m_hwnd) return;

    RECT rc = {};
    GetClientRect(m_hwnd, &rc);
    const int w = rc.right - rc.left;
    const int h = rc.bottom - rc.top;

    const int cardPad = 14;
    const int innerX = cardPad + 20;
    const int innerRight = w - cardPad - 20;
    const int btnH = 34;
    const int btnY = h - cardPad - 18 - btnH;
    const int primaryW = 124;
    const int secondaryW = 108;
    const int btnGap = 10;

    if (m_progressBar) {
        MoveWindow(m_progressBar, innerX, btnY - 46, innerRight - innerX, 12, TRUE);
    }
    if (m_primaryButton) {
        MoveWindow(m_primaryButton, innerRight - primaryW, btnY, primaryW, btnH, TRUE);
    }
    if (m_secondaryButton) {
        const bool showPrimary = (m_state == State::UpToDate || m_state == State::Available ||
                                  (m_state == State::Error && m_allowRetry));
        const int secX = showPrimary ? (innerRight - primaryW - btnGap - secondaryW) : (innerRight - secondaryW);
        MoveWindow(m_secondaryButton, secX, btnY, secondaryW, btnH, TRUE);
    }
}

void UpdateDialog::ApplyStateVisuals() {
    if (!m_hwnd) return;

    const bool showProgress = (m_state == State::Checking || m_state == State::Downloading);
    if (m_progressBar) {
        ShowWindow(m_progressBar, showProgress ? SW_SHOW : SW_HIDE);
        if (m_state == State::Checking) {
            wcw::SetProgressIndeterminate(m_progressBar, true);
        }
    }

    switch (m_state) {
    case State::Checking:
        if (m_primaryButton) ShowWindow(m_primaryButton, SW_HIDE);
        if (m_secondaryButton) {
            SetWindowTextW(m_secondaryButton, L"Скрыть");
            EnableWindow(m_secondaryButton, TRUE);
            ShowWindow(m_secondaryButton, SW_SHOW);
        }
        break;
    case State::UpToDate:
        if (m_primaryButton) {
            SetWindowTextW(m_primaryButton, L"Готово");
            EnableWindow(m_primaryButton, TRUE);
            ShowWindow(m_primaryButton, SW_SHOW);
        }
        if (m_secondaryButton) ShowWindow(m_secondaryButton, SW_HIDE);
        break;
    case State::Available:
        if (m_primaryButton) {
            SetWindowTextW(m_primaryButton, L"Обновить");
            EnableWindow(m_primaryButton, TRUE);
            ShowWindow(m_primaryButton, SW_SHOW);
        }
        if (m_secondaryButton) {
            SetWindowTextW(m_secondaryButton, L"Позже");
            EnableWindow(m_secondaryButton, TRUE);
            ShowWindow(m_secondaryButton, SW_SHOW);
        }
        break;
    case State::Downloading:
        if (m_primaryButton) ShowWindow(m_primaryButton, SW_HIDE);
        if (m_secondaryButton) {
            SetWindowTextW(m_secondaryButton, m_canceling ? L"Отмена..." : L"Отмена");
            EnableWindow(m_secondaryButton, !m_canceling);
            ShowWindow(m_secondaryButton, SW_SHOW);
        }
        break;
    case State::Error:
        if (m_primaryButton) {
            SetWindowTextW(m_primaryButton, L"Повторить");
            EnableWindow(m_primaryButton, TRUE);
            ShowWindow(m_primaryButton, m_allowRetry ? SW_SHOW : SW_HIDE);
        }
        if (m_secondaryButton) {
            SetWindowTextW(m_secondaryButton, L"Закрыть");
            EnableWindow(m_secondaryButton, TRUE);
            ShowWindow(m_secondaryButton, SW_SHOW);
        }
        break;
    case State::Hidden:
        break;
    }

    LayoutControls();
}

void UpdateDialog::TriggerPrimary() {
    if (m_state == State::UpToDate) {
        Close();
        if (m_callbacks.onClose) m_callbacks.onClose();
    } else if (m_state == State::Available) {
        if (m_callbacks.onInstall) m_callbacks.onInstall();
    } else if (m_state == State::Error && m_allowRetry) {
        if (m_callbacks.onRetry) m_callbacks.onRetry();
    }
}

void UpdateDialog::TriggerSecondary() {
    if (m_state == State::Downloading) {
        if (!m_canceling) {
            m_canceling = true;
            m_body = L"Отменяем загрузку...";
            ApplyStateVisuals();
            InvalidateRect(m_hwnd, nullptr, FALSE);
            if (m_callbacks.onCancel) m_callbacks.onCancel();
        }
        return;
    }

    Close();
    if (m_callbacks.onClose) m_callbacks.onClose();
}

void UpdateDialog::Paint(HDC hdc) {
    RECT rc = {};
    GetClientRect(m_hwnd, &rc);
    const int w = rc.right - rc.left;
    const int h = rc.bottom - rc.top;
    if (w <= 0 || h <= 0) return;

    HDC memDC = CreateCompatibleDC(hdc);
    HBITMAP bmp = CreateCompatibleBitmap(hdc, w, h);
    HGDIOBJ oldBmp = SelectObject(memDC, bmp);

    UiRenderer::DrawBackground(memDC, rc);
    RECT cardRc = { 14, 14, w - 14, h - 14 };
    UiRenderer::DrawCard(memDC, cardRc);

    const int iconSize = 36;
    const int iconX = cardRc.left + 20;
    const int iconY = cardRc.top + 22;

    wcw::Color accentColor = AppTheme::Accent;
    if (m_state == State::UpToDate) accentColor = AppTheme::Success;
    else if (m_state == State::Error) accentColor = AppTheme::Danger;

    {
        Gdiplus::Graphics g(memDC);
        g.SetSmoothingMode(Gdiplus::SmoothingModeHighQuality);
        g.SetPixelOffsetMode(Gdiplus::PixelOffsetModeHighQuality);

        Gdiplus::SolidBrush badgeBg(AppTheme::ToGdiPlus(accentColor, 34));
        g.FillEllipse(&badgeBg, iconX, iconY, iconSize, iconSize);

        Gdiplus::Pen iconPen(AppTheme::ToGdiPlus(accentColor, 245), 2.2f);
        iconPen.SetStartCap(Gdiplus::LineCapRound);
        iconPen.SetEndCap(Gdiplus::LineCapRound);
        iconPen.SetLineJoin(Gdiplus::LineJoinRound);

        const float cx = static_cast<float>(iconX) + iconSize * 0.5f;
        const float cy = static_cast<float>(iconY) + iconSize * 0.5f;

        if (m_state == State::UpToDate) {
            Gdiplus::PointF pts[3] = {
                { cx - 6.5f, cy + 0.5f },
                { cx - 1.5f, cy + 5.5f },
                { cx + 7.0f, cy - 5.0f }
            };
            g.DrawLines(&iconPen, pts, 3);
        } else if (m_state == State::Error) {
            g.DrawLine(&iconPen, cx, cy - 6.5f, cx, cy + 1.5f);
            Gdiplus::SolidBrush dotBrush(AppTheme::ToGdiPlus(accentColor, 245));
            g.FillEllipse(&dotBrush, cx - 1.5f, cy + 4.5f, 3.0f, 3.0f);
        } else {
            // Download / refresh arrow
            g.DrawLine(&iconPen, cx, cy - 6.5f, cx, cy + 4.5f);
            Gdiplus::PointF arrow[3] = {
                { cx - 4.5f, cy + 0.5f },
                { cx,        cy + 5.0f },
                { cx + 4.5f, cy + 0.5f }
            };
            g.DrawLines(&iconPen, arrow, 3);
            g.DrawLine(&iconPen, cx - 6.5f, cy + 8.0f, cx + 6.5f, cy + 8.0f);
        }
    }

    SetBkMode(memDC, TRANSPARENT);
    const int textLeft = iconX + iconSize + 14;
    const int textRight = cardRc.right - 20;

    HGDIOBJ oldFont = SelectObject(memDC, m_headingFont);
    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextPrimary));
    RECT headingRc = { textLeft, iconY + 1, textRight, iconY + 26 };
    DrawTextW(memDC, m_heading.c_str(), -1, &headingRc, DT_LEFT | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

    SelectObject(memDC, m_bodyFont);
    SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
    const int bodyBottom = (m_state == State::Checking || m_state == State::Downloading)
        ? (cardRc.bottom - 94)
        : (cardRc.bottom - 84);
    RECT bodyRc = { textLeft, iconY + 28, textRight, bodyBottom };
    DrawTextW(memDC, m_body.c_str(), -1, &bodyRc, DT_LEFT | DT_WORDBREAK | DT_END_ELLIPSIS | DT_NOPREFIX);

    if (!m_detailLeft.empty() || !m_detailRight.empty()) {
        SelectObject(memDC, m_metaFont);
        const int detailY = (m_state == State::Checking || m_state == State::Downloading)
            ? (cardRc.bottom - 84)
            : (cardRc.bottom - 86);
        RECT leftRc = { cardRc.left + 20, detailY, textRight, detailY + 20 };
        SetTextColor(memDC, AppTheme::ToColorRef(
            m_state == State::Available ? AppTheme::TextPrimary : AppTheme::TextMuted));
        DrawTextW(memDC, m_detailLeft.c_str(), -1, &leftRc, DT_LEFT | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

        if (!m_detailRight.empty()) {
            SetTextColor(memDC, AppTheme::ToColorRef(AppTheme::TextMuted));
            DrawTextW(memDC, m_detailRight.c_str(), -1, &leftRc, DT_RIGHT | DT_SINGLELINE | DT_NOPREFIX);
        }
    }

    SelectObject(memDC, oldFont);
    BitBlt(hdc, 0, 0, w, h, memDC, 0, 0, SRCCOPY);
    SelectObject(memDC, oldBmp);
    DeleteObject(bmp);
    DeleteDC(memDC);
}

LRESULT CALLBACK UpdateDialog::WndProc(HWND hwnd, UINT message, WPARAM wParam, LPARAM lParam) {
    auto* self = reinterpret_cast<UpdateDialog*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    if (message == WM_NCCREATE) {
        const auto* cs = reinterpret_cast<const CREATESTRUCTW*>(lParam);
        self = static_cast<UpdateDialog*>(cs->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        if (self) self->m_hwnd = hwnd;
        return TRUE;
    }
    if (self) {
        return self->HandleMessage(message, wParam, lParam);
    }
    return DefWindowProcW(hwnd, message, wParam, lParam);
}

LRESULT UpdateDialog::HandleMessage(UINT message, WPARAM wParam, LPARAM lParam) {
    switch (message) {
    case WM_SIZE:
        LayoutControls();
        return 0;

    case WM_ERASEBKGND:
        return 1;

    case WM_PAINT:
        {
            PAINTSTRUCT ps = {};
            HDC hdc = BeginPaint(m_hwnd, &ps);
            Paint(hdc);
            EndPaint(m_hwnd, &ps);
        }
        return 0;

    case WM_COMMAND:
        if (LOWORD(wParam) == ID_BTN_PRIMARY || LOWORD(wParam) == IDOK) {
            TriggerPrimary();
            return 0;
        }
        if (LOWORD(wParam) == ID_BTN_SECONDARY || LOWORD(wParam) == IDCANCEL) {
            TriggerSecondary();
            return 0;
        }
        break;

    case WM_KEYDOWN:
        if (wParam == VK_ESCAPE) {
            TriggerSecondary();
            return 0;
        }
        if (wParam == VK_RETURN) {
            TriggerPrimary();
            return 0;
        }
        break;

    case WM_CLOSE:
        TriggerSecondary();
        return 0;

    case WM_NCDESTROY:
        {
            HWND closingHwnd = m_hwnd;
            m_hwnd = nullptr;
            m_progressBar = nullptr;
            m_primaryButton = nullptr;
            m_secondaryButton = nullptr;
            SetWindowLongPtrW(closingHwnd, GWLP_USERDATA, 0);
            return DefWindowProcW(closingHwnd, message, wParam, lParam);
        }
    }
    return DefWindowProcW(m_hwnd, message, wParam, lParam);
}
