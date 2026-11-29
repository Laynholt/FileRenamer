#include "Application.h"

#include <windows.h>
#include <dwmapi.h>

int APIENTRY wWinMain(
    _In_ HINSTANCE hInstance,
    _In_opt_ HINSTANCE hPrevInstance,
    _In_ LPWSTR lpCmdLine,
    _In_ int nCmdShow
) {
    UNREFERENCED_PARAMETER(hPrevInstance);
    UNREFERENCED_PARAMETER(lpCmdLine);

    Application app;
    if (!app.Initialize(hInstance)) {
        MessageBox(nullptr, L"Не удалось инициализировать приложение", L"Ошибка", MB_OK | MB_ICONERROR);
        return -1;
    }

    HWND hWnd = app.GetMainWindow();
    // Cloak the window during its initial ShowWindow + full child paint so DWM
    // reveals it only after every control has rendered its dark frame (no white flash).
    BOOL cloak = TRUE;
    DwmSetWindowAttribute(hWnd, DWMWA_CLOAK, &cloak, sizeof(cloak));
    ShowWindow(hWnd, nCmdShow == SW_SHOWMINIMIZED ? SW_SHOWNORMAL : nCmdShow);
    RedrawWindow(hWnd, nullptr, nullptr, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN | RDW_UPDATENOW);
    DwmFlush();
    cloak = FALSE;
    DwmSetWindowAttribute(hWnd, DWMWA_CLOAK, &cloak, sizeof(cloak));

    return app.Run();
}
