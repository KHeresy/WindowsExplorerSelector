#pragma once

#include <windows.h>
#include <shlobj.h>
#include <exdisp.h>
#include <servprov.h>
#include <wrl/client.h>

inline HWND GetActiveShellTabWindow(HWND hwndCabinet) {
    if (!hwndCabinet) return NULL;
    HWND child = GetTopWindow(hwndCabinet);
    while (child) {
        wchar_t cls[256] = { 0 };
        if (GetClassNameW(child, cls, 256) && wcscmp(cls, L"ShellTabWindowClass") == 0) {
            return child;
        }
        child = GetWindow(child, GW_HWNDNEXT);
    }
    return NULL;
}

inline Microsoft::WRL::ComPtr<IWebBrowser2> FindActiveBrowserForWindow(IShellWindows* pShellWindows, HWND hwndCabinet) {
    if (!pShellWindows || !hwndCabinet) return nullptr;

    HWND hwndActiveTab = GetActiveShellTabWindow(hwndCabinet);

    long count = 0;
    if (FAILED(pShellWindows->get_Count(&count))) return nullptr;

    Microsoft::WRL::ComPtr<IWebBrowser2> targetBrowser;
    Microsoft::WRL::ComPtr<IWebBrowser2> fallbackBrowser;

    for (long i = 0; i < count; ++i) {
        VARIANT index;
        VariantInit(&index);
        index.vt = VT_I4;
        index.lVal = i;

        Microsoft::WRL::ComPtr<IDispatch> candidate;
        HRESULT hr = pShellWindows->Item(index, &candidate);
        VariantClear(&index);
        if (FAILED(hr) || !candidate) continue;

        Microsoft::WRL::ComPtr<IWebBrowser2> candidateBrowser;
        if (FAILED(candidate.As(&candidateBrowser)) || !candidateBrowser) continue;

        LONG_PTR candidateHwnd = 0;
        if (FAILED(candidateBrowser->get_HWND(&candidateHwnd))) continue;

        if (reinterpret_cast<HWND>(candidateHwnd) != hwndCabinet) continue;

        if (hwndActiveTab) {
            Microsoft::WRL::ComPtr<IServiceProvider> spSP;
            if (SUCCEEDED(candidateBrowser.As(&spSP)) && spSP) {
                Microsoft::WRL::ComPtr<IShellBrowser> spShellBrowser;
                if (SUCCEEDED(spSP->QueryService(SID_STopLevelBrowser, IID_PPV_ARGS(&spShellBrowser))) && spShellBrowser) {
                    HWND hwndTab = NULL;
                    if (SUCCEEDED(spShellBrowser->GetWindow(&hwndTab)) && hwndTab == hwndActiveTab) {
                        targetBrowser = candidateBrowser;
                        break;
                    }
                }
            }
        }

        if (!fallbackBrowser) {
            fallbackBrowser = candidateBrowser;
        }
    }

    return targetBrowser ? targetBrowser : fallbackBrowser;
}
