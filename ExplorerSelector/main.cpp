#include "QExplorerFinder.h"
#include "../Version.h"
#include "SettingsDialog.h"
#include <QtWidgets/QApplication>
#include <QtNetwork/QLocalServer>
#include <QtNetwork/QLocalSocket>
#include <QtWidgets/QSystemTrayIcon>
#include <QtWidgets/QMenu>
#include <QtGui/QIcon>
#include <QAbstractNativeEventFilter>
#include <QKeySequence>
#include <QSettings>
#include <QTranslator>
#include <QLocale>
#include <QLibraryInfo>

#include <windows.h>
#include <shlobj.h>
#include <shlwapi.h>
#include <exdisp.h>
#include <servprov.h>
#include <wrl/client.h>

#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "user32.lib")
#pragma comment(lib, "ole32.lib")
#pragma comment(lib, "oleaut32.lib")

using namespace Microsoft::WRL;

void openWindow(const QString& path) {
    QExplorerFinder* window = new QExplorerFinder();
    window->setAttribute(Qt::WA_DeleteOnClose);
    window->setTargetPath(path);
    window->setWindowTitle(QObject::tr("Finding in: ") + path);
    
    // Always show the window first
    window->show();
    
    // Force window to foreground mechanism
    HWND hwnd = (HWND)window->winId();
    DWORD foregroundThread = GetWindowThreadProcessId(GetForegroundWindow(), NULL);
    DWORD appThread = GetCurrentThreadId();

    if (foregroundThread != appThread) {
        AttachThreadInput(foregroundThread, appThread, TRUE);
        SetForegroundWindow(hwnd);
        SetFocus(hwnd);
        AttachThreadInput(foregroundThread, appThread, FALSE);
    }
    
    window->raise();
    window->activateWindow();
}

QString GetActiveExplorerPath() {
    HWND hwnd = GetForegroundWindow();
    if (!hwnd) {
        return QString();
    }

    wchar_t className[256];
    if (!GetClassNameW(hwnd, className, 256)) {
        return QString();
    }
    if (wcscmp(className, L"CabinetWClass") != 0 && wcscmp(className, L"ExploreWClass") != 0) {
        return QString();
    }

    DWORD processId = 0;
    DWORD threadId = GetWindowThreadProcessId(hwnd, &processId);
    GUITHREADINFO guiInfo = { sizeof(guiInfo) };
    GetGUIThreadInfo(threadId, &guiInfo);
    HWND hwndFocus = guiInfo.hwndFocus;

    HRESULT initResult = CoInitialize(NULL);
    if (FAILED(initResult)) {
        return QString();
    }

    QString foundPath;
    ComPtr<IShellWindows> spShellWindows;
    HRESULT hr = CoCreateInstance(CLSID_ShellWindows, NULL, CLSCTX_LOCAL_SERVER,
                                  IID_PPV_ARGS(&spShellWindows));
    if (SUCCEEDED(hr) && spShellWindows) {
        ComPtr<IDispatch> spDisp;
        VARIANT location;
        VariantInit(&location);
        location.vt = VT_I4;
        location.lVal = static_cast<LONG>(reinterpret_cast<LONG_PTR>(hwnd));
        VARIANT rootLocation;
        VariantInit(&rootLocation);

        long browserHwnd = 0;
        for (int attempt = 0; attempt < 3 && !spDisp; ++attempt) {
            hr = spShellWindows->FindWindowSW(&location, &rootLocation, SWC_BROWSER, &browserHwnd,
                                              SWFO_NEEDDISPATCH, &spDisp);
            if (!spDisp && attempt < 2) Sleep(100);
        }
        VariantClear(&location);
        VariantClear(&rootLocation);

        if (!spDisp) {
            long count = 0;
            HRESULT enumResult = spShellWindows->get_Count(&count);

            for (long i = 0; i < count && !spDisp; ++i) {
                VARIANT index;
                VariantInit(&index);
                index.vt = VT_I4;
                index.lVal = i;

                ComPtr<IDispatch> candidate;
                HRESULT itemResult = spShellWindows->Item(index, &candidate);
                VariantClear(&index);
                if (FAILED(itemResult) || !candidate) {
                    continue;
                }

                ComPtr<IWebBrowser2> candidateBrowser;
                HRESULT queryResult = candidate.As(&candidateBrowser);
                LONG_PTR candidateHwnd = 0;
                if (SUCCEEDED(queryResult) && candidateBrowser) {
                    queryResult = candidateBrowser->get_HWND(&candidateHwnd);
                } else if (SUCCEEDED(queryResult)) {
                    queryResult = E_POINTER;
                }
                if (SUCCEEDED(queryResult) && reinterpret_cast<HWND>(candidateHwnd) == hwnd) {
                    spDisp = candidate;
                }
            }
        }

        ComPtr<IWebBrowser2> spBrowser;
        LONG_PTR browserWindow = 0;
        if (!spDisp) {
        } else if (FAILED(hr = spDisp.As(&spBrowser)) || !spBrowser) {
            if (SUCCEEDED(hr)) hr = E_POINTER;
        } else if (FAILED(hr = spBrowser->get_HWND(&browserWindow))) {
        } else if (reinterpret_cast<HWND>(browserWindow) != hwnd) {
        } else {
            ComPtr<IDispatch> spDispDoc;
            ComPtr<IShellFolderViewDual> spView;
            if (FAILED(hr = spBrowser->get_Document(&spDispDoc))) {
            } else if (FAILED(hr = spDispDoc.As(&spView))) {
            } else {
                BOOL visible = FALSE;
                BOOL focused = FALSE;
                ComPtr<IServiceProvider> spServiceProvider;
                ComPtr<IShellBrowser> spShellBrowser;
                ComPtr<IShellView> spShellView;
                HWND hwndView = NULL;
                hr = spBrowser.As(&spServiceProvider);
                if (SUCCEEDED(hr)) {
                    hr = spServiceProvider->QueryService(SID_STopLevelBrowser,
                                                         IID_IShellBrowser, &spShellBrowser);
                }
                if (SUCCEEDED(hr)) {
                    hr = spShellBrowser->QueryActiveShellView(&spShellView);
                }
                if (SUCCEEDED(hr)) {
                    hr = spShellView->GetWindow(&hwndView);
                }
                if (SUCCEEDED(hr)) {
                    visible = IsWindowVisible(hwndView);
                    focused = hwndFocus && (hwndFocus == hwndView || IsChild(hwndView, hwndFocus));
                } else {
                }

                if (focused || visible) {
                    ComPtr<Folder> spFolder;
                    ComPtr<Folder2> spFolder2;
                    ComPtr<FolderItem> spFolderSelf;
                    BSTR path = nullptr;
                    hr = spView->get_Folder(&spFolder);
                    if (SUCCEEDED(hr)) hr = spFolder.As(&spFolder2);
                    if (SUCCEEDED(hr)) hr = spFolder2->get_Self(&spFolderSelf);
                    if (SUCCEEDED(hr)) hr = spFolderSelf->get_Path(&path);
                    if (SUCCEEDED(hr)) {
                        foundPath = QString::fromWCharArray(path);
                        SysFreeString(path);
                    } else {
                    }
                } else {
                }
            }
        }
    } else {
    }

    CoUninitialize();
    return foundPath;
}

class ExplorerHotkeyFilter : public QAbstractNativeEventFilter {
public:
    ExplorerHotkeyFilter() {
        updateHotkey();
    }
    ~ExplorerHotkeyFilter() {
        UnregisterHotKey(NULL, 8888);
    }

    void updateHotkey() {
        UnregisterHotKey(NULL, 8888);
        QKeySequence seq = SettingsDialog::getHotkey();
        if (seq.isEmpty()) return;

        UINT modifiers = 0;
        UINT vk = 0;

        // Simple mapping for QKeySequence to Windows Hotkey
        // Note: For a robust implementation, use a more complete mapper.
        if (seq[0].toCombined() & Qt::ControlModifier) modifiers |= MOD_CONTROL;
        if (seq[0].toCombined() & Qt::AltModifier) modifiers |= MOD_ALT;
        if (seq[0].toCombined() & Qt::ShiftModifier) modifiers |= MOD_SHIFT;
        if (seq[0].toCombined() & Qt::MetaModifier) modifiers |= MOD_WIN;

        // Extract key. Qt key codes for letters are same as ASCII/VK
        int qtKey = seq[0].toCombined() & 0x01FFFFFF;
        if (qtKey >= Qt::Key_F1 && qtKey <= Qt::Key_F12) {
            vk = VK_F1 + (qtKey - Qt::Key_F1);
        } else if (qtKey >= 'A' && qtKey <= 'Z') {
            vk = qtKey;
        } else if (qtKey >= '0' && qtKey <= '9') {
            vk = qtKey;
        } else {
            // Fallback for some common keys
            switch(qtKey) {
                case Qt::Key_Space: vk = VK_SPACE; break;
                case Qt::Key_Return: vk = VK_RETURN; break;
                case Qt::Key_Escape: vk = VK_ESCAPE; break;
                default: vk = qtKey; break;
            }
        }

        RegisterHotKey(NULL, 8888, modifiers, vk);
    }

    bool nativeEventFilter(const QByteArray &eventType, void *message, qintptr *result) override {
        Q_UNUSED(result);
        if (eventType == "windows_generic_MSG") {
            MSG* msg = static_cast<MSG*>(message);
            if (msg->message == WM_HOTKEY && msg->wParam == 8888) {
                QString path = GetActiveExplorerPath();
                if (!path.isEmpty()) {
                    openWindow(path);
                }
                return true;
            }
        }
        return false;
    }
};

int main(int argc, char *argv[])
{
    QApplication app(argc, argv);
    app.setApplicationVersion(EXPLORER_SELECTOR_VERSION_STRING);
    app.setQuitOnLastWindowClosed(false);

    QSettings settings("ExplorerSelector", "ExplorerSelector");
    QString lang = settings.value("Language", "").toString();

    QTranslator translator;
    bool loaded = false;
    // Define the path to external translations
    QString translationsPath = QCoreApplication::applicationDirPath() + "/translations";

    if (lang.isEmpty()) {
        loaded = translator.load(QLocale::system(), "explorerselector", "_", translationsPath);
    } else {
        loaded = translator.load("explorerselector_" + lang, translationsPath);
    }

    if (loaded) {
        app.installTranslator(&translator);
    }

    // Load Qt standard translations (for dialogs like QColorDialog, QMessageBox, etc.)
    QTranslator qtTranslator;
    bool qtLoaded = false;
    
    // Qt translations usually follow "qt_<lang>.qm" pattern
    if (lang.isEmpty()) {
        // Try system locale
        qtLoaded = qtTranslator.load(QLocale::system(), "qt", "_", translationsPath);
    } else {
        qtLoaded = qtTranslator.load("qt_" + lang, translationsPath);
    }
    
    if (qtLoaded) {
        app.installTranslator(&qtTranslator);
    }

    QString serverName = "ExplorerSelectorServer";
    QLocalSocket socket;
    socket.connectToServer(serverName);
    if (socket.waitForConnected(500)) {
        QStringList args = QCoreApplication::arguments();
        if (args.count() > 1) {
            socket.write(args[1].toUtf8());
            socket.waitForBytesWritten(1000);
        }
        return 0;
    }

    QLocalServer server;
    if (!server.listen(serverName)) {
        server.removeServer(serverName);
        server.listen(serverName);
    }

    QObject::connect(&server, &QLocalServer::newConnection, [&server]() {
        QLocalSocket* clientConnection = server.nextPendingConnection();
        QObject::connect(clientConnection, &QLocalSocket::readyRead, [clientConnection]() {
            QByteArray data = clientConnection->readAll();
            QString path = QString::fromUtf8(data);
            if (!path.isEmpty()) {
                openWindow(path);
            }
        });
        QObject::connect(clientConnection, &QLocalSocket::disconnected, clientConnection, &QLocalSocket::deleteLater);
    });

    ExplorerHotkeyFilter hotkeyFilter;
    app.installNativeEventFilter(&hotkeyFilter);

    QSystemTrayIcon trayIcon(QIcon(":/QExplorerFinder/app_icon.png"), &app);
    trayIcon.setToolTip(QObject::tr("Explorer Selector"));
    
    QMenu trayMenu;
    QAction* settingsAction = trayMenu.addAction(QObject::tr("Settings..."));
    
    auto openSettings = [&hotkeyFilter]() {
        SettingsDialog dlg;
        if (dlg.exec() == QDialog::Accepted) {
            hotkeyFilter.updateHotkey();
        }
    };

    QObject::connect(settingsAction, &QAction::triggered, openSettings);
    QObject::connect(&trayIcon, &QSystemTrayIcon::activated, [&](QSystemTrayIcon::ActivationReason reason) {
        if (reason == QSystemTrayIcon::DoubleClick) {
            openSettings();
        }
    });

    trayMenu.addSeparator();
    QAction* exitAction = trayMenu.addAction(QObject::tr("Exit"));
    QObject::connect(exitAction, &QAction::triggered, &app, &QApplication::quit);
    
    trayIcon.setContextMenu(&trayMenu);
    trayIcon.show();

    QStringList args = QCoreApplication::arguments();
    if (args.count() > 1) {
        openWindow(args[1]);
    }

    return app.exec();
}