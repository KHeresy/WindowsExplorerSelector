#include "QExplorerFinder.h"
#include "../Version.h"
#include "SettingsDialog.h"
#include "ExplorerUtils.h"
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

    HRESULT initResult = CoInitialize(NULL);
    if (FAILED(initResult)) {
        return QString();
    }

    QString foundPath;
    ComPtr<IShellWindows> spShellWindows;
    HRESULT hr = CoCreateInstance(CLSID_ShellWindows, NULL, CLSCTX_LOCAL_SERVER,
                                  IID_PPV_ARGS(&spShellWindows));
    if (SUCCEEDED(hr) && spShellWindows) {
        ComPtr<IWebBrowser2> spBrowser;

        // Try up to 3 attempts with brief delays in case Explorer is still updating
        for (int attempt = 0; attempt < 3 && !spBrowser; ++attempt) {
            spBrowser = FindActiveBrowserForWindow(spShellWindows.Get(), hwnd);
            if (!spBrowser && attempt < 2) {
                Sleep(100);
            }
        }

        if (spBrowser) {
            ComPtr<IDispatch> spDispDoc;
            ComPtr<IShellFolderViewDual> spView;
            if (SUCCEEDED(spBrowser->get_Document(&spDispDoc)) && spDispDoc) {
                if (SUCCEEDED(spDispDoc.As(&spView)) && spView) {
                    ComPtr<Folder> spFolder;
                    ComPtr<Folder2> spFolder2;
                    ComPtr<FolderItem> spFolderSelf;
                    BSTR path = nullptr;
                    if (SUCCEEDED(spView->get_Folder(&spFolder)) && spFolder) {
                        if (SUCCEEDED(spFolder.As(&spFolder2)) && spFolder2) {
                            if (SUCCEEDED(spFolder2->get_Self(&spFolderSelf)) && spFolderSelf) {
                                if (SUCCEEDED(spFolderSelf->get_Path(&path)) && path) {
                                    foundPath = QString::fromWCharArray(path);
                                    SysFreeString(path);
                                }
                            }
                        }
                    }
                }
            }
        }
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

static constexpr char kIpcServerName[] = "ExplorerSelectorServer";
static constexpr char kExitCommand[] = "\x01EXIT";

int main(int argc, char *argv[])
{
    QApplication app(argc, argv);
    app.setApplicationVersion(EXPLORER_SELECTOR_VERSION_STRING);
    app.setQuitOnLastWindowClosed(false);

    const QStringList args = QCoreApplication::arguments();
    const QString serverName = QString::fromLatin1(kIpcServerName);
    if (args.contains(QStringLiteral("--exit"), Qt::CaseInsensitive)) {
        QLocalSocket socket;
        socket.connectToServer(serverName);
        if (socket.waitForConnected(500)) {
            socket.write(kExitCommand);
            socket.flush();
            socket.waitForBytesWritten(1000);
            socket.waitForDisconnected(3000);
        }
        return 0;
    }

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

    QLocalSocket socket;
    socket.connectToServer(serverName);
    if (socket.waitForConnected(500)) {
        if (args.count() > 1) {
            socket.write(args[1].toUtf8());
            socket.waitForBytesWritten(1000);
        } else {
            QString path = GetActiveExplorerPath();
            if (!path.isEmpty()) {
                socket.write(path.toUtf8());
                socket.waitForBytesWritten(1000);
            }
        }
        return 0;
    }

    QLocalServer server;
    if (!server.listen(serverName)) {
        server.removeServer(serverName);
        server.listen(serverName);
    }

    QObject::connect(&server, &QLocalServer::newConnection, [&server, &app]() {
        QLocalSocket* clientConnection = server.nextPendingConnection();
        QObject::connect(clientConnection, &QLocalSocket::readyRead, [clientConnection, &app]() {
            QByteArray data = clientConnection->readAll();
            if (data == kExitCommand) {
                clientConnection->disconnectFromServer();
                app.quit();
                return;
            }
            QString path = QString::fromUtf8(data);
            if (!path.isEmpty()) {
                openWindow(path);
            }
        });
        QObject::connect(clientConnection, &QLocalSocket::disconnected, clientConnection, &QLocalSocket::deleteLater);
    });

    SettingsDialog::syncAutoStartPath();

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
    QObject::connect(&app, &QCoreApplication::aboutToQuit, [&trayIcon, &server]() {
        trayIcon.hide();
        server.close();
    });
    
    trayIcon.setContextMenu(&trayMenu);
    trayIcon.show();

    if (args.count() > 1) {
        openWindow(args[1]);
    }

    return app.exec();
}