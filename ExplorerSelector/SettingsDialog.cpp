#include "SettingsDialog.h"
#include "../Version.h"
#include <QSettings>
#include <QCoreApplication>
#include <QDesktopServices>
#include <QDir>
#include <QFile>
#include <QFileInfo>
#include <QJsonDocument>
#include <QJsonObject>
#include <QKeySequence>
#include <QMessageBox>
#include <QNetworkAccessManager>
#include <QNetworkReply>
#include <QNetworkRequest>
#include <QProcess>
#include <QTextStream>
#include <QUrl>
#include <QVersionNumber>

#ifdef Q_OS_WIN
#include <windows.h>
#endif

SettingsDialog::SettingsDialog(QWidget *parent)
    : QDialog(parent)
    , ui(new Ui::SettingsDialog())
{
    ui->setupUi(this);
    ui->lblVersion->setText(tr("Explorer Selector %1").arg(QCoreApplication::applicationVersion()));

    QSettings settings("ExplorerSelector", "ExplorerSelector");
    
    // Load Hotkey
    QString hotkeyStr = settings.value("GlobalHotkey", "Ctrl+F3").toString();
    ui->keySequenceEdit->setKeySequence(QKeySequence::fromString(hotkeyStr));

    // Handle Hotkey Disable (GroupBox checkable)
    if (hotkeyStr.isEmpty()) {
        ui->groupBox->setChecked(false);
    } else {
        ui->groupBox->setChecked(true);
    }

    connect(ui->groupBox, &QGroupBox::toggled, this, [this](bool checked) {
        if (checked && ui->keySequenceEdit->keySequence().isEmpty()) {
            // Restore default if re-enabled and empty
            ui->keySequenceEdit->setKeySequence(QKeySequence("Ctrl+F3"));
        }
    });

    // Load Language
    ui->cmbLanguage->addItem(tr("System Default"), "");
    ui->cmbLanguage->addItem("English", "en_US"); // Source language

    QDir translationsDir(QCoreApplication::applicationDirPath());
    if (translationsDir.cd("translations")) {
        QStringList fileNames = translationsDir.entryList(QStringList() << "explorerselector_*.qm", QDir::Files);
        for (const QString &fileName : fileNames) {
            // Extract locale from filename: explorerselector_zh_TW.qm -> zh_TW
            QString localeStr = fileName.mid(17); // Length of "explorerselector_"
            localeStr.chop(3); // Remove ".qm"

            if (localeStr.compare("en_US", Qt::CaseInsensitive) == 0) continue; // Already added

            QLocale locale(localeStr);
            QString label = locale.nativeLanguageName();
            if (label.isEmpty()) label = localeStr;
            
            // Capitalize first letter
            if (!label.isEmpty()) label[0] = label[0].toUpper();

            ui->cmbLanguage->addItem(label, localeStr);
        }
    }

    QString currentLang = settings.value("Language", "").toString();
    int index = ui->cmbLanguage->findData(currentLang);
    if (index != -1) {
        ui->cmbLanguage->setCurrentIndex(index);
    }

    // Load AutoStart
    bool autoStart = settings.value("AutoStart", false).toBool();
    ui->chkAutoStart->setChecked(autoStart);

    // Load History Size
    int historySize = settings.value("HistorySize", 10).toInt();
    ui->sbHistorySize->setValue(historySize);

    // Set focus to project link
    ui->lblProjectLink->setFocusPolicy(Qt::StrongFocus);
    ui->lblProjectLink->setTextInteractionFlags(ui->lblProjectLink->textInteractionFlags() | Qt::LinksAccessibleByKeyboard | Qt::TextSelectableByKeyboard);
    QWidget::setTabOrder(ui->lblProjectLink, ui->keySequenceEdit);
    ui->lblProjectLink->setFocus();

    // Connect About Qt button
    connect(ui->btnAboutQt, &QPushButton::clicked, this, [this]() {
        QMessageBox::aboutQt(this);
    });

    m_networkManager = new QNetworkAccessManager(this);
    connect(ui->btnCheckUpdate, &QPushButton::clicked, this, &SettingsDialog::onCheckUpdateClicked);

    // Make window non-resizable
    layout()->setSizeConstraint(QLayout::SetFixedSize);
}

SettingsDialog::~SettingsDialog()
{
    delete ui;
}

void SettingsDialog::accept()
{
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    
    QString newHotkey;
    if (!ui->groupBox->isChecked()) {
        newHotkey = "";
    } else {
        newHotkey = ui->keySequenceEdit->keySequence().toString();
    }

    bool newAutoStart = ui->chkAutoStart->isChecked();
    
    QString oldLang = settings.value("Language", "").toString();
    QString newLang = ui->cmbLanguage->currentData().toString();
    
    int newHistorySize = ui->sbHistorySize->value();

    settings.setValue("GlobalHotkey", newHotkey);
    settings.setValue("AutoStart", newAutoStart);
    settings.setValue("Language", newLang);
    settings.setValue("HistorySize", newHistorySize);

    applyAutoStart(newAutoStart);

    if (oldLang != newLang) {
        auto ret = QMessageBox::question(this, tr("Language Changed"), 
            tr("Language change requires a restart to take effect.\nDo you want to restart now?"),
            QMessageBox::Yes | QMessageBox::No, QMessageBox::Yes);
        
        if (ret == QMessageBox::Yes) {
            QProcess::startDetached(resolveStableExecutablePath(), QStringList());
            QCoreApplication::quit();
            return;
        }
    }

    QDialog::accept();
}

void SettingsDialog::on_btnClearHistory_clicked()
{
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    settings.remove("SearchHistory");
    QMessageBox::information(this, tr("History Cleared"), tr("Search history has been cleared."));
}

QString SettingsDialog::resolveStableExecutablePath()
{
    const QString exePath = QCoreApplication::applicationFilePath();
    const QFileInfo exeInfo(exePath);
    const QString exeName = exeInfo.fileName();

    QDir parentDir = exeInfo.dir();
    if (parentDir.cdUp()) {
        const QFileInfo currentExe(parentDir.filePath(QStringLiteral("current/") + exeName));
        if (currentExe.exists()) {
            const QString currentCanonical = currentExe.canonicalFilePath();
            const QString exeCanonical = exeInfo.canonicalFilePath();
            if (!currentCanonical.isEmpty() &&
                currentCanonical.compare(exeCanonical, Qt::CaseInsensitive) == 0) {
                return QDir::toNativeSeparators(QDir::cleanPath(currentExe.absoluteFilePath()));
            }
        }
    }

    return QDir::toNativeSeparators(QDir::cleanPath(exePath));
}

bool SettingsDialog::isScoopInstall()
{
    const QFileInfo stableExe(resolveStableExecutablePath());
    const QDir appDir = stableExe.dir();
    return appDir.dirName().compare(QStringLiteral("current"), Qt::CaseInsensitive) == 0 &&
           QFileInfo::exists(appDir.filePath(QStringLiteral("install.json"))) &&
           QFileInfo::exists(appDir.filePath(QStringLiteral("manifest.json")));
}

void SettingsDialog::onCheckUpdateClicked()
{
    ui->btnCheckUpdate->setEnabled(false);
    ui->btnCheckUpdate->setText(tr("Checking..."));

    QNetworkRequest request(QUrl(QStringLiteral("https://raw.githubusercontent.com/KHeresy/HeresyApps/main/bucket/explorer-selector.json")));
    request.setAttribute(QNetworkRequest::RedirectPolicyAttribute, QNetworkRequest::NoLessSafeRedirectPolicy);
    request.setTransferTimeout(15000);
    request.setHeader(QNetworkRequest::UserAgentHeader,
                      QStringLiteral("ExplorerSelector/%1").arg(QCoreApplication::applicationVersion()));

    QNetworkReply* reply = m_networkManager->get(request);
    connect(reply, &QNetworkReply::finished, this, [this, reply]() {
        reply->deleteLater();
        ui->btnCheckUpdate->setEnabled(true);
        ui->btnCheckUpdate->setText(tr("Check for Updates (Scoop)"));

        if (reply->error() != QNetworkReply::NoError) {
            QMessageBox::warning(this, tr("Update Check Failed"),
                tr("Could not check for updates:\n%1").arg(reply->errorString()));
            return;
        }

        const QJsonDocument doc = QJsonDocument::fromJson(reply->readAll());
        const QString remoteVersion = doc.isObject()
            ? doc.object().value(QStringLiteral("version")).toString().trimmed()
            : QString();

        if (remoteVersion.isEmpty()) {
            QMessageBox::warning(this, tr("Update Check Failed"),
                tr("Invalid update manifest received."));
            return;
        }

        const QString currentVersion = QCoreApplication::applicationVersion();
        const QVersionNumber remoteVer = QVersionNumber::fromString(remoteVersion);
        const QVersionNumber currentVer = QVersionNumber::fromString(currentVersion);

        if (remoteVer <= currentVer) {
            QMessageBox::information(this, tr("No Updates Available"),
                tr("You are already using the latest version (%1).").arg(currentVersion));
            return;
        }

        if (!isScoopInstall()) {
            const auto ret = QMessageBox::question(this, tr("Update Available"),
                tr("A new version %1 is available (current: %2).\n\nOpen the GitHub Releases page to download it?")
                    .arg(remoteVersion, currentVersion),
                QMessageBox::Yes | QMessageBox::No, QMessageBox::Yes);
            if (ret == QMessageBox::Yes) {
                QDesktopServices::openUrl(QUrl(QStringLiteral("https://github.com/KHeresy/WindowsExplorerSelector/releases")));
            }
            return;
        }

        const auto ret = QMessageBox::question(this, tr("Update Available"),
            tr("A new version %1 is available (current: %2).\n\nClose Explorer Selector and update via Scoop now?\nThe application will restart automatically after updating.")
                .arg(remoteVersion, currentVersion),
            QMessageBox::Yes | QMessageBox::No, QMessageBox::Yes);

        if (ret == QMessageBox::Yes) {
            if (!launchScoopUpdater()) {
                QMessageBox::warning(this, tr("Update Failed"),
                    tr("Failed to start the Scoop update script."));
                return;
            }
            done(QDialog::Rejected);
            QCoreApplication::quit();
        }
    });
}

bool SettingsDialog::launchScoopUpdater() const
{
    const QString scriptPath = QDir::toNativeSeparators(
        QDir(QDir::tempPath()).filePath(QStringLiteral("explorer-selector-scoop-update.ps1")));

    QFile scriptFile(scriptPath);
    if (!scriptFile.open(QIODevice::WriteOnly | QIODevice::Truncate | QIODevice::Text)) {
        return false;
    }

    QTextStream out(&scriptFile);
    out.setEncoding(QStringConverter::Utf8);
    out.setGenerateByteOrderMark(true);
    out << "param(\n"
           "    [int]$OldPid,\n"
           "    [string]$CurrentExe\n"
           ")\n"
           "$Host.UI.RawUI.WindowTitle = 'Explorer Selector - Scoop Update'\n"
           "$ErrorActionPreference = 'Stop'\n"
           "try {\n"
           "    Write-Host 'Waiting for Explorer Selector to exit...' -ForegroundColor Cyan\n"
           "    if ($OldPid -gt 0) {\n"
           "        try { Wait-Process -Id $OldPid -Timeout 10 -ErrorAction SilentlyContinue } catch {}\n"
           "    }\n"
           "    $deadline = (Get-Date).AddSeconds(5)\n"
           "    while ((Get-Process -Name 'ExplorerSelector' -ErrorAction SilentlyContinue) -and (Get-Date) -lt $deadline) {\n"
           "        Start-Sleep -Milliseconds 200\n"
           "    }\n"
           "    if (Get-Process -Name 'ExplorerSelector' -ErrorAction SilentlyContinue) {\n"
           "        throw 'Explorer Selector is still running. Please close all instances and try again.'\n"
           "    }\n"
           "    $scoopCmd = Get-Command scoop -ErrorAction SilentlyContinue\n"
           "    if (-not $scoopCmd) {\n"
           "        $shimDir = Join-Path $env:USERPROFILE 'scoop\\shims'\n"
           "        if (Test-Path $shimDir) { $env:PATH = \"$shimDir;$env:PATH\" }\n"
           "    }\n"
           "    Write-Host 'Updating Scoop buckets...' -ForegroundColor Cyan\n"
           "    scoop update\n"
           "    Write-Host 'Updating explorer-selector...' -ForegroundColor Cyan\n"
           "    scoop update explorer-selector\n"
           "    if ($LASTEXITCODE -ne 0) {\n"
           "        throw \"scoop update exited with code $LASTEXITCODE\"\n"
           "    }\n"
           "    Write-Host 'Update completed! Restarting Explorer Selector...' -ForegroundColor Green\n"
           "    if (Test-Path $CurrentExe) {\n"
           "        Start-Process -FilePath $CurrentExe\n"
           "    }\n"
           "    Start-Sleep -Seconds 2\n"
           "}\n"
           "catch {\n"
           "    Write-Host \"`nUpdate failed: $_\" -ForegroundColor Red\n"
           "    if (Test-Path $CurrentExe) {\n"
           "        Write-Host 'Restarting existing Explorer Selector...' -ForegroundColor Yellow\n"
           "        Start-Process -FilePath $CurrentExe\n"
           "    }\n"
           "    Read-Host 'Press Enter to close this window'\n"
           "}\n"
           "finally {\n"
           "    Remove-Item -LiteralPath $PSCommandPath -Force -ErrorAction SilentlyContinue\n"
           "}\n";
    scriptFile.close();

    const QStringList args = {
        QStringLiteral("-NoProfile"),
        QStringLiteral("-ExecutionPolicy"), QStringLiteral("Bypass"),
        QStringLiteral("-File"), scriptPath,
        QStringLiteral("-OldPid"), QString::number(QCoreApplication::applicationPid()),
        QStringLiteral("-CurrentExe"), resolveStableExecutablePath()
    };

    return QProcess::startDetached(QStringLiteral("powershell.exe"), args);
}

void SettingsDialog::applyAutoStart(bool enable)
{
#ifdef Q_OS_WIN
    QSettings bootSettings("HKEY_CURRENT_USER\\Software\\Microsoft\\Windows\\CurrentVersion\\Run", QSettings::NativeFormat);
    QString appPath = resolveStableExecutablePath();
    if (enable) {
        bootSettings.setValue("ExplorerSelector", "\"" + appPath + "\"");
    } else {
        bootSettings.remove("ExplorerSelector");
    }
#else
    Q_UNUSED(enable);
#endif
}

void SettingsDialog::syncAutoStartPath()
{
#ifdef Q_OS_WIN
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    if (!settings.value("AutoStart", false).toBool()) {
        return;
    }

    QSettings bootSettings("HKEY_CURRENT_USER\\Software\\Microsoft\\Windows\\CurrentVersion\\Run", QSettings::NativeFormat);
    const QString existingValue = bootSettings.value("ExplorerSelector").toString().trimmed();
    const QString desiredPath = resolveStableExecutablePath();
    const QString desiredValue = "\"" + desiredPath + "\"";

    if (existingValue.compare(desiredValue, Qt::CaseInsensitive) == 0) {
        return;
    }

    QString existingPath = existingValue;
    if (existingPath.startsWith('"')) {
        const int endQuote = existingPath.indexOf('"', 1);
        if (endQuote > 1) {
            existingPath = existingPath.mid(1, endQuote - 1);
        }
    }

    const QFileInfo existingInfo(existingPath);
    const QFileInfo desiredInfo(desiredPath);

    const bool missingTarget = existingPath.isEmpty() || !existingInfo.exists();
    const bool sameCanonicalTarget = existingInfo.exists() &&
        !existingInfo.canonicalFilePath().isEmpty() &&
        existingInfo.canonicalFilePath().compare(desiredInfo.canonicalFilePath(), Qt::CaseInsensitive) == 0;

    if (missingTarget || sameCanonicalTarget) {
        bootSettings.setValue("ExplorerSelector", desiredValue);
    }
#endif
}

QKeySequence SettingsDialog::getHotkey()
{
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    return QKeySequence::fromString(settings.value("GlobalHotkey", "Ctrl+F3").toString());
}