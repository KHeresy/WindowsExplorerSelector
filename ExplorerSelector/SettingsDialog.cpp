#include "SettingsDialog.h"
#include "../Version.h"
#include <QSettings>
#include <QCheckBox>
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
#include <QProgressDialog>
#include <QTextStream>
#include <QUrl>
#include <QVersionNumber>
#include <memory>

#ifdef Q_OS_WIN
#include <windows.h>
#include <shellapi.h>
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
    ui->btnCheckUpdate->setText(checkUpdateButtonText());
    connect(ui->btnCheckUpdate, &QPushButton::clicked, this, &SettingsDialog::onCheckUpdateClicked);

    // Make window non-resizable
    layout()->setSizeConstraint(QLayout::SetFixedSize);
}

SettingsDialog::~SettingsDialog()
{
    if (m_scoopProgressDialog) {
        disconnect(m_scoopProgressDialog, nullptr, this, nullptr);
        m_scoopProgressDialog->close();
        m_scoopProgressDialog->deleteLater();
        m_scoopProgressDialog = nullptr;
    }
    if (m_scoopProcess) {
        disconnect(m_scoopProcess, nullptr, this, nullptr);
        if (m_scoopProcess->state() != QProcess::NotRunning) {
            m_scoopProcess->kill();
            m_scoopProcess->waitForFinished(1000);
        }
        m_scoopProcess = nullptr;
    }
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
        const QFileInfo currentDirInfo(parentDir.filePath(QStringLiteral("current")));
        const QFileInfo currentExe(parentDir.filePath(QStringLiteral("current/") + exeName));
        if (currentExe.exists()) {
            const QString currentCanonical = QDir::cleanPath(currentExe.canonicalFilePath());
            const QString exeCanonical = QDir::cleanPath(exeInfo.canonicalFilePath());
            const bool sameFile = !currentCanonical.isEmpty() &&
                currentCanonical.compare(exeCanonical, Qt::CaseInsensitive) == 0;

            const QString exeDirAbs = QDir::cleanPath(exeInfo.absolutePath());
            const QString exeDirCanonical = QDir::cleanPath(exeInfo.dir().canonicalPath());
            const QString junctionTarget = QDir::cleanPath(currentDirInfo.junctionTarget());
            const QString currentDirCanonical = QDir::cleanPath(currentDirInfo.canonicalFilePath());

            const bool matchesTarget = !junctionTarget.isEmpty() &&
                (junctionTarget.compare(exeDirAbs, Qt::CaseInsensitive) == 0 ||
                 junctionTarget.compare(exeDirCanonical, Qt::CaseInsensitive) == 0);
            const bool matchesCurrentCanonical = !currentDirCanonical.isEmpty() &&
                (currentDirCanonical.compare(exeDirAbs, Qt::CaseInsensitive) == 0 ||
                 currentDirCanonical.compare(exeDirCanonical, Qt::CaseInsensitive) == 0);

            if (sameFile || matchesTarget || matchesCurrentCanonical) {
                return QDir::toNativeSeparators(QDir::cleanPath(currentExe.absoluteFilePath()));
            }
        }
    }

    return QDir::toNativeSeparators(QDir::cleanPath(exePath));
}

bool SettingsDialog::isScoopInstall()
{
    const QDir appDir(QCoreApplication::applicationDirPath());
    const bool hasNewMetadata =
        QFileInfo::exists(appDir.filePath(QStringLiteral("scoop-install.json"))) &&
        QFileInfo::exists(appDir.filePath(QStringLiteral("scoop-manifest.json")));
    const bool hasLegacyMetadata =
        QFileInfo::exists(appDir.filePath(QStringLiteral("install.json"))) &&
        QFileInfo::exists(appDir.filePath(QStringLiteral("manifest.json")));
    return hasNewMetadata || hasLegacyMetadata;
}

void SettingsDialog::onCheckUpdateClicked()
{
    if (!isScoopInstall()) {
        fetchUpdateManifest(false);
        return;
    }

    QSettings settings("ExplorerSelector", "ExplorerSelector");
    const QString pref = settings.value("ScoopUpdateBeforeCheck").toString().toLower();
    if (pref == QLatin1String("yes")) {
        runScoopUpdateThenCheck();
        return;
    }
    if (pref == QLatin1String("no")) {
        fetchUpdateManifest(false);
        return;
    }

    QMessageBox msgBox(this);
    msgBox.setIcon(QMessageBox::Question);
    msgBox.setWindowTitle(tr("Check for Updates (Scoop)"));
    msgBox.setText(tr("Do you want to run \"scoop update\" to refresh Scoop buckets before checking for updates?"));
    msgBox.setStandardButtons(QMessageBox::Yes | QMessageBox::No | QMessageBox::Cancel);
    msgBox.setDefaultButton(QMessageBox::Yes);
    auto* dontAskCheckBox = new QCheckBox(tr("Don't ask again"), &msgBox);
    msgBox.setCheckBox(dontAskCheckBox);

    const int result = msgBox.exec();
    if (result == QMessageBox::Cancel) {
        return;
    }

    if (result == QMessageBox::Yes) {
        if (dontAskCheckBox->isChecked()) {
            settings.setValue("ScoopUpdateBeforeCheck", QStringLiteral("yes"));
        }
        runScoopUpdateThenCheck();
    } else if (result == QMessageBox::No) {
        if (dontAskCheckBox->isChecked()) {
            settings.setValue("ScoopUpdateBeforeCheck", QStringLiteral("no"));
        }
        fetchUpdateManifest(false);
    }
}

QString SettingsDialog::checkUpdateButtonText() const
{
    return isScoopInstall()
        ? tr("Check for Updates (Scoop)")
        : tr("Check for Updates");
}

void SettingsDialog::runScoopUpdateThenCheck()
{
    if (m_scoopProcess) {
        return;
    }

    ui->btnCheckUpdate->setEnabled(false);
    ui->btnCheckUpdate->setText(tr("Updating Scoop..."));

    auto* proc = new QProcess(this);
    m_scoopProcess = proc;

    auto canceledByUser = std::make_shared<bool>(false);

    auto closeProgressDialog = [this]() {
        if (m_scoopProgressDialog) {
            QProgressDialog* dlg = m_scoopProgressDialog;
            m_scoopProgressDialog = nullptr;
            disconnect(dlg, nullptr, this, nullptr);
            dlg->close();
            dlg->deleteLater();
        }
    };

    auto* progressDlg = new QProgressDialog(tr("Updating Scoop buckets, please wait..."), tr("Cancel"), 0, 0, this);
    progressDlg->setWindowTitle(tr("Updating Scoop"));
    progressDlg->setWindowModality(Qt::WindowModal);
    progressDlg->setMinimumDuration(0);
    progressDlg->setAutoClose(false);
    progressDlg->setAutoReset(false);
    m_scoopProgressDialog = progressDlg;

    connect(progressDlg, &QProgressDialog::canceled, this, [this, proc, canceledByUser, closeProgressDialog]() {
        if (*canceledByUser) {
            return;
        }
        *canceledByUser = true;
        closeProgressDialog();
        if (m_scoopProcess == proc) {
            m_scoopProcess = nullptr;
        }
        disconnect(proc, nullptr, this, nullptr);
        if (proc->state() != QProcess::NotRunning) {
            proc->kill();
        }
        proc->deleteLater();
        ui->btnCheckUpdate->setEnabled(true);
        ui->btnCheckUpdate->setText(checkUpdateButtonText());
    });

    progressDlg->show();

    const QString command = QStringLiteral(
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
        "$scoopCmd = Get-Command scoop -ErrorAction SilentlyContinue; "
        "if (-not $scoopCmd) { "
        "$shimDir = Join-Path $env:USERPROFILE 'scoop\\shims'; "
        "if (Test-Path $shimDir) { $env:PATH = \"$shimDir;$env:PATH\" } "
        "}; "
        "scoop update; "
        "exit $LASTEXITCODE"
    );

    connect(proc, &QProcess::errorOccurred, this, [this, proc, canceledByUser, closeProgressDialog](QProcess::ProcessError error) {
        if (error != QProcess::FailedToStart) {
            return;
        }
        const QString errMsg = proc->errorString();
        closeProgressDialog();
        if (m_scoopProcess == proc) {
            m_scoopProcess = nullptr;
        }
        proc->deleteLater();
        if (*canceledByUser) {
            return;
        }
        ui->btnCheckUpdate->setEnabled(true);
        ui->btnCheckUpdate->setText(checkUpdateButtonText());
        QMessageBox::warning(this, tr("Update Check Failed"),
            tr("Failed to run \"scoop update\":\n%1").arg(errMsg));
    });

    connect(proc, &QProcess::finished, this, [this, proc, canceledByUser, closeProgressDialog](int exitCode, QProcess::ExitStatus exitStatus) {
        const QString stdErr = QString::fromUtf8(proc->readAllStandardError()).trimmed();
        const QString stdOut = QString::fromUtf8(proc->readAllStandardOutput()).trimmed();
        closeProgressDialog();
        if (m_scoopProcess == proc) {
            m_scoopProcess = nullptr;
        }
        proc->deleteLater();
        if (*canceledByUser) {
            return;
        }

        if (exitStatus != QProcess::NormalExit || exitCode != 0) {
            ui->btnCheckUpdate->setEnabled(true);
            ui->btnCheckUpdate->setText(checkUpdateButtonText());
            const QString detail = !stdErr.isEmpty() ? stdErr : (!stdOut.isEmpty() ? stdOut : QString::number(exitCode));
            QMessageBox::warning(this, tr("Update Check Failed"),
                tr("Failed to run \"scoop update\":\n%1").arg(detail));
            return;
        }

        fetchUpdateManifest(true);
    });

    proc->start(QStringLiteral("powershell.exe"), {
        QStringLiteral("-NoProfile"),
        QStringLiteral("-ExecutionPolicy"), QStringLiteral("Bypass"),
        QStringLiteral("-Command"), command
    });
}

void SettingsDialog::fetchUpdateManifest(bool scoopAlreadyUpdated)
{
    ui->btnCheckUpdate->setEnabled(false);
    ui->btnCheckUpdate->setText(tr("Checking..."));

    QNetworkRequest request(QUrl(QStringLiteral("https://raw.githubusercontent.com/KHeresy/HeresyApps/main/bucket/explorer-selector.json")));
    request.setAttribute(QNetworkRequest::RedirectPolicyAttribute, QNetworkRequest::NoLessSafeRedirectPolicy);
    request.setTransferTimeout(15000);
    request.setHeader(QNetworkRequest::UserAgentHeader,
                      QStringLiteral("ExplorerSelector/%1").arg(QCoreApplication::applicationVersion()));

    QNetworkReply* reply = m_networkManager->get(request);
    connect(reply, &QNetworkReply::finished, this, [this, reply, scoopAlreadyUpdated]() {
        reply->deleteLater();
        ui->btnCheckUpdate->setEnabled(true);
        ui->btnCheckUpdate->setText(checkUpdateButtonText());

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
            if (!launchScoopUpdater(scoopAlreadyUpdated)) {
                QMessageBox::warning(this, tr("Update Failed"),
                    tr("Failed to start the Scoop update script."));
                return;
            }
            done(QDialog::Rejected);
            QCoreApplication::quit();
        }
    });
}

bool SettingsDialog::launchScoopUpdater(bool skipScoopUpdate) const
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
           "    }\n";
    if (!skipScoopUpdate) {
        out << "    Write-Host 'Updating Scoop buckets...' -ForegroundColor Cyan\n"
               "    scoop update\n";
    }
    out << "    Write-Host 'Updating explorer-selector...' -ForegroundColor Cyan\n"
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

#ifdef Q_OS_WIN
    const QString params = QStringLiteral("-NoProfile -ExecutionPolicy Bypass -File \"%1\" -OldPid %2 -CurrentExe \"%3\"")
        .arg(scriptPath,
             QString::number(QCoreApplication::applicationPid()),
             resolveStableExecutablePath());
    HINSTANCE result = ShellExecuteW(
        nullptr,
        L"open",
        L"powershell.exe",
        reinterpret_cast<LPCWSTR>(params.utf16()),
        nullptr,
        SW_SHOWNORMAL
    );
    return reinterpret_cast<intptr_t>(result) > 32;
#else
    const QStringList args = {
        QStringLiteral("-NoProfile"),
        QStringLiteral("-ExecutionPolicy"), QStringLiteral("Bypass"),
        QStringLiteral("-File"), scriptPath,
        QStringLiteral("-OldPid"), QString::number(QCoreApplication::applicationPid()),
        QStringLiteral("-CurrentExe"), resolveStableExecutablePath()
    };

    return QProcess::startDetached(QStringLiteral("powershell.exe"), args);
#endif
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