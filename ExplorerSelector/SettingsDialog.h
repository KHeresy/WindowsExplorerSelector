#pragma once

#include <QDialog>
#include "ui_SettingsDialog.h"

class QNetworkAccessManager;

class SettingsDialog : public QDialog
{
    Q_OBJECT

public:
    SettingsDialog(QWidget *parent = nullptr);
    ~SettingsDialog();

    static QString resolveStableExecutablePath();
    static bool isScoopInstall();
    static void applyAutoStart(bool enable);
    static void syncAutoStartPath();
    static QKeySequence getHotkey();
    
    void accept() override;

private slots:
    void on_btnClearHistory_clicked();
    void onCheckUpdateClicked();

private:
    bool launchScoopUpdater() const;

    Ui::SettingsDialog *ui;
    QNetworkAccessManager *m_networkManager = nullptr;
};
