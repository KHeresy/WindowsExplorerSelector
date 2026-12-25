#pragma once

#include <QDialog>
#include "ui_SettingsDialog.h"

class SettingsDialog : public QDialog
{
    Q_OBJECT

public:
    SettingsDialog(QWidget *parent = nullptr);
    ~SettingsDialog();

    static QString resolveStableExecutablePath();
    static void applyAutoStart(bool enable);
    static void syncAutoStartPath();
    static QKeySequence getHotkey();
    
    void accept() override;

private slots:
    void on_btnClearHistory_clicked();

private:
    Ui::SettingsDialog *ui;
};
