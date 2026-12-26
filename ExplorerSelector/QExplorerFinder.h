#pragma once

#include <QtWidgets/QWidget>
#include <QtWidgets/QStyledItemDelegate>
#include <QSet>
#include <QStringList>
#include "ui_QExplorerFinder.h"

QT_BEGIN_NAMESPACE
namespace Ui { class QExplorerFinderClass; };
QT_END_NAMESPACE

class QLabel;
class QListWidget;

class FileItemDelegate : public QStyledItemDelegate
{
    Q_OBJECT

public:
    enum ItemRole {
        RoleFullPath = Qt::UserRole,
        RoleIsDir = Qt::UserRole + 1,
        RoleIsCut = Qt::UserRole + 2,
        RoleIsPlaceholder = Qt::UserRole + 3
    };

    enum class HitPart {
        None,
        Checkbox,
        CutButton,
        CopyButton,
        PasteButton
    };

    explicit FileItemDelegate(QListWidget* view, QObject* parent = nullptr);

    void paint(QPainter* painter, const QStyleOptionViewItem& option, const QModelIndex& index) const override;
    QSize sizeHint(const QStyleOptionViewItem& option, const QModelIndex& index) const override;

    void setClipboardHasFiles(bool hasFiles);

signals:
    void cutRequested(const QModelIndex& index);
    void copyRequested(const QModelIndex& index);
    void pasteRequested(const QModelIndex& index);

protected:
    bool eventFilter(QObject* obj, QEvent* event) override;

private:
    struct RowLayout {
        QRect checkboxRect;
        QRect iconRect;
        QRect textRect;
        QRect cutRect;
        QRect copyRect;
        QRect pasteRect;
        bool hasPaste = false;
    };

    RowLayout computeLayout(const QRect& rect, bool isDir) const;
    HitPart hitTest(const QModelIndex& index, const QRect& itemRect, const QPoint& pos) const;
    void updateHover(const QPoint& pos);
    void clearHover();

    QListWidget* m_view = nullptr;
    bool m_clipboardHasFiles = false;
    QPersistentModelIndex m_hoveredIndex;
    HitPart m_hoveredPart = HitPart::None;
    QPersistentModelIndex m_pressedIndex;
    HitPart m_pressedPart = HitPart::None;
};

class QExplorerFinder : public QWidget
{
    Q_OBJECT

public:
    QExplorerFinder(QWidget *parent = nullptr);
    ~QExplorerFinder();

    void setTargetPath(const QString& path);

private slots:
    void on_btnSearch_clicked();
    void on_btnSelectAll_clicked();
    void on_lineEditSearch_returnPressed();
    
    void on_listResults_itemDoubleClicked(QListWidgetItem *item);
    void on_listResults_itemActivated(QListWidgetItem *item);
    void on_listResults_itemSelectionChanged();
    void onListContextMenu(const QPoint& pos);

    void on_btnListSelectAll_clicked();
    void on_btnListInvert_clicked();
    void on_btnListNone_clicked();
    
    void on_chkAlwaysOnTop_stateChanged(int state);
    void onCheckExplorerWindow();
    void onClipboardDataChanged();

protected:
    void keyPressEvent(QKeyEvent *event) override;

private:
    Ui::QExplorerFinderClass *ui;
    QString m_targetPath;
    QTimer* m_checkTimer;
    FileItemDelegate* m_itemDelegate = nullptr;
    QLabel* m_clipboardStatusLabel = nullptr;
    QSet<QString> m_cutPaths;
    
    void selectFiles(const QStringList& files);
    void updateStatusLabel();
    void showStatusMessage(const QString& message, int timeoutMs = 4000);
    void loadHistory();
    void saveHistory(const QString& text);
    void copyPathsToClipboard(const QStringList& paths, bool isCut);
    void copySelectedItems(bool isCut);
    void pasteToFolder(const QString& targetFolder);
    void syncCutPathsFromClipboard();
    void refreshCutMarks();
    void updateClipboardState();
    bool clipboardHasFileUrls() const;
    QStringList getClipboardFilePaths(bool* outIsMove = nullptr) const;
};

