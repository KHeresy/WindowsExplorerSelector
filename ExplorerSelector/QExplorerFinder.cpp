#include "QExplorerFinder.h"
#include <QApplication>
#include <QClipboard>
#include <QDir>
#include <QFileIconProvider>
#include <QFileInfo>
#include <QLabel>
#include <QMenu>
#include <QMimeData>
#include <QMouseEvent>
#include <QPainter>
#include <QStringList>
#include <QDebug>
#include <QSettings>
#include <QKeyEvent>
#include <QShortcut>
#include <QTimer>
#include <QToolTip>
#include <QUrl>
#include <windows.h>
#include <shlobj.h>
#include <shlwapi.h>
#include <exdisp.h>
#include <servprov.h>
#include <wrl/client.h>
#include "ExplorerUtils.h"

using namespace Microsoft::WRL;

#pragma comment(lib, "shlwapi.lib")
#pragma comment(lib, "user32.lib")

namespace {

constexpr const char* kPreferredDropEffectMime = "application/x-qt-windows-mime;value=\"Preferred DropEffect\"";

void drawButtonIcon(QPainter* painter, const QRect& rect, FileItemDelegate::HitPart part, const QColor& color)
{
    painter->save();
    painter->setRenderHint(QPainter::Antialiasing, true);
    QPen pen(color, 1.4, Qt::SolidLine, Qt::RoundCap, Qt::RoundJoin);
    painter->setPen(pen);
    painter->setBrush(Qt::NoBrush);

    const QPointF c = QRectF(rect).center();

    if (part == FileItemDelegate::HitPart::CutButton) {
        // Scissors icon
        painter->drawEllipse(QPointF(c.x() - 3.6, c.y() + 3.2), 2.1, 2.1);
        painter->drawEllipse(QPointF(c.x() + 3.6, c.y() + 3.2), 2.1, 2.1);
        painter->drawLine(QPointF(c.x() - 2.3, c.y() + 1.5), QPointF(c.x() + 3.8, c.y() - 5.0));
        painter->drawLine(QPointF(c.x() + 2.3, c.y() + 1.5), QPointF(c.x() - 3.8, c.y() - 5.0));
    } else if (part == FileItemDelegate::HitPart::CopyButton) {
        // Two overlapping sheets icon
        QRectF backRect(c.x() - 4.8, c.y() - 5.2, 6.8, 8.2);
        QRectF frontRect(c.x() - 2.0, c.y() - 2.8, 6.8, 8.2);
        painter->drawRoundedRect(backRect, 1.0, 1.0);
        painter->setBrush(painter->background());
        painter->drawRoundedRect(frontRect, 1.0, 1.0);
    } else if (part == FileItemDelegate::HitPart::PasteButton) {
        // Clipboard icon
        QRectF boardRect(c.x() - 4.5, c.y() - 3.8, 9.0, 9.2);
        QRectF clipRect(c.x() - 2.2, c.y() - 5.4, 4.4, 2.6);
        painter->drawRoundedRect(boardRect, 1.2, 1.2);
        painter->drawRoundedRect(clipRect, 0.8, 0.8);
        painter->drawLine(QPointF(c.x() - 2.2, c.y() + 0.5), QPointF(c.x() + 2.2, c.y() + 0.5));
        painter->drawLine(QPointF(c.x() - 2.2, c.y() + 3.0), QPointF(c.x() + 1.2, c.y() + 3.0));
    }

    painter->restore();
}

} // namespace

// ============================================================================
// FileItemDelegate
// ============================================================================

FileItemDelegate::FileItemDelegate(QListWidget* view, QObject* parent)
    : QStyledItemDelegate(parent)
    , m_view(view)
{
    if (m_view && m_view->viewport()) {
        m_view->setMouseTracking(true);
        m_view->viewport()->setMouseTracking(true);
        m_view->viewport()->installEventFilter(this);
    }
}

void FileItemDelegate::setClipboardHasFiles(bool hasFiles)
{
    if (m_clipboardHasFiles != hasFiles) {
        m_clipboardHasFiles = hasFiles;
        if (m_view && m_view->viewport()) {
            m_view->viewport()->update();
        }
    }
}

FileItemDelegate::RowLayout FileItemDelegate::computeLayout(const QRect& rect, bool isDir) const
{
    RowLayout layout;
    const int paddingX = 10;
    const int gap = 6;
    const int cbSize = 16;
    const int iconSize = 18;
    const int btnSize = 22;
    const int btnGap = 3;

    const int midY = rect.top() + rect.height() / 2;

    int left = rect.left() + paddingX;
    layout.checkboxRect = QRect(left, midY - cbSize / 2, cbSize, cbSize);
    left += cbSize + gap;

    layout.iconRect = QRect(left, midY - iconSize / 2, iconSize, iconSize);
    left += iconSize + gap;

    int right = rect.right() - paddingX;
    layout.hasPaste = isDir;
    if (isDir) {
        layout.pasteRect = QRect(right - btnSize, midY - btnSize / 2, btnSize, btnSize);
        right -= btnSize + btnGap;
    }

    layout.copyRect = QRect(right - btnSize, midY - btnSize / 2, btnSize, btnSize);
    right -= btnSize + btnGap;

    layout.cutRect = QRect(right - btnSize, midY - btnSize / 2, btnSize, btnSize);
    right -= btnSize + gap;

    layout.textRect = QRect(left, rect.top(), qMax(0, right - left), rect.height());
    return layout;
}

FileItemDelegate::HitPart FileItemDelegate::hitTest(const QModelIndex& index, const QRect& itemRect, const QPoint& pos) const
{
    if (!index.isValid() || index.data(RoleIsPlaceholder).toBool()) {
        return HitPart::None;
    }

    const bool isDir = index.data(RoleIsDir).toBool();
    const RowLayout layout = computeLayout(itemRect, isDir);

    // Slightly expand checkbox hit target for easier clicking
    if (layout.checkboxRect.adjusted(-3, -3, 3, 3).contains(pos)) {
        return HitPart::Checkbox;
    }
    if (layout.cutRect.contains(pos)) {
        return HitPart::CutButton;
    }
    if (layout.copyRect.contains(pos)) {
        return HitPart::CopyButton;
    }
    if (layout.hasPaste && layout.pasteRect.contains(pos)) {
        return HitPart::PasteButton;
    }
    return HitPart::None;
}

void FileItemDelegate::updateHover(const QPoint& pos)
{
    if (!m_view) return;

    QModelIndex index = m_view->indexAt(pos);
    HitPart part = HitPart::None;
    if (index.isValid()) {
        part = hitTest(index, m_view->visualRect(index), pos);
    }

    if (index != m_hoveredIndex || part != m_hoveredPart) {
        m_hoveredIndex = index;
        m_hoveredPart = part;
        m_view->viewport()->update();

        if (part == HitPart::CutButton) {
            QToolTip::showText(m_view->viewport()->mapToGlobal(pos), tr("Cut"), m_view->viewport());
        } else if (part == HitPart::CopyButton) {
            QToolTip::showText(m_view->viewport()->mapToGlobal(pos), tr("Copy"), m_view->viewport());
        } else if (part == HitPart::PasteButton) {
            QString tip = m_clipboardHasFiles ? tr("Paste into folder") : tr("Paste into folder (clipboard empty)");
            QToolTip::showText(m_view->viewport()->mapToGlobal(pos), tip, m_view->viewport());
        } else {
            QToolTip::hideText();
        }
    }
}

void FileItemDelegate::clearHover()
{
    if (m_hoveredIndex.isValid() || m_hoveredPart != HitPart::None) {
        m_hoveredIndex = QPersistentModelIndex();
        m_hoveredPart = HitPart::None;
        if (m_view && m_view->viewport()) {
            m_view->viewport()->update();
        }
    }
    QToolTip::hideText();
}

bool FileItemDelegate::eventFilter(QObject* obj, QEvent* event)
{
    if (!m_view || obj != m_view->viewport()) {
        return QStyledItemDelegate::eventFilter(obj, event);
    }

    switch (event->type()) {
    case QEvent::MouseMove: {
        auto* me = static_cast<QMouseEvent*>(event);
        updateHover(me->pos());
        break;
    }
    case QEvent::Leave:
        clearHover();
        break;
    case QEvent::MouseButtonPress: {
        auto* me = static_cast<QMouseEvent*>(event);
        if (me->button() == Qt::LeftButton) {
            QModelIndex index = m_view->indexAt(me->pos());
            if (index.isValid()) {
                HitPart part = hitTest(index, m_view->visualRect(index), me->pos());
                if (part == HitPart::Checkbox) {
                    if (auto* selModel = m_view->selectionModel()) {
                        selModel->select(index, QItemSelectionModel::Toggle);
                        selModel->setCurrentIndex(index, QItemSelectionModel::NoUpdate);
                    }
                    m_pressedIndex = index;
                    m_pressedPart = part;
                    m_view->setFocus();
                    return true;
                }
                if (part == HitPart::CutButton || part == HitPart::CopyButton || part == HitPart::PasteButton) {
                    if (part == HitPart::PasteButton && !m_clipboardHasFiles) {
                        return true;
                    }
                    m_pressedIndex = index;
                    m_pressedPart = part;
                    m_view->viewport()->update();
                    return true;
                }
            }
        }
        break;
    }
    case QEvent::MouseButtonRelease: {
        auto* me = static_cast<QMouseEvent*>(event);
        if (me->button() == Qt::LeftButton && m_pressedPart != HitPart::None) {
            const QPersistentModelIndex pressedIdx = m_pressedIndex;
            const HitPart pressedPart = m_pressedPart;
            m_pressedIndex = QPersistentModelIndex();
            m_pressedPart = HitPart::None;

            QModelIndex relIndex = m_view->indexAt(me->pos());
            HitPart relPart = relIndex.isValid() ? hitTest(relIndex, m_view->visualRect(relIndex), me->pos()) : HitPart::None;

            if (pressedIdx.isValid() && relIndex == pressedIdx && relPart == pressedPart) {
                if (pressedPart == HitPart::CutButton) {
                    emit cutRequested(pressedIdx);
                } else if (pressedPart == HitPart::CopyButton) {
                    emit copyRequested(pressedIdx);
                } else if (pressedPart == HitPart::PasteButton && m_clipboardHasFiles) {
                    emit pasteRequested(pressedIdx);
                }
            }
            m_view->viewport()->update();
            return true;
        }
        break;
    }
    case QEvent::MouseButtonDblClick: {
        auto* me = static_cast<QMouseEvent*>(event);
        if (me->button() == Qt::LeftButton) {
            QModelIndex index = m_view->indexAt(me->pos());
            if (index.isValid() && hitTest(index, m_view->visualRect(index), me->pos()) != HitPart::None) {
                return true;
            }
        }
        break;
    }
    default:
        break;
    }

    return QStyledItemDelegate::eventFilter(obj, event);
}

QSize FileItemDelegate::sizeHint(const QStyleOptionViewItem& option, const QModelIndex& index) const
{
    QSize s = QStyledItemDelegate::sizeHint(option, index);
    const int minH = qMax(28, option.fontMetrics.height() + 10);
    s.setHeight(qMax(s.height(), minH));
    return s;
}

void FileItemDelegate::paint(QPainter* painter, const QStyleOptionViewItem& option, const QModelIndex& index) const
{
    if (index.data(RoleIsPlaceholder).toBool()) {
        QStyledItemDelegate::paint(painter, option, index);
        return;
    }

    QStyleOptionViewItem opt = option;
    initStyleOption(&opt, index);

    QStyle* style = opt.widget ? opt.widget->style() : QApplication::style();

    // Draw background (selection / hover highlight / focus) without text or icon
    const bool isSelected = (opt.state & QStyle::State_Selected) != 0;
    const bool isRowHovered = (index == m_hoveredIndex) || ((opt.state & QStyle::State_MouseOver) != 0);

    opt.text.clear();
    opt.icon = QIcon();
    style->drawControl(QStyle::CE_ItemViewItem, &opt, painter, opt.widget);

    const bool isDir = index.data(RoleIsDir).toBool();
    const bool isCut = index.data(RoleIsCut).toBool();
    const RowLayout layout = computeLayout(opt.rect, isDir);

    // 1. Checkbox reflecting selection state
    QStyleOptionButton cbOpt;
    cbOpt.rect = layout.checkboxRect;
    cbOpt.state = QStyle::State_Enabled | (isSelected ? QStyle::State_On : QStyle::State_Off);
    if (index == m_hoveredIndex && m_hoveredPart == HitPart::Checkbox) {
        cbOpt.state |= QStyle::State_MouseOver;
    }
    style->drawPrimitive(QStyle::PE_IndicatorCheckBox, &cbOpt, painter, opt.widget);

    // 2. File / Folder icon (dimmed if cut)
    painter->save();
    if (isCut) {
        painter->setOpacity(0.40);
    }

    QIcon itemIcon = index.data(Qt::DecorationRole).value<QIcon>();
    if (!itemIcon.isNull()) {
        itemIcon.paint(painter, layout.iconRect, Qt::AlignCenter, isSelected ? QIcon::Selected : QIcon::Normal);
    }

    // 3. Filename (elided when row is narrow or buttons are shown)
    const QString text = index.data(Qt::DisplayRole).toString();
    QRect textDrawRect = layout.textRect;
    if (!isRowHovered) {
        // Reserve space for the small cut indicator when the item is cut
        textDrawRect.setRight(isCut ? layout.copyRect.right() - 24 : opt.rect.right() - 8);
    }

    const bool isWin11Style = style->objectName().compare(QStringLiteral("windows11"), Qt::CaseInsensitive) == 0;
    const QPalette::ColorRole textRole = (isSelected && !isWin11Style) ? QPalette::HighlightedText : QPalette::Text;
    const QColor textColor = opt.palette.color(textRole);
    painter->setPen(textColor);
    QFont drawFont = opt.font;
    if (isCut) {
        drawFont.setItalic(true);
    }
    painter->setFont(drawFont);
    const QString elided = QFontMetrics(drawFont).elidedText(text, Qt::ElideMiddle, textDrawRect.width());
    painter->drawText(textDrawRect, Qt::AlignVCenter | Qt::AlignLeft, elided);
    painter->restore();

    // Subtle persistent scissors badge on cut rows when not hovered
    if (isCut && !isRowHovered) {
        const QRect badgeRect(opt.rect.right() - 30, opt.rect.top() + (opt.rect.height() - 20) / 2, 20, 20);
        QColor badgeColor = textColor;
        badgeColor.setAlpha(150);
        drawButtonIcon(painter, badgeRect, HitPart::CutButton, badgeColor);
    }

    // 4. Right-side action buttons (shown on hover)
    if (isRowHovered) {
        auto drawBtn = [&](const QRect& btnRect, HitPart part, bool enabled) {
            const bool isBtnHover = (index == m_hoveredIndex && m_hoveredPart == part);
            const bool isBtnPress = (index == m_pressedIndex && m_pressedPart == part);

            painter->save();
            painter->setRenderHint(QPainter::Antialiasing, true);

            QColor bg = Qt::transparent;
            QColor border = Qt::transparent;
            if (enabled) {
                QColor tint = textColor;
                if (isBtnPress) {
                    tint.setAlpha(46);
                } else if (isBtnHover) {
                    tint.setAlpha(28);
                } else {
                    tint.setAlpha(14);
                }
                bg = tint;
                border = textColor;
                border.setAlpha(42);
            }

            painter->setBrush(bg);
            painter->setPen(QPen(border, 1.0));
            painter->drawRoundedRect(QRectF(btnRect).adjusted(0.5, 0.5, -0.5, -0.5), 4.0, 4.0);

            QColor iconColor = textColor;
            if (!enabled) {
                iconColor.setAlpha(90);
            }
            const QColor baseColor = (isSelected && !isWin11Style)
                ? opt.palette.color(QPalette::Highlight)
                : opt.palette.color(QPalette::Base);
            painter->setBackground(bg.alpha() > 0 ? QBrush(bg) : QBrush(baseColor));
            drawButtonIcon(painter, btnRect, part, iconColor);
            painter->restore();
        };

        drawBtn(layout.cutRect, HitPart::CutButton, true);
        drawBtn(layout.copyRect, HitPart::CopyButton, true);
        if (layout.hasPaste) {
            drawBtn(layout.pasteRect, HitPart::PasteButton, m_clipboardHasFiles);
        }
    }
}

// ============================================================================
// QExplorerFinder
// ============================================================================

QExplorerFinder::QExplorerFinder(QWidget *parent)
    : QWidget(parent)
    , ui(new Ui::QExplorerFinderClass())
{
    ui->setupUi(this);
    ui->listResults->setSelectionMode(QAbstractItemView::ExtendedSelection);
    ui->listResults->setContextMenuPolicy(Qt::CustomContextMenu);

    m_itemDelegate = new FileItemDelegate(ui->listResults, this);
    ui->listResults->setItemDelegate(m_itemDelegate);

    m_clipboardStatusLabel = new QLabel(this);
    ui->statusBar->addPermanentWidget(m_clipboardStatusLabel);
    showStatusMessage(tr("Ready"), 0);
    updateClipboardState();

    connect(m_itemDelegate, &FileItemDelegate::cutRequested, this, [this](const QModelIndex& index) {
        const QString path = index.data(FileItemDelegate::RoleFullPath).toString();
        if (!path.isEmpty()) {
            copyPathsToClipboard(QStringList() << path, true);
        }
    });
    connect(m_itemDelegate, &FileItemDelegate::copyRequested, this, [this](const QModelIndex& index) {
        const QString path = index.data(FileItemDelegate::RoleFullPath).toString();
        if (!path.isEmpty()) {
            copyPathsToClipboard(QStringList() << path, false);
        }
    });
    connect(m_itemDelegate, &FileItemDelegate::pasteRequested, this, [this](const QModelIndex& index) {
        if (index.data(FileItemDelegate::RoleIsDir).toBool()) {
            const QString folderPath = index.data(FileItemDelegate::RoleFullPath).toString();
            if (!folderPath.isEmpty()) {
                pasteToFolder(folderPath);
            }
        }
    });

    connect(ui->listResults, &QListWidget::customContextMenuRequested, this, &QExplorerFinder::onListContextMenu);
    connect(QApplication::clipboard(), &QClipboard::dataChanged, this, &QExplorerFinder::onClipboardDataChanged);

    // Shortcuts scoped strictly to listResults so lineEditSearch keeps native Ctrl+C/X/V
    auto* copyShortcut = new QShortcut(QKeySequence::Copy, ui->listResults);
    copyShortcut->setContext(Qt::WidgetShortcut);
    connect(copyShortcut, &QShortcut::activated, this, [this]() { copySelectedItems(false); });

    auto* cutShortcut = new QShortcut(QKeySequence::Cut, ui->listResults);
    cutShortcut->setContext(Qt::WidgetShortcut);
    connect(cutShortcut, &QShortcut::activated, this, [this]() { copySelectedItems(true); });

    auto* pasteShortcut = new QShortcut(QKeySequence::Paste, ui->listResults);
    pasteShortcut->setContext(Qt::WidgetShortcut);
    connect(pasteShortcut, &QShortcut::activated, this, [this]() {
        auto selected = ui->listResults->selectedItems();
        if (selected.size() == 1 && selected.first()->data(FileItemDelegate::RoleIsDir).toBool()) {
            pasteToFolder(selected.first()->data(FileItemDelegate::RoleFullPath).toString());
        }
    });

    setWindowIcon(QIcon(":/QExplorerFinder/app_icon.png"));

    QSettings settings("ExplorerSelector", "ExplorerSelector");
    ui->chkCloseAfterSelect->setChecked(settings.value("CloseAfterSelect", true).toBool());
    ui->chkAlwaysOnTop->setChecked(settings.value("AlwaysOnTop", false).toBool());
    ui->chkDefaultSelectAll->setChecked(settings.value("DefaultSelectAll", true).toBool());

    connect(ui->lineEditSearch->lineEdit(), &QLineEdit::returnPressed, this, &QExplorerFinder::on_lineEditSearch_returnPressed);
    auto* focusSearchShortcut = new QShortcut(QKeySequence(Qt::Key_F2), this);
    focusSearchShortcut->setContext(Qt::WindowShortcut);
    connect(focusSearchShortcut, &QShortcut::activated, this, [this]() {
        ui->lineEditSearch->setFocus();
        ui->lineEditSearch->lineEdit()->selectAll();
    });
    loadHistory();

    m_checkTimer = new QTimer(this);
    connect(m_checkTimer, &QTimer::timeout, this, &QExplorerFinder::onCheckExplorerWindow);
    m_checkTimer->start(1000);
}

QExplorerFinder::~QExplorerFinder()
{
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    settings.setValue("CloseAfterSelect", ui->chkCloseAfterSelect->isChecked());
    settings.setValue("AlwaysOnTop", ui->chkAlwaysOnTop->isChecked());
    settings.setValue("DefaultSelectAll", ui->chkDefaultSelectAll->isChecked());

    delete ui;
}

void QExplorerFinder::setTargetPath(const QString& path)
{
    m_targetPath = path;
    // Normalize path to OS separator
    m_targetPath.replace("/", "\\");
    // Remove trailing backslash if present (unless it's root drive like C:\)
    if (m_targetPath.length() > 3 && m_targetPath.endsWith("\\")) {
        m_targetPath.chop(1);
    }
    ui->lineEditFolder->setText(m_targetPath);
}

void QExplorerFinder::on_btnSearch_clicked()
{
    if (m_targetPath.isEmpty()) return;

    QString searchPattern = ui->lineEditSearch->currentText();
    if (searchPattern.isEmpty()) return;

    saveHistory(searchPattern);

    // Support wildcards if user provided, otherwise *pattern*
    if (!searchPattern.contains("*") && !searchPattern.contains("?")) {
        searchPattern = "*" + searchPattern + "*";
    }
    searchPattern.replace("[", "[[]");

    ui->lblStatus->setText(tr("Searching..."));
    showStatusMessage(tr("Searching..."), 0);
    
    ui->listResults->clear();
    QListWidgetItem *item = new QListWidgetItem(tr("Searching..."));
    item->setTextAlignment(Qt::AlignCenter);
    item->setForeground(Qt::gray);
    item->setData(FileItemDelegate::RoleIsPlaceholder, true);
    ui->listResults->addItem(item);
    ui->listResults->setEnabled(false);
    
    QApplication::processEvents();

    QDir dir(m_targetPath);
    QFileInfoList entries = dir.entryInfoList(QStringList() << searchPattern, QDir::Files | QDir::Dirs | QDir::NoDotAndDotDot);
    QFileIconProvider iconProvider;

    ui->listResults->setEnabled(true);
    ui->listResults->clear();
    for (const QFileInfo& info : entries) {
        QString fullPath = QDir::toNativeSeparators(info.absoluteFilePath());
        auto* listItem = new QListWidgetItem(iconProvider.icon(info), info.fileName());
        listItem->setData(FileItemDelegate::RoleFullPath, fullPath);
        listItem->setData(FileItemDelegate::RoleIsDir, info.isDir());
        listItem->setData(FileItemDelegate::RoleIsCut, m_cutPaths.contains(fullPath.toLower()));
        ui->listResults->addItem(listItem);
    }
    
    if (ui->chkDefaultSelectAll->isChecked()) {
        ui->listResults->selectAll();
    }
    
    if (ui->listResults->count() > 0) {
        ui->listResults->setFocus();
        if (!ui->chkDefaultSelectAll->isChecked()) {
            ui->listResults->setCurrentRow(0); // Select first item for navigation convenience if not all selected
        }
    }
    
    updateStatusLabel();
    showStatusMessage(tr("Found %1 item(s)").arg(ui->listResults->count()));
}

void QExplorerFinder::on_btnSelectAll_clicked()
{
    QStringList files;
    auto selectedItems = ui->listResults->selectedItems();
    for(auto item : selectedItems)
    {
        files << item->text();
    }
    if (!files.isEmpty()) {
        selectFiles(files);
        showStatusMessage(tr("Selected %1 item(s) in Explorer").arg(files.count()));
        if (ui->chkCloseAfterSelect->isChecked()) {
            close();
        }
    }
}

void QExplorerFinder::on_lineEditSearch_returnPressed()
{
    on_btnSearch_clicked();
}

void QExplorerFinder::on_listResults_itemDoubleClicked(QListWidgetItem *item)
{
    if (item) {
        selectFiles(QStringList() << item->text());
        showStatusMessage(tr("Selected %1 item(s) in Explorer").arg(1));
        if (ui->chkCloseAfterSelect->isChecked()) {
            close();
        }
    }
}

void QExplorerFinder::on_listResults_itemActivated(QListWidgetItem *item)
{
    Q_UNUSED(item);
    on_btnSelectAll_clicked();
}

void QExplorerFinder::on_listResults_itemSelectionChanged()
{
    updateStatusLabel();
}

void QExplorerFinder::on_btnListSelectAll_clicked()
{
    ui->listResults->selectAll();
}

void QExplorerFinder::on_btnListInvert_clicked()
{
    for(int i = 0; i < ui->listResults->count(); ++i) {
        QListWidgetItem* item = ui->listResults->item(i);
        item->setSelected(!item->isSelected());
    }
}

void QExplorerFinder::on_btnListNone_clicked()
{
    ui->listResults->clearSelection();
}

void QExplorerFinder::on_chkAlwaysOnTop_stateChanged(int state)
{
    Qt::WindowFlags flags = windowFlags();
    if (state == Qt::Checked) {
        flags |= Qt::WindowStaysOnTopHint;
    } else {
        flags &= ~Qt::WindowStaysOnTopHint;
    }
    setWindowFlags(flags);
    show(); // Needed to apply window flags changes
}

void QExplorerFinder::updateStatusLabel()
{
    int total = ui->listResults->count();
    int selected = ui->listResults->selectedItems().count();
    ui->lblStatus->setText(tr("Found: %1 | Selected: %2").arg(total).arg(selected));
}

void QExplorerFinder::showStatusMessage(const QString& message, int timeoutMs)
{
    if (ui->statusBar) {
        ui->statusBar->showMessage(message, timeoutMs);
    }
}

// Helper to get Folder Object from WebBrowser
HRESULT GetFolderFromShellBrowser(IWebBrowser2* pBrowser, Folder** ppFolder)
{
    if (!pBrowser) return E_POINTER;
    
    ComPtr<IDispatch> spDispDoc;
    HRESULT hr = pBrowser->get_Document(&spDispDoc);
    if (FAILED(hr)) return hr;

    ComPtr<IShellFolderViewDual> spView;
    hr = spDispDoc.As(&spView);
    if (FAILED(hr)) return hr;

    return spView->get_Folder(ppFolder);
}

void QExplorerFinder::selectFiles(const QStringList& files)
{
    HRESULT hr = CoInitialize(NULL);
    
    ComPtr<IShellWindows> spShellWindows;
    hr = CoCreateInstance(CLSID_ShellWindows, NULL, CLSCTX_LOCAL_SERVER, IID_PPV_ARGS(&spShellWindows));
    if (FAILED(hr) || !spShellWindows) {
        return;
    }

    long count = 0;
    spShellWindows->get_Count(&count);

    ComPtr<IWebBrowser2> bestBrowser;
    ComPtr<IShellFolderViewDual> bestView;
    ComPtr<Folder> bestFolder;

    for (long i = 0; i < count; ++i)
    {
        ComPtr<IDispatch> spDisp;
        VARIANT vIndex;
        VariantInit(&vIndex);
        vIndex.vt = VT_I4;
        vIndex.lVal = i;
        
        hr = spShellWindows->Item(vIndex, &spDisp);
        VariantClear(&vIndex);
        
        if (FAILED(hr) || !spDisp) continue;

        ComPtr<IWebBrowser2> spBrowser;
        hr = spDisp.As(&spBrowser);
        if (FAILED(hr) || !spBrowser) continue;

        ComPtr<Folder> spFolder;
        if (FAILED(GetFolderFromShellBrowser(spBrowser.Get(), &spFolder))) continue;

        ComPtr<Folder2> spFolder2;
        if (FAILED(spFolder.As(&spFolder2))) continue;

        ComPtr<FolderItem> spFolderSelf;
        if (FAILED(spFolder2->get_Self(&spFolderSelf))) continue;

        BSTR bstrPath;
        if (FAILED(spFolderSelf->get_Path(&bstrPath))) continue;

        QString folderPath = QString::fromWCharArray(bstrPath);
        SysFreeString(bstrPath);

        // Compare paths
        // Normalize folderPath
        folderPath.replace("/", "\\");
        if (folderPath.length() > 3 && folderPath.endsWith("\\")) folderPath.chop(1);

        if (folderPath.compare(m_targetPath, Qt::CaseInsensitive) == 0)
        {
            ComPtr<IDispatch> spDispDoc;
            if (FAILED(spBrowser->get_Document(&spDispDoc))) continue;
            
            ComPtr<IShellFolderViewDual> spView;
            if (FAILED(spDispDoc.As(&spView))) continue;

            bool isActive = false;
            LONG_PTR hwndLong = 0;
            if (SUCCEEDED(spBrowser->get_HWND(&hwndLong))) {
                HWND hwndCabinet = reinterpret_cast<HWND>(hwndLong);
                HWND hwndActiveTab = GetActiveShellTabWindow(hwndCabinet);
                if (hwndActiveTab) {
                    ComPtr<IServiceProvider> spSP;
                    if (SUCCEEDED(spBrowser.As(&spSP)) && spSP) {
                        ComPtr<IShellBrowser> spShellBrowser;
                        if (SUCCEEDED(spSP->QueryService(SID_STopLevelBrowser, IID_PPV_ARGS(&spShellBrowser))) && spShellBrowser) {
                            HWND hwndTab = NULL;
                            if (SUCCEEDED(spShellBrowser->GetWindow(&hwndTab)) && hwndTab == hwndActiveTab) {
                                isActive = true;
                            }
                        }
                    }
                } else {
                    // Fallback for non-tabbed Explorer (e.g. Windows 10)
                    ComPtr<IServiceProvider> spSP;
                    if (SUCCEEDED(spBrowser.As(&spSP)) && spSP) {
                        ComPtr<IShellBrowser> spShellBrowser;
                        if (SUCCEEDED(spSP->QueryService(SID_STopLevelBrowser, IID_IShellBrowser, &spShellBrowser)) && spShellBrowser) {
                            ComPtr<IShellView> spShellView;
                            if (SUCCEEDED(spShellBrowser->QueryActiveShellView(&spShellView)) && spShellView) {
                                HWND hwndView = NULL;
                                if (SUCCEEDED(spShellView->GetWindow(&hwndView)) && IsWindowVisible(hwndView)) {
                                    isActive = true;
                                }
                            }
                        }
                    }
                }
            }

            if (isActive || !bestBrowser) {
                bestBrowser = spBrowser;
                bestView = spView;
                bestFolder = spFolder;

                if (isActive) break; // Found the active tab, stop searching
            }
        }
    }
    
    if (bestBrowser && bestView && bestFolder)
    {
        bool first = true;
        for (const QString& file : files)
        {
            ComPtr<FolderItem> spItem;
            BSTR bstrName = SysAllocString(file.toStdWString().c_str());
            hr = bestFolder->ParseName(bstrName, &spItem);
            SysFreeString(bstrName);

            if (SUCCEEDED(hr) && spItem)
            {
                long flags = 0;
                if (first) {
                    flags = 1 | 4 | 8 | 16; // Select, Deselect others, Ensure visible, Focus
                    first = false;
                } else {
                    flags = 1 | 8; // Select, Ensure visible
                }
                
                VARIANT vItem;
                VariantInit(&vItem);
                vItem.vt = VT_DISPATCH;
                vItem.pdispVal = spItem.Get();
                spItem.Get()->AddRef();
                
                bestView->SelectItem(&vItem, flags);
                
                VariantClear(&vItem);
            }
        }
        
        // Bring window to front
        LONG_PTR hwnd;
        bestBrowser->get_HWND(&hwnd);
        SetForegroundWindow((HWND)hwnd);
    }

    CoUninitialize();
}

void QExplorerFinder::keyPressEvent(QKeyEvent *event)
{
    if (event->key() == Qt::Key_Escape) {
        close();
    } else {
        QWidget::keyPressEvent(event);
    }
}

void QExplorerFinder::loadHistory()
{
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    QStringList history = settings.value("SearchHistory").toStringList();
    ui->lineEditSearch->clear();
    ui->lineEditSearch->addItems(history);
    ui->lineEditSearch->setCurrentIndex(-1);
}

void QExplorerFinder::saveHistory(const QString& text)
{
    QSettings settings("ExplorerSelector", "ExplorerSelector");
    QStringList history = settings.value("SearchHistory").toStringList();
    int maxHistory = settings.value("HistorySize", 10).toInt();

    history.removeAll(text); // Remove duplicates
    history.prepend(text);   // Add to top

    while (history.size() > maxHistory) {
        history.removeLast();
    }

    settings.setValue("SearchHistory", history);
    
    // Update UI without resetting current text if possible, or just re-load
    // Simplest is to block signals and reload, but that might mess with typing?
    // Actually, we usually search *after* typing.
    // Let's just update the list.
    ui->lineEditSearch->blockSignals(true);
    ui->lineEditSearch->clear();
    ui->lineEditSearch->addItems(history);
    ui->lineEditSearch->setEditText(text);
    ui->lineEditSearch->blockSignals(false);
}

void QExplorerFinder::onCheckExplorerWindow()
{
    if (m_targetPath.isEmpty()) return;

    bool found = false;
    HRESULT hr = CoInitialize(NULL);
    if (SUCCEEDED(hr)) {
        ComPtr<IShellWindows> spShellWindows;
        if (SUCCEEDED(CoCreateInstance(CLSID_ShellWindows, NULL, CLSCTX_LOCAL_SERVER, IID_PPV_ARGS(&spShellWindows)))) {
            long count = 0;
            spShellWindows->get_Count(&count);

            for (long i = 0; i < count; ++i) {
                ComPtr<IDispatch> spDisp;
                VARIANT vIndex;
                VariantInit(&vIndex);
                vIndex.vt = VT_I4;
                vIndex.lVal = i;

        if (SUCCEEDED(spShellWindows->Item(vIndex, &spDisp)) && spDisp) {
                    ComPtr<IWebBrowser2> spBrowser;
            if (SUCCEEDED(spDisp.As(&spBrowser)) && spBrowser) {
                        ComPtr<Folder> spFolder;
                        if (SUCCEEDED(GetFolderFromShellBrowser(spBrowser.Get(), &spFolder))) {
                            ComPtr<Folder2> spFolder2;
                            if (SUCCEEDED(spFolder.As(&spFolder2))) {
                                ComPtr<FolderItem> spFolderSelf;
                                if (SUCCEEDED(spFolder2->get_Self(&spFolderSelf))) {
                                    BSTR bstrPath;
                                    if (SUCCEEDED(spFolderSelf->get_Path(&bstrPath))) {
                                        QString folderPath = QString::fromWCharArray(bstrPath);
                                        SysFreeString(bstrPath);

                                        folderPath.replace("/", "\\");
                                        if (folderPath.length() > 3 && folderPath.endsWith("\\")) folderPath.chop(1);

                                        if (folderPath.compare(m_targetPath, Qt::CaseInsensitive) == 0) {
                                            found = true;
                                        }
                                    }
                                }
                            }
                        }
                    }
                }
                VariantClear(&vIndex);
                if (found) break;
            }
        }
        CoUninitialize();
    }

    if (!found) {
        close();
    }
}

void QExplorerFinder::onListContextMenu(const QPoint& pos)
{
    QListWidgetItem* clickedItem = ui->listResults->itemAt(pos);
    if (clickedItem && clickedItem->data(FileItemDelegate::RoleIsPlaceholder).toBool()) {
        return;
    }

    if (clickedItem && !clickedItem->isSelected()) {
        ui->listResults->clearSelection();
        clickedItem->setSelected(true);
        ui->listResults->setCurrentItem(clickedItem);
    }

    const auto selected = ui->listResults->selectedItems();
    const bool hasSelection = !selected.isEmpty();
    const bool canPaste = (selected.size() == 1)
        && selected.first()->data(FileItemDelegate::RoleIsDir).toBool()
        && clipboardHasFileUrls();

    QMenu menu(this);
    QAction* actCut = menu.addAction(tr("Cut"));
    actCut->setShortcut(QKeySequence::Cut);
    actCut->setEnabled(hasSelection);

    QAction* actCopy = menu.addAction(tr("Copy"));
    actCopy->setShortcut(QKeySequence::Copy);
    actCopy->setEnabled(hasSelection);

    menu.addSeparator();

    QAction* actPaste = menu.addAction(tr("Paste into folder"));
    actPaste->setShortcut(QKeySequence::Paste);
    actPaste->setEnabled(canPaste);

    QAction* chosen = menu.exec(ui->listResults->viewport()->mapToGlobal(pos));
    if (chosen == actCut) {
        copySelectedItems(true);
    } else if (chosen == actCopy) {
        copySelectedItems(false);
    } else if (chosen == actPaste && canPaste) {
        pasteToFolder(selected.first()->data(FileItemDelegate::RoleFullPath).toString());
    }
}

void QExplorerFinder::onClipboardDataChanged()
{
    syncCutPathsFromClipboard();
    updateClipboardState();
}

void QExplorerFinder::syncCutPathsFromClipboard()
{
    bool isMove = false;
    const QStringList paths = getClipboardFilePaths(&isMove);
    QSet<QString> newCutPaths;
    if (isMove) {
        for (const QString& p : paths) {
            newCutPaths.insert(QDir::toNativeSeparators(p).toLower());
        }
    }
    if (newCutPaths != m_cutPaths) {
        m_cutPaths = newCutPaths;
        refreshCutMarks();
    }
}

void QExplorerFinder::copySelectedItems(bool isCut)
{
    QStringList paths;
    const auto selected = ui->listResults->selectedItems();
    for (QListWidgetItem* item : selected) {
        if (item->data(FileItemDelegate::RoleIsPlaceholder).toBool()) continue;
        const QString fullPath = item->data(FileItemDelegate::RoleFullPath).toString();
        if (!fullPath.isEmpty()) {
            paths << fullPath;
        }
    }
    if (!paths.isEmpty()) {
        copyPathsToClipboard(paths, isCut);
    }
}

void QExplorerFinder::copyPathsToClipboard(const QStringList& paths, bool isCut)
{
    if (paths.isEmpty()) return;

    QList<QUrl> urls;
    urls.reserve(paths.size());
    QSet<QString> newCutPaths;
    for (const QString& p : paths) {
        const QString nativePath = QDir::toNativeSeparators(p);
        urls << QUrl::fromLocalFile(nativePath);
        if (isCut) {
            newCutPaths.insert(nativePath.toLower());
        }
    }

    auto* mimeData = new QMimeData();
    mimeData->setUrls(urls);

    DWORD effect = isCut ? DROPEFFECT_MOVE : DROPEFFECT_COPY;
    QByteArray effectBytes(reinterpret_cast<const char*>(&effect), sizeof(effect));
    mimeData->setData(QString::fromLatin1(kPreferredDropEffectMime), effectBytes);

    QApplication::clipboard()->setMimeData(mimeData);

    m_cutPaths = newCutPaths;
    refreshCutMarks();
    updateClipboardState();
    showStatusMessage(isCut
        ? tr("Cut %1 item(s) to clipboard").arg(paths.size())
        : tr("Copied %1 item(s) to clipboard").arg(paths.size()));
}

void QExplorerFinder::refreshCutMarks()
{
    for (int i = 0; i < ui->listResults->count(); ++i) {
        QListWidgetItem* item = ui->listResults->item(i);
        const QString fullPath = item->data(FileItemDelegate::RoleFullPath).toString();
        item->setData(FileItemDelegate::RoleIsCut, !fullPath.isEmpty() && m_cutPaths.contains(fullPath.toLower()));
    }
    ui->listResults->viewport()->update();
}

void QExplorerFinder::updateClipboardState()
{
    bool isMove = false;
    const QStringList clipPaths = getClipboardFilePaths(&isMove);
    const bool hasFiles = !clipPaths.isEmpty();

    if (m_itemDelegate) {
        m_itemDelegate->setClipboardHasFiles(hasFiles);
    }

    if (m_clipboardStatusLabel) {
        if (hasFiles) {
            m_clipboardStatusLabel->setText(isMove
                ? tr("Clipboard: %1 item(s) (Cut)").arg(clipPaths.size())
                : tr("Clipboard: %1 item(s) (Copy)").arg(clipPaths.size()));
        } else {
            m_clipboardStatusLabel->setText(tr("Clipboard: Empty"));
        }
    }
}

bool QExplorerFinder::clipboardHasFileUrls() const
{
    const QMimeData* mime = QApplication::clipboard()->mimeData();
    if (!mime || !mime->hasUrls()) return false;
    for (const QUrl& url : mime->urls()) {
        if (url.isLocalFile() && !url.toLocalFile().isEmpty()) {
            return true;
        }
    }
    return false;
}

QStringList QExplorerFinder::getClipboardFilePaths(bool* outIsMove) const
{
    QStringList paths;
    if (outIsMove) *outIsMove = false;

    const QMimeData* mime = QApplication::clipboard()->mimeData();
    if (!mime || !mime->hasUrls()) return paths;

    for (const QUrl& url : mime->urls()) {
        if (url.isLocalFile()) {
            const QString local = QDir::toNativeSeparators(url.toLocalFile());
            if (!local.isEmpty()) {
                paths << local;
            }
        }
    }

    if (outIsMove) {
        const QByteArray effectData = mime->data(QString::fromLatin1(kPreferredDropEffectMime));
        if (effectData.size() >= static_cast<int>(sizeof(DWORD))) {
            DWORD effect = 0;
            memcpy(&effect, effectData.constData(), sizeof(DWORD));
            *outIsMove = (effect & DROPEFFECT_MOVE) != 0;
        }
    }

    return paths;
}

void QExplorerFinder::pasteToFolder(const QString& targetFolder)
{
    const QString destDir = QDir::toNativeSeparators(targetFolder);
    if (!QFileInfo(destDir).isDir()) return;

    bool isMove = false;
    const QStringList srcPaths = getClipboardFilePaths(&isMove);
    if (srcPaths.isEmpty()) {
        showStatusMessage(tr("Clipboard has no files to paste"));
        return;
    }

    // Prevent pasting a folder into itself or one of its subfolders
    const QString destLower = destDir.toLower();
    QStringList validPaths;
    for (const QString& src : srcPaths) {
        const QString srcLower = QDir::toNativeSeparators(src).toLower();
        if (destLower == srcLower || destLower.startsWith(srcLower + "\\")) {
            continue;
        }
        validPaths << QDir::toNativeSeparators(src);
    }
    if (validPaths.isEmpty()) {
        showStatusMessage(tr("Cannot paste into itself or a subfolder"));
        return;
    }

    showStatusMessage(isMove
        ? tr("Moving %1 item(s)...").arg(validPaths.size())
        : tr("Copying %1 item(s)...").arg(validPaths.size()), 0);

    HRESULT hrInit = CoInitialize(NULL);
    bool succeeded = false;
    BOOL aborted = FALSE;

    ComPtr<IFileOperation> pFileOp;
    HRESULT hr = CoCreateInstance(CLSID_FileOperation, nullptr, CLSCTX_ALL, IID_PPV_ARGS(&pFileOp));
    if (SUCCEEDED(hr) && pFileOp) {
        pFileOp->SetOperationFlags(FOF_ALLOWUNDO | FOF_NOCONFIRMMKDIR);
        pFileOp->SetOwnerWindow(reinterpret_cast<HWND>(winId()));

        ComPtr<IShellItem> pDestItem;
        hr = SHCreateItemFromParsingName(destDir.toStdWString().c_str(), nullptr, IID_PPV_ARGS(&pDestItem));
        if (SUCCEEDED(hr) && pDestItem) {
            int queued = 0;
            for (const QString& src : validPaths) {
                ComPtr<IShellItem> pSrcItem;
                if (SUCCEEDED(SHCreateItemFromParsingName(src.toStdWString().c_str(), nullptr, IID_PPV_ARGS(&pSrcItem))) && pSrcItem) {
                    HRESULT hrOp = isMove
                        ? pFileOp->MoveItem(pSrcItem.Get(), pDestItem.Get(), nullptr, nullptr)
                        : pFileOp->CopyItem(pSrcItem.Get(), pDestItem.Get(), nullptr, nullptr);
                    if (SUCCEEDED(hrOp)) {
                        ++queued;
                    }
                }
            }

            if (queued > 0) {
                hr = pFileOp->PerformOperations();
                pFileOp->GetAnyOperationsAborted(&aborted);
                succeeded = SUCCEEDED(hr) && !aborted;
            }
        }
    }

    if (SUCCEEDED(hrInit)) {
        CoUninitialize();
    }

    if (isMove && succeeded) {
        QApplication::clipboard()->clear();
        m_cutPaths.clear();

        QSet<QString> movedLower;
        for (const QString& src : validPaths) {
            movedLower.insert(src.toLower());
        }

        for (int i = ui->listResults->count() - 1; i >= 0; --i) {
            QListWidgetItem* item = ui->listResults->item(i);
            const QString fullPath = item->data(FileItemDelegate::RoleFullPath).toString();
            if (movedLower.contains(fullPath.toLower())) {
                delete ui->listResults->takeItem(i);
            }
        }

        refreshCutMarks();
        updateClipboardState();
        updateStatusLabel();
    }

    const QString destName = QFileInfo(destDir).fileName().isEmpty() ? destDir : QFileInfo(destDir).fileName();
    if (aborted) {
        showStatusMessage(tr("Paste cancelled"));
    } else if (!succeeded) {
        showStatusMessage(tr("Paste failed"));
    } else if (isMove) {
        showStatusMessage(tr("Moved %1 item(s) to %2").arg(validPaths.size()).arg(destName));
    } else {
        showStatusMessage(tr("Copied %1 item(s) to %2").arg(validPaths.size()).arg(destName));
    }
}
