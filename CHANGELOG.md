# Changelog

## [0.4.2] - 2026-12-26

### Fixed

- 修正執行 Scoop 更新時 PowerShell 進度視窗未顯示的問題：Windows 平台改用 `ShellExecuteW(..., SW_SHOWNORMAL)` 啟動更新腳本，確保更新期間能看到進度視窗。

## [0.4.1] - 2026-12-26

### Added

- 在 Scoop 安裝環境點擊「透過 Scoop 檢查更新」前，新增確認對話框詢問是否要先執行 `scoop update` 以更新 Scoop buckets，並提供「以後不詢問」選項（儲存於 `QSettings`）；若檢查階段已執行過 `scoop update`，後續更新腳本會略過重複執行。
- 執行 `scoop update` 期間新增模態 `QProgressDialog` 進度對話框（支援取消按鈕），明確反映背景更新作業正在進行。

### Changed

- 設定視窗的檢查更新按鈕文字改為依安裝來源動態顯示：Scoop 環境顯示「透過 Scoop 檢查更新」（`Check for Updates (Scoop)`），非 Scoop 環境顯示「檢查更新」（`Check for Updates`）。

### Fixed

- 修正 `SettingsDialog::isScoopInstall()` 僅檢查舊版 Scoop 檔名（`install.json` / `manifest.json`）與要求目錄名稱必須為 `current` 的問題，改為直接檢查 `applicationDirPath()` 並同時支援新版 Scoop 的 `scoop-install.json` 與 `scoop-manifest.json`（無論從 `current\` 或實際版本號資料夾啟動皆可正確偵測）；同時於 `resolveStableExecutablePath()` 補充 `QFileInfo::junctionTarget()` 比對 Windows NTFS Junction。

## [0.4.0] - 2026-12-26

### Added

- 新增 `--exit` 命令列參數，透過既有本機 IPC（`ExplorerSelectorServer`）要求常駐中的程式優雅退出；若程式未執行則直接結束且不啟動新實體，方便 Scoop 更新與移除流程自動關閉程式。
- 新增 `SettingsDialog::resolveStableExecutablePath()` 與 `SettingsDialog::syncAutoStartPath()`，在 Scoop 等 `current` Junction 安裝結構下自動將開機自動啟動路徑正規化為 `current\ExplorerSelector.exe`，並在啟動時自動修復已失效或仍指向舊版目錄的註冊表路徑（非 Scoop 環境維持原本路徑）。
- 搜尋視窗底部新增 `QStatusBar` 狀態列：左側顯示搜尋、檔案總管選取與複製／剪下／貼上（進行中、完成、取消、失敗與目標防護）等即時操作狀態，右側常駐顯示目前剪貼簿檔案數量與模式（複製／剪下／空）。
- 設定視窗新增「透過 Scoop 檢查更新」功能：非同步比對遠端 Scoop bucket 版本資訊；若為 Scoop 安裝且有新版本，可關閉主程式並於獨立 PowerShell 進度視窗執行 `scoop update` 後自動從 `current` 路徑重啟；若為非 Scoop 安裝，則提供開啟 GitHub Releases 頁面下載。

### Changed

- 退出時於 `QCoreApplication::aboutToQuit` 主動隱藏系統匣圖示並關閉 `QLocalServer`，避免殘留圖示或管道資源。
- 切換語言後重新啟動程式時，改用正規化後的穩定執行檔路徑。

## [0.3.0] - 2026-12-25

### Added

- 搜尋結果清單改用 `QStyledItemDelegate` 繪製，並在檔名前方新增對應選取狀態的 Checkbox（點擊可獨立切換勾選，不影響其他已選項目）。
- 搜尋結果清單顯示原生檔案與資料夾圖示，並儲存完整路徑與資料夾屬性。
- 清單項目右側新增滑鼠懸停操作按鈕：剪下、複製，資料夾項目另提供貼上至此資料夾按鈕。
- 支援與 Windows 檔案總管互通的剪貼簿格式（`CF_HDROP` 與 `Preferred DropEffect`），以及剪下項目的半透明視覺回饋。
- 貼上操作改用 Windows `IFileOperation` 介面執行，支援搬移/複製、復原（`FOF_ALLOWUNDO`）、防止貼至自身或子資料夾，並在搬移完成後自動更新清單。
- 新增清單專用快捷鍵（`Ctrl+C`、`Ctrl+X`、`Ctrl+V`，作用域限定於 `listResults`，不影響搜尋欄）與右鍵選單。

### Fixed

- 修正 Qt 6 `windows11` 樣式下，選取狀態的檔名與按鈕文字因對比不足而無法辨識的問題，並微調左側內距避免 Checkbox 貼近選取強調線。

## [0.2.3] - 2026-12-13

### Changed

- Qt 版本升級至 6.12.1。

## [0.2.2] - 2026-09-12

### Fixed

- 修正 Windows 11 檔案總管包含多個分頁時，會誤抓取第一個分頁而非當前啟動中分頁的問題。
- 改善檔案總管分頁辨識機制，改由 `ShellTabWindowClass` Z-order 正確判定活動分頁。
- 修正於同路徑開啟多個分頁時，選取檔案可能選至非活動分頁的問題。

## [0.2.1] - 2026-09-07

### Fixed

- 修正 Windows 檔案總管重新啟動後，無法取得目前 Explorer 視窗路徑的問題。
- 改善 Shell Automation COM 物件重新建立期間的查找流程。
- 增加 COM 物件與回傳指標的安全檢查，避免 Explorer 重啟期間發生空指標存取違規。

## [0.2.0] - 2026-09-05

### Added

- 新增 `F2` 視窗快捷鍵，可快速將焦點移至搜尋欄並全選目前搜尋文字。
- 新增 GitHub Actions 自動化建置流程。
- 新增 LGPL 授權文件 `LICENSE`。
- 新增應用程式與 Shell Extension 的版本資訊。

### Changed

- Qt 版本由 6.10.1 升級至 6.11.2。
- 更新 README 與 README_en.md，補充常駐搜尋、選用插件、安裝方式及建置需求等說明。
- `package.ps1` 改由環境變數 `QT_ROOT_DIR` 指定 Qt 安裝路徑，不再寫死 Qt 路徑。
- `package.ps1` 的必要檔案與 `windeployqt.exe` 檢查改為直接拋出錯誤，避免封裝流程在檔案缺少時繼續執行。
- 啟用 Qt deprecated API 警告控制，將警告檢查範圍設為 Qt 6.9 以前的 API。
- 新增 Visual Studio 資源專案檔與 Windows x64 發行檔案至專案內容。

## [0.1.0]

- 基準版本。詳細功能請參閱當時的專案文件與原始碼。
