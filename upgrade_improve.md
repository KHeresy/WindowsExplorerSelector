# Scoop 更新流程改善

## 背景

Windows Explorer Selector 是常駐於系統匣的程式。透過 Scoop 更新時，若程式仍在執行，Scoop 會偵測到執行中程序並跳過更新，目前使用者需要先手動關閉程式（可從工作列系統匣圖示的右鍵選單選擇「離開」，或執行 `--exit`），更新後再手動啟動。

## 實測結論：目前暫不採用 Scoop hooks

原本規劃在 `bucket/explorer-selector.json` 加入 `pre_uninstall`（呼叫 `--exit` 關閉程式並記錄狀態）與 `post_install`（依原狀態從 `current\ExplorerSelector.exe` 重啟）。

但在本機實際執行 `scoop update explorer-selector` 測試後，發現 **Scoop 本身的執行順序限制**：

1. 在 Scoop 的 `libexec/scoop-update.ps1` 中：
   - **第 307 行**：會先呼叫 `lib/install.ps1` 的 `test_running_process`（比對 `Get-Process` 中 `Path -like "$processdir\*"`）。
   - **第 351 行**：通過檢查後，才會執行 `pre_uninstall` hook。
2. 在 Scoop 預設設定（未開啟 `ignore_running_processes`）下，只要程式正在執行，`scoop update` 會直接輸出：
   ```text
   ERROR The following instances of "explorer-selector" are still running. Close them and try again.
   Running process detected, skip updating.
   ```
   **`pre_uninstall` 完全不會被執行到**，沒有任何 manifest hook 可以繞過此檢查。
3. 只有在手動開啟 `scoop config ignore_running_processes true` 時，`pre_uninstall` 才會實際被呼叫（實測確認在此設定下可完整完成 `--exit` 關閉 → 更新 → 從 `current\` 重啟）。

由於不希望要求使用者修改全域的 Scoop `ignore_running_processes` 設定，目前**暫不於 Scoop bucket manifest 加入 hooks**。

## 已保留的程式端改善（0.4.0）

雖然暫不使用 Scoop hooks，以下程式端改善仍已保留並可正常使用：

1. **優雅退出指令（`--exit`）**
   - `ExplorerSelector.exe --exit` 會透過既有的 `QLocalSocket` 連線至 `ExplorerSelectorServer` 並送出控制命令（`\x01EXIT`）。
   - 主程式收到後呼叫 `QApplication::quit()`，並於 `aboutToQuit` 隱藏系統匣圖示與關閉 `QLocalServer`（同時解構 `ExplorerHotkeyFilter` 解除全域熱鍵）。
   - 若目前沒有執行中的實體，`--exit` 會直接以 exit code `0` 結束，不會啟動新實體。

2. **穩定執行檔路徑正規化與自動修復（相容 Scoop 與非 Scoop）**
   - `SettingsDialog::resolveStableExecutablePath()` 會檢查 `../current/<exeName>` 是否存在，且其 `canonicalFilePath()` 與目前執行檔相同；若相同則回傳 `../current/ExplorerSelector.exe`，否則原樣回傳目前執行檔路徑。
   - `SettingsDialog::applyAutoStart()` 與切換語言重啟時皆改用此路徑。
   - `main.cpp` 啟動主實體時會呼叫 `SettingsDialog::syncAutoStartPath()`：當使用者已啟用開機自動啟動，且 Registry 內既有路徑已失效（例如舊版目錄已刪除或使用者搬移資料夾）或指向相同實體檔但仍為版本號目錄時，自動更新為穩定路徑。

## 替代方案（供後續參考）

1. **更新前先以 `--exit` 關閉程式**
   ```powershell
   & "$env:USERPROFILE\scoop\apps\explorer-selector\current\ExplorerSelector.exe" --exit
   scoop update explorer-selector
   ```
2. **若使用者自行開啟 `scoop config ignore_running_processes true`**
   - 未來若仍想支援自動關閉與重啟，可在 `bucket/explorer-selector.json` 加上以下 hooks：
     ```json
     "pre_uninstall": [
       "$flag = Join-Path $env:TEMP 'explorer-selector-was-running.flag'",
       "Remove-Item $flag -Force -ErrorAction SilentlyContinue",
       "$procs = Get-Process -Name 'ExplorerSelector' -ErrorAction SilentlyContinue",
       "if ($procs) {",
       "    if ($cmd -eq 'update') { New-Item -Path $flag -ItemType File -Force | Out-Null }",
       "    $exe = Join-Path $dir 'ExplorerSelector.exe'",
       "    if (Test-Path $exe) { Start-Process -FilePath $exe -ArgumentList '--exit' -NoNewWindow -Wait }",
       "    $deadline = (Get-Date).AddSeconds(5)",
       "    while ((Get-Process -Name 'ExplorerSelector' -ErrorAction SilentlyContinue) -and (Get-Date) -lt $deadline) {",
       "        Start-Sleep -Milliseconds 200",
       "    }",
       "    if (Get-Process -Name 'ExplorerSelector' -ErrorAction SilentlyContinue) {",
       "        Remove-Item $flag -Force -ErrorAction SilentlyContinue",
       "        error 'ExplorerSelector did not exit in time. Please close it manually and retry.'",
       "        break",
       "    }",
       "}"
     ],
     "post_install": [
       "$flag = Join-Path $env:TEMP 'explorer-selector-was-running.flag'",
       "if ($cmd -eq 'update' -and (Test-Path $flag)) {",
       "    Remove-Item $flag -Force -ErrorAction SilentlyContinue",
       "    $currentExe = Join-Path (Split-Path $dir -Parent) 'current\\ExplorerSelector.exe'",
       "    Start-Process -FilePath $currentExe",
       "}"
     ]
     ```
