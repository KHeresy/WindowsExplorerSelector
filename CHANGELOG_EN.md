# Changelog

## [0.4.2] - 2026-12-26

### Fixed

- Fixed the PowerShell progress window not appearing during Scoop updates by launching the updater script with `ShellExecuteW(..., SW_SHOWNORMAL)` on Windows.

## [0.4.1] - 2026-12-26

### Added

- Added a confirmation dialog before checking for updates on Scoop installations asking whether to run `scoop update` to refresh Scoop buckets first, with a "Don't ask again" checkbox persisted in `QSettings`; if `scoop update` was already run during the check, the updater script skips running it again.
- Added a modal `QProgressDialog` (with a Cancel button) displayed while `scoop update` runs before checking for updates to clearly indicate background progress.

### Changed

- Dynamically updated the Settings dialog's check-update button label based on installation type: `"Check for Updates (Scoop)"` for Scoop installations and `"Check for Updates"` for non-Scoop installations.

### Fixed

- Fixed `SettingsDialog::isScoopInstall()` to check `applicationDirPath()` directly and recognize both Scoop's newer (`scoop-install.json` / `scoop-manifest.json`) and legacy (`install.json` / `manifest.json`) metadata filenames regardless of whether launched from `current\` or a versioned folder, and updated `resolveStableExecutablePath()` to also resolve Windows NTFS junctions via `QFileInfo::junctionTarget()`.

## [0.4.0] - 2026-12-26

### Added

- Added the `--exit` command-line flag to request a graceful exit from the running instance via the existing local IPC (`ExplorerSelectorServer`); exits immediately without launching a new instance if not running, enabling automated shutdown during Scoop update and uninstall hooks.
- Added `SettingsDialog::resolveStableExecutablePath()` and `SettingsDialog::syncAutoStartPath()` to normalize the auto-start executable path to `current\ExplorerSelector.exe` when running under a Scoop-style `current` junction layout, and automatically repair stale or version-pinned registry entries on startup while leaving non-Scoop installations unchanged.
- Added a bottom `QStatusBar` to the search window: the left side displays transient operation status for search, Explorer selection, and copy/cut/paste (in-progress, completed, cancelled, failed, and self/subfolder guards), while the right side persistently shows the current clipboard file count and mode (Copy/Cut/Empty).
- Added a "Check for Updates (Scoop)" button in the Settings dialog that asynchronously compares against the remote Scoop bucket manifest: for Scoop installations, it closes the app, runs `scoop update` in a visible PowerShell progress window, and automatically restarts from the `current` path; for non-Scoop installations, it prompts to open the GitHub Releases page.

### Changed

- Explicitly hid the system tray icon and closed `QLocalServer` on `QCoreApplication::aboutToQuit` to prevent stale tray icons or leftover IPC handles.
- Updated the restart after changing languages to launch via the normalized stable executable path.

## [0.3.0] - 2026-12-25

### Added

- Switched the search result list to a custom `QStyledItemDelegate` with a checkbox before each file name that mirrors the item's selection state (clicking toggles the item without clearing other selections).
- Displayed native file and folder icons in the result list while storing full paths and directory metadata.
- Added hover action buttons on the right side of each row: Cut and Copy, plus Paste into folder for directories.
- Implemented Windows Explorer-compatible clipboard formats (`CF_HDROP` and `Preferred DropEffect`) with dimmed visual feedback for cut items.
- Implemented paste operations via Windows `IFileOperation` with undo support (`FOF_ALLOWUNDO`), self/subfolder paste guards, and automatic list updates after moves.
- Added list-scoped shortcuts (`Ctrl+C`, `Ctrl+X`, `Ctrl+V` scoped to `listResults` so the search box is unaffected) and a right-click context menu.

### Fixed

- Fixed unreadable file names and button icons in selected rows under Qt 6's `windows11` style, and increased left padding so checkboxes do not touch the selection accent bar.

## [0.2.3] - 2026-12-13

### Changed

- Upgraded Qt to 6.12.1.

## [0.2.2] - 2026-09-12

### Fixed

- Fixed an issue where the first tab was captured instead of the currently active tab when Windows 11 File Explorer has multiple tabs.
- Improved File Explorer tab matching to accurately identify the active tab via `ShellTabWindowClass` Z-order.
- Fixed an issue where selecting files could target an inactive tab when multiple tabs open the same path.

## [0.2.1] - 2026-09-07

### Fixed

- Fixed an issue where the current Explorer window path could not be retrieved after Windows Explorer restarted.
- Improved the Shell Automation COM object lookup while Explorer is rebuilding its COM registrations.
- Added safety checks for COM objects and returned pointers to prevent null-pointer access violations during Explorer restarts.

## [0.2.0] - 2026-09-05

### Added

- Added the `F2` window shortcut to quickly focus the search field and select the current search text.
- Added a GitHub Actions automated build workflow.
- Added the LGPL license document `LICENSE`.
- Added application and Shell Extension version information.

### Changed

- Upgraded Qt from 6.10.1 to 6.11.2.
- Updated README and README_en.md with additional information about resident search, the optional plugin, installation, and build requirements.
- Updated `package.ps1` to use the `QT_ROOT_DIR` environment variable for the Qt installation path instead of a hard-coded path.
- Changed the required-file and `windeployqt.exe` checks in `package.ps1` to throw errors directly, preventing the packaging process from continuing when files are missing.
- Enabled Qt deprecated API warning control, with the warning check range set to APIs deprecated before Qt 6.9.
- Added Visual Studio resource project files and Windows x64 release files to the project.

## [0.1.0]

- Baseline version. See the project documentation and source code at that time for detailed functionality.
