# Changelog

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
