# AGENTS.md

## Version Bump Checklist

When updating the application version number (e.g., `0.3.0`), update **all** of the following files together:

1. **`Version.h`** (single source of truth for compiled binaries)
   - `EXPLORER_SELECTOR_VERSION_MAJOR`
   - `EXPLORER_SELECTOR_VERSION_MINOR`
   - `EXPLORER_SELECTOR_VERSION_PATCH`
   - `EXPLORER_SELECTOR_VERSION_BUILD`
   - `EXPLORER_SELECTOR_VERSION_STRING` (e.g., `"0.3.0"`)
   - `EXPLORER_SELECTOR_VERSION_STRING_4` (e.g., `"0.3.0.0"`)
2. **`AppxManifest.xml`**
   - Update `<Identity ... Version="X.Y.Z.0" />`.
3. **`CHANGELOG.md` and `CHANGELOG_EN.md`**ㄒㄧㄚ
   - Add a new `## [X.Y.Z] - YYYY-MM-DD` section at the top in both files.
4. **`README.md` and `README_en.md`**
   - Update the version line near the top (`版本：X.Y.Z` / `Version: X.Y.Z`).

### Files That Read `Version.h` Automatically (Do Not Hard-code Versions)

These files pull the version from `Version.h` automatically—no manual edits needed:

- `ExplorerSelector/main.cpp` (`QApplication::setApplicationVersion(...)`, displayed in the About section of `SettingsDialog`)
- `ExplorerSelector/ExplorerSelector.rc` (EXE file/product version resource)
- `SelectorExplorerPlugin/SelectorExplorerPlugin.rc` (DLL file/product version resource)
- `package.ps1` (reads `Version.h` when packaging)

### Rebuild After Updating Version

Because the About dialog and Windows version resources compile `Version.h` into the binaries, **rebuild after changing `Version.h`** so the running app shows the new version (for both `Debug | x64` and `Release | x64` as applicable).

If publishing a release via GitHub Actions, ensure the Git tag matches `vX.Y.Z`.

## Localization (i18n) Checklist

Whenever modifying the GUI (`.ui` files, new dialogs/widgets, or `tr(...)` strings):

1. **Update `.ts` files** with new or modified source strings:
   - `ExplorerSelector/i18n/explorerselector_zh_TW.ts` (Traditional Chinese; auto-updated by `lupdate` during build via `ExplorerSelector.vcxproj`)
   - `ExplorerSelector/i18n/explorerselector_ja.ts` (Japanese; auto-updated by `lupdate` during build via `ExplorerSelector.vcxproj`)
2. **Translate all new strings** in both `.ts` files instead of leaving them `type="unfinished"` (brand names and URLs may remain in English).
3. **Regenerate `.qm` files** by rebuilding (or running `lrelease`) so both `explorerselector_zh_TW.qm` and `explorerselector_ja.qm` stay in sync.


