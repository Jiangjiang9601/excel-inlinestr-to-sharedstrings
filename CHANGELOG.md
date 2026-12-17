# Changelog

## 2.6 — 2026-12-17

### Added

- English UI build `ExcelFastFix_EN.exe` (same conversion logic).
- `README_EN.md`, `docs/USAGE.en.md`.
- `LICENSE` (MIT), `.gitignore`, `.gitattributes`.
- Synthetic example files (`examples/sample_inlinestr.xlsx`, `examples/sample_converted.xlsx`).

### Changed

- Source and docs renamed to ASCII file names:
  `ExcelFastFix.cs`, `ExcelFastFix_EN.cs`, `docs/USAGE.zh-CN.md`, `docs/USAGE.en.md`,
  `docs/CODE_NOTES.zh-CN.md`, `docs/images/screenshot.png`.
- Namespace renamed to `ExcelFastFix`; output binary renamed to `ExcelFastFix.exe`.
- Customer sample files replaced with synthetic samples.

## 2.6 — 2026-12-09

### Added

- First release (Chinese UI): rewrites the xlsx structure directly (inlineStr → sharedStrings),
  about 4 ms per file, no Microsoft Excel required.
