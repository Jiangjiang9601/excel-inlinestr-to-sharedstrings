# ExcelFastFix

## Excel imports into memoQ / Trados show 0 words and empty cells?

Opening and saving the workbook in Excel makes it work? Then the cells use **inline strings** (`inlineStr`),
which the translation tool's Excel filter cannot read. This tool batch-converts inline strings to shared
strings (same result as saving in Excel) — double-click to run, no Excel needed, about 4 ms per file.

Convert cells stored as **inline strings** (`t="inlineStr"`) in an XLSX workbook into
**shared strings** (`t="s"`), so that memoQ's **Multilingual Delimited Text** / Trados Excel filter can read them
(without it, such cells import as empty and the word count is 0).

It rewrites the XLSX structure directly — **Microsoft Excel is not required**.

**Chinese:** [README.md](README.md)

## Features

- Finds every `t="inlineStr"` cell, moves the text into `xl/sharedStrings.xml` (deduplicated),
  rewrites the cell as `t="s"` + index.
- Creates `xl/sharedStrings.xml` when missing and adds the required `[Content_Types].xml` and
  `xl/_rels/workbook.xml.rels` entries.
- Leaves styles, formulas, charts, merged cells untouched; **source files are never modified**.
- Two UI editions: Chinese (`ExcelFastFix.exe`) and English (`ExcelFastFix_EN.exe`).
- Drag & drop files/folders; recursive; keeps the folder structure.

## Requirements

- Windows 10 / 11
- .NET Framework 4.x (included in Windows)
- Microsoft Excel is **not** needed to run the tool

## Usage

1. Run `dist\ExcelFastFix.exe` (Chinese UI) or `dist\ExcelFastFix_EN.exe` (English UI)
2. Drag an xlsx file or folder onto the dashed box (or use "Select Folder" / "Select Files")
3. Choose an output folder (keep it separate from the source)
4. Click Start
5. Import the files from the output folder into memoQ with the Multilingual Delimited Text filter

## Why

XLSX cells can store text as shared strings (`t="s"`), formula results (`t="str"`) or inline strings
(`t="inlineStr"`). memoQ's Multilingual Delimited Text filter (and Trados' Excel filter) handles the first two but not inline
strings, so those cells come in empty (0 words) and some files also fail on export. Feishu/Lark
exports use inline strings. The cause was confirmed by the memoQ developers; they described two
possible future fixes (convert inlineStr to shared strings inside the filter, or support inlineStr
natively) — no schedule was given. This tool applies the same conversion outside memoQ in the meantime.
See [docs/CODE_NOTES.zh-CN.md](docs/CODE_NOTES.zh-CN.md) (Chinese).

## Repository layout

| Path | Description |
|---|---|
| `src/ExcelFastFix.cs` | Chinese UI source (C#, .NET Framework 4.x, no third-party dependencies) |
| `src/ExcelFastFix_EN.cs` | English UI source (UI text/font differ only) |
| `dist/ExcelFastFix.exe` | Chinese UI build |
| `dist/ExcelFastFix_EN.exe` | English UI build |
| `build.ps1`, `build.bat` | Build scripts (.NET Framework 4.x `csc`) |
| `docs/USAGE.en.md` | Usage guide (English) |
| `docs/USAGE.zh-CN.md` | Usage guide (Chinese) |
| `docs/CODE_NOTES.zh-CN.md` | Code notes (Chinese) |
| `examples/` | Synthetic samples (see `examples/README.md`) |
| `CHANGELOG.md` | Change history |

## Build

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

## Verify

Import the converted file into memoQ with the Multilingual Delimited Text filter:
if words are counted, the fix worked; if it is still 0, something else is involved.

## Known limits

- Files over 120 MB are skipped (the whole XML is loaded into memory)
- Legacy `.xls` (binary format) is not processed
- Encrypted / password-protected xlsx files fail
- Rich-text runs (`<r>`) are flattened to plain text (translation is unaffected)
- Verified with Feishu/Lark exports only

## License

[MIT](LICENSE)
