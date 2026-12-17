# Excel Fast Fix (English UI edition)

**File:** `ExcelFastFix_EN.exe` (30 KB)

**Purpose:** Convert cells stored as inline strings (`t="inlineStr"`) in an XLSX workbook into
shared strings (`t="s"`), so that memoQ's **Multilingual Delimited Text** filter can read them.

**Background:** XLSX cells can store text in three ways: shared strings (`t="s"`), formula
results (`t="str"`), and inline strings (`t="inlineStr"`). The Multilingual Delimited Text
filter handles the first two but not inline strings, so such cells import into memoQ as empty
(0 words) and some files also fail on export. Feishu/Lark-exported XLSX files use inline strings.

**How it works:** It rewrites the XLSX structure directly; Microsoft Excel is not required.

**Scope:** Verified with files exported from Feishu/Lark. Other tools' output has not been tested.

---

## Usage

```
1. Double-click ExcelFastFix_EN.exe
2. Select the source folder (or Select Files / drag & drop)
3. Select the output folder (keep it separate from the source folder)
4. Click Start
5. Import the files from the output folder into memoQ
```

**Selection options**

| Method | Result |
|---|---|
| Drag files or folders onto the dashed box | Files → only those; Folder → recursive |
| Select Folder | Modern Windows folder dialog with an address bar |
| Select Files | Ctrl / Shift multi-select |

**Processing rules**

- Recurses into subfolders and preserves the folder structure (`Preserve subfolder structure`).
- Processes only `.xlsx` / `.xlsm` / `.xls` / `.xlsb`.
- Files that need no conversion are copied to the output folder unchanged.
- Existing output files are skipped by default; tick `Overwrite existing output files` to redo.
- Source files are never modified.

---

## What it does / does not do

**Does**

- Finds every `t="inlineStr"` cell.
- Moves the text into `xl/sharedStrings.xml`.
- Rewrites the cell as `t="s"` + index.
- Adds the declarations in `[Content_Types].xml` and `workbook.xml.rels` if missing.
- Leaves everything else (styles, formulas, charts, merged cells) untouched.

**Does not**

- Change text content.
- Change styles or structure, or touch formulas.
- Handle legacy `.xls` (binary format).
- Process files over 120 MB (skipped with a message).

---

## Known limits

- Files over 120 MB are skipped (the whole XML is loaded into memory).
- Legacy `.xls` files are not processed.
- Encrypted / password-protected xlsx files will fail.
- Rich text with multiple runs (`<r>`) is flattened to plain text; formatting is lost
  (no impact on translation, but note it if partial bold inside a cell matters).

---

## Verify

Import the processed file into memoQ with the **Multilingual Delimited Text** filter:

| Result | Meaning |
|---|---|
| Words are counted | Fixed |
| Still 0 | Other factors are involved |

---

## Source and build

**Source:** `src\ExcelFastFix_EN.cs`

```
csc /target:winexe /out:ExcelFastFix_EN.exe ^
    /r:System.Windows.Forms.dll /r:System.Drawing.dll ^
    /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll ^
    ExcelFastFix_EN.cs
```

**Note:** The only differences from the Chinese edition (`ExcelFastFix.cs` / `ExcelFastFix.exe`)
are the interface text and font (English UI, Segoe UI). Conversion logic is identical.
