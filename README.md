# ExcelFastFix（Excel 快速修复）

## 表格导入 memoQ / Trados 后字数为 0、单元格全空？

用 Excel 打开另存一次就正常？—— 文件里的单元格用了「内联字符串（inlineStr）」，翻译工具的 Excel 过滤器读不到。
本工具把 inlineStr 批量转成 sharedStrings（和 Excel 另存结果一样）：双击即用、不需要装 Excel、约 4 毫秒/文件。

把 XLSX 里存成 `inlineStr`（内联字符串）的单元格转成 `sharedStrings`（共享字符串），
解决 **memoQ「多语言分隔文本（Multilingual Delimited Text）」/ Trados 的 Excel 过滤器导入后字数为 0 / 单元格为空** 的问题。
直接改写文件结构，不依赖 Microsoft Excel。

**English:** [README_EN.md](README_EN.md)

![screenshot](docs/images/screenshot.png)

## 功能

- 找出所有 `t="inlineStr"` 单元格，把文字搬进 `xl/sharedStrings.xml`（同文去重），单元格改成 `t="s"` + 索引；
- `sharedStrings.xml` 不存在时自动新建，并补 `[Content_Types].xml`、`xl/_rels/workbook.xml.rels` 的声明；
- 其余内容（样式、公式、图表、合并单元格）原样保留；**不修改源文件**；
- 中英文两个界面版本；支持拖放文件/文件夹、递归子目录。

## 环境要求

- Windows 10 / 11
- .NET Framework 4.x（系统自带）
- 运行 exe **不需要** Microsoft Excel

## 快速使用

1. 运行 `dist\ExcelFastFix.exe`（中文界面）或 `dist\ExcelFastFix_EN.exe`（English UI）
2. 把 xlsx 文件或文件夹拖进虚线框（或「选择文件夹」/「选择文件」）
3. 选输出目录（建议与源目录分开）
4. 点「开始处理」
5. 用 memoQ 的「多语言分隔文本」过滤器导入输出目录里的文件

## 背景

XLSX 单元格文本有三种存法：`t="s"`（共享字符串）、`t="str"`（公式结果）、`t="inlineStr"`（内联字符串）。
memoQ / Trados 的 Excel 过滤器只支持前两种，**不支持 inlineStr** → 这类单元格导进来是空的（字数 0）；
部分文件导出时也会失败。飞书 / Lark 导出的 xlsx 用的就是 inlineStr。问题已由 memoQ 开发确认；
官方给了两个后续方案（过滤器自动转共享字符串 / 原生支持 inlineStr），尚未给排期。本工具是方案落地前在
memoQ 之外做同样转换的替代方案。详见 [docs/CODE_NOTES.zh-CN.md](docs/CODE_NOTES.zh-CN.md)。

## 仓库结构

| 路径 | 说明 |
|---|---|
| `src/ExcelFastFix.cs` | 中文界面源码（C#，.NET Framework 4.x，无第三方依赖） |
| `src/ExcelFastFix_EN.cs` | 英文界面源码（仅界面文字和字体不同） |
| `dist/ExcelFastFix.exe` | 中文界面成品 |
| `dist/ExcelFastFix_EN.exe` | 英文界面成品 |
| `build.ps1` / `build.bat` | 编译脚本（.NET Framework 4.x `csc`） |
| `docs/USAGE.zh-CN.md` | 使用说明（中文） |
| `docs/USAGE.en.md` | 使用说明（English） |
| `docs/CODE_NOTES.zh-CN.md` | 代码说明：原理、类与方法、处理流程、编译、修改指引 |
| `examples/` | 合成样例（`inlineStr` 原始 / 工具转换后），说明见 `examples/README.md` |
| `CHANGELOG.md` | 变更记录 |

## 编译

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

或双击 `build.bat`。脚本会找到 `%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`，编译两个源码到 `dist\`。

手动编译（中文界面）：

```
csc /target:winexe /out:ExcelFastFix.exe ^
    /r:System.Windows.Forms.dll /r:System.Drawing.dll ^
    /r:System.IO.Compression.dll /r:System.IO.Compression.FileSystem.dll ^
    src\ExcelFastFix.cs
```

## 验证

用「多语言分隔文本」过滤器导入转换后的文件：有字数即修复成功；还是 0 说明还有其它原因（编码、隐藏表、合并单元格等）。
`examples/` 里有现成的合成对照样例（详见 `examples/README.md`）。

## 已知限制

- 超过 120 MB 的文件跳过（整份 XML 读进内存）
- 老版 `.xls`（二进制）不处理
- 加密 / 受密码保护的 xlsx 会失败
- 富文本多段（`<r>`）会被合并成纯文本，局部格式丢失（不影响翻译）
- 目前只在飞书 / Lark 导出的文件上验证过；其它工具导出的未测试

## 许可

[MIT](LICENSE)
