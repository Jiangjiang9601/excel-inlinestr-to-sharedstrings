# 示例文件（合成样例，不含客户数据）

| 文件 | 说明 |
|---|---|
| `sample_inlinestr.xlsx` | 5 KB，1 张表；18 个文本单元格全部存为 `t="inlineStr"`，**没有** `sharedStrings.xml` —— 这就是会出问题的文件形态（和飞书 / Lark 导出的一样） |
| `sample_converted.xlsx` | 用本工具转换 `sample_inlinestr.xlsx` 后的输出：18 个单元格变成 `t="s"`，生成 `sharedStrings.xml`（16 条 `<si>`，同文去重） |

**复现：**

1. 用 memoQ 的「多语言分隔文本（Multilingual Delimited Text）」过滤器导入 `sample_inlinestr.xlsx` → 字数为 0（单元格为空）。
2. 把 `sample_inlinestr.xlsx` 拖进 `dist\ExcelFastFix.exe`（或 `dist\ExcelFastFix_EN.exe`）→ 输出目录得到转换后的文件。
3. 再用同一过滤器导入转换后的文件 → 字数正常。

> 样例里的文字是虚拟内容，仅用于演示。
