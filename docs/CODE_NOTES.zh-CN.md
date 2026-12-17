# ExcelFastFix 代码说明

> 对应版本：v2.6（中文界面 `src\ExcelFastFix.cs`，英文界面 `src\ExcelFastFix_EN.cs`）
> 最后更新：2026-12-17

## 一、背景：为什么要有这个工具

XLSX 单元格里的文字有三种存法：

| 存法 | 标记 | 文字位置 |
|---|---|---|
| 共享字符串 | `t="s"` | `xl/sharedStrings.xml` 里，单元格存索引 |
| 公式结果 | `t="str"` | 单元格内 |
| 内联字符串 | `t="inlineStr"` | 单元格的 `<is>` 里 |

memoQ 的 **多语言分隔文本（Multilingual Delimited Text）过滤器**只处理前两种，**不支持 `inlineStr`**。
结果：用该过滤器导入这类 xlsx 时，单元格是空的，字数为 0；部分文件导出也会失败。

- 飞书 / Lark 导出的 xlsx 用的就是 `inlineStr`，并且没有 `sharedStrings.xml`；
- 同一个文件用「Microsoft Excel」过滤器能读；在 Excel 里打开→另存→关闭（会改写成共享字符串）后也能读。

memoQ 开发 2026-12 的说明给了两个后续修复方案（**未给排期**）：

1. **方案一**：过滤器在处理单元格之前（导入、导出都做），把 `<is>` 搬进 `sharedStrings.xml`，
   单元格改成 `t="s"`；`sharedStrings.xml` 不存在就新建。之后走既有共享字符串代码（含内联格式）。
   导出内容不变，只是文本改为共享字符串存储。—— **和本工具的做法/结果一致**，只是由过滤器自动完成。
2. **方案二**：原生支持 `inlineStr` 并保持内联；导出保留原始结构，但改动面更大、风险更高。

本工具是方案一落地前、在 memoQ 之外对文件做同样转换的**独立工具**。

## 二、总体结构

单文件 WinForms 程序（约 845 行），无第三方依赖，命名空间 `ExcelFastFix`：

```
ExcelFastFix
├── COM 文件夹选择：FileOpenDialogClass / IShellItem / IFileOpenDialog / NativeFolder
├── 自绘控件：FlatButton（圆角按钮）、DropZone（虚线拖放区）
├── MainForm      界面、选文件、线程调度、日志
└── XlsxFix       核心：xlsx 结构改写（静态方法，不依赖 UI）
```

| 类 / 方法 | 说明 |
|---|---|
| `NativeFolder.Pick(title, initial)` | 调 Windows 现代文件夹选择对话框（`IFileOpenDialog` + `FOS_PICKFOLDERS`，带地址栏可粘贴路径）；失败回退 `FolderBrowserDialog` |
| `FlatButton` | 自绘按钮，`Primary` 为蓝色主按钮，重写 `OnPaint` |
| `DropZone` | 虚线面板，`AllowDrop = true`，拖入高亮；`Title`/`Sub` 可换文案，重写 `OnPaint` |
| `MainForm` | 窗口、控件、选择/拖放、开始处理、后台线程、日志 |
| `XlsxFix.Convert(inPath, outPath, out msg)` | 核心转换：读 zip → 改写 inlineStr → 写 zip；返回 `bool`，`msg` 是日志文案 |
| `XlsxFix.PlainText` / `Attr` / `Esc` / `Unesc` | XML 文本提取、属性取值、转义、反转义 |

## 三、界面与交互（MainForm）

### 状态字段

- `pickedFiles`（多选的文件）、`pickedFolder`（整个文件夹）二选一；
- `okCount / failCount / skipCount` 统计；`progressValue / progressMax` 进度条；
- `worker` 后台线程；`stopping`（`volatile bool`，保留字段，当前没有「停止」按钮）。

### 选择

- `PickFolder()` → `NativeFolder.Pick("选择源文件夹（含子文件夹）")`；
- `PickFiles()` → `OpenFileDialog`，过滤 `.xlsx;.xlsm;.xls;.xlsb`；
- 拖放 `HandleDrop` → 有 Excel 文件就按文件选中，否则取第一个文件夹；
- `IsExcel(p)`：扩展名白名单 `.xlsx/.xlsm/.xls/.xlsb`；
- `UpdateSelection()` 更新拖放区文案（已选 N 个文件 / 已选整个文件夹 + 计数）；
- `CollectFiles(dir, result, logErr, exclude)`：递归收集 Excel 文件，跳过输出目录本身（防递归）。

### 开始处理 `StartWork()`

1. 组装待处理文件清单（`pickedFiles` 或 `pickedFolder` 递归），`baseDir` 为相对路径基准；
2. 校验非空、输出目录非空且可创建；
3. 清零计数、置 `stopping=false`、禁用 `btnStart`、设进度上限；
4. 清空日志并写头两行；
5. 起后台线程 `Run(baseDir, dst, files)`。

### 后台 `Run(src, dst, files)`

对每个文件：

```
rel      = 相对 src 的路径（保持目录结构时）
outPath  = dst + rel 或 dst + 文件名（chkKeepTree 决定）
跳过：源=输出；或输出已存在且未勾选「覆盖」
Stopwatch 计时 → XlsxFix.Convert(f, outPath, out msg)
成功 okCount++/失败 failCount++ → Log 一行
progressValue 更新，重绘进度条
```

`finally` 里写「完成」统计，并通过 `BeginInvoke` 重新启用 `btnStart`。

线程安全：`Log()` / `SetStatus()` 都通过 `InvokeRequired` + `BeginInvoke` 回到 UI 线程。
**进度条与日志不阻塞 UI**；`Run` 在单独线程中执行（`IsBackground = true`）。

### 进度条

`progressHost` 自绘：底轨 + 蓝色填充（按 `progressValue/progressMax`）。

## 四、核心转换 `XlsxFix.Convert`

### 常量 / 正则

```
NS_MAIN  = http://schemas.openxmlformats.org/spreadsheetml/2006/main
NS_REL   = http://schemas.openxmlformats.org/officeDocument/2006/relationships
CT_SHARED= application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml
CellRx   = <c\b([^>]*?)(?:/>|>(.*?)</c>)     （单行模式，抓 <c ...>...</c> 或 <c .../>）
TRx      = <t\b[^>]*>(.*?)</t>               （抓 <t> 文本，含 rich run 里的）
```

### 步骤

1. **大小限制**：`FileInfo.Length > 120 MB` 直接失败，`msg = "超过 120 MB，已跳过"`；
2. **读入全部 zip 条目**到 `Dictionary<string, byte[]>`，同时记录原始顺序 `order`；
   缺 `[Content_Types].xml` → 视为无效 xlsx；
3. **读现有共享字符串**：`xl/sharedStrings.xml` 存在时，按 `<si>` 逐个取内部 XML，
   用 `PlainText(inner)` 建 `index`（文本→索引），`si` 列表保存所有 `<si>` 内部内容；
4. **逐张 sheet**（`^xl/worksheets/sheet\d+\.xml$`）：
   - 整个 XML 不含 `inlineStr` → 跳过；
   - 用 `CellRx.Replace` 匹配单元格；属性含 `inlineStr` 的才处理：
     - `text = PlainText(body)`（所有 `<t>` 反转义后拼接）；
     - `index` 里有该文本 → 复用索引；否则新建 `<t xml:space="preserve">` + `Esc(text)` 追加到 `si`；
     - 重写单元格：只保留原 `r`、`s` 属性，加 `t="s"` 和 `<v>索引</v>`；
     - `cells++`；
5. **无转换**（`cells == 0`）：源输出不同路径则复制源文件，`msg = "无需转换，已复制"`；
6. **重建 `sharedStrings.xml`**：
   ```
   <sst xmlns="NS_MAIN" count="cells" uniqueCount="si.Count">
     每个 <si>…</si>
   </sst>
   ```
7. **补声明**：`[Content_Types].xml` 无 `/xl/sharedStrings.xml` 时在 `</Types>` 前加 Override；
   `xl/_rels/workbook.xml.rels` 存在且无 `sharedStrings` 时在 `</Relationships>` 前加 Relationship
   （`Id="rIdSharedStrings"`、Type=NS_REL+`/sharedStrings`、Target=`sharedStrings.xml`）；
8. **写输出**：`ZipArchiveMode.Create`，按原 `order` 写每个条目（新 sharedStrings 追加到末尾），
   `CompressionLevel.Optimal`；
9. `msg = "转换 N 个单元格"`。

### 文本处理细节

- `PlainText`：`TRx` 抓到的所有 `<t>` 内容 `Unesc` 后拼接；一个都没有时回退取 `>([^<]+)<`；
- `Attr(attrs,"r")`：正则 `\bname="([^"]*)"`；
- `Esc`：只转 `& < >`；`Unesc`：处理 `&lt; &gt; &quot; &apos;`、十进制/十六进制数字实体，最后 `&amp;`；
- 单元格自闭合写法（`<c r="A1" t="inlineStr"/>`）也会被匹配（`body` 为空 → 文本为空）。

## 五、编译与依赖

- 目标：**.NET Framework 4.x**，`csc`（`%WINDIR%\Microsoft.NET\Framework64\v4.0.30319\csc.exe`）；
- 引用：`System.dll`、`System.Windows.Forms.dll`、`System.Drawing.dll`、
  `System.IO.Compression.dll`、`System.IO.Compression.FileSystem.dll`；
- 目标类型 `winexe`，`anycpu`，`/optimize+`；
- 无需 Visual Studio、无 NuGet 依赖；源代码兼容 C# 5。

```
powershell -ExecutionPolicy Bypass -File build.ps1
```

（等价命令见根目录 `README.md` 与 `build.ps1`。）

## 六、已知限制 / 注意点

| 项 | 说明 |
|---|---|
| 120 MB 上限 | 整份 XML 读进内存；超过跳过（约 120MB 解压后可能 >1GB） |
| `.xls` 不处理 | 老版二进制格式；需要 Excel 另存 |
| 加密文件 | 受密码保护的 xlsx 读不了，会失败 |
| 富文本 | `<r>` 多段会合并为纯文本，局部格式丢失（对翻译无影响） |
| 单元格其它属性 | 重写时只保留 `r`、`s`，其它属性会丢（正常文件少见） |
| `count` 属性 | 只统计本次转换的 inline 单元格数，不是整份文件的 `t="s"` 引用总数（若原文件已有共享字符串，count 偏小；Excel 通常能容忍） |
| 停止按钮 | 源码保留 `stopping` 字段，但界面没有停止按钮，实际没用 |
| 已验证范围 | 飞书导出文件验证过；其它工具导出的未测 |
| 其他 | 源文件不改；输出已存在默认跳过 |

## 七、修改指引

- **改界面文案**：中文/英文是两个源码文件，界面字符串直接写死，改对应文件里的 `Text = "..."`；
- **加/减支持的文件类型**：改 `MainForm.IsExcel`；
- **改转换行为**（例如保留 `<r>` 富文本、处理别的属性）：改 `XlsxFix.Convert` 中第 4 步
  的重写逻辑与 `si` 追加逻辑，然后用样例文件回归；
- **改输出位置/结构选项**：`MainForm.Run` 中 `outPath` 的拼接（`chkKeepTree`）；
- 改完**同时改中英文两个文件**，再跑 `build.ps1`。

## 八、验证

仓库内的合成样例 `examples\sample_inlinestr.xlsx`（5 KB，1 张表，全部为虚拟文本）：

```
原始：t="inlineStr" 18 个，sharedStrings.xml 不存在
转换后：t="s" 18 个，<si> 16 条（同文去重），inlineStr 0，sharedStrings.xml 已生成
```

早期用飞书导出的真实样例（18 KB，1 张表，未随仓库提供）验证过：

```
原始：t="inlineStr" 787 个 → 转换后 t="s" 787 个、<si> 227 条、inlineStr 0
内容逐格比对：0 差异；Excel / openpyxl 均可打开
```

验证方式：转换后的文件用 memoQ「多语言分隔文本」过滤器导入，字数为正常即修复成功。
实测大文件：23 MB / 1,372,748 单元格约 13.2 秒，内存增量约 314 MB。

## 九、版本记录

| 日期 | 版本 | 变更 |
|---|---|---|
| 2026-12-09 | v2.6 | 中文界面版：直接改写 xlsx 结构（4 ms/文件），不依赖 Excel |
| 2026-12-17 | v2.6-EN | 增加英文界面版 `ExcelFastFix_EN.exe`（仅界面文字/字体不同）；代码入库（本目录） |
