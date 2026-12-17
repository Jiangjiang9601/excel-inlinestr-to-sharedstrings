#!/bin/bash
# ExcelFastFix macOS double-click launcher
# Uses macOS native Finder dialogs (osascript) + Python 3 stdlib CLI (no third-party deps).

set -u

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
CLI_PY="$SCRIPT_DIR/../cli/excel_fast_fix.py"

if ! command -v python3 >/dev/null 2>&1; then
  osascript -e 'display dialog "未检测到 python3。请先安装 Xcode Command Line Tools 或 Python 3。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
  exit 1
fi

if [ ! -f "$CLI_PY" ]; then
  osascript -e 'display dialog "未找到 cli/excel_fast_fix.py，请保留完整的仓库目录结构。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
  exit 1
fi

# 1. Choose input mode (files or folder)
MODE=$(osascript -e 'button returned of (display dialog "请选择要处理的 Excel 来源：" buttons {"取消", "选择文件夹", "选择文件"} default button "选择文件" with title "ExcelFastFix")' 2>/dev/null)
if [ -z "$MODE" ] || [ "$MODE" = "取消" ]; then
  exit 0
fi

INPUT_ARGS=()
if [ "$MODE" = "选择文件" ]; then
  SELECTED=$(osascript -e 'set fs to choose file with prompt "选择要处理的 Excel 文件（可按 Command 多选）" of type {"xlsx", "xlsm"} with multiple selections allowed
set out to ""
repeat with f in fs
  set out to out & POSIX path of f & linefeed
end repeat
return out' 2>/dev/null)
  if [ -z "$SELECTED" ]; then
    exit 0
  fi
  while IFS= read -r line; do
    if [ -n "$line" ]; then
      INPUT_ARGS+=("--in" "$line")
    fi
  done <<< "$SELECTED"
else
  FOLDER=$(osascript -e 'POSIX path of (choose folder with prompt "选择源文件夹（含子文件夹）")' 2>/dev/null)
  if [ -z "$FOLDER" ]; then
    exit 0
  fi
  INPUT_ARGS+=("--in" "$FOLDER")
fi

# 2. Choose output folder
OUT_DIR=$(osascript -e 'POSIX path of (choose folder with prompt "选择输出文件夹（不会修改原文件）")' 2>/dev/null)
if [ -z "$OUT_DIR" ]; then
  exit 0
fi

# 3. Choose optional cleaning rules (default: standard inlineStr conversion only)
CLEAN_CHOICES=$(osascript -e 'choose from list {"取消合并单元格并填充值", "删除顶部空白行（使标题行置顶）", "覆盖已存在的输出文件"} with title "ExcelFastFix" with prompt "可选预处理（不选则仅做 inlineStr → sharedStrings 转换，按 Command 可多选）：" with multiple selections allowed and empty selection allowed' 2>/dev/null)
if [ "$CLEAN_CHOICES" = "false" ]; then
  exit 0
fi

EXTRA_ARGS=()
if echo "$CLEAN_CHOICES" | grep -q "取消合并单元格并填充值"; then
  EXTRA_ARGS+=("--unmerge")
fi
if echo "$CLEAN_CHOICES" | grep -q "删除顶部空白行"; then
  EXTRA_ARGS+=("--trim-top-empty")
fi
if echo "$CLEAN_CHOICES" | grep -q "覆盖已存在的输出文件"; then
  EXTRA_ARGS+=("--overwrite")
fi

# 4. Optional skip top N rows
SKIP_ROWS=$(osascript -e 'text returned of (display dialog "如需强制跳过顶部前 N 行（例如顶部有表名/说明行），请输入数字；不需要请保持 0：" default answer "0" buttons {"取消", "开始处理"} default button "开始处理" with title "ExcelFastFix")' 2>/dev/null)
if [ -z "$SKIP_ROWS" ]; then
  exit 0
fi
if ! [[ "$SKIP_ROWS" =~ ^[0-9]+$ ]]; then
  osascript -e 'display dialog "跳过行数必须是非负整数（如 0、1、2）。" buttons {"确定"} default button 1 with icon stop with title "ExcelFastFix"'
  exit 1
fi
if [ "$SKIP_ROWS" -gt 0 ]; then
  EXTRA_ARGS+=("--skip-top-rows" "$SKIP_ROWS")
fi

echo "========================================"
echo "ExcelFastFix 开始处理"
echo "输出目录：$OUT_DIR"
echo "========================================"

if [ "${#EXTRA_ARGS[@]}" -gt 0 ]; then
  python3 "$CLI_PY" "${INPUT_ARGS[@]}" --out "$OUT_DIR" "${EXTRA_ARGS[@]}"
else
  python3 "$CLI_PY" "${INPUT_ARGS[@]}" --out "$OUT_DIR"
fi
EXIT_CODE=$?

echo "========================================"
if [ "$EXIT_CODE" -eq 0 ]; then
  echo "处理完成！"
else
  echo "处理结束（存在失败项，退出码：$EXIT_CODE）"
fi
echo ""
read -n 1 -s -r -p "按任意键关闭窗口..."
echo ""
exit "$EXIT_CODE"
