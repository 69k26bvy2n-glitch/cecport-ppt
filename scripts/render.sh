#!/bin/bash
# QA 渲染器（PowerPoint 容器 PDF → PDFKit PNG），工程持久版
set -euo pipefail
INPUT="$1"; OUTDIR="$2"; WIDTH="${3:-1600}"
ABS_IN="$(cd "$(dirname "$INPUT")" && pwd)/$(basename "$INPUT")"
mkdir -p "$OUTDIR"; ABS_OUT="$(cd "$OUTDIR" && pwd)"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
# 两个临时文件分别用独立变量：早先复用同一个 PPT_WORK，trap 只认最后赋值，
# 导致容器里的 qa-input-*.pptx 永远删不掉（实测积到 31 个 / 275MB）。
PPT_IN=""; PDF_TMP=""
cleanup() {
  [ -n "${PPT_IN:-}" ] && rm -f "$PPT_IN" 2>/dev/null
  [ -n "${PDF_TMP:-}" ] && rm -f "$PDF_TMP" 2>/dev/null
  return 0
}
trap cleanup EXIT
CT="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/tmp/qa-render.pdf"
# 复制成容器内唯一文件名再打开：避免 PowerPoint 状态恢复/同名旧窗口导致 open 只激活旧稿
PPT_IN="$HOME/Library/Containers/com.microsoft.Powerpoint/Data/tmp/qa-input-$(date +%s)-$$.pptx"
PPT_NAME="$(basename "$PPT_IN")"
cp "$ABS_IN" "$PPT_IN"
T0=$(date +%s)
if ! osascript <<EOF
with timeout of 300 seconds
  tell application "Microsoft PowerPoint"
      activate
      open POSIX file "$PPT_IN"
      delay 4
      set activeName to name of active presentation
      if activeName is not "$PPT_NAME" then error "PowerPoint 未激活本次输入（实际： " & activeName & "）" number 1
      save active presentation in (POSIX file "$CT") as save as PDF
      delay 3
      close active presentation saving no
  end tell
end timeout
EOF
then
  echo "PPT 未成功打开本次输入或导出失败"; exit 3
fi
if [ ! -s "$CT" ] || [ "$(stat -f %m "$CT" 2>/dev/null || echo 0)" -lt $((T0 - 3)) ]; then
  echo "PPT 未产出新 PDF"; exit 3
fi
mkdir -p "$ABS_OUT/slides"
PDF_TMP="$(mktemp /tmp/qa-render.XXXXXX)"
cp "$CT" "$PDF_TMP"
osascript -l JavaScript "$SCRIPT_DIR/pdf2png.js" "$PDF_TMP" "$ABS_OUT/slides" "$WIDTH" >/dev/null
echo "done: $ABS_OUT/slides/"
