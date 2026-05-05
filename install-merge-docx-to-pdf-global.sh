#!/usr/bin/env bash
set -euo pipefail

source_dir="/Users/jerry/Documents/work/code/claude/cc-test/skills/merge-docx-to-pdf"
target_parent="${CODEX_HOME:-$HOME/.codex}/skills"
target_dir="$target_parent/merge-docx-to-pdf"

if [[ ! -d "$source_dir" ]]; then
  echo "未找到本地技能目录：$source_dir"
  exit 1
fi

mkdir -p "$target_parent"

if [[ -e "$target_dir" ]]; then
  backup_dir="$target_dir.backup.$(date +%Y%m%d-%H%M%S)"
  mv "$target_dir" "$backup_dir"
  echo "已备份旧版本：$backup_dir"
fi

cp -R "$source_dir" "$target_dir"
find "$target_dir" -name "__pycache__" -type d -prune -exec rm -rf {} +
find "$target_dir" -name "*.pyc" -type f -delete
chmod +x "$target_dir/scripts/merge_docx_folder_to_pdf.py"

echo "全局技能安装完成：$target_dir"
echo "重启 Codex 后即可自动发现。"
