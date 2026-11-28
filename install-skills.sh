#!/usr/bin/env sh
# То же для macOS/Linux: навыки этой папки → ~/.agents/skills (Codex видит их во всех папках).
set -e
src="$(cd "$(dirname "$0")" && pwd)/.agents/skills"
dst="$HOME/.agents/skills"
mkdir -p "$dst"
n=0
for d in "$src"/*/; do name=$(basename "$d"); rm -rf "$dst/$name"; cp -R "$d" "$dst/$name"; n=$((n+1)); done
echo "Готово: $n навыков в $dst. Перезапустите Codex."
