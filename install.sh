#!/usr/bin/env sh
# Cai skill /doan va /thuchanh cho Claude Code (macOS / Linux / Git Bash).
#   ./install.sh            -> cai cho ca nhan: ~/.claude/skills
#   ./install.sh --project  -> cai cho du an hien tai: ./.claude/skills
set -e
here="$(cd "$(dirname "$0")" && pwd)"
if [ "$1" = "--project" ]; then dst="$(pwd)/.claude/skills"; else dst="$HOME/.claude/skills"; fi
mkdir -p "$dst"
for name in doan thuchanh; do
    rm -rf "$dst/$name"
    cp -R "$here/skills/$name" "$dst/$name"
    echo "Da cai /$name -> $dst/$name"
done
py=python3; command -v python3 >/dev/null 2>&1 || py=python
echo "Cai thu vien Python (python-docx, latex2mathml)..."
"$py" -m pip install --quiet -r "$here/requirements.txt" || echo "Hay tu chay: $py -m pip install -r requirements.txt"
echo "Xong. Mo Claude Code va go /doan hoac /thuchanh."
