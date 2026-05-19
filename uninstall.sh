#!/usr/bin/env bash
# Removes the visitor-kit scripts and PATH symlinks.
# Keeps your data: ~/Visitors/ and ~/.zeroclaw/people/store.json are NOT touched.
set -euo pipefail

ZC_HOME="$HOME/.zeroclaw"

for d in /opt/homebrew/bin /usr/local/bin "$HOME/.local/bin"; do
  for n in zc zc-analyze; do
    if [ -L "$d/$n" ]; then rm -f "$d/$n"; echo "removed symlink $d/$n"; fi
  done
done

rm -f "$ZC_HOME/visitor_pipeline.py" \
      "$ZC_HOME/bin/zc" "$ZC_HOME/bin/zc-analyze"
echo "removed scripts from $ZC_HOME"

echo
echo "Kept (delete manually if you want them gone):"
echo "  ~/Visitors/                       (Excel log + PowerPoint decks)"
echo "  ~/.zeroclaw/people/store.json     (known-visitor database)"
echo "  ~/.zeroclaw/workspace/AGENTS.md   (optional native-agent directive)"
echo "  the Ollama model ($(echo "${ZC_VLM_MODEL:-qwen2.5vl:3b}")) — remove with: ollama rm ${ZC_VLM_MODEL:-qwen2.5vl:3b}"
