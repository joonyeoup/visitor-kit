#!/usr/bin/env bash
# visitor-kit installer. Idempotent — safe to re-run.
# Sets up: Ollama + vision model, Python deps, scripts in ~/.zeroclaw,
# and `zc` / `zc-analyze` commands on your PATH.
set -euo pipefail

KIT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
ZC_HOME="$HOME/.zeroclaw"
VIS_MODEL="${ZC_VLM_MODEL:-qwen2.5vl:3b}"
OS="$(uname -s)"

say()  { printf '\033[1;36m==>\033[0m %s\n' "$*"; }
warn() { printf '\033[1;33m[!]\033[0m %s\n' "$*"; }
die()  { printf '\033[1;31m[x]\033[0m %s\n' "$*" >&2; exit 1; }

# ---------------------------------------------------------------- Ollama
ensure_ollama() {
  if ! command -v ollama >/dev/null 2>&1; then
    say "Installing Ollama..."
    if [ "$OS" = "Darwin" ]; then
      command -v brew >/dev/null 2>&1 || die "Homebrew required on macOS: https://brew.sh"
      brew install ollama
    elif [ "$OS" = "Linux" ]; then
      curl -fsSL https://ollama.com/install.sh | sh
    else
      die "Unsupported OS '$OS'. Install Ollama manually: https://ollama.com"
    fi
  else
    say "Ollama already installed."
  fi

  # Start the server if it isn't answering.
  if ! curl -sf http://localhost:11434/api/tags >/dev/null 2>&1; then
    say "Starting Ollama server..."
    if [ "$OS" = "Darwin" ] && command -v brew >/dev/null 2>&1; then
      brew services start ollama >/dev/null 2>&1 || true
    fi
    if ! curl -sf http://localhost:11434/api/tags >/dev/null 2>&1; then
      nohup ollama serve >/tmp/ollama-visitor-kit.log 2>&1 &
    fi
    for _ in $(seq 1 30); do
      curl -sf http://localhost:11434/api/tags >/dev/null 2>&1 && break
      sleep 1
    done
  fi
  curl -sf http://localhost:11434/api/tags >/dev/null 2>&1 \
    || die "Ollama did not become reachable on :11434"
  say "Ollama is up."
}

pull_model() {
  if ollama list 2>/dev/null | awk '{print $1}' | grep -qx "$VIS_MODEL"; then
    say "Vision model '$VIS_MODEL' already present."
  else
    say "Pulling vision model '$VIS_MODEL' (a few GB, one time)..."
    ollama pull "$VIS_MODEL"
  fi
}

# ---------------------------------------------------------------- Python
ensure_python_deps() {
  command -v python3 >/dev/null 2>&1 || die "python3 is required."
  say "Installing Python deps (openpyxl, python-pptx)..."
  if ! python3 -m pip install --upgrade --quiet openpyxl python-pptx 2>/dev/null; then
    python3 -m pip install --user --upgrade --quiet openpyxl python-pptx \
      || die "Failed to install Python deps. Install manually: pip install openpyxl python-pptx"
  fi
}

# ---------------------------------------------------------------- Files
install_files() {
  say "Installing scripts into $ZC_HOME ..."
  mkdir -p "$ZC_HOME/people" "$ZC_HOME/bin" "$ZC_HOME/workspace" "$HOME/Visitors"
  cp "$KIT_DIR/visitor_pipeline.py" "$ZC_HOME/visitor_pipeline.py"
  cp "$KIT_DIR/bin/zc"         "$ZC_HOME/bin/zc"
  cp "$KIT_DIR/bin/zc-analyze" "$ZC_HOME/bin/zc-analyze"
  chmod +x "$ZC_HOME/bin/zc" "$ZC_HOME/bin/zc-analyze"

  if [ ! -f "$ZC_HOME/workspace/AGENTS.md" ]; then
    sed "s#__ZC_HOME__#$ZC_HOME#g" \
      "$KIT_DIR/workspace/AGENTS.md.template" > "$ZC_HOME/workspace/AGENTS.md"
  fi
}

# ---------------------------------------------------------------- PATH
link_onto_path() {
  local target=""
  for d in /opt/homebrew/bin /usr/local/bin "$HOME/.local/bin"; do
    case ":$PATH:" in
      *":$d:"*)
        if [ -d "$d" ] && [ -w "$d" ]; then target="$d"; break; fi
        ;;
    esac
  done
  if [ -z "$target" ]; then
    target="$HOME/.local/bin"
    mkdir -p "$target"
    case ":$PATH:" in
      *":$target:"*) ;;
      *) warn "Add this to your shell profile:  export PATH=\"\$HOME/.local/bin:\$PATH\"" ;;
    esac
  fi
  ln -sf "$ZC_HOME/bin/zc"         "$target/zc"
  ln -sf "$ZC_HOME/bin/zc-analyze" "$target/zc-analyze"
  say "Linked 'zc' and 'zc-analyze' into $target"
}

# ---------------------------------------------------------------- Run
ensure_ollama
pull_model
ensure_python_deps
install_files
link_onto_path

say "Self-test:"
python3 "$ZC_HOME/visitor_pipeline.py" --selftest || true

cat <<EOF

Done. Try it:

  zc "analyze /path/to/photo.jpg, this is Jane"     # plain English
  zc-analyze /path/to/photo.jpg --name "Jane"       # direct

Outputs go to ~/Visitors/ (visitor_log.xlsx, welcome_*.pptx).
Reset everyone to "new": rm ~/.zeroclaw/people/store.json
Note: auto-open of Excel/PowerPoint is macOS-only; on Linux/Windows the
files are still created/updated, just not auto-opened.
EOF
