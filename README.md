# visitor-kit

Local, free, on-device **visitor analysis**. Point it at a photo of a
person; a local vision model (Qwen2.5-VL via Ollama) describes them, and:

- **New person** → builds a PowerPoint welcome deck and opens it
- **Returning person** → appends a timestamped row to an Excel log and opens it

No cloud, no API keys, no per-request cost. Vision runs entirely on your
machine through [Ollama](https://ollama.com).

## Requirements

- macOS or Linux (Windows works for file output but not auto-open)
- [Ollama](https://ollama.com) — installed automatically by `install.sh`
- Python 3 with `pip`
- ~4 GB free disk for the `qwen2.5vl:3b` model
- ~8 GB+ RAM recommended
- Microsoft Excel / PowerPoint **only** for the auto-open step (macOS).
  Without them the `.xlsx`/`.pptx` files are still created — just not opened.

## Quick start

```bash
git clone <your-repo-url>
cd <repo>/visitor-kit
./install.sh
```

`install.sh` installs/starts Ollama, pulls the vision model, installs the
Python deps, copies the scripts into `~/.zeroclaw/`, and puts `zc` /
`zc-analyze` on your PATH. It's idempotent — safe to re-run.

## Usage

```bash
# Natural language
zc "analyze /path/to/photo.jpg, this is Jane Doe"
zc "who is this person? ~/Pictures/guest.png"

# Direct
zc-analyze /path/to/photo.jpg --name "Jane Doe"

# Health check
zc-analyze --selftest
```

Outputs land in `~/Visitors/`:
- `visitor_log.xlsx` — one row per returning-visitor sighting
- `welcome_<name>.pptx` — a deck per new visitor

Visitor database: `~/.zeroclaw/people/store.json`. Delete it to make
everyone "new" again.

## How it works

```
image ─▶ Qwen2.5-VL (Ollama, local) ─▶ stable-attribute metadata
      ─▶ identity key ─▶ ~/.zeroclaw/people/store.json
            known   ─▶ append to Excel  ─▶ open Excel
            new     ─▶ build .pptx      ─▶ open PowerPoint
```

`zc` is a deterministic natural-language router: visitor requests go
straight to the pipeline; anything else is forwarded to `zeroclaw agent`
(if a `zeroclaw` binary is found) for general chat.

## Known limitations & honest notes

- **Identity matching is VLM-description-only.** It keys on stable
  attributes the model reports (age range, gender, hair, glasses, facial
  hair — clothing is excluded). The *same* image always matches itself, but
  the same person in a different photo can miss, and similar-looking people
  can collide. For robust re-identification, add face embeddings
  (`insightface` / `face_recognition`) — a deliberate future upgrade.
- **Not wired into ZeroClaw's native agent.** `zeroclaw agent -m "analyze
  X"` will *not* reliably trigger this with a local model — small local
  models won't emit ZeroClaw's tool-call format and anchor on its full tool
  list (tested across qwen2.5:3b/7b, llama3.2:3b, multiple dispatchers).
  The reliable interface is `zc` / `zc-analyze`. The native path only
  becomes viable with a frontier API model (Claude/GPT) as the agent brain;
  an optional `workspace/AGENTS.md` directive is installed for that case.
- **Images only.** Video would need ffmpeg frame-sampling into the same
  pipeline (not included).
- **Auto-open is macOS-only.** Linux uses `xdg-open` (default app); Windows
  uses the default handler; otherwise files are just written.

## Uninstall

```bash
./uninstall.sh   # removes scripts + PATH symlinks; keeps your data
```

## Config (env overrides)

- `ZC_VLM_MODEL` — vision model tag (default `qwen2.5vl:3b`)
- `OLLAMA_HOST` — Ollama base URL (default `http://localhost:11434`)
- `ZEROCLAW_BIN` — path to a `zeroclaw` binary for the chat passthrough
