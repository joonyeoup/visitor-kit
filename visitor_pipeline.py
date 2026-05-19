#!/usr/bin/env python3
"""
Visitor pipeline — local-VLM visitor analysis.

Flow:
  image -> Qwen2.5-VL (local, via Ollama) -> structured metadata + identity key
        -> match against ~/.zeroclaw/people/store.json
              returning -> append row to Excel log + open Excel
              new       -> build a welcome deck + open PowerPoint

Identity matching is VLM-description-only by design. It keys on *stable*
physical attributes the model reports (NOT clothing, which changes day to
day). This is inherently fuzzy: the same person can still miss, and two
similar-looking people can collide. Swap in face embeddings for accuracy.

Usage:
  python3 visitor_pipeline.py /path/to/image.jpg [--name "Jane Doe"]
  python3 visitor_pipeline.py --selftest

Environment overrides:
  OLLAMA_HOST    Ollama base URL (default http://localhost:11434)
  ZC_VLM_MODEL   vision model tag (default qwen2.5vl:3b)

Output: a single JSON object on stdout describing what happened.
"""

import argparse
import base64
import datetime as dt
import hashlib
import json
import os
import subprocess
import sys
import urllib.error
import urllib.request

OLLAMA_URL = os.environ.get("OLLAMA_HOST", "http://localhost:11434").rstrip("/")
MODEL = os.environ.get("ZC_VLM_MODEL", "qwen2.5vl:3b")

ZC_HOME = os.path.expanduser("~/.zeroclaw")
STORE_PATH = os.path.join(ZC_HOME, "people", "store.json")
VISITORS_DIR = os.path.expanduser("~/Visitors")
EXCEL_PATH = os.path.join(VISITORS_DIR, "visitor_log.xlsx")

# Only attributes that are reasonably stable across visits. Clothing,
# expression, pose, and background are deliberately excluded.
STABLE_ATTRS = [
    "apparent_gender",
    "apparent_age_range",
    "hair_color",
    "hair_length",
    "facial_hair",
    "glasses",
    "distinctive_features",
]

PROMPT = (
    "You are a visitor-identification assistant. Look at the person in this "
    "image and respond with ONLY a JSON object, no prose. Schema:\n"
    "{\n"
    '  "person_present": true/false,\n'
    '  "apparent_gender": "male"|"female"|"unclear",\n'
    '  "apparent_age_range": "0-12"|"13-19"|"20-29"|"30-39"|"40-49"|"50-59"|"60+"|"unclear",\n'
    '  "hair_color": short string (e.g. "black","brown","blonde","gray","none"),\n'
    '  "hair_length": "bald"|"short"|"medium"|"long"|"unclear",\n'
    '  "facial_hair": "none"|"stubble"|"moustache"|"beard"|"unclear",\n'
    '  "glasses": "yes"|"no"|"unclear",\n'
    '  "distinctive_features": short string of durable features only '
    "(scars, tattoos on face/neck, freckles); empty string if none,\n"
    '  "description": one or two sentences describing the person and scene\n'
    "}\n"
    "Base attributes only on durable physical traits. Do NOT use clothing, "
    "expression, pose, lighting, or background for the attributes."
)


def _err(msg, **extra):
    out = {"status": "error", "error": msg}
    out.update(extra)
    print(json.dumps(out))
    sys.exit(1)


def _ollama_chat(image_b64):
    body = json.dumps(
        {
            "model": MODEL,
            "stream": False,
            "format": "json",
            # Unload the vision model right after this single call so it frees
            # RAM (matters on memory-constrained machines, e.g. 16 GB).
            "keep_alive": 0,
            "options": {"temperature": 0},
            "messages": [
                {"role": "user", "content": PROMPT, "images": [image_b64]}
            ],
        }
    ).encode()
    req = urllib.request.Request(
        f"{OLLAMA_URL}/api/chat",
        data=body,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=180) as resp:
            payload = json.loads(resp.read().decode())
    except urllib.error.URLError as e:
        _err(
            f"Could not reach Ollama at {OLLAMA_URL} ({e}). "
            "Is the Ollama service running and the model pulled?"
        )
    except Exception as e:  # noqa: BLE001
        _err(f"Ollama request failed: {e}")
    content = (payload.get("message") or {}).get("content", "")
    try:
        return json.loads(content)
    except json.JSONDecodeError:
        start, end = content.find("{"), content.rfind("}")
        if start != -1 and end != -1 and end > start:
            try:
                return json.loads(content[start : end + 1])
            except json.JSONDecodeError:
                pass
        _err("Model did not return valid JSON.", raw=content[:500])


def _identity_key(meta):
    tokens = []
    for attr in STABLE_ATTRS:
        val = str(meta.get(attr, "")).strip().lower()
        if val and val not in ("unclear", "none", ""):
            tokens.append(f"{attr}={val}")
    tokens.sort()
    canon = "|".join(tokens)
    short = hashlib.sha1(canon.encode()).hexdigest()[:10]
    return short, canon


def _load_store():
    if not os.path.exists(STORE_PATH):
        return {}
    try:
        with open(STORE_PATH) as f:
            return json.load(f)
    except (json.JSONDecodeError, OSError):
        return {}


def _save_store(store):
    os.makedirs(os.path.dirname(STORE_PATH), exist_ok=True)
    tmp = STORE_PATH + ".tmp"
    with open(tmp, "w") as f:
        json.dump(store, f, indent=2)
    os.replace(tmp, STORE_PATH)


def _open_file(mac_app, path):
    """Open `path`. On macOS, launch it in `mac_app` (Excel/PowerPoint).
    On Linux/Windows, open with the default handler. Returns the label of
    what opened it, or None if opening isn't supported/failed."""
    try:
        if sys.platform == "darwin":
            subprocess.Popen(["open", "-a", mac_app, path])
            return mac_app
        if sys.platform.startswith("linux"):
            subprocess.Popen(["xdg-open", path])
            return "default app"
        if sys.platform.startswith("win"):
            os.startfile(path)  # noqa: S606  (Windows-only)
            return "default app"
    except Exception:  # noqa: BLE001
        return None
    return None


def _log_to_excel(name, key, visits, description, ts):
    from openpyxl import Workbook, load_workbook

    os.makedirs(VISITORS_DIR, exist_ok=True)
    if os.path.exists(EXCEL_PATH):
        wb = load_workbook(EXCEL_PATH)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "Visitor Log"
        ws.append(["Returned At", "Name / ID", "Visit #", "Description"])
    ws.append([ts, name or key, visits, description])
    wb.save(EXCEL_PATH)
    return EXCEL_PATH


def _make_pptx(name, key, meta, ts):
    from pptx import Presentation

    os.makedirs(VISITORS_DIR, exist_ok=True)
    prs = Presentation()

    title_slide = prs.slides.add_slide(prs.slide_layouts[0])
    title_slide.shapes.title.text = f"Welcome, {name or 'New Visitor'}!"
    title_slide.placeholders[1].text = f"First seen {ts}"

    body = prs.slides.add_slide(prs.slide_layouts[1])
    body.shapes.title.text = "Visitor Profile"
    tf = body.placeholders[1].text_frame
    tf.text = meta.get("description", "No description available.")
    for attr in STABLE_ATTRS:
        val = meta.get(attr)
        if val and str(val).lower() not in ("unclear", "none", ""):
            p = tf.add_paragraph()
            p.text = f"{attr.replace('_', ' ').title()}: {val}"
            p.level = 1

    note = body.notes_slide.notes_text_frame
    note.text = f"Identity key: {key}"

    safe = (name or key).replace(" ", "_").replace("/", "_")
    path = os.path.join(VISITORS_DIR, f"welcome_{safe}.pptx")
    prs.save(path)
    return path


def selftest():
    result = {"status": "selftest"}
    try:
        import openpyxl  # noqa: F401

        result["openpyxl"] = "ok"
    except ImportError as e:
        result["openpyxl"] = f"MISSING ({e})"
    try:
        import pptx  # noqa: F401

        result["python_pptx"] = "ok"
    except ImportError as e:
        result["python_pptx"] = f"MISSING ({e})"
    try:
        req = urllib.request.Request(f"{OLLAMA_URL}/api/tags")
        with urllib.request.urlopen(req, timeout=10) as resp:
            tags = json.loads(resp.read().decode())
        models = [m.get("name") for m in tags.get("models", [])]
        result["ollama"] = "ok"
        result["models"] = models
        result["model_ready"] = any(
            (m or "").startswith(MODEL.split(":")[0]) for m in models
        )
    except Exception as e:  # noqa: BLE001
        result["ollama"] = f"unreachable ({e})"
    print(json.dumps(result, indent=2))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("image", nargs="?", help="path to image file")
    ap.add_argument("--name", default="", help="optional human name/label")
    ap.add_argument("--selftest", action="store_true")
    args = ap.parse_args()

    if args.selftest:
        selftest()
        return

    if not args.image:
        _err("No image path provided.")
    img_path = os.path.expanduser(args.image)
    if not os.path.isfile(img_path):
        _err(f"Image not found: {img_path}")

    with open(img_path, "rb") as f:
        image_b64 = base64.b64encode(f.read()).decode()

    meta = _ollama_chat(image_b64)

    if not meta.get("person_present", True):
        print(
            json.dumps(
                {
                    "status": "no_person",
                    "description": meta.get("description", ""),
                    "note": "No person detected; no Excel/PowerPoint action taken.",
                }
            )
        )
        return

    key, canon = _identity_key(meta)
    store = _load_store()
    now = dt.datetime.now()
    ts = now.strftime("%Y-%m-%d %H:%M:%S")

    if key in store:
        rec = store[key]
        rec["visits"] = rec.get("visits", 1) + 1
        rec["last_seen"] = ts
        name = args.name or rec.get("name", "")
        if args.name:
            rec["name"] = args.name
        _save_store(store)
        excel_file = _log_to_excel(
            name, key, rec["visits"], meta.get("description", ""), ts
        )
        opened = _open_file("Microsoft Excel", excel_file)
        print(
            json.dumps(
                {
                    "status": "returning",
                    "identity_key": key,
                    "name": name or None,
                    "visits": rec["visits"],
                    "action": "excel_logged",
                    "file": excel_file,
                    "opened_app": opened,
                    "description": meta.get("description", ""),
                    "matched_on": canon,
                }
            )
        )
    else:
        store[key] = {
            "name": args.name,
            "first_seen": ts,
            "last_seen": ts,
            "visits": 1,
            "canon": canon,
            "description": meta.get("description", ""),
            "attributes": {a: meta.get(a) for a in STABLE_ATTRS},
        }
        _save_store(store)
        pptx_file = _make_pptx(args.name, key, meta, ts)
        opened = _open_file("Microsoft PowerPoint", pptx_file)
        print(
            json.dumps(
                {
                    "status": "new",
                    "identity_key": key,
                    "name": args.name or None,
                    "visits": 1,
                    "action": "pptx_created",
                    "file": pptx_file,
                    "opened_app": opened,
                    "description": meta.get("description", ""),
                    "matched_on": canon,
                }
            )
        )


if __name__ == "__main__":
    main()
