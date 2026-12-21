"""Generate a deck's background images with Google Gemini from a prompt spec.

    python gemini_images.py --spec images.py --out img/          # every image not made yet
    python gemini_images.py --spec images.py --only hero war     # (re)make just these
    python gemini_images.py --spec images.py --force             # remake all
    python gemini_images.py --list-models                        # image models the key can use
    python gemini_images.py --spec images.py --model gemini-3-pro-image   # pick a model

The spec is a Python file defining STYLE (a string appended to every prompt, so the deck shares
one look) and IMAGES = {name: dict(prompt=..., aspect="16:9" | "4:3", fallback=dict(...))}.
`fallback` holds backdrop.scene() arguments for a placeholder while the image does not exist.
Use aspect "4:3" for title_reveal images (the camera tilts down them).

Image models have no free-tier quota: the key's Google Cloud project needs billing enabled
(about 4-5 US cents per image with the flash model). The script stops at once if it has none.

The key is read from the GEMINI_API_KEY environment variable, or from the line
GEMINI_API_KEY=... in %USERPROFILE%\\.config\\gemini\\.env. It is never printed.
"""
from __future__ import annotations

import argparse
import base64
import io
import json
import os
import re
import sys
import time
import urllib.error
import urllib.request

from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))


def load_spec(path):
    import importlib.util
    spec = importlib.util.spec_from_file_location("deck_images", os.path.abspath(path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod.IMAGES, getattr(mod, "STYLE", "")

API = "https://generativelanguage.googleapis.com/v1beta"
KEY_FILES = [os.path.join(os.path.expanduser("~"), ".config", "gemini", ".env"),
             os.path.join(os.path.expanduser("~"), ".config", "watch", ".env")]


def load_key() -> str:
    for var in ("GEMINI_API_KEY", "GOOGLE_API_KEY"):
        if os.environ.get(var, "").strip():
            return os.environ[var].strip()
    for path in KEY_FILES:
        if os.path.exists(path):
            with open(path, encoding="utf-8-sig") as f:
                for line in f:
                    m = re.match(r"\s*(?:export\s+)?(?:GEMINI_API_KEY|GOOGLE_API_KEY)\s*=\s*(.+?)\s*$", line)
                    if m and m.group(1).strip("'\""):
                        return m.group(1).strip("'\"")
    sys.exit("No Gemini key found. Paste it after GEMINI_API_KEY= in " + KEY_FILES[0])


class ApiError(RuntimeError):
    def __init__(self, code, message):
        super().__init__(f"HTTP {code}: {message}")
        self.code, self.message = code, message


def call(method: str, path: str, key: str, body=None, timeout=300):
    data = json.dumps(body).encode("utf-8") if body is not None else None
    req = urllib.request.Request(API + path, data=data, method=method,
                                 headers={"x-goog-api-key": key, "Content-Type": "application/json"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", "replace")
        try:
            msg = json.loads(raw)["error"]["message"]
        except Exception:
            msg = raw
        raise ApiError(e.code, msg[:600]) from None


def image_models(key: str):
    """[(name, kind)] of models that can make images, best default first."""
    models, token = [], ""
    while True:
        r = call("GET", "/models?pageSize=1000" + (f"&pageToken={token}" if token else ""), key)
        models += r.get("models", [])
        token = r.get("nextPageToken")
        if not token:
            break
    ranked = []
    for m in models:
        name = m["name"].split("/")[-1]
        methods = m.get("supportedGenerationMethods", [])
        if name.startswith("gemini") and "image" in name and "generateContent" in methods:
            kind = "gemini"
        elif name.startswith("imagen") and "predict" in methods:
            kind = "imagen"
        else:
            continue
        v = re.search(r"(\d+(?:\.\d+)?)", name)
        version = float(v.group(1)) if v else 0.0
        stable = not any(t in name for t in ("preview", "exp"))
        # default: newest Gemini *flash* image model (cheap, good); then Gemini pro; then Imagen
        tier = 2 if (kind == "gemini" and "flash" in name) else 1 if kind == "gemini" else 0
        if "lite" in name:          # lite models trade quality for speed: last resort
            tier = -1
        ranked.append(((tier, version, stable), name, kind))
    ranked.sort(reverse=True)
    return [(n, k) for _, n, k in ranked]


def generate(key: str, model: str, kind: str, prompt: str, aspect: str) -> bytes:
    if kind == "imagen":
        r = call("POST", f"/models/{model}:predict", key,
                 {"instances": [{"prompt": prompt}], "parameters": {"sampleCount": 1, "aspectRatio": aspect}})
        preds = r.get("predictions") or []
        if not preds or "bytesBase64Encoded" not in preds[0]:
            raise RuntimeError("no image returned (the prompt may have been filtered)")
        return base64.b64decode(preds[0]["bytesBase64Encoded"])

    config = {"responseModalities": ["IMAGE"], "imageConfig": {"aspectRatio": aspect}}
    if "pro" in model:
        config["imageConfig"]["imageSize"] = "2K"
    attempts = [config,
                {"responseModalities": ["TEXT", "IMAGE"], "imageConfig": {"aspectRatio": aspect}},
                {"responseModalities": ["TEXT", "IMAGE"]}]
    last = None
    for cfg in attempts:
        text = prompt if "imageConfig" in cfg else f"{prompt} Aspect ratio {aspect}, landscape."
        try:
            r = call("POST", f"/models/{model}:generateContent", key,
                     {"contents": [{"role": "user", "parts": [{"text": text}]}], "generationConfig": cfg})
        except ApiError as e:
            if e.code == 400 and re.search(r"modalit|imageConfig|image_config|imageSize|aspect", e.message, re.I):
                last = e
                continue          # this model wants a different config; try the next one
            raise
        cands = r.get("candidates") or []
        notes = []
        for c in cands:
            for part in (c.get("content") or {}).get("parts", []):
                blob = part.get("inlineData") or part.get("inline_data")
                if blob and blob.get("data"):
                    return base64.b64decode(blob["data"])
                if part.get("text"):
                    notes.append(part["text"].strip())
            if c.get("finishReason"):
                notes.append("finishReason=" + c["finishReason"])
        fb = r.get("promptFeedback", {}).get("blockReason")
        raise RuntimeError("no image returned" + (f" (blocked: {fb})" if fb else "")
                           + (": " + " | ".join(notes)[:300] if notes else ""))
    raise last or RuntimeError("model refused every request format")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--only", nargs="+", metavar="NAME", help="image names from images.py")
    ap.add_argument("--force", action="store_true", help="remake images that already exist")
    ap.add_argument("--model", help="model id (default: best image model your key can use)")
    ap.add_argument("--list-models", action="store_true")
    ap.add_argument("--spec", help="python file with IMAGES (and STYLE)")
    ap.add_argument("--out", default="img")
    a = ap.parse_args()

    key = load_key()
    try:
        models = image_models(key)
    except ApiError as e:
        sys.exit(f"Could not reach Gemini with this key: {e}")
    if a.list_models:
        for n, k in models:
            print(f"{n}  ({k})")
        return
    if a.model:
        kind = "imagen" if a.model.startswith("imagen") else "gemini"
        model = a.model
    elif models:
        model, kind = models[0]
    else:
        sys.exit("This key has no image-generation models. In AI Studio, enable billing for the key's project.")
    print(f"model: {model}", flush=True)

    if not a.spec:
        sys.exit("--spec is required (a python file defining IMAGES and STYLE)")
    IMAGES, STYLE = load_spec(a.spec)
    names = a.only or list(IMAGES)
    unknown = [n for n in names if n not in IMAGES]
    if unknown:
        sys.exit(f"unknown image name(s): {', '.join(unknown)}. Known: {', '.join(IMAGES)}")
    os.makedirs(a.out, exist_ok=True)
    made, failed = [], []
    for name in names:
        spec = IMAGES[name]
        path = os.path.join(a.out, name + ".jpg")
        if os.path.exists(path) and not a.force:
            print(f"skip  {name} (exists)", flush=True)
            continue
        prompt = f"{spec['prompt']} {STYLE}"
        for attempt in range(4):
            try:
                t0 = time.time()
                data = generate(key, model, kind, prompt, str(spec.get("aspect", "16:9")))
                im = Image.open(io.BytesIO(data)).convert("RGB")
                im.save(path, quality=93)
                print(f"done  {name}  {im.size[0]}x{im.size[1]}  {time.time() - t0:.0f}s", flush=True)
                made.append(name)
                break
            except ApiError as e:
                if e.code == 429 and re.search(r"limit:\s*0\b|free.?tier", e.message, re.I):
                    sys.exit(f"FAIL  {name}: this key's plan has no quota for {model}.\n"
                             "Fix: in Google AI Studio, open the key's project and set up billing "
                             "(https://aistudio.google.com/usage), then run this again.")
                if e.code in (429, 500, 502, 503, 504) and attempt < 3:
                    wait = 20 * (attempt + 1)
                    print(f"wait  {name}: {e} - retrying in {wait}s", flush=True)
                    time.sleep(wait)
                    continue
                print(f"FAIL  {name}: {e}", flush=True)
                failed.append(name)
                if e.code in (400, 401, 403) and not made:
                    sys.exit("Stopping: the key or model was refused (see the message above).")
                break
            except Exception as e:  # noqa: BLE001
                print(f"FAIL  {name}: {e}", flush=True)
                failed.append(name)
                break
        time.sleep(1)
    print(f"\n{len(made)} made, {len(failed)} failed" + (f": {', '.join(failed)}" if failed else ""))
    sys.exit(1 if failed else 0)


if __name__ == "__main__":
    main()
