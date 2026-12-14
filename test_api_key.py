"""
Claude API key tester - finds and explains every common API error.

How to run (from the website folder):
    test-api-key.bat                 (Windows, double-click)
    python test_api_key.py           (any PC)

Where it looks for the key, in this order:
    1. ANTHROPIC_API_KEY (set in settings.bat or the shell)
    2. data/api_key.txt  (the key saved in Admin panel > Settings > API integration)
    3. asks you to paste it (hidden while typing)
Use  python test_api_key.py --ask  to always paste a key (e.g. to test a new key before saving it).

It also checks that the two models chosen in Admin > Settings (Notes and MCQ) are open for this key.
No extra packages needed (uses only built-in Python).
"""

import getpass
import json
import os
import sqlite3
import sys
import urllib.error
import urllib.request
from pathlib import Path

API = "https://api.anthropic.com/v1"
MODEL = "claude-haiku-5-5"  # cheapest current model, good for testing (costs far below Rs 0.01)
HERE = Path(__file__).resolve().parent
DATA = Path(os.environ.get("DATA_DIR", HERE / "data"))
HEADERS_HELP = "  x-api-key: <key>\n  anthropic-version: 2023-06-01\n  content-type: application/json"

FIXES = {
    400: "Bad request. Usually a wrong/old model name, a broken request body, or NO CREDITS "
         "(message says 'credit balance is too low'). Add credits at platform.claude.com > Settings > Billing.",
    401: "Invalid API key. The key is wrong, incomplete, revoked, or has spaces/quotes around it. "
         "Create a NEW key on platform.claude.com/settings/keys, copy the FULL key, and paste it again.",
    403: "Permission denied. The key can't use this resource (workspace/organization limits). "
         "Create the key in the Default workspace, or check the key's scope.",
    404: "Not found. Wrong URL or wrong model name. URL must be https://api.anthropic.com/v1/messages",
    413: "Request too large. Send less text or fewer/smaller files per request.",
    429: "Rate limit or no credits. Wait a minute and retry; also check "
         "platform.claude.com/settings/billing that credits are available.",
    500: "Anthropic server error. Not your fault - retry after a few seconds.",
    529: "Anthropic is overloaded. Not your fault - retry after a few seconds.",
}


def clean_key(raw: str) -> str:
    """Remove the usual copy-paste mistakes."""
    key = (raw or "").strip().strip('"').strip("'").strip()
    if key.lower().startswith("bearer "):
        key = key[7:].strip()
    return "".join(key.split())


def find_key():
    if "--ask" not in sys.argv:
        env = os.environ.get("ANTHROPIC_API_KEY", "")
        if clean_key(env) and clean_key(env) != "yahan-apni-key":
            return env, "ANTHROPIC_API_KEY (settings.bat / shell)"
        f = DATA / "api_key.txt"
        if f.exists():
            return f.read_text(encoding="utf-8"), "Admin panel (data/api_key.txt)"
    return getpass.getpass("Paste your API key (hidden while typing): "), "pasted"


def chosen_models():
    """Models picked in Admin > Settings (Notes, MCQ). Empty if the website was never started."""
    db = DATA / "typist.db"
    if not db.exists():
        return []
    try:
        con = sqlite3.connect(db)
        rows = dict(con.execute("select key, value from settings where key in ('model','mcq_model')").fetchall())
        con.close()
    except sqlite3.Error:
        return []
    out = [rows.get("model", "claude-opus-5-5"), rows.get("mcq_model", "claude-sonnet-5-5")]
    return list(dict.fromkeys(out))


def call(key, path, body=None):
    req = urllib.request.Request(API + path, data=json.dumps(body).encode() if body else None,
                                 method="POST" if body else "GET", headers={
        "x-api-key": key,                    # NOT "Authorization: Bearer"
        "anthropic-version": "2023-06-01",   # required
        "content-type": "application/json",
    })
    with urllib.request.urlopen(req, timeout=60) as resp:
        return json.loads(resp.read())


def explain(e):
    if isinstance(e, urllib.error.HTTPError):
        detail = e.read().decode(errors="replace")
        try:
            detail = json.loads(detail).get("error", {}).get("message", detail)
        except Exception:
            pass
        print(f"\nFAILED - HTTP {e.code}")
        print("Anthropic says:", detail)
        fix = FIXES.get(e.code, "Unusual error - send this whole output to Claude.")
        if "credit balance" in str(detail).lower():
            fix = "The Anthropic account has NO CREDITS. Add credits at platform.claude.com > Settings > Billing, then test again."
        print("FIX:", fix)
    else:
        print("\nFAILED - could not reach api.anthropic.com:", getattr(e, "reason", e))
        print("FIX: Check internet, VPN, firewall or proxy. Try another network.")


def main():
    raw, source = find_key()
    key = clean_key(raw)
    print(f"Key from: {source}")
    print("Key:", (key[:10] + "..." + key[-4:]) if len(key) > 20 else "(too short)")

    # --- Checks before calling the API ---
    problems = []
    if raw.strip() != key:
        problems.append("Your key had extra spaces, quotes or 'Bearer' around it (fixed for this test - "
                        "fix it in settings.bat too; the website now removes these by itself).")
    if not key.startswith("sk-ant-"):
        problems.append("Key does not start with 'sk-ant-'. You probably copied the wrong thing.")
    if "..." in key or "…" in key:
        problems.append("Key contains '...'. That's the shortened version from the keys page, not the real key. "
                        "Create a new key and copy it in full.")
    if len(key) < 40:
        problems.append("Key looks too short - it was probably cut off when copying.")
    for p in problems:
        print("WARNING:", p)

    # --- 1. One tiny message (shows wrong key / no credits) ---
    print(f"\nTesting key with model {MODEL} ...")
    try:
        data = call(key, "/messages", {
            "model": MODEL,
            "max_tokens": 50,
            "messages": [{"role": "user", "content": "Reply with: API working"}],
        })
    except (urllib.error.HTTPError, urllib.error.URLError, OSError) as e:
        explain(e)
        return 1
    text = "".join(b.get("text", "") for b in data.get("content", []))
    print("SUCCESS - your API key works!")
    print("Claude replied:", text.strip())

    # --- 2. The models the website uses (free lookup) ---
    ok = True
    for m in chosen_models():
        try:
            call(key, f"/models/{m}")
            print(f"Website model {m}: OK")
        except urllib.error.HTTPError as e:
            ok = False
            print(f"Website model {m}: NOT available (HTTP {e.code}). Pick another model in Admin > Settings.")
        except (urllib.error.URLError, OSError) as e:
            ok = False
            print(f"Website model {m}: could not check ({getattr(e, 'reason', e)})")

    if source == "pasted":
        print("\nNext step: paste this key in Admin panel > Settings > API integration > Save, then Test Connection.")
    print("\nIf your own tool still fails, use these headers:\n" + HEADERS_HELP)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
