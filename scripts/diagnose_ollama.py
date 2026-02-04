"""
Diagnostic script: call Ollama with the same triage prompt as the app and print
the raw response and any exception. Run from project root:
  python -m scripts.diagnose_ollama
No changes to the app; this finds the root cause of triage failures.
"""
import json
import sys
from pathlib import Path

# Add project root
root = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(root))

import httpx
from dotenv import load_dotenv

# Load config (resolve env vars)
load_dotenv(root / ".env")
load_dotenv(root / "config" / ".env")

from src.config import load_config
config = load_config(root / "config" / "config.yaml")
ollama_cfg = config.get("ollama", {})
api_url = (ollama_cfg.get("api_url") or "http://localhost:11434").rstrip("/")
model = ollama_cfg.get("model", "llama2")
temperature = ollama_cfg.get("temperature", 0.7)
think = ollama_cfg.get("think")

TRIAGE_PROMPT = """Does this email require action from the recipient (the person reading it)?
Skip: ads, newsletters, mailing lists, automated notifications, or when the recipient is only in CC/BCC and the content does not require them to do anything.
Respond with a JSON object only (no other text):
{
  "requires_action": true or false,
  "reason": "Brief reason (e.g. 'Newsletter' or 'Direct request for reply')"
}

Email headers and excerpt:
---
From: boss@company.com
Subject: Action needed

Please review the attached document and send feedback by Friday.
---
Respond with only the JSON object."""

payload = {
    "model": model,
    "prompt": TRIAGE_PROMPT,
    "stream": False,
    "options": {"temperature": temperature},
}
if think is not None:
    payload["think"] = think

url = f"{api_url}/api/generate"
print("=== Ollama diagnostic ===")
print(f"URL: {url}")
print(f"Model: {model}")
print()

try:
    resp = httpx.post(url, json=payload, timeout=120.0)
    print(f"1. status_code: {resp.status_code}")
    print()

    # Read body ONCE - do not call raise_for_status() first
    raw_bytes = resp.content
    raw_text = resp.text
    print(f"2. len(body): {len(raw_bytes)} bytes")
    print(f"3. body (raw text, first 1000 chars):")
    print(repr(raw_text[:1000] if raw_text else "(empty)"))
    print()

    if resp.status_code >= 400:
        print("4. HTTP error (status >= 400). App would raise here if it called raise_for_status() before reading body.")
        print()
    else:
        print("4. Parsing body as JSON...")
        try:
            data = json.loads(raw_text)
            print(f"   data keys: {list(data.keys())}")
            response_field = data.get("response")
            print(f"   data['response'] type: {type(response_field).__name__}")
            print(f"   data['response'] repr: {repr(response_field[:500] if isinstance(response_field, str) else response_field)}")
        except json.JSONDecodeError as e:
            print(f"   JSONDecodeError: {e}")
            print(f"   So body is NOT valid JSON - it's raw model output.")
except Exception as e:
    print(f"EXCEPTION: {type(e).__name__}: {e}")
    if hasattr(e, "response") and e.response is not None:
        r = e.response
        print(f"  response.status_code: {getattr(r, 'status_code', None)}")
        try:
            print(f"  response.text: {repr((r.text or '')[:500])}")
        except Exception as e2:
            print(f"  response.text failed: {e2}")

print()
print("=== End diagnostic ===")
