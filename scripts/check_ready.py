"""Readiness check: config, Outlook tokens, Ollama, summary recipient."""
import os
import sys
from pathlib import Path

# Project root
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))
os.chdir(ROOT)

from dotenv import load_dotenv
load_dotenv(ROOT / ".env")
load_dotenv(ROOT / "config" / ".env")

from src.config import get_config
import httpx

def main():
    config = get_config()
    data_dir = ROOT / "data"

    print("=== Readiness check ===\n")

    # 1. Config
    print("1. Config: OK (loaded)")

    # 2. Outlook tokens
    token_file = data_dir / "outlook_tokens.json"
    if token_file.exists():
        print("2. Outlook tokens: OK (data/outlook_tokens.json exists)")
    else:
        print("2. Outlook tokens: MISSING (run /auth then /auth/callback)")

    # 3. Microsoft env (presence only)
    for k in ["MICROSOFT_TENANT_ID", "MICROSOFT_CLIENT_ID", "MICROSOFT_CLIENT_SECRET"]:
        v = os.environ.get(k, "")
        status = "set" if (v and "your-" not in v.lower()) else "missing or placeholder"
        print(f"3. {k}: {status}")

    # 4. Ollama
    ollama_cfg = config.get("ollama") or {}
    ollama_url = ollama_cfg.get("api_url", "")
    model = ollama_cfg.get("model", "llama2")
    print(f"4. Ollama api_url (resolved): {ollama_url or '(not set)'}")
    print(f"   Model: {model}")

    # For local run, default may be host.docker.internal; try localhost
    try_urls = []
    if ollama_url:
        try_urls.append(ollama_url.rstrip("/"))
    if "host.docker.internal" in (ollama_url or ""):
        try_urls.append("http://localhost:11434")
    if not try_urls:
        try_urls.append("http://localhost:11434")

    ollama_ok = False
    for url in try_urls:
        try:
            r = httpx.get(f"{url}/api/tags", timeout=5)
            if r.status_code == 200:
                ollama_ok = True
                data = r.json()
                models = data.get("models") or []
                names = [m.get("name", "") for m in models]
                print(f"5. Ollama: OK (reachable at {url})")
                if names:
                    print(f"   Available models: {', '.join(names[:5])}")
                    if model and not any(model in n for n in names):
                        print(f"   WARNING: model '{model}' not found. Run: ollama pull {model}")
                else:
                    print(f"   WARNING: no models. Run: ollama pull {model}")
                break
        except Exception as e:
            continue

    if not ollama_ok:
        print("5. Ollama: NOT REACHABLE")
        print("   For local run: start Ollama and set OLLAMA_API_URL=http://localhost:11434 in .env")

    # 6. Summary recipient
    recipient = (config.get("agent") or {}).get("summary_recipient") or ""
    print(f"6. Summary recipient (OUTLOOK_USER_EMAIL): {'set' if recipient else 'not set (summaries skipped)'}")

    print("\nDone.")

if __name__ == "__main__":
    main()
