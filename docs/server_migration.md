# Migrating mail_todo Docker to a Server

## What to include on the server

1. **Code / image**
   - Clone the repo and build: `docker build -t mail_todo:latest .`
   - Or push the image from your machine to a registry (Docker Hub, GitHub Container Registry) and pull on the server.

2. **Secrets and config**
   - **`.env`** – Create on the server (do not copy from dev; use new/strong values if you prefer). Must contain:
     - `MICROSOFT_TENANT_ID`, `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET`
     - `OLLAMA_API_URL` (see below)
     - `OLLAMA_API_KEY` if your Ollama server requires it
     - `OUTLOOK_REDIRECT_URI` for production (see below)
     - Optionally: `OUTLOOK_USER_EMAIL`, Any.do vars, etc.
   - **`config/`** – Copy from repo (or mount from repo). The image already includes `config/`; if you override with a volume, ensure `config.yaml` is present.

3. **Persistent data**
   - **`/app/data`** in the container must be a volume or bind mount so tokens and DB survive restarts/rebuilds.
   - With docker-compose: the default `email-agent-data` volume is enough.
   - With plain `docker run`: use a bind mount or named volume, e.g.:
     - Bind: `-v /opt/mail_todo/data:/app/data`
     - Named: `-v mail_todo-data:/app/data`

4. **Ollama on the server** (see [Ollama on the server](#ollama-on-the-server) below for details)
   - **Same host as the container:**  
     - Linux: `OLLAMA_API_URL=http://host.docker.internal:11434` and add `--add-host=host.docker.internal:host-gateway` to `docker run`, or use `network_mode: host` and `http://localhost:11434`.
     - Or run Ollama in another container and use `OLLAMA_API_URL=http://ollama:11434` with a shared network.
   - **Different host:**  
     Set `OLLAMA_API_URL=http://ollama-server:11434` (or the real hostname/IP) and ensure the server can reach that host/port.

5. **Azure (production)**
   - In Azure App registration → Authentication, add a **Redirect URI** for the server, e.g. `https://your-domain.com/auth/callback`.
   - In `.env` on the server set:  
     `OUTLOOK_REDIRECT_URI=https://your-domain.com/auth/callback`  
     (must match exactly what you added in Azure).

6. **HTTPS / reverse proxy (recommended)**
   - Expose the app only behind a reverse proxy (e.g. nginx, Caddy) with HTTPS.
   - Proxy to `http://localhost:8000` (or the host/port where the container listens).
   - Use the same public URL (e.g. `https://your-domain.com`) for `OUTLOOK_REDIRECT_URI` and for users.

---

## Ollama on the server

**What `OLLAMA_API_URL` is:** It always points to the **Ollama daemon** – the process that listens on port 11434. That can be:

- **Your PC (dev):** `http://localhost:11434` when the app runs on the host, or `http://host.docker.internal:11434` when the app runs in Docker (so the container reaches the host’s Ollama).
- **Server:** The same idea: the daemon must run on some host the mail_todo container (or process) can reach. Set `OLLAMA_API_URL` to that URL.

**Do you need Ollama installed?** Yes. The **Ollama daemon** must be installed and running somewhere (same machine or another). The app does not talk to ollama.com directly; it sends HTTP requests to the daemon. The daemon then either runs a local model or uses Ollama Cloud for “-cloud” models.

**Cloud models (e.g. `gpt-oss:20b-cloud`):**  
Your log shows `remote_host: "https://ollama.com:443"` – that is the **Ollama daemon** telling the app where the model is served from. So:

- The **daemon** is still required (it receives requests on 11434 and proxies to Ollama Cloud if needed).
- You do **not** need to run `ollama pull` for huge model files for cloud models; the daemon handles the cloud call.
- Set **`OLLAMA_API_KEY`** in `.env` if your Ollama Cloud account or the daemon requires it; the app sends it as `Authorization: Bearer <key>` to the daemon.

**Local models (e.g. `llama3`):**  
If you use non-cloud models, install Ollama on the server, run `ollama pull llama3` (or the model you use), and point `OLLAMA_API_URL` at that daemon. No `OLLAMA_API_KEY` needed for a local-only daemon unless you configured one.

**Summary for the server:**

1. Install and run the Ollama daemon on the server (or on another host), e.g. `ollama serve` or as a systemd service.
2. Set **`OLLAMA_API_URL`** so mail_todo can reach it:
   - Same host + Docker: `http://host.docker.internal:11434` (Linux: add `--add-host=host.docker.internal:host-gateway`) or run the app with `network_mode: host` and use `http://localhost:11434`.
   - Ollama in another container: `http://ollama:11434` (shared Docker network).
   - Ollama on another machine: `http://ollama-server:11434` (or the real hostname/IP).
3. For **cloud** models: set **`OLLAMA_API_KEY`** in `.env` if required by your Ollama/Cloud setup.
4. You do **not** need to download full model containers for `-cloud` models; the daemon handles that.

---

## Quick deploy (docker-compose on server)

1. On the server: clone repo, `cd mail_todo`.
2. Copy env: `cp config/.env.example .env` then edit `.env` with production values and **OUTLOOK_REDIRECT_URI**.
3. (Optional) Copy existing `data/` from your machine if you want to keep tokens/DB (e.g. `scp -r ./data user@server:/path/to/mail_todo/`).
4. In `docker-compose.yml`, switch `/app/data` to a bind mount so data lives on the server disk (optional but easier to backup):
   ```yaml
   volumes:
     - ./config:/app/config
     - ./logs:/app/logs
     - ./data:/app/data   # bind mount so tokens/DB persist and are easy to backup
   ```
   Remove the `email-agent-data` volume from the `volumes:` section at the bottom if you use `./data`.
5. Set `OLLAMA_API_URL` in `.env` for the server (same host or remote Ollama).
6. Run: `docker compose up -d --build`.
7. Open `https://your-domain.com` (via your reverse proxy) and complete Outlook OAuth if needed.

---

## Quick deploy (plain docker run on server)

```bash
# Create dir for data
mkdir -p /opt/mail_todo/data

# Run (Linux with host.docker.internal for Ollama on same host)
docker run -d --restart unless-stopped \
  -p 8000:8000 \
  --env-file /opt/mail_todo/.env \
  -v /opt/mail_todo/data:/app/data \
  -v /opt/mail_todo/config:/app/config \
  --add-host=host.docker.internal:host-gateway \
  --name mail_todo \
  mail_todo:latest
```

Put `.env` and `config/` under `/opt/mail_todo/` and set `OUTLOOK_REDIRECT_URI` and `OLLAMA_API_URL` in `.env`.

---

## Checklist

- [ ] Image on server (build or pull from registry)
- [ ] `.env` on server with MICROSOFT_*, OLLAMA_*, and OUTLOOK_REDIRECT_URI
- [ ] Azure: redirect URI added for `https://your-domain.com/auth/callback`
- [ ] `/app/data` persisted (volume or bind mount)
- [ ] OLLAMA_API_URL correct for server (same host or remote)
- [ ] HTTPS reverse proxy in front of the app (recommended)
- [ ] (Optional) Copy existing `data/` from dev if you want to keep tokens
