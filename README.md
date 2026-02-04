# Email Agent

Python-based email agent that processes only emails in your Outlook **Prioritized** folder: triage (skip ads/lists/CC with no action), LLM reply + tasks, Outlook draft, Microsoft To Do tasks, SQLite audit log, and notification email on success or error.

## Features

- **Outlook (Microsoft Graph)**: Read from **Prioritized** folder only; create draft replies; send notification emails
- **Ollama**: Triage (requires_action?), then structured reply + tasks (JSON) via local or remote Ollama
- **Data masking**: Emails, phones, names, etc. masked before sending to the LLM
- **Microsoft To Do**: Create tasks from LLM output (same Microsoft account; add **Tasks.ReadWrite** scope in Azure)
- **SQLite**: Audit log of processed emails (account, message_id, draft_id, task_ids, errors)
- **Notification**: Email to `notification_email` (e.g. pontus.axblom@gmail.com) when an email is processed or an error occurs
- **Daily summaries** (optional): Draft summaries at 12:00 and 17:00

## Architecture

```
Prioritized folder → Triage (LLM) → Reply+Tasks (LLM) → Draft (Outlook) + To Do tasks
                                    → SQLite audit → Notification email
```

## Quick start (Docker on Ubuntu / Proxmox)

### 1. Prerequisites

- Docker and Docker Compose on the host (e.g. Ubuntu LXC/VM)
- Azure AD app registration (Client ID, Client Secret, Tenant ID)
- Ollama reachable (same host or `OLLAMA_API_URL` pointing to it)
- **Any.do is optional** – leave it unconfigured and the agent still runs (Outlook + Ollama + drafts + summaries; only task creation in Any.do is skipped)
- Optional: Tailscale for secure access

### 2. Clone and configure

```bash
git clone <your-repo> email-agent
cd email-agent
cp config/.env.example .env
# Edit .env with your credentials
```

Required in `.env`:

- `MICROSOFT_TENANT_ID`, `MICROSOFT_CLIENT_ID`, `MICROSOFT_CLIENT_SECRET`
- `OLLAMA_API_URL` (e.g. `http://host.docker.internal:11434` if Ollama is on the host)
- `OUTLOOK_USER_EMAIL` (for summaries and OAuth context)

Optional: Any.do – leave `ANYDO_*` blank to skip. The agent will still process email, analyze with Ollama, create Outlook drafts, and send daily summaries; it just won’t create tasks in Any.do.

### 3. OAuth2 callback and scopes

- In Azure AD app registration, add redirect URI: `http://localhost:8000/auth/callback`
- For remote server, use your Tailscale IP or hostname, e.g. `http://100.x.x.x:8000/auth/callback`
- **Microsoft To Do**: In the same app, add API permission **Microsoft Graph** → **Delegated** → **Tasks.ReadWrite**, then grant admin consent if required. Re-run the OAuth flow (/auth then /auth/callback) so the new scope is in the token.

### 4. Build and run

```bash
docker compose up -d
docker compose logs -f
```

### 5. First-time auth

1. Open `http://<server>:8000/auth` and copy the `auth_url`.
2. Visit that URL in a browser, sign in with Microsoft, and allow access.
3. You will be redirected to `http://.../auth/callback?code=...`. Copy the full URL or just the `code=...` part.
4. Visit `http://<server>:8000/auth/callback?code=<paste_code>` to complete token exchange. The scheduler will start.

### 6. Health

- `GET http://<server>:8000/health` → `{"status":"ok","service":"email-agent"}`

## Configuration

- **config/config.yaml**: Main settings (Outlook, Ollama, Any.do, agent, masking, logging). Values can use `${ENV_VAR}` or `${ENV_VAR:-default}`.
- **.env**: Secrets and overrides (see `.env.example`).

Key options in `config.yaml`:

- `agent.poll_interval_seconds`: How often to poll Outlook (default 300).
- `agent.summary_times`: Times for daily summary emails (e.g. `["12:00", "17:00"]`).
- `agent.timezone`: For cron (e.g. `America/New_York`).
- `agent.prioritized_folder`: Outlook folder name for high-priority emails.
- `ollama.model`: Model name (e.g. `llama2`, `mistral`).
- `ollama.api_url`: Ollama API base (e.g. `http://ollama:11434` if Ollama is another container).

### Any.do (optional)

**You can skip Any.do entirely.** The agent works without it: Outlook + Ollama + drafts + daily summaries. Only “create tasks in Any.do” is disabled.

Any.do does not offer a visible “API key” or “developer console” in their app or website. This project supports **OAuth 2.0** and an optional API key so that *if* you ever get credentials (e.g. from Any.do support or a partner program), you can add them later. Until then, leave all Any.do settings blank.

### Multi-account (three mailboxes with one worker)

One worker can poll **multiple Outlook accounts** (e.g. personal, work, business) using the same Azure app registration.

1. In **config/config.yaml** under `agent`, add an `accounts` list (see commented example in config.yaml):
   - `accounts`: list of `{ name, token_file }` (e.g. `personal`, `work`, `business` with separate token files in `data/`).
2. Use the **same** `outlook` block (tenant_id, client_id, client_secret). Each account gets its own token file.
3. Authorize each mailbox once: `GET /auth?account=personal`, then visit the returned `auth_url` and sign in; repeat for `work` and `business`. Callback uses `state` to store the token for that account.
4. `GET /auth/accounts` shows which accounts have a token. The scheduler polls every account that has a token; the same DB stores all responses with `account_email` so accept/draft/task use the correct mailbox.

## Deployment on Proxmox (copilot-staging)

1. Create Ubuntu 22.04 LXC/VM (e.g. 2 CPU, 4 GB RAM, 20 GB disk).
2. Install Docker: `curl -fsSL https://get.docker.com | sudo sh` and add your user to `docker` group.
3. Optionally install Tailscale for secure access.
4. Clone this repo, configure `.env` and `config/config.yaml`, then:

   ```bash
   docker compose up -d
   ```

5. Complete OAuth at `http://<tailscale-ip>:8000/auth` and `/auth/callback?code=...`.
6. Ensure Ollama is reachable from the container (e.g. run Ollama on the same host and use `OLLAMA_API_URL=http://host.docker.internal:11434`, or run Ollama in another container and use its service name).

## Volumes

- `./config` → `/app/config` (edit config without rebuilding)
- `./logs` → `/app/logs` (persist logs)
- `email-agent-data` → `/app/data` (OAuth token cache, processed email IDs)

## Security

- Do not commit `.env` or token files.
- Masking runs before any content is sent to Ollama.
- Use Tailscale or a VPN for remote access; avoid exposing the app directly to the internet.

## License

Use and modify as needed for your environment.
