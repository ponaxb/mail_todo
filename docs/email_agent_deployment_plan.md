# Email Agent Application - Complete Deployment Plan for Cursor

## Project Overview
Build a Python-based email agent that:
- Reads emails from Outlook (Microsoft Graph API)
- Analyzes importance and extracts action items using Ollama.ai
- Masks sensitive data (names, emails, IDs) before sending to LLM
- Creates tasks in Any.do
- Drafts replies and sends them back to Outlook as emails
- Moves important emails to a prioritized Outlook folder
- Sends daily summaries at 12:00 PM and 5:00 PM

## Architecture
```
Home Server (Proxmox) → Docker Container
├── Python Agent (orchestrator)
├── Microsoft Graph API (OAuth2) → Outlook
├── Ollama.ai API → LLM analysis
├── Any.do API → Task creation
├── Data masking module (regex + patterns)
├── APScheduler → Daily summaries at 12:00 and 17:00
└── Tailscale → Secure remote access
```

## Directory Structure
```
email-agent/
├── src/
│   ├── main.py                 # Entry point
│   ├── config.py               # Configuration management
│   ├── outlook_client.py        # Microsoft Graph API wrapper
│   ├── ollama_client.py         # Ollama.ai API wrapper
│   ├── anydo_client.py          # Any.do API wrapper
│   ├── email_processor.py       # Main email processing logic
│   ├── data_masking.py          # Sensitive data masking
│   ├── draft_generator.py       # Reply draft generation
│   ├── summary_generator.py     # Daily summary creation
│   └── scheduler.py             # APScheduler setup
├── config/
│   ├── config.yaml              # Configuration file (user-editable)
│   └── .env.example             # Environment variables template
├── logs/
│   └── .gitkeep
├── Dockerfile                   # Docker container definition
├── docker-compose.yml           # Docker Compose setup
├── requirements.txt             # Python dependencies
├── README.md                    # Setup instructions
└── .gitignore
```

## Key Features to Implement

### 1. Microsoft Graph API Integration
- **Purpose:** Read emails from Outlook, create/send emails, move messages to folders
- **Authentication:** OAuth2 (no credential storage, token refresh)
- **Operations:**
  - List emails from Inbox
  - Read email body and metadata
  - Create draft email
  - Send email
  - Move email to folder (prioritized inbox)
  - Get folder ID for prioritized inbox

### 2. Data Masking Module
- **Mask patterns:**
  - Email addresses: `name@domain.com` → `[EMAIL_MASKED]`
  - Phone numbers: `+1-555-1234` → `[PHONE_MASKED]`
  - Person names: Detect and mask (configurable list or regex)
  - Medical/regulatory IDs: `MDR-12345` → `[ID_MASKED]`
  - Credit card patterns: `1234-5678-9012-3456` → `[CARD_MASKED]`
- **Config:** Allow users to define custom masking rules in config.yaml
- **Logging:** Track what was masked (for audit)

### 3. Ollama.ai Integration
- **Configurable model:** Accept model parameter (Llama 2, Mistral, etc.)
- **Operations:**
  - Send masked email for analysis
  - Extract: importance level (high/medium/low), action items, deadline
  - Generate reply based on email content
- **Prompt engineering:**
  - "Analyze this email. Is it important? What actions are required? Provide a brief response."
  - Return structured output (JSON)

### 4. Any.do API Integration
- **Purpose:** Create tasks from extracted action items
- **Operations:**
  - Create task with title, description, due date
  - Set task priority
  - Link task to original email (in description)

### 5. Email Processing Workflow
1. Poll Outlook for new emails (configurable interval: e.g., every 5 minutes)
2. For each email:
   - Extract sender, subject, body, timestamp
   - Mask sensitive data
   - Send to Ollama.ai for analysis
   - Parse response (importance, actions, suggested reply)
   - If importance == "high" → move to prioritized folder
   - For each action item → create task in Any.do
   - Generate draft reply → create Outlook draft
3. Track processed emails (avoid reprocessing)

### 6. Draft Reply Generation
- **Input:** Original email (masked or not), Ollama analysis, suggested reply from LLM
- **Output:** Email draft in Outlook (not auto-sent, requires manual review)
- **Format:**
  - Subject: "Re: [original subject]"
  - Body: Draft reply
  - Store email ID for later reference

### 7. Scheduled Daily Summaries
- **Times:** 12:00 PM and 5:00 PM (user's timezone)
- **Content:**
  ```
  📧 Email Agent Summary - [Date] 12:00 PM
  
  Processed Emails: [count]
  High Priority: [count]
  Action Items Extracted: [count]
  Tasks Created: [count]
  Draft Replies: [count]
  
  Details:
  - [Sender] - [Subject] - [Status: High/Medium/Low] - [Actions: X items]
  - ...
  
  Errors: [count]
  Last run: [timestamp]
  ```
- **Delivery:** Send as email to user's primary Outlook address

### 8. Configuration Management
- **config.yaml:** User-editable settings
  ```yaml
  outlook:
    tenant_id: "YOUR_TENANT_ID"
    client_id: "YOUR_CLIENT_ID"
    redirect_uri: "http://localhost:8000/auth/callback"
  
  ollama:
    provider: "ollama"  # e.g., "ollama", "together.ai", "groq"
    api_url: "https://api.ollama.ai/v1"
    api_key: "${OLLAMA_API_KEY}"
    model: "llama2"  # Configurable
    temperature: 0.7
  
  anydo:
    api_url: "https://api.any.do/v1"
    api_key: "${ANYDO_API_KEY}"
  
  agent:
    poll_interval_seconds: 300  # Poll Outlook every 5 min
    timezone: "UTC"  # User's timezone
    summary_times: ["12:00", "17:00"]
    prioritized_folder: "Prioritized"
    processed_emails_file: "processed_emails.json"
  
  masking:
    mask_names: true
    mask_emails: true
    mask_phone: true
    custom_patterns:
      - pattern: "MDR-\d{5}"
        replacement: "[REGULATORY_ID]"
  ```

### 9. Error Handling & Logging
- **Logging:** 
  - Log level: INFO (default), DEBUG (verbose)
  - Log file: `logs/email_agent.log`
  - Rotate logs daily
- **Error handling:**
  - Failed API calls: Retry with exponential backoff
  - Invalid tokens: Refresh OAuth2 token
  - Malformed emails: Log and skip
  - Any.do failures: Log but continue processing

### 10. Security Considerations
- **OAuth2:** Never store refresh tokens in plain text
  - Use secure storage (e.g., encrypted file or system keyring)
- **API keys:** Load from environment variables (.env file)
- **Sensitive data:** All masking happens locally before sending to Ollama
- **Logging:** Never log unmasked email content
- **Tailscale:** All remote access via Tailscale VPN (no direct internet exposure)

## Technology Stack
- **Language:** Python 3.10+
- **Web Framework:** FastAPI (optional, for OAuth2 callback)
- **HTTP Client:** httpx (async)
- **Scheduler:** APScheduler
- **Configuration:** pyyaml
- **Logging:** Python logging + loguru
- **Data masking:** regex, spacy (optional for NER)
- **Container:** Docker + Docker Compose
- **Authentication:** msal (Microsoft Authentication Library)

## Dependencies (requirements.txt)
```
python-dotenv==1.0.0
pyyaml==6.0
httpx==0.24.1
aiohttp==3.9.0
apscheduler==3.10.4
pydantic==2.0.0
msal==1.27.0
loguru==0.7.2
spacy==3.7.2
requests==2.31.0
```

## Dockerfile
```dockerfile
FROM python:3.11-slim

WORKDIR /app

# Install system dependencies
RUN apt-get update && apt-get install -y \
    curl \
    && rm -rf /var/lib/apt/lists/*

# Copy requirements
COPY requirements.txt .

# Install Python dependencies
RUN pip install --no-cache-dir -r requirements.txt

# Download spaCy model for NER (optional)
RUN python -m spacy download en_core_web_sm

# Copy application
COPY src/ ./src/
COPY config/ ./config/

# Create logs directory
RUN mkdir -p logs

# Health check
HEALTHCHECK --interval=30s --timeout=10s --start-period=5s --retries=3 \
    CMD curl -f http://localhost:8000/health || exit 1

# Run application
CMD ["python", "-m", "src.main"]
```

## Docker Compose
```yaml
version: '3.8'

services:
  email-agent:
    build: .
    container_name: email-agent
    restart: unless-stopped
    volumes:
      - ./config:/app/config
      - ./logs:/app/logs
      - email-agent-data:/app/data
    environment:
      - OLLAMA_API_KEY=${OLLAMA_API_KEY}
      - ANYDO_API_KEY=${ANYDO_API_KEY}
      - MICROSOFT_TENANT_ID=${MICROSOFT_TENANT_ID}
      - MICROSOFT_CLIENT_ID=${MICROSOFT_CLIENT_ID}
      - MICROSOFT_CLIENT_SECRET=${MICROSOFT_CLIENT_SECRET}
    ports:
      - "8000:8000"  # For OAuth2 callback
    networks:
      - email-agent-network

volumes:
  email-agent-data:

networks:
  email-agent-network:
    driver: bridge
```

## Deployment Steps (Proxmox)

### Step 1: Create Proxmox Container
- Create LXC container (Ubuntu 22.04 or similar)
- Allocate: 2 CPU cores, 4GB RAM, 20GB storage
- Enable Tailscale networking

### Step 2: Install Docker
```bash
curl -fsSL https://get.docker.com -o get-docker.sh
sudo sh get-docker.sh
sudo usermod -aG docker $USER
```

### Step 3: Clone/Setup Project
```bash
git clone <your-repo> email-agent
cd email-agent
cp config/.env.example .env
# Edit .env with your credentials
```

### Step 4: Setup OAuth2 Callback
- Register app in Azure AD
- Set redirect URI: `http://localhost:8000/auth/callback`
- Get Client ID, Client Secret, Tenant ID
- Add to .env file

### Step 5: Build and Run
```bash
docker-compose up -d
docker-compose logs -f  # View logs
```

### Step 6: Access via Tailscale
```bash
tailscale ip -4  # Get Tailscale IP
# Access at: http://<tailscale-ip>:8000
```

## Configuration Checklist
- [ ] Microsoft OAuth2 credentials (Azure AD)
- [ ] Ollama.ai API key
- [ ] Any.do API key
- [ ] Outlook prioritized folder name
- [ ] User timezone for summaries
- [ ] Custom masking rules (if needed)
- [ ] Email polling interval
- [ ] Summary delivery email address

## Testing Plan
1. **Unit tests:** Data masking, email parsing, response generation
2. **Integration tests:** Outlook API, Ollama API, Any.do API
3. **End-to-end test:** Send test email → process → check draft/task/folder

## Future Enhancements
1. Fine-tune Ollama model on user's historical emails (for style matching)
2. RAG with ChromaDB for email history context
3. Web dashboard for monitoring and configuration
4. Email filtering rules (skip certain senders)
5. Slack/Teams integration for summaries
6. Multi-account support (multiple Outlook mailboxes)

## Support & Debugging
- Logs stored in `logs/email_agent.log`
- Check API rate limits (Outlook, Any.do)
- Verify OAuth2 token refresh
- Monitor Ollama API usage and costs
