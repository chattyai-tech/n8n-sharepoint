# n8n Custom Plugins - Installation Package

This package contains custom n8n nodes and a workflow for integrating SharePoint with automated email reply functionality.

---

## 📦 Package Contents

```
install-package/
├── plugins/
│   ├── n8n-nodes-sharepoint-downloader-0.3.7.tgz   # SharePoint custom nodes
│   └── netplans-n8n-nodes-msgparser-1.0.2.tgz      # MSG file parser node
├── workflows/
│   └── sharepoint-msg-reply-all.json                # Reply-All workflow
├── install.sh          # Linux/macOS installer script
├── install.ps1         # Windows PowerShell installer script
└── README.md           # This file
```

---

## 🔌 Custom Nodes Included

### 1. SharePoint Library Downloader (v0.3.7)

Provides **3 capabilities** via 2 nodes:

| Node | Description |
|------|-------------|
| **SharePoint Item Created** | Polling trigger — detects new (and optionally deleted) files in a SharePoint document library |
| **SharePoint Library Downloader** | Downloads files, lists metadata, and supports incremental delta sync from SharePoint |

**Features:**
- Monitors any SharePoint document library for new files
- Supports folder path filtering and file extension filtering
- Deletion detection (`Emit Deleted Items` toggle)
- OAuth2 authentication with Microsoft Graph API

### 2. MsgParser (v1.0.2)

Community node by [@netplans](https://github.com/NetPlans/n8n-nodes-msgparser).

| Node | Description |
|------|-------------|
| **MsgParser** | Parses Outlook `.msg` files from binary input and extracts all metadata (subject, body, recipients, headers, attachments) |

---

## 🚀 Installation

### Prerequisites

- **Docker** must be installed and running
- An **n8n Docker container** must be running (standard `n8nio/n8n` image)
- The n8n container must have `N8N_COMMUNITY_PACKAGES_ENABLED=true` (this is the default in recent n8n versions)

### Option A: Automated Install (Recommended)

**Linux / macOS / WSL:**
```bash
chmod +x install.sh
./install.sh <container_name>
```

**Windows PowerShell:**
```powershell
.\install.ps1 -Container <container_name>
```

**Examples:**
```bash
# Local development
./install.sh n8n-dev

# Production server
./install.sh chatty-ai-v4-n8n-1
```

The script will:
1. Copy both plugin `.tgz` files into the container
2. Install them via `npm install` in the n8n nodes directory
3. Restart the container

### Option B: Manual Install

If you prefer to install manually or need to install on a remote server:

```bash
# 1. Copy the plugin files to the server (if remote)
scp plugins/*.tgz user@server:/tmp/

# 2. Copy into the Docker container
docker cp plugins/n8n-nodes-sharepoint-downloader-0.3.7.tgz <container>:/tmp/
docker cp plugins/netplans-n8n-nodes-msgparser-1.0.2.tgz <container>:/tmp/

# 3. Install inside the container
docker exec <container> sh -c 'cd /home/node/.n8n/nodes && npm install /tmp/n8n-nodes-sharepoint-downloader-0.3.7.tgz'
docker exec <container> sh -c 'cd /home/node/.n8n/nodes && npm install /tmp/netplans-n8n-nodes-msgparser-1.0.2.tgz'

# 4. Restart the container
docker restart <container>
```

### Option C: Install via npm (Online)

If the target server has internet access, you can install directly from npm without the `.tgz` files:

```bash
docker exec <container> sh -c 'cd /home/node/.n8n/nodes && npm install n8n-nodes-sharepoint-downloader@0.3.7'
docker exec <container> sh -c 'cd /home/node/.n8n/nodes && npm install @netplans/n8n-nodes-msgparser@1.0.2'
docker restart <container>
```

> **Note:** The SharePoint Downloader node is published as `n8n-nodes-sharepoint-downloader` on npm only if it has been published. If not, use the `.tgz` file from this package.

---

## 🔑 Credential Setup

After installing the plugins, you must configure OAuth2 credentials in n8n.

### 1. Microsoft SharePoint Downloader OAuth2

This credential is used by both SharePoint nodes.

**In n8n UI:**
1. Go to **Credentials** → **Add Credential**
2. Search for **"Microsoft SharePoint Downloader OAuth2"**
3. Fill in:
   - **Client ID** — from your Azure AD app registration
   - **Client Secret** — from your Azure AD app registration
   - **Tenant ID** — your Azure AD tenant ID (or `common` for multi-tenant)
4. Click **Connect** to complete the OAuth flow

**Azure AD App Registration requirements:**
- **Redirect URI**: `https://<your-n8n-url>/rest/oauth2-credential/callback`
- **API Permissions** (Delegated):
  - `Sites.Read.All`
  - `Files.Read.All`

### 2. Microsoft Outlook OAuth2

This credential is used by the HTTP Request nodes in the Reply-All workflow to send emails via Microsoft Graph API.

**In n8n UI:**
1. Go to **Credentials** → **Add Credential**
2. Search for **"Microsoft Outlook OAuth2 API"**
3. Fill in:
   - **Client ID** — from your Azure AD app registration
   - **Client Secret** — from your Azure AD app registration
4. Click **Connect** to complete the OAuth flow

**Azure AD App Registration requirements:**
- **Redirect URI**: `https://<your-n8n-url>/rest/oauth2-credential/callback`
- **API Permissions** (Delegated):
  - `Mail.ReadWrite`
  - `Mail.Send`

> **Tip:** You can use the same Azure AD app registration for both credentials if it has all the required permissions.

---

## 📋 Workflow Import

### SharePoint MSG Reply-All Workflow

This workflow monitors a SharePoint folder for `.msg` files and automatically sends a reply-all email to the conversation thread.

**To import:**
1. Open your n8n instance
2. Click **Add workflow** → **Import from file**
3. Select `workflows/sharepoint-msg-reply-all.json`
4. The workflow will be created in **inactive** state

**After importing, you must configure:**

| What | Where | Notes |
|------|-------|-------|
| SharePoint credential | `SharePoint Item Created` node, `Download MSG File` node | Select your SharePoint OAuth2 credential |
| Outlook credential | `Create Draft from MIME` node, `Send Draft` node | Select your Outlook OAuth2 credential |
| Library URL | `SharePoint Item Created` node, `Download MSG File` node | Set to your target SharePoint library URL |
| Sender Email | `Prepare Reply All` node → code → `SENDER_EMAIL` | Set to the email address of the sending mailbox |
| Sender Name | `Prepare Reply All` node → code → `SENDER_NAME` | Set to the display name of the sender |

### Workflow Architecture

```
SharePoint Item Created  →  Is MSG File  →  Download MSG File  →  Parse MSG
                                                                      ↓
                Send Draft  ←  Create Draft from MIME  ←  Prepare Reply All  ←  Build Metadata JSON
```

| Node | Type | Purpose |
|------|------|---------|
| **SharePoint Item Created** | Trigger | Polls SharePoint library for new `.msg` files |
| **Is MSG File** | IF | Filters to only `.msg` files |
| **Download MSG File** | SharePoint Downloader | Downloads the MSG file binary |
| **Parse MSG** | MsgParser | Parses MSG binary into structured metadata |
| **Build Metadata JSON** | Code | Extracts threading headers (Thread-Index, Message-ID, Thread-Topic) from transport headers, resolves X500 addresses to SMTP |
| **Prepare Reply All** | Code | Builds raw MIME email with threading headers, base64 encodes it |
| **Create Draft from MIME** | HTTP Request | Creates a draft message via Graph API using MIME content |
| **Send Draft** | HTTP Request | Sends the draft message |

---

## 🔧 Troubleshooting

### Nodes don't appear after installation

1. Verify the container was restarted: `docker restart <container>`
2. Check that community packages are enabled:
   ```bash
   docker exec <container> printenv | grep N8N_COMMUNITY
   ```
   Should show `N8N_COMMUNITY_PACKAGES_ENABLED=true`
3. Check the n8n logs for errors:
   ```bash
   docker logs <container> --tail 50
   ```

### OAuth2 callback fails

- Ensure your n8n instance is accessible via HTTPS with a valid SSL certificate
- Verify the redirect URI in Azure AD matches exactly: `https://<your-n8n-url>/rest/oauth2-credential/callback`
- If behind a reverse proxy, ensure `WEBHOOK_URL` environment variable is set correctly

### Reply email not threading correctly in Outlook

The workflow extracts `Thread-Index`, `Message-ID`, and `Thread-Topic` from the original MSG's transport headers. If threading fails:
- Verify the original MSG file has transport headers (check the `Parse MSG` node output for a `headers` field)
- Check the `Build Metadata JSON` output for `conversationIndex` and `internetMessageId` values

### X500 / Exchange addresses causing delivery failures

The `Build Metadata JSON` node resolves X500/Exchange DN addresses to SMTP by matching recipient names against the transport headers. If some recipients still don't receive emails:
- Check the `Prepare Reply All` node output for the `to` and `cc` fields
- Any address starting with `/o=` or `/O=` is an X500 address that couldn't be resolved

---

## 📌 Version History

| Component | Version | Date | Notes |
|-----------|---------|------|-------|
| SharePoint Downloader | 0.3.7 | 2026-03-08 | Added deletion detection (`Emit Deleted Items`) |
| MsgParser | 1.0.2 | — | Community node by @netplans |
| Reply-All Workflow | v5 | 2026-03-08 | MIME draft+send with full threading support |
