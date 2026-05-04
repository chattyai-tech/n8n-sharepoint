# n8n-nodes-sharepoint-downloader - bla bla bla


branch - authentication 1

A production-grade **n8n community node bundle** for SharePoint Online via Microsoft Graph API. Includes:

- **SharePoint Library Downloader** — Download files, list metadata, or incrementally sync a document library
- **SharePoint Item Created** — Polling trigger that fires when new files/documents appear in a library

---

## Features

- **URL parsing**: Supports classic, `?id=`, and modern `/:f:/r/` SharePoint URL formats
- **Recursive traversal**: Depth-first folder traversal with cycle detection
- **Filtering**: Extension allowlist, glob-based filename filter, configurable max files limit
- **OAuth2 credentials**: Uses n8n's built-in OAuth2 flow for Microsoft identity platform
- **Robust error handling**: User-friendly messages for 401/403/404/429/503
- **Retry with backoff**: Automatic retry for throttled (429) and unavailable (503) responses, honoring `Retry-After`
- **Streaming binary output**: One n8n item per file — no disk writes
- **Polling trigger**: Detect new files via Graph delta queries — no webhooks needed, works across tenants

---

## Setup

### 1. Azure App Registration

1. Go to [Azure Portal → App Registrations](https://portal.azure.com/#blade/Microsoft_AAD_RegisteredApps/ApplicationsListBlade)
2. Click **New registration**
3. Set a name (e.g. "n8n SharePoint Downloader")
4. Under **Redirect URIs**, add:
   ```
   http://localhost:5678/rest/oauth2-credential/callback
   ```
   (Adjust host/port if your n8n instance is elsewhere)
5. Under **API permissions**, add **Microsoft Graph** delegated permissions:
   - `Sites.Read.All`
   - `Files.Read.All`
   - `offline_access`
   - `openid`
6. Grant **admin consent** for the permissions
7. Under **Certificates & secrets**, create a new client secret and copy the value

### 2. Install the Node

```bash
# From your n8n custom extensions directory:
cd ~/.n8n/custom
npm install /path/to/n8n-nodes-sharepoint-downloader

# Or link for development:
cd /path/to/n8n-nodes-sharepoint-downloader
npm install
npm run build
npm link
cd ~/.n8n/custom  # or wherever n8n looks for custom nodes
npm link n8n-nodes-sharepoint-downloader
```

### 3. Configure Credentials in n8n

1. In n8n, go to **Credentials → New → Microsoft SharePoint Downloader OAuth2**
2. Fill in:
   - **Client ID**: from Azure App Registration
   - **Client Secret**: from Azure App Registration
   - **Tenant ID**: your Azure AD tenant GUID (or `common` for multi-tenant)
   - **Scope**: defaults are fine (`openid offline_access Sites.Read.All Files.Read.All`)
3. Click **Sign in with Microsoft** and complete the OAuth flow

### 4. Use the Node

1. Add "SharePoint Library Downloader" to your workflow
2. Paste a SharePoint folder URL into **Library URL**
3. Configure optional parameters (recursive, filters, max files)
4. Execute!

---

## Node Parameters

### Mode

| Value | Description |
|---|---|
| **Download Files (Binary)** | Traverse folder and download file contents as n8n binary items |
| **Metadata Only (Fast)** | Traverse folder and return file metadata without downloading content |
| **Incremental Sync (Delta)** | Use Microsoft Graph delta query — ideal for libraries with 2M+ files |

### Shared Parameters (All Modes)

| Parameter | Type | Default | Description |
|---|---|---|---|
| **Library URL** | string | *(required)* | Full SharePoint URL to a document library or folder |

### Download / Metadata Mode Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| **Recursive** | boolean | `true` | Include files from subfolders |
| **Extensions Allowlist** | string | *(empty)* | Comma-separated extensions, e.g. `pdf,docx,xlsx` |
| **Filename Filter (Glob)** | string | *(empty)* | Glob pattern, e.g. `Report_*.pdf`. Supports `*` and `?` |
| **Max Files** | number | `500` | Hard limit on files processed (shared across all folder targets) |
| **Folder Targets** | collection | *(empty)* | Target specific folders inside the library (see below) |
| **File Item ID** *(download only)* | string | *(empty)* | Download a single file by Graph item ID (skip traversal) |

#### Folder Targets (multi-folder support)

Click the **"Add Folder"** button to add one or more folder targets. Each entry has:

| Field | Description |
|---|---|
| **Folder Path** | Relative path inside the library, e.g. `Reports/2024/Q4`. Supports deep nested paths. |
| **Folder Item ID** | Graph item ID of a folder (overrides Folder Path if both are set). |

**Behavior:**
- If **no** folder targets are added → uses the folder from the Library URL (backward compatible)
- If **one** folder target is added → processes only that specific folder
- If **multiple** folder targets are added → processes all specified folders and merges results
- The **Max Files** limit is shared across all folder targets
- Deep paths like `FolderA/SubB/SubC` are fully supported — the node resolves the entire path

### Delta (Incremental Sync) Mode Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| **State Key** | string | `default` | Unique key for this sync stream. Use different keys for independent syncs of the same library |
| **Max Items Per Run** | number | `2000` | Maximum changed items to return per execution |
| **Max Pages Per Run** | number | `20` | Maximum Graph API pages to fetch per execution |
| **Max Runtime Seconds** | number | `120` | Wall-clock time limit. Sync checkpoints and resumes on the next run |
| **Reset Sync State** | boolean | `false` | Clear stored checkpoint and start a fresh full sync |
| **Emit Deletions** | boolean | `true` | Include deleted items (tombstones) in output |
| **Include Folders** | boolean | `false` | Include folder items in delta output |

---

## SharePoint Item Created (Trigger Node)

A **polling trigger** that fires whenever a new file or document is created in a SharePoint document library. Uses Microsoft Graph delta queries for efficient, reliable detection — no webhooks or server-side configuration needed.

### How it works

1. **First activation**: The trigger performs a baseline scan of the entire library (or scoped folder), recording all existing item IDs. **No items are emitted** during baseline — this prevents flooding your workflow with old files.
2. **Subsequent polls**: On each poll interval (configured in n8n's workflow settings), the trigger fetches only changes since the last checkpoint via Graph delta query. Items with IDs not previously seen are emitted as new.
3. **State persistence**: The delta checkpoint and known-IDs set are stored in n8n workflow static data. Survives n8n restarts — the trigger resumes from where it left off.
4. **Duplicate safety**: Each item ID is tracked. Even if Graph replays a delta page, the same item is never emitted twice.

### Trigger Parameters

| Parameter | Type | Default | Description |
|---|---|---|---|
| **Library URL** | string | *(required)* | Full SharePoint URL to the document library to monitor |
| **Folder Path** | string | *(empty)* | Optional: monitor only a specific folder (relative path). Leave empty for entire library |
| **Extensions Filter** | string | *(empty)* | Optional: comma-separated extensions to trigger on, e.g. `pdf,docx,xlsx` |
| **Include Folders** | boolean | `false` | Also trigger when new folders are created |
| **Max Items Per Poll** | number | `100` | Maximum new items to emit per poll cycle |
| **Reset State** | boolean | `false` | Clear stored checkpoint and re-scan from scratch |

### Trigger Output Fields

Each emitted item contains rich metadata:

| Field | Description |
|---|---|
| `itemId` | Graph drive item ID |
| `driveId` | Graph drive ID |
| `siteId` | Graph site ID |
| `driveName` | Document library display name |
| `name` | File name (e.g. `Report.pdf`) |
| `fullPath` | Full path relative to library root |
| `size` | File size in bytes |
| `mimeType` | MIME type (e.g. `application/pdf`) |
| `isFolder` | `true` if the item is a folder |
| `createdDateTime` | ISO timestamp when the item was created |
| `lastModifiedDateTime` | ISO timestamp of last modification |
| `createdByName` | Display name of the user who created the item |
| `createdByEmail` | Email of the creator |
| `createdById` | Azure AD user ID of the creator |
| `lastModifiedByName` | Display name of last modifier |
| `lastModifiedByEmail` | Email of last modifier |
| `parentFolderId` | Graph ID of the parent folder |
| `parentPath` | Relative path of the parent folder |
| `webUrl` | Direct SharePoint URL to the item |
| `graphDownloadPath` | Graph API path to download the file content |
| `graphItemPath` | Graph API path to the item metadata |

### Example: Auto-process new documents

```
SharePoint Item Created (trigger, polls every 5 min)
  → IF (mimeType == "application/pdf")
  → SharePoint Library Downloader [Download mode, File Item ID = {{$json.itemId}}]
  → Your processing node (OCR, classification, etc.)
```

### Production notes

- **Poll interval**: Configure in n8n workflow settings (Settings → Polling Interval). Recommended: 1–5 minutes for active libraries.
- **Large libraries**: The baseline scan may take several poll cycles for libraries with 100K+ files. The trigger pages through delta results across polls and will start emitting new items once baseline completes.
- **Known IDs cap**: The trigger stores up to 50,000 most recent item IDs. For very large libraries with constant churn, older IDs may be evicted — this is safe as long as the delta link is valid.
- **Delta token expiry**: If the n8n instance is offline for an extended period and the Graph delta token expires, the trigger automatically resets and re-scans.

---

## Downloading Files Listed by Metadata / Delta Mode

### Why the n8n built-in "Download File" node may return 404

The n8n built-in **Microsoft SharePoint → Download File** node constructs this Graph API call internally:

```
GET /sites/{site}/drive/items/{file}/content
```

It uses **`/drive/`** (singular) — meaning the site's **default drive only**. It does **not** accept a specific `driveId`. If your files live in a document library that is not the site's default drive, the Download File node will return **404 — "The resource you are requesting could not be found"**, even though the IDs are correct.

### Recommended approach: Two-node workflow (Metadata → Download by ID)

Use **two instances of this same node** in your workflow:

1. **Node 1** — `Metadata Only` mode → lists all files (fast, no downloads)
2. **Loop** — `Split In Batches` node to iterate one file at a time
3. **Node 2** — `Download Files (Binary)` mode with **File Item ID** set to `={{$json.itemId}}`

```
SharePoint Library Downloader [Metadata Only mode]
  → Split In Batches (batch size = 1)
  → SharePoint Library Downloader [Download mode, File Item ID = {{$json.itemId}}]
```

**Node 2 setup:**
| Parameter | Value |
|---|---|
| **Mode** | `Download Files (Binary)` |
| **Library URL** | Same URL as Node 1 |
| **File Item ID** | `={{$json.itemId}}` |

When **File Item ID** is set, the node skips folder traversal entirely and downloads only that single file by its Graph item ID. This is fast and efficient.

### Alternative: HTTP Request node

The Metadata and Delta modes also output a `graphDownloadPath` field for use with an **HTTP Request** node:

| HTTP Request Parameter | Value |
|---|---|
| **Method** | `GET` |
| **URL** | `=https://graph.microsoft.com/v1.0{{ $json.graphDownloadPath }}` |
| **Authentication** | Predefined Credential Type → Microsoft SharePoint OAuth2 API |
| **Response Format** | File |

### If your library IS the default drive

If your document library is the site's default drive (typically "Documents"), the n8n built-in Download File node will also work:

| SharePoint "Download File" Parameter | Expression |
|---|---|
| **Site (By ID)** | `={{$json.siteId}}` |
| **Parent Folder (By ID)** | `={{$json.parentFolderId}}` |
| **File (By ID)** | `={{$json.itemId}}` |

### Output fields reference

| Field | Description |
|---|---|
| `siteId` | Graph API site ID (`hostname,siteGuid,webGuid`) |
| `driveId` | Graph API drive ID (specific document library) |
| `itemId` | Graph API drive item ID (the file) |
| `parentFolderId` | Graph API item ID of the containing folder |
| `parentPath` | Relative folder path within the library |
| `graphDownloadPath` | Ready-to-use Graph API path: `/drives/{driveId}/items/{itemId}/content` |
| `webUrl` | Browser-accessible URL to the file |

---

## Supported URL Formats

| Format | Example |
|---|---|
| Classic | `https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/Folder` |
| Query `?id=` | `https://contoso.sharepoint.com/...?id=%2Fsites%2FMySite%2FShared%20Documents%2FFolder` |
| Modern sharing | `https://contoso.sharepoint.com/:f:/r/sites/MySite/Shared%20Documents/Folder` |

---

## How It Works — Graph Endpoints

| Step | Endpoint | Purpose |
|---|---|---|
| Resolve site | `GET /sites/{hostname}:/{sitePath}` | Find the SharePoint site |
| List drives | `GET /sites/{siteId}/drives` | Enumerate document libraries |
| Resolve folder | `GET /drives/{driveId}/root:/{path}:` | Find the target folder item |
| List children | `GET /drives/{driveId}/items/{id}/children` | Paginated folder listing |
| Download file | `GET /drives/{driveId}/items/{id}/content` | Binary file download |
| Delta query | `GET /drives/{driveId}/root/delta` | Incremental change tracking |

### Drive Selection Heuristic

When the URL does not specify a library name, the node selects a drive in this priority order:
1. Drive named **"Documents"**
2. Drive named **"Shared Documents"**
3. First drive with `driveType === "documentLibrary"`
4. If only one drive exists, use it
5. Otherwise, fail with the list of available drives

---

## Local Development

```bash
# Install dependencies
npm install

# Build
npm run build

# Watch mode
npm run dev

# Run tests
npm test

# Lint
npm run lint
npm run lintfix
```

---

## Project Structure

```
├── credentials/
│   └── MicrosoftSharePointDownloaderOAuth2.credentials.ts   # OAuth2 credential type
├── nodes/
│   └── SharePointLibraryDownloader/
│       ├── SharePointLibraryDownloader.node.ts               # Main node logic
│       └── sharepoint.svg                                    # Node icon
├── src/
│   ├── urlResolver.ts     # URL parsing & normalization (pure functions)
│   ├── graphClient.ts     # Thin Graph HTTP client with retry/backoff + delta page helper
│   ├── traversal.ts       # Folder traversal with recursion & filtering
│   ├── download.ts        # File download → n8n binary items
│   ├── deltaSync.ts       # Delta sync engine (incremental change tracking)
│   ├── stateStore.ts      # Checkpoint persistence via n8n workflow static data
│   ├── errors.ts          # Custom error classes with user-friendly messages
│   └── index.ts           # Barrel exports
├── __tests__/
│   ├── urlResolver.test.ts
│   ├── traversal.test.ts
│   ├── stateStore.test.ts
│   └── deltaSync.test.ts
├── package.json
├── tsconfig.json
└── README.md
```

---

## Scaling to Millions of Files

SharePoint document libraries can contain millions of files. A full enumeration using the traditional `children` endpoint is not feasible for such libraries — it would take hours, consume excessive memory, and likely hit throttling limits.

### Why Delta Mode Exists

The **Incremental Sync (Delta)** mode solves this by using Microsoft Graph's [delta query](https://learn.microsoft.com/en-us/graph/api/driveitem-delta):

- **First run**: Enumerates the entire drive incrementally, page by page, with checkpointing. If the run hits a time/page/item limit, it saves its position and resumes on the next execution.
- **Subsequent runs**: Only fetches items that have changed (created, updated, deleted) since the last checkpoint. A library with 2M files but only 50 changes will process just those 50 items.

### How Checkpointing Works

State is stored in n8n's **workflow static data** (`this.getWorkflowStaticData('global')`), keyed by:

```
{stateKey}::{siteId}::{driveId}::{folderPath}
```

Each run saves either:
- A **nextLink** (partially completed page sequence — resume from here next run)
- A **deltaLink** (completed sync cycle — use this to fetch only changes next time)

### Recommended Workflow Pattern

For large libraries, use a **scheduled workflow** that runs Delta mode repeatedly:

```
Schedule Trigger (every 5 min)
  → SharePoint Library Downloader [Delta mode]
  → IF (isComplete = false) → [loop or just wait for next schedule]
  → IF (items found) → Split In Batches → process/download selectively
```

**Key settings for large libraries:**
- **Max Items Per Run**: `2000–5000` (keeps memory bounded)
- **Max Pages Per Run**: `20–50`
- **Max Runtime Seconds**: `90–120` (leave headroom before workflow timeout)

### Resetting Sync State

If you see "delta token expired" errors (happens when too much time passes between runs), enable **Reset Sync State** for one execution. This clears the stored checkpoint and starts a fresh full enumeration.

### Folder Scoping

Even in Delta mode, you can point the **Library URL** to a specific folder within the library. The node will still use the drive-level delta query (which is what Graph supports), but it will **filter results** to only include items whose path falls under the specified folder. The checkpoint is scoped per folder path, so different folders maintain independent sync states.

---

## Phase 3 Roadmap (Not Implemented)

### ZIP Output Mode
- Add an output mode toggle: "One item per file" (current) vs "Single ZIP archive"
- Bundle all downloaded files into a single ZIP binary item
- Include a `manifest.json` inside the ZIP with file metadata (name, path, size, modified date, itemId)
- Use `archiver` or `jszip` library for in-memory ZIP creation

### Additional Enhancements
- Parallel download with configurable concurrency (e.g. 5 concurrent downloads)
- Progress reporting via n8n execution data
- Support for SharePoint on-premises via app-only auth (certificate-based)

---

## License

MIT
