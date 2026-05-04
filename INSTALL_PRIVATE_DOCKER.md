# Installing SharePoint Library Downloader — Private Docker Image Method

This guide walks you through building a **custom n8n Docker image** that has the SharePoint Library Downloader node pre-installed. No npm commands are needed at runtime — the node files are baked into the image.

> **Reference**: [n8n docs — Install private nodes](https://docs.n8n.io/integrations/community-nodes/installation/private-nodes/)

---

## Prerequisites

- Docker and Docker Compose installed on your machine
- The `release/docker/` folder from this package, containing:
  - `Dockerfile`
  - `docker-compose.yml`
  - `dist/` folder (the built node files)

---

## How It Works

The official n8n Docker image looks for custom nodes in `/home/node/.n8n/custom/`. Any `.node.js` and `.credentials.js` files placed there (along with their dependencies) are loaded automatically on startup.

Our `Dockerfile` extends the official n8n image and copies the pre-built node and credential files into that directory.

---

## Step-by-step Installation

### 1. Navigate to the release/docker folder

```bash
cd release/docker
```

Verify the folder contains:

```
release/docker/
  Dockerfile
  docker-compose.yml
  dist/
    credentials/
      MicrosoftSharePointDownloaderOAuth2.credentials.js
      ...
    nodes/
      SharePointLibraryDownloader/
        SharePointLibraryDownloader.node.js
        sharepoint.svg
        ...
    src/
      errors.js
      graphClient.js
      traversal.js
      download.js
      urlResolver.js
      index.js
      ...
```

---

### 2. Build the custom Docker image

```bash
docker build -t n8n-custom:latest .
```

To pin a specific n8n version (recommended for production):

```bash
docker build --build-arg N8N_VERSION=1.70.3 -t n8n-custom:1.70.3 .
```

> Replace `1.70.3` with the n8n version you want to use.

---

### 3. Start n8n with Docker Compose

```bash
docker compose up -d
```

This starts n8n on port **5678** with a persistent data volume.

---

### 4. Verify the installation

1. Open your browser and go to: **http://localhost:5678**
2. Create a new workflow (or edit an existing one)
3. Click **+** to add a node
4. Search for **"SharePoint Library Downloader"**
5. The node should appear in the list

---

## Environment Variables

The `docker-compose.yml` includes these important settings:

| Variable | Value | Purpose |
|---|---|---|
| `N8N_COMMUNITY_PACKAGES_ENABLED` | `true` | **Required.** Enables loading of community/custom nodes |
| `N8N_CUSTOM_EXTENSIONS` | `/home/node/.n8n/custom` | Points n8n to the custom nodes directory |

You can add more environment variables (e.g., database config, SMTP) to the `docker-compose.yml` file as needed.

---

## Updating to a New Version of the Node

1. Replace the `dist/` folder with the new version
2. Rebuild the image:
   ```bash
   docker build -t n8n-custom:latest .
   ```
3. Restart:
   ```bash
   docker compose down
   docker compose up -d
   ```

---

## Updating the n8n Version

```bash
docker build --build-arg N8N_VERSION=<new-version> -t n8n-custom:<new-version> .
```

Then update the image tag in `docker-compose.yml` and restart.

---

## Troubleshooting

| Problem | Solution |
|---|---|
| Node does not appear | Check container logs: `docker compose logs n8n` |
| "Community packages not enabled" | Ensure `N8N_COMMUNITY_PACKAGES_ENABLED=true` is set in `docker-compose.yml` |
| Permission errors on startup | The Dockerfile sets ownership to `node:node`. If you mount volumes, ensure the host directory is writable by UID 1000 |
| OAuth2 callback errors | Set your Azure App Registration redirect URI to `http://localhost:5678/rest/oauth2-credential/callback` (adjust host/port for production) |
| Files missing inside container | Run `docker exec -it n8n-custom ls /home/node/.n8n/custom/` to verify files are present |

---

## Production Recommendations

- **Pin the n8n version** in the `docker build` command and `docker-compose.yml` — do not use `latest` in production
- **Use HTTPS** with a reverse proxy (Traefik, nginx) in front of n8n
- **Back up** the `/home/node/.n8n` volume regularly
- **Set a strong encryption key** via `N8N_ENCRYPTION_KEY` environment variable
