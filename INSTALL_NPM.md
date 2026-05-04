# Installing SharePoint Library Downloader — npm Package Method

This guide walks you through installing the **SharePoint Library Downloader** community node into your n8n instance running in Docker.

> **Reference**: [n8n docs — Install community nodes manually](https://docs.n8n.io/integrations/community-nodes/installation/manual-install/)

---

## Prerequisites

- A running n8n Docker container (or Docker Compose stack)
- The package file: `n8n-nodes-sharepoint-downloader-0.1.0.tgz`

---

## Step-by-step Installation

### 1. Copy the package file into the container

From your host machine, copy the `.tgz` file into the running container:

```bash
docker cp n8n-nodes-sharepoint-downloader-0.1.0.tgz <container-name>:/tmp/
```

> Replace `<container-name>` with the name or ID of your n8n container.  
> To find it, run: `docker ps`

---

### 2. Open a shell inside the container

```bash
docker exec -it <container-name> sh
```

---

### 3. Create the custom nodes directory and install

```bash
mkdir -p ~/.n8n/nodes
cd ~/.n8n/nodes
npm init -y
npm install /tmp/n8n-nodes-sharepoint-downloader-0.1.0.tgz
```

> **What this does**: n8n automatically scans `~/.n8n/nodes/node_modules/` for packages  
> whose name starts with `n8n-nodes-` and that contain valid `n8n` fields in `package.json`.

---

### 4. Exit the shell

```bash
exit
```

---

### 5. Restart the n8n container

```bash
docker restart <container-name>
```

---

### 6. Verify the installation

1. Open n8n in your browser
2. Create a new workflow (or edit an existing one)
3. Click **+** to add a node
4. Search for **"SharePoint Library Downloader"**
5. The node should appear in the list

If it does not appear, check the n8n container logs for errors:

```bash
docker logs <container-name>
```

---

## Updating to a New Version

To update the node to a newer version, repeat steps 1–5 with the new `.tgz` file. npm will replace the old version automatically.

---

## Uninstalling

```bash
docker exec -it <container-name> sh
cd ~/.n8n/nodes
npm uninstall n8n-nodes-sharepoint-downloader
exit
docker restart <container-name>
```

---

## Troubleshooting

| Problem | Solution |
|---|---|
| Node does not appear after restart | Check that `~/.n8n/nodes/node_modules/n8n-nodes-sharepoint-downloader/dist/` exists inside the container |
| "Cannot find module" errors in logs | Run `npm install` again inside `~/.n8n/nodes` |
| Permission errors | The n8n Docker image runs as user `node`. Ensure the `~/.n8n/nodes` directory is owned by `node:node` |
| OAuth2 callback errors | Ensure your Azure App Registration redirect URI matches your n8n URL: `https://<your-n8n-host>/rest/oauth2-credential/callback` |

---

## Alternative: Install from a Private npm Registry

If your organization hosts a private npm registry, you can publish the package there and install it directly:

```bash
docker exec -it <container-name> sh
mkdir -p ~/.n8n/nodes
cd ~/.n8n/nodes
npm init -y
npm install n8n-nodes-sharepoint-downloader --registry https://your-registry.example.com
exit
docker restart <container-name>
```
