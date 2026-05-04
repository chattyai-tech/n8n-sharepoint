#!/bin/bash
# =============================================================================
# n8n Custom Plugins Installer
# =============================================================================
# Installs SharePoint Downloader + MsgParser nodes into an n8n Docker container.
#
# Usage:
#   ./install.sh <container_name>
#
# Example:
#   ./install.sh n8n-dev
#   ./install.sh chatty-ai-v4-n8n-1
#
# Prerequisites:
#   - Docker must be running
#   - The n8n container must be running
#   - You must have docker exec permissions
# =============================================================================

set -e

CONTAINER="${1:?Usage: ./install.sh <container_name>}"
SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PLUGINS_DIR="$SCRIPT_DIR/plugins"

echo "========================================="
echo " n8n Custom Plugins Installer"
echo "========================================="
echo " Target container: $CONTAINER"
echo ""

# Verify container is running
if ! docker inspect "$CONTAINER" &>/dev/null; then
  echo "ERROR: Container '$CONTAINER' not found or not running."
  exit 1
fi

echo "[1/4] Copying plugin packages to container..."
docker cp "$PLUGINS_DIR/n8n-nodes-sharepoint-downloader-0.3.7.tgz" "$CONTAINER:/tmp/"
docker cp "$PLUGINS_DIR/netplans-n8n-nodes-msgparser-1.0.2.tgz" "$CONTAINER:/tmp/"

echo "[2/4] Installing SharePoint Downloader node (v0.3.7)..."
docker exec "$CONTAINER" sh -c 'cd /home/node/.n8n/nodes && npm install /tmp/n8n-nodes-sharepoint-downloader-0.3.7.tgz 2>&1'

echo "[3/4] Installing MsgParser node (v1.0.2)..."
docker exec "$CONTAINER" sh -c 'cd /home/node/.n8n/nodes && npm install /tmp/netplans-n8n-nodes-msgparser-1.0.2.tgz 2>&1'

echo "[4/4] Restarting n8n container..."
docker restart "$CONTAINER"

echo ""
echo "========================================="
echo " Installation complete!"
echo "========================================="
echo ""
echo "Next steps:"
echo "  1. Wait ~15 seconds for n8n to start up"
echo "  2. Open your n8n instance in a browser"
echo "  3. Verify the nodes appear:"
echo "     - 'SharePoint Item Created' (trigger)"
echo "     - 'SharePoint Library Downloader'"
echo "     - 'MsgParser'"
echo "  4. Configure credentials (see README.md)"
echo "  5. Import the workflow from workflows/ folder (optional)"
echo ""
