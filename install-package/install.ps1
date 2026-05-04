# =============================================================================
# n8n Custom Plugins Installer (Windows PowerShell)
# =============================================================================
# Installs SharePoint Downloader + MsgParser nodes into an n8n Docker container.
#
# Usage:
#   .\install.ps1 -Container <container_name>
#
# Example:
#   .\install.ps1 -Container n8n-dev
#   .\install.ps1 -Container chatty-ai-v4-n8n-1
# =============================================================================

param(
    [Parameter(Mandatory=$true)]
    [string]$Container
)

$ErrorActionPreference = "Stop"
$ScriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$PluginsDir = Join-Path $ScriptDir "plugins"

Write-Host "=========================================" -ForegroundColor Cyan
Write-Host " n8n Custom Plugins Installer" -ForegroundColor Cyan
Write-Host "=========================================" -ForegroundColor Cyan
Write-Host " Target container: $Container"
Write-Host ""

# Verify container is running
$inspect = docker inspect $Container 2>&1
if ($LASTEXITCODE -ne 0) {
    Write-Host "ERROR: Container '$Container' not found or not running." -ForegroundColor Red
    exit 1
}

Write-Host "[1/4] Copying plugin packages to container..." -ForegroundColor Yellow
docker cp "$PluginsDir\n8n-nodes-sharepoint-downloader-0.3.7.tgz" "${Container}:/tmp/"
docker cp "$PluginsDir\netplans-n8n-nodes-msgparser-1.0.2.tgz" "${Container}:/tmp/"

Write-Host "[2/4] Installing SharePoint Downloader node (v0.3.7)..." -ForegroundColor Yellow
docker exec $Container sh -c 'cd /home/node/.n8n/nodes && npm install /tmp/n8n-nodes-sharepoint-downloader-0.3.7.tgz 2>&1'

Write-Host "[3/4] Installing MsgParser node (v1.0.2)..." -ForegroundColor Yellow
docker exec $Container sh -c 'cd /home/node/.n8n/nodes && npm install /tmp/netplans-n8n-nodes-msgparser-1.0.2.tgz 2>&1'

Write-Host "[4/4] Restarting n8n container..." -ForegroundColor Yellow
docker restart $Container

Write-Host ""
Write-Host "=========================================" -ForegroundColor Green
Write-Host " Installation complete!" -ForegroundColor Green
Write-Host "=========================================" -ForegroundColor Green
Write-Host ""
Write-Host "Next steps:"
Write-Host "  1. Wait ~15 seconds for n8n to start up"
Write-Host "  2. Open your n8n instance in a browser"
Write-Host "  3. Verify the nodes appear:"
Write-Host "     - 'SharePoint Item Created' (trigger)"
Write-Host "     - 'SharePoint Library Downloader'"
Write-Host "     - 'MsgParser'"
Write-Host "  4. Configure credentials (see README.md)"
Write-Host "  5. Import the workflow from workflows/ folder (optional)"
Write-Host ""
