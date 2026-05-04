# Custom n8n Docker image with SharePoint Library Downloader pre-installed
#
# Build:
#   docker build -t n8n-custom:latest .
#   docker build --build-arg N8N_VERSION=1.70.3 -t n8n-custom:1.70.3 .

ARG N8N_VERSION=latest
FROM n8nio/n8n:${N8N_VERSION}

# Switch to root to copy files and set permissions
USER root

# Create the custom nodes directory
RUN mkdir -p /home/node/.n8n/custom

# Copy the pre-built node, credential, and supporting source files
COPY dist/nodes/ /home/node/.n8n/custom/nodes/
COPY dist/credentials/ /home/node/.n8n/custom/credentials/
COPY dist/src/ /home/node/.n8n/custom/src/

# Flatten: n8n expects .node.js and .credentials.js files to be discoverable
# under the custom directory. Copy them to the root of custom/ as well.
RUN cp /home/node/.n8n/custom/nodes/SharePointLibraryDownloader/SharePointLibraryDownloader.node.js \
       /home/node/.n8n/custom/SharePointLibraryDownloader.node.js && \
    cp /home/node/.n8n/custom/nodes/SharePointLibraryDownloader/SharePointLibraryDownloader.node.js.map \
       /home/node/.n8n/custom/SharePointLibraryDownloader.node.js.map 2>/dev/null || true && \
    cp /home/node/.n8n/custom/nodes/SharePointLibraryDownloader/sharepoint.svg \
       /home/node/.n8n/custom/sharepoint.svg 2>/dev/null || true && \
    cp /home/node/.n8n/custom/credentials/MicrosoftSharePointDownloaderOAuth2.credentials.js \
       /home/node/.n8n/custom/MicrosoftSharePointDownloaderOAuth2.credentials.js && \
    cp /home/node/.n8n/custom/credentials/MicrosoftSharePointDownloaderOAuth2.credentials.js.map \
       /home/node/.n8n/custom/MicrosoftSharePointDownloaderOAuth2.credentials.js.map 2>/dev/null || true

# Set correct ownership
RUN chown -R node:node /home/node/.n8n

# Switch back to the non-root user
USER node

# n8n default port
EXPOSE 5678
