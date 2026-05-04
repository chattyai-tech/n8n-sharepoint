# Multi-stage build: compile TypeScript then produce n8n custom image
#
# Build from project root:
#   docker build -t n8n-custom:latest .

ARG N8N_VERSION=latest

# ---- Stage 1: Build the TypeScript source ----
FROM node:20-alpine AS builder

WORKDIR /build

# Copy package files first for layer caching
COPY package.json package-lock.json ./
RUN npm ci

# Copy source files
COPY tsconfig.json gulpfile.js ./
COPY src/ src/
COPY nodes/ nodes/
COPY credentials/ credentials/

# Build: compile TS + copy icons
RUN npx tsc && npx gulp build:icons

# ---- Stage 2: n8n with custom node ----
FROM n8nio/n8n:${N8N_VERSION}

USER root

# Create the custom nodes directory
RUN mkdir -p /home/node/.n8n/custom

# Copy the built output from builder stage
COPY --from=builder /build/dist/nodes/ /home/node/.n8n/custom/nodes/
COPY --from=builder /build/dist/credentials/ /home/node/.n8n/custom/credentials/
COPY --from=builder /build/dist/src/ /home/node/.n8n/custom/src/

# Create wrapper .node.js files at custom/ root that re-export from the real
# location in nodes/. This preserves the ../../src/ require paths in compiled JS.
RUN echo 'module.exports = require("./nodes/SharePointLibraryDownloader/SharePointLibraryDownloader.node.js");' \
      > /home/node/.n8n/custom/SharePointLibraryDownloader.node.js && \
    cp /home/node/.n8n/custom/nodes/SharePointLibraryDownloader/sharepoint.svg \
       /home/node/.n8n/custom/sharepoint.svg 2>/dev/null || true && \
    echo 'module.exports = require("./credentials/MicrosoftSharePointDownloaderOAuth2.credentials.js");' \
      > /home/node/.n8n/custom/MicrosoftSharePointDownloaderOAuth2.credentials.js

# Also create wrapper for SharePointItemCreated if it exists
RUN if [ -f /home/node/.n8n/custom/nodes/SharePointItemCreated/SharePointItemCreated.node.js ]; then \
      echo 'module.exports = require("./nodes/SharePointItemCreated/SharePointItemCreated.node.js");' \
        > /home/node/.n8n/custom/SharePointItemCreated.node.js && \
      cp /home/node/.n8n/custom/nodes/SharePointItemCreated/sharepoint.svg \
         /home/node/.n8n/custom/sharepoint-trigger.svg 2>/dev/null || true; \
    fi

# Set correct ownership
RUN chown -R node:node /home/node/.n8n

USER node

EXPOSE 5678
