"use strict";
/**
 * Thin Microsoft Graph HTTP client that delegates auth to n8n credentials.
 *
 * All Graph API calls go through this module so that:
 *   - Auth token injection is centralized
 *   - Retry / back-off for 429 & 503 is handled uniformly
 *   - Unit tests can mock a single interface
 *
 * Graph endpoints used:
 *   GET /sites/{hostname}:/{sitePath}                     — resolve site
 *   GET /sites/{siteId}/drives                            — list drives
 *   GET /drives/{driveId}/root:/{folderPath}:             — resolve folder item
 *   GET /drives/{driveId}/items/{itemId}/children         — list children (with pagination)
 *   GET /drives/{driveId}/items/{itemId}/content          — download file content
 */
Object.defineProperty(exports, "__esModule", { value: true });
exports.downloadFileContent = exports.listChildren = exports.resolveFolder = exports.listDrives = exports.resolveSite = exports.N8nGraphClient = void 0;
const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const MAX_RETRIES = 3;
const DEFAULT_RETRY_MS = 2000;
/**
 * Production Graph client that uses n8n's httpRequestWithAuthentication.
 */
class N8nGraphClient {
    constructor(executeFunctions, itemIndex) {
        this.executeFunctions = executeFunctions;
        this.itemIndex = itemIndex;
    }
    async request(opts) {
        const result = await this.doRequest(opts, false);
        return result;
    }
    async requestBinary(opts) {
        const result = await this.doRequest(opts, true);
        return result;
    }
    async doRequest(opts, binary, retryCount = 0) {
        const requestUrl = opts.fullUrl ?? `${GRAPH_BASE}${opts.url}`;
        const requestOptions = {
            method: opts.method ?? 'GET',
            url: requestUrl,
            qs: opts.qs,
            returnFullResponse: false,
            json: !binary,
        };
        if (binary) {
            requestOptions.encoding = 'arraybuffer';
            requestOptions.json = false;
        }
        try {
            const response = await this.executeFunctions.helpers.httpRequestWithAuthentication.call(this.executeFunctions, 'microsoftSharePointDownloaderOAuth2', requestOptions);
            return response;
        }
        catch (error) {
            const statusCode = error.statusCode ?? error.httpCode;
            if (statusCode && [429, 503].includes(statusCode) && retryCount < MAX_RETRIES) {
                const retryAfter = this.parseRetryAfter(error) ?? DEFAULT_RETRY_MS * Math.pow(2, retryCount);
                this.executeFunctions.logger.debug(`[SharePoint Downloader] ${statusCode} received, retrying in ${retryAfter}ms (attempt ${retryCount + 1}/${MAX_RETRIES})`);
                await this.sleep(retryAfter);
                return this.doRequest(opts, binary, retryCount + 1);
            }
            throw error;
        }
    }
    parseRetryAfter(error) {
        const headers = error.response?.headers;
        if (!headers)
            return null;
        const retryAfterRaw = headers['retry-after'];
        if (!retryAfterRaw)
            return null;
        const seconds = parseInt(retryAfterRaw, 10);
        if (isNaN(seconds))
            return null;
        return seconds * 1000;
    }
    sleep(ms) {
        return new Promise(resolve => setTimeout(resolve, ms));
    }
}
exports.N8nGraphClient = N8nGraphClient;
// ----- High-level Graph operations -----
/**
 * Resolve a SharePoint site by hostname and site path.
 * GET /sites/{hostname}:/{sitePath}
 */
async function resolveSite(client, hostname, sitePath) {
    return client.request({
        url: `/sites/${hostname}:${sitePath}`,
    });
}
exports.resolveSite = resolveSite;
/**
 * List all drives (document libraries) for a site.
 * GET /sites/{siteId}/drives
 */
async function listDrives(client, siteId) {
    const resp = await client.request({
        url: `/sites/${siteId}/drives`,
    });
    return resp.value;
}
exports.listDrives = listDrives;
/**
 * Resolve a folder item by drive ID and path.
 * GET /drives/{driveId}/root:/{folderPath}:
 * If folderPath is empty, resolves the drive root.
 */
async function resolveFolder(client, driveId, folderPath) {
    const url = folderPath
        ? `/drives/${driveId}/root:/${encodeURIComponent(folderPath).replace(/%2F/gi, '/')}:`
        : `/drives/${driveId}/root`;
    return client.request({ url });
}
exports.resolveFolder = resolveFolder;
/**
 * List children of a folder with full pagination support.
 * GET /drives/{driveId}/items/{itemId}/children
 */
async function listChildren(client, driveId, itemId) {
    const allItems = [];
    let url = `/drives/${driveId}/items/${itemId}/children`;
    let fullUrl;
    const qs = { $top: '200' };
    while (url || fullUrl) {
        const resp = await client.request(fullUrl ? { fullUrl } : { url: url, qs });
        allItems.push(...resp.value);
        fullUrl = resp['@odata.nextLink'];
        url = undefined;
    }
    return allItems;
}
exports.listChildren = listChildren;
/**
 * Download file content as a Buffer.
 * GET /drives/{driveId}/items/{itemId}/content
 */
async function downloadFileContent(client, driveId, itemId) {
    return client.requestBinary({
        url: `/drives/${driveId}/items/${itemId}/content`,
    });
}
exports.downloadFileContent = downloadFileContent;
//# sourceMappingURL=graphClient.js.map