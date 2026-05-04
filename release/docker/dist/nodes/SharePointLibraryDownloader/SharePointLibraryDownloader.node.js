"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.SharePointLibraryDownloader = void 0;
const n8n_workflow_1 = require("n8n-workflow");
const urlResolver_1 = require("../../src/urlResolver");
const graphClient_1 = require("../../src/graphClient");
const traversal_1 = require("../../src/traversal");
const download_1 = require("../../src/download");
const errors_1 = require("../../src/errors");
class SharePointLibraryDownloader {
    constructor() {
        this.description = {
            displayName: 'SharePoint Library Downloader',
            name: 'sharePointLibraryDownloader',
            icon: 'file:sharepoint.svg',
            group: ['input'],
            version: 1,
            subtitle: 'Download files from SharePoint',
            description: 'Download all files from a SharePoint document library or folder via Microsoft Graph',
            defaults: {
                name: 'SharePoint Library Downloader',
            },
            inputs: ['main'],
            outputs: ['main'],
            credentials: [
                {
                    name: 'microsoftSharePointDownloaderOAuth2',
                    required: true,
                },
            ],
            properties: [
                {
                    displayName: 'Library URL',
                    name: 'libraryUrl',
                    type: 'string',
                    default: '',
                    required: true,
                    placeholder: 'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/MyFolder',
                    description: 'Full URL of the SharePoint document library or folder. Supports classic URLs, ?id= URLs, and modern sharing links.',
                },
                {
                    displayName: 'Recursive',
                    name: 'recursive',
                    type: 'boolean',
                    default: true,
                    description: 'Whether to include files from subfolders recursively',
                },
                {
                    displayName: 'Extensions Allowlist',
                    name: 'extensionsAllowlist',
                    type: 'string',
                    default: '',
                    placeholder: 'pdf,docx,xlsx',
                    description: 'Comma-separated list of file extensions to include (e.g. "pdf,docx,xlsx"). Leave empty to include all file types.',
                },
                {
                    displayName: 'Filename Filter (Glob)',
                    name: 'filenameFilter',
                    type: 'string',
                    default: '',
                    placeholder: 'Report_*.pdf',
                    description: 'Glob pattern to filter file names (e.g. "Report_*.pdf", "*.xlsx"). Supports * (any chars) and ? (single char). Leave empty for no filter.',
                },
                {
                    displayName: 'Max Files',
                    name: 'maxFiles',
                    type: 'number',
                    default: 500,
                    typeOptions: {
                        minValue: 1,
                        maxValue: 10000,
                    },
                    description: 'Maximum number of files to download. Traversal stops when this limit is reached.',
                },
            ],
        };
    }
    async execute() {
        const items = this.getInputData();
        const allResults = [];
        for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
            try {
                const libraryUrl = this.getNodeParameter('libraryUrl', itemIndex, '');
                const recursive = this.getNodeParameter('recursive', itemIndex, true);
                const extensionsAllowlist = this.getNodeParameter('extensionsAllowlist', itemIndex, '');
                const filenameFilter = this.getNodeParameter('filenameFilter', itemIndex, '');
                const maxFiles = this.getNodeParameter('maxFiles', itemIndex, 500);
                // Step A: Parse & normalize URL
                const parsed = (0, urlResolver_1.parseSharePointUrl)(libraryUrl);
                this.logger.debug(`[SharePoint Downloader] Parsed URL → hostname=${parsed.hostname}, sitePath=${parsed.sitePath}, library=${parsed.libraryName}, folder=${parsed.folderPath}`);
                // Create Graph client
                const client = new graphClient_1.N8nGraphClient(this, itemIndex);
                // Step B: Resolve site
                let site;
                try {
                    site = await (0, graphClient_1.resolveSite)(client, parsed.hostname, parsed.sitePath);
                }
                catch (err) {
                    const statusCode = err.statusCode;
                    if (statusCode === 404) {
                        throw new errors_1.SiteNotFoundError(parsed.hostname, parsed.sitePath);
                    }
                    if (statusCode === 401 || statusCode === 403) {
                        throw new errors_1.InsufficientPermissionsError(`Cannot access site at ${parsed.hostname}${parsed.sitePath}`);
                    }
                    throw err;
                }
                this.logger.debug(`[SharePoint Downloader] Resolved site: id=${site.id}, name="${site.displayName}"`);
                // Step C: Resolve document library (drive)
                const drives = await (0, graphClient_1.listDrives)(client, site.id);
                const driveNames = drives.map(d => d.name);
                this.logger.debug(`[SharePoint Downloader] Found ${drives.length} drives: ${driveNames.join(', ')}`);
                let selectedDrive;
                if (parsed.libraryName) {
                    // Try exact match first
                    selectedDrive = drives.find(d => d.name.toLowerCase() === parsed.libraryName.toLowerCase());
                    if (!selectedDrive) {
                        // Try fuzzy: "Shared Documents" might be stored as "Documents" etc.
                        selectedDrive = drives.find(d => d.name.toLowerCase().includes(parsed.libraryName.toLowerCase()) ||
                            parsed.libraryName.toLowerCase().includes(d.name.toLowerCase()));
                    }
                    if (!selectedDrive) {
                        throw new errors_1.DriveNotFoundError(parsed.libraryName, driveNames);
                    }
                }
                else {
                    // Heuristic: pick the default documents library
                    // Priority: "Documents" > "Shared Documents" > first documentLibrary drive
                    selectedDrive =
                        drives.find(d => d.name === 'Documents') ??
                            drives.find(d => d.name === 'Shared Documents') ??
                            drives.find(d => d.driveType === 'documentLibrary');
                    if (!selectedDrive) {
                        if (drives.length === 1) {
                            selectedDrive = drives[0];
                        }
                        else {
                            throw new errors_1.DriveAmbiguousError(driveNames);
                        }
                    }
                }
                this.logger.debug(`[SharePoint Downloader] Selected drive: id=${selectedDrive.id}, name="${selectedDrive.name}"`);
                // Step D: Resolve folder item
                let folderItem;
                try {
                    folderItem = await (0, graphClient_1.resolveFolder)(client, selectedDrive.id, parsed.folderPath);
                }
                catch (err) {
                    const statusCode = err.statusCode;
                    if (statusCode === 404) {
                        throw new errors_1.FolderNotFoundError(parsed.folderPath || '(library root)');
                    }
                    if (statusCode === 403) {
                        throw new errors_1.InsufficientPermissionsError(`Cannot access folder "${parsed.folderPath}" in drive "${selectedDrive.name}"`);
                    }
                    throw err;
                }
                this.logger.debug(`[SharePoint Downloader] Resolved folder item: id=${folderItem.id}, name="${folderItem.name}"`);
                // Step E: Traverse children
                const traversalOptions = {
                    recursive,
                    maxFiles,
                    extensionsAllowlist,
                    filenameFilter,
                };
                const traversalResult = await (0, traversal_1.traverseFolder)(client, selectedDrive.id, folderItem.id, traversalOptions, this.logger);
                this.logger.debug(`[SharePoint Downloader] Traversal result: ${traversalResult.files.length} files to download, ` +
                    `${traversalResult.totalFound} total found, ${traversalResult.foldersTraversed} folders traversed, ` +
                    `maxFilesReached=${traversalResult.maxFilesReached}`);
                // Step F: Download files
                const downloadCtx = {
                    client,
                    executeFunctions: this,
                    driveId: selectedDrive.id,
                    siteId: site.id,
                };
                const downloadedItems = await (0, download_1.downloadAllFiles)(downloadCtx, traversalResult.files, this.logger);
                allResults.push(...downloadedItems);
                // If max files was reached, add an info item
                if (traversalResult.maxFilesReached) {
                    allResults.push({
                        json: {
                            _warning: `Max files limit (${maxFiles}) reached. ${traversalResult.totalFound} files were found but only ${traversalResult.files.length} were downloaded. Increase the "Max Files" parameter to download more.`,
                            maxFiles,
                            totalFound: traversalResult.totalFound,
                            downloaded: traversalResult.files.length,
                        },
                    });
                }
            }
            catch (error) {
                // Convert known errors to NodeOperationError with user-friendly messages
                if (error instanceof errors_1.SharePointDownloaderError) {
                    throw new n8n_workflow_1.NodeOperationError(this.getNode(), error.message, {
                        itemIndex,
                        description: error.context
                            ? `Context: ${JSON.stringify(error.context)}`
                            : undefined,
                    });
                }
                // Try to map raw HTTP errors from Graph
                const statusCode = error.statusCode;
                if (statusCode) {
                    const body = error.body;
                    let parsedBody;
                    try {
                        parsedBody = body ? JSON.parse(body) : undefined;
                    }
                    catch {
                        parsedBody = undefined;
                    }
                    const mapped = (0, errors_1.mapGraphError)(statusCode, parsedBody);
                    throw new n8n_workflow_1.NodeOperationError(this.getNode(), mapped.message, { itemIndex });
                }
                // Unknown error — rethrow
                if (error instanceof Error) {
                    throw new n8n_workflow_1.NodeOperationError(this.getNode(), error.message, { itemIndex });
                }
                throw new n8n_workflow_1.NodeOperationError(this.getNode(), String(error), { itemIndex });
            }
        }
        return [allResults];
    }
}
exports.SharePointLibraryDownloader = SharePointLibraryDownloader;
//# sourceMappingURL=SharePointLibraryDownloader.node.js.map