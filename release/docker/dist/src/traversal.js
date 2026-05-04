"use strict";
/**
 * Folder traversal logic with recursion, cycle safety, filtering, and max-file enforcement.
 */
Object.defineProperty(exports, "__esModule", { value: true });
exports.traverseFolder = exports.matchesFilenameFilter = exports.matchesExtensions = exports.globToRegex = void 0;
const graphClient_1 = require("./graphClient");
/**
 * Simple glob-to-regex converter supporting only * and ? wildcards.
 * Used for filename filtering.
 */
function globToRegex(glob) {
    const escaped = glob
        .replace(/[.+^${}()|[\]\\]/g, '\\$&')
        .replace(/\*/g, '.*')
        .replace(/\?/g, '.');
    return new RegExp(`^${escaped}$`, 'i');
}
exports.globToRegex = globToRegex;
/**
 * Check if a filename matches the extension allowlist.
 */
function matchesExtensions(fileName, extensionsCsv) {
    if (!extensionsCsv.trim())
        return true;
    const extensions = extensionsCsv
        .split(',')
        .map(e => e.trim().toLowerCase().replace(/^\./, ''))
        .filter(Boolean);
    if (extensions.length === 0)
        return true;
    const ext = fileName.split('.').pop()?.toLowerCase() ?? '';
    return extensions.includes(ext);
}
exports.matchesExtensions = matchesExtensions;
/**
 * Check if a filename matches the glob filter.
 */
function matchesFilenameFilter(fileName, filter) {
    if (!filter.trim())
        return true;
    const regex = globToRegex(filter.trim());
    return regex.test(fileName);
}
exports.matchesFilenameFilter = matchesFilenameFilter;
/**
 * Traverse a folder (optionally recursive) and collect file items.
 *
 * Uses breadth-first traversal with cycle detection via visited item IDs.
 */
async function traverseFolder(client, driveId, rootItemId, options, logger) {
    const files = [];
    const visited = new Set();
    const folderQueue = [{ itemId: rootItemId, depth: 0 }];
    let totalFound = 0;
    let foldersTraversed = 0;
    let maxFilesReached = false;
    while (folderQueue.length > 0) {
        const current = folderQueue.shift();
        // Cycle safety
        if (visited.has(current.itemId)) {
            logger?.debug(`[SharePoint Downloader] Skipping already-visited folder item ${current.itemId}`);
            continue;
        }
        visited.add(current.itemId);
        foldersTraversed++;
        logger?.debug(`[SharePoint Downloader] Listing children of item ${current.itemId} (depth=${current.depth})`);
        const children = await (0, graphClient_1.listChildren)(client, driveId, current.itemId);
        for (const child of children) {
            if (child.folder) {
                // It's a subfolder
                if (options.recursive && !visited.has(child.id)) {
                    folderQueue.push({ itemId: child.id, depth: current.depth + 1 });
                }
                continue;
            }
            if (!child.file)
                continue; // skip non-file, non-folder items
            totalFound++;
            // Apply filters
            if (!matchesExtensions(child.name, options.extensionsAllowlist))
                continue;
            if (!matchesFilenameFilter(child.name, options.filenameFilter))
                continue;
            // Enforce max files
            if (files.length >= options.maxFiles) {
                maxFilesReached = true;
                logger?.debug(`[SharePoint Downloader] Max files limit (${options.maxFiles}) reached. Stopping traversal.`);
                // Clear the queue to stop traversal
                folderQueue.length = 0;
                break;
            }
            files.push(child);
        }
    }
    logger?.debug(`[SharePoint Downloader] Traversal complete: ${files.length} files collected, ${totalFound} total found, ${foldersTraversed} folders traversed`);
    return { files, maxFilesReached, totalFound, foldersTraversed };
}
exports.traverseFolder = traverseFolder;
//# sourceMappingURL=traversal.js.map