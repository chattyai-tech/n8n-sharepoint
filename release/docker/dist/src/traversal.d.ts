/**
 * Folder traversal logic with recursion, cycle safety, filtering, and max-file enforcement.
 */
import { IGraphClient, GraphDriveItem } from './graphClient';
export interface TraversalOptions {
    recursive: boolean;
    maxFiles: number;
    /** Comma-separated list of allowed extensions (e.g. "pdf,docx,xlsx"). Empty = all. */
    extensionsAllowlist: string;
    /** Glob pattern to match file names. Empty = all. Uses simple wildcard matching. */
    filenameFilter: string;
}
export interface TraversalResult {
    files: GraphDriveItem[];
    /** True if traversal was stopped because maxFiles was reached */
    maxFilesReached: boolean;
    /** Total number of files found (including those beyond the limit) */
    totalFound: number;
    /** Number of folders traversed */
    foldersTraversed: number;
}
/**
 * Simple glob-to-regex converter supporting only * and ? wildcards.
 * Used for filename filtering.
 */
export declare function globToRegex(glob: string): RegExp;
/**
 * Check if a filename matches the extension allowlist.
 */
export declare function matchesExtensions(fileName: string, extensionsCsv: string): boolean;
/**
 * Check if a filename matches the glob filter.
 */
export declare function matchesFilenameFilter(fileName: string, filter: string): boolean;
/**
 * Traverse a folder (optionally recursive) and collect file items.
 *
 * Uses breadth-first traversal with cycle detection via visited item IDs.
 */
export declare function traverseFolder(client: IGraphClient, driveId: string, rootItemId: string, options: TraversalOptions, logger?: {
    debug: (msg: string) => void;
}): Promise<TraversalResult>;
