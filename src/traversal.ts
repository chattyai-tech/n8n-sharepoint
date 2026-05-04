/**
 * Folder traversal logic with recursion, cycle safety, filtering, and max-file enforcement.
 */

import {
	IGraphClient,
	GraphDriveItem,
	listChildren,
} from './graphClient';
import { MaxFilesReachedError } from './errors';
import { FileFilterOptions, DEFAULT_FILTER_OPTIONS, matchesFilter, FilterableItem } from './fileFilter';

export interface TraversalOptions {
	recursive: boolean;
	maxFiles: number;
	/** Comma-separated list of allowed extensions (e.g. "pdf,docx,xlsx"). Empty = all. */
	extensionsAllowlist: string;
	/** Glob pattern to match file names. Empty = all. Uses simple wildcard matching. */
	filenameFilter: string;
	/** Advanced filter options. If provided, extensionsAllowlist and filenameFilter are ignored. */
	fileFilterOptions?: FileFilterOptions;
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
export function globToRegex(glob: string): RegExp {
	const escaped = glob
		.replace(/[.+^${}()|[\]\\]/g, '\\$&')
		.replace(/\*/g, '.*')
		.replace(/\?/g, '.');
	return new RegExp(`^${escaped}$`, 'i');
}

/**
 * Check if a filename matches the extension allowlist.
 */
export function matchesExtensions(fileName: string, extensionsCsv: string): boolean {
	if (!extensionsCsv.trim()) return true;
	const extensions = extensionsCsv
		.split(',')
		.map(e => e.trim().toLowerCase().replace(/^\./, ''))
		.filter(Boolean);
	if (extensions.length === 0) return true;
	const ext = fileName.split('.').pop()?.toLowerCase() ?? '';
	return extensions.includes(ext);
}

/**
 * Check if a filename matches the glob filter.
 */
export function matchesFilenameFilter(fileName: string, filter: string): boolean {
	if (!filter.trim()) return true;
	const regex = globToRegex(filter.trim());
	return regex.test(fileName);
}

/**
 * Build a FilterableItem from a GraphDriveItem for the advanced filter engine.
 */
function toFilterable(child: GraphDriveItem, parentRelativePath: string): FilterableItem {
	return {
		name: child.name,
		size: child.size,
		createdDateTime: child.createdDateTime,
		lastModifiedDateTime: child.lastModifiedDateTime,
		mimeType: child.file?.mimeType,
		relativePath: parentRelativePath ? `${parentRelativePath}/${child.name}` : child.name,
		contentTypeName: child.listItem?.contentType?.name,
		spFields: child.listItem?.fields as Record<string, unknown> | undefined,
	};
}

/**
 * Traverse a folder (optionally recursive) and collect file items.
 *
 * Uses breadth-first traversal with cycle detection via visited item IDs.
 */
export async function traverseFolder(
	client: IGraphClient,
	driveId: string,
	rootItemId: string,
	options: TraversalOptions,
	logger?: { debug: (msg: string) => void },
): Promise<TraversalResult> {
	const files: GraphDriveItem[] = [];
	const visited = new Set<string>();
	const folderQueue: Array<{ itemId: string; depth: number; relativePath: string }> = [
		{ itemId: rootItemId, depth: 0, relativePath: '' },
	];

	// Build the effective filter: prefer advanced fileFilterOptions, fall back to legacy fields
	const effectiveFilter: FileFilterOptions = options.fileFilterOptions ?? {
		...DEFAULT_FILTER_OPTIONS,
		extensionsAllowlist: options.extensionsAllowlist,
		filenameIncludePattern: options.filenameFilter,
	};
	const useAdvancedFilter = !!options.fileFilterOptions;
	let totalFound = 0;
	let foldersTraversed = 0;
	let maxFilesReached = false;

	while (folderQueue.length > 0) {
		const current = folderQueue.shift()!;

		// Cycle safety
		if (visited.has(current.itemId)) {
			logger?.debug(`[SharePoint Downloader] Skipping already-visited folder item ${current.itemId}`);
			continue;
		}
		visited.add(current.itemId);
		foldersTraversed++;

		logger?.debug(`[SharePoint Downloader] Listing children of item ${current.itemId} (depth=${current.depth})`);

		const children = await listChildren(client, driveId, current.itemId);

		for (const child of children) {
			if (child.folder) {
				// It's a subfolder
				if (options.recursive && !visited.has(child.id)) {
					const childRelPath = current.relativePath
						? `${current.relativePath}/${child.name}`
						: child.name;
					folderQueue.push({ itemId: child.id, depth: current.depth + 1, relativePath: childRelPath });
				}
				continue;
			}

			if (!child.file) continue; // skip non-file, non-folder items

			totalFound++;

			// Apply filters — use advanced engine if available, else fall back to legacy
			if (useAdvancedFilter) {
				const filterable = toFilterable(child, current.relativePath);
				if (!matchesFilter(filterable, effectiveFilter)) continue;
			} else {
				if (!matchesExtensions(child.name, options.extensionsAllowlist)) continue;
				if (!matchesFilenameFilter(child.name, options.filenameFilter)) continue;
			}

			// Enforce max files
			if (files.length >= options.maxFiles) {
				maxFilesReached = true;
				logger?.debug(
					`[SharePoint Downloader] Max files limit (${options.maxFiles}) reached. Stopping traversal.`,
				);
				// Clear the queue to stop traversal
				folderQueue.length = 0;
				break;
			}

			files.push(child);
		}
	}

	logger?.debug(
		`[SharePoint Downloader] Traversal complete: ${files.length} files collected, ${totalFound} total found, ${foldersTraversed} folders traversed`,
	);

	return { files, maxFilesReached, totalFound, foldersTraversed };
}
