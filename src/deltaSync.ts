/**
 * Delta sync engine for incremental listing of SharePoint drive changes.
 *
 * Uses Microsoft Graph delta query (GET /drives/{driveId}/root/delta) with:
 *   - Checkpointing via stateStore (nextLink / deltaLink persistence)
 *   - Bounded work per run (max pages, max items, max runtime)
 *   - Folder-scoped filtering (only emit items under a target folder path)
 *   - Memory-safe streaming (items pushed incrementally, not accumulated)
 *   - Serial paging (one request at a time for throttle safety)
 */

import { IGraphClient, GraphDeltaItem, fetchDeltaPage } from './graphClient';
import {
	DeltaSyncState,
	loadState,
	saveState,
	clearState,
	buildStateKey,
	resolveStartPoint,
} from './stateStore';
import { SharePointDownloaderError, InsufficientPermissionsError } from './errors';

// ---- Public types ----

export interface DeltaSyncOptions {
	stateKey: string;
	siteId: string;
	driveId: string;
	normalizedFolderPath: string;
	maxItemsPerRun: number;
	maxPagesPerRun: number;
	maxRuntimeSeconds: number;
	resetSyncState: boolean;
	emitDeletions: boolean;
	includeFolders: boolean;
}

export type ChangeType = 'created' | 'updated' | 'deleted' | 'unknown';

export interface DeltaSyncOutputItem {
	changeType: ChangeType;
	name: string;
	fullPath: string;
	size: number;
	createdDateTime: string;
	lastModifiedDateTime: string;
	itemId: string;
	driveId: string;
	siteId: string;
	parentFolderId: string;
	parentPath: string;
	webUrl: string;
	fileMimeType: string;
	graphDownloadPath: string;
	isFolder: boolean;
	isDeleted: boolean;
	createdByName: string;
	createdByEmail: string;
	lastModifiedByName: string;
	lastModifiedByEmail: string;
	description: string;
	listItemId: string;
	contentTypeName: string;
	sharePointColumns: Record<string, unknown>;
	[key: string]: unknown;
}

export interface DeltaSyncProgress {
	stateKey: string;
	compositeKey: string;
	nextLink?: string;
	deltaLink?: string;
	processedItems: number;
	processedPages: number;
	isComplete: boolean;
}

// ---- Folder path filtering ----

/**
 * Extract the drive-relative path from a parentReference.path value.
 * parentReference.path looks like: /drives/{driveId}/root:/folder/sub
 * We extract the part after "root:" → "/folder/sub"
 */
export function extractRelativePath(parentRefPath: string | undefined): string {
	if (!parentRefPath) return '';
	const idx = parentRefPath.indexOf('root:');
	if (idx < 0) return '';
	return parentRefPath.substring(idx + 5); // e.g. "/folder/sub"
}

/**
 * Build the full drive-relative path for a delta item.
 */
export function buildItemFullPath(item: GraphDeltaItem): string {
	const parentRel = extractRelativePath(item.parentReference?.path);
	const full = `${parentRel}/${item.name}`.replace(/^\/+/, '');
	return full;
}

/**
 * Check if an item's path is under the target folder path scope.
 * If normalizedFolderPath is empty, all items match (whole drive).
 */
export function isUnderFolderScope(item: GraphDeltaItem, normalizedFolderPath: string): boolean {
	if (!normalizedFolderPath) return true;

	const parentRel = extractRelativePath(item.parentReference?.path);
	// parentRel starts with / — strip leading slash for comparison
	const cleanParent = parentRel.replace(/^\/+/, '');
	const cleanScope = normalizedFolderPath.replace(/^\/+/, '');

	// The item is under scope if:
	//   - parent path equals the scope (direct child)
	//   - parent path starts with scope/ (nested child)
	//   - the item itself IS the folder (name matches last segment)
	if (cleanParent === cleanScope) return true;
	if (cleanParent.startsWith(cleanScope + '/')) return true;

	// Also check if the full item path matches the scope exactly (the folder item itself)
	const fullPath = buildItemFullPath(item);
	if (fullPath === cleanScope) return true;

	return false;
}

// ---- Change type detection ----

/**
 * Determine the change type for a delta item.
 * Graph delta doesn't provide an explicit "changeType" field, so we infer:
 *   - deleted?.state is present → "deleted"
 *   - We can't reliably distinguish created vs updated from delta alone,
 *     so we use "updated" as default (safe for sync consumers).
 *     On first full sync everything will appear as "updated" which is correct.
 */
export function detectChangeType(item: GraphDeltaItem, hasExistingState: boolean): ChangeType {
	if (item.deleted) return 'deleted';
	// On fresh sync (no prior state) everything is effectively "created"
	if (!hasExistingState) return 'created';
	return 'updated';
}

// ---- Convert delta item to output ----

export function deltaItemToOutput(
	item: GraphDeltaItem,
	opts: DeltaSyncOptions,
	hasExistingState: boolean,
): DeltaSyncOutputItem {
	const parentRel = extractRelativePath(item.parentReference?.path);
	const parentPath = parentRel.replace(/^\/+/, '') || '';
	const spFields = item.listItem?.fields ?? {};
	return {
		changeType: detectChangeType(item, hasExistingState),
		name: item.name,
		fullPath: buildItemFullPath(item),
		size: item.size ?? 0,
		createdDateTime: item.createdDateTime ?? '',
		lastModifiedDateTime: item.lastModifiedDateTime ?? '',
		itemId: item.id,
		driveId: opts.driveId,
		siteId: opts.siteId,
		parentFolderId: item.parentReference?.id ?? '',
		parentPath,
		webUrl: item.webUrl ?? '',
		fileMimeType: item.file?.mimeType ?? '',
		graphDownloadPath: `/drives/${opts.driveId}/items/${item.id}/content`,
		isFolder: !!item.folder,
		isDeleted: !!item.deleted,
		createdByName: item.createdBy?.user?.displayName ?? '',
		createdByEmail: item.createdBy?.user?.email ?? '',
		lastModifiedByName: item.lastModifiedBy?.user?.displayName ?? '',
		lastModifiedByEmail: item.lastModifiedBy?.user?.email ?? '',
		description: item.description ?? '',
		listItemId: item.listItem?.id ?? '',
		contentTypeName: item.listItem?.contentType?.name ?? '',
		sharePointColumns: spFields,
		...spFields,
	};
}

// ---- Expired delta link detection ----

const DELTA_EXPIRED_CODES = ['resyncRequired', 'resyncChangesRequired', 'syncStateNotFound'];

function isDeltaExpiredError(error: unknown): boolean {
	const body = (error as { body?: string }).body;
	if (!body) return false;
	try {
		const parsed = JSON.parse(body);
		const code = parsed?.error?.code ?? '';
		return DELTA_EXPIRED_CODES.includes(code);
	} catch {
		return false;
	}
}

// ---- Main delta sync runner ----

export interface DeltaSyncResult {
	items: DeltaSyncOutputItem[];
	progress: DeltaSyncProgress;
}

/**
 * Execute one bounded run of delta sync.
 *
 * This function:
 *   1. Loads checkpoint state (or starts fresh)
 *   2. Pages through delta results serially
 *   3. Filters to folder scope
 *   4. Respects max pages / max items / max runtime limits
 *   5. Saves checkpoint state before returning
 *   6. Returns items incrementally-safe (caller can stream them)
 *
 * Memory safety: items are accumulated into the result array but each page's
 * raw Graph response is discarded after processing. For truly huge runs,
 * the caller should set maxItemsPerRun to a reasonable bound (e.g. 2000–5000).
 */
export async function executeDeltaSync(
	client: IGraphClient,
	staticData: Record<string, unknown>,
	opts: DeltaSyncOptions,
	logger?: { debug: (msg: string) => void },
): Promise<DeltaSyncResult> {
	const compositeKey = buildStateKey(opts.stateKey, opts.siteId, opts.driveId, opts.normalizedFolderPath);

	// Reset state if requested
	if (opts.resetSyncState) {
		logger?.debug(`[Delta Sync] Clearing state for key "${compositeKey}"`);
		clearState(staticData, compositeKey);
	}

	// Load existing state
	const existingState = loadState(staticData, compositeKey);
	const hasExistingState = !!existingState;
	const startPoint = resolveStartPoint(existingState, opts.driveId);

	logger?.debug(
		`[Delta Sync] Starting run: resumeType=${startPoint.resumeType}, compositeKey="${compositeKey}"`,
	);

	const items: DeltaSyncOutputItem[] = [];
	let processedPages = 0;
	let processedItems = 0;
	let isComplete = false;
	let currentNextLink: string | undefined;
	let currentDeltaLink: string | undefined;
	const startTime = Date.now();

	// Build first request
	let requestOpts: { url?: string; fullUrl?: string } = {};
	if (startPoint.fullUrl) {
		requestOpts = { fullUrl: startPoint.fullUrl };
	} else if (startPoint.url) {
		requestOpts = { url: startPoint.url };
	}

	try {
		while (true) {
			// Check runtime limit
			const elapsedSec = (Date.now() - startTime) / 1000;
			if (elapsedSec >= opts.maxRuntimeSeconds) {
				logger?.debug(
					`[Delta Sync] Max runtime (${opts.maxRuntimeSeconds}s) reached after ${processedPages} pages`,
				);
				break;
			}

			// Check page limit
			if (processedPages >= opts.maxPagesPerRun) {
				logger?.debug(
					`[Delta Sync] Max pages (${opts.maxPagesPerRun}) reached`,
				);
				break;
			}

			// Fetch one page (serial — no concurrency)
			const page = await fetchDeltaPage(client, requestOpts);
			processedPages++;

			// Process items from this page
			for (const rawItem of page.value) {
				// Skip items outside folder scope
				if (!isUnderFolderScope(rawItem, opts.normalizedFolderPath)) {
					continue;
				}

				const isFolder = !!rawItem.folder;
				const isDeleted = !!rawItem.deleted;

				// Skip folders unless includeFolders is true
				if (isFolder && !opts.includeFolders) continue;

				// Skip deletions unless emitDeletions is true
				if (isDeleted && !opts.emitDeletions) continue;

				const outputItem = deltaItemToOutput(rawItem, opts, hasExistingState);
				items.push(outputItem);
				processedItems++;

				// Check item limit
				if (processedItems >= opts.maxItemsPerRun) {
					logger?.debug(
						`[Delta Sync] Max items (${opts.maxItemsPerRun}) reached`,
					);
					// Store nextLink if available so we can resume from here
					currentNextLink = page['@odata.nextLink'];
					currentDeltaLink = page['@odata.deltaLink'];
					// Force exit the outer loop
					break;
				}
			}

			// If we hit the item limit mid-page, break out
			if (processedItems >= opts.maxItemsPerRun) {
				break;
			}

			// Check for next/delta links
			if (page['@odata.nextLink']) {
				currentNextLink = page['@odata.nextLink'];
				currentDeltaLink = undefined;
				requestOpts = { fullUrl: currentNextLink };
			} else if (page['@odata.deltaLink']) {
				// We've reached the end of changes
				currentDeltaLink = page['@odata.deltaLink'];
				currentNextLink = undefined;
				isComplete = true;
				logger?.debug('[Delta Sync] Reached deltaLink — sync cycle complete');
				break;
			} else {
				// No more links — unexpected but treat as complete
				isComplete = true;
				break;
			}
		}
	} catch (error: unknown) {
		// Handle expired delta link
		if (isDeltaExpiredError(error)) {
			throw new SharePointDownloaderError(
				'The delta sync token has expired or become invalid. ' +
				'This can happen if too much time has passed since the last sync run. ' +
				'Enable "Reset sync state" and run again to start a fresh sync.',
				410,
				{ compositeKey },
			);
		}

		// Handle permission errors
		const statusCode = (error as { statusCode?: number }).statusCode;
		if (statusCode === 403) {
			throw new InsufficientPermissionsError(
				'Delta query requires Sites.Read.All and Files.Read.All permissions. ' +
				'Ensure admin consent has been granted for your Azure AD app registration.',
			);
		}

		throw error;
	}

	// Save checkpoint
	const newState: DeltaSyncState = {
		deltaLink: currentDeltaLink ?? existingState?.deltaLink,
		nextLink: isComplete ? undefined : currentNextLink,
		updatedAtISO: new Date().toISOString(),
		lastRunStats: {
			processedItems,
			processedPages,
			isComplete,
		},
	};
	saveState(staticData, compositeKey, newState);

	logger?.debug(
		`[Delta Sync] Run complete: ${processedItems} items, ${processedPages} pages, isComplete=${isComplete}`,
	);

	const progress: DeltaSyncProgress = {
		stateKey: opts.stateKey,
		compositeKey,
		nextLink: newState.nextLink,
		deltaLink: newState.deltaLink,
		processedItems,
		processedPages,
		isComplete,
	};

	return { items, progress };
}
