/**
 * Checkpoint persistence for delta sync using n8n workflow static data.
 *
 * State is keyed by: `${stateKey}::${siteId}::${driveId}::${normalizedFolderPath}`
 * This allows multiple independent syncs per workflow (different libraries, folders, or logical streams).
 *
 * Stored fields per key:
 *   - deltaLink: the Graph deltaLink token for next incremental fetch
 *   - nextLink: the Graph nextLink for resuming a partially-completed page sequence
 *   - updatedAtISO: ISO timestamp of last state write
 *   - lastRunStats: { processedItems, processedPages, isComplete }
 */

export interface DeltaSyncState {
	deltaLink?: string;
	nextLink?: string;
	updatedAtISO: string;
	lastRunStats: {
		processedItems: number;
		processedPages: number;
		isComplete: boolean;
	};
}

export interface StateStoreBackend {
	getState(): Record<string, unknown>;
}

/**
 * Build the composite state key used to scope checkpoint data.
 */
export function buildStateKey(
	stateKey: string,
	siteId: string,
	driveId: string,
	normalizedFolderPath: string,
): string {
	const folder = normalizedFolderPath || '__root__';
	return `${stateKey}::${siteId}::${driveId}::${folder}`;
}

const STATE_PREFIX = 'deltaSyncState::';

/**
 * Retrieve persisted delta sync state for a given composite key.
 * Returns undefined if no state exists.
 */
export function loadState(
	staticData: Record<string, unknown>,
	compositeKey: string,
): DeltaSyncState | undefined {
	const raw = staticData[STATE_PREFIX + compositeKey];
	if (!raw || typeof raw !== 'object') return undefined;
	return raw as DeltaSyncState;
}

/**
 * Persist delta sync state for a given composite key.
 */
export function saveState(
	staticData: Record<string, unknown>,
	compositeKey: string,
	state: DeltaSyncState,
): void {
	staticData[STATE_PREFIX + compositeKey] = { ...state };
}

/**
 * Clear persisted delta sync state for a given composite key.
 */
export function clearState(
	staticData: Record<string, unknown>,
	compositeKey: string,
): void {
	delete staticData[STATE_PREFIX + compositeKey];
}

/**
 * Determine the starting URL for a delta sync run.
 *
 * Priority:
 *   1. If nextLink exists (partially completed previous run) → use nextLink as fullUrl
 *   2. If deltaLink exists (previous run completed) → use deltaLink as fullUrl
 *   3. Otherwise → start fresh from /drives/{driveId}/root/delta
 *
 * Returns { url?, fullUrl?, resumeType } where resumeType helps logging.
 */
export function resolveStartPoint(
	state: DeltaSyncState | undefined,
	driveId: string,
): { url?: string; fullUrl?: string; resumeType: 'nextLink' | 'deltaLink' | 'fresh' } {
	if (state?.nextLink) {
		return { fullUrl: state.nextLink, resumeType: 'nextLink' };
	}
	if (state?.deltaLink) {
		return { fullUrl: state.deltaLink, resumeType: 'deltaLink' };
	}
	return { url: `/drives/${driveId}/root/delta`, resumeType: 'fresh' };
}
