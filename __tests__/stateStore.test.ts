import {
	buildStateKey,
	loadState,
	saveState,
	clearState,
	resolveStartPoint,
	DeltaSyncState,
} from '../src/stateStore';

describe('buildStateKey', () => {
	it('builds composite key from all parts', () => {
		const key = buildStateKey('myKey', 'site123', 'drive456', 'folder/sub');
		expect(key).toBe('myKey::site123::drive456::folder/sub');
	});

	it('uses __root__ when folderPath is empty', () => {
		const key = buildStateKey('default', 'site1', 'drive1', '');
		expect(key).toBe('default::site1::drive1::__root__');
	});

	it('different stateKeys produce different composite keys', () => {
		const key1 = buildStateKey('sync-a', 'site1', 'drive1', 'folder');
		const key2 = buildStateKey('sync-b', 'site1', 'drive1', 'folder');
		expect(key1).not.toBe(key2);
	});

	it('same stateKey but different folders produce different composite keys', () => {
		const key1 = buildStateKey('default', 'site1', 'drive1', 'folderA');
		const key2 = buildStateKey('default', 'site1', 'drive1', 'folderB');
		expect(key1).not.toBe(key2);
	});
});

describe('loadState / saveState / clearState', () => {
	it('returns undefined when no state exists', () => {
		const staticData: Record<string, unknown> = {};
		expect(loadState(staticData, 'nonexistent')).toBeUndefined();
	});

	it('saves and loads state correctly', () => {
		const staticData: Record<string, unknown> = {};
		const state: DeltaSyncState = {
			deltaLink: 'https://graph.microsoft.com/delta?token=abc',
			nextLink: undefined,
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 100, processedPages: 5, isComplete: true },
		};
		saveState(staticData, 'mykey', state);
		const loaded = loadState(staticData, 'mykey');
		expect(loaded).toEqual(state);
	});

	it('clearState removes the state', () => {
		const staticData: Record<string, unknown> = {};
		const state: DeltaSyncState = {
			deltaLink: 'https://example.com/delta',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 10, processedPages: 1, isComplete: true },
		};
		saveState(staticData, 'mykey', state);
		expect(loadState(staticData, 'mykey')).toBeDefined();
		clearState(staticData, 'mykey');
		expect(loadState(staticData, 'mykey')).toBeUndefined();
	});

	it('saveState creates an independent copy (no mutation)', () => {
		const staticData: Record<string, unknown> = {};
		const state: DeltaSyncState = {
			deltaLink: 'original',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 1, processedPages: 1, isComplete: true },
		};
		saveState(staticData, 'key', state);
		state.deltaLink = 'mutated';
		const loaded = loadState(staticData, 'key');
		expect(loaded?.deltaLink).toBe('original');
	});
});

describe('resolveStartPoint', () => {
	it('returns fresh start when no state exists', () => {
		const result = resolveStartPoint(undefined, 'drive123');
		expect(result.resumeType).toBe('fresh');
		expect(result.url).toBe('/drives/drive123/root/delta');
		expect(result.fullUrl).toBeUndefined();
	});

	it('uses nextLink when present (resume partial run)', () => {
		const state: DeltaSyncState = {
			deltaLink: 'https://graph.microsoft.com/delta?token=old',
			nextLink: 'https://graph.microsoft.com/delta?next=page2',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 50, processedPages: 3, isComplete: false },
		};
		const result = resolveStartPoint(state, 'drive123');
		expect(result.resumeType).toBe('nextLink');
		expect(result.fullUrl).toBe('https://graph.microsoft.com/delta?next=page2');
		expect(result.url).toBeUndefined();
	});

	it('uses deltaLink when nextLink is absent (start incremental)', () => {
		const state: DeltaSyncState = {
			deltaLink: 'https://graph.microsoft.com/delta?token=complete',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 200, processedPages: 10, isComplete: true },
		};
		const result = resolveStartPoint(state, 'drive123');
		expect(result.resumeType).toBe('deltaLink');
		expect(result.fullUrl).toBe('https://graph.microsoft.com/delta?token=complete');
		expect(result.url).toBeUndefined();
	});

	it('returns fresh start when state has neither link', () => {
		const state: DeltaSyncState = {
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 0, processedPages: 0, isComplete: true },
		};
		const result = resolveStartPoint(state, 'driveXYZ');
		expect(result.resumeType).toBe('fresh');
		expect(result.url).toBe('/drives/driveXYZ/root/delta');
	});
});
