import {
	executeDeltaSync,
	DeltaSyncOptions,
	isUnderFolderScope,
	buildItemFullPath,
	extractRelativePath,
	detectChangeType,
} from '../src/deltaSync';
import { IGraphClient, GraphDeltaItem, GraphDeltaResponse } from '../src/graphClient';
import { saveState, loadState, DeltaSyncState } from '../src/stateStore';

// ---- Mock Graph Client ----

function createMockClient(pages: GraphDeltaResponse[]): IGraphClient {
	let callIndex = 0;
	return {
		async request<T>(_opts: unknown): Promise<T> {
			if (callIndex >= pages.length) {
				throw new Error('Mock client: no more pages configured');
			}
			return pages[callIndex++] as unknown as T;
		},
		async requestBinary(): Promise<Buffer> {
			return Buffer.from('');
		},
	};
}

function makeDeltaItem(overrides: Partial<GraphDeltaItem>): GraphDeltaItem {
	return {
		id: 'item-1',
		name: 'file.txt',
		size: 1024,
		lastModifiedDateTime: '2026-01-15T10:00:00Z',
		webUrl: 'https://contoso.sharepoint.com/file.txt',
		file: { mimeType: 'text/plain' },
		parentReference: {
			driveId: 'drive-1',
			path: '/drives/drive-1/root:/Documents',
		},
		...overrides,
	};
}

function baseOpts(overrides?: Partial<DeltaSyncOptions>): DeltaSyncOptions {
	return {
		stateKey: 'default',
		siteId: 'site-1',
		driveId: 'drive-1',
		normalizedFolderPath: '',
		maxItemsPerRun: 2000,
		maxPagesPerRun: 20,
		maxRuntimeSeconds: 120,
		resetSyncState: false,
		emitDeletions: true,
		includeFolders: false,
		...overrides,
	};
}

// ---- Pure function tests ----

describe('extractRelativePath', () => {
	it('extracts path after root:', () => {
		expect(extractRelativePath('/drives/d1/root:/folder/sub')).toBe('/folder/sub');
	});

	it('returns empty for undefined', () => {
		expect(extractRelativePath(undefined)).toBe('');
	});

	it('returns empty when no root: found', () => {
		expect(extractRelativePath('/some/other/path')).toBe('');
	});
});

describe('buildItemFullPath', () => {
	it('builds full path from parentReference and name', () => {
		const item = makeDeltaItem({
			name: 'report.pdf',
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/Projects/2026' },
		});
		expect(buildItemFullPath(item)).toBe('Projects/2026/report.pdf');
	});

	it('handles root-level files', () => {
		const item = makeDeltaItem({
			name: 'readme.md',
			parentReference: { driveId: 'd1', path: '/drives/d1/root:' },
		});
		expect(buildItemFullPath(item)).toBe('readme.md');
	});
});

describe('isUnderFolderScope', () => {
	it('matches everything when normalizedFolderPath is empty', () => {
		const item = makeDeltaItem({
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/any/path' },
		});
		expect(isUnderFolderScope(item, '')).toBe(true);
	});

	it('matches direct children of scoped folder', () => {
		const item = makeDeltaItem({
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/Reports' },
		});
		expect(isUnderFolderScope(item, 'Reports')).toBe(true);
	});

	it('matches nested children of scoped folder', () => {
		const item = makeDeltaItem({
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/Reports/Q1/January' },
		});
		expect(isUnderFolderScope(item, 'Reports')).toBe(true);
	});

	it('rejects items outside scoped folder', () => {
		const item = makeDeltaItem({
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/OtherFolder' },
		});
		expect(isUnderFolderScope(item, 'Reports')).toBe(false);
	});

	it('rejects partial prefix matches (e.g. "Report" should not match "Reports")', () => {
		const item = makeDeltaItem({
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/ReportsArchive' },
		});
		expect(isUnderFolderScope(item, 'Reports')).toBe(false);
	});

	it('handles leading slashes in folderPath', () => {
		const item = makeDeltaItem({
			parentReference: { driveId: 'd1', path: '/drives/d1/root:/Docs/Sub' },
		});
		expect(isUnderFolderScope(item, '/Docs')).toBe(true);
	});
});

describe('detectChangeType', () => {
	it('returns "deleted" for tombstone items', () => {
		const item = makeDeltaItem({ deleted: { state: 'deleted' } });
		expect(detectChangeType(item, true)).toBe('deleted');
	});

	it('returns "created" when no prior state exists', () => {
		const item = makeDeltaItem({});
		expect(detectChangeType(item, false)).toBe('created');
	});

	it('returns "updated" when prior state exists', () => {
		const item = makeDeltaItem({});
		expect(detectChangeType(item, true)).toBe('updated');
	});
});

// ---- Integration tests with mock client ----

describe('executeDeltaSync', () => {
	it('performs a fresh sync and stores deltaLink', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [
					makeDeltaItem({ id: 'f1', name: 'a.txt' }),
					makeDeltaItem({ id: 'f2', name: 'b.txt' }),
				],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=abc',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		const result = await executeDeltaSync(client, staticData, baseOpts());

		expect(result.items).toHaveLength(2);
		expect(result.items[0].name).toBe('a.txt');
		expect(result.items[0].changeType).toBe('created'); // fresh sync
		expect(result.progress.isComplete).toBe(true);
		expect(result.progress.processedPages).toBe(1);

		// Verify state was saved
		const savedState = loadState(staticData, result.progress.compositeKey);
		expect(savedState?.deltaLink).toBe('https://graph.microsoft.com/delta?token=abc');
		expect(savedState?.nextLink).toBeUndefined();
	});

	it('resumes from nextLink when partially completed', async () => {
		const staticData: Record<string, unknown> = {};
		const compositeKey = 'default::site-1::drive-1::__root__';

		// Simulate a previous partial run that saved a nextLink
		const priorState: DeltaSyncState = {
			nextLink: 'https://graph.microsoft.com/delta?next=page2',
			deltaLink: 'https://graph.microsoft.com/delta?token=old',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 50, processedPages: 3, isComplete: false },
		};
		saveState(staticData, compositeKey, priorState);

		const pages: GraphDeltaResponse[] = [
			{
				value: [makeDeltaItem({ id: 'f3', name: 'resumed.txt' })],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=new',
			},
		];
		const client = createMockClient(pages);

		const result = await executeDeltaSync(client, staticData, baseOpts());

		expect(result.items).toHaveLength(1);
		expect(result.items[0].name).toBe('resumed.txt');
		expect(result.items[0].changeType).toBe('updated'); // has prior state
		expect(result.progress.isComplete).toBe(true);

		// Verify nextLink was cleared and new deltaLink was saved
		const saved = loadState(staticData, compositeKey);
		expect(saved?.deltaLink).toBe('https://graph.microsoft.com/delta?token=new');
		expect(saved?.nextLink).toBeUndefined();
	});

	it('resumes from deltaLink when no nextLink exists', async () => {
		const staticData: Record<string, unknown> = {};
		const compositeKey = 'default::site-1::drive-1::__root__';

		const priorState: DeltaSyncState = {
			deltaLink: 'https://graph.microsoft.com/delta?token=complete',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 200, processedPages: 10, isComplete: true },
		};
		saveState(staticData, compositeKey, priorState);

		const pages: GraphDeltaResponse[] = [
			{
				value: [makeDeltaItem({ id: 'f4', name: 'incremental.txt' })],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=newer',
			},
		];
		const client = createMockClient(pages);

		const result = await executeDeltaSync(client, staticData, baseOpts());

		expect(result.items).toHaveLength(1);
		expect(result.progress.isComplete).toBe(true);
	});

	it('stops at maxPagesPerRun and stores nextLink', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [makeDeltaItem({ id: 'f1', name: 'page1.txt' })],
				'@odata.nextLink': 'https://graph.microsoft.com/delta?next=page2',
			},
			{
				value: [makeDeltaItem({ id: 'f2', name: 'page2.txt' })],
				'@odata.nextLink': 'https://graph.microsoft.com/delta?next=page3',
			},
			{
				value: [makeDeltaItem({ id: 'f3', name: 'page3.txt' })],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=done',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		// Limit to 2 pages
		const result = await executeDeltaSync(client, staticData, baseOpts({ maxPagesPerRun: 2 }));

		expect(result.progress.processedPages).toBe(2);
		expect(result.progress.isComplete).toBe(false);

		// nextLink from last fetched page should be saved
		const saved = loadState(staticData, result.progress.compositeKey);
		expect(saved?.nextLink).toBe('https://graph.microsoft.com/delta?next=page3');
	});

	it('stops at maxItemsPerRun', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [
					makeDeltaItem({ id: 'f1', name: '1.txt' }),
					makeDeltaItem({ id: 'f2', name: '2.txt' }),
					makeDeltaItem({ id: 'f3', name: '3.txt' }),
					makeDeltaItem({ id: 'f4', name: '4.txt' }),
					makeDeltaItem({ id: 'f5', name: '5.txt' }),
				],
				'@odata.nextLink': 'https://graph.microsoft.com/delta?next=more',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		const result = await executeDeltaSync(client, staticData, baseOpts({ maxItemsPerRun: 3 }));

		expect(result.items).toHaveLength(3);
		expect(result.progress.processedItems).toBe(3);
		expect(result.progress.isComplete).toBe(false);
	});

	it('filters out items outside folder scope', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [
					makeDeltaItem({
						id: 'in-scope',
						name: 'in.txt',
						parentReference: { driveId: 'd1', path: '/drives/d1/root:/Reports' },
					}),
					makeDeltaItem({
						id: 'out-scope',
						name: 'out.txt',
						parentReference: { driveId: 'd1', path: '/drives/d1/root:/OtherFolder' },
					}),
					makeDeltaItem({
						id: 'nested-scope',
						name: 'nested.txt',
						parentReference: { driveId: 'd1', path: '/drives/d1/root:/Reports/Sub' },
					}),
				],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=x',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		const result = await executeDeltaSync(
			client,
			staticData,
			baseOpts({ normalizedFolderPath: 'Reports' }),
		);

		expect(result.items).toHaveLength(2);
		expect(result.items.map(i => i.name).sort()).toEqual(['in.txt', 'nested.txt']);
	});

	it('skips folders unless includeFolders is true', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [
					makeDeltaItem({ id: 'file1', name: 'doc.pdf' }),
					makeDeltaItem({
						id: 'folder1',
						name: 'SubFolder',
						file: undefined,
						folder: { childCount: 5 },
					}),
				],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=y',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		// Without includeFolders
		const result1 = await executeDeltaSync(client, staticData, baseOpts({ includeFolders: false, resetSyncState: true }));
		expect(result1.items).toHaveLength(1);
		expect(result1.items[0].name).toBe('doc.pdf');

		// With includeFolders
		const client2 = createMockClient(pages);
		const result2 = await executeDeltaSync(client2, staticData, baseOpts({ includeFolders: true, resetSyncState: true }));
		expect(result2.items).toHaveLength(2);
	});

	it('includes deletions when emitDeletions is true', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [
					makeDeltaItem({ id: 'f1', name: 'alive.txt' }),
					makeDeltaItem({ id: 'f2', name: 'dead.txt', deleted: { state: 'deleted' } }),
				],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=z',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		const result = await executeDeltaSync(client, staticData, baseOpts({ emitDeletions: true }));
		expect(result.items).toHaveLength(2);
		expect(result.items[1].isDeleted).toBe(true);
		expect(result.items[1].changeType).toBe('deleted');
	});

	it('skips deletions when emitDeletions is false', async () => {
		const pages: GraphDeltaResponse[] = [
			{
				value: [
					makeDeltaItem({ id: 'f1', name: 'alive.txt' }),
					makeDeltaItem({ id: 'f2', name: 'dead.txt', deleted: { state: 'deleted' } }),
				],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=z',
			},
		];
		const client = createMockClient(pages);
		const staticData: Record<string, unknown> = {};

		const result = await executeDeltaSync(client, staticData, baseOpts({ emitDeletions: false }));
		expect(result.items).toHaveLength(1);
		expect(result.items[0].name).toBe('alive.txt');
	});

	it('resets state when resetSyncState is true', async () => {
		const staticData: Record<string, unknown> = {};
		const compositeKey = 'default::site-1::drive-1::__root__';

		// Save existing state
		saveState(staticData, compositeKey, {
			deltaLink: 'https://graph.microsoft.com/delta?token=old',
			updatedAtISO: '2026-01-01T00:00:00Z',
			lastRunStats: { processedItems: 100, processedPages: 5, isComplete: true },
		});

		const pages: GraphDeltaResponse[] = [
			{
				value: [makeDeltaItem({ id: 'f1', name: 'fresh.txt' })],
				'@odata.deltaLink': 'https://graph.microsoft.com/delta?token=fresh',
			},
		];
		const client = createMockClient(pages);

		const result = await executeDeltaSync(
			client,
			staticData,
			baseOpts({ resetSyncState: true }),
		);

		// Should have done a fresh sync (changeType=created since state was cleared)
		expect(result.items[0].changeType).toBe('created');
		expect(result.progress.isComplete).toBe(true);

		const saved = loadState(staticData, compositeKey);
		expect(saved?.deltaLink).toBe('https://graph.microsoft.com/delta?token=fresh');
	});
});
