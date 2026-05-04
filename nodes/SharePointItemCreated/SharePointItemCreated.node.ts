import {
	IPollFunctions,
	INodeExecutionData,
	INodeType,
	INodeTypeDescription,
	NodeOperationError,
} from 'n8n-workflow';

import { parseSharePointUrl } from '../../src/urlResolver';
import {
	N8nGraphClient,
	resolveSite,
	listDrives,
	fetchDeltaPage,
	GraphDrive,
	GraphDeltaItem,
	SharePointCredentialType,
} from '../../src/graphClient';
import {
	FileFilterOptions,
	FilterableItem,
	DEFAULT_FILTER_OPTIONS,
	matchesFilter,
} from '../../src/fileFilter';

// ---- State ----

interface TriggerState {
	/** Delta link for resuming incremental changes */
	deltaLink?: string;
	/** Next link when paging through the initial scan */
	nextLink?: string;
	/** Whether the initial scan is complete (deltaLink obtained) */
	initComplete: boolean;
	/** ISO timestamp of when the trigger was activated */
	activatedAtISO: string;
	/** If true, a reset was already performed (prevents reset loop) */
	resetDone?: boolean;
}

const STATE_KEY = 'sharePointItemCreatedTrigger_v4';
const MAX_PAGES_PER_POLL = 20;

function loadTriggerState(staticData: Record<string, unknown>): TriggerState | null {
	const raw = staticData[STATE_KEY];
	if (!raw || typeof raw !== 'object') return null;
	return raw as TriggerState;
}

function saveTriggerState(staticData: Record<string, unknown>, state: TriggerState): void {
	staticData[STATE_KEY] = state;
}

// ---- Path helpers ----

function extractRelativePath(parentRefPath: string | undefined): string {
	if (!parentRefPath) return '';
	const idx = parentRefPath.indexOf('root:');
	if (idx < 0) return '';
	return parentRefPath.substring(idx + 5);
}

function isUnderFolderScope(item: GraphDeltaItem, normalizedFolderPath: string): boolean {
	if (!normalizedFolderPath) return true;
	const parentRel = extractRelativePath(item.parentReference?.path);
	const cleanParent = parentRel.replace(/^\/+/, '');
	const cleanScope = normalizedFolderPath.replace(/^\/+/, '');
	if (cleanParent === cleanScope) return true;
	if (cleanParent.startsWith(cleanScope + '/')) return true;
	const fullPath = `${parentRel}/${item.name}`.replace(/^\/+/, '');
	if (fullPath === cleanScope) return true;
	return false;
}

/**
 * Build a FilterableItem from a delta item so the shared filter engine can evaluate it.
 */
function deltaItemToFilterable(item: GraphDeltaItem): FilterableItem {
	const parentRel = extractRelativePath(item.parentReference?.path).replace(/^\/+/, '');
	const fullPath = parentRel ? `${parentRel}/${item.name}` : (item.name ?? '');
	return {
		name: item.name ?? '',
		size: (item.size as number) ?? 0,
		createdDateTime: item.createdDateTime,
		lastModifiedDateTime: item.lastModifiedDateTime,
		mimeType: item.file?.mimeType,
		relativePath: fullPath,
	};
}

/**
 * Read the Filters collection from the node parameters and build a FileFilterOptions.
 */
function readFilterOptions(pollFns: IPollFunctions): { opts: FileFilterOptions; activeCount: number } {
	const filtersRaw = pollFns.getNodeParameter('filters', {}) as Record<string, unknown>;
	const hasAdvanced = Object.keys(filtersRaw).length > 0;
	const opts: FileFilterOptions = hasAdvanced
		? {
			extensionsAllowlist: (filtersRaw.extensionsAllowlist as string) ?? '',
			extensionsBlocklist: (filtersRaw.extensionsBlocklist as string) ?? '',
			filenameIncludePattern: (filtersRaw.filenameIncludePattern as string) ?? '',
			filenameExcludePattern: (filtersRaw.filenameExcludePattern as string) ?? '',
			minSizeBytes: (filtersRaw.minSizeBytes as number) ?? 0,
			maxSizeBytes: (filtersRaw.maxSizeBytes as number) ?? 0,
			createdAfter: (filtersRaw.createdAfter as string) ?? '',
			createdBefore: (filtersRaw.createdBefore as string) ?? '',
			modifiedAfter: (filtersRaw.modifiedAfter as string) ?? '',
			modifiedBefore: (filtersRaw.modifiedBefore as string) ?? '',
			mimeTypes: (filtersRaw.mimeTypes as string) ?? '',
			excludePaths: (filtersRaw.excludePaths as string) ?? '',
		}
		: { ...DEFAULT_FILTER_OPTIONS };

	// Legacy support: single "extensionsAllowlist" field at top level (pre-filter-collection configs)
	if (!hasAdvanced) {
		const legacy = (pollFns.getNodeParameter('extensionsAllowlist', '') as string).trim();
		if (legacy) opts.extensionsAllowlist = legacy;
	}

	const activeCount = Object.entries(opts).filter(
		([, v]) => (typeof v === 'string' && v.trim() !== '') || (typeof v === 'number' && v > 0),
	).length;
	return { opts, activeCount };
}

// ---- Build output items ----

function buildDeletedOutputItem(
	item: GraphDeltaItem,
	driveId: string,
	siteId: string,
	driveName: string,
): INodeExecutionData {
	return {
		json: {
			itemId: item.id,
			driveId,
			siteId,
			driveName,
			name: item.name ?? '',
			deleted: true,
			deletedState: item.deleted?.state ?? 'deleted',
			eventType: 'deleted',
		},
	};
}

function buildOutputItem(
	item: GraphDeltaItem,
	driveId: string,
	siteId: string,
	driveName: string,
): INodeExecutionData {
	const parentRefPath = item.parentReference?.path ?? '';
	const rootIdx = parentRefPath.indexOf('root:');
	const relative = rootIdx >= 0 ? parentRefPath.substring(rootIdx + 5) : '';
	const fullPath = `${relative}/${item.name}`.replace(/^\/+/, '');
	const parentPath = relative.replace(/^\/+/, '') || '';

	return {
		json: {
			itemId: item.id,
			driveId,
			siteId,
			driveName,
			name: item.name,
			fullPath,
			size: item.size ?? 0,
			mimeType: item.file?.mimeType ?? '',
			isFolder: !!item.folder,
			createdDateTime: item.createdDateTime ?? '',
			lastModifiedDateTime: item.lastModifiedDateTime ?? '',
			createdByName: item.createdBy?.user?.displayName ?? '',
			createdByEmail: item.createdBy?.user?.email ?? '',
			createdById: item.createdBy?.user?.id ?? '',
			lastModifiedByName: item.lastModifiedBy?.user?.displayName ?? '',
			lastModifiedByEmail: item.lastModifiedBy?.user?.email ?? '',
			parentFolderId: item.parentReference?.id ?? '',
			parentPath,
			webUrl: item.webUrl ?? '',
			graphDownloadPath: `/drives/${driveId}/items/${item.id}/content`,
			graphItemPath: `/drives/${driveId}/items/${item.id}`,
			deleted: false,
			eventType: 'created',
		},
	};
}

// ---- Trigger node class ----

export class SharePointItemCreated implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'SharePoint Item Created',
		name: 'sharePointItemCreated',
		icon: 'file:sharepoint.svg',
		group: ['trigger'],
		version: 1,
		subtitle: 'on new file in library',
		description: 'Triggers when a new file or document is created in a SharePoint document library',
		defaults: {
			name: 'SharePoint Item Created',
		},
		inputs: [],
		outputs: ['main'],
		polling: true,
		credentials: [
			{
				name: 'microsoftSharePointDownloaderOAuth2',
				required: true,
				displayOptions: {
					show: {
						authentication: ['oauth2'],
					},
				},
			},
			{
				name: 'microsoftSharePointDownloaderClientCredentials',
				required: true,
				displayOptions: {
					show: {
						authentication: ['clientCredentials'],
					},
				},
			},
		],
		properties: [
			{
				displayName: 'Authentication',
				name: 'authentication',
				type: 'options',
				options: [
					{
						name: 'OAuth2 (User Login)',
						value: 'oauth2',
					},
					{
						name: 'Client Credentials (App-Only)',
						value: 'clientCredentials',
					},
				],
				default: 'clientCredentials',
			},
			{
				displayName: 'Library URL',
				name: 'libraryUrl',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents',
				description: 'Full URL to the SharePoint document library to monitor',
			},
			{
				displayName: 'Folder Path',
				name: 'folderPath',
				type: 'string',
				default: '',
				placeholder: 'e.g. Reports/2024/Q4',
				description: 'Optional: monitor only a specific folder (relative path inside the library). Leave empty to monitor the entire library.',
			},
			// ---- Full filter collection (pre-filter before trigger emits) ----
			{
				displayName: 'Filters',
				name: 'filters',
				type: 'collection',
				placeholder: 'Add Filter',
				default: {},
				description: 'Filter which new items trigger this node. All filters are combined with AND logic — an item must pass every active filter. Filtering runs BEFORE the trigger emits, so downstream nodes only process matching items.',
				options: [
					{
						displayName: 'Extensions Allowlist',
						name: 'extensionsAllowlist',
						type: 'string',
						default: '',
						placeholder: 'msg,pdf,docx',
						description: 'Only trigger on files with these extensions (comma-separated). Leave empty for all.',
					},
					{
						displayName: 'Extensions Blocklist',
						name: 'extensionsBlocklist',
						type: 'string',
						default: '',
						placeholder: 'tmp,bak,log',
						description: 'Exclude files with these extensions (comma-separated).',
					},
					{
						displayName: 'Filename Pattern (Include)',
						name: 'filenameIncludePattern',
						type: 'string',
						default: '',
						placeholder: 'Policy_*,Claim_*',
						description: 'Comma-separated glob patterns. File name must match at least one. Supports * and ?.',
					},
					{
						displayName: 'Filename Pattern (Exclude)',
						name: 'filenameExcludePattern',
						type: 'string',
						default: '',
						placeholder: '~$*,._*',
						description: 'Comma-separated glob patterns. Files matching any pattern are excluded.',
					},
					{
						displayName: 'Min File Size (Bytes)',
						name: 'minSizeBytes',
						type: 'number',
						default: 0,
						typeOptions: { minValue: 0 },
						description: 'Exclude files smaller than this (in bytes). 0 = no minimum.',
					},
					{
						displayName: 'Max File Size (Bytes)',
						name: 'maxSizeBytes',
						type: 'number',
						default: 0,
						typeOptions: { minValue: 0 },
						description: 'Exclude files larger than this (in bytes). 0 = no maximum.',
					},
					{
						displayName: 'Created After',
						name: 'createdAfter',
						type: 'dateTime',
						default: '',
						description: 'Only include files created on or after this date/time.',
					},
					{
						displayName: 'Created Before',
						name: 'createdBefore',
						type: 'dateTime',
						default: '',
						description: 'Only include files created on or before this date/time.',
					},
					{
						displayName: 'Modified After',
						name: 'modifiedAfter',
						type: 'dateTime',
						default: '',
						description: 'Only include files modified on or after this date/time.',
					},
					{
						displayName: 'Modified Before',
						name: 'modifiedBefore',
						type: 'dateTime',
						default: '',
						description: 'Only include files modified on or before this date/time.',
					},
					{
						displayName: 'MIME Types',
						name: 'mimeTypes',
						type: 'string',
						default: '',
						placeholder: 'image/,application/pdf',
						description: 'Comma-separated MIME type prefixes. E.g. "image/" for all images.',
					},
					{
						displayName: 'Exclude Folder Paths',
						name: 'excludePaths',
						type: 'string',
						default: '',
						placeholder: '_archive,temp*,.hidden',
						description: 'Comma-separated glob patterns. Files inside matching folders are excluded.',
					},
				],
			},
			// ---- Legacy field kept hidden for backward compat ----
			{
				displayName: 'Extensions Filter (Legacy)',
				name: 'extensionsAllowlist',
				type: 'string',
				default: '',
				description: 'Deprecated — use the Filters collection instead.',
			},
			{
				displayName: 'Include Folders',
				name: 'includeFolders',
				type: 'boolean',
				default: false,
				description: 'Whether to also trigger when new folders are created (not just files)',
			},
			{
				displayName: 'Max Items Per Poll',
				name: 'maxItemsPerPoll',
				type: 'number',
				default: 100,
				typeOptions: { minValue: 1, maxValue: 5000 },
				description: 'Maximum number of new items to emit per poll cycle',
			},
			{
				displayName: 'Reset State',
				name: 'resetState',
				type: 'boolean',
				default: false,
				description: 'Whether to clear the stored checkpoint and re-initialize. After enabling, run once, then disable.',
			},
		],
	};

	async poll(this: IPollFunctions): Promise<INodeExecutionData[][] | null> {
		const libraryUrl = this.getNodeParameter('libraryUrl', '') as string;
		const folderPathParam = (this.getNodeParameter('folderPath', '') as string).trim();
		const includeFolders = this.getNodeParameter('includeFolders', false) as boolean;
		const maxItemsPerPoll = this.getNodeParameter('maxItemsPerPoll', 100) as number;
		const emitDeletedItems = this.getNodeParameter('emitDeletedItems', false) as boolean;
		const resetState = this.getNodeParameter('resetState', false) as boolean;

		const { opts: fileFilter, activeCount: activeFilterCount } = readFilterOptions(this);
		if (activeFilterCount > 0) {
			this.logger.info(`[SP Trigger] ${activeFilterCount} filter(s) active — only matching items will be emitted`);
		}

		const mode = this.getMode();
		const isManualTest = mode === 'manual';

		this.logger.info(`[SP Trigger] Poll — mode=${mode}`);

		if (!libraryUrl) {
			throw new NodeOperationError(this.getNode(), 'Library URL is required.');
		}

		const parsed = parseSharePointUrl(libraryUrl);
		const effectiveFolderPath = folderPathParam || parsed.folderPath;
		const authType = this.getNodeParameter('authentication', 'clientCredentials') as string;
		const credType: SharePointCredentialType = authType === 'clientCredentials'
			? 'microsoftSharePointDownloaderClientCredentials'
			: 'microsoftSharePointDownloaderOAuth2';
		const client = new N8nGraphClient(this as any, 0, credType);

		// Resolve site
		let site;
		try {
			site = await resolveSite(client, parsed.hostname, parsed.sitePath);
		} catch (err: unknown) {
			if ((err as { statusCode?: number }).statusCode === 404) {
				throw new NodeOperationError(this.getNode(), `SharePoint site not found: ${parsed.sitePath}`);
			}
			throw err;
		}

		// Resolve drive
		const drives = await listDrives(client, site.id);
		let drive: GraphDrive | undefined;
		if (parsed.libraryName) {
			const lowerLib = parsed.libraryName.toLowerCase();
			const matches = drives.filter(d => d.name.toLowerCase() === lowerLib);
			if (matches.length === 1) drive = matches[0];
			else if (matches.length > 1) {
				throw new NodeOperationError(this.getNode(), `Multiple drives match "${parsed.libraryName}".`);
			}
		}
		if (!drive) drive = drives.find(d => d.name === 'Documents') ?? drives[0];
		if (!drive) {
			throw new NodeOperationError(this.getNode(), `No document libraries found on site "${site.displayName}".`);
		}

		this.logger.info(`[SP Trigger] Drive: "${drive.name}" (${drive.id})`);

		// ---- State management ----
		const staticData = this.getWorkflowStaticData('node') as Record<string, unknown>;

		// Clean up all old state keys
		for (const oldKey of ['sharePointItemCreatedTrigger', 'sharePointItemCreatedTrigger_v2', 'sharePointItemCreatedTrigger_v3']) {
			if (staticData[oldKey]) delete staticData[oldKey];
		}

		// Reset state (one-shot)
		if (resetState) {
			const existing = loadTriggerState(staticData);
			if (!existing?.resetDone) {
				this.logger.info('[SP Trigger] Resetting state (one-time)');
				delete staticData[STATE_KEY];
			}
		}

		// ---- Manual test: run full delta, emit everything found ----
		if (isManualTest) {
			this.logger.info('[SP Trigger] Manual test — running delta to show items');
			return runManualTest(this, client, drive, site.id, effectiveFolderPath, fileFilter, includeFolders, maxItemsPerPoll, emitDeletedItems);
		}

		let state = loadTriggerState(staticData);

		// ---- First activation: get instant deltaLink via token=latest ----
		if (!state) {
			this.logger.info('[SP Trigger] First activation — requesting delta token=latest');

			try {
				// token=latest gives us a deltaLink instantly without scanning all items.
				// It starts tracking changes from "now" — perfect for a trigger.
				const page = await fetchDeltaPage(client, {
					url: `/drives/${drive.id}/root/delta?token=latest`,
				});

				const deltaLink = page['@odata.deltaLink'];
				if (!deltaLink) {
					this.logger.info('[SP Trigger] WARNING: token=latest did not return deltaLink, will retry next poll');
					return null;
				}

				state = {
					deltaLink,
					initComplete: true,
					activatedAtISO: new Date().toISOString(),
					resetDone: resetState ? true : undefined,
				};
				saveTriggerState(staticData, state);
				this.logger.info('[SP Trigger] Initialized — deltaLink obtained instantly via token=latest. Ready to detect new items.');
				return null;
			} catch (error: unknown) {
				this.logger.info(`[SP Trigger] Init error: ${(error as Error).message}`);
				throw error;
			}
		}

		// ---- Steady state: use deltaLink to get changes since last poll ----
		this.logger.info(`[SP Trigger] Checking for changes (deltaLink present=${!!state.deltaLink})`);

		if (!state.deltaLink) {
			this.logger.info('[SP Trigger] No deltaLink — re-initializing');
			delete staticData[STATE_KEY];
			return null;
		}

		const newItems: INodeExecutionData[] = [];
		let pagesProcessed = 0;
		let newDeltaLink: string | undefined;

		try {
			let requestOpts: { url?: string; fullUrl?: string } = { fullUrl: state.deltaLink };

			while (pagesProcessed < MAX_PAGES_PER_POLL) {
				const page = await fetchDeltaPage(client, requestOpts);
				pagesProcessed++;

				this.logger.info(`[SP Trigger] Delta page ${pagesProcessed}: ${page.value.length} changes`);

				for (const rawItem of page.value) {
					if (rawItem.deleted) {
						if (emitDeletedItems) {
							this.logger.info(`[SP Trigger] EMIT DELETED: ${rawItem.id}`);
							newItems.push(buildDeletedOutputItem(rawItem, drive.id, site.id, drive.name));
						}
						continue;
					}

					const isFolder = !!rawItem.folder;
					const isFile = !!rawItem.file;
					if (!isFile && !isFolder) continue;
					if (isFolder && !includeFolders) continue;
					if (!isUnderFolderScope(rawItem, effectiveFolderPath)) continue;
					if (isFile && activeFilterCount > 0 && !matchesFilter(deltaItemToFilterable(rawItem), fileFilter)) {
						this.logger.debug(`[SP Trigger] FILTERED OUT: ${rawItem.name}`);
						continue;
					}

					this.logger.info(`[SP Trigger] EMIT: ${rawItem.name} (created=${rawItem.createdDateTime})`);
					newItems.push(buildOutputItem(rawItem, drive.id, site.id, drive.name));

					if (newItems.length >= maxItemsPerPoll) break;
				}

				if (newItems.length >= maxItemsPerPoll) {
					newDeltaLink = page['@odata.deltaLink'];
					break;
				}

				if (page['@odata.nextLink']) {
					requestOpts = { fullUrl: page['@odata.nextLink'] };
				} else if (page['@odata.deltaLink']) {
					newDeltaLink = page['@odata.deltaLink'];
					break;
				} else {
					break;
				}
			}
		} catch (error: unknown) {
			const body = (error as { body?: string }).body;
			if (body) {
				try {
					const p = JSON.parse(body);
					const code = p?.error?.code ?? '';
					if (['resyncRequired', 'resyncChangesRequired', 'syncStateNotFound'].includes(code)) {
						this.logger.info('[SP Trigger] Delta token expired — re-initializing');
						delete staticData[STATE_KEY];
						return null;
					}
				} catch { /* not JSON */ }
			}
			if ((error as { statusCode?: number }).statusCode === 403) {
				throw new NodeOperationError(this.getNode(), 'Insufficient permissions. Ensure Sites.Read.All and Files.Read.All scopes are granted.');
			}
			throw error;
		}

		// Save state
		if (newDeltaLink) {
			state.deltaLink = newDeltaLink;
		}
		saveTriggerState(staticData, state);

		this.logger.info(`[SP Trigger] Poll done: ${newItems.length} new items emitted`);

		if (newItems.length === 0) return null;
		return [newItems];
	}
}

/**
 * Manual test: run a full delta scan and emit everything found (up to maxItems).
 * Does NOT save state.
 */
async function runManualTest(
	pollFns: IPollFunctions,
	client: InstanceType<typeof N8nGraphClient>,
	drive: GraphDrive,
	siteId: string,
	folderPath: string,
	fileFilter: FileFilterOptions,
	includeFolders: boolean,
	maxItems: number,
	emitDeletedItems: boolean,
): Promise<INodeExecutionData[][] | null> {
	const items: INodeExecutionData[] = [];
	let requestOpts: { url?: string; fullUrl?: string } = {
		url: `/drives/${drive.id}/root/delta`,
	};
	let pagesProcessed = 0;

	try {
		while (pagesProcessed < 10 && items.length < maxItems) {
			const page = await fetchDeltaPage(client, requestOpts);
			pagesProcessed++;

			for (const rawItem of page.value) {
				if (rawItem.deleted) {
					if (emitDeletedItems) {
						items.push(buildDeletedOutputItem(rawItem, drive.id, siteId, drive.name));
					}
					continue;
				}
				const isFolder = !!rawItem.folder;
				const isFile = !!rawItem.file;
				if (!isFile && !isFolder) continue;
				if (isFolder && !includeFolders) continue;
				if (!isUnderFolderScope(rawItem, folderPath)) continue;
				if (isFile && !matchesFilter(deltaItemToFilterable(rawItem), fileFilter)) continue;

				items.push(buildOutputItem(rawItem, drive.id, siteId, drive.name));
				if (items.length >= maxItems) break;
			}

			if (page['@odata.nextLink']) {
				requestOpts = { fullUrl: page['@odata.nextLink'] };
			} else {
				break;
			}
		}
	} catch (error: unknown) {
		if ((error as { statusCode?: number }).statusCode === 403) {
			throw new NodeOperationError(pollFns.getNode(), 'Insufficient permissions.');
		}
		throw error;
	}

	pollFns.logger.info(`[SP Trigger] Manual test: ${items.length} items found across ${pagesProcessed} pages`);

	if (items.length === 0) return null;
	return [items];
}
