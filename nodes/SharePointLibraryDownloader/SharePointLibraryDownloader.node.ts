import {
	IDataObject,
	IExecuteFunctions,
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
	resolveFolder,
	getItemById,
	GraphDrive,
	GraphDriveItem,
	SharePointCredentialType,
} from '../../src/graphClient';
import { traverseFolder, TraversalOptions } from '../../src/traversal';
import { FileFilterOptions, DEFAULT_FILTER_OPTIONS, matchesFilter, FilterableItem } from '../../src/fileFilter';
import { downloadAllFiles, downloadSingleFile, DownloadContext } from '../../src/download';
import { executeDeltaSync, DeltaSyncOptions } from '../../src/deltaSync';
import {
	SharePointDownloaderError,
	SiteNotFoundError,
	DriveNotFoundError,
	DriveAmbiguousError,
	FolderNotFoundError,
	InsufficientPermissionsError,
	MaxFilesReachedError,
	mapGraphError,
} from '../../src/errors';

export class SharePointLibraryDownloader implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'SharePoint Library Downloader',
		name: 'sharePointLibraryDownloader',
		icon: 'file:sharepoint.svg',
		group: ['input'],
		version: 1,
		subtitle: '={{$parameter["mode"]}}',
		description: 'Download files, list metadata, or incrementally sync a SharePoint document library via Microsoft Graph',
		defaults: {
			name: 'SharePoint Library Downloader',
		},
		inputs: ['main'],
		outputs: ['main'],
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
			// ---- Authentication selector ----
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
			// ---- Mode selector ----
			{
				displayName: 'Mode',
				name: 'mode',
				type: 'options',
				noDataExpression: true,
				options: [
					{
						name: 'Download Files (Binary)',
						value: 'download',
						description: 'Download file contents as binary items',
					},
					{
						name: 'Metadata Only (Fast)',
						value: 'metadata',
						description: 'List file metadata without downloading content',
					},
					{
						name: 'Incremental Sync (Delta)',
						value: 'delta',
						description: 'Track changes incrementally using Microsoft Graph delta query — ideal for large libraries with 2M+ files',
					},
				],
				default: 'download',
				description: 'Choose how to process the SharePoint library',
			},

			// ---- Shared parameters (all modes) ----
			{
				displayName: 'Library URL',
				name: 'libraryUrl',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/MyFolder',
				description:
					'Full URL of the SharePoint document library or folder. Supports classic URLs, ?id= URLs, and modern sharing links. ' +
					'If chaining after "SharePoint Library Files Filter", use the expression ={{$json.libraryUrl}} to auto-bind.',
			},

			// ---- Parameters for download + metadata modes ----
			{
				displayName: 'Recursive',
				name: 'recursive',
				type: 'boolean',
				default: true,
				description: 'Whether to include files from subfolders recursively',
				displayOptions: { show: { mode: ['download', 'metadata'] } },
			},
			{
				displayName: 'Max Files',
				name: 'maxFiles',
				type: 'number',
				default: 500,
				typeOptions: { minValue: 1, maxValue: 10000 },
				description: 'Maximum number of files to process. Traversal stops when this limit is reached.',
				displayOptions: { show: { mode: ['download', 'metadata'] } },
			},

			// ---- Filters (all modes) ----
			{
				displayName: 'Filters',
				name: 'filters',
				type: 'collection',
				placeholder: 'Add Filter',
				default: {},
				description: 'Filter which files are returned. All filters are combined with AND logic — a file must pass every active filter.',
				options: [
					{
						displayName: 'Extensions Allowlist',
						name: 'extensionsAllowlist',
						type: 'string',
						default: '',
						placeholder: 'pdf,docx,xlsx',
						description: 'Only include files with these extensions (comma-separated). Leave empty for all.',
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
						placeholder: 'Report_*,Invoice_*',
						description: 'Comma-separated glob patterns. File name must match at least one. Supports * and ?.',
					},
					{
						displayName: 'Filename Pattern (Exclude)',
						name: 'filenameExcludePattern',
						type: 'string',
						default: '',
						placeholder: '~$*,._*',
						description: 'Comma-separated glob patterns. Files matching any pattern are excluded. Great for ignoring temp files.',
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
						description: 'Exclude files larger than this (in bytes). 0 = no maximum. E.g. 10485760 = 10 MB.',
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
						description: 'Comma-separated MIME type prefixes. E.g. "image/" for all images, "application/pdf" for PDFs.',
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

			// ---- Legacy filters (kept for backward compat, hidden when Filters is used) ----
			{
				displayName: 'Extensions Allowlist',
				name: 'extensionsAllowlist',
				type: 'string',
				default: '',
				placeholder: 'pdf,docx,xlsx',
				description:
					'(Legacy — use Filters instead) Comma-separated list of file extensions to include.',
				displayOptions: { show: { mode: ['download', 'metadata'] } },
			},
			{
				displayName: 'Filename Filter (Glob)',
				name: 'filenameFilter',
				type: 'string',
				default: '',
				placeholder: 'Report_*.pdf',
				description:
					'(Legacy — use Filters instead) Glob pattern to filter file names.',
				displayOptions: { show: { mode: ['download', 'metadata'] } },
			},

			// ---- Folder Targets (multiple folders) ----
			{
				displayName: 'Folder Targets',
				name: 'folderTargets',
				type: 'fixedCollection',
				typeOptions: {
					multipleValues: true,
				},
				default: {},
				placeholder: 'Add Folder',
				description: 'Target specific folders inside the library. Add multiple entries to process several folders. Leave empty to use the folder from the Library URL.',
				displayOptions: { show: { mode: ['download', 'metadata'] } },
				options: [
					{
						displayName: 'Folders',
						name: 'folders',
						values: [
							{
								displayName: 'Folder Path',
								name: 'folderPath',
								type: 'string',
								default: '',
								placeholder: 'e.g. Reports/2024/Q4',
								description: 'Relative path inside the library (e.g. "Reports/2024/Q4"). Supports deep paths with nested folders.',
							},
							{
								displayName: 'Folder Item ID',
								name: 'folderItemId',
								type: 'string',
								default: '',
								placeholder: 'e.g. 01FL83J2Q8…  or use expression',
								description: 'Graph item ID of a folder (overrides Folder Path if both are set). Use this if you already know the folder ID from a previous node.',
							},
						],
					},
				],
			},

			// ---- Download by Item ID (single file) ----
			{
				displayName: 'File Item ID',
				name: 'fileItemId',
				type: 'string',
				default: '',
				placeholder: 'e.g. 01FL83J2Q8…  or ={{$json.itemId}}',
				description:
					'Download a single file by its Graph item ID (skips folder traversal). ' +
					'Typical pattern: chain after "SharePoint Library Files Filter" and set this to ={{$json.itemId}} — ' +
					'the Downloader will run once per input item and download exactly the files the Filter matched. ' +
					'Leave empty to fall back to folder-traversal mode.',
				displayOptions: { show: { mode: ['download'] } },
			},

			// ---- Parameters for delta mode only ----
			{
				displayName: 'State Key',
				name: 'stateKey',
				type: 'string',
				default: 'default',
				description: 'Unique key for this sync stream. Use different keys to maintain independent sync states for the same library in different workflows.',
				displayOptions: { show: { mode: ['delta'] } },
			},
			{
				displayName: 'Max Items Per Run',
				name: 'maxItemsPerRun',
				type: 'number',
				default: 2000,
				typeOptions: { minValue: 1, maxValue: 50000 },
				description: 'Maximum number of changed items to return per execution. The sync will resume from where it left off on the next run.',
				displayOptions: { show: { mode: ['delta'] } },
			},
			{
				displayName: 'Max Pages Per Run',
				name: 'maxPagesPerRun',
				type: 'number',
				default: 20,
				typeOptions: { minValue: 1, maxValue: 500 },
				description: 'Maximum number of Graph API pages to fetch per execution.',
				displayOptions: { show: { mode: ['delta'] } },
			},
			{
				displayName: 'Max Runtime Seconds',
				name: 'maxRuntimeSeconds',
				type: 'number',
				default: 120,
				typeOptions: { minValue: 10, maxValue: 3600 },
				description: 'Maximum wall-clock time (seconds) for this execution. The sync will checkpoint and resume on the next run.',
				displayOptions: { show: { mode: ['delta'] } },
			},
			{
				displayName: 'Reset Sync State',
				name: 'resetSyncState',
				type: 'boolean',
				default: false,
				description: 'Whether to clear the stored checkpoint and start a fresh full sync. Use this if you get "delta token expired" errors.',
				displayOptions: { show: { mode: ['delta'] } },
			},
			{
				displayName: 'Emit Deletions',
				name: 'emitDeletions',
				type: 'boolean',
				default: true,
				description: 'Whether to include deleted items (tombstones) in the output',
				displayOptions: { show: { mode: ['delta'] } },
			},
			{
				displayName: 'Include Folders',
				name: 'includeFolders',
				type: 'boolean',
				default: false,
				description: 'Whether to include folder items in delta output (by default only files are returned)',
				displayOptions: { show: { mode: ['delta'] } },
			},
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();
		const allResults: INodeExecutionData[] = [];

		for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
			try {
				const mode = this.getNodeParameter('mode', itemIndex, 'download') as string;
				const libraryUrl = this.getNodeParameter('libraryUrl', itemIndex, '') as string;

				// Step A: Parse & normalize URL
				const parsed = parseSharePointUrl(libraryUrl);
				this.logger.debug(
					`[SharePoint Downloader] Parsed URL → hostname=${parsed.hostname}, sitePath=${parsed.sitePath}, library=${parsed.libraryName}, folder=${parsed.folderPath}`,
				);

				// Create Graph client
				const authType = this.getNodeParameter('authentication', itemIndex, 'clientCredentials') as string;
				const credType: SharePointCredentialType = authType === 'clientCredentials'
					? 'microsoftSharePointDownloaderClientCredentials'
					: 'microsoftSharePointDownloaderOAuth2';
				const client = new N8nGraphClient(this, itemIndex, credType);

				// Step B: Resolve site
				let site;
				try {
					site = await resolveSite(client, parsed.hostname, parsed.sitePath);
				} catch (err: unknown) {
					const statusCode = (err as { statusCode?: number }).statusCode;
					if (statusCode === 404) {
						throw new SiteNotFoundError(parsed.hostname, parsed.sitePath);
					}
					if (statusCode === 401 || statusCode === 403) {
						throw new InsufficientPermissionsError(
							`Cannot access site at ${parsed.hostname}${parsed.sitePath}`,
						);
					}
					throw err;
				}
				this.logger.debug(
					`[SharePoint Downloader] Resolved site: id=${site.id}, name="${site.displayName}"`,
				);

				// Step C: Resolve document library (drive)
				const drives = await listDrives(client, site.id);
				const driveNames = drives.map(d => d.name);
				this.logger.debug(
					`[SharePoint Downloader] Found ${drives.length} drives: ${driveNames.join(', ')}`,
				);

				let selectedDrive: GraphDrive | undefined;

				if (parsed.libraryName) {
					selectedDrive = drives.find(
						d => d.name.toLowerCase() === parsed.libraryName.toLowerCase(),
					);
					if (!selectedDrive) {
						selectedDrive = drives.find(d =>
							d.name.toLowerCase().includes(parsed.libraryName.toLowerCase()) ||
							parsed.libraryName.toLowerCase().includes(d.name.toLowerCase()),
						);
					}
					if (!selectedDrive) {
						throw new DriveNotFoundError(parsed.libraryName, driveNames);
					}
				} else {
					selectedDrive =
						drives.find(d => d.name === 'Documents') ??
						drives.find(d => d.name === 'Shared Documents') ??
						drives.find(d => d.driveType === 'documentLibrary');

					if (!selectedDrive) {
						if (drives.length === 1) {
							selectedDrive = drives[0];
						} else {
							throw new DriveAmbiguousError(driveNames);
						}
					}
				}

				this.logger.debug(
					`[SharePoint Downloader] Selected drive: id=${selectedDrive.id}, name="${selectedDrive.name}"`,
				);

				// ===== Build filter options (shared across all modes) =====
				const filtersRaw = this.getNodeParameter('filters', itemIndex, {}) as Record<string, unknown>;
				const hasAdvancedFilters = Object.keys(filtersRaw).length > 0;

				const fileFilterOpts: FileFilterOptions = hasAdvancedFilters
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

				const activeFilterCount = Object.entries(fileFilterOpts).filter(
					([, v]) => (typeof v === 'string' && v.trim() !== '') || (typeof v === 'number' && v > 0),
				).length;
				if (activeFilterCount > 0) {
					this.logger.debug(
						`[SharePoint Downloader] ${activeFilterCount} filter(s) active`,
					);
				}

				// ===== DELTA MODE =====
				if (mode === 'delta') {
					const stateKey = this.getNodeParameter('stateKey', itemIndex, 'default') as string;
					const maxItemsPerRun = this.getNodeParameter('maxItemsPerRun', itemIndex, 2000) as number;
					const maxPagesPerRun = this.getNodeParameter('maxPagesPerRun', itemIndex, 20) as number;
					const maxRuntimeSeconds = this.getNodeParameter('maxRuntimeSeconds', itemIndex, 120) as number;
					const resetSyncState = this.getNodeParameter('resetSyncState', itemIndex, false) as boolean;
					const emitDeletions = this.getNodeParameter('emitDeletions', itemIndex, true) as boolean;
					const includeFolders = this.getNodeParameter('includeFolders', itemIndex, false) as boolean;

					const staticData = this.getWorkflowStaticData('global') as Record<string, unknown>;

					const deltaOpts: DeltaSyncOptions = {
						stateKey,
						siteId: site.id,
						driveId: selectedDrive.id,
						normalizedFolderPath: parsed.folderPath,
						maxItemsPerRun,
						maxPagesPerRun,
						maxRuntimeSeconds,
						resetSyncState,
						emitDeletions,
						includeFolders,
					};

					const deltaResult = await executeDeltaSync(client, staticData, deltaOpts, this.logger);

					// Emit each changed item as an n8n output item (apply filters)
					let deltaFiltered = 0;
					for (const deltaItem of deltaResult.items) {
						// Apply filters to non-deleted items
						if (activeFilterCount > 0 && !deltaItem.deleted) {
							const filterable: FilterableItem = {
								name: deltaItem.name ?? '',
								size: (deltaItem.size as number) ?? 0,
								createdDateTime: deltaItem.createdDateTime as string,
								lastModifiedDateTime: deltaItem.lastModifiedDateTime as string,
								mimeType: deltaItem.mimeType as string,
								relativePath: deltaItem.fullPath as string,
							};
							if (!matchesFilter(filterable, fileFilterOpts)) {
								deltaFiltered++;
								continue;
							}
						}
						allResults.push({
							json: { ...deltaItem } as IDataObject,
						});
					}
					if (deltaFiltered > 0) {
						this.logger.debug(
							`[SharePoint Downloader] Delta: filtered out ${deltaFiltered} items`,
						);
					}

					// Append sync state summary as last item
					allResults.push({
						json: {
							_syncState: true,
							...deltaResult.progress,
						},
					});

					continue; // next input item
				}

				// ===== DOWNLOAD BY ITEM ID (single file) =====
				if (mode === 'download') {
					const fileItemIdRaw = this.getNodeParameter('fileItemId', itemIndex, '') as string | undefined;
					const fileItemId = (fileItemIdRaw ?? '').trim();
					if (fileItemId) {
						this.logger.debug(
							`[SharePoint Downloader] Download-by-ID mode: fetching item "${fileItemId}" from drive "${selectedDrive.id}"`,
						);

						let fileItem;
						try {
							fileItem = await getItemById(client, selectedDrive.id, fileItemId);
						} catch (err: unknown) {
							const statusCode = (err as { statusCode?: number }).statusCode;
							if (statusCode === 404) {
								throw new NodeOperationError(
									this.getNode(),
									`File item "${fileItemId}" was not found in drive "${selectedDrive.name}". Verify the item ID is correct.`,
									{ itemIndex },
								);
							}
							throw err;
						}

						if (fileItem.folder) {
							throw new NodeOperationError(
								this.getNode(),
								`Item "${fileItemId}" is a folder, not a file. Provide a file item ID.`,
								{ itemIndex },
							);
						}

						const downloadCtx: DownloadContext = {
							client,
							executeFunctions: this,
							driveId: selectedDrive.id,
							siteId: site.id,
						};

						const downloadedItem = await downloadSingleFile(downloadCtx, fileItem, 0);
						allResults.push(downloadedItem);
						continue; // next input item
					}
				}

				// ===== DOWNLOAD (bulk) + METADATA MODES =====
				const recursive = this.getNodeParameter('recursive', itemIndex, true) as boolean;
				const extensionsAllowlist = this.getNodeParameter('extensionsAllowlist', itemIndex, '') as string;
				const filenameFilter = this.getNodeParameter('filenameFilter', itemIndex, '') as string;
				const maxFiles = this.getNodeParameter('maxFiles', itemIndex, 500) as number;

				// Step D: Build list of folder targets to process
				interface FolderTarget { folderPath: string; folderItemId: string }
				const folderTargetsRaw = this.getNodeParameter('folderTargets', itemIndex, {}) as
					{ folders?: Array<{ folderPath?: string; folderItemId?: string }> } | undefined;
				const folderEntries: FolderTarget[] = (folderTargetsRaw?.folders ?? [])
					.map(f => ({
						folderPath: (f.folderPath ?? '').trim(),
						folderItemId: (f.folderItemId ?? '').trim(),
					}))
					.filter(f => f.folderPath || f.folderItemId);

				// If no explicit folder targets, fall back to the folder from the URL
				if (folderEntries.length === 0) {
					folderEntries.push({ folderPath: parsed.folderPath, folderItemId: '' });
				}

				this.logger.debug(
					`[SharePoint Downloader] Processing ${folderEntries.length} folder target(s)`,
				);

				// Step E: Resolve and traverse each folder target, merging results
				const allFiles: GraphDriveItem[] = [];
				let globalTotalFound = 0;
				let globalFoldersTraversed = 0;
				let globalMaxFilesReached = false;
				let remainingMaxFiles = maxFiles;

				for (const target of folderEntries) {
					if (remainingMaxFiles <= 0) {
						globalMaxFilesReached = true;
						break;
					}

					// Resolve folder: by Item ID or by path
					let folderItem;
					const targetLabel = target.folderItemId
						? `ID:${target.folderItemId}`
						: `Path:"${target.folderPath || '(library root)'}"`;

					try {
						if (target.folderItemId) {
							folderItem = await getItemById(client, selectedDrive.id, target.folderItemId);
							if (!folderItem.folder) {
								throw new NodeOperationError(
									this.getNode(),
									`Folder target ${targetLabel} is not a folder. Provide a folder item ID, not a file.`,
									{ itemIndex },
								);
							}
						} else {
							folderItem = await resolveFolder(client, selectedDrive.id, target.folderPath);
						}
					} catch (err: unknown) {
						if (err instanceof NodeOperationError) throw err;
						const statusCode = (err as { statusCode?: number }).statusCode;
						if (statusCode === 404) {
							throw new FolderNotFoundError(target.folderItemId || target.folderPath || '(library root)');
						}
						if (statusCode === 403) {
							throw new InsufficientPermissionsError(
								`Cannot access folder ${targetLabel} in drive "${selectedDrive.name}"`,
							);
						}
						throw err;
					}
					this.logger.debug(
						`[SharePoint Downloader] Resolved folder target ${targetLabel}: id=${folderItem.id}, name="${folderItem.name}"`,
					);

					// Traverse this folder
					const traversalOptions: TraversalOptions = {
						recursive,
						maxFiles: remainingMaxFiles,
						extensionsAllowlist,
						filenameFilter,
						fileFilterOptions: hasAdvancedFilters ? fileFilterOpts : undefined,
					};

					const traversalResult = await traverseFolder(
						client,
						selectedDrive.id,
						folderItem.id,
						traversalOptions,
						this.logger,
					);

					this.logger.debug(
						`[SharePoint Downloader] Folder ${targetLabel}: ${traversalResult.files.length} files, ` +
						`${traversalResult.totalFound} total found, ${traversalResult.foldersTraversed} folders traversed`,
					);

					allFiles.push(...traversalResult.files);
					globalTotalFound += traversalResult.totalFound;
					globalFoldersTraversed += traversalResult.foldersTraversed;
					remainingMaxFiles -= traversalResult.files.length;

					if (traversalResult.maxFilesReached) {
						globalMaxFilesReached = true;
					}
				}

				this.logger.debug(
					`[SharePoint Downloader] All folders done: ${allFiles.length} files total, ` +
					`${globalTotalFound} total found, ${globalFoldersTraversed} folders traversed, ` +
					`maxFilesReached=${globalMaxFilesReached}`,
				);

				if (mode === 'metadata') {
					// Metadata-only mode: return file info without downloading content
					for (const file of allFiles) {
						const parentRefPath = file.parentReference?.path ?? '';
						const rootIdx = parentRefPath.indexOf('root:');
						const relative = rootIdx >= 0 ? parentRefPath.substring(rootIdx + 5) : '';
						const fullPath = `${relative}/${file.name}`.replace(/^\/+/, '');
						const parentPath = relative.replace(/^\/+/, '') || '';
						const spFields = file.listItem?.fields ?? {};
						allResults.push({
							json: {
								name: file.name,
								fullPath,
								size: file.size,
								createdDateTime: file.createdDateTime ?? '',
								lastModifiedDateTime: file.lastModifiedDateTime,
								itemId: file.id,
								driveId: selectedDrive.id,
								siteId: site.id,
								parentFolderId: file.parentReference?.id ?? '',
								parentPath,
								webUrl: file.webUrl,
								mimeType: file.file?.mimeType ?? '',
								createdByName: file.createdBy?.user?.displayName ?? '',
								createdByEmail: file.createdBy?.user?.email ?? '',
								lastModifiedByName: file.lastModifiedBy?.user?.displayName ?? '',
								lastModifiedByEmail: file.lastModifiedBy?.user?.email ?? '',
								description: file.description ?? '',
								eTag: file.eTag ?? '',
								listItemId: file.listItem?.id ?? '',
								contentTypeName: file.listItem?.contentType?.name ?? '',
								graphDownloadPath: `/drives/${selectedDrive.id}/items/${file.id}/content`,
								sharePointColumns: spFields,
								...spFields,
							},
						});
					}
				} else {
					// Download mode (bulk): fetch binary content for all traversed files
					const downloadCtx: DownloadContext = {
						client,
						executeFunctions: this,
						driveId: selectedDrive.id,
						siteId: site.id,
					};

					const downloadedItems = await downloadAllFiles(downloadCtx, allFiles, this.logger);
					allResults.push(...downloadedItems);
				}

				// If max files was reached, add an info item
				if (globalMaxFilesReached) {
					allResults.push({
						json: {
							_warning: `Max files limit (${maxFiles}) reached. ${globalTotalFound} files were found but only ${allFiles.length} were processed. Increase the "Max Files" parameter to process more.`,
							maxFiles,
							totalFound: globalTotalFound,
							processed: allFiles.length,
						},
					});
				}
			} catch (error: unknown) {
				// Convert known errors to NodeOperationError with user-friendly messages
				if (error instanceof SharePointDownloaderError) {
					throw new NodeOperationError(this.getNode(), error.message, {
						itemIndex,
						description: error.context
							? `Context: ${JSON.stringify(error.context)}`
							: undefined,
					});
				}

				// Try to map raw HTTP errors from Graph
				const statusCode = (error as { statusCode?: number }).statusCode;
				if (statusCode) {
					const body = (error as { body?: string }).body;
					let parsedBody;
					try {
						parsedBody = body ? JSON.parse(body) : undefined;
					} catch {
						parsedBody = undefined;
					}
					const mapped = mapGraphError(statusCode, parsedBody);
					throw new NodeOperationError(this.getNode(), mapped.message, { itemIndex });
				}

				// Unknown error — rethrow
				if (error instanceof Error) {
					throw new NodeOperationError(this.getNode(), error.message, { itemIndex });
				}
				throw new NodeOperationError(this.getNode(), String(error), { itemIndex });
			}
		}

		return [allResults];
	}
}
