/**
 * SharePoint Library Files Filter — lists files in a SharePoint document library
 * and emits ONLY those that match the specified filter criteria.
 *
 * This is a metadata-only node — NO files are downloaded. Pipe its output into
 * "SharePoint Library Downloader" (in download-by-ID mode, with
 * `fileItemId = {{ $json.itemId }}`) to download only the filtered files.
 *
 * Why use this node? It lets you decide which files are worth downloading BEFORE
 * paying the cost of transferring them. Particularly valuable when you only care
 * about a small subset of a large library (e.g. MSG files of a specific type).
 */

import {
	IExecuteFunctions,
	ILoadOptionsFunctions,
	INodeExecutionData,
	INodePropertyOptions,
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
import {
	FileFilterOptions,
	DEFAULT_FILTER_OPTIONS,
} from '../../src/fileFilter';
import {
	FolderNotFoundError,
	InsufficientPermissionsError,
	mapGraphError,
	SharePointDownloaderError,
} from '../../src/errors';

export class SharePointLibraryFilesFilter implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'SharePoint Library Files Filter',
		name: 'sharePointLibraryFilesFilter',
		icon: 'file:sharepoint.svg',
		group: ['transform'],
		version: 1,
		subtitle: '={{ "filter → " + ($parameter["folderPath"] || "library root") }}',
		description:
			'Lists files in a SharePoint library and emits only those that match the filter criteria. Metadata-only — no files are downloaded. Pipe into SharePoint Library Downloader to fetch only the matching files.',
		defaults: {
			name: 'SharePoint Library Files Filter',
		},
		inputs: ['main'],
		outputs: ['main'],
		credentials: [
			{
				name: 'microsoftSharePointDownloaderOAuth2',
				required: true,
				displayOptions: { show: { authentication: ['oauth2'] } },
			},
			{
				name: 'microsoftSharePointDownloaderClientCredentials',
				required: true,
				displayOptions: { show: { authentication: ['clientCredentials'] } },
			},
		],
		properties: [
			// ---- Authentication ----
			{
				displayName: 'Authentication',
				name: 'authentication',
				type: 'options',
				options: [
					{ name: 'OAuth2 (User Login)', value: 'oauth2' },
					{ name: 'Client Credentials (App-Only)', value: 'clientCredentials' },
				],
				default: 'clientCredentials',
			},

			// ---- Source library ----
			{
				displayName: 'Library URL',
				name: 'libraryUrl',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents',
				description: 'Full URL to the SharePoint document library to scan',
			},
			{
				displayName: 'Folder Path',
				name: 'folderPath',
				type: 'string',
				default: '',
				placeholder: 'e.g. Claims/2025',
				description:
					'Optional: restrict the scan to a specific folder (relative path inside the library). Leave empty to scan the library root / the folder from the Library URL.',
			},
			{
				displayName: 'Recursive',
				name: 'recursive',
				type: 'boolean',
				default: true,
				description: 'Whether to traverse subfolders recursively',
			},
			{
				displayName: 'Max Files',
				name: 'maxFiles',
				type: 'number',
				default: 500,
				typeOptions: { minValue: 1, maxValue: 10000 },
				description: 'Maximum number of files to return. Traversal stops once this is reached.',
			},

			// ---- Filters (identical to the Downloader node) ----
			{
				displayName: 'Filters',
				name: 'filters',
				type: 'collection',
				placeholder: 'Add Filter',
				default: {},
				description:
					'Filter which files are returned. All filters are combined with AND logic — a file must pass every active filter. Unmatched files are never emitted, so downstream downloads only happen for matching files.',
				options: [
					{
						displayName: 'Extensions Allowlist',
						name: 'extensionsAllowlist',
						type: 'string',
						default: '',
						placeholder: 'msg,pdf,docx',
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
					{
						displayName: 'SharePoint Content Types',
						name: 'contentTypes',
						type: 'string',
						default: '',
						placeholder: 'Policy Document,Contract',
						description: 'Comma-separated list of SharePoint Content Type names. Only files whose list-item content type matches one of these will pass (e.g. "Policy Document", "Claim Form"). Use "List Columns" below the main form to see what exists in your library.',
					},
				],
			},

			// ---- SharePoint column filters (fixedCollection of rules) ----
			{
				displayName: 'Column Filters',
				name: 'columnFilters',
				type: 'fixedCollection',
				typeOptions: { multipleValues: true, sortable: true },
				default: {},
				placeholder: 'Add Column Filter',
				description: 'Filter files by the values of SharePoint library columns (e.g. Content Type, Status, Policy Number). All rules are combined with AND — a file must pass every rule.',
				options: [
					{
						name: 'rules',
						displayName: 'Rule',
						values: [
							{
								displayName: 'Column Name',
								name: 'column',
								type: 'options',
								typeOptions: {
									loadOptionsMethod: 'getLibraryColumns',
									loadOptionsDependsOn: ['libraryUrl', 'authentication'],
								},
								default: '',
								required: true,
								description: 'SharePoint column to filter by. The list is loaded from the library specified in "Library URL" above. If a column you need is missing, use the expression editor (fx) on this field to type its internal name manually.',
							},
							{
								displayName: 'Operator',
								name: 'operator',
								type: 'options',
								default: 'equals',
								options: [
									{ name: 'Equals', value: 'equals' },
									{ name: 'Not Equals', value: 'notEquals' },
									{ name: 'Contains', value: 'contains' },
									{ name: 'Does Not Contain', value: 'notContains' },
									{ name: 'Starts With', value: 'startsWith' },
									{ name: 'Ends With', value: 'endsWith' },
									{ name: 'Is Empty', value: 'isEmpty' },
									{ name: 'Is Not Empty', value: 'isNotEmpty' },
									{ name: 'Greater Than (number/date)', value: 'greaterThan' },
									{ name: 'Less Than (number/date)', value: 'lessThan' },
								],
							},
							{
								displayName: 'Value',
								name: 'value',
								type: 'string',
								default: '',
								description: 'The value to compare against. Ignored for "Is Empty" / "Is Not Empty". For dates, use an ISO format (YYYY-MM-DD).',
								displayOptions: {
									hide: { operator: ['isEmpty', 'isNotEmpty'] },
								},
							},
							{
								displayName: 'Case Sensitive',
								name: 'caseSensitive',
								type: 'boolean',
								default: false,
								description: 'Whether string comparisons are case-sensitive',
								displayOptions: {
									hide: { operator: ['isEmpty', 'isNotEmpty', 'greaterThan', 'lessThan'] },
								},
							},
						],
					},
				],
			},

			// ---- Output shaping ----
			{
				displayName: 'Output',
				name: 'output',
				type: 'collection',
				placeholder: 'Add Output Option',
				default: {},
				options: [
					{
						displayName: 'Emit Summary Item',
						name: 'emitSummary',
						type: 'boolean',
						default: false,
						description:
							'If enabled, also emits a final summary item with counts (totalFound, matched, filtered, foldersTraversed). Useful for logging.',
					},
				],
			},
		],
	};

	methods = {
		loadOptions: {
			/**
			 * Fetches the columns of the SharePoint list backing the drive specified by "Library URL".
			 * Results are shown as a dropdown in each Column Filter rule's "Column Name" field.
			 *
			 * Graph calls:
			 *   GET /sites/{hostname}:/{sitePath}                         — resolve site
			 *   GET /sites/{siteId}/drives                                 — list drives
			 *   GET /drives/{driveId}/list/columns                         — list columns of the drive's list
			 */
			async getLibraryColumns(this: ILoadOptionsFunctions): Promise<INodePropertyOptions[]> {
				const libraryUrl = (this.getCurrentNodeParameter('libraryUrl') as string | undefined)?.trim();
				if (!libraryUrl) {
					return [{ name: '— Set Library URL first —', value: '' }];
				}

				const authType = (this.getCurrentNodeParameter('authentication') as string | undefined) ?? 'clientCredentials';
				const credType: SharePointCredentialType =
					authType === 'clientCredentials'
						? 'microsoftSharePointDownloaderClientCredentials'
						: 'microsoftSharePointDownloaderOAuth2';

				try {
					// Hosts interface is compatible with ILoadOptionsFunctions (helpers + getCredentials + logger).
					const client = new N8nGraphClient(this as unknown as IExecuteFunctions, 0, credType);

					const parsed = parseSharePointUrl(libraryUrl);
					const site = await resolveSite(client, parsed.hostname, parsed.sitePath);
					const drives = await listDrives(client, site.id);

					let drive: GraphDrive | undefined;
					if (parsed.libraryName) {
						const lower = parsed.libraryName.toLowerCase();
						drive = drives.find(d => d.name.toLowerCase() === lower);
					}
					if (!drive) drive = drives[0];
					if (!drive) {
						return [{ name: `— No library found at ${libraryUrl} —`, value: '' }];
					}

					// Fetch columns of the drive's backing SharePoint list
					const resp = await client.request<{
						value: Array<{
							name: string;
							displayName?: string;
							description?: string;
							columnGroup?: string;
							hidden?: boolean;
							readOnly?: boolean;
						}>;
					}>({
						url: `/drives/${drive.id}/list/columns`,
						qs: { $select: 'name,displayName,description,columnGroup,hidden,readOnly', $top: '200' },
					});

					// Filter out hidden/system columns most users don't care about, but keep common useful ones.
					const SYSTEM_ALLOWLIST = new Set([
						'ContentType',
						'Title',
						'Created',
						'Modified',
						'Author',
						'Editor',
					]);
					const columns = (resp.value ?? [])
						.filter(c => !c.hidden || SYSTEM_ALLOWLIST.has(c.name));

					// Sort: non-system group first (custom columns), then alphabetical
					columns.sort((a, b) => {
						const ag = a.columnGroup === '_Hidden' || a.columnGroup === 'Custom Columns' ? 0 : 1;
						const bg = b.columnGroup === '_Hidden' || b.columnGroup === 'Custom Columns' ? 0 : 1;
						if (ag !== bg) return ag - bg;
						return (a.displayName ?? a.name).localeCompare(b.displayName ?? b.name);
					});

					const options: INodePropertyOptions[] = columns.map(c => ({
						name: c.displayName && c.displayName !== c.name ? `${c.displayName} (${c.name})` : c.name,
						value: c.name,
						description: c.description || c.columnGroup || '',
					}));

					if (options.length === 0) {
						return [{ name: '— No columns returned for this library —', value: '' }];
					}

					return options;
				} catch (error) {
					const msg = (error as Error).message ?? String(error);
					return [{ name: `— Error loading columns: ${msg.slice(0, 80)} —`, value: '' }];
				}
			},
		},
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();
		// If there are no input items, still run once so this node can be used as a source.
		const effectiveItems = items.length > 0 ? items : [{ json: {} }];
		const results: INodeExecutionData[] = [];

		for (let itemIndex = 0; itemIndex < effectiveItems.length; itemIndex++) {
			try {
				const authType = this.getNodeParameter('authentication', itemIndex, 'clientCredentials') as string;
				const libraryUrl = (this.getNodeParameter('libraryUrl', itemIndex, '') as string).trim();
				const folderPathOverride = (this.getNodeParameter('folderPath', itemIndex, '') as string).trim();
				const recursive = this.getNodeParameter('recursive', itemIndex, true) as boolean;
				const maxFiles = this.getNodeParameter('maxFiles', itemIndex, 500) as number;
				const filtersRaw = this.getNodeParameter('filters', itemIndex, {}) as Record<string, unknown>;
				const outputOpts = this.getNodeParameter('output', itemIndex, {}) as Record<string, unknown>;
				const emitSummary = (outputOpts.emitSummary as boolean) ?? false;

				if (!libraryUrl) {
					throw new NodeOperationError(this.getNode(), 'Library URL is required.', { itemIndex });
				}

				// Build filter options
				const hasAdvanced = Object.keys(filtersRaw).length > 0;
				const columnFiltersRaw = this.getNodeParameter('columnFilters', itemIndex, {}) as {
					rules?: Array<{ column?: string; operator?: string; value?: string; caseSensitive?: boolean }>;
				};
				const columnRules = (columnFiltersRaw.rules ?? [])
					.filter(r => (r.column ?? '').trim() !== '')
					.map(r => ({
						column: (r.column ?? '').trim(),
						operator: (r.operator ?? 'equals') as import('../../src/fileFilter').ColumnFilterOperator,
						value: r.value ?? '',
						caseSensitive: r.caseSensitive ?? false,
					}));

				const fileFilterOpts: FileFilterOptions = hasAdvanced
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
						contentTypes: (filtersRaw.contentTypes as string) ?? '',
						columnFilters: columnRules,
					}
					: { ...DEFAULT_FILTER_OPTIONS, columnFilters: columnRules };

				const activeFilterCount =
					Object.entries(fileFilterOpts).filter(
						([, v]) => (typeof v === 'string' && v.trim() !== '') || (typeof v === 'number' && v > 0),
					).length + columnRules.length;

				this.logger.info(
					`[SP Files Filter] Scanning ${libraryUrl} — ${activeFilterCount} filter(s) active, max=${maxFiles}, recursive=${recursive}`,
				);

				// Resolve site + drive
				const credType: SharePointCredentialType =
					authType === 'clientCredentials'
						? 'microsoftSharePointDownloaderClientCredentials'
						: 'microsoftSharePointDownloaderOAuth2';
				const client = new N8nGraphClient(this, itemIndex, credType);

				const parsed = parseSharePointUrl(libraryUrl);
				const site = await resolveSite(client, parsed.hostname, parsed.sitePath);
				const drives = await listDrives(client, site.id);

				let drive: GraphDrive | undefined;
				if (parsed.libraryName) {
					const lower = parsed.libraryName.toLowerCase();
					drive = drives.find(d => d.name.toLowerCase() === lower);
				}
				if (!drive) drive = drives[0];
				if (!drive) {
					throw new NodeOperationError(this.getNode(), `No document library found at ${libraryUrl}`, { itemIndex });
				}

				// Effective folder: URL folder prefix + manual folder path override
				const effectiveFolderPath = folderPathOverride || parsed.folderPath;

				// Resolve folder item
				let folderItem: GraphDriveItem;
				try {
					folderItem = effectiveFolderPath
						? await resolveFolder(client, drive.id, effectiveFolderPath)
						: await getItemById(client, drive.id, 'root');
				} catch (err: unknown) {
					const statusCode = (err as { statusCode?: number }).statusCode;
					if (statusCode === 404) throw new FolderNotFoundError(effectiveFolderPath || '(library root)');
					if (statusCode === 403) {
						throw new InsufficientPermissionsError(
							`Cannot access folder "${effectiveFolderPath}" in drive "${drive.name}"`,
						);
					}
					throw err;
				}

				// Traverse + filter
				const traversalOptions: TraversalOptions = {
					recursive,
					maxFiles,
					extensionsAllowlist: '',
					filenameFilter: '',
					fileFilterOptions: fileFilterOpts,
				};

				const traversalResult = await traverseFolder(
					client,
					drive.id,
					folderItem.id,
					traversalOptions,
					this.logger,
				);

				this.logger.info(
					`[SP Files Filter] ${traversalResult.files.length} files matched out of ${traversalResult.totalFound} scanned ` +
					`(${traversalResult.foldersTraversed} folders)`,
				);

				// Emit one n8n item per matching file — shape matches the Downloader's metadata mode,
				// so downstream "SharePoint Library Downloader" can read `itemId` directly.
				for (const file of traversalResult.files) {
					const parentRefPath = file.parentReference?.path ?? '';
					const rootIdx = parentRefPath.indexOf('root:');
					const relative = rootIdx >= 0 ? parentRefPath.substring(rootIdx + 5) : '';
					const fullPath = `${relative}/${file.name}`.replace(/^\/+/, '');
					const parentPath = relative.replace(/^\/+/, '') || '';
					const spFields = file.listItem?.fields ?? {};

					results.push({
						json: {
							name: file.name,
							fullPath,
							size: file.size,
							createdDateTime: file.createdDateTime ?? '',
							lastModifiedDateTime: file.lastModifiedDateTime,
							itemId: file.id,
							// `libraryUrl` + `driveId` + `siteId` let downstream nodes (esp. SharePoint Library Downloader)
							// pick up the context directly via {{$json.libraryUrl}} / {{$json.itemId}} expressions.
							libraryUrl,
							driveId: drive.id,
							driveName: drive.name,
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
							graphDownloadPath: `/drives/${drive.id}/items/${file.id}/content`,
							sharePointColumns: spFields,
							...spFields,
						},
						pairedItem: { item: itemIndex },
					});
				}

				if (emitSummary) {
					results.push({
						json: {
							_summary: true,
							totalScanned: traversalResult.totalFound,
							matched: traversalResult.files.length,
							filteredOut: traversalResult.totalFound - traversalResult.files.length,
							foldersTraversed: traversalResult.foldersTraversed,
							maxFilesReached: traversalResult.maxFilesReached,
							libraryUrl,
							folderPath: effectiveFolderPath || '(library root)',
							activeFilterCount,
						},
						pairedItem: { item: itemIndex },
					});
				}
			} catch (error: unknown) {
				if (error instanceof SharePointDownloaderError) {
					throw new NodeOperationError(this.getNode(), error.message, {
						itemIndex,
						description: error.context ? `Context: ${JSON.stringify(error.context)}` : undefined,
					});
				}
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
				if (error instanceof Error) {
					throw new NodeOperationError(this.getNode(), error.message, { itemIndex });
				}
				throw new NodeOperationError(this.getNode(), String(error), { itemIndex });
			}
		}

		return [results];
	}
}
