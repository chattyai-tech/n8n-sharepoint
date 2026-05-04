/**
 * SharePoint List Append — generic node to append a single row to a SharePoint list.
 *
 * Use cases:
 *   - Run-summary rows (after Build Results Report)
 *   - Audit / activity logging from any workflow step
 *   - Simple "append-only" tables (counts, errors, events)
 *
 * The list can be auto-created with a custom column schema on first use, so the user
 * doesn't have to set it up manually.
 */

import {
	IExecuteFunctions,
	INodeExecutionData,
	INodeType,
	INodeTypeDescription,
	NodeOperationError,
} from 'n8n-workflow';

import {
	N8nGraphClient,
	SharePointCredentialType,
} from '../../src/graphClient';
import {
	ensureListOnSite,
	appendListItem,
	ListColumnSpec,
	SharePointListSchema,
} from '../../src/sharePointListLogger';

export class SharePointListAppend implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'SharePoint List Append',
		name: 'sharePointListAppend',
		icon: 'file:sharepoint.svg',
		group: ['transform'],
		version: 1,
		subtitle: '={{ "append → " + $parameter["listName"] }}',
		description: 'Append a single row to a SharePoint list. Optionally auto-creates the list with a column schema.',
		defaults: { name: 'SharePoint List Append' },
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
			{
				displayName: 'Site URL',
				name: 'siteUrl',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'https://tenant.sharepoint.com/sites/SiteName',
				description: 'SharePoint site that hosts (or will host) the list',
			},
			{
				displayName: 'List Name',
				name: 'listName',
				type: 'string',
				default: '',
				required: true,
				description: 'Display name of the SharePoint list',
			},
			{
				displayName: 'Auto-Create List If Missing',
				name: 'autoCreate',
				type: 'boolean',
				default: false,
				description: 'Whether to automatically create the list with the schema below if it does not exist',
			},
			{
				displayName: 'Auto-Create Schema (JSON)',
				name: 'autoCreateSchema',
				type: 'string',
				typeOptions: { rows: 6 },
				default: '[\n  { "name": "Title", "text": {} }\n]',
				description: 'JSON array of Microsoft Graph column-definitions (e.g. [{"name":"RunId","text":{}},{"name":"Count","number":{"decimalPlaces":"none"}}]). Used only when Auto-Create is on.',
				displayOptions: { show: { autoCreate: [true] } },
			},
			{
				displayName: 'Fields',
				name: 'fields',
				placeholder: 'Add Field',
				type: 'fixedCollection',
				typeOptions: { multipleValues: true },
				default: {},
				description: 'Column → value pairs to write. Use the column INTERNAL name. Values support n8n expressions; strings shaped like JSON ({...}/[...]) are auto-parsed (useful for hyperlink columns: {"Url":"...","Description":"..."}).',
				options: [
					{
						name: 'entries',
						displayName: 'Field',
						values: [
							{ displayName: 'Column Internal Name', name: 'name', type: 'string', default: '' },
							{ displayName: 'Value', name: 'value', type: 'string', default: '' },
						],
					},
				],
			},
			{
				displayName: 'Continue On Error',
				name: 'continueOnError',
				type: 'boolean',
				default: false,
				description: 'Whether to output an error item instead of failing the workflow if the append fails',
			},
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const inputItems = this.getInputData();
		const results: INodeExecutionData[] = [];

		for (let itemIndex = 0; itemIndex < inputItems.length; itemIndex++) {
			try {
				const authType = this.getNodeParameter('authentication', itemIndex, 'clientCredentials') as string;
				const siteUrl = (this.getNodeParameter('siteUrl', itemIndex, '') as string).trim();
				const listName = (this.getNodeParameter('listName', itemIndex, '') as string).trim();
				const autoCreate = this.getNodeParameter('autoCreate', itemIndex, false) as boolean;
				const autoCreateSchemaRaw = autoCreate
					? (this.getNodeParameter('autoCreateSchema', itemIndex, '[]') as string)
					: '[]';
				const fieldsRaw = this.getNodeParameter('fields', itemIndex, {}) as {
					entries?: Array<{ name?: unknown; value?: unknown }>;
				};

				if (!siteUrl) throw new NodeOperationError(this.getNode(), 'Site URL is required.', { itemIndex });
				if (!listName) throw new NodeOperationError(this.getNode(), 'List Name is required.', { itemIndex });

				let columns: ListColumnSpec[] = [];
				if (autoCreate) {
					try {
						const parsedCols = JSON.parse(autoCreateSchemaRaw);
						if (!Array.isArray(parsedCols)) {
							throw new Error('Schema JSON must be an array');
						}
						columns = parsedCols as ListColumnSpec[];
					} catch (e) {
						throw new NodeOperationError(
							this.getNode(),
							`Auto-Create Schema must be a JSON array of column definitions. Parse error: ${(e as Error).message}`,
							{ itemIndex },
						);
					}
				}

				const schema: SharePointListSchema = {
					displayName: listName,
					columns,
				};

				const credType: SharePointCredentialType = authType === 'clientCredentials'
					? 'microsoftSharePointDownloaderClientCredentials'
					: 'microsoftSharePointDownloaderOAuth2';
				const client = new N8nGraphClient(this, itemIndex, credType);

				const target = await ensureListOnSite(client, siteUrl, schema, { autoCreate });

				// Build fields object, parsing JSON-shaped values (hyperlink, choice, etc.)
				const fieldsObj: Record<string, unknown> = {};
				for (const e of fieldsRaw.entries ?? []) {
					const name = typeof e.name === 'string' ? e.name.trim() : '';
					if (!name) continue;
					let value: unknown = e.value;
					if (typeof value === 'string') {
						const trimmed = value.trim();
						if ((trimmed.startsWith('{') && trimmed.endsWith('}'))
							|| (trimmed.startsWith('[') && trimmed.endsWith(']'))) {
							try { value = JSON.parse(trimmed); } catch { /* keep as string */ }
						}
					}
					fieldsObj[name] = value;
				}

				const item = await appendListItem(client, target.site.id, target.listId, fieldsObj);

				results.push({
					json: {
						siteId: target.site.id,
						siteWebUrl: target.site.webUrl,
						listId: target.listId,
						listDisplayName: target.listDisplayName,
						listCreated: target.created,
						itemId: item.id,
						itemWebUrl: item.webUrl ?? '',
						fields: fieldsObj,
					},
					pairedItem: { item: itemIndex },
				});
			} catch (error) {
				const continueOnError = this.getNodeParameter('continueOnError', itemIndex, false) as boolean;
				if (continueOnError || this.continueOnFail()) {
					results.push({
						json: { error: (error as Error).message },
						pairedItem: { item: itemIndex },
					});
					continue;
				}
				if (error instanceof NodeOperationError) throw error;
				throw new NodeOperationError(this.getNode(), (error as Error).message, { itemIndex });
			}
		}

		return [results];
	}
}
