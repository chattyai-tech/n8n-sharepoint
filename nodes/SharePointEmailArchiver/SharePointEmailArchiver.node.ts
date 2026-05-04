/**
 * SharePoint Email Archiver — two operations in one node:
 *
 *   1. "Send & Archive" — compose email, send via Graph, archive sent copy to SharePoint.
 *      This is the recommended flow: one atomic operation, no message-ID tracking across nodes.
 *
 *   2. "Archive by ID" — given an existing Graph message ID, fetch MIME and upload to SharePoint.
 *      Useful when the email was sent by another process and you only know its ID.
 *
 * Both operations reuse the same archive target (SharePoint library + folder) and credential.
 */

import {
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
	SharePointCredentialType,
	GraphDrive,
} from '../../src/graphClient';
import {
	archiveEmail,
	getMailMessageMime,
	createDraftMessage,
	addAttachmentToDraft,
	sendDraftMessage,
	findSentMessage,
	SendMessageRecipient,
	SendMessageAttachment,
} from '../../src/emailArchiver';
import { parseMsgFile, buildForwardBody } from '../../src/msgParser';
import {
	EMAIL_ACTIVITY_LOG_SCHEMA,
	ensureListOnSite,
	appendListItem,
	ResolvedListTarget,
} from '../../src/sharePointListLogger';

/**
 * Parse recipients from the UI field. Accepts any of:
 *   - string: "a@x.com, b@y.com"   → split on comma/semicolon/newline
 *   - array: ["a@x.com", { address: "b@y.com", name: "B" }, { emailAddress: { address: "c@z.com" } }]
 *   - single recipient object
 *   - null / undefined / empty → []
 */
function parseRecipients(raw: unknown): SendMessageRecipient[] {
	if (raw === null || raw === undefined || raw === '') return [];

	// Array input — coerce each element
	if (Array.isArray(raw)) {
		const out: SendMessageRecipient[] = [];
		for (const el of raw) {
			out.push(...parseRecipients(el));
		}
		return out;
	}

	// Object input — common Graph / n8n shapes
	if (typeof raw === 'object') {
		const obj = raw as Record<string, unknown>;
		const nested = obj.emailAddress as Record<string, unknown> | undefined;
		let addr: string = '';
		if (typeof obj.address === 'string') addr = obj.address;
		else if (typeof obj.email === 'string') addr = obj.email;
		else if (nested && typeof nested.address === 'string') addr = nested.address;
		if (!addr) return [];
		let name: string | undefined;
		if (typeof obj.name === 'string' && obj.name) name = obj.name;
		else if (nested && typeof nested.name === 'string') name = nested.name;
		return [{ address: addr, ...(name ? { name } : {}) }];
	}

	// String input (or anything coerce-able to string)
	const str = String(raw);
	return str
		.split(/[,;\n]/)
		.map(s => s.trim())
		.filter(Boolean)
		.map(address => ({ address }));
}

export class SharePointEmailArchiver implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'SharePoint Email Archiver',
		name: 'sharePointEmailArchiver',
		icon: 'file:sharepoint.svg',
		group: ['transform'],
		version: 2,
		subtitle: '={{ $parameter["operation"] === "sendAndArchive" ? "send & archive" : "archive by ID" }}',
		description:
			'Send an email via Microsoft Graph and archive the sent copy to SharePoint (or archive an existing email by its Graph message ID).',
		defaults: {
			name: 'SharePoint Email Archiver',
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
			// ---- Operation ----
			{
				displayName: 'Operation',
				name: 'operation',
				type: 'options',
				noDataExpression: true,
				options: [
					{
						name: 'Send & Archive',
						value: 'sendAndArchive',
						description: 'Compose an email, send it via Graph, and archive the sent copy to SharePoint (recommended)',
					},
					{
						name: 'Forward MSG & Archive',
						value: 'forwardMsgAndArchive',
						description: 'Take an Outlook .msg file (binary input), forward it to new recipients with all original attachments preserved, and archive the sent copy to SharePoint',
					},
					{
						name: 'Archive Existing Email by ID',
						value: 'archiveById',
						description: 'Fetch an existing email from a Microsoft 365 mailbox by its Graph message ID and upload it to SharePoint',
					},
				],
				default: 'sendAndArchive',
			},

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

			// ---- Mailbox (shared) ----
			{
				displayName: 'From Mailbox',
				name: 'userId',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'sender@contoso.com  (or "me" for OAuth2)',
				description:
					'The mailbox used as sender (Send & Archive) or the mailbox that holds the message (Archive by ID). Use the user principal name (email) or object ID. For OAuth2 delegated auth you can use "me".',
			},

			// ==========================================================
			// === Send & Archive fields ================================
			// ==========================================================
			{
				displayName: 'To',
				name: 'to',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'client@example.com, other@example.com',
				description: 'Recipient email addresses. Accepts: comma/semicolon-separated string, n8n array expression, or single address.',
				displayOptions: { show: { operation: ['sendAndArchive', 'forwardMsgAndArchive'] } },
			},
			{
				displayName: 'CC',
				name: 'cc',
				type: 'string',
				default: '',
				placeholder: 'manager@contoso.com',
				description: 'CC recipients, comma-separated. Leave empty for none.',
				displayOptions: { show: { operation: ['sendAndArchive', 'forwardMsgAndArchive'] } },
			},
			{
				displayName: 'BCC',
				name: 'bcc',
				type: 'string',
				default: '',
				description: 'BCC recipients, comma-separated. Leave empty for none.',
				displayOptions: { show: { operation: ['sendAndArchive', 'forwardMsgAndArchive'] } },
			},
			{
				displayName: 'Subject',
				name: 'subject',
				type: 'string',
				default: '',
				required: true,
				displayOptions: { show: { operation: ['sendAndArchive'] } },
			},
			{
				displayName: 'Body Content Type',
				name: 'bodyContentType',
				type: 'options',
				options: [
					{ name: 'HTML', value: 'HTML' },
					{ name: 'Plain Text', value: 'Text' },
				],
				default: 'HTML',
				displayOptions: { show: { operation: ['sendAndArchive'] } },
			},
			{
				displayName: 'Body',
				name: 'body',
				type: 'string',
				typeOptions: { rows: 8 },
				default: '',
				required: true,
				placeholder: '<p>Dear client,</p><p>Please find attached…</p>',
				description: 'The email body. HTML or plain text per Content Type above.',
				displayOptions: { show: { operation: ['sendAndArchive'] } },
			},
			{
				displayName: 'Attachment Binary Properties',
				name: 'attachmentProperties',
				type: 'string',
				default: '',
				placeholder: 'data, attachment1, invoice_pdf',
				description:
					'Comma-separated names of binary properties on the input item to attach. Leave empty for no attachments. Each binary becomes one attachment (max 3 MB per file — use an Upload Session flow for larger).',
				displayOptions: { show: { operation: ['sendAndArchive'] } },
			},
			// ==========================================================
			// === Forward MSG & Archive fields =========================
			// ==========================================================
			{
				displayName: 'MSG Binary Property',
				name: 'msgBinaryProperty',
				type: 'string',
				default: 'data',
				required: true,
				placeholder: 'data',
				description:
					'Name of the binary property on the input item that holds the .msg file. If chaining after SharePoint Library Downloader, leave as "data" (its default output name).',
				displayOptions: { show: { operation: ['forwardMsgAndArchive'] } },
			},
			{
				displayName: 'Forward Subject Prefix',
				name: 'forwardSubjectPrefix',
				type: 'string',
				default: 'FW: ',
				placeholder: 'FW: ',
				description: 'Prefix prepended to the original subject. Common: "FW: ", "Fwd: ", or empty to keep original subject.',
				displayOptions: { show: { operation: ['forwardMsgAndArchive'] } },
			},
			{
				displayName: 'Forward Subject Suffix',
				name: 'forwardSubjectSuffix',
				type: 'string',
				default: '',
				placeholder: ' - 12345678',
				description: 'Suffix appended to the original subject, after the prefix and original subject. For example: " - 12345678".',
				displayOptions: { show: { operation: ['forwardMsgAndArchive'] } },
			},
			{
				displayName: 'Intro Message',
				name: 'forwardIntro',
				type: 'string',
				typeOptions: { rows: 4 },
				default: '',
				placeholder: 'Hi,\nForwarding the payment request below.\n\nRegards.',
				description: 'Optional text added at the TOP of the forwarded body, above the original message. Leave empty for a clean forward.',
				displayOptions: { show: { operation: ['forwardMsgAndArchive'] } },
			},
			{
				displayName: 'Forward Body Content Type',
				name: 'forwardBodyContentType',
				type: 'options',
				options: [
					{ name: 'HTML', value: 'HTML' },
					{ name: 'Plain Text', value: 'Text' },
				],
				default: 'HTML',
				description: 'HTML preserves the original message formatting. Plain Text strips formatting.',
				displayOptions: { show: { operation: ['forwardMsgAndArchive'] } },
			},
			{
				displayName: 'Extra Attachment Binary Properties',
				name: 'extraAttachmentProperties',
				type: 'string',
				default: '',
				placeholder: 'extraFile1, extraFile2',
				description:
					'Optional ADDITIONAL files to attach on top of the original .msg attachments. Comma-separated binary property names. Leave empty to forward only the original attachments.',
				displayOptions: { show: { operation: ['forwardMsgAndArchive'] } },
			},

			{
				displayName: 'Send Options',
				name: 'sendOptions',
				type: 'collection',
				placeholder: 'Add Option',
				default: {},
				displayOptions: { show: { operation: ['sendAndArchive', 'forwardMsgAndArchive'] } },
				options: [
					{
						displayName: 'Importance',
						name: 'importance',
						type: 'options',
						options: [
							{ name: 'Normal', value: 'normal' },
							{ name: 'High', value: 'high' },
							{ name: 'Low', value: 'low' },
						],
						default: 'normal',
					},
					{
						displayName: 'Request Read Receipt',
						name: 'requestReadReceipt',
						type: 'boolean',
						default: false,
					},
					{
						displayName: 'Wait For Send Confirmation',
						name: 'waitForSent',
						type: 'boolean',
						default: true,
						description:
							'Whether to wait until Graph confirms the message is in Sent Items (recommended — ensures MIME is available for archiving).',
					},
				],
			},

			// ==========================================================
			// === Archive by ID fields =================================
			// ==========================================================
			{
				displayName: 'Message ID',
				name: 'messageId',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'AAMkAGE1M2IyN...',
				description: 'Microsoft Graph message ID to archive',
				displayOptions: { show: { operation: ['archiveById'] } },
			},

			// ==========================================================
			// === SharePoint target (shared) ===========================
			// ==========================================================
			{
				displayName: 'SharePoint Library URL',
				name: 'libraryUrl',
				type: 'string',
				default: '',
				required: true,
				placeholder: 'https://contoso.sharepoint.com/sites/Policies/Shared%20Documents',
				description: 'Full URL of the SharePoint document library where the email should be archived',
			},
			{
				displayName: 'Target Folder Path',
				name: 'targetFolderPath',
				type: 'string',
				default: '',
				placeholder: 'Policies/ABC123/Emails',
				description:
					'Folder to upload the .eml into, RELATIVE TO THE LIBRARY ROOT. If set, this overrides any subfolder already present in the Library URL (so you can paste a full SP folder URL and just use that — OR paste the library URL and specify the path here). If empty, falls back to the subfolder from Library URL, or the library root. Missing folders are created automatically.',
			},
			{
				displayName: 'File Name',
				name: 'fileName',
				type: 'string',
				default: '',
				placeholder: '(auto: {sentDate}_{subject}.eml)',
				description:
					'Custom name for the .eml file (without path). Leave empty to auto-generate from subject + sent date. The .eml extension is added automatically.',
			},

			// ---- SharePoint Metadata (column values applied to the archived file) ----
			{
				displayName: 'SharePoint Metadata',
				name: 'metadataFields',
				placeholder: 'Add Field',
				type: 'fixedCollection',
				typeOptions: { multipleValues: true },
				default: {},
				description:
					'Column values to set on the archived file in SharePoint. Use the column INTERNAL name (not the display name). Values support n8n expressions and are sent via PATCH /drives/{drive}/items/{item}/listItem/fields.',
				options: [
					{
						name: 'fields',
						displayName: 'Field',
						values: [
							{
								displayName: 'Column Internal Name',
								name: 'name',
								type: 'string',
								default: '',
								placeholder: 'PolicyNumber',
								description: 'Internal name of the SharePoint column. For Hebrew/special-character columns this is the encoded form (e.g. "_x05de__x05e1__x05de__x05da_").',
							},
							{
								displayName: 'Value',
								name: 'value',
								type: 'string',
								default: '',
								description: 'Value to write. Strings, numbers, booleans, and ISO dates are sent as-is. Use an expression to pass a JSON-stringified array/object for lookup or multi-choice columns.',
							},
						],
					},
				],
			},

			// ---- Activity Log (writes one row per email to a SharePoint list) ----
			{
				displayName: 'Activity Log',
				name: 'activityLog',
				type: 'collection',
				placeholder: 'Add Option',
				default: {},
				description:
					'Write one row per email (sent OR failed) to a SharePoint list, so you can see all activity over time. Failures here NEVER fail the archive.',
				options: [
					{
						displayName: 'Enable Activity Log',
						name: 'enabled',
						type: 'boolean',
						default: false,
						description: 'Whether to append a row to the SharePoint activity-log list after each email',
					},
					{
						displayName: 'Site URL',
						name: 'siteUrl',
						type: 'string',
						default: 'https://howdeninsuranceltd.sharepoint.com/sites/HowdenBusinessFiles',
						placeholder: 'https://tenant.sharepoint.com/sites/SiteName',
						description: 'SharePoint site that hosts (or will host) the log list',
					},
					{
						displayName: 'List Name',
						name: 'listName',
						type: 'string',
						default: 'Email Activity Log',
						description: 'Display name of the SharePoint list (auto-created if missing when enabled)',
					},
					{
						displayName: 'Auto-Create List If Missing',
						name: 'autoCreate',
						type: 'boolean',
						default: true,
						description: 'Whether to automatically create the list with the standard schema on the first run',
					},
					{
						displayName: 'Extra Fields',
						name: 'extraFields',
						placeholder: 'Add Field',
						type: 'fixedCollection',
						typeOptions: { multipleValues: true },
						default: {},
						description: 'Optional extra column→value mappings written to the log row (use internal column names). Built-in columns are filled automatically.',
						options: [
							{
								name: 'fields',
								displayName: 'Field',
								values: [
									{ displayName: 'Column Internal Name', name: 'name', type: 'string', default: '' },
									{ displayName: 'Value', name: 'value', type: 'string', default: '' },
								],
							},
						],
					},
				],
			},

			// ---- Options ----
			{
				displayName: 'Archive Options',
				name: 'options',
				type: 'collection',
				placeholder: 'Add Option',
				default: {},
				options: [
					{
						displayName: 'Overwrite Existing File',
						name: 'overwrite',
						type: 'boolean',
						default: true,
						description: 'Whether to overwrite a file with the same name. If disabled, SharePoint appends a numeric suffix.',
					},
					{
						displayName: 'Include MIME in Output',
						name: 'includeMime',
						type: 'boolean',
						default: false,
						description: 'Whether to include the raw .eml bytes as binary data on the output item (named "eml")',
					},
					{
						displayName: 'Continue On Error',
						name: 'continueOnError',
						type: 'boolean',
						default: false,
						description: 'Whether to output an error item instead of failing the workflow if archiving fails',
					},
				],
			},
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const inputItems = this.getInputData();
		const results: INodeExecutionData[] = [];

		// Cache the resolved log list across items so we ensure-list only once per execution.
		let activityListCache: ResolvedListTarget | undefined;
		const runId = String(this.getExecutionId?.() ?? '');
		const workflowName = this.getWorkflow().name ?? '';
		const logger = this.logger;

		// Read activity-log config once (it's the same for every item).
		const activityLogCfg = this.getNodeParameter('activityLog', 0, {}) as {
			enabled?: boolean;
			siteUrl?: string;
			listName?: string;
			autoCreate?: boolean;
			extraFields?: { fields?: Array<{ name?: unknown; value?: unknown }> };
		};
		const activityLogEnabled = !!activityLogCfg.enabled
			&& !!activityLogCfg.siteUrl?.trim();

		// Helper: write one activity-log row. Never throws — logs and continues on failure.
		const writeActivityLog = async (
			client: N8nGraphClient | undefined,
			row: Record<string, unknown>,
		): Promise<void> => {
			if (!activityLogEnabled || !client) return;
			try {
				if (!activityListCache) {
					const schema = {
						...EMAIL_ACTIVITY_LOG_SCHEMA,
						displayName: (activityLogCfg.listName?.trim() || EMAIL_ACTIVITY_LOG_SCHEMA.displayName),
					};
					activityListCache = await ensureListOnSite(
						client,
						activityLogCfg.siteUrl!.trim(),
						schema,
						{ autoCreate: activityLogCfg.autoCreate !== false },
					);
					if (activityListCache.created) {
						logger.info(`[SP Email Archiver] Created activity log list "${activityListCache.listDisplayName}" on ${activityLogCfg.siteUrl}`);
					}
				}
				const extras: Record<string, unknown> = {};
				for (const f of activityLogCfg.extraFields?.fields ?? []) {
					const n = typeof f.name === 'string' ? f.name.trim() : '';
					if (!n) continue;
					extras[n] = f.value;
				}
				await appendListItem(client, activityListCache.site.id, activityListCache.listId, { ...row, ...extras });
			} catch (e) {
				logger.warn(`[SP Email Archiver] Activity-log write failed (non-fatal): ${(e as Error).message}`);
			}
		};

		for (let itemIndex = 0; itemIndex < inputItems.length; itemIndex++) {
			const itemStartedAt = Date.now();
			let clientRef: N8nGraphClient | undefined;
			try {
				const operation = this.getNodeParameter('operation', itemIndex, 'sendAndArchive') as string;
				const authType = this.getNodeParameter('authentication', itemIndex, 'clientCredentials') as string;
				const userId = (this.getNodeParameter('userId', itemIndex, '') as string).trim();
				const libraryUrl = (this.getNodeParameter('libraryUrl', itemIndex, '') as string).trim();
				const targetFolderPath = (this.getNodeParameter('targetFolderPath', itemIndex, '') as string).trim();
				const fileNameParam = (this.getNodeParameter('fileName', itemIndex, '') as string).trim();
				const optionsRaw = this.getNodeParameter('options', itemIndex, {}) as Record<string, unknown>;

				const overwrite = (optionsRaw.overwrite as boolean) ?? true;
				const includeMime = (optionsRaw.includeMime as boolean) ?? false;

				if (!userId) {
					throw new NodeOperationError(this.getNode(), 'From Mailbox is required.', { itemIndex });
				}
				if (!libraryUrl) {
					throw new NodeOperationError(this.getNode(), 'SharePoint Library URL is required.', { itemIndex });
				}

				const credType: SharePointCredentialType =
					authType === 'clientCredentials'
						? 'microsoftSharePointDownloaderClientCredentials'
						: 'microsoftSharePointDownloaderOAuth2';
				const client = new N8nGraphClient(this, itemIndex, credType);
				clientRef = client;

				// ----- Resolve SharePoint target (common) -----
				const parsed = parseSharePointUrl(libraryUrl);

				// Helper: try to match a library within a given site's drives
				const findDrive = (drives: GraphDrive[], libName: string): GraphDrive | undefined => {
					if (libName) {
						const lower = libName.toLowerCase();
						const byName = drives.find(d => d.name.toLowerCase() === lower);
						if (byName) return byName;
					}
					const lcUrl = libraryUrl.toLowerCase().replace(/\/+$/, '');
					return drives.find(d => {
						const dWeb = d.webUrl.toLowerCase().replace(/\/+$/, '');
						return lcUrl.startsWith(dWeb) || dWeb.startsWith(lcUrl);
					});
				};

				let site = await resolveSite(client, parsed.hostname, parsed.sitePath);
				let drives = await listDrives(client, site.id);
				let drive = findDrive(drives, parsed.libraryName);
				let effectiveLibraryName = parsed.libraryName;
				let effectiveFolderPath = parsed.folderPath;

				// Subsite fallback: if no drive matched on parent site AND the URL has segments
				// after the site path, try treating the first segment as a subsite and the SECOND
				// segment as the library. e.g. /sites/Parent/SubSite/LibraryName/folder/...
				if (!drive && parsed.libraryName) {
					try {
						const subsiteSitePath = `${parsed.sitePath}/${parsed.libraryName}`;
						this.logger.debug(`[SP Email Archiver] Trying subsite fallback: ${subsiteSitePath}`);
						const subsite = await resolveSite(client, parsed.hostname, subsiteSitePath);
						const subsiteDrives = await listDrives(client, subsite.id);

						// In subsite mode, the NEXT URL segment is the library name
						const folderSegments = (parsed.folderPath ?? '').split('/').filter(Boolean);
						const subLibraryName = folderSegments[0] ?? '';
						const remainingFolder = folderSegments.slice(1).join('/');

						const subDrive = findDrive(subsiteDrives, subLibraryName);
						if (subDrive) {
							site = subsite;
							drives = subsiteDrives;
							drive = subDrive;
							effectiveLibraryName = subLibraryName;
							effectiveFolderPath = remainingFolder;
							this.logger.info(
								`[SP Email Archiver] Resolved via subsite: "${subsiteSitePath}" → library "${subDrive.name}"`,
							);
						}
					} catch (e) {
						this.logger.debug(`[SP Email Archiver] Subsite fallback failed: ${(e as Error).message}`);
					}
				}

				if (!drive) {
					const available = drives.map(d => `  • "${d.name}" → ${d.webUrl}`).join('\n');
					throw new NodeOperationError(
						this.getNode(),
						`No SharePoint library matched "${libraryUrl}" on site ${site.displayName || parsed.sitePath}.\n\n` +
						`Available libraries on this site:\n${available || '  (none)'}\n\n` +
						`Tip: Use the webUrl of one of the libraries above as your Library URL (copy-paste from SharePoint browser address bar). ` +
						`If the library is in a subsite, make sure the subsite exists and the service account has access.`,
						{ itemIndex },
					);
				}

				this.logger.debug(
					`[SP Email Archiver] Resolved library: name="${drive.name}" id=${drive.id} webUrl=${drive.webUrl} libName="${effectiveLibraryName}" urlFolder="${effectiveFolderPath}"`,
				);

				// Path composition rules (prevents double-concat bugs):
				//   - If the user explicitly filled in "Target Folder Path", treat it as the absolute path
				//     from library root. Do NOT append it to the folder extracted from the URL.
				//   - If "Target Folder Path" is empty, fall back to the folder portion of the URL.
				//   - Leading/trailing slashes are trimmed.
				const normalizedTarget = targetFolderPath.replace(/^\/+|\/+$/g, '');
				const normalizedUrlFolder = (effectiveFolderPath ?? '').replace(/^\/+|\/+$/g, '');
				const effectiveFolder = normalizedTarget || normalizedUrlFolder;

				this.logger.debug(
					`[SP Email Archiver] Path resolution — urlFolder="${normalizedUrlFolder}" targetFolder="${normalizedTarget}" → effective="${effectiveFolder}"`,
				);

				let messageId: string;
				let sendInfo: Record<string, unknown> | undefined;

				// ==========================================================
				// === SEND & ARCHIVE ========================================
				// ==========================================================
				if (operation === 'sendAndArchive') {
					const to = this.getNodeParameter('to', itemIndex, '') as unknown;
					const cc = this.getNodeParameter('cc', itemIndex, '') as unknown;
					const bcc = this.getNodeParameter('bcc', itemIndex, '') as unknown;
					const subject = (this.getNodeParameter('subject', itemIndex, '') as string).trim();
					const body = this.getNodeParameter('body', itemIndex, '') as string;
					const bodyContentType = this.getNodeParameter('bodyContentType', itemIndex, 'HTML') as 'HTML' | 'Text';
					const attachmentPropsRaw = this.getNodeParameter('attachmentProperties', itemIndex, '') as unknown;
					const sendOpts = this.getNodeParameter('sendOptions', itemIndex, {}) as Record<string, unknown>;

					const toList = parseRecipients(to);
					if (toList.length === 0) {
						throw new NodeOperationError(this.getNode(), 'At least one "To" recipient is required.', { itemIndex });
					}
					if (!subject) {
						throw new NodeOperationError(this.getNode(), 'Subject is required.', { itemIndex });
					}

					// Gather attachments from binary properties.
					// Accept: string ("data, file1"), array (["data","file1"]), or empty/null/undefined.
					const attachments: SendMessageAttachment[] = [];
					let propNames: string[] = [];
					if (Array.isArray(attachmentPropsRaw)) {
						propNames = attachmentPropsRaw
							.map(v => (typeof v === 'string' ? v : v == null ? '' : String(v)))
							.flatMap(s => s.split(/[,;\n]/))
							.map(s => s.trim())
							.filter(Boolean);
					} else if (attachmentPropsRaw != null && attachmentPropsRaw !== '') {
						propNames = String(attachmentPropsRaw)
							.split(/[,;\n]/)
							.map(s => s.trim())
							.filter(Boolean);
					}
					for (const propName of propNames) {
						const bin = inputItems[itemIndex].binary?.[propName];
						if (!bin) {
							throw new NodeOperationError(
								this.getNode(),
								`Attachment binary property "${propName}" not found on input item.`,
								{ itemIndex },
							);
						}
						const buf = await this.helpers.getBinaryDataBuffer(itemIndex, propName);
						attachments.push({
							fileName: bin.fileName ?? propName,
							contentType: bin.mimeType ?? 'application/octet-stream',
							contentBytes: buf,
						});
					}

					this.logger.info(
						`[SP Email Archiver] Send & Archive — from=${userId} to=${toList.map(r => r.address).join(',')} subj="${subject}" attachments=${attachments.length}`,
					);

					// Step 1: create draft
					const draft = await createDraftMessage(client, {
						userId,
						subject,
						body,
						bodyContentType,
						toRecipients: toList,
						ccRecipients: parseRecipients(cc),
						bccRecipients: parseRecipients(bcc),
						importance: sendOpts.importance as 'low' | 'normal' | 'high' | undefined,
						requestReadReceipt: (sendOpts.requestReadReceipt as boolean) ?? false,
					});
					messageId = draft.id;
					const draftConversationId = draft.conversationId;
					const draftInternetMessageId = draft.internetMessageId;
					this.logger.debug(
						`[SP Email Archiver] Draft created id=${messageId} conversationId=${draftConversationId} internetMessageId=${draftInternetMessageId}`,
					);

					// Step 2: attach files (if any)
					for (const att of attachments) {
						await addAttachmentToDraft(client, userId, messageId, att);
						this.logger.debug(`[SP Email Archiver] Attached "${att.fileName}" (${att.contentBytes.length} bytes)`);
					}

					// Step 3: send
					await sendDraftMessage(client, userId, messageId);
					this.logger.info(`[SP Email Archiver] Email sent (id=${messageId})`);

					// Step 4: find the sent message in SentItems (its id may differ from the draft id
					// in some Exchange configurations — Drafts → SentItems move can re-id the message).
					// We always do this (unless explicitly disabled) because archiving needs a working id.
					if ((sendOpts.waitForSent as boolean) !== false) {
						const sentId = await findSentMessage(
							client,
							userId,
							messageId,
							draftConversationId,
							20,
							1500,
							draftInternetMessageId,
							this.logger,
						);
						if (sentId !== messageId) {
							this.logger.info(
								`[SP Email Archiver] Post-send id changed: draft=${messageId} → sent=${sentId}`,
							);
							messageId = sentId;
						}
					}

					sendInfo = {
						to: toList.map(r => r.address),
						cc: parseRecipients(cc).map(r => r.address),
						bcc: parseRecipients(bcc).map(r => r.address),
						subject,
						attachmentCount: attachments.length,
					};
				} else if (operation === 'forwardMsgAndArchive') {
					// ==========================================================
					// === FORWARD MSG & ARCHIVE =================================
					// Reads a .msg binary, parses it, composes a forward email
					// (original attachments + optional extras), then reuses the
					// same draft→send→find→archive pipeline as Send & Archive.
					// ==========================================================
					const to = this.getNodeParameter('to', itemIndex, '') as unknown;
					const cc = this.getNodeParameter('cc', itemIndex, '') as unknown;
					const bcc = this.getNodeParameter('bcc', itemIndex, '') as unknown;
					const msgBinaryProperty = (this.getNodeParameter('msgBinaryProperty', itemIndex, 'data') as string).trim() || 'data';
					const subjectPrefix = this.getNodeParameter('forwardSubjectPrefix', itemIndex, 'FW: ') as string;
					const subjectSuffix = this.getNodeParameter('forwardSubjectSuffix', itemIndex, '') as string;
					const intro = this.getNodeParameter('forwardIntro', itemIndex, '') as string;
					const fwdContentType = this.getNodeParameter('forwardBodyContentType', itemIndex, 'HTML') as 'HTML' | 'Text';
					const extraAttachRaw = this.getNodeParameter('extraAttachmentProperties', itemIndex, '') as unknown;
					const sendOpts = this.getNodeParameter('sendOptions', itemIndex, {}) as Record<string, unknown>;

					const toList = parseRecipients(to);
					if (toList.length === 0) {
						throw new NodeOperationError(this.getNode(), 'At least one "To" recipient is required.', { itemIndex });
					}

					// Pull the .msg binary from the input item
					const msgBin = inputItems[itemIndex].binary?.[msgBinaryProperty];
					if (!msgBin) {
						const available = Object.keys(inputItems[itemIndex].binary ?? {}).join(', ') || '(none)';
						throw new NodeOperationError(
							this.getNode(),
							`MSG binary property "${msgBinaryProperty}" not found on input item. Available binaries: ${available}`,
							{ itemIndex },
						);
					}
					const msgBuf = await this.helpers.getBinaryDataBuffer(itemIndex, msgBinaryProperty);

					// Parse the .msg
					let parsed;
					try {
						parsed = parseMsgFile(msgBuf);
					} catch (e) {
						throw new NodeOperationError(
							this.getNode(),
							`Failed to parse .msg file from binary "${msgBinaryProperty}": ${(e as Error).message}. ` +
							`Ensure the binary is a valid Outlook .msg file (downloaded as-is from SharePoint).`,
							{ itemIndex },
						);
					}

					this.logger.info(
						`[SP Email Archiver] Forward MSG — origSubject="${parsed.subject}" origSender=${parsed.senderEmail ?? '?'} origAttachments=${parsed.attachments.length} embeddedMsgs=${parsed.embeddedMsgCount}`,
					);

					// Build the forwarded subject + body
					const fwdSubject = (subjectPrefix ?? '') + (parsed.subject || '(no subject)') + (subjectSuffix ?? '');
					const fwdBody = buildForwardBody(parsed, intro, fwdContentType);

					// Collect attachments: original .msg attachments first, then extras
					const attachments: SendMessageAttachment[] = parsed.attachments.map(a => ({
						fileName: a.fileName,
						contentType: undefined, // let Graph detect from filename
						contentBytes: a.contentBytes,
					}));

					// Optional extra attachments from input binaries
					let extraNames: string[] = [];
					if (Array.isArray(extraAttachRaw)) {
						extraNames = extraAttachRaw
							.map(v => (typeof v === 'string' ? v : v == null ? '' : String(v)))
							.flatMap(s => s.split(/[,;\n]/))
							.map(s => s.trim())
							.filter(Boolean);
					} else if (extraAttachRaw != null && extraAttachRaw !== '') {
						extraNames = String(extraAttachRaw)
							.split(/[,;\n]/)
							.map(s => s.trim())
							.filter(Boolean);
					}
					for (const name of extraNames) {
						if (name === msgBinaryProperty) continue; // never re-attach the .msg itself
						const bin = inputItems[itemIndex].binary?.[name];
						if (!bin) {
							throw new NodeOperationError(
								this.getNode(),
								`Extra attachment binary "${name}" not found on input item.`,
								{ itemIndex },
							);
						}
						const buf = await this.helpers.getBinaryDataBuffer(itemIndex, name);
						attachments.push({
							fileName: bin.fileName ?? name,
							contentType: bin.mimeType ?? 'application/octet-stream',
							contentBytes: buf,
						});
					}

					this.logger.info(
						`[SP Email Archiver] Forward — from=${userId} to=${toList.map(r => r.address).join(',')} subj="${fwdSubject}" totalAttachments=${attachments.length}`,
					);

					// Create draft
					const draft = await createDraftMessage(client, {
						userId,
						subject: fwdSubject,
						body: fwdBody,
						bodyContentType: fwdContentType,
						toRecipients: toList,
						ccRecipients: parseRecipients(cc),
						bccRecipients: parseRecipients(bcc),
						importance: sendOpts.importance as 'low' | 'normal' | 'high' | undefined,
						requestReadReceipt: (sendOpts.requestReadReceipt as boolean) ?? false,
					});
					messageId = draft.id;
					const draftConversationId = draft.conversationId;
					const draftInternetMessageId = draft.internetMessageId;

					// Attach all files
					for (const att of attachments) {
						await addAttachmentToDraft(client, userId, messageId, att);
						this.logger.debug(`[SP Email Archiver] Attached "${att.fileName}" (${att.contentBytes.length} bytes)`);
					}

					// Send
					await sendDraftMessage(client, userId, messageId);
					this.logger.info(`[SP Email Archiver] Forward sent (draftId=${messageId})`);

					// Resolve post-send id (same logic as Send & Archive)
					if ((sendOpts.waitForSent as boolean) !== false) {
						const sentId = await findSentMessage(
							client,
							userId,
							messageId,
							draftConversationId,
							20,
							1500,
							draftInternetMessageId,
							this.logger,
						);
						if (sentId !== messageId) {
							this.logger.info(`[SP Email Archiver] Post-send id changed: ${messageId} → ${sentId}`);
							messageId = sentId;
						}
					}

					sendInfo = {
						to: toList.map(r => r.address),
						cc: parseRecipients(cc).map(r => r.address),
						bcc: parseRecipients(bcc).map(r => r.address),
						subject: fwdSubject,
						forwardedFrom: {
							subject: parsed.subject,
							sender: parsed.senderEmail,
							sentDateTime: parsed.sentDateTime,
							originalAttachmentCount: parsed.attachments.length,
							embeddedMsgCount: parsed.embeddedMsgCount,
						},
						attachmentCount: attachments.length,
					};
				} else {
					// ==========================================================
					// === ARCHIVE BY ID =========================================
					// ==========================================================
					messageId = (this.getNodeParameter('messageId', itemIndex, '') as string).trim();
					if (!messageId) {
						throw new NodeOperationError(this.getNode(), 'Message ID is required.', { itemIndex });
					}
				}

				// ----- Archive (common to both operations) -----
				this.logger.info(
					`[SP Email Archiver] Archiving message ${messageId} → ${drive.name}/${effectiveFolder || '(root)'}`,
				);

				const archiveResult = await archiveEmail(
					client,
					{
						userId,
						messageId,
						driveId: drive.id,
						targetFolderPath: effectiveFolder,
						fileName: fileNameParam,
						overwrite,
					},
					this.logger,
				);

				// ----- Apply SharePoint metadata (list-item column values) -----
				const metadataRaw = this.getNodeParameter('metadataFields', itemIndex, {}) as {
					fields?: Array<{ name?: unknown; value?: unknown }>;
				};
				const metadataFields: Record<string, unknown> = {};
				for (const entry of metadataRaw.fields ?? []) {
					const name = typeof entry.name === 'string' ? entry.name.trim() : '';
					if (!name) continue;
					let value: unknown = entry.value;
					// Try to parse JSON-looking strings (arrays/objects/numbers/booleans) — strings stay strings.
					if (typeof value === 'string') {
						const trimmed = value.trim();
						if (
							(trimmed.startsWith('{') && trimmed.endsWith('}')) ||
							(trimmed.startsWith('[') && trimmed.endsWith(']'))
						) {
							try {
								value = JSON.parse(trimmed);
							} catch {
								/* leave as string */
							}
						}
					}
					metadataFields[name] = value;
				}
				let metadataUpdate: { applied: boolean; fields: Record<string, unknown>; error?: string } | undefined;
				if (Object.keys(metadataFields).length > 0) {
					try {
						this.logger.info(
							`[SP Email Archiver] Updating list-item metadata on ${archiveResult.uploadedItemId} — ${Object.keys(metadataFields).length} field(s)`,
						);
						await client.request({
							method: 'PATCH',
							url: `/drives/${drive.id}/items/${archiveResult.uploadedItemId}/listItem/fields`,
							body: metadataFields,
							contentType: 'application/json',
						});
						metadataUpdate = { applied: true, fields: metadataFields };
					} catch (e) {
						const errMsg = (e as Error).message;
						this.logger.warn(`[SP Email Archiver] Metadata update failed: ${errMsg}`);
						metadataUpdate = { applied: false, fields: metadataFields, error: errMsg };
					}
				}

				const msg = archiveResult.message;
				const outputItem: INodeExecutionData = {
					json: {
						operation,
						messageId: msg.id,
						subject: msg.subject ?? '',
						from: msg.from?.emailAddress?.address ?? msg.sender?.emailAddress?.address ?? '',
						to: (msg.toRecipients ?? []).map(r => r.emailAddress?.address).filter(Boolean),
						cc: (msg.ccRecipients ?? []).map(r => r.emailAddress?.address).filter(Boolean),
						sentDateTime: msg.sentDateTime ?? '',
						receivedDateTime: msg.receivedDateTime ?? '',
						hasAttachments: !!msg.hasAttachments,
						internetMessageId: msg.internetMessageId ?? '',
						webLink: msg.webLink ?? '',
						...(sendInfo ? { send: sendInfo } : {}),
						...(metadataUpdate ? { metadataUpdate } : {}),
						archive: {
							fileName: archiveResult.fileName,
							itemId: archiveResult.uploadedItemId,
							webUrl: archiveResult.uploadedItemWebUrl,
							path: archiveResult.uploadedPath,
							size: archiveResult.uploadedSize,
							driveId: drive.id,
							driveName: drive.name,
							siteId: site.id,
						},
					},
					pairedItem: { item: itemIndex },
				};

				if (includeMime) {
					const mime = await getMailMessageMime(client, userId, messageId);
					outputItem.binary = {
						eml: await this.helpers.prepareBinaryData(mime, archiveResult.fileName, 'message/rfc822'),
					};
				}

				results.push(outputItem);
				this.logger.info(
					`[SP Email Archiver] Done — uploaded ${archiveResult.uploadedSize} bytes → ${archiveResult.uploadedPath}`,
				);

				// ----- Activity-log row (non-fatal) -----
				const sendInfoForLog = sendInfo ?? {};
				const sourceFilename = (inputItems[itemIndex].json as Record<string, unknown> | undefined)?.sourceFilename
					?? (inputItems[itemIndex].json as Record<string, unknown> | undefined)?.name;
				const sourceFileUrl = (inputItems[itemIndex].json as Record<string, unknown> | undefined)?.sourceFileUrl
					?? (inputItems[itemIndex].json as Record<string, unknown> | undefined)?.webUrl;
				const language = (inputItems[itemIndex].json as Record<string, unknown> | undefined)?.language;
				await writeActivityLog(client, {
					Title: String((sendInfoForLog as Record<string, unknown>).subject ?? msg.subject ?? '(no subject)').slice(0, 250),
					RunId: runId,
					RunAtUtc: new Date().toISOString(),
					Workflow: workflowName,
					Status: 'Sent',
					FromMailbox: userId,
					ToRecipients: Array.isArray((sendInfoForLog as Record<string, unknown>).to)
						? ((sendInfoForLog as Record<string, unknown>).to as string[]).join('; ')
						: '',
					Cc: Array.isArray((sendInfoForLog as Record<string, unknown>).cc)
						? ((sendInfoForLog as Record<string, unknown>).cc as string[]).join('; ')
						: '',
					Bcc: Array.isArray((sendInfoForLog as Record<string, unknown>).bcc)
						? ((sendInfoForLog as Record<string, unknown>).bcc as string[]).join('; ')
						: '',
					Subject: String((sendInfoForLog as Record<string, unknown>).subject ?? msg.subject ?? ''),
					LanguageUsed: typeof language === 'string' ? language : '',
					SourceMsgFile: typeof sourceFilename === 'string' ? sourceFilename : '',
					SourceMsgUrl: typeof sourceFileUrl === 'string' ? { Url: sourceFileUrl, Description: 'Source MSG' } : '',
					ArchiveItemId: archiveResult.uploadedItemId,
					ArchiveUrl: archiveResult.uploadedItemWebUrl
						? { Url: archiveResult.uploadedItemWebUrl, Description: 'Archived .eml' }
						: '',
					AttachmentCount: ((sendInfoForLog as Record<string, unknown>).attachmentCount as number) ?? 0,
					DurationMs: Date.now() - itemStartedAt,
				});
			} catch (error) {
				const opts = this.getNodeParameter('options', itemIndex, {}) as Record<string, unknown>;
				const continueOnError = (opts.continueOnError as boolean) ?? false;
				const errMessage = (error as Error).message;

				// ----- Activity-log row for failure (non-fatal) -----
				let userIdForLog = '';
				let toForLog = '';
				let subjectForLog = '';
				try { userIdForLog = (this.getNodeParameter('userId', itemIndex, '') as string).trim(); } catch { /* ignore */ }
				try {
					const toRaw = this.getNodeParameter('to', itemIndex, '') as unknown;
					toForLog = parseRecipients(toRaw).map(r => r.address).join('; ');
				} catch { /* ignore */ }
				try {
					subjectForLog = (this.getNodeParameter('subject', itemIndex, '') as string)
						|| (this.getNodeParameter('forwardSubjectPrefix', itemIndex, '') as string);
				} catch { /* ignore */ }
				await writeActivityLog(clientRef, {
					Title: (subjectForLog || 'Email send failed').slice(0, 250),
					RunId: runId,
					RunAtUtc: new Date().toISOString(),
					Workflow: workflowName,
					Status: 'Failed',
					ErrorMessage: errMessage,
					FromMailbox: userIdForLog,
					ToRecipients: toForLog,
					Subject: subjectForLog,
					DurationMs: Date.now() - itemStartedAt,
				});

				if (continueOnError || this.continueOnFail()) {
					results.push({
						json: {
							error: errMessage,
							operation: this.getNodeParameter('operation', itemIndex, ''),
						},
						pairedItem: { item: itemIndex },
					});
					continue;
				}
				if (error instanceof NodeOperationError) throw error;
				throw new NodeOperationError(this.getNode(), errMessage, { itemIndex });
			}
		}

		return [results];
	}
}
