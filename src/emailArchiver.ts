/**
 * Email archiver — fetches an email from a Microsoft 365 mailbox (via Graph)
 * as raw MIME (.eml) and uploads it to a SharePoint folder.
 *
 * Graph endpoints used:
 *   GET  /users/{user}/messages/{id}                    — metadata (subject, from, to, etc.)
 *   GET  /users/{user}/messages/{id}/$value             — raw MIME (.eml)
 *   GET  /drives/{driveId}/root:/{folderPath}           — resolve folder item
 *   PUT  /drives/{driveId}/root:/{folderPath}/{name}:/content   — upload file (small)
 *   POST /drives/{driveId}/items/{parentId}:/{name}:/createUploadSession  — upload session (large)
 *
 * For files < 4 MB the simple PUT upload is used. For larger files we use upload sessions.
 */

import { IGraphClient } from './graphClient';

// Small-upload threshold: Graph's simple PUT supports up to 4 MB.
const SIMPLE_UPLOAD_MAX = 4 * 1024 * 1024;
const UPLOAD_CHUNK_SIZE = 3.2 * 1024 * 1024; // must be a multiple of 320 KiB

export interface GraphMailRecipient {
	emailAddress?: { name?: string; address?: string };
}

export interface GraphMailMessage {
	id: string;
	subject?: string;
	sender?: GraphMailRecipient;
	from?: GraphMailRecipient;
	toRecipients?: GraphMailRecipient[];
	ccRecipients?: GraphMailRecipient[];
	bccRecipients?: GraphMailRecipient[];
	sentDateTime?: string;
	receivedDateTime?: string;
	hasAttachments?: boolean;
	internetMessageId?: string;
	webLink?: string;
	conversationId?: string;
	isDraft?: boolean;
	bodyPreview?: string;
	importance?: string;
	[key: string]: unknown;
}

export interface ArchiveEmailOptions {
	/** User principal name or user ID whose mailbox holds the message ('me' for the authenticated user) */
	userId: string;
	/** The Graph message ID */
	messageId: string;
	/** SharePoint drive ID (resolved from library URL) */
	driveId: string;
	/** Target folder path relative to library root (e.g. "Policies/ABC123/Emails"). Empty = library root. */
	targetFolderPath: string;
	/** Optional custom file name (without extension). If empty, will be built from subject + date. */
	fileName?: string;
	/** If true, overwrite an existing file with the same name; otherwise Graph appends a numeric suffix. */
	overwrite?: boolean;
}

export interface ArchiveEmailResult {
	message: GraphMailMessage;
	uploadedItemId: string;
	uploadedItemWebUrl: string;
	uploadedPath: string;
	uploadedSize: number;
	fileName: string;
}

// ---------------------------------------------------------------------------
// Graph helpers
// ---------------------------------------------------------------------------

/**
 * Fetch the metadata of a mail message.
 */
export async function getMailMessage(
	client: IGraphClient,
	userId: string,
	messageId: string,
): Promise<GraphMailMessage> {
	const userSegment = userId === 'me' ? 'me' : `users/${encodeURIComponent(userId)}`;
	return client.request<GraphMailMessage>({
		url: `/${userSegment}/messages/${encodeURIComponent(messageId)}`,
		qs: {
			$select:
				'id,subject,sender,from,toRecipients,ccRecipients,bccRecipients,sentDateTime,receivedDateTime,hasAttachments,internetMessageId,webLink,conversationId,isDraft,bodyPreview,importance',
		},
	});
}

/**
 * Fetch the raw MIME (.eml) content of a mail message.
 */
export async function getMailMessageMime(
	client: IGraphClient,
	userId: string,
	messageId: string,
): Promise<Buffer> {
	const userSegment = userId === 'me' ? 'me' : `users/${encodeURIComponent(userId)}`;
	return client.requestBinary({
		url: `/${userSegment}/messages/${encodeURIComponent(messageId)}/$value`,
		acceptRaw: true,
	});
}

/**
 * Walk a folder path from the drive root, creating any missing segments.
 * Returns the final folder item. No-op if folderPath is empty (returns the drive root).
 *
 * Uses Graph "create folder if missing" semantics:
 *   - GET /drives/{driveId}/root:/{path}           — probe existence
 *   - POST /drives/{driveId}/items/{parentId}/children with { name, folder: {}, @microsoft.graph.conflictBehavior: 'fail' }
 */
export async function ensureFolderPath(
	client: IGraphClient,
	driveId: string,
	folderPath: string,
	logger?: { debug: (msg: string) => void; info?: (msg: string) => void },
): Promise<{ id: string; path: string }> {
	const cleanPath = folderPath.replace(/^\/+|\/+$/g, '');
	if (!cleanPath) {
		// Return drive root
		const root = await client.request<{ id: string }>({ url: `/drives/${driveId}/root` });
		return { id: root.id, path: '' };
	}

	const segments = cleanPath.split('/').filter(Boolean);
	let parentId: string;
	let currentPath = '';

	// Start from drive root
	const root = await client.request<{ id: string }>({ url: `/drives/${driveId}/root` });
	parentId = root.id;

	for (const segment of segments) {
		currentPath = currentPath ? `${currentPath}/${segment}` : segment;
		const encodedPath = currentPath
			.split('/')
			.map(encodeURIComponent)
			.join('/');

		try {
			const item = await client.request<{ id: string; folder?: unknown }>({
				url: `/drives/${driveId}/root:/${encodedPath}`,
				qs: { $select: 'id,folder' },
			});
			parentId = item.id;
			logger?.debug(`[EmailArchiver] Folder exists: "${currentPath}"`);
		} catch (err) {
			const statusCode = (err as { statusCode?: number }).statusCode;
			if (statusCode !== 404) throw err;

			// Create the missing segment
			logger?.debug(`[EmailArchiver] Creating folder: "${currentPath}"`);
			const created = await client.request<{ id: string }>({
				method: 'POST',
				url: `/drives/${driveId}/items/${parentId}/children`,
				body: {
					name: segment,
					folder: {},
					'@microsoft.graph.conflictBehavior': 'fail',
				},
			});
			parentId = created.id;
			logger?.info?.(`[EmailArchiver] Created missing folder: "${currentPath}"`);
		}
	}

	return { id: parentId, path: cleanPath };
}

/**
 * Upload a file to a SharePoint drive folder. Chooses simple or resumable upload based on size.
 * Returns the created/updated DriveItem.
 */
export async function uploadFileToDrive(
	client: IGraphClient,
	driveId: string,
	folderPath: string,
	fileName: string,
	content: Buffer,
	overwrite = true,
	logger?: { debug: (msg: string) => void },
): Promise<{ id: string; webUrl: string; size: number; path: string }> {
	const cleanFolderPath = folderPath.replace(/^\/+|\/+$/g, '');
	const encodedPath = cleanFolderPath
		.split('/')
		.filter(Boolean)
		.map(encodeURIComponent)
		.join('/');
	const encodedName = encodeURIComponent(fileName);
	const fullPathForResult = cleanFolderPath ? `${cleanFolderPath}/${fileName}` : fileName;

	if (content.length <= SIMPLE_UPLOAD_MAX) {
		// Simple PUT upload
		const url = cleanFolderPath
			? `/drives/${driveId}/root:/${encodedPath}/${encodedName}:/content`
			: `/drives/${driveId}/root:/${encodedName}:/content`;
		const qs: Record<string, string> = {};
		if (!overwrite) qs['@microsoft.graph.conflictBehavior'] = 'rename';
		else qs['@microsoft.graph.conflictBehavior'] = 'replace';

		logger?.debug(`[EmailArchiver] Simple upload (${content.length} bytes) → ${fullPathForResult}`);

		const resp = await client.request<{
			id: string;
			webUrl: string;
			size: number;
			name: string;
		}>({
			method: 'PUT',
			url,
			qs,
			body: content,
			contentType: 'application/octet-stream',
		});

		return {
			id: resp.id,
			webUrl: resp.webUrl,
			size: resp.size,
			path: fullPathForResult,
		};
	}

	// ----- Resumable upload session (large files) -----
	const sessionUrl = cleanFolderPath
		? `/drives/${driveId}/root:/${encodedPath}/${encodedName}:/createUploadSession`
		: `/drives/${driveId}/root:/${encodedName}:/createUploadSession`;
	const conflictBehavior = overwrite ? 'replace' : 'rename';

	logger?.debug(`[EmailArchiver] Creating upload session (${content.length} bytes) → ${fullPathForResult}`);

	const session = await client.request<{ uploadUrl: string; expirationDateTime: string }>({
		method: 'POST',
		url: sessionUrl,
		body: {
			item: {
				'@microsoft.graph.conflictBehavior': conflictBehavior,
				name: fileName,
			},
		},
	});

	const uploadUrl = session.uploadUrl;
	const total = content.length;
	let offset = 0;
	let lastResp: any = null;

	while (offset < total) {
		const end = Math.min(offset + UPLOAD_CHUNK_SIZE, total);
		const chunk = content.subarray(offset, end);
		const contentRange = `bytes ${offset}-${end - 1}/${total}`;

		logger?.debug(`[EmailArchiver] Uploading chunk ${contentRange}`);

		lastResp = await client.request<any>({
			method: 'PUT',
			fullUrl: uploadUrl,
			body: chunk,
			contentType: 'application/octet-stream',
		});

		offset = end;
	}

	return {
		id: (lastResp?.id as string) ?? '',
		webUrl: (lastResp?.webUrl as string) ?? '',
		size: (lastResp?.size as number) ?? total,
		path: fullPathForResult,
	};
}

// ---------------------------------------------------------------------------
// Send flow — draft → (attachments) → send
// ---------------------------------------------------------------------------

export interface SendMessageRecipient {
	address: string;
	name?: string;
}

export interface SendMessageAttachment {
	fileName: string;
	contentBytes: Buffer;
	contentType?: string;
}

export interface SendMessageInput {
	/** Mailbox that sends the mail (UPN or user ID, or 'me' for OAuth2 delegated) */
	userId: string;
	subject: string;
	body: string;
	bodyContentType?: 'HTML' | 'Text';
	toRecipients: SendMessageRecipient[];
	ccRecipients?: SendMessageRecipient[];
	bccRecipients?: SendMessageRecipient[];
	attachments?: SendMessageAttachment[];
	importance?: 'low' | 'normal' | 'high';
	/** If true, request a read receipt */
	requestReadReceipt?: boolean;
}

function toGraphRecipients(list: SendMessageRecipient[] | undefined) {
	return (list ?? []).map(r => ({
		emailAddress: { address: r.address, ...(r.name ? { name: r.name } : {}) },
	}));
}

/**
 * Create a draft message via Graph. Returns the draft message (with its stable `id`).
 * The returned ID remains valid after the draft is sent and moved to Sent Items.
 */
export async function createDraftMessage(
	client: IGraphClient,
	input: SendMessageInput,
): Promise<GraphMailMessage> {
	const userSegment = input.userId === 'me' ? 'me' : `users/${encodeURIComponent(input.userId)}`;
	const draftBody: Record<string, unknown> = {
		subject: input.subject,
		body: {
			contentType: input.bodyContentType ?? 'HTML',
			content: input.body,
		},
		toRecipients: toGraphRecipients(input.toRecipients),
	};
	if (input.ccRecipients?.length) draftBody.ccRecipients = toGraphRecipients(input.ccRecipients);
	if (input.bccRecipients?.length) draftBody.bccRecipients = toGraphRecipients(input.bccRecipients);
	if (input.importance) draftBody.importance = input.importance;
	if (input.requestReadReceipt) draftBody.isReadReceiptRequested = true;

	return client.request<GraphMailMessage>({
		method: 'POST',
		url: `/${userSegment}/messages`,
		body: draftBody,
	});
}

/**
 * Attach a single file to a draft message (uses simple small-attachment API).
 * For attachments > 3 MB, Graph requires an upload session; this helper supports only small attachments.
 */
export async function addAttachmentToDraft(
	client: IGraphClient,
	userId: string,
	messageId: string,
	attachment: SendMessageAttachment,
): Promise<void> {
	const userSegment = userId === 'me' ? 'me' : `users/${encodeURIComponent(userId)}`;
	await client.request({
		method: 'POST',
		url: `/${userSegment}/messages/${encodeURIComponent(messageId)}/attachments`,
		body: {
			'@odata.type': '#microsoft.graph.fileAttachment',
			name: attachment.fileName,
			contentType: attachment.contentType ?? 'application/octet-stream',
			contentBytes: attachment.contentBytes.toString('base64'),
		},
	});
}

/**
 * Send a draft message via Graph. After this succeeds the message moves from
 * /me/messages to /me/mailFolders/sentItems/messages — but the ID stays the same.
 */
export async function sendDraftMessage(
	client: IGraphClient,
	userId: string,
	messageId: string,
): Promise<void> {
	const userSegment = userId === 'me' ? 'me' : `users/${encodeURIComponent(userId)}`;
	await client.request({
		method: 'POST',
		url: `/${userSegment}/messages/${encodeURIComponent(messageId)}/send`,
	});
}

/**
 * After sending a draft, locate the sent message in the SentItems folder.
 *
 * Why this is needed: In many Exchange configurations `POST /messages/{id}/send` moves the
 * message from Drafts → SentItems and the message id CHANGES. Attempting to GET the draft
 * id afterwards returns 404. To reliably archive the sent email we need to find its new id.
 *
 * Strategy:
 *   1. Poll SentItems filtered by conversationId (preserved across send) until a message
 *      with isDraft=false and a sentDateTime is found.
 *   2. If polling by conversationId fails (some tenants require different filters), fall
 *      back to GETting the original id — it still works in OAuth2 delegated contexts in
 *      many cases.
 *
 * Returns the definitive messageId to use for subsequent /messages/{id} and /$value calls.
 */
export async function findSentMessage(
	client: IGraphClient,
	userId: string,
	originalMessageId: string,
	conversationId: string | undefined,
	maxAttempts = 20,
	delayMs = 1500,
	internetMessageId?: string,
	logger?: { debug: (msg: string) => void; info?: (msg: string) => void; warn?: (msg: string) => void },
): Promise<string> {
	const userSegment = userId === 'me' ? 'me' : `users/${encodeURIComponent(userId)}`;
	let lastError: string | undefined;

	for (let i = 0; i < maxAttempts; i++) {
		// Strategy A: search SentItems by internetMessageId (most stable — globally unique,
		// preserved across Drafts→SentItems move, no escaping pitfalls).
		if (internetMessageId) {
			try {
				const resp = await client.request<{ value: GraphMailMessage[] }>({
					url: `/${userSegment}/mailFolders/SentItems/messages`,
					qs: {
						$filter: `internetMessageId eq '${internetMessageId.replace(/'/g, "''")}'`,
						$top: '1',
						$select: 'id,isDraft,sentDateTime,internetMessageId',
					},
				});
				const hit = resp.value?.[0];
				if (hit?.id && hit.isDraft === false && hit.sentDateTime) {
					logger?.debug?.(`[findSentMessage] Resolved via internetMessageId on attempt ${i + 1}: ${hit.id}`);
					return hit.id;
				}
			} catch (err) {
				lastError = `internetMessageId strategy: ${(err as Error).message}`;
			}
		}

		// Strategy B: search SentItems by conversationId (fallback — works in most tenants)
		if (conversationId) {
			try {
				const resp = await client.request<{ value: GraphMailMessage[] }>({
					url: `/${userSegment}/mailFolders/SentItems/messages`,
					qs: {
						$filter: `conversationId eq '${conversationId.replace(/'/g, "''")}' and isDraft eq false`,
						$orderby: 'sentDateTime desc',
						$top: '1',
						$select: 'id,isDraft,sentDateTime,internetMessageId',
					},
				});
				const hit = resp.value?.[0];
				if (hit?.id && hit.isDraft === false && hit.sentDateTime) {
					logger?.debug?.(`[findSentMessage] Resolved via conversationId on attempt ${i + 1}: ${hit.id}`);
					return hit.id;
				}
			} catch (err) {
				lastError = `conversationId strategy: ${(err as Error).message}`;
			}
		}

		// Strategy C: probe the original id directly — works in tenants where Graph keeps the id stable
		try {
			const msg = await client.request<GraphMailMessage>({
				url: `/${userSegment}/messages/${encodeURIComponent(originalMessageId)}`,
				qs: { $select: 'id,isDraft,sentDateTime' },
			});
			if (msg.isDraft === false && msg.sentDateTime) {
				logger?.debug?.(`[findSentMessage] Resolved via stable draft id on attempt ${i + 1}`);
				return msg.id || originalMessageId;
			}
		} catch (err) {
			lastError = `draft-id probe: ${(err as Error).message}`;
		}

		await new Promise(r => setTimeout(r, delayMs));
	}

	// All strategies exhausted — fail loudly with diagnostics so the user knows what to check
	throw new Error(
		`Cannot locate the sent message after ${maxAttempts} attempts (${(maxAttempts * delayMs) / 1000}s). ` +
		`The email was sent successfully, but its post-send id could not be resolved for archiving. ` +
		`Common causes: ` +
		`(1) The credential lacks Mail.ReadWrite (or Mail.Read) — the SentItems folder is unreadable. ` +
		`(2) "Send" succeeded but the message has not yet appeared in SentItems (tenant lag). ` +
		`(3) The mailbox uses an Exchange policy that re-IDs messages and strips internetMessageId/conversationId. ` +
		`Tried: internetMessageId="${internetMessageId ?? '(none)'}", conversationId="${conversationId ?? '(none)'}", originalDraftId="${originalMessageId}". ` +
		`Last error: ${lastError ?? '(none — polling returned no match)'}`,
	);
}

/**
 * @deprecated Kept for backward compatibility. Use findSentMessage instead.
 */
export async function waitUntilSent(
	client: IGraphClient,
	userId: string,
	messageId: string,
	maxAttempts = 10,
	delayMs = 1000,
): Promise<void> {
	await findSentMessage(client, userId, messageId, undefined, maxAttempts, delayMs);
}

// ---------------------------------------------------------------------------
// High-level archive operation
// ---------------------------------------------------------------------------

/**
 * Sanitize a string so it's safe to use as a SharePoint file name.
 * Replaces forbidden characters < > : " / \ | ? * and control chars.
 */
export function sanitizeFileName(raw: string): string {
	return raw
		.replace(/[<>:"/\\|?*\x00-\x1F]/g, '_')
		.replace(/\s+/g, ' ')
		.trim()
		.slice(0, 180); // leave headroom for extension
}

/**
 * Build a default file name from message metadata.
 * Format: "{YYYYMMDD-HHMMSS}_{subject}.eml"
 */
export function buildDefaultFileName(message: GraphMailMessage): string {
	const when = message.sentDateTime ?? message.receivedDateTime ?? new Date().toISOString();
	const date = new Date(when);
	const pad = (n: number) => n.toString().padStart(2, '0');
	const stamp =
		`${date.getUTCFullYear()}${pad(date.getUTCMonth() + 1)}${pad(date.getUTCDate())}` +
		`-${pad(date.getUTCHours())}${pad(date.getUTCMinutes())}${pad(date.getUTCSeconds())}`;
	const subject = sanitizeFileName(message.subject ?? 'email');
	return `${stamp}_${subject}.eml`;
}

/**
 * Archive a single email: fetch MIME, upload to SharePoint folder.
 */
export async function archiveEmail(
	client: IGraphClient,
	opts: ArchiveEmailOptions,
	logger?: { debug: (msg: string) => void },
): Promise<ArchiveEmailResult> {
	logger?.debug(`[EmailArchiver] Fetching message ${opts.messageId} from mailbox ${opts.userId}`);
	// Fetch sequentially (not Promise.all) so we can distinguish which call failed.
	// The MIME endpoint (/$value) requires Mail.Read or Mail.ReadWrite — a common misconfiguration.
	let message: GraphMailMessage;
	try {
		message = await getMailMessage(client, opts.userId, opts.messageId);
	} catch (err) {
		const e = err as { statusCode?: number | string; message?: string };
		if (Number(e.statusCode) === 404) {
			throw new Error(
				`Email message not found: id=${opts.messageId} in mailbox ${opts.userId}. ` +
				`If this is a send-and-archive flow, the message may have been re-IDed on send; ` +
				`check that the credential has Mail.Read (to locate sent messages). Original: ${e.message}`,
			);
		}
		throw err;
	}
	let mime: Buffer;
	try {
		mime = await getMailMessageMime(client, opts.userId, opts.messageId);
	} catch (err) {
		const e = err as { statusCode?: number | string; message?: string };
		const sc = Number(e.statusCode);
		if (sc === 404 || sc === 403) {
			throw new Error(
				`Cannot download email MIME (/$value endpoint returned ${e.statusCode ?? 'error'}) but the message metadata is readable. ` +
				`This is almost always a MISSING SCOPE on the OAuth2 credential. ` +
				`Add "Mail.Read" (or "Mail.ReadWrite") to the credential's Scope field and re-authorize. ` +
				`Current scope must include at minimum: Mail.Send + Mail.Read (or Mail.ReadWrite). Original: ${e.message}`,
			);
		}
		throw err;
	}

	const fileName = opts.fileName?.trim()
		? sanitizeFileName(opts.fileName) + (opts.fileName.toLowerCase().endsWith('.eml') ? '' : '.eml')
		: buildDefaultFileName(message);

	logger?.debug(`[EmailArchiver] MIME size: ${mime.length} bytes, target: "${opts.targetFolderPath}"/${fileName}`);

	// Ensure the target folder exists (auto-create missing segments) before upload.
	// This is critical for the send-&-archive flow: the email is already sent, so we MUST succeed here.
	await ensureFolderPath(client, opts.driveId, opts.targetFolderPath, logger as any);

	const uploaded = await uploadFileToDrive(
		client,
		opts.driveId,
		opts.targetFolderPath,
		fileName,
		mime,
		opts.overwrite !== false,
		logger,
	);

	return {
		message,
		uploadedItemId: uploaded.id,
		uploadedItemWebUrl: uploaded.webUrl,
		uploadedPath: uploaded.path,
		uploadedSize: uploaded.size,
		fileName,
	};
}
