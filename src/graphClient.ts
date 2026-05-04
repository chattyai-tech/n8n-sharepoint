/**
 * Thin Microsoft Graph HTTP client that delegates auth to n8n credentials.
 *
 * All Graph API calls go through this module so that:
 *   - Auth token injection is centralized
 *   - Retry / back-off for 429 & 503 is handled uniformly
 *   - Unit tests can mock a single interface
 *
 * Graph endpoints used:
 *   GET /sites/{hostname}:/{sitePath}                     — resolve site
 *   GET /sites/{siteId}/drives                            — list drives
 *   GET /drives/{driveId}/root:/{folderPath}:             — resolve folder item
 *   GET /drives/{driveId}/items/{itemId}/children         — list children (with pagination)
 *   GET /drives/{driveId}/items/{itemId}/content          — download file content
 *   GET /drives/{driveId}/root/delta                       — delta query (incremental changes)
 */

import { IExecuteFunctions, IPollFunctions, IHttpRequestMethods, IHttpRequestOptions } from 'n8n-workflow';

export type SharePointCredentialType =
	| 'microsoftSharePointDownloaderOAuth2'
	| 'microsoftSharePointDownloaderClientCredentials';

/**
 * Minimal interface satisfied by both IExecuteFunctions and IPollFunctions.
 * Allows N8nGraphClient to be used from regular nodes AND polling triggers.
 */
export interface IGraphHostFunctions {
	helpers: {
		httpRequestWithAuthentication(
			this: any,
			credentialsType: string,
			requestOptions: IHttpRequestOptions,
		): Promise<any>;
		httpRequest(
			requestOptions: IHttpRequestOptions,
		): Promise<any>;
	};
	logger: { debug: (message: string) => void };
	getCredentials(type: string, itemIndex?: number): Promise<Record<string, unknown>>;
}

const GRAPH_BASE = 'https://graph.microsoft.com/v1.0';
const MAX_RETRIES = 3;
const DEFAULT_RETRY_MS = 2000;

export interface GraphRequestOptions {
	method?: IHttpRequestMethods;
	/** Relative URL path appended to Graph base URL. Required unless fullUrl is set. */
	url?: string;
	qs?: Record<string, string>;
	/** If true, return raw Buffer instead of parsed JSON */
	returnBinary?: boolean;
	/** Full URL override (for @odata.nextLink pagination). Takes precedence over url. */
	fullUrl?: string;
	/** Request body — can be a JSON-serializable object or a Buffer (for uploads) */
	body?: unknown;
	/** Content-Type header for the request body (e.g. 'application/json', 'message/rfc822') */
	contentType?: string;
	/** If true, send raw Accept: text/plain or application/octet-stream (for MIME fetches) */
	acceptRaw?: boolean;
}

export interface IGraphClient {
	request<T = unknown>(opts: GraphRequestOptions): Promise<T>;
	requestBinary(opts: GraphRequestOptions): Promise<Buffer>;
}

/**
 * Production Graph client that uses n8n's httpRequestWithAuthentication.
 */
export class N8nGraphClient implements IGraphClient {
	private credentialType: SharePointCredentialType;
	private cachedToken: string | null = null;
	private tokenExpiry = 0;

	constructor(
		private readonly executeFunctions: IGraphHostFunctions,
		private readonly itemIndex: number,
		credentialType?: SharePointCredentialType,
	) {
		this.credentialType = credentialType ?? 'microsoftSharePointDownloaderOAuth2';
	}

	async request<T = unknown>(opts: GraphRequestOptions): Promise<T> {
		const result = await this.doRequest(opts, false);
		return result as T;
	}

	async requestBinary(opts: GraphRequestOptions): Promise<Buffer> {
		const result = await this.doRequest(opts, true);
		return result as Buffer;
	}

	private async doRequest(opts: GraphRequestOptions, binary: boolean, retryCount = 0): Promise<unknown> {
		const requestUrl = opts.fullUrl ?? `${GRAPH_BASE}${opts.url}`;

		const requestOptions: IHttpRequestOptions = {
			method: opts.method ?? 'GET',
			url: requestUrl,
			qs: opts.qs,
			returnFullResponse: false,
			json: !binary,
		};

		if (binary) {
			requestOptions.encoding = 'arraybuffer';
			requestOptions.json = false;
		}

		// Request body: if Buffer or explicit contentType set, send raw; otherwise JSON
		if (opts.body !== undefined) {
			const isBuffer = Buffer.isBuffer(opts.body);
			requestOptions.body = opts.body as any;
			if (isBuffer || opts.contentType) {
				requestOptions.json = false;
				requestOptions.headers = {
					...(requestOptions.headers ?? {}),
					'Content-Type': opts.contentType ?? 'application/octet-stream',
				};
			}
		}

		if (opts.acceptRaw) {
			requestOptions.headers = {
				...(requestOptions.headers ?? {}),
				Accept: '*/*',
			};
		}

		try {
			let response: unknown;
			if (this.credentialType === 'microsoftSharePointDownloaderClientCredentials') {
				const token = await this.getClientCredentialsToken();
				requestOptions.headers = {
					...requestOptions.headers,
					Authorization: `Bearer ${token}`,
				};
				response = await this.executeFunctions.helpers.httpRequest(requestOptions);
			} else {
				response = await this.executeFunctions.helpers.httpRequestWithAuthentication.call(
					this.executeFunctions,
					'microsoftSharePointDownloaderOAuth2',
					requestOptions,
				);
			}
			return response;
		} catch (error: unknown) {
			const statusCode = (error as { statusCode?: number }).statusCode ?? (error as { httpCode?: number }).httpCode;
			if (statusCode && [429, 503].includes(statusCode) && retryCount < MAX_RETRIES) {
				const retryAfter = this.parseRetryAfter(error) ?? DEFAULT_RETRY_MS * Math.pow(2, retryCount);
				this.executeFunctions.logger.debug(
					`[SharePoint Downloader] ${statusCode} received, retrying in ${retryAfter}ms (attempt ${retryCount + 1}/${MAX_RETRIES})`,
				);
				await this.sleep(retryAfter);
				return this.doRequest(opts, binary, retryCount + 1);
			}
			// Enrich error with the Graph URL + method so operators can see which call 404'd.
			const method = opts.method ?? 'GET';
			const originalMessage = (error as { message?: string })?.message ?? String(error);
			const enriched = new Error(
				`${originalMessage} [Graph ${method} ${requestUrl}${statusCode ? ` → HTTP ${statusCode}` : ''}]`,
			);
			// Preserve statusCode for downstream error classification (e.g. ensureFolderPath's 404 check)
			(enriched as unknown as { statusCode?: number }).statusCode = statusCode;
			(enriched as unknown as { cause?: unknown }).cause = error;
			throw enriched;
		}
	}

	private parseRetryAfter(error: unknown): number | null {
		const headers = (error as { response?: { headers?: Record<string, string> } }).response?.headers;
		if (!headers) return null;
		const retryAfterRaw = headers['retry-after'];
		if (!retryAfterRaw) return null;
		const seconds = parseInt(retryAfterRaw, 10);
		if (isNaN(seconds)) return null;
		return seconds * 1000;
	}

	private sleep(ms: number): Promise<void> {
		return new Promise(resolve => setTimeout(resolve, ms));
	}

	/**
	 * Fetch an access token using the OAuth2 Client Credentials flow.
	 * Tokens are cached until 60s before expiry.
	 */
	private async getClientCredentialsToken(): Promise<string> {
		if (this.cachedToken && Date.now() < this.tokenExpiry) {
			return this.cachedToken;
		}

		const creds = await this.executeFunctions.getCredentials(
			'microsoftSharePointDownloaderClientCredentials',
			this.itemIndex,
		);

		const tenantId = creds.tenantId as string;
		const clientId = creds.clientId as string;
		const clientSecret = creds.clientSecret as string;

		const tokenUrl = `https://login.microsoftonline.com/${tenantId}/oauth2/v2.0/token`;

		const body = new URLSearchParams({
			grant_type: 'client_credentials',
			client_id: clientId,
			client_secret: clientSecret,
			scope: 'https://graph.microsoft.com/.default',
		});

		const tokenResponse = await this.executeFunctions.helpers.httpRequest({
			method: 'POST',
			url: tokenUrl,
			headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
			body: body.toString(),
			json: true,
		});

		this.cachedToken = tokenResponse.access_token as string;
		// Cache until 60 seconds before expiry
		const expiresIn = (tokenResponse.expires_in as number) ?? 3600;
		this.tokenExpiry = Date.now() + (expiresIn - 60) * 1000;

		this.executeFunctions.logger.debug('[SharePoint Downloader] Obtained client credentials access token');

		return this.cachedToken;
	}
}

// ----- Graph API response types -----

export interface GraphSite {
	id: string;
	displayName: string;
	webUrl: string;
}

export interface GraphDrive {
	id: string;
	name: string;
	driveType: string;
	webUrl: string;
}

export interface GraphIdentity {
	displayName?: string;
	id?: string;
	email?: string;
}

export interface GraphIdentitySet {
	user?: GraphIdentity;
	application?: GraphIdentity;
}

export interface GraphListItemFields {
	[key: string]: unknown;
}

export interface GraphListItem {
	id: string;
	fields?: GraphListItemFields;
	contentType?: { id: string; name: string };
}

export interface GraphDriveItem {
	id: string;
	name: string;
	size: number;
	createdDateTime?: string;
	lastModifiedDateTime: string;
	webUrl: string;
	file?: { mimeType: string };
	folder?: { childCount: number };
	createdBy?: GraphIdentitySet;
	lastModifiedBy?: GraphIdentitySet;
	parentReference?: {
		id?: string;
		driveId: string;
		path: string;
	};
	listItem?: GraphListItem;
	/** Description of the item */
	description?: string;
	/** eTag for concurrency */
	eTag?: string;
	/** cTag for content changes */
	cTag?: string;
	/** SharePoint IDs */
	sharepointIds?: Record<string, string>;
	/** Catch-all for any additional properties returned by Graph */
	[key: string]: unknown;
}

export interface GraphChildrenResponse {
	value: GraphDriveItem[];
	'@odata.nextLink'?: string;
}

export interface GraphDeltaItem extends GraphDriveItem {
	/** Present and non-null when the item has been deleted (tombstone). */
	deleted?: { state: string };
	/** Content change type hint supplied by some delta responses. */
	'@microsoft.graph.downloadUrl'?: string;
}

export interface GraphDeltaResponse {
	value: GraphDeltaItem[];
	'@odata.nextLink'?: string;
	'@odata.deltaLink'?: string;
}

// ----- High-level Graph operations -----

/**
 * Resolve a SharePoint site by hostname and site path.
 * GET /sites/{hostname}:/{sitePath}
 */
export async function resolveSite(client: IGraphClient, hostname: string, sitePath: string): Promise<GraphSite> {
	return client.request<GraphSite>({
		url: `/sites/${hostname}:${sitePath}`,
	});
}

/**
 * List all drives (document libraries) for a site.
 * GET /sites/{siteId}/drives
 */
export async function listDrives(client: IGraphClient, siteId: string): Promise<GraphDrive[]> {
	const resp = await client.request<{ value: GraphDrive[] }>({
		url: `/sites/${siteId}/drives`,
	});
	return resp.value;
}

/**
 * Resolve a folder item by drive ID and path.
 * GET /drives/{driveId}/root:/{folderPath}:
 * If folderPath is empty, resolves the drive root.
 */
export async function resolveFolder(client: IGraphClient, driveId: string, folderPath: string): Promise<GraphDriveItem> {
	const url = folderPath
		? `/drives/${driveId}/root:/${encodeURIComponent(folderPath).replace(/%2F/gi, '/')}:`
		: `/drives/${driveId}/root`;
	return client.request<GraphDriveItem>({ url });
}

/**
 * List children of a folder with full pagination support.
 * GET /drives/{driveId}/items/{itemId}/children
 */
export async function listChildren(client: IGraphClient, driveId: string, itemId: string): Promise<GraphDriveItem[]> {
	const allItems: GraphDriveItem[] = [];
	let url: string | undefined = `/drives/${driveId}/items/${itemId}/children`;
	let fullUrl: string | undefined;
	const qs = { $top: '200', $expand: 'listItem($expand=fields)' };

	while (url || fullUrl) {
		const resp = await client.request<GraphChildrenResponse>(
			fullUrl ? { fullUrl } : { url: url!, qs },
		);
		allItems.push(...resp.value);
		fullUrl = resp['@odata.nextLink'];
		url = undefined;
	}

	return allItems;
}

/**
 * Get a single drive item by its ID.
 * GET /drives/{driveId}/items/{itemId}
 */
export async function getItemById(client: IGraphClient, driveId: string, itemId: string): Promise<GraphDriveItem> {
	return client.request<GraphDriveItem>({
		url: `/drives/${driveId}/items/${itemId}`,
		qs: { $expand: 'listItem($expand=fields)' },
	});
}

/**
 * Download file content as a Buffer.
 * GET /drives/{driveId}/items/{itemId}/content
 */
export async function downloadFileContent(client: IGraphClient, driveId: string, itemId: string): Promise<Buffer> {
	return client.requestBinary({
		url: `/drives/${driveId}/items/${itemId}/content`,
	});
}

/**
 * Fetch a single page of delta results.
 * Accepts either a relative url (initial) or a fullUrl (nextLink/deltaLink).
 * GET /drives/{driveId}/root/delta  (or @odata.nextLink / @odata.deltaLink)
 */
export async function fetchDeltaPage(
	client: IGraphClient,
	opts: { url?: string; fullUrl?: string },
): Promise<GraphDeltaResponse> {
	return client.request<GraphDeltaResponse>(opts);
}
