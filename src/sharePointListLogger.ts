/**
 * SharePoint List logger / writer.
 *
 * Helpers to:
 *   - Resolve a SharePoint site by URL (e.g. https://tenant.sharepoint.com/sites/MySite)
 *   - Find a list by display name
 *   - Auto-create the list (with a column schema) if it does not exist
 *   - Append a single row (list item) with a fields object
 *
 * Used by:
 *   - SharePointEmailArchiver (Activity Log option)
 *   - SharePointListAppend (generic node)
 */

import { IGraphClient, resolveSite, GraphSite } from './graphClient';

// ---------------------------------------------------------------------------
//  Types
// ---------------------------------------------------------------------------

/** A column definition for list auto-creation (Microsoft Graph column-definition shape). */
export interface ListColumnSpec {
	name: string;
	displayName?: string;
	description?: string;
	/** Mutually-exclusive type discriminator (set exactly one) */
	text?: { allowMultipleLines?: boolean; maxLength?: number };
	number?: { decimalPlaces?: 'automatic' | 'none' | 'one' | 'two' | 'three' | 'four' | 'five' };
	dateTime?: { format?: 'dateOnly' | 'dateTime'; displayAs?: 'default' | 'friendly' | 'standard' };
	choice?: { allowTextEntry?: boolean; choices: string[]; displayAs?: 'dropDownMenu' | 'checkBoxes' | 'radioButtons' };
	hyperlinkOrPicture?: { isPicture?: boolean };
	boolean?: Record<string, never>;
}

export interface SharePointListSchema {
	/** List display name (e.g. "Email Activity Log") */
	displayName: string;
	/** Optional list description */
	description?: string;
	/** Columns to create (the built-in `Title` column is always present) */
	columns: ListColumnSpec[];
}

export interface ResolvedListTarget {
	site: GraphSite;
	listId: string;
	listDisplayName: string;
	created: boolean;
}

// ---------------------------------------------------------------------------
//  Site URL parsing (lighter than urlResolver — site-only)
// ---------------------------------------------------------------------------

/**
 * Parse `https://tenant.sharepoint.com/sites/MySite[/...]` into hostname + sitePath.
 * Supports `/sites/...` and `/teams/...`. Anything after the site segment is ignored.
 */
export function parseSiteUrl(siteUrl: string): { hostname: string; sitePath: string } {
	const u = new URL(siteUrl);
	const hostname = u.hostname;
	const decoded = decodeURIComponent(u.pathname);
	const m = decoded.match(/^(\/(?:sites|teams)\/[^/]+)/i);
	if (!m) {
		throw new Error(
			`Unable to extract site path from "${siteUrl}". Expected a URL containing /sites/{SiteName} or /teams/{TeamName}.`,
		);
	}
	return { hostname, sitePath: m[1] };
}

// ---------------------------------------------------------------------------
//  Default schema for email activity log
// ---------------------------------------------------------------------------

export const EMAIL_ACTIVITY_LOG_COLUMNS: ListColumnSpec[] = [
	{ name: 'RunId', text: {} },
	{ name: 'RunAtUtc', dateTime: { format: 'dateTime', displayAs: 'standard' } },
	{ name: 'Workflow', text: {} },
	{ name: 'Status', choice: { choices: ['Sent', 'Failed', 'Skipped', 'RunSummary'], displayAs: 'dropDownMenu' } },
	{ name: 'ErrorMessage', text: { allowMultipleLines: true } },
	{ name: 'PolicyId', text: {} },
	{ name: 'PolicyNumber', text: {} },
	{ name: 'AccountName', text: {} },
	{ name: 'CollectionManager', text: {} },
	{ name: 'FromMailbox', text: {} },
	{ name: 'ToRecipients', text: { allowMultipleLines: true } },
	{ name: 'Cc', text: { allowMultipleLines: true } },
	{ name: 'Bcc', text: { allowMultipleLines: true } },
	{ name: 'Subject', text: {} },
	{ name: 'LanguageUsed', text: {} },
	{ name: 'SourceMsgFile', text: {} },
	{ name: 'SourceMsgUrl', hyperlinkOrPicture: { isPicture: false } },
	{ name: 'ArchiveItemId', text: {} },
	{ name: 'ArchiveUrl', hyperlinkOrPicture: { isPicture: false } },
	{ name: 'AttachmentCount', number: { decimalPlaces: 'none' } },
	{ name: 'DurationMs', number: { decimalPlaces: 'none' } },
];

export const EMAIL_ACTIVITY_LOG_SCHEMA: SharePointListSchema = {
	displayName: 'Email Activity Log',
	description: 'Per-email activity log written by n8n SharePoint Email Archiver.',
	columns: EMAIL_ACTIVITY_LOG_COLUMNS,
};

// ---------------------------------------------------------------------------
//  Find list by display name
// ---------------------------------------------------------------------------

interface GraphListsResponse {
	value: Array<{ id: string; displayName?: string; name?: string }>;
	'@odata.nextLink'?: string;
}

/**
 * Find a list on the site by display name (case-insensitive). Returns null if not found.
 */
export async function findListByName(
	client: IGraphClient,
	siteId: string,
	listDisplayName: string,
): Promise<{ id: string; displayName: string } | null> {
	const wanted = listDisplayName.trim().toLowerCase();
	let url: string | undefined = `/sites/${siteId}/lists`;
	let fullUrl: string | undefined;
	while (url || fullUrl) {
		const resp: GraphListsResponse = await client.request(
			fullUrl ? { fullUrl } : { url: url! },
		);
		for (const l of resp.value) {
			const dn = (l.displayName ?? l.name ?? '').trim().toLowerCase();
			if (dn === wanted) return { id: l.id, displayName: l.displayName ?? l.name ?? listDisplayName };
		}
		fullUrl = resp['@odata.nextLink'];
		url = undefined;
	}
	return null;
}

// ---------------------------------------------------------------------------
//  Create list with schema
// ---------------------------------------------------------------------------

export async function createList(
	client: IGraphClient,
	siteId: string,
	schema: SharePointListSchema,
): Promise<{ id: string; displayName: string }> {
	const body = {
		displayName: schema.displayName,
		...(schema.description ? { description: schema.description } : {}),
		columns: schema.columns,
		list: { template: 'genericList' },
	};
	const resp = await client.request<{ id: string; displayName?: string; name?: string }>({
		method: 'POST',
		url: `/sites/${siteId}/lists`,
		body,
		contentType: 'application/json',
	});
	return { id: resp.id, displayName: resp.displayName ?? resp.name ?? schema.displayName };
}

// ---------------------------------------------------------------------------
//  Resolve site + list (with optional auto-create)
// ---------------------------------------------------------------------------

export async function ensureListOnSite(
	client: IGraphClient,
	siteUrl: string,
	schema: SharePointListSchema,
	options: { autoCreate?: boolean } = {},
): Promise<ResolvedListTarget> {
	const { hostname, sitePath } = parseSiteUrl(siteUrl);
	const site = await resolveSite(client, hostname, sitePath);

	const existing = await findListByName(client, site.id, schema.displayName);
	if (existing) {
		return { site, listId: existing.id, listDisplayName: existing.displayName, created: false };
	}

	if (!options.autoCreate) {
		throw new Error(
			`SharePoint list "${schema.displayName}" not found on site ${siteUrl}. ` +
			`Either create it manually with the expected columns, or enable auto-create.`,
		);
	}

	const created = await createList(client, site.id, schema);
	return { site, listId: created.id, listDisplayName: created.displayName, created: true };
}

// ---------------------------------------------------------------------------
//  Append a single row
// ---------------------------------------------------------------------------

/**
 * Append a single list item. `fields` is a flat object of column internal-name → value.
 * The built-in `Title` column should be passed in as `Title` if used.
 */
export async function appendListItem(
	client: IGraphClient,
	siteId: string,
	listId: string,
	fields: Record<string, unknown>,
): Promise<{ id: string; webUrl?: string }> {
	const resp = await client.request<{ id: string; webUrl?: string }>({
		method: 'POST',
		url: `/sites/${siteId}/lists/${listId}/items`,
		body: { fields },
		contentType: 'application/json',
	});
	return { id: resp.id, webUrl: resp.webUrl };
}

/**
 * Convenience: ensure list (auto-create optional) then append a row.
 * Returns the created item's id and the resolved list target.
 */
export async function ensureAndAppend(
	client: IGraphClient,
	siteUrl: string,
	schema: SharePointListSchema,
	fields: Record<string, unknown>,
	options: { autoCreate?: boolean } = {},
): Promise<{ target: ResolvedListTarget; itemId: string; itemWebUrl?: string }> {
	const target = await ensureListOnSite(client, siteUrl, schema, options);
	const item = await appendListItem(client, target.site.id, target.listId, fields);
	return { target, itemId: item.id, itemWebUrl: item.webUrl };
}
