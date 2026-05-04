/**
 * URL parser and normalizer for SharePoint library/folder URLs.
 *
 * Supported formats:
 *   1. Classic: https://{tenant}.sharepoint.com/sites/{site}/Shared%20Documents/{folder...}
 *   2. Query-based: ...?id=/sites/{site}/Shared%20Documents/{folder...}
 *   3. Modern "/:f:/r/" links (best-effort normalization)
 *
 * Returns a normalized structure with hostname, sitePath, libraryName, and folderPath.
 */

import { UrlParseError } from './errors';

export interface ParsedSharePointUrl {
	/** e.g. "contoso.sharepoint.com" */
	hostname: string;
	/** e.g. "/sites/MySite" or "/teams/MyTeam" */
	sitePath: string;
	/** Best-effort library name, e.g. "Shared Documents" or "Documents". May be empty string. */
	libraryName: string;
	/** Relative folder path inside the library (no leading slash). Empty string = library root. */
	folderPath: string;
}

/** Well-known SharePoint document library URL segments mapped to display names. */
const KNOWN_LIBRARY_SEGMENTS: Record<string, string> = {
	'shared documents': 'Shared Documents',
	'shared%20documents': 'Shared Documents',
	'documents': 'Documents',
	'siteassets': 'Site Assets',
	'sitepages': 'Site Pages',
};

/**
 * Attempt to recognise a URL segment as a known library name.
 * Returns the canonical display name or the original segment (decoded) if not recognised.
 */
function resolveLibrarySegment(segment: string): string {
	const lower = segment.toLowerCase();
	return KNOWN_LIBRARY_SEGMENTS[lower] ?? decodeURIComponent(segment);
}

/**
 * Split a decoded site-relative path into sitePath, libraryName, and folderPath.
 *
 * Handles patterns such as:
 *   /sites/SiteName/Shared Documents/folder/sub
 *   /teams/TeamName/Documents/folder
 *   /sites/SiteName  (no library)
 */
function splitSiteRelativePath(decodedPath: string): Pick<ParsedSharePointUrl, 'sitePath' | 'libraryName' | 'folderPath'> {
	// Remove trailing slash
	const clean = decodedPath.replace(/\/+$/, '');

	// Match /sites/{name} or /teams/{name}
	const siteMatch = clean.match(/^(\/(?:sites|teams)\/[^/]+)(\/.*)?$/i);
	if (!siteMatch) {
		throw new UrlParseError(
			`Unable to extract a site path from "${decodedPath}". Expected a path containing /sites/{SiteName} or /teams/{TeamName}.`,
			{ rawPath: decodedPath },
		);
	}

	const sitePath = siteMatch[1]; // e.g. /sites/MySite
	const remainder = siteMatch[2] ?? ''; // e.g. /Shared Documents/folder/sub

	if (!remainder || remainder === '/') {
		return { sitePath, libraryName: '', folderPath: '' };
	}

	// remainder starts with /  — split into segments
	const segments = remainder.split('/').filter(Boolean);

	if (segments.length === 0) {
		return { sitePath, libraryName: '', folderPath: '' };
	}

	// Handle "Shared Documents" which may be two URL-encoded segments ("Shared%20Documents") or a single decoded one
	// After decoding, the first segment is the library name
	const libraryName = resolveLibrarySegment(segments[0]);
	const folderPath = segments.slice(1).map(s => decodeURIComponent(s)).join('/');

	return { sitePath, libraryName, folderPath };
}

/**
 * Extract the path from a ?id= query parameter.
 * e.g. ?id=%2Fsites%2FMySite%2FShared%20Documents%2Ffolder
 */
function extractIdParam(url: URL): string | null {
	const id = url.searchParams.get('id');
	if (!id) return null;
	return decodeURIComponent(id);
}

/**
 * Attempt to normalise a modern "/:f:/r/" or "/:f:/s/" SharePoint sharing link.
 * Pattern: https://{tenant}.sharepoint.com/:f:/r/sites/{site}/Shared%20Documents/{folder}
 * We strip the /:f:/r/ (or /:f:/s/ etc.) prefix and treat the remainder as a classic path.
 */
function normalizeModernLink(pathname: string): string | null {
	// Match patterns like /:f:/r/sites/... or /:w:/s/sites/...
	const match = pathname.match(/^\/:([a-z]):\/(r|s|g)(\/.*)/i);
	if (match) {
		return match[3]; // the actual path after the sharing prefix
	}
	return null;
}

/**
 * Parse and normalize a SharePoint URL into its component parts.
 *
 * @throws {UrlParseError} if the URL cannot be parsed into the expected structure.
 */
export function parseSharePointUrl(rawUrl: string): ParsedSharePointUrl {
	// Defensive: some n8n pipelines (Code node → Merge → expression) leak a leading
	// "=" expression marker into the resolved value. Strip it so the user doesn't
	// have to debug a confusing "is not a valid URL" error.
	let trimmed = rawUrl.trim();
	if (trimmed.startsWith('=')) trimmed = trimmed.slice(1).trim();
	if (!trimmed) {
		throw new UrlParseError('The Library URL is empty. Please provide a SharePoint document library or folder URL.');
	}

	let url: URL;
	try {
		url = new URL(trimmed);
	} catch {
		throw new UrlParseError(
			`"${trimmed}" is not a valid URL. Please paste a full SharePoint URL starting with https://.`,
			{ rawUrl: trimmed },
		);
	}

	// Validate hostname looks like SharePoint
	const hostname = url.hostname.toLowerCase();
	if (!hostname.endsWith('.sharepoint.com') && !hostname.endsWith('.sharepoint.us') && !hostname.endsWith('.sharepoint.de')) {
		throw new UrlParseError(
			`Hostname "${hostname}" does not look like a SharePoint Online host. ` +
			`Expected a domain ending in .sharepoint.com, .sharepoint.us, or .sharepoint.de.`,
			{ hostname },
		);
	}

	// --- Strategy 1: ?id= query parameter ---
	const idPath = extractIdParam(url);
	if (idPath) {
		const parts = splitSiteRelativePath(idPath);
		return { hostname, ...parts };
	}

	// --- Strategy 2: Modern sharing link (/:f:/r/ etc.) ---
	let pathname = decodeURIComponent(url.pathname);
	const modernPath = normalizeModernLink(url.pathname); // use raw pathname for regex
	if (modernPath !== null) {
		pathname = decodeURIComponent(modernPath);
	}

	// Check for the Forms/AllItems.aspx pattern and strip it
	pathname = pathname.replace(/\/Forms\/AllItems\.aspx$/i, '');

	// --- Strategy 3: Classic path ---
	try {
		const parts = splitSiteRelativePath(pathname);
		return { hostname, ...parts };
	} catch (e) {
		// If we got here from a modern link that we couldn't fully normalize, give a specific message
		if (modernPath !== null) {
			throw new UrlParseError(
				`This appears to be a modern SharePoint sharing link that could not be fully normalized. ` +
				`Try copying the URL directly from the browser address bar while viewing the folder in SharePoint, ` +
				`or use a classic "Shared Documents" URL format.`,
				{ rawUrl: trimmed },
			);
		}
		throw e;
	}
}
