/**
 * Comprehensive file-filtering engine for SharePoint items.
 *
 * Supports:
 *   - Extension allowlist / blocklist
 *   - Filename glob pattern (include / exclude)
 *   - File size range (min / max bytes)
 *   - Date range (created / modified — after / before)
 *   - MIME-type prefix matching
 *   - Path exclusion patterns (glob)
 *   - Content-type name filter (SharePoint list item content type)
 */

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

/** Supported operators for SharePoint column filter rules. */
export type ColumnFilterOperator =
	| 'equals'
	| 'notEquals'
	| 'contains'
	| 'notContains'
	| 'startsWith'
	| 'endsWith'
	| 'isEmpty'
	| 'isNotEmpty'
	| 'greaterThan'
	| 'lessThan';

export interface ColumnFilterRule {
	/** Internal name of the SharePoint column (e.g. "ContentType", "PolicyNumber", "Status") */
	column: string;
	operator: ColumnFilterOperator;
	/** Expected value (ignored for isEmpty / isNotEmpty). Numeric/date comparisons do best-effort coercion. */
	value?: string;
	/** If true, string comparisons are case-sensitive. Default false. */
	caseSensitive?: boolean;
}

export interface FileFilterOptions {
	/** Comma-separated extensions to include (e.g. "pdf,docx"). Empty = all */
	extensionsAllowlist: string;
	/** Comma-separated extensions to exclude (e.g. "tmp,bak"). Empty = none */
	extensionsBlocklist: string;
	/** Glob pattern the file name must match. Empty = all */
	filenameIncludePattern: string;
	/** Glob pattern the file name must NOT match. Empty = none */
	filenameExcludePattern: string;
	/** Minimum file size in bytes. 0 = no minimum */
	minSizeBytes: number;
	/** Maximum file size in bytes. 0 = no maximum */
	maxSizeBytes: number;
	/** Only include files created on or after this ISO date. Empty = no limit */
	createdAfter: string;
	/** Only include files created on or before this ISO date. Empty = no limit */
	createdBefore: string;
	/** Only include files modified on or after this ISO date. Empty = no limit */
	modifiedAfter: string;
	/** Only include files modified on or before this ISO date. Empty = no limit */
	modifiedBefore: string;
	/** Comma-separated MIME type prefixes (e.g. "image/,application/pdf"). Empty = all */
	mimeTypes: string;
	/** Comma-separated glob patterns for folder paths to exclude (e.g. "_archive,temp*"). Empty = none */
	excludePaths: string;
	/** Comma-separated allowed SharePoint Content Type names (e.g. "Policy Document,Contract"). Empty = all */
	contentTypes?: string;
	/** Zero or more rules evaluated against SharePoint list-item column values (spFields). All rules AND-combined. */
	columnFilters?: ColumnFilterRule[];
}

/** Minimal item shape that the filter engine needs. */
export interface FilterableItem {
	name: string;
	size: number;
	createdDateTime?: string;
	lastModifiedDateTime?: string;
	mimeType?: string;
	/** Relative path from library root (e.g. "Reports/2024/Q4") */
	relativePath?: string;
	contentTypeName?: string;
	/** Raw SharePoint list-item columns (spFields). Used by columnFilters. */
	spFields?: Record<string, unknown>;
}

// ---------------------------------------------------------------------------
// Defaults — all filters disabled
// ---------------------------------------------------------------------------

export const DEFAULT_FILTER_OPTIONS: FileFilterOptions = {
	extensionsAllowlist: '',
	extensionsBlocklist: '',
	filenameIncludePattern: '',
	filenameExcludePattern: '',
	minSizeBytes: 0,
	maxSizeBytes: 0,
	createdAfter: '',
	createdBefore: '',
	modifiedAfter: '',
	modifiedBefore: '',
	mimeTypes: '',
	excludePaths: '',
};

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/**
 * Simple glob-to-regex converter supporting * and ? wildcards.
 */
export function globToRegex(glob: string): RegExp {
	const escaped = glob
		.replace(/[.+^${}()|[\]\\]/g, '\\$&')
		.replace(/\*/g, '.*')
		.replace(/\?/g, '.');
	return new RegExp(`^${escaped}$`, 'i');
}

function parseExtensionList(csv: string): string[] {
	return csv
		.split(',')
		.map(e => e.trim().toLowerCase().replace(/^\./, ''))
		.filter(Boolean);
}

function getExtension(fileName: string): string {
	return fileName.split('.').pop()?.toLowerCase() ?? '';
}

function parseDateOrNull(iso: string): Date | null {
	if (!iso.trim()) return null;
	const d = new Date(iso);
	return isNaN(d.getTime()) ? null : d;
}

function parsePrefixes(csv: string): string[] {
	return csv
		.split(',')
		.map(s => s.trim().toLowerCase())
		.filter(Boolean);
}

// ---------------------------------------------------------------------------
// Core filter
// ---------------------------------------------------------------------------

/**
 * Evaluate a single item against all filter criteria.
 * Returns `true` if the item passes all filters and should be included.
 */
export function matchesFilter(item: FilterableItem, opts: FileFilterOptions): boolean {
	const ext = getExtension(item.name);

	// ── Extension allowlist ──
	if (opts.extensionsAllowlist.trim()) {
		const allowed = parseExtensionList(opts.extensionsAllowlist);
		if (allowed.length > 0 && !allowed.includes(ext)) return false;
	}

	// ── Extension blocklist ──
	if (opts.extensionsBlocklist.trim()) {
		const blocked = parseExtensionList(opts.extensionsBlocklist);
		if (blocked.includes(ext)) return false;
	}

	// ── Filename include pattern ──
	if (opts.filenameIncludePattern.trim()) {
		const patterns = opts.filenameIncludePattern.split(',').map(p => p.trim()).filter(Boolean);
		const matches = patterns.some(p => globToRegex(p).test(item.name));
		if (!matches) return false;
	}

	// ── Filename exclude pattern ──
	if (opts.filenameExcludePattern.trim()) {
		const patterns = opts.filenameExcludePattern.split(',').map(p => p.trim()).filter(Boolean);
		const matches = patterns.some(p => globToRegex(p).test(item.name));
		if (matches) return false;
	}

	// ── File size range ──
	if (opts.minSizeBytes > 0 && item.size < opts.minSizeBytes) return false;
	if (opts.maxSizeBytes > 0 && item.size > opts.maxSizeBytes) return false;

	// ── Date: created after / before ──
	if (opts.createdAfter.trim() || opts.createdBefore.trim()) {
		const created = parseDateOrNull(item.createdDateTime ?? '');
		if (created) {
			const after = parseDateOrNull(opts.createdAfter);
			if (after && created < after) return false;
			const before = parseDateOrNull(opts.createdBefore);
			if (before && created > before) return false;
		}
	}

	// ── Date: modified after / before ──
	if (opts.modifiedAfter.trim() || opts.modifiedBefore.trim()) {
		const modified = parseDateOrNull(item.lastModifiedDateTime ?? '');
		if (modified) {
			const after = parseDateOrNull(opts.modifiedAfter);
			if (after && modified < after) return false;
			const before = parseDateOrNull(opts.modifiedBefore);
			if (before && modified > before) return false;
		}
	}

	// ── MIME type prefix ──
	if (opts.mimeTypes.trim()) {
		const prefixes = parsePrefixes(opts.mimeTypes);
		if (prefixes.length > 0) {
			const mime = (item.mimeType ?? '').toLowerCase();
			const match = prefixes.some(p => mime.startsWith(p));
			if (!match) return false;
		}
	}

	// ── Exclude paths ──
	if (opts.excludePaths.trim() && item.relativePath) {
		const patterns = opts.excludePaths.split(',').map(p => p.trim()).filter(Boolean);
		const pathParts = item.relativePath.split('/');
		for (const pattern of patterns) {
			const re = globToRegex(pattern);
			// Check if any segment of the path matches
			if (pathParts.some(seg => re.test(seg))) return false;
			// Also test the full path
			if (re.test(item.relativePath)) return false;
		}
	}

	// ── Content Type names (SharePoint) ──
	if (opts.contentTypes && opts.contentTypes.trim()) {
		const allowedTypes = opts.contentTypes
			.split(',')
			.map(s => s.trim().toLowerCase())
			.filter(Boolean);
		if (allowedTypes.length > 0) {
			const current = (item.contentTypeName ?? '').toLowerCase();
			if (!allowedTypes.includes(current)) return false;
		}
	}

	// ── Column filters (SharePoint list-item fields) ──
	if (opts.columnFilters && opts.columnFilters.length > 0) {
		for (const rule of opts.columnFilters) {
			if (!evaluateColumnRule(item, rule)) return false;
		}
	}

	return true;
}

// ---------------------------------------------------------------------------
// Column filter evaluation
// ---------------------------------------------------------------------------

/**
 * Look up a column value on the item, checking (in order):
 *   1. spFields[column]                   — direct match
 *   2. spFields[column] variants          — case-insensitive match
 *   3. built-in synonyms                  — e.g. "ContentType" → item.contentTypeName
 */
function getColumnValue(item: FilterableItem, column: string): unknown {
	const trimmed = column.trim();
	if (!trimmed) return undefined;

	// Synonym for Content Type — allow users to write "ContentType" or "Content Type"
	const lower = trimmed.toLowerCase().replace(/\s+/g, '');
	if (lower === 'contenttype') {
		return item.contentTypeName ?? item.spFields?.ContentType ?? item.spFields?.['Content Type'];
	}

	const fields = item.spFields;
	if (!fields) return undefined;

	// Direct hit
	if (trimmed in fields) return fields[trimmed];

	// Case-insensitive match
	for (const key of Object.keys(fields)) {
		if (key.toLowerCase() === trimmed.toLowerCase()) return fields[key];
	}

	return undefined;
}

/** Convert a column value to a comparable string (empty if null/undefined). */
function toCompareString(v: unknown): string {
	if (v === null || v === undefined) return '';
	if (typeof v === 'object') {
		// SharePoint sometimes returns complex objects (lookup, user). Try common fields.
		const obj = v as Record<string, unknown>;
		if (typeof obj.LookupValue === 'string') return obj.LookupValue;
		if (typeof obj.Title === 'string') return obj.Title;
		if (typeof obj.Value === 'string') return obj.Value;
		return JSON.stringify(v);
	}
	return String(v);
}

function toNumberOrNull(v: unknown): number | null {
	if (v === null || v === undefined || v === '') return null;
	const n = typeof v === 'number' ? v : parseFloat(String(v));
	return isNaN(n) ? null : n;
}

function evaluateColumnRule(item: FilterableItem, rule: ColumnFilterRule): boolean {
	const raw = getColumnValue(item, rule.column);
	const actual = toCompareString(raw);
	const expected = rule.value ?? '';
	const cs = rule.caseSensitive ?? false;
	const a = cs ? actual : actual.toLowerCase();
	const e = cs ? expected : expected.toLowerCase();

	switch (rule.operator) {
		case 'equals':
			return a === e;
		case 'notEquals':
			return a !== e;
		case 'contains':
			return a.includes(e);
		case 'notContains':
			return !a.includes(e);
		case 'startsWith':
			return a.startsWith(e);
		case 'endsWith':
			return a.endsWith(e);
		case 'isEmpty':
			return actual.trim() === '';
		case 'isNotEmpty':
			return actual.trim() !== '';
		case 'greaterThan': {
			// Prefer numeric comparison; fall back to date; fall back to string
			const an = toNumberOrNull(raw);
			const en = toNumberOrNull(expected);
			if (an !== null && en !== null) return an > en;
			const ad = Date.parse(actual);
			const ed = Date.parse(expected);
			if (!isNaN(ad) && !isNaN(ed)) return ad > ed;
			return a > e;
		}
		case 'lessThan': {
			const an = toNumberOrNull(raw);
			const en = toNumberOrNull(expected);
			if (an !== null && en !== null) return an < en;
			const ad = Date.parse(actual);
			const ed = Date.parse(expected);
			if (!isNaN(ad) && !isNaN(ed)) return ad < ed;
			return a < e;
		}
		default:
			return true;
	}
}

/**
 * Filter an array of items, returning only those that pass all criteria.
 */
export function filterItems<T extends FilterableItem>(items: T[], opts: FileFilterOptions): T[] {
	return items.filter(item => matchesFilter(item, opts));
}
