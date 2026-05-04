import { parseSharePointUrl, ParsedSharePointUrl } from '../src/urlResolver';
import { UrlParseError } from '../src/errors';

describe('parseSharePointUrl', () => {
	// --- Classic URLs ---

	it('parses a classic Shared Documents URL with subfolder', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/Reports/Q1',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: 'Reports/Q1',
		});
	});

	it('parses a classic URL pointing to library root (no subfolder)', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: '',
		});
	});

	it('parses a classic URL with /teams/ site path', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/teams/Engineering/Documents/Specs',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/teams/Engineering',
			libraryName: 'Documents',
			folderPath: 'Specs',
		});
	});

	it('parses a URL with only the site path (no library)', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: '',
			folderPath: '',
		});
	});

	it('handles trailing slash', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: '',
		});
	});

	// --- ?id= query parameter URLs ---

	it('parses a URL with ?id= parameter', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite/Forms/AllItems.aspx?id=%2Fsites%2FMySite%2FShared%20Documents%2FArchive%2F2024',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: 'Archive/2024',
		});
	});

	it('parses a ?id= URL pointing to library root', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/_layouts/15/Doc.aspx?id=%2Fsites%2FProjectX%2FShared%20Documents',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/ProjectX',
			libraryName: 'Shared Documents',
			folderPath: '',
		});
	});

	// --- Modern sharing links (/:f:/r/) ---

	it('parses a modern /:f:/r/ sharing link', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/:f:/r/sites/MySite/Shared%20Documents/Projects',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: 'Projects',
		});
	});

	it('parses a modern /:f:/s/ sharing link', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/:f:/s/sites/TeamSite/Documents/Deliverables',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/TeamSite',
			libraryName: 'Documents',
			folderPath: 'Deliverables',
		});
	});

	// --- Edge cases and special domains ---

	it('works with .sharepoint.us (GCC) domain', () => {
		const result = parseSharePointUrl(
			'https://agency.sharepoint.us/sites/GovSite/Shared%20Documents/Classified',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'agency.sharepoint.us',
			sitePath: '/sites/GovSite',
			libraryName: 'Shared Documents',
			folderPath: 'Classified',
		});
	});

	it('works with .sharepoint.de domain', () => {
		const result = parseSharePointUrl(
			'https://firma.sharepoint.de/sites/DESite/Shared%20Documents',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'firma.sharepoint.de',
			sitePath: '/sites/DESite',
			libraryName: 'Shared Documents',
			folderPath: '',
		});
	});

	it('strips /Forms/AllItems.aspx from path', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/Forms/AllItems.aspx',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: '',
		});
	});

	it('handles deeply nested folder paths', () => {
		const result = parseSharePointUrl(
			'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/A/B/C/D/E',
		);
		expect(result).toEqual<ParsedSharePointUrl>({
			hostname: 'contoso.sharepoint.com',
			sitePath: '/sites/MySite',
			libraryName: 'Shared Documents',
			folderPath: 'A/B/C/D/E',
		});
	});

	// --- Error cases ---

	it('throws on empty URL', () => {
		expect(() => parseSharePointUrl('')).toThrow(UrlParseError);
	});

	it('throws on non-SharePoint hostname', () => {
		expect(() =>
			parseSharePointUrl('https://example.com/sites/MySite/Documents'),
		).toThrow(UrlParseError);
	});

	it('throws on invalid URL', () => {
		expect(() => parseSharePointUrl('not-a-url')).toThrow(UrlParseError);
	});

	it('throws when no /sites/ or /teams/ path found', () => {
		expect(() =>
			parseSharePointUrl('https://contoso.sharepoint.com/something/else'),
		).toThrow(UrlParseError);
	});
});
