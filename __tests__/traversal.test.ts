import { globToRegex, matchesExtensions, matchesFilenameFilter } from '../src/traversal';

describe('globToRegex', () => {
	it('converts simple wildcard', () => {
		const re = globToRegex('*.pdf');
		expect(re.test('report.pdf')).toBe(true);
		expect(re.test('report.docx')).toBe(false);
	});

	it('converts ? wildcard', () => {
		const re = globToRegex('file?.txt');
		expect(re.test('file1.txt')).toBe(true);
		expect(re.test('fileAB.txt')).toBe(false);
	});

	it('is case-insensitive', () => {
		const re = globToRegex('*.PDF');
		expect(re.test('report.pdf')).toBe(true);
	});

	it('escapes regex special chars', () => {
		const re = globToRegex('file(1).txt');
		expect(re.test('file(1).txt')).toBe(true);
		expect(re.test('file1.txt')).toBe(false);
	});
});

describe('matchesExtensions', () => {
	it('returns true for empty allowlist', () => {
		expect(matchesExtensions('file.pdf', '')).toBe(true);
		expect(matchesExtensions('file.pdf', '  ')).toBe(true);
	});

	it('matches a single extension', () => {
		expect(matchesExtensions('report.pdf', 'pdf')).toBe(true);
		expect(matchesExtensions('report.docx', 'pdf')).toBe(false);
	});

	it('matches multiple extensions', () => {
		expect(matchesExtensions('report.xlsx', 'pdf,docx,xlsx')).toBe(true);
		expect(matchesExtensions('image.png', 'pdf,docx,xlsx')).toBe(false);
	});

	it('handles leading dots in extensions', () => {
		expect(matchesExtensions('report.pdf', '.pdf,.docx')).toBe(true);
	});

	it('is case-insensitive', () => {
		expect(matchesExtensions('report.PDF', 'pdf')).toBe(true);
	});
});

describe('matchesFilenameFilter', () => {
	it('returns true for empty filter', () => {
		expect(matchesFilenameFilter('anything.txt', '')).toBe(true);
	});

	it('matches glob pattern', () => {
		expect(matchesFilenameFilter('Report_2024.pdf', 'Report_*.pdf')).toBe(true);
		expect(matchesFilenameFilter('Summary_2024.pdf', 'Report_*.pdf')).toBe(false);
	});

	it('matches any file with wildcard', () => {
		expect(matchesFilenameFilter('anything.txt', '*')).toBe(true);
	});
});
