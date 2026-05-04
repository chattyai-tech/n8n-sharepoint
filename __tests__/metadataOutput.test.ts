import { GraphDriveItem } from '../src/graphClient';

/**
 * Tests that metadata-mode output fields (parentFolderId, parentPath)
 * can be correctly derived from GraphDriveItem.parentReference.
 */

function buildMetadataJson(file: GraphDriveItem, driveId: string, siteId: string) {
	const parentRefPath = file.parentReference?.path ?? '';
	const rootIdx = parentRefPath.indexOf('root:');
	const relative = rootIdx >= 0 ? parentRefPath.substring(rootIdx + 5) : '';
	const fullPath = `${relative}/${file.name}`.replace(/^\/+/, '');
	const parentPath = relative.replace(/^\/+/, '') || '';
	return {
		name: file.name,
		fullPath,
		size: file.size,
		lastModifiedDateTime: file.lastModifiedDateTime,
		itemId: file.id,
		driveId,
		siteId,
		parentFolderId: file.parentReference?.id ?? '',
		parentPath,
		webUrl: file.webUrl,
		mimeType: file.file?.mimeType ?? '',
	};
}

describe('metadata output — parentFolderId / parentPath', () => {
	it('populates parentFolderId when parentReference.id exists', () => {
		const file: GraphDriveItem = {
			id: 'file-123',
			name: 'report.pdf',
			size: 2048,
			lastModifiedDateTime: '2026-02-25T10:00:00Z',
			webUrl: 'https://contoso.sharepoint.com/sites/MySite/Shared%20Documents/Reports/report.pdf',
			file: { mimeType: 'application/pdf' },
			parentReference: {
				id: 'folder-abc',
				driveId: 'drive-1',
				path: '/drives/drive-1/root:/Reports',
			},
		};

		const json = buildMetadataJson(file, 'drive-1', 'site-1');

		expect(json.parentFolderId).toBe('folder-abc');
		expect(json.parentPath).toBe('Reports');
		expect(json.fullPath).toBe('Reports/report.pdf');
		expect(json.itemId).toBe('file-123');
		expect(json.siteId).toBe('site-1');
		expect(json.driveId).toBe('drive-1');
	});

	it('returns empty parentFolderId when parentReference is absent', () => {
		const file: GraphDriveItem = {
			id: 'file-456',
			name: 'loose.txt',
			size: 100,
			lastModifiedDateTime: '2026-01-01T00:00:00Z',
			webUrl: 'https://contoso.sharepoint.com/loose.txt',
			file: { mimeType: 'text/plain' },
		};

		const json = buildMetadataJson(file, 'drive-1', 'site-1');

		expect(json.parentFolderId).toBe('');
		expect(json.parentPath).toBe('');
		expect(json.fullPath).toBe('loose.txt');
	});

	it('returns empty parentFolderId when parentReference.id is undefined', () => {
		const file: GraphDriveItem = {
			id: 'file-789',
			name: 'data.csv',
			size: 500,
			lastModifiedDateTime: '2026-03-01T00:00:00Z',
			webUrl: 'https://contoso.sharepoint.com/data.csv',
			file: { mimeType: 'text/csv' },
			parentReference: {
				driveId: 'drive-1',
				path: '/drives/drive-1/root:/Data',
			},
		};

		const json = buildMetadataJson(file, 'drive-1', 'site-1');

		expect(json.parentFolderId).toBe('');
		expect(json.parentPath).toBe('Data');
	});

	it('handles nested folder paths correctly', () => {
		const file: GraphDriveItem = {
			id: 'file-nested',
			name: 'deep.docx',
			size: 3000,
			lastModifiedDateTime: '2026-02-20T12:00:00Z',
			webUrl: 'https://contoso.sharepoint.com/deep.docx',
			file: { mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' },
			parentReference: {
				id: 'folder-deep',
				driveId: 'drive-1',
				path: '/drives/drive-1/root:/Projects/2026/Q1',
			},
		};

		const json = buildMetadataJson(file, 'drive-1', 'site-1');

		expect(json.parentFolderId).toBe('folder-deep');
		expect(json.parentPath).toBe('Projects/2026/Q1');
		expect(json.fullPath).toBe('Projects/2026/Q1/deep.docx');
	});

	it('handles root-level files (parentReference path ends at root:)', () => {
		const file: GraphDriveItem = {
			id: 'file-root',
			name: 'readme.md',
			size: 200,
			lastModifiedDateTime: '2026-01-15T08:00:00Z',
			webUrl: 'https://contoso.sharepoint.com/readme.md',
			file: { mimeType: 'text/markdown' },
			parentReference: {
				id: 'root-folder-id',
				driveId: 'drive-1',
				path: '/drives/drive-1/root:',
			},
		};

		const json = buildMetadataJson(file, 'drive-1', 'site-1');

		expect(json.parentFolderId).toBe('root-folder-id');
		expect(json.parentPath).toBe('');
		expect(json.fullPath).toBe('readme.md');
	});
});
