/**
 * File download logic — converts Graph drive items into n8n binary output items.
 *
 * Each file becomes one n8n item with:
 *   json: { name, fullPath, size, lastModifiedDateTime, itemId, driveId, siteId }
 *   binary: the file content (correct mimeType + fileName)
 *
 * No file-system writes. Everything stays in memory via n8n binary helpers.
 */

import { IExecuteFunctions, INodeExecutionData } from 'n8n-workflow';
import { IGraphClient, GraphDriveItem, downloadFileContent } from './graphClient';

export interface DownloadContext {
	client: IGraphClient;
	executeFunctions: IExecuteFunctions;
	driveId: string;
	siteId: string;
}

/**
 * Build the full path of a file from its parentReference and name.
 */
function buildFullPath(item: GraphDriveItem): string {
	const parentPath = item.parentReference?.path ?? '';
	// parentReference.path looks like /drives/{driveId}/root:/folder/sub
	// Extract the part after "root:" if present
	const rootIdx = parentPath.indexOf('root:');
	const relative = rootIdx >= 0 ? parentPath.substring(rootIdx + 5) : '';
	return `${relative}/${item.name}`.replace(/^\/+/, '');
}

/**
 * Download a single file and return an n8n execution data item.
 */
export async function downloadSingleFile(
	ctx: DownloadContext,
	item: GraphDriveItem,
	itemIndex: number,
): Promise<INodeExecutionData> {
	const fullPath = buildFullPath(item);
	const mimeType = item.file?.mimeType ?? 'application/octet-stream';

	const buffer = await downloadFileContent(ctx.client, ctx.driveId, item.id);

	const binaryData = await ctx.executeFunctions.helpers.prepareBinaryData(
		buffer,
		item.name,
		mimeType,
	);

	const spFields = item.listItem?.fields ?? {};

	return {
		json: {
			name: item.name,
			fullPath,
			size: item.size,
			createdDateTime: item.createdDateTime ?? '',
			lastModifiedDateTime: item.lastModifiedDateTime,
			itemId: item.id,
			driveId: ctx.driveId,
			siteId: ctx.siteId,
			parentFolderId: item.parentReference?.id ?? '',
			parentPath: fullPath.substring(0, fullPath.lastIndexOf('/')) || '',
			webUrl: item.webUrl,
			mimeType: mimeType,
			createdByName: item.createdBy?.user?.displayName ?? '',
			createdByEmail: item.createdBy?.user?.email ?? '',
			lastModifiedByName: item.lastModifiedBy?.user?.displayName ?? '',
			lastModifiedByEmail: item.lastModifiedBy?.user?.email ?? '',
			description: item.description ?? '',
			eTag: item.eTag ?? '',
			listItemId: item.listItem?.id ?? '',
			contentTypeName: item.listItem?.contentType?.name ?? '',
			graphDownloadPath: `/drives/${ctx.driveId}/items/${item.id}/content`,
			sharePointColumns: spFields,
			...spFields,
		},
		binary: {
			data: binaryData,
		},
	};
}

/**
 * Download all files and return n8n execution data items.
 *
 * TODO Phase 2: Add option to bundle all files into a single ZIP with manifest.json
 */
export async function downloadAllFiles(
	ctx: DownloadContext,
	files: GraphDriveItem[],
	logger?: { debug: (msg: string) => void },
): Promise<INodeExecutionData[]> {
	const results: INodeExecutionData[] = [];

	for (let i = 0; i < files.length; i++) {
		const file = files[i];
		logger?.debug(
			`[SharePoint Downloader] Downloading file ${i + 1}/${files.length}: "${file.name}" (${file.size} bytes)`,
		);

		const nodeItem = await downloadSingleFile(ctx, file, i);
		results.push(nodeItem);
	}

	logger?.debug(`[SharePoint Downloader] All ${results.length} files downloaded successfully.`);
	return results;
}
