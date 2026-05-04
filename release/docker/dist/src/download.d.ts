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
import { IGraphClient, GraphDriveItem } from './graphClient';
export interface DownloadContext {
    client: IGraphClient;
    executeFunctions: IExecuteFunctions;
    driveId: string;
    siteId: string;
}
/**
 * Download a single file and return an n8n execution data item.
 */
export declare function downloadSingleFile(ctx: DownloadContext, item: GraphDriveItem, itemIndex: number): Promise<INodeExecutionData>;
/**
 * Download all files and return n8n execution data items.
 *
 * TODO Phase 2: Add option to bundle all files into a single ZIP with manifest.json
 */
export declare function downloadAllFiles(ctx: DownloadContext, files: GraphDriveItem[], logger?: {
    debug: (msg: string) => void;
}): Promise<INodeExecutionData[]>;
