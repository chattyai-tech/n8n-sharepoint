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
 */
/// <reference types="node" />
/// <reference types="node" />
import { IExecuteFunctions, IHttpRequestMethods } from 'n8n-workflow';
export interface GraphRequestOptions {
    method?: IHttpRequestMethods;
    /** Relative URL path appended to Graph base URL. Required unless fullUrl is set. */
    url?: string;
    qs?: Record<string, string>;
    /** If true, return raw Buffer instead of parsed JSON */
    returnBinary?: boolean;
    /** Full URL override (for @odata.nextLink pagination). Takes precedence over url. */
    fullUrl?: string;
}
export interface IGraphClient {
    request<T = unknown>(opts: GraphRequestOptions): Promise<T>;
    requestBinary(opts: GraphRequestOptions): Promise<Buffer>;
}
/**
 * Production Graph client that uses n8n's httpRequestWithAuthentication.
 */
export declare class N8nGraphClient implements IGraphClient {
    private readonly executeFunctions;
    private readonly itemIndex;
    constructor(executeFunctions: IExecuteFunctions, itemIndex: number);
    request<T = unknown>(opts: GraphRequestOptions): Promise<T>;
    requestBinary(opts: GraphRequestOptions): Promise<Buffer>;
    private doRequest;
    private parseRetryAfter;
    private sleep;
}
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
export interface GraphDriveItem {
    id: string;
    name: string;
    size: number;
    lastModifiedDateTime: string;
    webUrl: string;
    file?: {
        mimeType: string;
    };
    folder?: {
        childCount: number;
    };
    parentReference?: {
        driveId: string;
        path: string;
    };
}
export interface GraphChildrenResponse {
    value: GraphDriveItem[];
    '@odata.nextLink'?: string;
}
/**
 * Resolve a SharePoint site by hostname and site path.
 * GET /sites/{hostname}:/{sitePath}
 */
export declare function resolveSite(client: IGraphClient, hostname: string, sitePath: string): Promise<GraphSite>;
/**
 * List all drives (document libraries) for a site.
 * GET /sites/{siteId}/drives
 */
export declare function listDrives(client: IGraphClient, siteId: string): Promise<GraphDrive[]>;
/**
 * Resolve a folder item by drive ID and path.
 * GET /drives/{driveId}/root:/{folderPath}:
 * If folderPath is empty, resolves the drive root.
 */
export declare function resolveFolder(client: IGraphClient, driveId: string, folderPath: string): Promise<GraphDriveItem>;
/**
 * List children of a folder with full pagination support.
 * GET /drives/{driveId}/items/{itemId}/children
 */
export declare function listChildren(client: IGraphClient, driveId: string, itemId: string): Promise<GraphDriveItem[]>;
/**
 * Download file content as a Buffer.
 * GET /drives/{driveId}/items/{itemId}/content
 */
export declare function downloadFileContent(client: IGraphClient, driveId: string, itemId: string): Promise<Buffer>;
