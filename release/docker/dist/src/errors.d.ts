/**
 * Custom error types for SharePoint Library Downloader.
 * Provides user-friendly error messages for common failure scenarios.
 */
export declare class SharePointDownloaderError extends Error {
    readonly statusCode?: number;
    readonly context?: Record<string, unknown>;
    constructor(message: string, statusCode?: number, context?: Record<string, unknown>);
}
export declare class UrlParseError extends SharePointDownloaderError {
    constructor(message: string, context?: Record<string, unknown>);
}
export declare class SiteNotFoundError extends SharePointDownloaderError {
    constructor(hostname: string, sitePath: string);
}
export declare class DriveNotFoundError extends SharePointDownloaderError {
    constructor(libraryName: string, availableDrives: string[]);
}
export declare class DriveAmbiguousError extends SharePointDownloaderError {
    constructor(availableDrives: string[]);
}
export declare class FolderNotFoundError extends SharePointDownloaderError {
    constructor(folderPath: string);
}
export declare class InsufficientPermissionsError extends SharePointDownloaderError {
    constructor(detail?: string);
}
export declare class MaxFilesReachedError extends SharePointDownloaderError {
    constructor(maxFiles: number, totalFound: number);
}
export declare class GraphApiError extends SharePointDownloaderError {
    constructor(message: string, statusCode: number, graphErrorCode?: string);
}
/**
 * Map a raw Graph API error response to a user-friendly error.
 */
export declare function mapGraphError(statusCode: number, body?: {
    error?: {
        code?: string;
        message?: string;
    };
}): SharePointDownloaderError;
