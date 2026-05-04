"use strict";
/**
 * Custom error types for SharePoint Library Downloader.
 * Provides user-friendly error messages for common failure scenarios.
 */
Object.defineProperty(exports, "__esModule", { value: true });
exports.mapGraphError = exports.GraphApiError = exports.MaxFilesReachedError = exports.InsufficientPermissionsError = exports.FolderNotFoundError = exports.DriveAmbiguousError = exports.DriveNotFoundError = exports.SiteNotFoundError = exports.UrlParseError = exports.SharePointDownloaderError = void 0;
class SharePointDownloaderError extends Error {
    constructor(message, statusCode, context) {
        super(message);
        this.name = 'SharePointDownloaderError';
        this.statusCode = statusCode;
        this.context = context;
    }
}
exports.SharePointDownloaderError = SharePointDownloaderError;
class UrlParseError extends SharePointDownloaderError {
    constructor(message, context) {
        super(message, undefined, context);
        this.name = 'UrlParseError';
    }
}
exports.UrlParseError = UrlParseError;
class SiteNotFoundError extends SharePointDownloaderError {
    constructor(hostname, sitePath) {
        super(`SharePoint site not found. Could not resolve site at hostname "${hostname}" with path "${sitePath}". ` +
            `Please verify the URL points to an existing SharePoint site you have access to.`, 404, { hostname, sitePath });
        this.name = 'SiteNotFoundError';
    }
}
exports.SiteNotFoundError = SiteNotFoundError;
class DriveNotFoundError extends SharePointDownloaderError {
    constructor(libraryName, availableDrives) {
        const driveList = availableDrives.length > 0
            ? `Available document libraries: ${availableDrives.map(d => `"${d}"`).join(', ')}`
            : 'No document libraries found on this site.';
        super(`Document library "${libraryName}" not found. ${driveList}. ` +
            `Please adjust the URL to match an existing library name.`, 404, { libraryName, availableDrives });
        this.name = 'DriveNotFoundError';
    }
}
exports.DriveNotFoundError = DriveNotFoundError;
class DriveAmbiguousError extends SharePointDownloaderError {
    constructor(availableDrives) {
        super(`Multiple document libraries found and none could be auto-selected. ` +
            `Available libraries: ${availableDrives.map(d => `"${d}"`).join(', ')}. ` +
            `Please include the library name in your URL (e.g. /Shared%20Documents/folder).`, 400, { availableDrives });
        this.name = 'DriveAmbiguousError';
    }
}
exports.DriveAmbiguousError = DriveAmbiguousError;
class FolderNotFoundError extends SharePointDownloaderError {
    constructor(folderPath) {
        super(`Folder not found at path "${folderPath}" within the selected document library. ` +
            `Please check the URL path and ensure the folder exists.`, 404, { folderPath });
        this.name = 'FolderNotFoundError';
    }
}
exports.FolderNotFoundError = FolderNotFoundError;
class InsufficientPermissionsError extends SharePointDownloaderError {
    constructor(detail) {
        super(`Insufficient permissions to access the requested resource. ` +
            `Ensure your Azure AD app registration has Sites.Read.All and Files.Read.All permissions, ` +
            `and that admin consent has been granted.` +
            (detail ? ` Detail: ${detail}` : ''), 403);
        this.name = 'InsufficientPermissionsError';
    }
}
exports.InsufficientPermissionsError = InsufficientPermissionsError;
class MaxFilesReachedError extends SharePointDownloaderError {
    constructor(maxFiles, totalFound) {
        super(`Max files limit reached. Found ${totalFound} files but the limit is set to ${maxFiles}. ` +
            `Increase the "Max Files" parameter or narrow down the folder/filters to process all files.`, undefined, { maxFiles, totalFound });
        this.name = 'MaxFilesReachedError';
    }
}
exports.MaxFilesReachedError = MaxFilesReachedError;
class GraphApiError extends SharePointDownloaderError {
    constructor(message, statusCode, graphErrorCode) {
        super(`Microsoft Graph API error (${statusCode}): ${message}` +
            (graphErrorCode ? ` [${graphErrorCode}]` : ''), statusCode, { graphErrorCode });
        this.name = 'GraphApiError';
    }
}
exports.GraphApiError = GraphApiError;
/**
 * Map a raw Graph API error response to a user-friendly error.
 */
function mapGraphError(statusCode, body) {
    const msg = body?.error?.message || 'Unknown error';
    const code = body?.error?.code;
    switch (statusCode) {
        case 401:
            return new InsufficientPermissionsError('Authentication failed or token expired. Please reconnect your credentials.');
        case 403:
            return new InsufficientPermissionsError(msg);
        case 404:
            return new GraphApiError(msg, 404, code);
        case 429:
        case 503:
            return new GraphApiError(`Service throttled or temporarily unavailable: ${msg}`, statusCode, code);
        default:
            return new GraphApiError(msg, statusCode, code);
    }
}
exports.mapGraphError = mapGraphError;
//# sourceMappingURL=errors.js.map