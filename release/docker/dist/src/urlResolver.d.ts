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
/**
 * Parse and normalize a SharePoint URL into its component parts.
 *
 * @throws {UrlParseError} if the URL cannot be parsed into the expected structure.
 */
export declare function parseSharePointUrl(rawUrl: string): ParsedSharePointUrl;
