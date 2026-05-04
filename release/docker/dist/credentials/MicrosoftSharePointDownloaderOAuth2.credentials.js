"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.MicrosoftSharePointDownloaderOAuth2 = void 0;
class MicrosoftSharePointDownloaderOAuth2 {
    constructor() {
        this.name = 'microsoftSharePointDownloaderOAuth2';
        this.displayName = 'Microsoft SharePoint Downloader OAuth2';
        this.extends = ['oAuth2Api'];
        this.documentationUrl = 'https://docs.microsoft.com/en-us/graph/auth-register-app-v2';
        this.properties = [
            {
                displayName: 'Grant Type',
                name: 'grantType',
                type: 'hidden',
                default: 'authorizationCode',
            },
            {
                displayName: 'Tenant ID',
                name: 'tenantId',
                type: 'string',
                default: 'common',
                description: 'Azure AD Tenant ID. Use "common" for multi-tenant, "organizations" for any org, or paste your specific tenant GUID.',
            },
            {
                displayName: 'Authorization URL',
                name: 'authUrl',
                type: 'hidden',
                default: '={{$self["tenantId"] ? "https://login.microsoftonline.com/" + $self["tenantId"] + "/oauth2/v2.0/authorize" : "https://login.microsoftonline.com/common/oauth2/v2.0/authorize"}}',
            },
            {
                displayName: 'Access Token URL',
                name: 'accessTokenUrl',
                type: 'hidden',
                default: '={{$self["tenantId"] ? "https://login.microsoftonline.com/" + $self["tenantId"] + "/oauth2/v2.0/token" : "https://login.microsoftonline.com/common/oauth2/v2.0/token"}}',
            },
            {
                displayName: 'Scope',
                name: 'scope',
                type: 'string',
                default: 'openid offline_access Sites.Read.All Files.Read.All',
                description: 'Space-separated scopes. Defaults cover reading SharePoint sites and files. Add Sites.ReadWrite.All or Files.ReadWrite.All if needed.',
            },
            {
                displayName: 'Auth URI Query Parameters',
                name: 'authQueryParameters',
                type: 'hidden',
                default: 'response_type=code',
            },
            {
                displayName: 'Authentication',
                name: 'authentication',
                type: 'hidden',
                default: 'body',
            },
        ];
        this.authenticate = {
            type: 'generic',
            properties: {
                headers: {
                    Authorization: '=Bearer {{$credentials.oauthTokenData.access_token}}',
                },
            },
        };
        this.test = {
            request: {
                baseURL: 'https://graph.microsoft.com/v1.0',
                url: '/me',
            },
        };
    }
}
exports.MicrosoftSharePointDownloaderOAuth2 = MicrosoftSharePointDownloaderOAuth2;
//# sourceMappingURL=MicrosoftSharePointDownloaderOAuth2.credentials.js.map