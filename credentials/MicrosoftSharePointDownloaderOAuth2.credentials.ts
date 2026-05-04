import {
	IAuthenticateGeneric,
	ICredentialTestRequest,
	ICredentialType,
	INodeProperties,
} from 'n8n-workflow';

export class MicrosoftSharePointDownloaderOAuth2 implements ICredentialType {
	name = 'microsoftSharePointDownloaderOAuth2';
	displayName = 'Microsoft SharePoint Downloader OAuth2';
	extends = ['oAuth2Api'];
	documentationUrl = 'https://docs.microsoft.com/en-us/graph/auth-register-app-v2';

	properties: INodeProperties[] = [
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
			description:
				'Azure AD Tenant ID. Use "common" for multi-tenant, "organizations" for any org, or paste your specific tenant GUID.',
		},
		{
			displayName: 'Authorization URL',
			name: 'authUrl',
			type: 'hidden',
			default:
				'={{$self["tenantId"] ? "https://login.microsoftonline.com/" + $self["tenantId"] + "/oauth2/v2.0/authorize" : "https://login.microsoftonline.com/common/oauth2/v2.0/authorize"}}',
		},
		{
			displayName: 'Access Token URL',
			name: 'accessTokenUrl',
			type: 'hidden',
			default:
				'={{$self["tenantId"] ? "https://login.microsoftonline.com/" + $self["tenantId"] + "/oauth2/v2.0/token" : "https://login.microsoftonline.com/common/oauth2/v2.0/token"}}',
		},
		{
			displayName: 'Scope',
			name: 'scope',
			type: 'string',
			default: 'openid offline_access Sites.ReadWrite.All Files.ReadWrite.All Mail.Send Mail.ReadWrite',
			description:
				'Space-separated scopes. Required for full functionality: ' +
				'Sites.ReadWrite.All + Files.ReadWrite.All (SharePoint library access), ' +
				'Mail.Send (Email Archiver send-and-archive), ' +
				'Mail.ReadWrite (Email Archiver archive-by-id and MIME download via /$value). ' +
				'For read-only SharePoint usage, Sites.Read.All + Files.Read.All is enough — but the Email Archiver will fail without Mail.Read or Mail.ReadWrite.',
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

	authenticate: IAuthenticateGeneric = {
		type: 'generic',
		properties: {
			headers: {
				Authorization: '=Bearer {{$credentials.oauthTokenData.access_token}}',
			},
		},
	};

	test: ICredentialTestRequest = {
		request: {
			baseURL: 'https://graph.microsoft.com/v1.0',
			url: '/me',
		},
	};
}
