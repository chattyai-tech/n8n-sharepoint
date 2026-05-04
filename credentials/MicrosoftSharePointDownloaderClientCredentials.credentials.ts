import {
	ICredentialType,
	INodeProperties,
} from 'n8n-workflow';

export class MicrosoftSharePointDownloaderClientCredentials implements ICredentialType {
	name = 'microsoftSharePointDownloaderClientCredentials';
	displayName = 'Microsoft SharePoint Downloader (Client Credentials)';
	documentationUrl = 'https://docs.microsoft.com/en-us/graph/auth-v2-service';

	properties: INodeProperties[] = [
		{
			displayName: 'Tenant ID',
			name: 'tenantId',
			type: 'string',
			default: '',
			required: true,
			description: 'Azure AD Tenant ID (Directory ID)',
		},
		{
			displayName: 'Client ID',
			name: 'clientId',
			type: 'string',
			default: '',
			required: true,
			description: 'Application (Client) ID from Azure App Registration',
		},
		{
			displayName: 'Client Secret',
			name: 'clientSecret',
			type: 'string',
			typeOptions: { password: true },
			default: '',
			required: true,
			description: 'Client Secret value from Azure App Registration',
		},
	];
}
