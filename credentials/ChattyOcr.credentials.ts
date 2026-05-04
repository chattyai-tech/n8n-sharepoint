import {
	ICredentialType,
	INodeProperties,
} from 'n8n-workflow';

export class ChattyOcr implements ICredentialType {
	name = 'chattyOcrApi';
	displayName = 'Chatty OCR API';
	documentationUrl = 'https://chattyai.com/docs/ocr';

	properties: INodeProperties[] = [
		{
			displayName: 'API Endpoint',
			name: 'endpoint',
			type: 'string',
			default: '',
			required: true,
			placeholder: 'https://your-instance.cognitiveservices.azure.com',
			description: 'Chatty OCR service endpoint URL',
		},
		{
			displayName: 'API Key',
			name: 'apiKey',
			type: 'string',
			typeOptions: { password: true },
			default: '',
			required: true,
			description: 'Chatty OCR API key for authentication',
		},
		{
			displayName: 'Client ID',
			name: 'clientId',
			type: 'string',
			default: '',
			required: true,
			placeholder: 'acme-corp',
			description: 'Unique identifier for the client. Used for usage tracking and billing.',
		},
	];
}
