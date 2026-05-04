import {
	IExecuteFunctions,
	INodeExecutionData,
	INodeType,
	INodeTypeDescription,
	NodeOperationError,
	IDataObject,
} from 'n8n-workflow';

import {
	analyzeDocument,
	OcrModel,
	OcrCredentials,
	OcrOptions,
	OcrHttpClient,
	OcrResult,
} from '../../src/ocrEngine';

export class ChattyOcr implements INodeType {
	description: INodeTypeDescription = {
		displayName: 'Chatty OCR',
		name: 'chattyOcr',
		icon: 'file:chattyocr.png',
		group: ['transform'],
		version: 1,
		subtitle: '={{$parameter["analysisMode"]}}',
		description: 'Extract text, tables, and structured data from documents and images with full Hebrew support. Powered by Chatty AI.',
		defaults: {
			name: 'Chatty OCR',
		},
		inputs: ['main'],
		outputs: ['main'],
		credentials: [
			{
				name: 'chattyOcrApi',
				required: true,
			},
		],
		properties: [
			// ---- Analysis Mode ----
			{
				displayName: 'Analysis Mode',
				name: 'analysisMode',
				type: 'options',
				noDataExpression: true,
				options: [
					{
						name: 'Read (OCR Text)',
						value: 'prebuilt-read',
						description: 'Extract all text from the document — fast OCR with full Hebrew support',
					},
					{
						name: 'Layout (Text + Tables + Structure)',
						value: 'prebuilt-layout',
						description: 'Extract text, tables, key-value pairs, and document structure with reading order',
					},
					{
						name: 'Invoice',
						value: 'prebuilt-invoice',
						description: 'Extract structured fields from invoices (vendor, amounts, line items, dates)',
					},
					{
						name: 'Receipt',
						value: 'prebuilt-receipt',
						description: 'Extract structured fields from receipts (merchant, total, items, date)',
					},
				],
				default: 'prebuilt-layout',
				description: 'Choose the type of document analysis to perform',
			},

			// ---- Input source ----
			{
				displayName: 'Input Source',
				name: 'inputSource',
				type: 'options',
				options: [
					{
						name: 'Binary from Previous Node',
						value: 'binary',
						description: 'Use binary data from a previous node (e.g. SharePoint Library Downloader)',
					},
					{
						name: 'URL',
						value: 'url',
						description: 'Analyze a document from a publicly accessible URL',
					},
				],
				default: 'binary',
			},
			{
				displayName: 'Binary Property',
				name: 'binaryProperty',
				type: 'string',
				default: 'data',
				description: 'Name of the binary property containing the document/image to analyze',
				displayOptions: {
					show: {
						inputSource: ['binary'],
					},
				},
			},
			{
				displayName: 'Document URL',
				name: 'documentUrl',
				type: 'string',
				default: '',
				placeholder: 'https://example.com/document.pdf',
				description: 'Publicly accessible URL of the document to analyze',
				displayOptions: {
					show: {
						inputSource: ['url'],
					},
				},
			},

			// ---- Language ----
			{
				displayName: 'Language Hint',
				name: 'languageHint',
				type: 'options',
				options: [
					{ name: 'Auto-Detect', value: '' },
					{ name: 'Hebrew (עברית)', value: 'he' },
					{ name: 'English', value: 'en' },
					{ name: 'Arabic (العربية)', value: 'ar' },
					{ name: 'Russian (Русский)', value: 'ru' },
					{ name: 'French (Français)', value: 'fr' },
					{ name: 'German (Deutsch)', value: 'de' },
					{ name: 'Spanish (Español)', value: 'es' },
					{ name: 'Chinese (简体中文)', value: 'zh-Hans' },
					{ name: 'Japanese (日本語)', value: 'ja' },
				],
				default: 'he',
				description: 'Primary language of the document. Improves accuracy for non-Latin scripts.',
			},

			// ---- Options ----
			{
				displayName: 'Options',
				name: 'options',
				type: 'collection',
				placeholder: 'Add Option',
				default: {},
				options: [
					{
						displayName: 'Pages',
						name: 'pages',
						type: 'string',
						default: '',
						placeholder: '1-3,5',
						description: 'Page range to analyze (e.g. "1-3,5"). Leave empty for all pages.',
					},
					{
						displayName: 'Timeout (Seconds)',
						name: 'timeoutSeconds',
						type: 'number',
						default: 120,
						typeOptions: { minValue: 10, maxValue: 600 },
						description: 'Maximum time to wait for analysis to complete',
					},
					{
						displayName: 'Include Word-Level Details',
						name: 'includeWords',
						type: 'boolean',
						default: false,
						description: 'Whether to include individual word positions and confidence scores in the output (increases output size)',
					},
					{
						displayName: 'Tables as 2D Arrays',
						name: 'tablesAsArrays',
						type: 'boolean',
						default: true,
						description: 'Whether to include tables as easy-to-use 2D string arrays (row × column)',
					},
					{
						displayName: 'Full Text Only',
						name: 'fullTextOnly',
						type: 'boolean',
						default: false,
						description: 'Whether to return only the extracted full text (minimal output, no tables/structure)',
					},
				],
			},
		],
	};

	async execute(this: IExecuteFunctions): Promise<INodeExecutionData[][]> {
		const items = this.getInputData();
		const allResults: INodeExecutionData[] = [];

		for (let itemIndex = 0; itemIndex < items.length; itemIndex++) {
			try {
				const analysisMode = this.getNodeParameter('analysisMode', itemIndex, 'prebuilt-layout') as OcrModel;
				const inputSource = this.getNodeParameter('inputSource', itemIndex, 'binary') as string;
				const languageHint = this.getNodeParameter('languageHint', itemIndex, 'he') as string;
				const optionsRaw = this.getNodeParameter('options', itemIndex, {}) as Record<string, unknown>;

				const pages = (optionsRaw.pages as string) ?? '';
				const timeoutSeconds = (optionsRaw.timeoutSeconds as number) ?? 120;
				const includeWords = (optionsRaw.includeWords as boolean) ?? false;
				const tablesAsArrays = (optionsRaw.tablesAsArrays as boolean) ?? true;
				const fullTextOnly = (optionsRaw.fullTextOnly as boolean) ?? false;

				// Get credentials
				const creds = await this.getCredentials('chattyOcrApi', itemIndex) as unknown as OcrCredentials;
				if (!creds.endpoint || !creds.apiKey) {
					throw new NodeOperationError(
						this.getNode(),
						'Chatty OCR credentials are not configured. Please add your API Endpoint and API Key.',
						{ itemIndex },
					);
				}

				const ocrOpts: OcrOptions = {
					model: analysisMode,
					languageHint,
					pages,
					timeoutSeconds,
				};

				// Build HTTP client that uses n8n's raw httpRequest
				const httpClient: OcrHttpClient = {
					request: async (opts) => {
						return this.helpers.httpRequest(opts);
					},
				};

				let ocrResult: OcrResult;

				if (inputSource === 'binary') {
					// Get binary data from previous node
					const binaryProperty = this.getNodeParameter('binaryProperty', itemIndex, 'data') as string;
					const binaryData = this.helpers.assertBinaryData(itemIndex, binaryProperty);

					let fileBuffer: Buffer;
					if (binaryData.id) {
						// Large files stored in binary data manager
						const stream = await this.helpers.getBinaryStream(binaryData.id);
						const chunks: Buffer[] = [];
						for await (const chunk of stream) {
							chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
						}
						fileBuffer = Buffer.concat(chunks);
					} else {
						fileBuffer = Buffer.from(binaryData.data, 'base64');
					}

					const contentType = binaryData.mimeType || 'application/octet-stream';

					this.logger.debug(
						`[Chatty OCR] Analyzing ${binaryData.fileName ?? 'document'} (${fileBuffer.length} bytes, ${contentType}) with model ${analysisMode}`,
					);

					ocrResult = await analyzeDocument(
						httpClient,
						creds,
						fileBuffer,
						contentType,
						ocrOpts,
						this.logger,
					);
				} else {
					// URL mode — send as JSON body with urlSource
					const documentUrl = this.getNodeParameter('documentUrl', itemIndex, '') as string;
					if (!documentUrl) {
						throw new NodeOperationError(
							this.getNode(),
							'Document URL is required when input source is URL.',
							{ itemIndex },
						);
					}

					this.logger.debug(
						`[Chatty OCR] Analyzing URL: ${documentUrl} with model ${analysisMode}`,
					);

					// For URL mode, we send JSON body instead of binary
					const endpoint = creds.endpoint.replace(/\/+$/, '');
					let analyzeUrl = `${endpoint}/documentintelligence/documentModels/${analysisMode}:analyze?api-version=2024-11-30`;
					if (languageHint) analyzeUrl += `&locale=${languageHint}`;
					if (pages) analyzeUrl += `&pages=${pages}`;
					if (analysisMode === 'prebuilt-layout') analyzeUrl += '&features=keyValuePairs';

					const submitResponse = await httpClient.request({
						method: 'POST',
						url: analyzeUrl,
						headers: {
							'Ocp-Apim-Subscription-Key': creds.apiKey,
							'Content-Type': 'application/json',
							...(creds.clientId ? { 'X-Client-Id': creds.clientId } : {}),
						},
						body: JSON.stringify({ urlSource: documentUrl }),
						returnFullResponse: true,
						json: false,
						ignoreHttpStatusErrors: true,
					} as any);

					let operationLocation = submitResponse.headers?.['operation-location']
						?? submitResponse.headers?.['Operation-Location'];

					// Rewrite polling URL to use configured endpoint (proxy-compatible)
					if (operationLocation) {
						try {
							const opUrl = new URL(operationLocation);
							const cfgUrl = new URL(endpoint);
							opUrl.protocol = cfgUrl.protocol;
							opUrl.host = cfgUrl.host;
							operationLocation = opUrl.toString();
						} catch { /* use as-is */ }
					}

					if (!operationLocation) {
						throw new NodeOperationError(
							this.getNode(),
							`Chatty OCR: Failed to submit URL for analysis. Status: ${submitResponse.statusCode}`,
							{ itemIndex },
						);
					}

					// Poll for result
					const startTime = Date.now();
					const timeoutMs = timeoutSeconds * 1000;
					let result: any;

					while (true) {
						if (Date.now() - startTime > timeoutMs) {
							throw new NodeOperationError(
								this.getNode(),
								`Chatty OCR: Analysis timed out after ${timeoutSeconds} seconds.`,
								{ itemIndex },
							);
						}

						await new Promise(resolve => setTimeout(resolve, 1500));

						const pollResponse = await httpClient.request({
							method: 'GET',
							url: operationLocation,
							headers: {
								'Ocp-Apim-Subscription-Key': creds.apiKey,
								...(creds.clientId ? { 'X-Client-Id': creds.clientId } : {}),
							},
							json: true,
						});

						if (pollResponse.status === 'succeeded') {
							result = pollResponse.analyzeResult;
							break;
						} else if (pollResponse.status === 'failed') {
							throw new NodeOperationError(
								this.getNode(),
								`Chatty OCR: Analysis failed. ${JSON.stringify(pollResponse.error ?? {})}`,
								{ itemIndex },
							);
						}
					}

					// Parse using the same engine
					const processingTimeMs = Date.now() - startTime;
					ocrResult = {
						fullText: result.content ?? '',
						pages: (result.pages ?? []).map((p: any) => ({
							pageNumber: p.pageNumber,
							width: p.width,
							height: p.height,
							unit: p.unit ?? 'pixel',
							lines: (p.lines ?? []).map((l: any) => ({
								content: l.content,
								boundingBox: l.polygon,
							})),
							words: (p.words ?? []).map((w: any) => ({
								content: w.content,
								confidence: w.confidence ?? 0,
								boundingBox: w.polygon,
							})),
						})),
						tables: (result.tables ?? []).map((t: any) => {
							const cells = (t.cells ?? []).map((c: any) => ({
								rowIndex: c.rowIndex,
								columnIndex: c.columnIndex,
								content: c.content ?? '',
								rowSpan: c.rowSpan,
								columnSpan: c.columnSpan,
								kind: c.kind,
							}));
							const asArray: string[][] = [];
							for (let r = 0; r < t.rowCount; r++) {
								asArray[r] = new Array(t.columnCount).fill('');
							}
							for (const cell of cells) {
								if (cell.rowIndex < t.rowCount && cell.columnIndex < t.columnCount) {
									asArray[cell.rowIndex][cell.columnIndex] = cell.content;
								}
							}
							return { rowCount: t.rowCount, columnCount: t.columnCount, cells, asArray };
						}),
						keyValuePairs: (result.keyValuePairs ?? []).map((kv: any) => ({
							key: kv.key?.content ?? '',
							value: kv.value?.content ?? '',
							confidence: kv.confidence ?? 0,
						})),
						paragraphs: (result.paragraphs ?? []).map((p: any) => ({
							content: p.content ?? '',
							role: p.role,
							boundingBox: p.boundingRegions?.[0]?.polygon,
						})),
						documentFields: [],
						languages: (result.languages ?? []).map((l: any) => ({
							locale: l.locale ?? '',
							confidence: l.confidence ?? 0,
						})),
						model: analysisMode,
						processingTimeMs,
					};

					// Extract document fields for invoice/receipt
					if (result.documents && result.documents.length > 0) {
						const doc = result.documents[0];
						const fields = doc.fields ?? {};
						for (const [fieldName, fieldData] of Object.entries(fields)) {
							const fd = fieldData as any;
							ocrResult.documentFields.push({
								fieldName,
								value: fd.valueString ?? fd.valueNumber ?? fd.valueDate
									?? fd.valueCurrency ?? fd.valueAddress ?? fd.value ?? null,
								content: fd.content ?? '',
								confidence: fd.confidence ?? 0,
							});
						}
					}
				}

				// Build output
				const outputJson: IDataObject = {};

				if (fullTextOnly) {
					outputJson.text = ocrResult.fullText;
					outputJson.model = ocrResult.model;
					outputJson.processingTimeMs = ocrResult.processingTimeMs;
				} else {
					outputJson.text = ocrResult.fullText;
					outputJson.pageCount = ocrResult.pages.length;
					outputJson.model = ocrResult.model;
					outputJson.processingTimeMs = ocrResult.processingTimeMs;

					if (ocrResult.languages.length > 0) {
						outputJson.detectedLanguages = ocrResult.languages as unknown as IDataObject[];
					}

					// Pages — strip word-level detail unless requested
					outputJson.pages = ocrResult.pages.map(page => {
						const pageOut: IDataObject = {
							pageNumber: page.pageNumber,
							width: page.width,
							height: page.height,
							lineCount: page.lines.length,
							lines: page.lines.map(l => l.content),
						};
						if (includeWords) {
							pageOut.words = page.words as unknown as IDataObject[];
						}
						return pageOut;
					}) as unknown as IDataObject[];

					// Tables
					if (ocrResult.tables.length > 0) {
						outputJson.tableCount = ocrResult.tables.length;
						outputJson.tables = ocrResult.tables.map(t => {
							const tableOut: IDataObject = {
								rowCount: t.rowCount,
								columnCount: t.columnCount,
							};
							if (tablesAsArrays) {
								tableOut.data = t.asArray as unknown as IDataObject;
							}
							tableOut.cells = t.cells as unknown as IDataObject[];
							return tableOut;
						}) as unknown as IDataObject[];
					}

					// Key-value pairs
					if (ocrResult.keyValuePairs.length > 0) {
						outputJson.keyValuePairs = ocrResult.keyValuePairs as unknown as IDataObject[];
						// Also provide as a flat dictionary for easy access
						const kvDict: IDataObject = {};
						for (const kv of ocrResult.keyValuePairs) {
							if (kv.key) kvDict[kv.key] = kv.value;
						}
						outputJson.keyValueDict = kvDict;
					}

					// Paragraphs
					if (ocrResult.paragraphs.length > 0) {
						outputJson.paragraphs = ocrResult.paragraphs.map(p => ({
							content: p.content,
							role: p.role ?? 'body',
						})) as unknown as IDataObject[];
					}

					// Document fields (invoice/receipt)
					if (ocrResult.documentFields.length > 0) {
						outputJson.documentFields = ocrResult.documentFields as unknown as IDataObject[];
						// Also as flat dictionary
						const fieldDict: IDataObject = {};
						for (const f of ocrResult.documentFields) {
							fieldDict[f.fieldName] = f.value as IDataObject;
						}
						outputJson.fields = fieldDict;
					}
				}

				// Carry forward the input item's binary data
				const outputItem: INodeExecutionData = { json: outputJson };
				if (items[itemIndex].binary) {
					outputItem.binary = items[itemIndex].binary;
				}

				allResults.push(outputItem);

			} catch (error: unknown) {
				if (error instanceof NodeOperationError) throw error;
				if (error instanceof Error) {
					throw new NodeOperationError(this.getNode(), error.message, { itemIndex });
				}
				throw new NodeOperationError(this.getNode(), String(error), { itemIndex });
			}
		}

		return [allResults];
	}
}
