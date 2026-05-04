/**
 * Chatty OCR engine — wraps the document analysis API.
 *
 * Supports:
 *   - Read (OCR text extraction)
 *   - Layout (text + tables + structure + key-value pairs)
 *   - Prebuilt Invoice
 *   - Prebuilt Receipt
 *
 * Flow: submit document → poll for result → parse structured output.
 */

import { IHttpRequestOptions } from 'n8n-workflow';

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

export type OcrModel = 'prebuilt-read' | 'prebuilt-layout' | 'prebuilt-invoice' | 'prebuilt-receipt';

export interface OcrCredentials {
	endpoint: string;
	apiKey: string;
	clientId: string;
}

export interface OcrOptions {
	model: OcrModel;
	/** Language hint (e.g. "he" for Hebrew, "en" for English). Empty = auto-detect. */
	languageHint: string;
	/** Pages to analyze (e.g. "1-3,5"). Empty = all pages. */
	pages: string;
	/** Max seconds to wait for the result before timing out */
	timeoutSeconds: number;
}

export interface OcrPageResult {
	pageNumber: number;
	width: number;
	height: number;
	unit: string;
	lines: Array<{
		content: string;
		boundingBox?: number[];
	}>;
	words: Array<{
		content: string;
		confidence: number;
		boundingBox?: number[];
	}>;
}

export interface OcrTableCell {
	rowIndex: number;
	columnIndex: number;
	content: string;
	rowSpan?: number;
	columnSpan?: number;
	kind?: string;
}

export interface OcrTable {
	rowCount: number;
	columnCount: number;
	cells: OcrTableCell[];
	/** Table as a 2D array of strings for easy consumption */
	asArray: string[][];
}

export interface OcrKeyValuePair {
	key: string;
	value: string;
	confidence: number;
}

export interface OcrParagraph {
	content: string;
	role?: string;
	boundingBox?: number[];
}

export interface OcrInvoiceField {
	fieldName: string;
	value: unknown;
	content: string;
	confidence: number;
}

export interface OcrResult {
	/** Full extracted text from all pages */
	fullText: string;
	/** Per-page results */
	pages: OcrPageResult[];
	/** Extracted tables (layout and prebuilt models) */
	tables: OcrTable[];
	/** Key-value pairs (layout model) */
	keyValuePairs: OcrKeyValuePair[];
	/** Paragraphs with roles (layout model) */
	paragraphs: OcrParagraph[];
	/** Document fields (invoice/receipt models) */
	documentFields: OcrInvoiceField[];
	/** Languages detected */
	languages: Array<{ locale: string; confidence: number }>;
	/** The model used */
	model: string;
	/** Processing time in ms */
	processingTimeMs: number;
}

// ---------------------------------------------------------------------------
// HTTP helper interface (to decouple from n8n)
// ---------------------------------------------------------------------------

export interface OcrHttpClient {
	request(opts: IHttpRequestOptions): Promise<any>;
}

// ---------------------------------------------------------------------------
// Core engine
// ---------------------------------------------------------------------------

const API_VERSION = '2024-11-30';
const POLL_INTERVAL_MS = 1500;

/**
 * Submit a document for analysis and wait for the result.
 */
export async function analyzeDocument(
	http: OcrHttpClient,
	creds: OcrCredentials,
	fileBuffer: Buffer,
	contentType: string,
	options: OcrOptions,
	logger?: { debug: (msg: string) => void },
): Promise<OcrResult> {
	const startTime = Date.now();
	const endpoint = creds.endpoint.replace(/\/+$/, '');

	// Build the analyze URL
	let analyzeUrl = `${endpoint}/documentintelligence/documentModels/${options.model}:analyze?api-version=${API_VERSION}`;
	if (options.languageHint) {
		analyzeUrl += `&locale=${options.languageHint}`;
	}
	if (options.pages) {
		analyzeUrl += `&pages=${options.pages}`;
	}

	// Add features based on model
	if (options.model === 'prebuilt-layout') {
		analyzeUrl += '&features=keyValuePairs';
	}

	logger?.debug(`[Chatty OCR] Submitting document to ${options.model}...`);

	// Step 1: Submit the document
	const submitResponse = await http.request({
		method: 'POST',
		url: analyzeUrl,
		headers: {
			'Ocp-Apim-Subscription-Key': creds.apiKey,
			'Content-Type': contentType,
			...(creds.clientId ? { 'X-Client-Id': creds.clientId } : {}),
		},
		body: fileBuffer,
		returnFullResponse: true,
		json: false,
		encoding: 'arraybuffer',
		ignoreHttpStatusErrors: true,
	} as any);

	// Extract the operation-location header for polling
	let operationLocation = submitResponse.headers?.['operation-location']
		?? submitResponse.headers?.['Operation-Location'];

	// Rewrite the polling URL to use the configured endpoint instead of Azure's
	// direct URL. This is critical when using a proxy (e.g. LiteLLM) — Azure
	// returns an Operation-Location pointing to itself, but we need polling
	// requests to go through the same proxy endpoint with the same API key.
	if (operationLocation) {
		try {
			const opUrl = new URL(operationLocation);
			const cfgUrl = new URL(endpoint);
			opUrl.protocol = cfgUrl.protocol;
			opUrl.host = cfgUrl.host;
			operationLocation = opUrl.toString();
		} catch {
			// If URL parsing fails, use as-is
		}
	}

	if (!operationLocation) {
		// Check if there's an error in the response body
		let errorBody = '';
		try {
			errorBody = typeof submitResponse.body === 'string'
				? submitResponse.body
				: JSON.stringify(submitResponse.body);
		} catch { /* ignore */ }
		throw new Error(
			`Chatty OCR: Failed to submit document. Status: ${submitResponse.statusCode}. ${errorBody}`,
		);
	}

	logger?.debug(`[Chatty OCR] Document submitted. Polling for result...`);

	// Step 2: Poll until completion
	const timeoutMs = options.timeoutSeconds * 1000;
	let result: any;

	while (true) {
		const elapsed = Date.now() - startTime;
		if (elapsed > timeoutMs) {
			throw new Error(
				`Chatty OCR: Analysis timed out after ${options.timeoutSeconds} seconds. The document may be too large or complex.`,
			);
		}

		await sleep(POLL_INTERVAL_MS);

		const pollResponse = await http.request({
			method: 'GET',
			url: operationLocation,
			headers: {
				'Ocp-Apim-Subscription-Key': creds.apiKey,
				...(creds.clientId ? { 'X-Client-Id': creds.clientId } : {}),
			},
			json: true,
		});

		const status = pollResponse.status;
		logger?.debug(`[Chatty OCR] Poll status: ${status}`);

		if (status === 'succeeded') {
			result = pollResponse.analyzeResult;
			break;
		} else if (status === 'failed') {
			const errorInfo = JSON.stringify(pollResponse.error ?? pollResponse);
			throw new Error(`Chatty OCR: Analysis failed. ${errorInfo}`);
		}
		// status === 'running' or 'notStarted' → keep polling
	}

	const processingTimeMs = Date.now() - startTime;
	logger?.debug(`[Chatty OCR] Analysis complete in ${processingTimeMs}ms`);

	// Step 3: Parse the result into our clean structure
	return parseAnalyzeResult(result, options.model, processingTimeMs);
}

// ---------------------------------------------------------------------------
// Result parser
// ---------------------------------------------------------------------------

function parseAnalyzeResult(raw: any, model: string, processingTimeMs: number): OcrResult {
	const fullText = raw.content ?? '';

	// Pages
	const pages: OcrPageResult[] = (raw.pages ?? []).map((p: any) => ({
		pageNumber: p.pageNumber,
		width: p.width,
		height: p.height,
		unit: p.unit ?? 'pixel',
		lines: (p.lines ?? []).map((l: any) => ({
			content: l.content,
			boundingBox: l.polygon ?? l.boundingRegions?.[0]?.polygon,
		})),
		words: (p.words ?? []).map((w: any) => ({
			content: w.content,
			confidence: w.confidence ?? 0,
			boundingBox: w.polygon ?? w.boundingRegions?.[0]?.polygon,
		})),
	}));

	// Tables
	const tables: OcrTable[] = (raw.tables ?? []).map((t: any) => {
		const cells: OcrTableCell[] = (t.cells ?? []).map((c: any) => ({
			rowIndex: c.rowIndex,
			columnIndex: c.columnIndex,
			content: c.content ?? '',
			rowSpan: c.rowSpan,
			columnSpan: c.columnSpan,
			kind: c.kind,
		}));

		// Build 2D array
		const asArray: string[][] = [];
		for (let r = 0; r < t.rowCount; r++) {
			asArray[r] = new Array(t.columnCount).fill('');
		}
		for (const cell of cells) {
			if (cell.rowIndex < t.rowCount && cell.columnIndex < t.columnCount) {
				asArray[cell.rowIndex][cell.columnIndex] = cell.content;
			}
		}

		return {
			rowCount: t.rowCount,
			columnCount: t.columnCount,
			cells,
			asArray,
		};
	});

	// Key-value pairs
	const keyValuePairs: OcrKeyValuePair[] = (raw.keyValuePairs ?? []).map((kv: any) => ({
		key: kv.key?.content ?? '',
		value: kv.value?.content ?? '',
		confidence: kv.confidence ?? 0,
	}));

	// Paragraphs
	const paragraphs: OcrParagraph[] = (raw.paragraphs ?? []).map((p: any) => ({
		content: p.content ?? '',
		role: p.role,
		boundingBox: p.boundingRegions?.[0]?.polygon,
	}));

	// Document fields (invoice/receipt)
	const documentFields: OcrInvoiceField[] = [];
	if (raw.documents && raw.documents.length > 0) {
		const doc = raw.documents[0];
		const fields = doc.fields ?? {};
		for (const [fieldName, fieldData] of Object.entries(fields)) {
			const fd = fieldData as any;
			documentFields.push({
				fieldName,
				value: fd.valueString ?? fd.valueNumber ?? fd.valueDate
					?? fd.valueCurrency ?? fd.valueAddress ?? fd.value ?? null,
				content: fd.content ?? '',
				confidence: fd.confidence ?? 0,
			});
		}
	}

	// Languages
	const languages: Array<{ locale: string; confidence: number }> = (raw.languages ?? []).map((l: any) => ({
		locale: l.locale ?? '',
		confidence: l.confidence ?? 0,
	}));

	return {
		fullText,
		pages,
		tables,
		keyValuePairs,
		paragraphs,
		documentFields,
		languages,
		model,
		processingTimeMs,
	};
}

function sleep(ms: number): Promise<void> {
	return new Promise(resolve => setTimeout(resolve, ms));
}
