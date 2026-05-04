# Chatty OCR API Documentation

**Extract text, tables, and structured data from documents and images — with native Hebrew support.**

Version: `1.0` · API Version: `2024-11-30` · Base URL: `https://your-endpoint.chatty-ai.ai`

---

## Table of Contents

1. [Overview](#overview)
2. [Quick Start](#quick-start)
3. [Authentication](#authentication)
4. [Analysis Models](#analysis-models)
5. [API Reference](#api-reference)
6. [Response Schema](#response-schema)
7. [Supported Languages](#supported-languages)
8. [Supported File Types](#supported-file-types)
9. [Code Examples](#code-examples)
10. [Error Handling](#error-handling)
11. [Rate Limits & Quotas](#rate-limits--quotas)
12. [Billing & Usage Tracking](#billing--usage-tracking)
13. [Best Practices](#best-practices)
14. [FAQ](#faq)

---

## Overview

The Chatty OCR API extracts structured content from documents and images. It is designed for production pipelines and supports:

- **Text OCR** — high-accuracy text extraction including Hebrew, Arabic, English, and 100+ other languages
- **Document Layout** — text + tables + key-value pairs + reading order + bounding boxes
- **Invoice Parsing** — structured invoice fields (vendor, line items, totals, dates)
- **Receipt Parsing** — structured receipt fields (merchant, items, totals, tax)

### How It Works

Chatty OCR is an **asynchronous** API:

```
1. POST document  →  Returns Operation-Location URL (202 Accepted)
2. GET polling URL →  Returns status: notStarted / running / succeeded / failed
3. When succeeded →  Response contains the full analysis result
```

Typical processing time: **2–10 seconds per page**, depending on model and document complexity.

---

## Quick Start

### 1. Get Your Credentials

Contact Chatty AI to receive:
- `endpoint` — Your dedicated API endpoint URL
- `apiKey` — Your API key
- `clientId` — Your unique client identifier (used for billing)

### 2. Submit a Document

```bash
curl -X POST "https://your-endpoint.chatty-ai.ai/documentintelligence/documentModels/prebuilt-layout:analyze?api-version=2024-11-30&locale=he" \
  -H "Ocp-Apim-Subscription-Key: YOUR_API_KEY" \
  -H "X-Client-Id: YOUR_CLIENT_ID" \
  -H "Content-Type: application/pdf" \
  --data-binary @document.pdf
```

**Response:** `202 Accepted` with header `Operation-Location: https://your-endpoint.chatty-ai.ai/documentintelligence/.../analyzeResults/{resultId}`

### 3. Poll for the Result

```bash
curl "https://your-endpoint.chatty-ai.ai/documentintelligence/.../analyzeResults/{resultId}" \
  -H "Ocp-Apim-Subscription-Key: YOUR_API_KEY" \
  -H "X-Client-Id: YOUR_CLIENT_ID"
```

Repeat every 1–2 seconds until `status` is `succeeded` or `failed`.

### 4. Use the Result

When status is `succeeded`, the response contains `analyzeResult` with:
- `content` — full extracted text
- `pages[]` — per-page lines, words, confidence
- `tables[]` — extracted tables
- `keyValuePairs[]` — key-value pairs (Layout model)
- `documents[].fields` — structured fields (Invoice/Receipt models)

---

## Authentication

All requests require these headers:

| Header | Required | Description |
|---|---|---|
| `Ocp-Apim-Subscription-Key` | **Yes** | Your API key |
| `X-Client-Id` | **Yes** | Your client identifier (used for usage tracking & monthly billing) |
| `Content-Type` | **Yes** (submit) | MIME type of the document you're sending (e.g. `application/pdf`) |

**Important:** The `X-Client-Id` header **must be sent on every single request**, including polling. Without it, usage cannot be attributed to your account.

---

## Analysis Models

Choose the model that best fits your use case:

| Model | Value | Use Case | Output |
|---|---|---|---|
| **Read** | `prebuilt-read` | Fast OCR text extraction | Full text, per-page lines & words |
| **Layout** | `prebuilt-layout` | Document structure | Text + tables + key-value pairs + paragraphs |
| **Invoice** | `prebuilt-invoice` | Invoice parsing | Structured invoice fields + tables |
| **Receipt** | `prebuilt-receipt` | Receipt parsing | Structured receipt fields |

### When to Use Which Model

- Use **`prebuilt-read`** when you only need the raw text (fastest, cheapest).
- Use **`prebuilt-layout`** when you need tables, forms, or document structure.
- Use **`prebuilt-invoice`** for invoices — it returns typed fields like `VendorName`, `InvoiceTotal`, `InvoiceDate`.
- Use **`prebuilt-receipt`** for receipts — returns `MerchantName`, `Total`, `TransactionDate`.

---

## API Reference

### Submit Document for Analysis

```
POST /documentintelligence/documentModels/{model}:analyze
```

**Path Parameters:**

| Parameter | Type | Description |
|---|---|---|
| `model` | string | One of: `prebuilt-read`, `prebuilt-layout`, `prebuilt-invoice`, `prebuilt-receipt` |

**Query Parameters:**

| Parameter | Type | Required | Description |
|---|---|---|---|
| `api-version` | string | Yes | Always `2024-11-30` |
| `locale` | string | No | Language hint (e.g. `he`, `en`, `ar`). Improves accuracy for non-Latin scripts. |
| `pages` | string | No | Page range to analyze (e.g. `1-3,5`). Default: all pages. |
| `features` | string | No | Additional features. For Layout, use `keyValuePairs` to extract key-value pairs. |

**Headers:**

| Header | Required | Description |
|---|---|---|
| `Ocp-Apim-Subscription-Key` | Yes | API key |
| `X-Client-Id` | Yes | Client identifier |
| `Content-Type` | Yes | MIME type of the document (see [File Types](#supported-file-types)) |

**Request Body:**

Either:
- **Binary file content** — send the file bytes directly with the appropriate `Content-Type`
- **URL source** — send `Content-Type: application/json` with body: `{ "urlSource": "https://example.com/document.pdf" }`

**Response:** `202 Accepted`

Headers:
```
Operation-Location: https://your-endpoint.chatty-ai.ai/documentintelligence/documentModels/{model}/analyzeResults/{resultId}?api-version=2024-11-30
```

Use this URL to poll for the result.

---

### Poll for Result

```
GET {Operation-Location URL}
```

**Headers:**

| Header | Required |
|---|---|
| `Ocp-Apim-Subscription-Key` | Yes |
| `X-Client-Id` | Yes |

**Response:** `200 OK`

```json
{
  "status": "running",
  "createdDateTime": "2025-01-15T10:30:00Z",
  "lastUpdatedDateTime": "2025-01-15T10:30:02Z"
}
```

**Status values:**

| Status | Meaning | Action |
|---|---|---|
| `notStarted` | Queued | Keep polling |
| `running` | Processing | Keep polling |
| `succeeded` | Done | Read `analyzeResult` from response |
| `failed` | Error | Read `error` from response |

**Recommended polling interval:** 1–2 seconds.

---

## Response Schema

When `status == "succeeded"`, the response contains:

```json
{
  "status": "succeeded",
  "createdDateTime": "2025-01-15T10:30:00Z",
  "lastUpdatedDateTime": "2025-01-15T10:30:08Z",
  "analyzeResult": {
    "apiVersion": "2024-11-30",
    "modelId": "prebuilt-layout",
    "stringIndexType": "textElements",
    "content": "Full extracted text of the entire document...",
    "pages": [
      {
        "pageNumber": 1,
        "angle": 0,
        "width": 8.5,
        "height": 11,
        "unit": "inch",
        "words": [
          { "content": "Invoice", "confidence": 0.998, "polygon": [1.0, 0.5, 1.5, 0.5, 1.5, 0.7, 1.0, 0.7] }
        ],
        "lines": [
          { "content": "Invoice #12345", "polygon": [1.0, 0.5, 3.0, 0.5, 3.0, 0.7, 1.0, 0.7] }
        ]
      }
    ],
    "tables": [
      {
        "rowCount": 3,
        "columnCount": 4,
        "cells": [
          { "rowIndex": 0, "columnIndex": 0, "content": "Item", "kind": "columnHeader" },
          { "rowIndex": 0, "columnIndex": 1, "content": "Quantity", "kind": "columnHeader" },
          { "rowIndex": 1, "columnIndex": 0, "content": "Widget A" },
          { "rowIndex": 1, "columnIndex": 1, "content": "5" }
        ]
      }
    ],
    "paragraphs": [
      { "content": "Invoice #12345", "role": "title" },
      { "content": "Bill To: Acme Corp", "role": "sectionHeading" },
      { "content": "Payment due within 30 days.", "role": "body" }
    ],
    "keyValuePairs": [
      {
        "key": { "content": "Invoice Date" },
        "value": { "content": "2025-01-15" },
        "confidence": 0.95
      }
    ],
    "languages": [
      { "locale": "he", "confidence": 0.98 },
      { "locale": "en", "confidence": 0.85 }
    ],
    "documents": [
      {
        "docType": "invoice",
        "fields": {
          "VendorName":    { "valueString": "Acme Corp",  "content": "Acme Corp",  "confidence": 0.97 },
          "InvoiceTotal":  { "valueCurrency": { "amount": 1500.00, "currencyCode": "ILS" }, "content": "₪1,500.00", "confidence": 0.99 },
          "InvoiceDate":   { "valueDate": "2025-01-15", "content": "15/01/2025", "confidence": 0.96 }
        }
      }
    ]
  }
}
```

### Key Fields Explained

| Field | Description |
|---|---|
| `content` | Complete extracted text from all pages |
| `pages[]` | Per-page data: lines, words, bounding polygons |
| `tables[]` | Extracted tables with cells. Use `rowIndex`/`columnIndex` to reconstruct |
| `paragraphs[]` | Paragraphs with semantic `role`: `title`, `sectionHeading`, `body`, `footnote`, etc. |
| `keyValuePairs[]` | Form-like key-value pairs (Layout model only, with `features=keyValuePairs`) |
| `languages[]` | Detected languages with confidence |
| `documents[].fields` | Structured typed fields (Invoice/Receipt models only) |

### Field Value Types

Document fields may contain one of these value types:

| Type | Field name in response | Example |
|---|---|---|
| String | `valueString` | `"Acme Corp"` |
| Number | `valueNumber` | `1500.00` |
| Date | `valueDate` | `"2025-01-15"` |
| Time | `valueTime` | `"14:30:00"` |
| Currency | `valueCurrency` | `{ "amount": 1500, "currencyCode": "ILS" }` |
| Address | `valueAddress` | `{ "streetAddress": "...", "city": "...", "postalCode": "..." }` |
| Array | `valueArray` | List of items (e.g. line items) |
| Object | `valueObject` | Nested field object |

Always prefer `valueXxx` fields for typed values, and fall back to `content` for raw text.

---

## Supported Languages

Chatty OCR supports **100+ languages** for printed text. Key languages:

| Language | Code | Printed | Handwritten |
|---|---|---|---|
| Hebrew | `he` | ✅ | ✅ |
| Arabic | `ar` | ✅ | ✅ |
| English | `en` | ✅ | ✅ |
| Russian | `ru` | ✅ | ✅ |
| French | `fr` | ✅ | ✅ |
| German | `de` | ✅ | ✅ |
| Spanish | `es` | ✅ | ✅ |
| Chinese (Simplified) | `zh-Hans` | ✅ | ✅ |
| Chinese (Traditional) | `zh-Hant` | ✅ | ✅ |
| Japanese | `ja` | ✅ | ✅ |
| Korean | `ko` | ✅ | ✅ |

Language detection is automatic — the `locale` query parameter is only a **hint** to improve accuracy. Pass it when you know the primary language of the document.

**Tip for Hebrew documents:** Always pass `locale=he` for best results. Mixed Hebrew/English documents are handled correctly.

---

## Supported File Types

| Format | MIME Type | Max Size |
|---|---|---|
| PDF | `application/pdf` | 500 MB |
| JPEG | `image/jpeg` | 500 MB |
| PNG | `image/png` | 500 MB |
| BMP | `image/bmp` | 500 MB |
| TIFF | `image/tiff` | 500 MB |
| HEIF | `image/heif` | 500 MB |
| DOCX | `application/vnd.openxmlformats-officedocument.wordprocessingml.document` | 500 MB |
| XLSX | `application/vnd.openxmlformats-officedocument.spreadsheetml.sheet` | 500 MB |
| PPTX | `application/vnd.openxmlformats-officedocument.presentationml.presentation` | 500 MB |
| HTML | `text/html` | 500 MB |

**Constraints:**
- Max pages per document: **2,000**
- Min image dimensions: **50 × 50 pixels**
- Max image dimensions: **10,000 × 10,000 pixels**

---

## Code Examples

### Python

```python
import requests
import time

ENDPOINT = "https://your-endpoint.chatty-ai.ai"
API_KEY = "YOUR_API_KEY"
CLIENT_ID = "YOUR_CLIENT_ID"

def analyze_document(file_path: str, model: str = "prebuilt-layout", locale: str = "he") -> dict:
    headers = {
        "Ocp-Apim-Subscription-Key": API_KEY,
        "X-Client-Id": CLIENT_ID,
        "Content-Type": "application/pdf",
    }
    url = f"{ENDPOINT}/documentintelligence/documentModels/{model}:analyze"
    params = {"api-version": "2024-11-30", "locale": locale}
    if model == "prebuilt-layout":
        params["features"] = "keyValuePairs"

    # 1. Submit
    with open(file_path, "rb") as f:
        resp = requests.post(url, headers=headers, params=params, data=f.read())
    resp.raise_for_status()
    operation_url = resp.headers["Operation-Location"]

    # 2. Poll
    poll_headers = {"Ocp-Apim-Subscription-Key": API_KEY, "X-Client-Id": CLIENT_ID}
    while True:
        time.sleep(1.5)
        poll = requests.get(operation_url, headers=poll_headers).json()
        if poll["status"] == "succeeded":
            return poll["analyzeResult"]
        if poll["status"] == "failed":
            raise RuntimeError(f"OCR failed: {poll.get('error')}")

result = analyze_document("invoice.pdf", model="prebuilt-invoice", locale="he")
print(result["content"])
```

### Node.js / TypeScript

```typescript
import fs from "fs";
import fetch from "node-fetch";

const ENDPOINT = "https://your-endpoint.chatty-ai.ai";
const API_KEY = process.env.CHATTY_OCR_KEY!;
const CLIENT_ID = process.env.CHATTY_OCR_CLIENT!;

async function analyzeDocument(filePath: string, model = "prebuilt-layout", locale = "he") {
  const fileBuffer = fs.readFileSync(filePath);
  const params = new URLSearchParams({ "api-version": "2024-11-30", locale });
  if (model === "prebuilt-layout") params.append("features", "keyValuePairs");

  // 1. Submit
  const submit = await fetch(
    `${ENDPOINT}/documentintelligence/documentModels/${model}:analyze?${params}`,
    {
      method: "POST",
      headers: {
        "Ocp-Apim-Subscription-Key": API_KEY,
        "X-Client-Id": CLIENT_ID,
        "Content-Type": "application/pdf",
      },
      body: fileBuffer,
    },
  );
  if (!submit.ok) throw new Error(`Submit failed: ${submit.status}`);
  const operationUrl = submit.headers.get("operation-location")!;

  // 2. Poll
  while (true) {
    await new Promise(r => setTimeout(r, 1500));
    const poll = await fetch(operationUrl, {
      headers: { "Ocp-Apim-Subscription-Key": API_KEY, "X-Client-Id": CLIENT_ID },
    }).then(r => r.json()) as any;

    if (poll.status === "succeeded") return poll.analyzeResult;
    if (poll.status === "failed") throw new Error(JSON.stringify(poll.error));
  }
}

const result = await analyzeDocument("invoice.pdf", "prebuilt-invoice");
console.log(result.content);
```

### C# / .NET

```csharp
using System.Net.Http.Headers;

var endpoint = "https://your-endpoint.chatty-ai.ai";
var apiKey = "YOUR_API_KEY";
var clientId = "YOUR_CLIENT_ID";

using var http = new HttpClient();
http.DefaultRequestHeaders.Add("Ocp-Apim-Subscription-Key", apiKey);
http.DefaultRequestHeaders.Add("X-Client-Id", clientId);

// 1. Submit
var fileBytes = File.ReadAllBytes("invoice.pdf");
var content = new ByteArrayContent(fileBytes);
content.Headers.ContentType = new MediaTypeHeaderValue("application/pdf");

var url = $"{endpoint}/documentintelligence/documentModels/prebuilt-layout:analyze" +
          "?api-version=2024-11-30&locale=he&features=keyValuePairs";
var submit = await http.PostAsync(url, content);
submit.EnsureSuccessStatusCode();
var operationUrl = submit.Headers.GetValues("Operation-Location").First();

// 2. Poll
while (true) {
    await Task.Delay(1500);
    var pollResponse = await http.GetStringAsync(operationUrl);
    var poll = JsonDocument.Parse(pollResponse).RootElement;
    var status = poll.GetProperty("status").GetString();

    if (status == "succeeded") {
        Console.WriteLine(poll.GetProperty("analyzeResult").GetProperty("content").GetString());
        break;
    }
    if (status == "failed") throw new Exception("OCR failed");
}
```

### cURL (one-shot script)

```bash
#!/bin/bash
ENDPOINT="https://your-endpoint.chatty-ai.ai"
API_KEY="YOUR_API_KEY"
CLIENT_ID="YOUR_CLIENT_ID"
FILE="invoice.pdf"
MODEL="prebuilt-layout"

# 1. Submit
OPERATION_URL=$(curl -s -D - -o /dev/null \
  -X POST "${ENDPOINT}/documentintelligence/documentModels/${MODEL}:analyze?api-version=2024-11-30&locale=he" \
  -H "Ocp-Apim-Subscription-Key: ${API_KEY}" \
  -H "X-Client-Id: ${CLIENT_ID}" \
  -H "Content-Type: application/pdf" \
  --data-binary "@${FILE}" \
  | grep -i "^operation-location:" | awk '{print $2}' | tr -d '\r\n')

echo "Polling: $OPERATION_URL"

# 2. Poll
while true; do
  sleep 2
  RESULT=$(curl -s "$OPERATION_URL" \
    -H "Ocp-Apim-Subscription-Key: ${API_KEY}" \
    -H "X-Client-Id: ${CLIENT_ID}")
  STATUS=$(echo "$RESULT" | jq -r '.status')
  echo "Status: $STATUS"
  if [ "$STATUS" = "succeeded" ]; then
    echo "$RESULT" | jq '.analyzeResult.content'
    break
  fi
  if [ "$STATUS" = "failed" ]; then
    echo "Failed: $(echo "$RESULT" | jq '.error')"
    exit 1
  fi
done
```

### n8n / Zapier / Make

If you are using **n8n**, install the official community package:

```
npm install n8n-nodes-sharepoint-downloader
```

Then add the **"Chatty OCR"** node to your workflow. It handles submit + polling automatically and outputs structured JSON. Configure with:
- API Endpoint
- API Key
- Client ID

---

## Error Handling

### HTTP Status Codes

| Code | Meaning | What to Do |
|---|---|---|
| `200` | Polling success | Read the response body |
| `202` | Submit accepted | Use `Operation-Location` to poll |
| `400` | Bad request | Check Content-Type, file format, query params |
| `401` | Invalid API key | Check `Ocp-Apim-Subscription-Key` header |
| `403` | Forbidden / missing Client ID | Check `X-Client-Id` header |
| `404` | Operation not found | Polling URL expired (24h) or resultId wrong |
| `413` | File too large | Reduce file size or split document |
| `415` | Unsupported media type | Check Content-Type matches file |
| `429` | Rate limited | Back off (see `Retry-After` header) |
| `500` / `503` | Service error | Retry with exponential backoff |

### Failed Analysis Error Format

When polling returns `status: failed`:

```json
{
  "status": "failed",
  "error": {
    "code": "InvalidRequest",
    "message": "Could not analyze the document. Document is corrupted.",
    "innerError": {
      "code": "InvalidContent",
      "message": "The input is not a valid document."
    }
  }
}
```

### Recommended Retry Strategy

| Error | Retry? | Strategy |
|---|---|---|
| `429` | Yes | Honor `Retry-After`, then exponential backoff |
| `500`, `503` | Yes | Exponential backoff: 1s, 2s, 4s, 8s (max 3 retries) |
| `502`, `504` | Yes | Exponential backoff |
| `400`, `401`, `403`, `415` | **No** | Fix the request |
| `failed` status | Sometimes | Only retry if error code is transient |

---

## Rate Limits & Quotas

| Resource | Limit |
|---|---|
| Concurrent requests per client | 15 |
| Submissions per second | 15 |
| Document result retention | 24 hours |
| Max pages per document | 2,000 |
| Max file size | 500 MB |

When rate-limited, the response includes a `Retry-After` header (in seconds).

---

## Billing & Usage Tracking

Every request is tracked per `X-Client-Id` and aggregated monthly.

### Pricing (per page analyzed)

| Model | Price per Page |
|---|---|
| `prebuilt-read` | $0.001 |
| `prebuilt-layout` | $0.010 |
| `prebuilt-invoice` | $0.010 |
| `prebuilt-receipt` | $0.010 |

Billing is based on **successful completions only**. Failed analyses are not billed.

### Usage Dashboard

Your usage dashboard is available at:
```
https://llm.chatty-ai.ai/ocr-dashboard
```

Features:
- Real-time request log
- Per-client breakdown (requests, pages, cost)
- Monthly CSV export for invoicing
- Model-wise cost breakdown

---

## Best Practices

### 1. Always Send `X-Client-Id`

Missing Client ID means usage will not be attributed to you. Send it on **every** request — both submit and poll.

### 2. Use the Right Model for the Job

Don't use `prebuilt-layout` if you only need text — `prebuilt-read` is **10× cheaper**.

### 3. Compress Before Sending

Compress large images before uploading. The API accepts JPEG-compressed images without quality loss for OCR purposes.

### 4. Poll Responsibly

- Poll every **1.5–2 seconds** — faster polling wastes requests and adds cost tracking overhead
- Stop polling after a reasonable timeout (e.g., 5 minutes)
- Don't poll more frequently than every 500 ms

### 5. Specify `locale` When Known

Passing `locale=he` for Hebrew documents significantly improves accuracy over auto-detection.

### 6. Handle Mixed Content

For documents with both Hebrew and English, pass the **primary** language as `locale`. The engine will still detect and correctly transcribe the other language.

### 7. Limit Pages for Large PDFs

If you only care about certain pages, use `pages=1-5` to skip processing the rest. This saves time and cost.

### 8. Store the Result

Polling URLs expire in 24 hours. Save the `analyzeResult` JSON in your system immediately after retrieval.

### 9. Use URL Source for Large Files

If the file is already publicly accessible, use the URL source form — it's faster than uploading bytes.

### 10. Implement Idempotency

If your submit request fails with a network error, you may have already queued the analysis. Check for duplicate submissions before retrying.

---

## FAQ

**Q: Does Chatty OCR support handwritten text?**
Yes. Both Read and Layout models support handwritten text in Hebrew, English, Arabic, and many other languages.

**Q: What about right-to-left (RTL) languages?**
Fully supported. Hebrew and Arabic text is returned in correct reading order.

**Q: Can I use this API in browser/frontend code?**
Not recommended — your API key would be exposed. Always call from a backend service.

**Q: How long does analysis take?**
Typically 2–10 seconds per page. Large PDFs with many pages may take 30–60 seconds.

**Q: Can I extract data from specific regions of a document?**
Not directly, but bounding polygons are returned for every line/word — you can filter client-side using page coordinates.

**Q: Is my data stored or used for training?**
**No.** Documents are processed in-memory and discarded after analysis. Only the result is retained for 24 hours (behind your API key) to allow polling.

**Q: Can I use Chatty OCR for real-time document processing?**
Yes, but expect 2–10 second latency. For sub-second results, use the Read model on single pages.

**Q: What if I don't specify `locale`?**
The engine auto-detects the language. Specifying it gives ~5% better accuracy on non-Latin scripts.

**Q: Can I process multiple documents in parallel?**
Yes, up to your concurrent request limit (15). Each submit returns its own `Operation-Location` URL.

**Q: How do I get a monthly invoice?**
Visit the usage dashboard and export a CSV for the billing period, or contact billing@chatty-ai.ai.

---

## Support

- **Documentation:** https://docs.chatty-ai.ai/ocr
- **Dashboard:** https://llm.chatty-ai.ai/ocr-dashboard
- **Email:** support@chatty-ai.ai
- **Status Page:** https://status.chatty-ai.ai

---

## Changelog

| Version | Date | Changes |
|---|---|---|
| 1.0 | 2025-01-15 | Initial public release: Read, Layout, Invoice, Receipt models with Hebrew support |

---

*Chatty OCR — Making documents understandable.*
