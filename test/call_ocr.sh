#!/bin/bash
# Real OCR call test script
set -e

ENDPOINT="${OCR_ENDPOINT:-https://llm.chatty-ai.ai}"
API_KEY="${OCR_API_KEY:-sk-62318f06d1f71041e0c43c246625f81b}"
CLIENT_ID="${OCR_CLIENT_ID:-howden-test}"
PDF="${1:-/tmp/test_invoice.pdf}"
MODEL="${MODEL:-prebuilt-layout}"

echo "==================================================================="
echo "Chatty OCR Real Call Test"
echo "==================================================================="
echo "Endpoint:  $ENDPOINT"
echo "Model:     $MODEL"
echo "Client ID: $CLIENT_ID"
echo "File:      $PDF ($(stat -c%s "$PDF" 2>/dev/null || stat -f%z "$PDF") bytes)"
echo "==================================================================="
echo

echo ">>> Step 1: Submitting document..."
RESPONSE_HEADERS=$(mktemp)
curl -sS -D "$RESPONSE_HEADERS" -o /tmp/ocr_submit_body.txt \
  -X POST "${ENDPOINT}/documentintelligence/documentModels/${MODEL}:analyze?api-version=2024-11-30&locale=he&features=keyValuePairs" \
  -H "Ocp-Apim-Subscription-Key: ${API_KEY}" \
  -H "X-Client-Id: ${CLIENT_ID}" \
  -H "Content-Type: application/pdf" \
  --data-binary "@${PDF}"

STATUS=$(head -1 "$RESPONSE_HEADERS" | awk '{print $2}')
echo "    HTTP Status: $STATUS"

if [ "$STATUS" != "202" ]; then
  echo
  echo ">>> ERROR: Unexpected status. Response body:"
  cat /tmp/ocr_submit_body.txt
  echo
  echo ">>> Response headers:"
  cat "$RESPONSE_HEADERS"
  exit 1
fi

OP_URL=$(grep -i "^operation-location:" "$RESPONSE_HEADERS" | awk '{print $2}' | tr -d '\r\n')
echo "    Operation URL: $OP_URL"
echo

echo ">>> Step 2: Polling for result..."
for i in $(seq 1 40); do
  sleep 1.5
  RESULT=$(curl -sS "$OP_URL" \
    -H "Ocp-Apim-Subscription-Key: ${API_KEY}" \
    -H "X-Client-Id: ${CLIENT_ID}")

  STATUS=$(echo "$RESULT" | python3 -c "import sys,json; print(json.load(sys.stdin).get('status','?'))")
  echo "    [${i}] status=$STATUS"

  if [ "$STATUS" = "succeeded" ]; then
    echo "$RESULT" > /tmp/ocr_result.json
    echo
    echo ">>> Step 3: Analysis complete!"
    echo "    Result saved to: /tmp/ocr_result.json ($(stat -c%s /tmp/ocr_result.json) bytes)"
    break
  fi
  if [ "$STATUS" = "failed" ]; then
    echo ">>> FAILED:"
    echo "$RESULT" | python3 -m json.tool
    exit 1
  fi
done

echo
echo "==================================================================="
echo "RESULTS"
echo "==================================================================="

python3 <<'PYEOF'
import json
with open("/tmp/ocr_result.json") as f:
    data = json.load(f)
r = data["analyzeResult"]

print(f"\n📄 Model:        {r.get('modelId')}")
print(f"📄 API Version:  {r.get('apiVersion')}")
print(f"📄 Pages:        {len(r.get('pages', []))}")
print(f"📄 Tables:       {len(r.get('tables', []))}")
print(f"📄 Paragraphs:   {len(r.get('paragraphs', []))}")
print(f"📄 Key-Values:   {len(r.get('keyValuePairs', []))}")
print(f"📄 Languages:    {[l['locale'] for l in r.get('languages', [])]}")

print("\n" + "="*70)
print("EXTRACTED TEXT (first 1500 chars):")
print("="*70)
print(r.get("content", "")[:1500])

print("\n" + "="*70)
print("TABLES:")
print("="*70)
for i, t in enumerate(r.get("tables", [])):
    print(f"\nTable {i+1} ({t['rowCount']} rows × {t['columnCount']} cols):")
    grid = [["" for _ in range(t['columnCount'])] for _ in range(t['rowCount'])]
    for c in t['cells']:
        grid[c['rowIndex']][c['columnIndex']] = c.get('content', '')
    for row in grid:
        print("  | " + " | ".join(f"{cell[:25]:25}" for cell in row) + " |")

print("\n" + "="*70)
print("KEY-VALUE PAIRS:")
print("="*70)
for kv in r.get("keyValuePairs", [])[:20]:
    k = kv.get("key", {}).get("content", "")
    v = kv.get("value", {}).get("content", "") if kv.get("value") else ""
    conf = kv.get("confidence", 0)
    print(f"  {k:40} → {v}  (conf: {conf:.2f})")
PYEOF
