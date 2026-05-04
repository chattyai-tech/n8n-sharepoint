# Collection Update Flow — Workflow Reference

- **Workflow name:** `collection update flow`
- **Workflow ID:** `ov83InayNQIVLX59`
- **URL:** https://n8ntest.howden.co.il/workflow/ov83InayNQIVLX59
- **Owner:** Afik Suissa (`afiks@howden.co.il`)
- **Status:** Inactive (manual runs)
- **Execution order:** v1, binary mode `separate`
- **Current node count:** 15
- **Last documented:** 2026-04-30

> **Maintenance rule:** This document must be updated whenever the workflow is changed. See the *Change log* at the bottom.

> Purpose: pick up first-reminder collection policies from Salesforce for today's contact date, find their MSG payment-demand files in SharePoint, choose language/sender/recipient/subject per policy, forward each MSG via Microsoft Graph, archive the sent message back as `.eml` into the policy folder, gather success/failure/no-MSG outcomes in one report, and update the matching Salesforce collection records after successful processing. An idempotency layer prevents the same MSG from being processed twice.

---

## 1. High-level flow

```
Schedule Trigger
  └── Perform a query (Salesforce)              ← list policies needing 1st reminder
       ├── Merge Policy And MSG Results         ← input 1: all Salesforce policy rows
       └── Code in JavaScript                    ← derive driveId/folderId/recordFolderName
            └── HTTP Request (Graph)             ← resolve policy folder (id, webUrl)
                 └── SharePoint Library Files Filter   ← keep only "דרישת תשלום" .msg files
                      └── SharePoint Library Downloader ← download MSG binaries
                           └── Attach MSG Binary           ← idempotency guard + binary attach
                                └── Parse MSG (Live)        ← parse the .msg body/recipients
                                     └── Compose Reply Intro ← choose HE/EN + sender + TO + subject values
                                          └── SharePoint Email Archiver  (forwardMsgAndArchive,
                                                                          userId = senderEmail,
                                                                          to = toRecipientEmails,
                                                                          forwardIntro = replyIntroHtml,
                                                                          onError = continueRegularOutput)
                                               └── Mark MSG Processed      ← marks only successful sends in staticData
                                                    └── Merge Policy And MSG Results ← input 2: sent/failed MSG outcomes
                                                         └── Build Results Report ← per-message + per-policy JSON, including no-files
                                                              └── Perform a query1 (Salesforce) ← find collection records to update
                                                                   └── Update a custom object ← update Collection_management__c
```

The **active production path** is the bottom branch:
`SharePoint Library Downloader → Attach MSG Binary → Parse MSG (Live) → Compose Reply Intro → SharePoint Email Archiver → Mark MSG Processed → Merge Policy And MSG Results → Build Results Report → Perform a query1 → Update a custom object`.

The **aggregation branch** is:
`Perform a query → Merge Policy And MSG Results`.

This branch ensures the final report receives the full Salesforce policy list even when one policy folder has no matching MSG files, or when the whole MSG path produces zero items.

There is no longer a live disabled reply/language branch in the current workflow. Earlier AI/Graph reply-all nodes were removed; language/sender/recipient logic now lives in `Compose Reply Intro`.

---

## 2. Node-by-node detail

### 2.1 Schedule Trigger
- Type: `n8n-nodes-base.scheduleTrigger` (v1.3)
- Empty interval rule (manual fire today). Configure cron when activating.

### 2.2 Perform a query (Salesforce)
- Type: `n8n-nodes-base.salesforce` (v1)
- Credential: `Salesforce Sandbox`
- Resource: `search`
- SOQL:
  ```sql
  SELECT Id, Novidea_HPC__Policy_Number__c, Account_Name__c,
         Customer_contact_language__c, Collection_Manager__c, Name,
         DMS_Root_Library__c, DMS_Root_Folder_Id__c, DMS_Root_Folder_Override__c
  FROM Novidea_HPC__Policy__c
  WHERE Id IN (
      SELECT Elementar_Policy__c
      FROM Collection_management__c
      WHERE OwnerId = '005Q200000C9dkpIAB'
        AND status_collection__c = 'תזכורת ראשונה'
        AND Date_to_Contact__c = TODAY
  )
  ```
- Returns one row per policy that has a "first reminder" collection task due today.
- Also feeds downstream display/decision fields:
  - `Novidea_HPC__Policy_Number__c` → forwarded subject prefix workaround.
  - `Account_Name__c` / `Name` → greeting/customer display name.
  - `Customer_contact_language__c` → preferred reminder language.
  - `Collection_Manager__c` → sender mailbox + signature display name.

### 2.3 Code in JavaScript (folder resolver)
- Type: `n8n-nodes-base.code` (v2)
- Cleans `DMS_Root_Library__c` → `driveId` (forces `b!` prefix).
- Reads `DMS_Root_Folder_Id__c` → `folderId`.
- If `DMS_Root_Folder_Override__c` is set (`"<rootItemId>,<childFolderName>"`), splits it and overrides `rootItemId` + `childFolderName` (default `Policies`).
- Outputs: `{ driveId, folderId, rootItemId, childFolderName, recordFolderName: <Salesforce Id> }`.
- Throws if Salesforce `Id` is missing.

### 2.4 HTTP Request (Graph — resolve policy folder)
- Type: `n8n-nodes-base.httpRequest` (v4.3)
- Credential: `Microsoft Graph Security account`
- URL:
  ```
  https://graph.microsoft.com/v1.0/drives/{{$json.driveId}}/items/{{$json.folderId}}:/{{$json.childFolderName}}/{{ $json.recordFolderName }}?$select=id,name,webUrl
  ```
- Returns the SharePoint policy folder `id`, `name`, `webUrl`.

### 2.5 SharePoint Library Files Filter
- Type: `n8n-nodes-sharepoint-downloader.sharePointLibraryFilesFilter` (v1)
- Credential: `Microsoft SharePoint Downloader account`
- `libraryUrl`: `={{ $json.webUrl }}` (folder URL from Graph step)
- Column filter rule:
  - column `_x05e1__x05d5__x05d2__x05d4__x05de__x05e1__x05de__x05da_` (Hebrew "סוג המסמך")
  - value: `דרישת תשלום` (payment demand)
- Keeps only policy files of that document type.

### 2.6 SharePoint Library Downloader
- Type: `n8n-nodes-sharepoint-downloader.sharePointLibraryDownloader` (v1)
- `libraryUrl`: `={{ $('SharePoint Library Files Filter').item.json.libraryUrl }}`
- `extensionsAllowlist`: `MSG`
- `fileItemId`: `={{ $json.itemId }}`
- Outputs each `.msg` file as binary `data` plus rich SharePoint metadata (`itemId`, `webUrl`, `parentPath`, `LinkFilename`, `SalesforceId`, custom Hebrew columns, etc.).
- Active connection: `Attach MSG Binary`.

### 2.7a Parse MSG (Live)  ⭐ parses .msg body in the live path
- Type: `@netplans/n8n-nodes-msgparser.msgParser` (v1)
- Position: between `Attach MSG Binary` and `Compose Reply Intro`.
- Reads the `.msg` binary from the previous item and exposes parsed fields (`subject`, `body`, `bodyHTML`, `senderName`, etc.) so language can be detected from the actual email content.

### 2.7b Compose Reply Intro  ⭐ language-aware reminder text
- Type: `n8n-nodes-base.code` (v2), `runOnceForEachItem`.
- Position: between `Parse MSG (Live)` and `SharePoint Email Archiver`.
- **Why:** decides (a) which reminder text (Hebrew or English) is prepended to the forward via `forwardIntro`, and (b) which mailbox sends the email (archiver `userId`).
- **Recipient selection:** reads parsed `.msg` recipients and keeps only recipients where `recipType` is `to`; CC/BCC are not forwarded. Emits both:
  - `toRecipients`: structured recipient objects.
  - `toRecipientEmails`: email list used by `SharePoint Email Archiver.to`.
- **Sender (FROM) resolution:**
  1. Read `Collection_Manager__c` from `$('Perform a query').item`.
  2. Look it up in the hardcoded `MANAGER_TO_EMAIL` object at the top of the Code node (whitespace-normalized, NFC).
  3. If matched → `senderEmail = MANAGER_TO_EMAIL[name]`, `senderResolution.source = 'hardcoded-map'`.
  4. If no manager set on the policy → `'fallback-default-no-manager'`.
  5. If manager set but missing from the map → `'fallback-default-no-mapping'`.
  6. Default fallback mailbox: `afiks@howden.co.il` (constant `DEFAULT_FROM` in the node).
  7. **To add a new manager:** edit the `MANAGER_TO_EMAIL` object in `Compose Reply Intro` and save the workflow.
- **Current manager email map:** includes these Salesforce `Collection_Manager__c` values:
  - `אירנה מורושק` → `afiks@howden.co.il`
  - `גבריאלה גרשטיין` → `GabrielaGe@Howden.co.il`
  - `גילה פרנבוק` → `GilaFe@howden.co.il`
  - `דניאל ברי` → `danielleba@howden.co.il`
  - `דניאלה זוהר דוידוב` → `danielad@howden.co.il`
  - `טל פורת` → `talp@howden.co.il`
  - `ליזה ברוסובאני` → `lizab@howden.co.il`
  - `נטלי יונני בוקי` → `nataliey@howden.co.il`
  - `נטלי כהן` → `nataliec@howden.co.il`
  - `קרן אליהו` → `kerenel@howden.co.il`
  - `רן בן משה` → `ranb@howden.co.il`
  - `שלי פולסקי` → `shellyp@howden.co.il`
  - `תמר קצב` → `tamark@howden.co.il`
  - `אפיק סויסה` → `afiks@howden.co.il`
- **Display-name translations:** `MANAGER_NAME_TRANSLATIONS` provides Hebrew/English manager names for signatures. `CUSTOMER_NAME_TRANSLATIONS` can optionally translate known customer names; currently includes `אפיק בדיקה` → `Afik Test`.
- **Decision priority (language):**
  1. **Salesforce field** `Customer_contact_language__c` from `$('Perform a query').item.json`:
     - `עברית` → Hebrew (`detectionSource: 'salesforce'`).
     - `אנגלית` → English (`detectionSource: 'salesforce'`).
  2. **Fallback (field is null / empty / unrecognized):** detect from the parsed `.msg` body:
     - Strip quoted thread / signatures / disclaimers (EN markers: `From:`, `On … wrote:`, `-----Original Message-----`, confidentiality footers; HE markers: `הודעה זו`, `אם אינך הנמען`, `המידע בהודעה זו`).
     - Count Hebrew (`/[\u0590-\u05FF]/g`) vs Latin (`/[A-Za-z]/g`).
     - Pick `he` if Hebrew ≥ Latin and Hebrew>0; else `en` (`detectionSource: 'body-unicode-range'`).
     - If neither letter set is present, default to `en` (`detectionSource: 'fallback-default-en'`).
- **Customer display name:** picks language-specific customer fields if present (`Account_Name_HE__c` / `Account_Name_EN__c`, `Name_HE__c` / `Name_EN__c`), then falls back to `Account_Name__c`, then `Name`, then generic `לקוח/ה נכבד/ה` / `Customer`.
- **Policy number:** emits `"Policy num"` from `Novidea_HPC__Policy_Number__c`; this is used in the archiver subject prefix workaround.
- **Reminder copies:**
  - Hebrew (RTL Calibri): starts `שלום רב <customerName>` and references the selected manager display name.
  - English (LTR Calibri): starts `Dear <customerName>` and references the selected manager display name.
- The reminder signature uses the translated manager display name when available (`Collection_Manager__c`), else `מחלקת גבייה` / `Collections Department`.
- Recovers original `Attach MSG Binary` item via `$('Attach MSG Binary').itemMatching($itemIndex)` to carry forward `binary`, `libraryUrl`, `sourceItemId`, etc.
- **Output JSON keys:** original `Attach MSG Binary` json + `language`, `replyIntroHtml`, `senderEmail`, `senderName`, `senderDisplayName`, `customerName`, `"Policy num"`, `toRecipients`, `toRecipientEmails`, `senderResolution { source, collectionManager, mapSize }`, `languageDetection { source, salesforceValue, hebrewCount, latinCount, sampleLength, sample }`. Binary preserved.

#### Archiver wiring
The `SharePoint Email Archiver` node now uses:
- `userId` (FROM mailbox): `={{ $json.senderEmail }}` — dynamic per item, resolved from the hardcoded manager map in `Compose Reply Intro`.
- `to`: `={{ $json.toRecipientEmails }}` — original `.msg` TO recipients only.
- `forwardSubjectPrefix`: `=FW: {{ $json['Policy num'] ? $json['Policy num'] + ' - ' : '' }}`
- `forwardIntro`: `={{ $json.replyIntroHtml }}`

so the reminder HTML is rendered above the forwarded message, sent from the manager mapped to the policy, and the final email subject becomes `FW: <policy number> - <original MSG subject>`. This is a workflow-only workaround that does not require redeploying the custom node package.

### 2.8 Attach MSG Binary  ⭐ idempotency guard
- Type: `n8n-nodes-base.code` (v2)
- Reads/initializes `staticData.processedMsgItemIds` on the workflow.
- For each input item:
  1. Pull matching `SharePoint Library Downloader` item by index → take `itemId` (`sourceItemId`) and `name`.
  2. **Skip** if `processedMsgItemIds[sourceItemId]` already exists.
  3. **Skip** if filename starts with `PROCESSED_`.
  4. Compute parent folder URL (`libraryUrl`) by stripping the filename from `webUrl`.
  5. Validate `binary.data` exists (else throw "MSG binary property \"data\" not found").
  6. Emit `{ json: {...sourceMeta, libraryUrl, sourceFileUrl, sourceItemId, sourceFilename}, binary, pairedItem }`.

This is the gate that prevents re-sending the same `.msg` across runs.

### 2.9 SharePoint Email Archiver
- Type: `n8n-nodes-sharepoint-downloader.sharePointEmailArchiver` (v2)
- Credential: `Microsoft SharePoint Downloader account` (OAuth2)
- Operation: **`forwardMsgAndArchive`**
- `userId` (mailbox): `={{ $json.senderEmail }}`
- `to`: `={{ $json.toRecipientEmails }}`
- `forwardSubjectPrefix`: `=FW: {{ $json['Policy num'] ? $json['Policy num'] + ' - ' : '' }}`
- `forwardIntro`: `={{ $json.replyIntroHtml }}`
- `libraryUrl`: `={{ $('HTTP Request').item.json.webUrl }}` → archives **into the resolved policy folder** (Graph step output), not the per-source-file folder.
- Behavior: parse the input MSG, compose forward HTML, send via Graph from `userId`, then save the resulting message as `.eml` into `libraryUrl` with a timestamped filename (`YYYYMMDD-HHMMSS_<subject>.eml`).
- Output per item includes:
  - `messageId`, `subject`, `from`, `to`, `cc`, `sentDateTime`, `internetMessageId`, `webLink`
  - `send`: counts + forwarded-from summary
  - `archive`: `{ fileName, itemId, webUrl, path, size, driveId, driveName, siteId }`

### 2.10 Mark MSG Processed  ⭐ idempotency writer (success-only)
- Type: `n8n-nodes-base.code` (v2)
- Reads `Attach MSG Binary` items in order; for each archiver output:
  - **Skips items where `json.error` is present** (failed sends are not marked, so they get retried next run).
  - For successful items, writes into `staticData.processedMsgItemIds[sourceItemId]`:
    ```json
    {
      "processedAt": "<ISO timestamp>",
      "sourceFilename": "...",
      "archiveWebUrl": "...",
      "archiveItemId": "..."
    }
    ```
- Passes through all archive items (success + failure) for the report node downstream.

### 2.11 Merge Policy And MSG Results  ⭐ final synchronization point
- Type: `n8n-nodes-base.merge` (v3.2)
- Mode: `append`
- Input 1: `Perform a query` — all Salesforce policy rows selected for this run.
- Input 2: `Mark MSG Processed` — actual sent/failed MSG outcomes from the archive path.
- Purpose: forces one downstream aggregation point that has visibility into the Salesforce policy list even when the SharePoint filter/downloader found no MSG files for one or more policies.
- This node exists specifically for client visibility: policies with no matched MSG must still be gathered and reported as `no-files`.

### 2.12 Build Results Report  ⭐ per-run output for Salesforce update
- Type: `n8n-nodes-base.code` (v2)
- Position: after `Merge Policy And MSG Results`.
- Reads upstream context: `Perform a query`, `Attach MSG Binary`, `Compose Reply Intro`, archiver output.
- Reads sent/failed MSG outcomes from `Mark MSG Processed` directly, not from its direct input. This is intentional because the direct input now contains appended policy/report synchronization data from the merge node.
- Returns a single JSON object:
  ```json
  {
    "runAt": "<ISO timestamp>",
    "counts": {
      "policiesQueried": 30,
      "messagesAttempted": 28,
      "messagesSent": 26,
      "messagesFailed": 2
    },
    "perMessage": [
      {
        "policyId": "a0NS900000GhcFJMAZ",
        "policyName": "...",
        "customerContactLanguage": "עברית",
        "sourceFilename": "RE_ AFIK TEST.msg",
        "sourceItemId": "01ZILAEL...",
        "sourceFileUrl": "https://...",
        "replyLanguageUsed": "he",
        "languageDetectionSource": "salesforce",
        "status": "sent",
        "error": null,
        "sentTo": ["amiram@ofekpoint.com"],
        "sentSubject": "FW: RE: AFIK TEST",
        "sentDateTime": "2026-04-27T21:10:17Z",
        "archiveWebUrl": "https://.../...eml",
        "archiveItemId": "01ZILAEL..."
      }
    ],
    "perPolicy": [
      {
        "policyId": "a0NS900000GhcFJMAZ",
        "policyName": "...",
        "customerContactLanguage": "עברית",
        "attempted": 1, "sent": 1, "failed": 0,
        "files": [{ "sourceFilename": "...", "status": "sent", "error": null, "archiveWebUrl": "..." }],
        "overallStatus": "all-sent"
      }
    ]
  }
  ```
- **`overallStatus` per policy:** `all-sent` | `all-failed` | `partial` | `no-files`. This is the value to drive the Salesforce update step.
- **Policies with zero processed messages** are still included (`attempted: 0`, `overallStatus: 'no-files'`, `note` field) so downstream SF logic can decide what to do with them.
- **No-MSG tracking:** if `SharePoint Library Files Filter` finds no matching MSG for a Salesforce policy, that policy is still included in `perPolicy` with:
  - `attempted: 0`
  - `sent: 0`
  - `failed: 0`
  - `overallStatus: "no-files"`
  - `note: "no .msg files processed (already processed previously, or none matched the column filter)"`

### 2.13 Perform a query1 (Salesforce)  ⭐ find collection records to update
- Type: `n8n-nodes-base.salesforce` (v1)
- Credential: `Salesforce Sandbox`
- Resource: `search`
- SOQL:
  ```sql
  SELECT id, name
  FROM Collection_management__c
  WHERE OwnerId = '005Q200000C9dkpIAB'
    AND status_collection__c = 'תזכורת ראשונה'
    AND Elementar_Policy__c IN (<policyIds from Build Results Report.perPolicy>)
  ```
- Uses the report's `perPolicy[].policyId` list. If the list is empty, it uses `'NO_POLICY_ID'` to avoid invalid SOQL.

### 2.14 Update a custom object (Salesforce)  ⭐ update collection task
- Type: `n8n-nodes-base.salesforce` (v1)
- Credential: `Salesforce Sandbox`
- Resource: `customObject`, operation `update`
- Custom object: `Collection_management__c`
- `recordId`: `={{ $json.Id }}`
- Updates:
  - `status_collection__c` → `שיחה ללקוח + בדיקת תשלום`
  - `Automatic_email__c` → `נשלח בהצלחה`
  - `Date_to_Contact__c` → computed date **10 days from today**, moved forward while the date is Friday or Saturday.

---

## 3. Idempotency model

- **Storage:** workflow `staticData.processedMsgItemIds` (per-workflow, persisted by n8n).
- **Key:** SharePoint `itemId` of the source `.msg`.
- **Skip rules in `Attach MSG Binary`:**
  - already in `processedMsgItemIds`, or
  - filename starts with `PROCESSED_`.
- **To re-process a file** (testing): clear `staticData.processedMsgItemIds` for that item, or rename the source so its `itemId` differs.

---

## 4. Credentials used

| Purpose | Credential name | Type |
| --- | --- | --- |
| Salesforce SOQL + updates | `Salesforce Sandbox` | `salesforceOAuth2Api` |
| Microsoft Graph (folder lookup) | `Microsoft Graph Security account` | `microsoftGraphSecurityOAuth2Api` |
| SharePoint custom nodes (filter, downloader, archiver) | `Microsoft SharePoint Downloader account` | `microsoftSharePointDownloaderOAuth2` |

---

## 5. Custom node packages

- `n8n-nodes-sharepoint-downloader` — provides:
  - `sharePointLibraryFilesFilter`
  - `sharePointLibraryDownloader`
  - `sharePointEmailArchiver` (operation `forwardMsgAndArchive`, including `forwardSubjectSuffix`)
- `@netplans/n8n-nodes-msgparser` — `msgParser`
- *(Removed 2026-04-28)* `@n8n/n8n-nodes-langchain` (`agent`, `lmChatOpenAi`) — no longer used.

---

## 6. Known caveats

- **Per-policy archive folder:** `libraryUrl` on the archiver uses `HTTP Request.webUrl` (the policy folder), so each execution archives into that specific policy folder — different policies = different folders.
- **Failures don't abort the run.** `SharePoint Email Archiver` is set to `onError: continueRegularOutput` so a single send failure doesn't kill the batch — the failure flows through with `json.error` and ends up in the results report. Failed sends are **not** marked in `staticData`, so they will be retried on the next run.
- **Language detection is fully deterministic** and lives inside `Compose Reply Intro` on the live path. AI/Graph-based detection nodes were deleted on 2026-04-28.
- **Two reminder copies are hard-coded** (Hebrew, English). To change wording, edit `Compose Reply Intro`'s `HEBREW_INTRO` / `ENGLISH_INTRO` constants.
- **Salesforce takes precedence over body detection.** Customer Service can pin a customer's reply language by setting `Customer_contact_language__c` to `עברית` or `אנגלית`. Leave it empty to let the workflow auto-detect from the email body.
- **Sender mapping is hardcoded** in the `MANAGER_TO_EMAIL` object inside `Compose Reply Intro`. To add a new collection manager, edit that object. Names are matched whitespace-normalized against `Collection_Manager__c`. Unknown manager → falls back to `afiks@howden.co.il`.
- **The sender mailbox must have permission** for the `microsoftSharePointDownloaderOAuth2` credential to send on its behalf via Graph. Adding a manager/email pair to `MANAGER_TO_EMAIL` is not enough; the OAuth app/mailbox permissions must allow sending as/from that mailbox.
- **Recipients come from original MSG TO recipients only.** CC/BCC recipients are intentionally not forwarded by `Compose Reply Intro`.
- **No-MSG policies are now intentionally reported.** `Merge Policy And MSG Results` combines the full Salesforce policy list with the MSG processing branch so `Build Results Report.perPolicy` can include `overallStatus: no-files`.
- **Salesforce update currently follows the report for all matching collection records.** The workflow uses `Build Results Report.perPolicy[].policyId` to find `Collection_management__c` rows still in `תזכורת ראשונה`, then updates those rows to `שיחה ללקוח + בדיקת תשלום`, sets `Automatic_email__c = נשלח בהצלחה`, and computes the next contact date with plain JavaScript.
- **Holiday skipping was removed from the live date expression** because `@hebcal/core` is disallowed in the n8n Code node runtime on the server. The current expression skips Friday/Saturday only.
- **`HTTP Request` typeVersion 4.3** is outdated (latest 4.4) — non-blocking warning.
- **Schedule Trigger** has no real interval set yet; activate only after configuring it.
- **Static data is per-workflow on this n8n instance.** Cloning the workflow resets the processed ledger.

---

## 7. Quick triage checklist

| Symptom | Where to look |
| --- | --- |
| Need to know which emails sent / failed | `Build Results Report` final-node output (`perMessage`, `perPolicy`, `counts`) |
| Need to know which policies had no MSG file | `Build Results Report.perPolicy[]` where `overallStatus = no-files` |
| Failed send keeps not retrying | Check `staticData.processedMsgItemIds` — failed items shouldn't be there; if they are, clear that key |
| Wrong sender mailbox | Check `Compose Reply Intro.MANAGER_TO_EMAIL`, `senderEmail`, and `senderResolution.source` |
| Wrong recipient | Check `Parse MSG (Live).recipients` and `Compose Reply Intro.toRecipientEmails`; only `recipType = to` is used |
| Salesforce rows not updated | Check `Build Results Report.perPolicy`, `Perform a query1`, and `Update a custom object` |
| Report doesn't include no-file policies | Check `Perform a query → Merge Policy And MSG Results` and `Mark MSG Processed → Merge Policy And MSG Results` connections |
| Date update fails | Check the plain JavaScript `Date_to_Contact__c` expression in `Update a custom object` |
| No items reach archiver | `Attach MSG Binary` is skipping due to `processedMsgItemIds`, or downloader returned 0 |
| `MSG binary property "data" not found` | Source file isn't `.msg` or downloader didn't load binary |
| `SharePoint Library URL is required` | `HTTP Request.webUrl` empty — folder path build failed in `Code in JavaScript` / Graph step |
| Wrong archive folder | `SharePoint Email Archiver.libraryUrl` expression |
| Re-sending the same MSG | Inspect workflow `staticData.processedMsgItemIds` |
| Email body or recipients missing/malformed | Check `Parse MSG (Live)` output and `Compose Reply Intro` derived fields |

---

## 8. Useful MCP commands

```text
# Read latest workflow state
mcp2_n8n_get_workflow id="ov83InayNQIVLX59" mode="full"

# Run validation
mcp2_n8n_validate_workflow id="ov83InayNQIVLX59"

# List recent executions
mcp2_n8n_executions action="list" workflowId="ov83InayNQIVLX59" limit=10

# Inspect a specific execution’s key nodes
mcp2_n8n_executions action="get" id="<execId>" mode="filtered" \
  nodeNames=["Perform a query","Merge Policy And MSG Results","Build Results Report","Update a custom object"]
```

---

## 9. Change log

| Date | Change | Notes |
| --- | --- | --- |
| 2026-04-28 | Initial documentation written | Captured live + disabled branches, idempotency model. |
| 2026-04-28 | Replaced AI language detection with `Detect Language` Code node | Added §2.7a. Disabled `AI Agent1` and `OpenAI Chat Model`. Rewired `Code in JavaScript2 → Detect Language → English by OCR`. Output contract unchanged (`output: 1` Hebrew, `2` English, `0` unknown). |
| 2026-04-28 | Removed obsolete language-detection nodes | Deleted `AI Agent1`, `OpenAI Chat Model`, `English by field`, `Hebrew by field`. Active language chain is now: `Code in JavaScript2 → Detect Language → English by OCR → Hebrew by OCR`. |
| 2026-04-28 | Removed `Merge1` | Dead leftover from the old reply-by-language design. `Attach MSG Binary` already received binaries directly from `SharePoint Library Downloader`, so Merge1 was redundant. |
| 2026-04-28 | Wired language detection into the live archive path | Added `Parse MSG (Live)` and `Compose Reply Intro` between `Attach MSG Binary` and `SharePoint Email Archiver`. Archiver now uses `forwardIntro = {{ $json.replyIntroHtml }}` (HE or EN reminder text based on detected language). Removed orphan nodes: `Detect Language`, `Code in JavaScript2`, `English by OCR`, `Hebrew by OCR`, `Get Graph ID`. |
| 2026-04-28 | Salesforce-first language decision | `Compose Reply Intro` now reads `Customer_contact_language__c` from `Perform a query` first (`עברית` → he, `אנגלית` → en). Body Unicode-range detection is used only when the field is null/empty/unrecognized. `languageDetection.source` records which path was taken. |
| 2026-04-28 | Added results report + non-fatal archiver | `SharePoint Email Archiver` set to `onError: continueRegularOutput`. `Mark MSG Processed` now skips errored items so failed sends retry next run. New `Build Results Report` final node returns `{ runAt, counts, perMessage[], perPolicy[] }` with `overallStatus` per policy — ready to drive a Salesforce update node. |
| 2026-04-28 | Dynamic sender via data table | Added `Collection_Manager__c` to the SOQL query. Created n8n data table `collection_manager_senders` (managerName → email) with seed row `אירנה מורושק → afiks@howden.co.il`. Added `Load Senders` node (side branch off `Perform a query`). `Compose Reply Intro` now resolves `senderEmail`, with fallback to `afiks@howden.co.il`. `SharePoint Email Archiver.userId` is now `={{ $json.senderEmail }}`. Manager name also drives the reminder signature. Report exposes `collectionManager`, `senderEmail`, `senderResolutionSource`. |
| 2026-04-28 | Switched sender mapping to hardcoded map | n8n self-hosted (community) lacks the Data Table feature scoped to the workflow's project. Removed `Load Senders` node and the data table. Mapping now lives in `MANAGER_TO_EMAIL` at the top of `Compose Reply Intro`. Same Salesforce field, same fallback behavior. `senderResolution.source` value changes from `datatable` to `hardcoded-map`. |
| 2026-04-30 | Synced doc with live workflow | Live workflow now queries only policies whose `Date_to_Contact__c = TODAY`, includes `Novidea_HPC__Policy_Number__c` and `Account_Name__c`, derives TO recipients from the parsed MSG, sets `SharePoint Email Archiver.to = {{ $json.toRecipientEmails }}`, sets subject prefix from policy number, has expanded manager/sender map + display-name translations, and continues after `Build Results Report` to update matching `Collection_management__c` records. |
| 2026-04-30 | Added no-MSG aggregation reporting | Added `Merge Policy And MSG Results` node. `Perform a query` now also feeds the merge with all selected Salesforce policies, while `Mark MSG Processed` feeds sent/failed MSG outcomes. `Build Results Report` now runs after the merge and reads archive outcomes from `Mark MSG Processed`, allowing policies with no matched MSG files to appear in `perPolicy` as `overallStatus: no-files`. |
| 2026-04-30 | Added policy number to forwarded subject without server package deploy | Because the Howden server was still running the old custom node without `forwardSubjectSuffix`, the live workflow now uses a server-safe prefix workaround that reads `Novidea_HPC__Policy_Number__c` directly from `Perform a query`: `forwardSubjectPrefix = "FW: " + policy number + " - "`. This produces subjects like `FW: 12345678 - RE: AFIK TEST` and requires no custom-node redeploy. |
| 2026-04-30 | Removed disallowed `@hebcal/core` dependency | Deleted `Code in JavaScript1` and rewired `Perform a query1` directly to `Update a custom object`. Replaced the `Date_to_Contact__c` expression with plain JavaScript that adds 10 days and skips Friday/Saturday only. |
