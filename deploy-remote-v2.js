const https = require('https');
const fs = require('fs');
const path = require('path');

const REMOTE_API_KEY = process.env.N8N_API_KEY_REMOTE;
const REMOTE_HOST = 'n8ntest.howden.co.il';

if (!REMOTE_API_KEY) {
  console.error('Set N8N_API_KEY_REMOTE env var');
  process.exit(1);
}

// Read latest code from local files
const buildMetadataCode = fs.readFileSync(path.join(__dirname, 'build-metadata-v2.js'), 'utf8');
const prepReplyCode = fs.readFileSync(path.join(__dirname, 'prepare-reply-v4.js'), 'utf8');

// Remote credential IDs
const SP_CRED = { id: 'cXDNgQS2CUpmvYB0', name: 'Microsoft SharePoint Downloader account' };
const OUTLOOK_CRED = { id: 'NG2goe2Q0A3WKxn8', name: 'Microsoft Outlook account 2' };

// Build the full workflow definition
const workflow = {
  name: 'SharePoint MSG Reply-All',
  nodes: [
    {
      parameters: {
        pollTimes: { item: [{ mode: 'everyMinute' }] },
        libraryUrl: '=https://ofekpoint.sharepoint.com/sites/general/test111',
        extensionsAllowlist: 'msg',
        maxItemsPerPoll: 10
      },
      id: 'trigger',
      name: 'SharePoint Item Created',
      position: [256, 304],
      type: 'n8n-nodes-sharepoint-downloader.sharePointItemCreated',
      typeVersion: 1,
      credentials: { microsoftSharePointDownloaderOAuth2: SP_CRED }
    },
    {
      parameters: {
        conditions: {
          combinator: 'and',
          conditions: [{
            id: 'cond1',
            leftValue: '={{ $json.name }}',
            operator: { operation: 'endsWith', type: 'string' },
            rightValue: '.msg'
          }],
          options: { caseSensitive: false, leftValue: '', typeValidation: 'loose', version: 2 }
        },
        options: {}
      },
      id: 'if_msg',
      name: 'Is MSG File',
      position: [512, 304],
      type: 'n8n-nodes-base.if',
      typeVersion: 2.2
    },
    {
      parameters: {
        libraryUrl: '=https://ofekpoint.sharepoint.com/sites/general/test111',
        fileItemId: '={{ $json.itemId }}'
      },
      id: 'downloader',
      name: 'Download MSG File',
      position: [752, 208],
      type: 'n8n-nodes-sharepoint-downloader.sharePointLibraryDownloader',
      typeVersion: 1,
      credentials: { microsoftSharePointDownloaderOAuth2: SP_CRED }
    },
    {
      parameters: {},
      id: 'msgparser',
      name: 'Parse MSG',
      position: [1008, 208],
      type: '@netplans/n8n-nodes-msgparser.msgParser',
      typeVersion: 1
    },
    {
      parameters: {
        mode: 'runOnceForEachItem',
        jsCode: buildMetadataCode
      },
      id: 'code_enrich',
      name: 'Build Metadata JSON',
      position: [1264, 208],
      type: 'n8n-nodes-base.code',
      typeVersion: 2
    },
    {
      parameters: {
        mode: 'runOnceForEachItem',
        jsCode: prepReplyCode
      },
      id: 'prep_reply',
      name: 'Prepare Reply All',
      position: [1520, 208],
      type: 'n8n-nodes-base.code',
      typeVersion: 2
    },
    {
      parameters: {
        method: 'POST',
        url: "=https://graph.microsoft.com/v1.0/users/{{ $('Prepare Reply All').item.json.senderEmail }}/messages",
        authentication: 'predefinedCredentialType',
        nodeCredentialType: 'microsoftOutlookOAuth2Api',
        sendHeaders: true,
        headerParameters: {
          parameters: [{ name: 'Content-Type', value: 'text/plain' }]
        },
        sendBody: true,
        contentType: 'raw',
        rawContentType: 'text/plain',
        body: "={{ $('Prepare Reply All').item.json.mimeBase64 }}",
        options: {}
      },
      id: 'create_draft',
      name: 'Create Draft from MIME',
      position: [1776, 208],
      type: 'n8n-nodes-base.httpRequest',
      typeVersion: 4.2,
      credentials: { microsoftOutlookOAuth2Api: OUTLOOK_CRED }
    },
    {
      parameters: {
        method: 'POST',
        url: "=https://graph.microsoft.com/v1.0/users/{{ $('Prepare Reply All').item.json.senderEmail }}/messages/{{ $json.id }}/send",
        authentication: 'predefinedCredentialType',
        nodeCredentialType: 'microsoftOutlookOAuth2Api',
        options: {}
      },
      id: 'send_draft',
      name: 'Send Draft',
      position: [2032, 208],
      type: 'n8n-nodes-base.httpRequest',
      typeVersion: 4.2,
      credentials: { microsoftOutlookOAuth2Api: OUTLOOK_CRED }
    }
  ],
  connections: {
    'SharePoint Item Created': { main: [[{ node: 'Is MSG File', type: 'main', index: 0 }]] },
    'Is MSG File': { main: [[{ node: 'Download MSG File', type: 'main', index: 0 }]] },
    'Download MSG File': { main: [[{ node: 'Parse MSG', type: 'main', index: 0 }]] },
    'Parse MSG': { main: [[{ node: 'Build Metadata JSON', type: 'main', index: 0 }]] },
    'Build Metadata JSON': { main: [[{ node: 'Prepare Reply All', type: 'main', index: 0 }]] },
    'Prepare Reply All': { main: [[{ node: 'Create Draft from MIME', type: 'main', index: 0 }]] },
    'Create Draft from MIME': { main: [[{ node: 'Send Draft', type: 'main', index: 0 }]] }
  },
  settings: { executionOrder: 'v1' }
};

function httpsRequest(options, body) {
  return new Promise((resolve, reject) => {
    const req = https.request(options, (res) => {
      let data = '';
      res.on('data', chunk => data += chunk);
      res.on('end', () => {
        if (res.statusCode >= 200 && res.statusCode < 300) {
          resolve(JSON.parse(data));
        } else {
          reject(new Error(`HTTP ${res.statusCode}: ${data.substring(0, 500)}`));
        }
      });
    });
    req.on('error', reject);
    if (body) req.write(body);
    req.end();
  });
}

async function main() {
  // 1. Check if workflow already exists on remote
  console.log('1. Checking remote for existing workflow...');
  const remoteWfs = await httpsRequest({
    hostname: REMOTE_HOST, port: 443,
    path: '/api/v1/workflows',
    method: 'GET',
    headers: { 'X-N8N-API-KEY': REMOTE_API_KEY }
  });

  const existing = remoteWfs.data?.find(w => w.name === workflow.name);
  const payload = JSON.stringify(workflow);

  if (existing) {
    console.log('   Found existing:', existing.id, '- updating...');
    const result = await httpsRequest({
      hostname: REMOTE_HOST, port: 443,
      path: `/api/v1/workflows/${existing.id}`,
      method: 'PUT',
      headers: {
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(payload),
        'X-N8N-API-KEY': REMOTE_API_KEY
      }
    }, payload);
    console.log('   SUCCESS: Updated workflow', result.id);
    console.log('   Nodes:', result.nodes?.map(n => n.name).join(' -> '));
    console.log('   URL: https://' + REMOTE_HOST + '/workflow/' + result.id);
  } else {
    console.log('   Not found - creating new...');
    const result = await httpsRequest({
      hostname: REMOTE_HOST, port: 443,
      path: '/api/v1/workflows',
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(payload),
        'X-N8N-API-KEY': REMOTE_API_KEY
      }
    }, payload);
    console.log('   SUCCESS: Created workflow', result.id);
    console.log('   Nodes:', result.nodes?.map(n => n.name).join(' -> '));
    console.log('   URL: https://' + REMOTE_HOST + '/workflow/' + result.id);
  }

  console.log('\n2. DONE! Next steps:');
  console.log('   - Open the workflow URL in your browser');
  console.log('   - Verify the Outlook credential (Microsoft Outlook account 2) is the correct mailbox');
  console.log('   - Update SENDER_EMAIL in "Prepare Reply All" node if the sender is different');
  console.log('   - Update the SharePoint libraryUrl if the folder is different');
  console.log('   - Activate the workflow when ready');
}

main().catch(e => {
  console.error('FAILED:', e.message);
  process.exit(1);
});
