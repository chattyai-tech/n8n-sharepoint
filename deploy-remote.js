const https = require('https');
const http = require('http');

// ── Config ──
const LOCAL_WORKFLOW_ID = 'tj0kj1zj5qpX7y0O';
const LOCAL_API_KEY = process.env.N8N_API_KEY_LOCAL;
const REMOTE_API_KEY = process.env.N8N_API_KEY_REMOTE;
const REMOTE_HOST = 'n8ntest.howden.co.il';

if (!LOCAL_API_KEY || !REMOTE_API_KEY) {
  console.error('Set N8N_API_KEY_LOCAL and N8N_API_KEY_REMOTE env vars');
  process.exit(1);
}

// Credential mapping: local ID -> remote ID
const CREDENTIAL_MAP = {
  // SharePoint Downloader OAuth2
  'yXZjiTwJFaGt88Oe': { id: 'cXDNgQS2CUpmvYB0', name: 'Microsoft SharePoint Downloader account' },
  // Microsoft Outlook OAuth2 - local -> remote
  'tiEZB617rp9NtZqF': { id: 'NG2goe2Q0A3WKxn8', name: 'Microsoft Outlook account 2' },
};

function httpRequest(options, body) {
  return new Promise((resolve, reject) => {
    const lib = options.port === 5678 ? http : https;
    const req = lib.request(options, (res) => {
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
  // 1. GET local workflow
  console.log('1. Fetching local workflow...');
  const localWf = await httpRequest({
    hostname: 'localhost', port: 5678,
    path: `/api/v1/workflows/${LOCAL_WORKFLOW_ID}`,
    method: 'GET',
    headers: { 'X-N8N-API-KEY': LOCAL_API_KEY }
  });
  console.log('   Local workflow:', localWf.name, '- Nodes:', localWf.nodes.length);

  // 2. Remap credentials
  console.log('2. Remapping credentials...');
  for (const node of localWf.nodes) {
    if (node.credentials) {
      for (const [credType, credRef] of Object.entries(node.credentials)) {
        const mapped = CREDENTIAL_MAP[credRef.id];
        if (mapped) {
          console.log(`   ${node.name}: ${credType} ${credRef.id} -> ${mapped.id} (${mapped.name})`);
          node.credentials[credType] = { id: mapped.id, name: mapped.name };
        } else {
          console.warn(`   WARNING: No mapping for ${credType} ${credRef.id} in node ${node.name}`);
        }
      }
    }
    // Remove node IDs (let remote n8n assign new ones)
    // Actually keep them - n8n handles ID conflicts
  }

  // 3. Check if workflow already exists on remote
  console.log('3. Checking remote for existing workflow...');
  let existingId = null;
  try {
    const remoteWfs = await httpRequest({
      hostname: REMOTE_HOST, port: 443,
      path: '/api/v1/workflows',
      method: 'GET',
      headers: { 'X-N8N-API-KEY': REMOTE_API_KEY }
    });
    const existing = remoteWfs.data?.find(w => w.name === localWf.name);
    if (existing) {
      existingId = existing.id;
      console.log('   Found existing workflow:', existingId);
    }
  } catch (e) {
    console.log('   Could not list remote workflows:', e.message);
  }

  // 4. Create or update on remote
  const payload = JSON.stringify({
    name: localWf.name,
    nodes: localWf.nodes,
    connections: localWf.connections,
    settings: localWf.settings || {}
  });

  if (existingId) {
    console.log('4. Updating existing remote workflow:', existingId);
    const result = await httpRequest({
      hostname: REMOTE_HOST, port: 443,
      path: `/api/v1/workflows/${existingId}`,
      method: 'PUT',
      headers: {
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(payload),
        'X-N8N-API-KEY': REMOTE_API_KEY
      }
    }, payload);
    console.log('   SUCCESS: Updated workflow', result.id);
    console.log('   Nodes:', result.nodes?.map(n => n.name).join(' -> '));
  } else {
    console.log('4. Creating new workflow on remote...');
    const result = await httpRequest({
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

  console.log('\n5. DONE! Next steps:');
  console.log('   - Open the workflow in the remote n8n UI');
  console.log('   - Verify credentials are correctly assigned to each node');
  console.log('   - Update SENDER_EMAIL in "Prepare Reply All" if needed');
  console.log('   - Activate the workflow when ready');
}

main().catch(e => {
  console.error('FAILED:', e.message);
  process.exit(1);
});
