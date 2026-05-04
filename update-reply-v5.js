const http = require('http');
const fs = require('fs');
const path = require('path');

const workflowId = 'tj0kj1zj5qpX7y0O';
const apiKey = process.env.N8N_API_KEY;
if (!apiKey) { console.error('Set N8N_API_KEY env var'); process.exit(1); }

// Read the prepare reply code
const prepReplyCode = fs.readFileSync(
  path.join(__dirname, 'prepare-reply-v4.js'), 'utf8'
);

// GET the current workflow
const getOpts = {
  hostname: 'localhost', port: 5678,
  path: `/api/v1/workflows/${workflowId}`,
  method: 'GET',
  headers: { 'X-N8N-API-KEY': apiKey }
};

const req = http.request(getOpts, (res) => {
  let body = '';
  res.on('data', chunk => body += chunk);
  res.on('end', () => {
    if (res.statusCode !== 200) {
      console.error('GET failed:', res.statusCode, body.substring(0, 300));
      return;
    }
    const wf = JSON.parse(body);

    // Remove old reply nodes
    wf.nodes = wf.nodes.filter(n =>
      n.name !== 'Prepare Reply All' &&
      n.name !== 'Send Reply All'
    );

    // Add Prepare Reply All (Code node) - outputs rawMime (base64 encoded)
    wf.nodes.push({
      parameters: {
        mode: "runOnceForEachItem",
        jsCode: prepReplyCode
      },
      id: "prep_reply",
      name: "Prepare Reply All",
      position: [1520, 208],
      type: "n8n-nodes-base.code",
      typeVersion: 2
    });

    // Add Create Draft from MIME (HTTP Request)
    // POST /users/{id}/messages with Content-Type: text/plain
    // Body = base64-encoded MIME → creates a draft message
    wf.nodes.push({
      parameters: {
        method: "POST",
        url: "=https://graph.microsoft.com/v1.0/users/{{ $('Prepare Reply All').item.json.senderEmail }}/messages",
        authentication: "predefinedCredentialType",
        nodeCredentialType: "microsoftOutlookOAuth2Api",
        sendHeaders: true,
        headerParameters: {
          parameters: [
            { name: "Content-Type", value: "text/plain" }
          ]
        },
        sendBody: true,
        contentType: "raw",
        rawContentType: "text/plain",
        body: "={{ $('Prepare Reply All').item.json.mimeBase64 }}",
        options: {}
      },
      id: "create_draft",
      name: "Create Draft from MIME",
      position: [1776, 208],
      type: "n8n-nodes-base.httpRequest",
      typeVersion: 4.2,
      credentials: {
        microsoftOutlookOAuth2Api: {
          id: "tiEZB617rp9NtZqF",
          name: "Microsoft Outlook account"
        }
      }
    });

    // Add Send Draft (HTTP Request)
    // POST /users/{id}/messages/{draftId}/send
    wf.nodes.push({
      parameters: {
        method: "POST",
        url: "=https://graph.microsoft.com/v1.0/users/{{ $('Prepare Reply All').item.json.senderEmail }}/messages/{{ $json.id }}/send",
        authentication: "predefinedCredentialType",
        nodeCredentialType: "microsoftOutlookOAuth2Api",
        options: {}
      },
      id: "send_draft",
      name: "Send Draft",
      position: [2032, 208],
      type: "n8n-nodes-base.httpRequest",
      typeVersion: 4.2,
      credentials: {
        microsoftOutlookOAuth2Api: {
          id: "tiEZB617rp9NtZqF",
          name: "Microsoft Outlook account"
        }
      }
    });

    // Update connections
    delete wf.connections['Send Reply All'];
    delete wf.connections['Prepare Reply All'];
    wf.connections['Build Metadata JSON'] = {
      main: [[{ node: "Prepare Reply All", type: "main", index: 0 }]]
    };
    wf.connections['Prepare Reply All'] = {
      main: [[{ node: "Create Draft from MIME", type: "main", index: 0 }]]
    };
    wf.connections['Create Draft from MIME'] = {
      main: [[{ node: "Send Draft", type: "main", index: 0 }]]
    };

    // PUT the updated workflow
    const putData = JSON.stringify({
      name: wf.name,
      nodes: wf.nodes,
      connections: wf.connections,
      settings: wf.settings
    });

    const putOpts = {
      hostname: 'localhost', port: 5678,
      path: `/api/v1/workflows/${workflowId}`,
      method: 'PUT',
      headers: {
        'Content-Type': 'application/json',
        'Content-Length': Buffer.byteLength(putData),
        'X-N8N-API-KEY': apiKey
      }
    };

    const putReq = http.request(putOpts, (putRes) => {
      let putBody = '';
      putRes.on('data', chunk => putBody += chunk);
      putRes.on('end', () => {
        if (putRes.statusCode === 200) {
          const r = JSON.parse(putBody);
          console.log('SUCCESS: Workflow updated. ID:', r.id, 'Nodes:', r.nodes?.length);
          const names = r.nodes.map(n => n.name);
          console.log('Nodes:', names.join(' -> '));
        } else {
          console.error('PUT failed:', putRes.statusCode, putBody.substring(0, 500));
        }
      });
    });
    putReq.on('error', e => console.error('PUT error:', e.message));
    putReq.write(putData);
    putReq.end();
  });
});
req.on('error', e => console.error('GET error:', e.message));
req.end();
