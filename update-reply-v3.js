const http = require('http');
const fs = require('fs');
const path = require('path');

const workflowId = 'tj0kj1zj5qpX7y0O';
const apiKey = process.env.N8N_API_KEY;
if (!apiKey) { console.error('Set N8N_API_KEY env var'); process.exit(1); }

// Read the combined send-reply code from file
const sendReplyCode = fs.readFileSync(
  path.join(__dirname, 'send-reply-code.js'), 'utf8'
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

    // Remove the old "Prepare Reply All" and "Send Reply All" nodes
    wf.nodes = wf.nodes.filter(n =>
      n.name !== 'Prepare Reply All' && n.name !== 'Send Reply All'
    );

    // Add new combined "Send Reply All" Code node
    wf.nodes.push({
      parameters: {
        mode: "runOnceForEachItem",
        jsCode: sendReplyCode
      },
      id: "send_reply_combined",
      name: "Send Reply All",
      position: [1520, 208],
      type: "n8n-nodes-base.code",
      typeVersion: 2,
      credentials: {
        microsoftOutlookOAuth2Api: {
          id: "tiEZB617rp9NtZqF",
          name: "Microsoft Outlook account"
        }
      }
    });

    // Update connections: Build Metadata JSON -> Send Reply All
    // Remove old connections from "Build Metadata JSON" and "Prepare Reply All"
    delete wf.connections['Prepare Reply All'];
    wf.connections['Build Metadata JSON'] = {
      main: [[{ node: "Send Reply All", type: "main", index: 0 }]]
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
