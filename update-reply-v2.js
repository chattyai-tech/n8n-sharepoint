const http = require('http');
const fs = require('fs');
const path = require('path');

const workflowId = 'tj0kj1zj5qpX7y0O';
const apiKey = process.env.N8N_API_KEY;
if (!apiKey) { console.error('Set N8N_API_KEY env var'); process.exit(1); }

// Read the Prepare Reply All code from file
const prepReplyCode = fs.readFileSync(
  path.join(__dirname, 'prepare-reply-code.js'), 'utf8'
);

// First GET the current workflow to preserve all nodes/credentials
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

    // Find and update the Prepare Reply All node
    const prepNode = wf.nodes.find(n => n.name === 'Prepare Reply All');
    if (!prepNode) {
      console.error('Could not find "Prepare Reply All" node');
      return;
    }
    prepNode.parameters.jsCode = prepReplyCode;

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
          // Verify the code was stored correctly
          const updated = r.nodes.find(n => n.name === 'Prepare Reply All');
          if (updated) {
            const code = updated.parameters.jsCode;
            const hasFromCharCode = code.includes('String.fromCharCode');
            const hasSplitJoin = code.includes(".split('+').join('-')");
            console.log('Verify: fromCharCode=' + hasFromCharCode + ', splitJoin=' + hasSplitJoin);
          }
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
