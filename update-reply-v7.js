const http = require('http');
const fs = require('fs');
const path = require('path');

const workflowId = 'tj0kj1zj5qpX7y0O';
const apiKey = process.env.N8N_API_KEY;
if (!apiKey) { console.error('Set N8N_API_KEY env var'); process.exit(1); }

const buildMetadataCode = fs.readFileSync(path.join(__dirname, 'build-metadata-v2.js'), 'utf8');
const prepReplyCode = fs.readFileSync(path.join(__dirname, 'prepare-reply-v4.js'), 'utf8');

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

    // Update Build Metadata JSON node
    const buildNode = wf.nodes.find(n => n.name === 'Build Metadata JSON');
    if (buildNode) {
      buildNode.parameters.jsCode = buildMetadataCode;
      console.log('Updated: Build Metadata JSON');
    } else {
      console.error('Could not find Build Metadata JSON node');
    }

    // Update Prepare Reply All node
    const prepNode = wf.nodes.find(n => n.name === 'Prepare Reply All');
    if (prepNode) {
      prepNode.parameters.jsCode = prepReplyCode;
      console.log('Updated: Prepare Reply All');
    } else {
      console.error('Could not find Prepare Reply All node');
    }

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
          
          // Verify fixes
          const bm = r.nodes.find(n => n.name === 'Build Metadata JSON');
          const pr = r.nodes.find(n => n.name === 'Prepare Reply All');
          if (bm) {
            const code = bm.parameters.jsCode;
            console.log('Build Metadata: extractHeader=', code.includes('extractHeader'));
            console.log('Build Metadata: Thread-Index=', code.includes('Thread-Index'));
            console.log('Build Metadata: threadTopic=', code.includes('threadTopic'));
            console.log('Build Metadata: resolveEmail=', code.includes('resolveEmail'));
          }
          if (pr) {
            const code = pr.parameters.jsCode;
            console.log('Prepare Reply: Thread-Topic=', code.includes('Thread-Topic'));
            console.log('Prepare Reply: threadTopic=', code.includes('meta.threadTopic'));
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
