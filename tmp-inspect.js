const db = require('better-sqlite3')('/home/node/.n8n/database.sqlite', { readonly: true });
const r = db.prepare("SELECT name, nodes FROM workflow_entity WHERE id = 'xFwpnsFkybPnTQwS'").get();
if (!r) { console.log('WORKFLOW NOT FOUND'); process.exit(0); }
console.log('WORKFLOW NAME:', r.name);
const nodes = JSON.parse(r.nodes);
for (const n of nodes) {
  if (n.type && String(n.type).toLowerCase().includes('sharepoint')) {
    console.log('----------------------------------------');
    console.log('TYPE:    ', n.type);
    console.log('NAME:    ', n.name);
    console.log('VERSION: ', n.typeVersion);
    console.log('PARAMS:');
    console.log(JSON.stringify(n.parameters, null, 2));
  }
}

// Also show the last execution
const ex = db.prepare("SELECT id, finished, stoppedAt, status FROM execution_entity WHERE workflowId='xFwpnsFkybPnTQwS' ORDER BY id DESC LIMIT 3").all();
console.log('========================================');
console.log('RECENT EXECUTIONS:', ex);
