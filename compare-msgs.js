const fs = require('fs');
const MsgReader = require('@kenjiuno/msgreader').default;

function parseMsg(filePath) {
  const buf = fs.readFileSync(filePath);
  const reader = new MsgReader(buf);
  const msg = reader.getFileData();
  
  return {
    subject: msg.subject,
    senderName: msg.senderName,
    senderEmail: msg.senderSmtpAddress || msg.senderEmail,
    internetMessageId: msg.internetMessageId,
    conversationId: msg.conversationId,
    conversationIndex: msg.conversationIndex,
    conversationTopic: msg.conversationTopic,
    recipients: (msg.recipients || []).map(r => ({
      name: r.name,
      email: r.email || r.smtpAddress,
      recipType: r.recipType
    })),
    headers: msg.headers ? msg.headers.substring(0, 2000) : null,
    transportHeaders: msg.transportMessageHeaders ? msg.transportMessageHeaders.substring(0, 2000) : null,
  };
}

console.log('=== ORIGINAL MSG (FW_ - Copy.msg) ===');
const orig = parseMsg('FW_  - Copy.msg');
console.log(JSON.stringify(orig, null, 2));

console.log('\n=== REPLY MSG (Re_ FW_ .msg) ===');
const reply = parseMsg('Re_ FW_ .msg');
console.log(JSON.stringify(reply, null, 2));

console.log('\n=== THREADING COMPARISON ===');
console.log('Original Message-ID:', orig.internetMessageId);
console.log('Reply In-Reply-To from headers:', reply.headers ? (reply.headers.match(/In-Reply-To:\s*(.+)/i) || ['','not found'])[1] : 'no headers');
console.log('Reply References from headers:', reply.headers ? (reply.headers.match(/References:\s*(.+)/i) || ['','not found'])[1] : 'no headers');
console.log('Original conversationIndex:', orig.conversationIndex);
console.log('Reply conversationIndex:', reply.conversationIndex);
console.log('Original conversationTopic:', orig.conversationTopic);
console.log('Reply conversationTopic:', reply.conversationTopic);
console.log('Same conversationIndex?', orig.conversationIndex === reply.conversationIndex);
