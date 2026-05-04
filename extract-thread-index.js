const fs = require('fs');
const MsgReader = require('@kenjiuno/msgreader').default;

const buf = fs.readFileSync('FW_  - Copy.msg');
const reader = new MsgReader(buf);
const msg = reader.getFileData();

// Check all possible places where Thread-Index might be
console.log('=== Looking for Thread-Index ===');
console.log('msg.conversationIndex:', msg.conversationIndex);
console.log('msg.threadIndex:', msg.threadIndex);
console.log('msg.threadTopic:', msg.threadTopic);
console.log('msg.conversationTopic:', msg.conversationTopic);

// Extract from transport headers
const headers = msg.headers || '';
const threadIndexMatch = headers.match(/Thread-Index:\s*([^\r\n]+)/i);
const threadTopicMatch = headers.match(/Thread-Topic:\s*([^\r\n]+)/i);
const messageIdMatch = headers.match(/Message-ID:\s*\n?\s*([^\r\n]+)/i);
const inReplyToMatch = headers.match(/In-Reply-To:\s*\n?\s*([^\r\n]+)/i);
const referencesMatch = headers.match(/References:\s*\n?\s*([^\r\n]+)/i);

console.log('\nFrom transport headers:');
console.log('Thread-Index:', threadIndexMatch ? threadIndexMatch[1].trim() : 'NOT FOUND');
console.log('Thread-Topic:', threadTopicMatch ? threadTopicMatch[1].trim() : 'NOT FOUND');
console.log('Message-ID:', messageIdMatch ? messageIdMatch[1].trim() : 'NOT FOUND');
console.log('In-Reply-To:', inReplyToMatch ? inReplyToMatch[1].trim() : 'NOT FOUND');
console.log('References:', referencesMatch ? referencesMatch[1].trim() : 'NOT FOUND');

// Check if msg has internetMessageId
console.log('\nmsg.internetMessageId:', msg.internetMessageId);
console.log('msg.messageId:', msg.messageId);

// Dump all keys that have values
console.log('\n=== All MSG keys with non-null values ===');
const keys = Object.keys(msg).filter(k => msg[k] !== null && msg[k] !== undefined && msg[k] !== '');
for (const k of keys.sort()) {
  const v = msg[k];
  if (typeof v === 'string' && v.length > 200) {
    console.log(k + ':', v.substring(0, 200) + '...');
  } else if (typeof v === 'object') {
    console.log(k + ': [object]');
  } else {
    console.log(k + ':', v);
  }
}
