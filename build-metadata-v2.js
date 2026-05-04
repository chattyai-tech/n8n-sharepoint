const msg = $input.item.json;
const sp = $('SharePoint Item Created').first().json;

function fmt(r) {
  if (!r) return null;
  if (Array.isArray(r)) return r.map(fmt);
  return { name: r.name || null, email: r.email || r.smtpAddress || null };
}

const allRecip = msg.recipients || [];
const toList = allRecip.filter(r => !r.recipType || r.recipType === 'to' || r.recipType === 1);
const ccList = allRecip.filter(r => r.recipType === 'cc' || r.recipType === 2);
const bccList = allRecip.filter(r => r.recipType === 'bcc' || r.recipType === 3);

const attachments = (msg.attachments || []).map(a => ({
  fileName: a.fileName || a.name || null,
  mimeType: a.mimeTag || a.contentType || null,
  contentLength: a.contentLength || (a.content ? a.content.length : null),
  isInline: !!(a.pidContentId || a.isInline),
  contentId: a.pidContentId || a.contentId || null,
  extension: a.fileNameExt || (a.fileName && a.fileName.includes('.') ? a.fileName.split('.').pop() : null),
}));

// ── Extract threading info from transport headers ──
// MsgParser doesn't expose Thread-Index, internetMessageId etc as properties
// but they are available in the raw transport headers
const hdrs = msg.headers || msg.transportMessageHeaders || '';

function extractHeader(name) {
  // Match header name, then capture value which may span multiple lines (folded headers)
  const re = new RegExp(name + ':\\s*\\n?\\s*([^\\r\\n]+)', 'i');
  const m = hdrs.match(re);
  return m ? m[1].trim() : null;
}

// Extract SMTP addresses from To header for recipients that only have X500 addresses
function extractSmtpFromHeaders() {
  const toHeader = extractHeader('To') || '';
  const result = {};
  // Match patterns like "Name <email@domain.com>" or just "email@domain.com"
  const emailRe = /([^<,;]+?)\s*<([^>]+@[^>]+)>/g;
  let match;
  while ((match = emailRe.exec(toHeader)) !== null) {
    result[match[1].trim().toLowerCase()] = match[2].trim();
  }
  return result;
}

const headerSmtpMap = extractSmtpFromHeaders();

// Resolve SMTP addresses for recipients that have X500/DN addresses
function resolveEmail(recipient) {
  const email = recipient.email || recipient.smtpAddress;
  if (email && email.includes('@') && !email.startsWith('/')) return email;
  // Try to find SMTP from transport headers by name
  const name = (recipient.name || '').toLowerCase();
  if (name && headerSmtpMap[name]) return headerSmtpMap[name];
  return email; // fallback to whatever we have
}

const internetMessageId = msg.internetMessageId || msg.messageId || extractHeader('Message-ID');
const conversationIndex = msg.conversationIndex || extractHeader('Thread-Index');
const threadTopic = msg.conversationTopic || extractHeader('Thread-Topic');

const emailMetadataJson = {
  file: {
    fileName: sp.name || null,
    fileSize: sp.size || null,
    sharePointItemId: sp.itemId || null,
    driveId: sp.driveId || null,
    siteId: sp.siteId || null,
    fullPath: sp.fullPath || null,
    webUrl: sp.webUrl || null,
    createdDateTime: sp.createdDateTime || null,
    lastModifiedDateTime: sp.lastModifiedDateTime || null,
  },
  transportHeaders: hdrs || null,
  messageClass: msg.messageClass || null,
  internetMessageId: internetMessageId,
  conversationId: msg.conversationId || null,
  conversationIndex: conversationIndex,
  threadTopic: threadTopic,
  subject: msg.subject || null,
  sender: {
    name: msg.senderName || null,
    email: msg.senderSmtpAddress || msg.senderEmail || null,
  },
  from: {
    name: msg.senderName || null,
    email: msg.senderSmtpAddress || msg.senderEmail || null,
  },
  replyTo: msg.replyTo || null,
  to: fmt(toList).map(r => ({ ...r, email: resolveEmail(r) })),
  cc: fmt(ccList).map(r => ({ ...r, email: resolveEmail(r) })),
  bcc: fmt(bccList),
  sentOn: msg.sentOn || msg.clientSubmitTime || null,
  receivedTime: msg.receivedTime || msg.messageDeliveryTime || null,
  creationTime: msg.creationTime || null,
  lastModificationTime: msg.lastModificationTime || null,
  importance: msg.importance !== undefined ? msg.importance : null,
  priority: msg.priority !== undefined ? msg.priority : null,
  sensitivity: msg.sensitivity !== undefined ? msg.sensitivity : null,
  categories: msg.categories || null,
  bodyText: msg.body || null,
  bodyHtml: msg.bodyHTML || msg.bodyHtml || null,
  attachments: attachments,
  parseStatus: 'success',
  rawMsgData: msg,
};

return {
  json: {
    emailMetadataJson,
    emailMetadataJsonString: JSON.stringify(emailMetadataJson, null, 2),
  },
};
