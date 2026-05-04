const http = require('http');

const workflowId = 'tj0kj1zj5qpX7y0O';
const apiKey = process.env.N8N_API_KEY || 'YOUR_API_KEY_HERE';

const workflow = {
  name: "SharePoint MSG Metadata Extractor",
  nodes: [
    {
      parameters: {
        pollTimes: { item: [{ mode: "everyMinute" }] },
        libraryUrl: "=https://ofekpoint.sharepoint.com/sites/general/test111",
        extensionsAllowlist: "msg",
        maxItemsPerPoll: 10
      },
      id: "trigger",
      name: "SharePoint Item Created",
      position: [256, 304],
      type: "n8n-nodes-sharepoint-downloader.sharePointItemCreated",
      typeVersion: 1,
      credentials: {
        microsoftSharePointDownloaderOAuth2: {
          id: "yXZjiTwJFaGt88Oe",
          name: "Microsoft SharePoint Downloader account"
        }
      }
    },
    {
      parameters: {
        conditions: {
          combinator: "and",
          conditions: [{
            id: "cond1",
            leftValue: "={{ $json.name }}",
            operator: { operation: "endsWith", type: "string" },
            rightValue: ".msg"
          }],
          options: { caseSensitive: false, leftValue: "", typeValidation: "loose", version: 2 }
        },
        options: {}
      },
      id: "if_msg",
      name: "Is MSG File",
      position: [512, 304],
      type: "n8n-nodes-base.if",
      typeVersion: 2.2
    },
    {
      parameters: {
        libraryUrl: "=https://ofekpoint.sharepoint.com/sites/general/test111",
        fileItemId: "={{ $json.itemId }}"
      },
      id: "downloader",
      name: "Download MSG File",
      position: [752, 208],
      type: "n8n-nodes-sharepoint-downloader.sharePointLibraryDownloader",
      typeVersion: 1,
      credentials: {
        microsoftSharePointDownloaderOAuth2: {
          id: "yXZjiTwJFaGt88Oe",
          name: "Microsoft SharePoint Downloader account"
        }
      }
    },
    {
      parameters: { inputBinaryFieldName: "data" },
      id: "msgparser",
      name: "Parse MSG",
      position: [1008, 208],
      type: "@netplans/n8n-nodes-msgparser.msgParser",
      typeVersion: 1
    },
    {
      parameters: {
        mode: "runOnceForEachItem",
        jsCode: `const msg = $input.item.json;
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
  transportHeaders: msg.headers || msg.transportMessageHeaders || null,
  messageClass: msg.messageClass || null,
  internetMessageId: msg.internetMessageId || msg.messageId || null,
  conversationId: msg.conversationId || null,
  conversationIndex: msg.conversationIndex || null,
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
  to: fmt(toList),
  cc: fmt(ccList),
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
};`
      },
      id: "code_enrich",
      name: "Build Metadata JSON",
      position: [1264, 208],
      type: "n8n-nodes-base.code",
      typeVersion: 2
    },
    {
      parameters: {
        mode: "runOnceForEachItem",
        jsCode: `const meta = $input.item.json.emailMetadataJson;

// ── Configuration ──
// CHANGE THIS to the mailbox that will SEND the reply
const SENDER_EMAIL = 'REPLACE_WITH_SENDER@yourdomain.com';
const SENDER_NAME = 'Collections Department';

// Fixed reminder body text (Hebrew payment reminder)
const REMINDER_HTML = '<div style="font-family:Calibri,Arial,sans-serif;font-size:14px;direction:rtl;text-align:right;">' +
  '<p>\u05e9\u05dc\u05d5\u05dd \u05e8\u05d1,</p>' +
  '<p>\u05d4\u05e8\u05d9\u05e0\u05d9 \u05dc\u05d4\u05d6\u05db\u05d9\u05e8\u05db\u05dd \u05db\u05d9 \u05d8\u05e8\u05dd \u05d4\u05ea\u05e7\u05d1\u05dc \u05ea\u05e9\u05dc\u05d5\u05dd \u05d1\u05d2\u05d9\u05df \u05d4\u05e4\u05d5\u05dc\u05d9\u05e1\u05d4.</p>' +
  '<p>\u05e0\u05d5\u05d3\u05d4 \u05dc\u05d8\u05d9\u05e4\u05d5\u05dc\u05db\u05dd \u05d1\u05d4\u05e7\u05d3\u05dd.</p>' +
  '<p>\u05d1\u05d1\u05e8\u05db\u05d4,<br/>\u05de\u05d7\u05dc\u05e7\u05ea \u05d2\u05d1\u05d9\u05d9\u05d4</p></div>';

// ── Build recipient lists ──
const toList = (meta.to || []).map(r => ({ email: r.email, name: r.name || r.email }));
const ccList = (meta.cc || []).map(r => ({ email: r.email, name: r.name || r.email }));

// Reply-all: include the original sender in To
if (meta.sender && meta.sender.email) {
  const already = toList.some(r => r.email.toLowerCase() === meta.sender.email.toLowerCase());
  if (!already) toList.push({ email: meta.sender.email, name: meta.sender.name || meta.sender.email });
}

// Remove sending mailbox from recipients
const filterSelf = (list) => list.filter(r => r.email.toLowerCase() !== SENDER_EMAIL.toLowerCase());
const finalTo = filterSelf(toList);
const finalCc = filterSelf(ccList);

// ── Subject with Re: prefix ──
let subject = meta.subject || '';
if (!subject.match(/^Re:/i)) subject = 'Re: ' + subject;

// ── Build quoted original body ──
const originalDate = meta.sentOn || meta.receivedTime || '';
const originalFrom = meta.sender ? (meta.sender.name || '') + ' <' + (meta.sender.email || '') + '>' : '';
const originalToNames = (meta.to || []).map(r => (r.name || '') + ' <' + (r.email || '') + '>').join('; ');

const quotedHeader = '<hr style="border:none;border-top:1px solid #B5C4DF;">' +
  '<div style="font-size:12px;color:#666;font-family:Calibri,sans-serif;">' +
  '<b>From:</b> ' + originalFrom.replace(/</g,'&lt;').replace(/>/g,'&gt;') + '<br/>' +
  '<b>Sent:</b> ' + originalDate + '<br/>' +
  '<b>To:</b> ' + originalToNames.replace(/</g,'&lt;').replace(/>/g,'&gt;') + '<br/>' +
  '<b>Subject:</b> ' + (meta.subject || '') + '</div>';

const origBody = meta.bodyHtml || (meta.bodyText ? '<pre>' + meta.bodyText + '</pre>' : '');

const htmlBody = '<html><body>' + REMINDER_HTML + quotedHeader +
  '<div style="padding-left:10px;border-left:2px solid #B5C4DF;">' + origBody + '</div></body></html>';

// ── Build MIME message ──
// Using raw MIME allows us to set In-Reply-To, References, Thread-Index
// which Graph API blocks in JSON sendMail (only allows x- headers)
const boundary = 'boundary_' + Date.now();

function encodeRfc2047(str) {
  // Encode non-ASCII header values per RFC 2047
  if (/^[\x20-\x7E]*$/.test(str)) return str;
  return '=?UTF-8?B?' + Buffer.from(str, 'utf8').toString('base64') + '?=';
}

function fmtAddr(name, email) {
  if (name && name !== email) return encodeRfc2047(name) + ' <' + email + '>';
  return '<' + email + '>';
}

let mime = '';
mime += 'From: ' + fmtAddr(SENDER_NAME, SENDER_EMAIL) + '\r\n';
mime += 'To: ' + finalTo.map(r => fmtAddr(r.name, r.email)).join(', ') + '\r\n';
if (finalCc.length > 0) {
  mime += 'Cc: ' + finalCc.map(r => fmtAddr(r.name, r.email)).join(', ') + '\r\n';
}
mime += 'Subject: ' + encodeRfc2047(subject) + '\r\n';
mime += 'Date: ' + new Date().toUTCString() + '\r\n';

// Threading headers — the key to conversation grouping
if (meta.internetMessageId) {
  mime += 'In-Reply-To: ' + meta.internetMessageId + '\r\n';
  mime += 'References: ' + meta.internetMessageId + '\r\n';
}
if (meta.conversationIndex) {
  mime += 'Thread-Index: ' + meta.conversationIndex + '\r\n';
}

mime += 'MIME-Version: 1.0\r\n';
mime += 'Content-Type: multipart/alternative; boundary="' + boundary + '"\r\n';
mime += '\r\n';

// Plain text part
const plainText = (meta.bodyText || subject || 'Payment reminder').substring(0, 500);
mime += '--' + boundary + '\r\n';
mime += 'Content-Type: text/plain; charset=UTF-8\r\n';
mime += 'Content-Transfer-Encoding: base64\r\n';
mime += '\r\n';
mime += Buffer.from(plainText, 'utf8').toString('base64') + '\r\n';

// HTML part
mime += '--' + boundary + '\r\n';
mime += 'Content-Type: text/html; charset=UTF-8\r\n';
mime += 'Content-Transfer-Encoding: base64\r\n';
mime += '\r\n';
mime += Buffer.from(htmlBody, 'utf8').toString('base64') + '\r\n';

mime += '--' + boundary + '--\r\n';

// Base64url encode the entire MIME message for Graph API
const mimeBase64 = Buffer.from(mime, 'utf8').toString('base64')
  .replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');

return {
  json: {
    senderEmail: SENDER_EMAIL,
    mimeBase64: mimeBase64,
    _debug: {
      originalMessageId: meta.internetMessageId,
      originalSubject: meta.subject,
      replySubject: subject,
      toCount: finalTo.length,
      ccCount: finalCc.length,
      hasInReplyTo: !!meta.internetMessageId,
      hasThreadIndex: !!meta.conversationIndex,
      mimeLength: mime.length
    }
  }
};`
      },
      id: "prep_reply",
      name: "Prepare Reply All",
      position: [1520, 208],
      type: "n8n-nodes-base.code",
      typeVersion: 2
    },
    {
      parameters: {
        method: "POST",
        url: "=https://graph.microsoft.com/v1.0/users/{{ $json.senderEmail }}/sendMail",
        authentication: "predefinedCredentialType",
        nodeCredentialType: "microsoftOutlookOAuth2Api",
        sendBody: true,
        specifyBody: "string",
        body: "={{ $json.mimeBase64 }}",
        options: {
          response: { response: { fullResponse: false } }
        },
        sendHeaders: true,
        headerParameters: {
          parameters: [
            { name: "Content-Type", value: "text/plain" }
          ]
        }
      },
      id: "send_reply",
      name: "Send Reply All",
      position: [1776, 208],
      type: "n8n-nodes-base.httpRequest",
      typeVersion: 4.2
    }
  ],
  connections: {
    "SharePoint Item Created": { main: [[{ node: "Is MSG File", type: "main", index: 0 }]] },
    "Is MSG File": { main: [[{ node: "Download MSG File", type: "main", index: 0 }]] },
    "Download MSG File": { main: [[{ node: "Parse MSG", type: "main", index: 0 }]] },
    "Parse MSG": { main: [[{ node: "Build Metadata JSON", type: "main", index: 0 }]] },
    "Build Metadata JSON": { main: [[{ node: "Prepare Reply All", type: "main", index: 0 }]] },
    "Prepare Reply All": { main: [[{ node: "Send Reply All", type: "main", index: 0 }]] }
  },
  settings: { executionOrder: "v1" }
};

const data = JSON.stringify(workflow);

const options = {
  hostname: 'localhost',
  port: 5678,
  path: `/api/v1/workflows/${workflowId}`,
  method: 'PUT',
  headers: {
    'Content-Type': 'application/json',
    'Content-Length': Buffer.byteLength(data),
    ...(apiKey ? { 'X-N8N-API-KEY': apiKey } : {})
  }
};

const req = http.request(options, (res) => {
  let body = '';
  res.on('data', chunk => body += chunk);
  res.on('end', () => {
    if (res.statusCode === 200) {
      const r = JSON.parse(body);
      console.log('SUCCESS: Workflow updated. ID:', r.id, 'Nodes:', r.nodes?.length);
    } else {
      console.log('HTTP', res.statusCode, body.substring(0, 500));
    }
  });
});

req.on('error', (e) => console.error('Error:', e.message));
req.write(data);
req.end();
