const meta = $input.item.json.emailMetadataJson;

// ── Configuration ──
// CHANGE THIS to the mailbox that will SEND the reply
const SENDER_EMAIL = 'amiram@ofekpoint.com';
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
const CRLF = String.fromCharCode(13) + String.fromCharCode(10);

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
mime += 'From: ' + fmtAddr(SENDER_NAME, SENDER_EMAIL) + CRLF;
mime += 'To: ' + finalTo.map(r => fmtAddr(r.name, r.email)).join(', ') + CRLF;
if (finalCc.length > 0) {
  mime += 'Cc: ' + finalCc.map(r => fmtAddr(r.name, r.email)).join(', ') + CRLF;
}
mime += 'Subject: ' + encodeRfc2047(subject) + CRLF;
mime += 'Date: ' + new Date().toUTCString() + CRLF;

// Threading headers - the key to conversation grouping
if (meta.internetMessageId) {
  mime += 'In-Reply-To: ' + meta.internetMessageId + CRLF;
  mime += 'References: ' + meta.internetMessageId + CRLF;
}
if (meta.conversationIndex) {
  mime += 'Thread-Index: ' + meta.conversationIndex + CRLF;
}

mime += 'MIME-Version: 1.0' + CRLF;
mime += 'Content-Type: multipart/alternative; boundary="' + boundary + '"' + CRLF;
mime += CRLF;

// Plain text part
const plainText = (meta.bodyText || subject || 'Payment reminder').substring(0, 500);
mime += '--' + boundary + CRLF;
mime += 'Content-Type: text/plain; charset=UTF-8' + CRLF;
mime += 'Content-Transfer-Encoding: base64' + CRLF;
mime += CRLF;
mime += Buffer.from(plainText, 'utf8').toString('base64') + CRLF;

// HTML part
mime += '--' + boundary + CRLF;
mime += 'Content-Type: text/html; charset=UTF-8' + CRLF;
mime += 'Content-Transfer-Encoding: base64' + CRLF;
mime += CRLF;
mime += Buffer.from(htmlBody, 'utf8').toString('base64') + CRLF;

mime += '--' + boundary + '--' + CRLF;

// Standard base64 encode the entire MIME message for Graph API
// Graph sendMail with Content-Type: text/plain expects standard base64 (NOT base64url)
const mimeBase64 = Buffer.from(mime, 'utf8').toString('base64');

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
};
