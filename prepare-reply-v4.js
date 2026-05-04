const meta = $input.item.json.emailMetadataJson;

// ── Configuration ──
const SENDER_EMAIL = 'amiram@ofekpoint.com';
const SENDER_NAME = 'Collections Department';

const REMINDER_HTML = '<div style="font-family:Calibri,Arial,sans-serif;font-size:14px;direction:rtl;text-align:right;">' +
  '<p>\u05e9\u05dc\u05d5\u05dd \u05e8\u05d1,</p>' +
  '<p>\u05d4\u05e8\u05d9\u05e0\u05d9 \u05dc\u05d4\u05d6\u05db\u05d9\u05e8\u05db\u05dd \u05db\u05d9 \u05d8\u05e8\u05dd \u05d4\u05ea\u05e7\u05d1\u05dc \u05ea\u05e9\u05dc\u05d5\u05dd \u05d1\u05d2\u05d9\u05df \u05d4\u05e4\u05d5\u05dc\u05d9\u05e1\u05d4.</p>' +
  '<p>\u05e0\u05d5\u05d3\u05d4 \u05dc\u05d8\u05d9\u05e4\u05d5\u05dc\u05db\u05dd \u05d1\u05d4\u05e7\u05d3\u05dd.</p>' +
  '<p>\u05d1\u05d1\u05e8\u05db\u05d4,<br/>\u05de\u05d7\u05dc\u05e7\u05ea \u05d2\u05d1\u05d9\u05d9\u05d4</p></div>';

// ── Recipients ──
// Filter out recipients without valid SMTP addresses (e.g. X500/Exchange DN addresses)
const isSmtp = (email) => email && email.includes('@') && !email.startsWith('/');
const toList = (meta.to || []).filter(r => isSmtp(r.email)).map(r => ({ email: r.email, name: r.name || r.email }));
const ccList = (meta.cc || []).filter(r => isSmtp(r.email)).map(r => ({ email: r.email, name: r.name || r.email }));

if (meta.sender && meta.sender.email) {
  const already = toList.some(r => r.email.toLowerCase() === meta.sender.email.toLowerCase());
  if (!already) toList.push({ email: meta.sender.email, name: meta.sender.name || meta.sender.email });
}

const filterSelf = (list) => list.filter(r => r.email.toLowerCase() !== SENDER_EMAIL.toLowerCase());
const finalTo = filterSelf(toList);
const finalCc = filterSelf(ccList);

// ── Subject ──
let subject = meta.subject || '';
if (!subject.match(/^Re:/i)) subject = 'Re: ' + subject;

// ── Quoted body ──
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

// ── Build raw MIME message ──
const boundary = 'boundary_' + Date.now();
const CRLF = String.fromCharCode(13) + String.fromCharCode(10);

function encodeRfc2047(str) {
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

// Threading headers - critical for Outlook conversation grouping
if (meta.internetMessageId) {
  mime += 'In-Reply-To: ' + meta.internetMessageId + CRLF;
  mime += 'References: ' + meta.internetMessageId + CRLF;
}
if (meta.conversationIndex) {
  mime += 'Thread-Index: ' + meta.conversationIndex + CRLF;
}
// Thread-Topic: Outlook uses this + Thread-Index to group conversations
if (meta.threadTopic) {
  mime += 'Thread-Topic: ' + encodeRfc2047(meta.threadTopic) + CRLF;
} else if (meta.subject) {
  // Strip Re:/FW: prefixes to get the base topic
  const baseTopic = meta.subject.replace(/^(Re|Fw|Fwd):\s*/gi, '').trim();
  mime += 'Thread-Topic: ' + encodeRfc2047(baseTopic) + CRLF;
}

mime += 'MIME-Version: 1.0' + CRLF;
mime += 'Content-Type: text/html; charset=UTF-8' + CRLF;
mime += 'Content-Transfer-Encoding: base64' + CRLF;
mime += CRLF;
mime += Buffer.from(htmlBody, 'utf8').toString('base64') + CRLF;

return {
  json: {
    senderEmail: SENDER_EMAIL,
    mimeBase64: Buffer.from(mime, 'utf8').toString('base64'),
    _debug: {
      originalMessageId: meta.internetMessageId,
      replySubject: subject,
      toCount: finalTo.length,
      ccCount: finalCc.length,
      hasInReplyTo: !!meta.internetMessageId,
      hasThreadIndex: !!meta.conversationIndex,
      mimeLength: mime.length,
    }
  }
};
