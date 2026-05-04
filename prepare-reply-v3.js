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
const toList = (meta.to || []).map(r => ({ email: r.email, name: r.name || r.email }));
const ccList = (meta.cc || []).map(r => ({ email: r.email, name: r.name || r.email }));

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

// ── Use JSON sendMail with x- prefixed threading headers ──
// Graph API only allows custom headers starting with x- or X-
// But Outlook specifically honors x-microsoft headers for threading

const toRecipients = finalTo.map(r => ({
  emailAddress: { address: r.email, name: r.name }
}));
const ccRecipients = finalCc.map(r => ({
  emailAddress: { address: r.email, name: r.name }
}));

// Build internetMessageHeaders with x- prefix workaround
// Outlook 365 respects these x-microsoft threading headers
const internetMessageHeaders = [];

if (meta.internetMessageId) {
  internetMessageHeaders.push({
    name: 'X-Message-In-Reply-To',
    value: meta.internetMessageId
  });
  internetMessageHeaders.push({
    name: 'X-Message-References',
    value: meta.internetMessageId
  });
}

if (meta.conversationIndex) {
  internetMessageHeaders.push({
    name: 'X-Thread-Index',
    value: meta.conversationIndex
  });
}

const sendMailPayload = {
  message: {
    subject: subject,
    body: {
      contentType: 'HTML',
      content: htmlBody
    },
    toRecipients: toRecipients,
    ccRecipients: ccRecipients,
    internetMessageHeaders: internetMessageHeaders
  },
  saveToSentItems: true
};

return {
  json: {
    senderEmail: SENDER_EMAIL,
    sendMailPayload: sendMailPayload,
    _debug: {
      originalMessageId: meta.internetMessageId,
      replySubject: subject,
      toCount: finalTo.length,
      ccCount: finalCc.length,
    }
  }
};
