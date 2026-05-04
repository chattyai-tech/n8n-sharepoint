/**
 * Parse a Microsoft Outlook .msg file into the pieces needed to forward it via Microsoft Graph.
 *
 * We use @kenjiuno/msgreader (pure-JS, no native deps) to crack the OLE compound document.
 *
 * Forwarding flow:
 *   1. Caller passes a .msg as a Buffer.
 *   2. parseMsgFile() returns {subject, body (text+html), originalSender, originalRecipients,
 *      sentDateTime, attachments[]}.
 *   3. Caller builds a NEW Graph email whose body wraps the original (with FW header) and
 *      whose attachments are taken straight from .msg attachments[].
 *
 * Edge cases handled:
 *   - HTML body preferred over plain text; falls back gracefully.
 *   - Embedded .msg messages are serialized back to .msg via the burnMsg helper that msgreader
 *     exposes — but that requires extra wiring; for now we surface them as a fallback note in
 *     the body so they aren't silently lost.
 *   - inline images (cid: references) are kept as attachments (they show up via `pidContentId`).
 */

import MsgReader from '@kenjiuno/msgreader';
import type { FieldsData } from '@kenjiuno/msgreader';

export interface ParsedMsgAttachment {
	fileName: string;
	contentBytes: Buffer;
	contentType?: string;
	contentId?: string;
	isInline?: boolean;
}

export interface ParsedMsg {
	subject: string;
	bodyHtml?: string;
	bodyText?: string;
	senderName?: string;
	senderEmail?: string;
	sentDateTime?: string;
	toList: string[];
	ccList: string[];
	attachments: ParsedMsgAttachment[];
	embeddedMsgCount: number;
}

function pickRecipientsByType(recipients: FieldsData[] | undefined, type: string): string[] {
	if (!recipients) return [];
	return recipients
		.filter(r => (r.recipType ?? '').toLowerCase() === type)
		.map(r => {
			const email = (r.smtpAddress as string | undefined) ?? r.email ?? '';
			const name = r.name && r.name !== email ? r.name : '';
			if (email && name) return `${name} <${email}>`;
			return email || name || '';
		})
		.filter(Boolean);
}

/**
 * Parse a .msg buffer.
 *
 * The reader expects an ArrayBuffer; we slice the underlying buffer so we don't
 * accidentally include surrounding bytes when the caller passed a Buffer view.
 */
export function parseMsgFile(buf: Buffer): ParsedMsg {
	const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer;
	const reader = new MsgReader(ab);
	const data = reader.getFileData();
	if (data.error) {
		throw new Error(`Failed to parse .msg file: ${data.error}`);
	}

	const attachments: ParsedMsgAttachment[] = [];
	let embeddedMsgCount = 0;
	for (const att of data.attachments ?? []) {
		// Skip hidden / structural attachments (winmail.dat, signature artifacts)
		if (att.attachmentHidden) continue;

		// Embedded .msg messages — count them but don't try to inline-recreate.
		// They'll be mentioned in the body so the user can re-attach manually if needed.
		if (att.innerMsgContent) {
			embeddedMsgCount++;
			continue;
		}

		try {
			const fetched = reader.getAttachment(att);
			if (!fetched?.content || !fetched.fileName) continue;
			const fileName = fetched.fileName;
			const contentBytes = Buffer.from(fetched.content);
			const contentId = (att.pidContentId as string | undefined) ?? undefined;
			const isInline = !!contentId;
			attachments.push({
				fileName,
				contentBytes,
				contentId,
				isInline,
			});
		} catch {
			// Skip unreadable attachments rather than failing the whole forward.
		}
	}

	return {
		subject: data.subject ?? '',
		bodyHtml: data.bodyHtml,
		bodyText: data.body,
		senderName: data.senderName,
		senderEmail: (data.senderSmtpAddress as string | undefined) ?? data.senderEmail,
		sentDateTime: data.messageDeliveryTime ?? (data.clientSubmitTime as string | undefined),
		toList: pickRecipientsByType(data.recipients, 'to'),
		ccList: pickRecipientsByType(data.recipients, 'cc'),
		attachments,
		embeddedMsgCount,
	};
}

/**
 * Build the body for a forward in Outlook style. Prefers the original HTML body;
 * if only plain text exists, wraps it in <pre> for layout fidelity.
 */
export function buildForwardBody(
	parsed: ParsedMsg,
	intro: string,
	contentType: 'HTML' | 'Text',
): string {
	const senderLine =
		parsed.senderEmail && parsed.senderName
			? `${parsed.senderName} <${parsed.senderEmail}>`
			: parsed.senderEmail || parsed.senderName || '(unknown sender)';
	const sentLine = parsed.sentDateTime ? new Date(parsed.sentDateTime).toString() : '(unknown date)';
	const toLine = parsed.toList.join('; ') || '(none)';
	const ccLine = parsed.ccList.length ? `\nCc: ${parsed.ccList.join('; ')}` : '';
	const subjectLine = parsed.subject || '(no subject)';
	const embeddedNote =
		parsed.embeddedMsgCount > 0
			? `\n\n[Note: ${parsed.embeddedMsgCount} embedded message(s) were present in the original and could not be re-attached automatically.]`
			: '';

	if (contentType === 'HTML') {
		const introHtml = intro
			? `<div>${intro.replace(/\n/g, '<br/>')}</div><br/>`
			: '';
		const headerHtml =
			`<div style="border-top:1px solid #ccc;padding-top:8px;font-family:sans-serif;font-size:13px;color:#333;">` +
			`<div><b>From:</b> ${escapeHtml(senderLine)}</div>` +
			`<div><b>Sent:</b> ${escapeHtml(sentLine)}</div>` +
			`<div><b>To:</b> ${escapeHtml(toLine)}</div>` +
			(ccLine ? `<div><b>Cc:</b> ${escapeHtml(parsed.ccList.join('; '))}</div>` : '') +
			`<div><b>Subject:</b> ${escapeHtml(subjectLine)}</div>` +
			`</div><br/>`;
		// Prefer bodyHtml. If only plain text is available (common for .msg created in
		// desktop Outlook, which stores RTF instead of HTML), render it in Outlook's
		// default sans-serif font with preserved line breaks — NOT monospace.
		// IMPORTANT: bodyHtml from Outlook RTF→HTML conversion is often wrapped in
		// <pre> tags and uses monospace font-family inline. We sanitize it to ensure
		// proper rendering.
		// For plain-text fallback we cannot rely on `white-space: pre-wrap` —
		// Outlook (desktop and OWA) ignores it inside forwarded email bodies and
		// collapses every newline. We escape the text and replace newlines with
		// <br/> tags, which renders consistently across Outlook, Gmail and Apple Mail.
		const originalBody = parsed.bodyHtml
			? sanitizeBodyHtml(parsed.bodyHtml)
			: parsed.bodyText
				? `<div>${plainTextToHtml(parsed.bodyText)}</div>`
				: '';

		// Wrap the entire body in a root font div so any unstyled inner content inherits Calibri.
		const rootStyle = 'font-family:Calibri,Arial,sans-serif;font-size:11pt;color:#000;';
		const finalBody =
			`<div style="${rootStyle}">` +
			introHtml +
			headerHtml +
			originalBody +
			(embeddedNote ? `<p><i>${escapeHtml(embeddedNote.trim())}</i></p>` : '') +
			`</div>`;
		return finalBody;
	}

	// Plain-text fallback
	const introTxt = intro ? intro + '\n\n' : '';
	const header =
		`---------- Forwarded message ----------\n` +
		`From: ${senderLine}\n` +
		`Sent: ${sentLine}\n` +
		`To: ${toLine}` +
		ccLine +
		`\nSubject: ${subjectLine}\n\n`;
	const originalBody = parsed.bodyText ?? (parsed.bodyHtml ? stripHtml(parsed.bodyHtml) : '');
	return introTxt + header + originalBody + embeddedNote;
}

function escapeHtml(s: string): string {
	return s.replace(/[&<>"']/g, c =>
		({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c] as string),
	);
}

/**
 * Convert a plain-text email body (from .msg `body` field) into safe HTML suitable
 * for embedding in a forwarded email.
 *
 * Handles:
 *   1. HTML-escapes all raw characters.
 *   2. Converts Outlook-style `label <https://url>` pairs into a single
 *      `<a href="url">label</a>` link (the display label followed by the full URL
 *      in angle brackets is how Outlook renders links in plain-text bodies).
 *   3. Auto-linkifies any remaining bare `http(s)://...` URLs.
 *   4. Replaces newlines with `<br/>` — Outlook ignores `white-space:pre-wrap`
 *      inside forwarded bodies, so explicit <br/> is the only reliable option.
 */
function plainTextToHtml(text: string): string {
	// Step 1: escape HTML special chars first so user content cannot break out.
	const escaped = escapeHtml(text);

	// Step 2: collapse Outlook's "label &lt;https://url&gt;" pattern into a
	// single clickable anchor. The URL sits inside the escaped &lt;...&gt; after
	// escapeHtml(). A label is the preceding non-whitespace, non-angle run.
	// Match a trailing label (word chars, dots, hyphens, @ etc.) + a space + the escaped URL.
	const labeledLink = /([^\s<>]+)\s+&lt;(https?:\/\/[^\s<>]+?)&gt;/g;
	let html = escaped.replace(labeledLink, (_m, label: string, url: string) => {
		return `<a href="${url}" target="_blank" rel="noopener">${label}</a>`;
	});

	// Step 3: any remaining escaped URLs inside &lt;...&gt; become bare links.
	html = html.replace(/&lt;(https?:\/\/[^\s<>]+?)&gt;/g, (_m, url: string) => {
		return `<a href="${url}" target="_blank" rel="noopener">${url}</a>`;
	});

	// Step 4: bare URLs not in angle brackets.
	html = html.replace(/(^|[\s(])(https?:\/\/[^\s<>()]+)/g, (_m, lead: string, url: string) => {
		return `${lead}<a href="${url}" target="_blank" rel="noopener">${url}</a>`;
	});

	// Step 5: newlines → <br/> for reliable rendering across email clients.
	return html.replace(/\r\n|\r|\n/g, '<br/>');
}

/**
 * Sanitize bodyHtml extracted from a .msg so it embeds nicely as a forwarded body.
 *
 * Why this is needed:
 *   - Outlook desktop stores bodies as compressed RTF and synthesizes a `bodyHtml` field
 *     that wraps everything in `<pre>` and uses `font-family: monospace` inline. Embedding
 *     that as-is into a forward results in the entire forwarded message rendering as code.
 *   - The synthesized HTML is also a full document (`<html><head>...<body>...</body></html>`)
 *     which is invalid when nested inside another email body.
 *
 * Transformations applied:
 *   1. Drop outer `<html>...<head>...</head>...<body ...>` wrappers — keep only inner content.
 *   2. Replace `<pre ...>` / `</pre>` with `<div>` / `</div>` so paragraphs flow normally.
 *   3. Strip inline `font-family: ...monospace...` declarations from any tag.
 *   4. Remove `<style>` and `<script>` blocks (Outlook ignores them but they pollute previews).
 */
function sanitizeBodyHtml(html: string): string {
	let s = html;

	// Strip <style>...</style> and <script>...</script> blocks (rarely useful inline).
	s = s.replace(/<style[\s\S]*?<\/style>/gi, '');
	s = s.replace(/<script[\s\S]*?<\/script>/gi, '');

	// Strip <head>...</head> entirely.
	s = s.replace(/<head[\s\S]*?<\/head>/gi, '');

	// Unwrap <html> and <body> — keep their inner content only.
	s = s.replace(/<\/?html[^>]*>/gi, '');
	s = s.replace(/<body[^>]*>/gi, '');
	s = s.replace(/<\/body>/gi, '');

	// <!DOCTYPE ...> declarations.
	s = s.replace(/<!doctype[^>]*>/gi, '');

	// Replace <pre ...>...</pre> with <div ...> ... </div>. We add inline
	// white-space:pre-wrap so newlines and runs of spaces inside the original
	// <pre> are preserved — critical for Outlook RTF→HTML output, which often
	// dumps the user-typed body and quoted thread as one big <pre> block.
	s = s.replace(/<pre\b[^>]*>/gi, '<div style="white-space:pre-wrap;">');
	s = s.replace(/<\/pre>/gi, '</div>');

	// Remove inline font-family declarations that force monospace fonts (Courier, Consolas,
	// Lucida Console, etc.) — leave other inline styles alone.
	s = s.replace(/font-family\s*:\s*[^;"']*?(courier|consolas|monospace|lucida console|fixed)[^;"']*;?/gi, '');

	// XML-style processing instructions and conditional comments that Outlook emits.
	s = s.replace(/<\?xml[^>]*\?>/gi, '');
	s = s.replace(/<!--\s*\[if[\s\S]*?<!\[endif\]\s*-->/gi, '');

	return s.trim();
}

function stripHtml(html: string): string {
	return html
		.replace(/<style[\s\S]*?<\/style>/gi, '')
		.replace(/<script[\s\S]*?<\/script>/gi, '')
		.replace(/<br\s*\/?>/gi, '\n')
		.replace(/<\/(p|div|li)>/gi, '\n')
		.replace(/<[^>]+>/g, '')
		.replace(/&nbsp;/g, ' ')
		.replace(/&amp;/g, '&')
		.replace(/&lt;/g, '<')
		.replace(/&gt;/g, '>')
		.replace(/&quot;/g, '"')
		.replace(/&#39;/g, "'")
		.replace(/\n{3,}/g, '\n\n')
		.trim();
}
