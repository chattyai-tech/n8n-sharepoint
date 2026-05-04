// ================================================================
// Pure JS MSG Parser — zero external dependencies
// Parses Microsoft Compound File Binary (CFB) format directly
// ================================================================

const extractionNotes = [];

// --- SharePoint metadata from trigger ---
const spMeta = {
  fileName: $('SharePoint Item Created').first().json.name || $input.item.json.name || null,
  fileSize: $('SharePoint Item Created').first().json.size || $input.item.json.size || null,
  itemId: $('SharePoint Item Created').first().json.itemId || $input.item.json.itemId || null,
  driveId: $('SharePoint Item Created').first().json.driveId || $input.item.json.driveId || null,
  siteId: $('SharePoint Item Created').first().json.siteId || $input.item.json.siteId || null,
  fullPath: $('SharePoint Item Created').first().json.fullPath || $input.item.json.fullPath || null,
  webUrl: $('SharePoint Item Created').first().json.webUrl || $input.item.json.webUrl || null,
  createdDateTime: $('SharePoint Item Created').first().json.createdDateTime || null,
  lastModifiedDateTime: $('SharePoint Item Created').first().json.lastModifiedDateTime || null,
};

try {
  const binKey = Object.keys($input.item.binary || {})[0];
  if (!binKey) throw new Error('No binary data on input item');
  const buf = await this.helpers.getBinaryDataBuffer(binKey);

  // ================================================================
  // CFB (Compound File Binary) Parser
  // ================================================================
  function readUint16(b, o) { return b[o] | (b[o+1] << 8); }
  function readUint32(b, o) { return (b[o] | (b[o+1] << 8) | (b[o+2] << 16) | (b[o+3] << 24)) >>> 0; }
  function readInt32(b, o) { return b[o] | (b[o+1] << 8) | (b[o+2] << 16) | (b[o+3] << 24); }

  // Validate CFB signature
  const sig = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];
  for (let i = 0; i < 8; i++) {
    if (buf[i] !== sig[i]) throw new Error('Not a valid MSG/CFB file (bad signature)');
  }

  const sectorSize = 1 << readUint16(buf, 30);
  const miniSectorSize = 1 << readUint16(buf, 32);
  const miniStreamCutoff = readUint32(buf, 56);
  const fatSectors = readInt32(buf, 44);
  const firstDirSector = readInt32(buf, 48);
  const firstMiniFatSector = readInt32(buf, 60);
  const numMiniFatSectors = readInt32(buf, 64);
  const firstDifatSector = readInt32(buf, 68);
  const numDifatSectors = readInt32(buf, 72);

  function sectorOffset(s) { return (s + 1) * sectorSize; }
  function readSector(s) {
    const o = sectorOffset(s);
    return buf.slice(o, Math.min(o + sectorSize, buf.length));
  }

  // Build FAT (File Allocation Table)
  const difat = [];
  for (let i = 0; i < 109 && i < fatSectors; i++) {
    difat.push(readInt32(buf, 76 + i * 4));
  }
  if (numDifatSectors > 0 && firstDifatSector >= 0) {
    let ds = firstDifatSector;
    for (let d = 0; d < numDifatSectors && ds >= 0 && ds !== -2; d++) {
      const dBuf = readSector(ds);
      const entries = (sectorSize / 4) - 1;
      for (let i = 0; i < entries && difat.length < fatSectors; i++) {
        difat.push(readInt32(dBuf, i * 4));
      }
      ds = readInt32(dBuf, entries * 4);
    }
  }

  const fat = [];
  for (const fs of difat) {
    if (fs < 0) continue;
    const fBuf = readSector(fs);
    for (let i = 0; i < sectorSize; i += 4) {
      fat.push(readInt32(fBuf, i));
    }
  }

  function getChain(start) {
    const chain = [];
    let s = start;
    const seen = new Set();
    while (s >= 0 && !seen.has(s)) {
      seen.add(s);
      chain.push(s);
      s = fat[s] !== undefined ? fat[s] : -2;
    }
    return chain;
  }

  function readStream(start, size) {
    const chain = getChain(start);
    const result = Buffer.alloc(size);
    let pos = 0;
    for (const sec of chain) {
      const data = readSector(sec);
      const toCopy = Math.min(sectorSize, size - pos);
      if (toCopy > 0) data.copy(result, pos, 0, Math.min(toCopy, data.length));
      pos += toCopy;
      if (pos >= size) break;
    }
    return result;
  }

  // Read directory entries
  const dirChain = getChain(firstDirSector);
  const dirEntries = [];
  for (const sec of dirChain) {
    const sBuf = readSector(sec);
    for (let i = 0; i < sectorSize; i += 128) {
      const nameLen = readUint16(sBuf, i + 64);
      if (nameLen === 0) continue;
      let name = '';
      for (let c = 0; c < nameLen - 2; c += 2) {
        name += String.fromCharCode(readUint16(sBuf, i + c));
      }
      const type = sBuf[i + 66];
      const startSec = readInt32(sBuf, i + 116);
      const sizeLow = readUint32(sBuf, i + 120);
      const childId = readInt32(sBuf, i + 68);
      const leftId = readInt32(sBuf, i + 68 + 4);
      const rightId = readInt32(sBuf, i + 68 + 8);
      dirEntries.push({ name, type, startSec, size: sizeLow, childId, leftId, rightId, index: dirEntries.length });
    }
  }

  // Build mini-FAT and mini-stream
  const miniFat = [];
  if (firstMiniFatSector >= 0 && numMiniFatSectors > 0) {
    const mfChain = getChain(firstMiniFatSector);
    for (const sec of mfChain) {
      const mBuf = readSector(sec);
      for (let i = 0; i < sectorSize; i += 4) {
        miniFat.push(readInt32(mBuf, i));
      }
    }
  }

  const rootEntry = dirEntries[0];
  let miniStreamBuf = null;
  if (rootEntry && rootEntry.startSec >= 0 && rootEntry.size > 0) {
    miniStreamBuf = readStream(rootEntry.startSec, rootEntry.size);
  }

  function readMiniStream(start, size) {
    if (!miniStreamBuf) return Buffer.alloc(0);
    const result = Buffer.alloc(size);
    let s = start;
    let pos = 0;
    const seen = new Set();
    while (s >= 0 && pos < size && !seen.has(s)) {
      seen.add(s);
      const o = s * miniSectorSize;
      const toCopy = Math.min(miniSectorSize, size - pos);
      if (o + toCopy <= miniStreamBuf.length) {
        miniStreamBuf.copy(result, pos, o, o + toCopy);
      }
      pos += toCopy;
      s = miniFat[s] !== undefined ? miniFat[s] : -2;
    }
    return result;
  }

  function readEntryData(entry) {
    if (entry.size === 0 || entry.startSec < 0) return Buffer.alloc(0);
    if (entry.size < miniStreamCutoff) return readMiniStream(entry.startSec, entry.size);
    return readStream(entry.startSec, entry.size);
  }

  // ================================================================
  // MAPI Property Tag Dictionary
  // ================================================================
  const PROP_TAGS = {
    '001A': 'messageClass', '0037': 'subject',
    '0042': 'sentRepresentingName', '0065': 'sentRepresentingEmail',
    '0070': 'conversationTopic', '0071': 'conversationIndex',
    '0C1A': 'senderName', '0C1F': 'senderEmail',
    '0E02': 'displayBcc', '0E03': 'displayCc', '0E04': 'displayTo',
    '0E06': 'deliveryTime', '0E07': 'messageFlags', '0E08': 'messageSize',
    '0E1D': 'normalizedSubject',
    '1000': 'bodyText', '1009': 'bodyRtf', '1013': 'bodyHtml',
    '1035': 'internetMessageId', '1042': 'inReplyToId',
    '3001': 'displayName', '3002': 'addressType', '3003': 'emailAddress',
    '3007': 'creationTime', '3008': 'lastModificationTime',
    '0017': 'importance', '0026': 'priority', '0036': 'sensitivity',
    '0039': 'sentOn', '0040': 'receivedTime',
    '0076': 'receivedByEmail', '0077': 'receivedRepresentingName',
    '007D': 'transportHeaders',
    '0C1E': 'senderAddrType',
    '5D01': 'senderSmtpAddress', '5D02': 'sentRepresentingSmtpAddress',
  };

  // Build tree: collect children of a directory entry (red-black tree traversal)
  function collectChildren(parentIdx) {
    const parent = dirEntries[parentIdx];
    if (!parent || parent.childId < 0) return [];
    const result = [];
    const stack = [parent.childId];
    const visited = new Set();
    while (stack.length > 0) {
      const idx = stack.pop();
      if (idx < 0 || idx >= dirEntries.length || visited.has(idx)) continue;
      visited.add(idx);
      result.push(dirEntries[idx]);
      if (dirEntries[idx].leftId >= 0) stack.push(dirEntries[idx].leftId);
      if (dirEntries[idx].rightId >= 0) stack.push(dirEntries[idx].rightId);
    }
    return result;
  }

  function decodeString(dataBuf, encoding) {
    if (encoding === 'unicode') {
      let s = '';
      for (let i = 0; i < dataBuf.length - 1; i += 2) {
        const c = dataBuf[i] | (dataBuf[i+1] << 8);
        if (c === 0) break;
        s += String.fromCharCode(c);
      }
      return s;
    }
    let s = dataBuf.toString('utf8');
    const nul = s.indexOf('\0');
    if (nul >= 0) s = s.substring(0, nul);
    return s;
  }

  function parseFileTime(dataBuf, offset) {
    if (dataBuf.length < offset + 8) return null;
    const lo = readUint32(dataBuf, offset);
    const hi = readUint32(dataBuf, offset + 4);
    if (lo === 0 && hi === 0) return null;
    const ft = (BigInt(hi) << 32n) | BigInt(lo);
    const epochDiff = 116444736000000000n;
    const ms = Number((ft - epochDiff) / 10000n);
    try { return new Date(ms).toISOString(); } catch { return null; }
  }

  // Parse properties from a directory entry
  function parseProperties(parentIdx) {
    const props = {};
    const rawMapi = [];
    const children = collectChildren(parentIdx);

    const propsEntry = children.find(c => c.name === '__properties_version1.0');
    if (propsEntry && propsEntry.size > 0) {
      const pBuf = readEntryData(propsEntry);
      const headerSize = parentIdx === 0 ? 32 : 24;
      for (let offset = headerSize; offset + 16 <= pBuf.length; offset += 16) {
        const propTag = readUint16(pBuf, offset);
        const propType = readUint16(pBuf, offset + 2);
        const tagHex = propTag.toString(16).toUpperCase().padStart(4, '0');
        const typeHex = propType.toString(16).toUpperCase().padStart(4, '0');

        let value = null;
        if (propType === 0x0003) { // PT_LONG
          value = readInt32(pBuf, offset + 8);
        } else if (propType === 0x000B) { // PT_BOOLEAN
          value = readInt32(pBuf, offset + 8) !== 0;
        } else if (propType === 0x0040) { // PT_SYSTIME
          value = parseFileTime(pBuf, offset + 8);
        } else if (propType === 0x001F || propType === 0x001E) {
          // PT_UNICODE_STRING or PT_STRING8 — stored in substg stream
          const streamName = '__substg1.0_' + tagHex + typeHex;
          const streamEntry = children.find(c => c.name.toUpperCase() === streamName.toUpperCase());
          if (streamEntry) {
            const sBuf = readEntryData(streamEntry);
            value = decodeString(sBuf, propType === 0x001F ? 'unicode' : 'ascii');
          }
        } else if (propType === 0x0102) { // PT_BINARY
          const streamName = '__substg1.0_' + tagHex + typeHex;
          const streamEntry = children.find(c => c.name.toUpperCase() === streamName.toUpperCase());
          if (streamEntry) {
            const sBuf = readEntryData(streamEntry);
            value = sBuf.toString('base64').substring(0, 200) + (sBuf.length > 150 ? '...[truncated]' : '');
          }
        }

        const name = PROP_TAGS[tagHex] || null;
        if (name) props[name] = value;
        rawMapi.push({ propertyTag: '0x' + tagHex, propertyType: '0x' + typeHex, name: name || ('unknown_0x' + tagHex), value });
      }
    }

    // Fallback: scan substg streams directly for known properties
    for (const [tag, name] of Object.entries(PROP_TAGS)) {
      if (props[name] !== undefined && props[name] !== null) continue;
      for (const typeCode of ['001F', '001E']) {
        const streamName = '__substg1.0_' + tag + typeCode;
        const streamEntry = children.find(c => c.name.toUpperCase() === streamName.toUpperCase());
        if (streamEntry && streamEntry.size > 0) {
          const sBuf = readEntryData(streamEntry);
          props[name] = decodeString(sBuf, typeCode === '001F' ? 'unicode' : 'ascii');
          break;
        }
      }
    }

    return { props, rawMapi };
  }

  // Parse recipients
  function parseRecipients() {
    const recipients = [];
    for (let i = 0; i < dirEntries.length; i++) {
      if (!dirEntries[i].name.startsWith('__recip_version1.0_#')) continue;
      const { props } = parseProperties(i);
      let recipientType = null;
      // Try tag 0x0C15 (PR_RECIPIENT_TYPE)
      const children = collectChildren(i);
      const propsEntry = children.find(c => c.name === '__properties_version1.0');
      if (propsEntry) {
        const pBuf = readEntryData(propsEntry);
        for (let offset = 24; offset + 16 <= pBuf.length; offset += 16) {
          const tag = readUint16(pBuf, offset);
          if (tag === 0x0C15) {
            recipientType = readInt32(pBuf, offset + 8);
            break;
          }
        }
      }
      recipients.push({
        name: props.displayName || null,
        email: props.emailAddress || props.senderSmtpAddress || null,
        addressType: props.addressType || null,
        recipientType,
      });
    }
    return recipients;
  }

  // Parse attachments
  function parseAttachments() {
    const attachments = [];
    for (let i = 0; i < dirEntries.length; i++) {
      if (!dirEntries[i].name.startsWith('__attach_version1.0_#')) continue;
      const children = collectChildren(i);
      const att = { fileName: null, mimeType: null, contentLength: null, isInline: false, contentId: null, extension: null };

      for (const child of children) {
        const upper = child.name.toUpperCase();
        // PR_ATTACH_LONG_FILENAME (3707)
        if (upper.includes('3707')) {
          const d = readEntryData(child);
          att.fileName = decodeString(d, upper.endsWith('001F') ? 'unicode' : 'ascii');
        }
        // PR_ATTACH_FILENAME (3704) — fallback
        if (upper.includes('3704') && !att.fileName) {
          const d = readEntryData(child);
          att.fileName = decodeString(d, upper.endsWith('001F') ? 'unicode' : 'ascii');
        }
        // PR_ATTACH_MIME_TAG (370E)
        if (upper.includes('370E')) {
          const d = readEntryData(child);
          att.mimeType = decodeString(d, upper.endsWith('001F') ? 'unicode' : 'ascii');
        }
        // PR_ATTACH_CONTENT_ID (3712)
        if (upper.includes('3712')) {
          const d = readEntryData(child);
          const cid = decodeString(d, upper.endsWith('001F') ? 'unicode' : 'ascii');
          if (cid) { att.contentId = cid; att.isInline = true; }
        }
        // PR_ATTACH_DATA_BIN (3701) — just get size
        if (upper.includes('37010102')) {
          att.contentLength = child.size;
        }
      }
      if (att.fileName && att.fileName.includes('.')) {
        att.extension = att.fileName.split('.').pop();
      }
      attachments.push(att);
    }
    return attachments;
  }

  // ================================================================
  // Extract everything
  // ================================================================
  const { props, rawMapi } = parseProperties(0);
  const recipients = parseRecipients();
  const attachments = parseAttachments();

  // Categorize: 1=To, 2=CC, 3=BCC
  const toList = recipients.filter(r => !r.recipientType || r.recipientType === 1);
  const ccList = recipients.filter(r => r.recipientType === 2);
  const bccList = recipients.filter(r => r.recipientType === 3);

  if (!props.subject) extractionNotes.push('subject not found');
  if (!props.senderEmail && !props.senderSmtpAddress) extractionNotes.push('sender email not found');
  if (!props.bodyText) extractionNotes.push('bodyText not available');
  if (!props.bodyHtml) extractionNotes.push('bodyHtml not available');
  if (!props.transportHeaders) extractionNotes.push('transportHeaders not available');
  if (!props.internetMessageId) extractionNotes.push('internetMessageId not available');
  if (!props.conversationIndex) extractionNotes.push('conversationIndex not available');

  const emailMetadataJson = {
    file: {
      fileName: spMeta.fileName, fileSize: spMeta.fileSize,
      sharePointItemId: spMeta.itemId, driveId: spMeta.driveId, siteId: spMeta.siteId,
      fullPath: spMeta.fullPath, webUrl: spMeta.webUrl,
      createdDateTime: spMeta.createdDateTime, lastModifiedDateTime: spMeta.lastModifiedDateTime,
    },
    transportHeaders: props.transportHeaders || null,
    messageClass: props.messageClass || null,
    internetMessageId: props.internetMessageId || null,
    conversationId: props.conversationTopic || null,
    conversationIndex: props.conversationIndex || null,
    subject: props.subject || null,
    sender: {
      name: props.senderName || null,
      email: props.senderEmail || props.senderSmtpAddress || null,
      entryId: null,
    },
    from: {
      name: props.senderName || props.sentRepresentingName || null,
      email: props.senderEmail || props.senderSmtpAddress || props.sentRepresentingEmail || null,
    },
    replyTo: null,
    to: toList.map(r => ({ name: r.name, email: r.email })),
    cc: ccList.map(r => ({ name: r.name, email: r.email })),
    bcc: bccList.map(r => ({ name: r.name, email: r.email })),
    sentOn: props.sentOn || null,
    receivedTime: props.receivedTime || props.deliveryTime || null,
    creationTime: props.creationTime || null,
    lastModificationTime: props.lastModificationTime || null,
    importance: props.importance !== undefined ? props.importance : null,
    priority: props.priority !== undefined ? props.priority : null,
    sensitivity: props.sensitivity !== undefined ? props.sensitivity : null,
    categories: null,
    clientSubmitTime: props.sentOn || null,
    deliveryTime: props.deliveryTime || null,
    bodyText: props.bodyText || null,
    bodyHtml: props.bodyHtml || null,
    attachments: attachments,
    mapiProperties: rawMapi,
    parseStatus: 'success',
    extractionNotes: extractionNotes.length > 0 ? extractionNotes : null,
  };

  return {
    json: {
      emailMetadataJson,
      emailMetadataJsonString: JSON.stringify(emailMetadataJson, null, 2),
    },
  };

} catch (err) {
  const failedResult = {
    file: {
      fileName: spMeta.fileName, fileSize: spMeta.fileSize,
      sharePointItemId: spMeta.itemId, driveId: spMeta.driveId, siteId: spMeta.siteId,
      fullPath: spMeta.fullPath, webUrl: spMeta.webUrl,
    },
    parseStatus: 'failed',
    errorMessage: err.message || String(err),
    stack: err.stack || null,
    extractionNotes: ['MSG parsing failed. Check if the file is a valid Outlook MSG file.'],
  };
  return {
    json: {
      emailMetadataJson: failedResult,
      emailMetadataJsonString: JSON.stringify(failedResult, null, 2),
    },
  };
}
