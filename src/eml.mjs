import { randomBytes } from 'node:crypto';

// Builds an RFC 5322 / MIME message from what the read tools return. Outlook keeps
// no original MIME copy that this tool can read, so headers are rebuilt from the
// message's properties and bodies and attachments are re-encoded.

const CRLF = '\r\n';

function base64Lines(bytes) {
  const text = Buffer.from(bytes).toString('base64');
  const lines = [];
  for (let i = 0; i < text.length; i += 76) lines.push(text.slice(i, i + 76));
  return lines.join(CRLF);
}

// RFC 2047 encoded words of at most 75 characters, never splitting a character.
export function encodeWord(value) {
  const text = String(value ?? '').replace(/[\r\n]+/g, ' ');
  // Long ASCII values are encoded too, so every header line stays under the RFC 5322 limit.
  if (/^[\x20-\x7e]*$/.test(text) && text.length <= 76) return text;
  const words = [];
  let current = '';
  for (const character of text) {
    if (Buffer.byteLength(current + character) > 45) { words.push(current); current = ''; }
    current += character;
  }
  if (current) words.push(current);
  return words.map(word => `=?UTF-8?B?${Buffer.from(word).toString('base64')}?=`).join(`${CRLF} `);
}

function quotedName(name) {
  const text = String(name).replace(/[\r\n]+/g, ' ');
  if (!/^[\x20-\x7e]*$/.test(text) || text.length > 76) return encodeWord(text);
  return /^[A-Za-z0-9!#$%&'*+\-/=?^_`{|}~ ]*$/.test(text) ? text : `"${text.replace(/["\\]/g, '\\$&')}"`;
}

export function formatAddress({ name, address } = {}) {
  const email = typeof address === 'string' && /^[^\s<>@]+@[^\s<>@]+$/.test(address) ? address : null;
  if (name && email) return `${quotedName(name)} <${email}>`;
  if (email) return email;
  if (name) return `${quotedName(name)}:;`;
  return null;
}

function addressHeader(label, people) {
  const values = people.map(formatAddress).filter(Boolean);
  return values.length ? `${label}: ${values.join(`,${CRLF} `)}` : null;
}

function rfcDate(iso) {
  const date = new Date(iso);
  if (Number.isNaN(date.getTime())) return null;
  return date.toUTCString().replace('GMT', '+0000');
}

// ASCII names stay plain. Other names use RFC 2231 in Content-Disposition and an
// encoded word in the Content-Type name, which older Outlook versions read instead.
function filenameParameters(filename) {
  const name = String(filename || 'attachment').replace(/[\r\n"\\]/g, '_');
  if (/^[\x20-\x7e]*$/.test(name)) return { disposition: `filename="${name}"`, type: `name="${name}"` };
  const encoded = encodeURIComponent(name).replace(/['()*]/g, c => '%' + c.charCodeAt(0).toString(16).toUpperCase());
  return { disposition: `filename*=UTF-8''${encoded}`, type: `name="=?UTF-8?B?${Buffer.from(name).toString('base64')}?="` };
}

function part(headers, body) {
  return [...headers, '', body].join(CRLF);
}

function multipart(type, parts) {
  const boundary = `----=_outlook_${randomBytes(12).toString('hex')}`;
  const body = parts.map(item => `--${boundary}${CRLF}${item}`).join(CRLF) + `${CRLF}--${boundary}--`;
  return { headers: [`Content-Type: multipart/${type}; boundary="${boundary}"`], body };
}

function textPart(subtype, text) {
  return { headers: [`Content-Type: text/${subtype}; charset=utf-8`, 'Content-Transfer-Encoding: base64'],
    body: base64Lines(Buffer.from(text, 'utf8')) };
}

/**
 * @param {{ subject?: string|null, sender?: {name?: string|null, address?: string|null}|null,
 *   to?: Array<{name?: string|null, address?: string|null}>, cc?: Array<{name?: string|null, address?: string|null}>,
 *   date?: string|null, message_id?: string|null, text?: string|null, html?: string|null,
 *   attachments?: Array<{filename: string, mime?: string|null, bytes: Buffer}> }} message
 */
export function buildEml(message) {
  const bodies = [];
  if (typeof message.text === 'string') bodies.push(textPart('plain', message.text));
  if (typeof message.html === 'string') bodies.push(textPart('html', message.html));
  if (!bodies.length) bodies.push(textPart('plain', ''));
  let content = bodies.length === 1 ? bodies[0] : multipart('alternative', bodies.map(item => part(item.headers, item.body)));
  if (message.attachments?.length) {
    const files = message.attachments.map(file => {
      const names = filenameParameters(file.filename);
      const type = /^[\w.+-]+\/[\w.+-]+$/.test(file.mime ?? '') ? file.mime : 'application/octet-stream';
      return part([`Content-Type: ${type}; ${names.type}`, 'Content-Transfer-Encoding: base64',
        `Content-Disposition: attachment; ${names.disposition}`], base64Lines(file.bytes));
    });
    content = multipart('mixed', [part(content.headers, content.body), ...files]);
  }
  const messageId = typeof message.message_id === 'string' && /^<?[^\s<>]+@[^\s<>]+>?$/.test(message.message_id)
    ? `<${message.message_id.replace(/^<|>$/g, '')}>` : null;
  const headers = [
    message.sender ? addressHeader('From', [message.sender]) : null,
    addressHeader('To', message.to ?? []),
    addressHeader('Cc', message.cc ?? []),
    `Subject: ${encodeWord(message.subject ?? '')}`,
    message.date && rfcDate(message.date) ? `Date: ${rfcDate(message.date)}` : null,
    messageId ? `Message-ID: ${messageId}` : null,
    'MIME-Version: 1.0',
    ...content.headers
  ].filter(Boolean);
  return Buffer.from(part(headers, content.body) + CRLF, 'utf8');
}
