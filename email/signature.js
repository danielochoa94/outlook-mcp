/**
 * The mailbox owner's signature
 *
 * Graph does not expose Outlook signatures, and Outlook only adds one to messages composed in the app, so the markup
 * lives in a local file.
 */
const fs = require('fs');
const config = require('../config');

function readSignature() {
  let html;

  try {
    html = fs.readFileSync(config.SIGNATURE_PATH, 'utf8');
  } catch (error) {
    if (error.code === 'ENOENT') return '';
    throw error;
  }

  const body = /<body\b[^>]*>([\s\S]*?)<\/body\s*>/i.exec(html);
  return (body ? body[1] : html).trim();
}

/**
 * Decides which signature a message gets
 * @param {boolean|undefined} requested - The caller's choice, if any
 * @param {boolean} byDefault - Whether this kind of message is signed when the caller does not say
 * @returns {{ html: string, note?: string } | { error: string }}
 */
function resolveSignature(requested, byDefault) {
  if (!(requested === undefined ? byDefault : requested)) {
    return { html: '' };
  }

  const html = readSignature();
  if (html) {
    return { html };
  }

  const missing = `No signature is saved at ${config.SIGNATURE_PATH}`;
  return requested ? { error: `${missing}, so nothing was sent.` } : { html: '', note: `${missing}, so none was added.` };
}

module.exports = { resolveSignature };
