/**
 * Turns the text a caller writes into the HTML Outlook would have produced for it
 */

// Outlook's own compose font; without it the new text renders in the client's default serif.
const COMPOSE_FONT = 'font-family:Calibri,sans-serif; font-size:11pt';
const LIST_STYLE = 'style="margin-top:0in; margin-bottom:0in"';
const BLANK_LINE = '<div>&nbsp;</div>';

// Closing tags and <br> only: an opening tag alone is too easily confused with "Name <address@example.com>".
const HTML_MARKUP = /<html\b|<br\s*\/?>|<\/(?:p|div|span|a|b|i|u|strong|em|ul|ol|li|table|h[1-6]|blockquote|pre)\s*>/i;
const LIST_ITEM = /^(\s*)(?:([-*•])|(\d{1,3})[.)])\s+(\S.*)$/;

function escapeHtml(value) {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function looksLikeHtml(body) {
  return HTML_MARKUP.test(body || '');
}

function parseItem(line) {
  const match = LIST_ITEM.exec(line || '');

  if (!match) {
    return null;
  }

  const [, indent, bullet, number, text] = match;
  return { indent: indent.length, tag: bullet ? 'ul' : 'ol', number: Number(number), html: escapeHtml(text.trimEnd()) };
}

/**
 * Reads the run of list items starting at a line, along with their wrapped lines
 * @param {Array<string>} lines - Body lines
 * @param {number} start - Index of the first candidate line
 * @returns {{ items: Array<object>, next: number }} - Items found and the index of the first line after them
 */
function collectItems(lines, start) {
  const items = [];
  let next = start;

  while (next < lines.length) {
    const item = parseItem(lines[next]);
    const last = items[items.length - 1];

    if (item) {
      items.push(item);
      next++;
    } else if (!last) {
      break;
    } else if (lines[next].trim()) {
      if (lines[next].search(/\S/) <= last.indent) break;
      last.html += `<br>${escapeHtml(lines[next].trim())}`;
      next++;
    } else {
      // A blank line only separates items when the same list carries on after it.
      let ahead = next;
      while (ahead < lines.length && !lines[ahead].trim()) ahead++;

      const following = parseItem(lines[ahead]);
      const sibling = following && items.filter(i => i.indent <= following.indent).pop();
      if (!sibling || sibling.tag !== following.tag || following.number === 1) break;
      next = ahead;
    }
  }

  return { items, next };
}

function renderItems(items) {
  let html = '';
  let openTag = null;

  for (let i = 0; i < items.length;) {
    const { tag, number, html: text, indent } = items[i];
    let childrenEnd = i + 1;
    while (childrenEnd < items.length && items[childrenEnd].indent > indent) childrenEnd++;

    if (tag !== openTag) {
      const start = tag === 'ol' && number !== 1 ? `start="${number}" ` : '';
      html += `${openTag ? `</${openTag}>` : ''}<${tag} ${start}${LIST_STYLE}>`;
      openTag = tag;
    }

    html += `<li>${text}${renderItems(items.slice(i + 1, childrenEnd))}</li>`;
    i = childrenEnd;
  }

  return openTag ? `${html}</${openTag}>` : '';
}

function renderText(text) {
  const lines = text.replace(/\r\n?/g, '\n').trimEnd().split('\n');
  const blocks = [];
  let paragraph = [];

  const closeParagraph = () => {
    if (paragraph.length > 0) blocks.push({ lines: paragraph });
    paragraph = [];
  };

  for (let i = 0; i < lines.length;) {
    const { items, next } = collectItems(lines, i);

    // A lone marker is more likely a dashed sign-off than a list.
    if (items.length > 1) {
      closeParagraph();
      blocks.push({ list: renderItems(items) });
      i = next;
    } else {
      paragraph.push(escapeHtml(lines[i]));
      i++;
    }
  }
  closeParagraph();

  if (!blocks.some(block => block.list)) {
    return blocks.map(block => block.lines.join('<br>')).join('');
  }

  // A <br> next to a block element collapses, so blank lines need content to stay visible around lists.
  return blocks
    .map(block => block.list || `<div>${block.lines.map(line => line.trim() ? line : '&nbsp;').join('<br>')}</div>`)
    .join('');
}

/**
 * Renders a caller's body as an HTML fragment
 * @param {string} body - Plain text or HTML
 * @param {boolean|undefined} isHtml - Explicit content type; detected from the markup when omitted
 * @returns {string} - HTML fragment
 */
function renderBody(body, isHtml) {
  const text = body || '';
  const treatAsHtml = typeof isHtml === 'boolean' ? isHtml : looksLikeHtml(text);

  return treatAsHtml ? text : renderText(text);
}

/**
 * Renders a complete message body for a new email
 * @param {string} body - Plain text or HTML
 * @param {boolean|undefined} isHtml - Explicit content type; detected from the markup when omitted
 * @param {string} signature - Signature HTML, or '' for none
 * @returns {string} - HTML document
 */
function renderDocument(body, isHtml, signature = '') {
  const content = renderBody(body, isHtml);
  const signed = signature ? BLANK_LINE + signature : '';

  if (/<html\b/i.test(content)) {
    const bodyEnd = content.search(/<\/body\s*>/i);
    return bodyEnd === -1 ? content + signed : content.slice(0, bodyEnd) + signed + content.slice(bodyEnd);
  }

  return `<html><body><div style="${COMPOSE_FONT}">${content}${signed}</div></body></html>`;
}

module.exports = { COMPOSE_FONT, BLANK_LINE, escapeHtml, looksLikeHtml, renderBody, renderDocument };
