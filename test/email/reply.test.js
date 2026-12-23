const {
  handleReplyEmail,
  handleForwardEmail,
  composeBody,
  formatSentDate,
  quotedFromText,
  buildDivider,
  replaceDivider,
  mergeRecipients
} = require('../../email/reply');
const { callGraphAPI } = require('../../utils/graph-api');
const { ensureAuthenticated } = require('../../auth');
const fs = require('fs');
const os = require('os');
const path = require('path');
const config = require('../../config');

jest.mock('../../utils/graph-api');
jest.mock('../../auth');

const FUTURE = '2099-01-31T09:00:00-05:00';

function textOf(response) {
  return response.content[0].text;
}

const RECEIVED = '2026-08-20T19:10:14Z';

function draftFixture(overrides = {}) {
  return {
    id: 'draft-1',
    subject: 'RE: Quarterly numbers',
    body: { contentType: 'html', content: '<html><head></head><body><div>original</div></body></html>' },
    toRecipients: [{ emailAddress: { address: 'sender@example.com' } }],
    ccRecipients: [],
    ...overrides
  };
}

describe('composeBody', () => {
  test('escapes plain text and splices it into the quoted document body', () => {
    const quoted = '<html><head></head><body lang="EN-US"><div>original</div></body></html>';

    const result = composeBody('a < b\nsecond line', { contentType: 'html', content: quoted });

    expect(result.contentType).toBe('html');
    expect(result.content).toBe(
      '<html><head></head><body lang="EN-US">' +
      '<div dir="ltr" style="font-family:Calibri,sans-serif; font-size:11pt">a &lt; b<br>second line</div>' +
      '<div id="appendonsend"></div>' +
      '<div>original</div></body></html>'
    );
  });

  test('falls back to prepending when the quote has no body tag', () => {
    const result = composeBody('hi', { contentType: 'html', content: '<div>original</div>' });

    expect(result.content).toBe(
      '<div dir="ltr" style="font-family:Calibri,sans-serif; font-size:11pt">hi</div>' +
      '<div id="appendonsend"></div><div>original</div>'
    );
  });

  test('keeps the quote as Graph wrote it when there is no divider to rebuild from', () => {
    const result = composeBody('thanks', { contentType: 'text', content: '> original' });

    expect(result.contentType).toBe('html');
    expect(result.content).toMatch(/thanks<\/div>.*&gt; original/);
  });

  test('honours isHtml=false against an HTML-looking body', () => {
    const result = composeBody('<html>hi</html>', { contentType: 'text', content: 'original' }, false);

    expect(result.content).toContain('&lt;html&gt;hi&lt;/html&gt;');
  });

  test('places the signature between the new text and the quote', () => {
    const quoted = '<html><body><div>original</div></body></html>';

    const result = composeBody('hi', { contentType: 'html', content: quoted }, undefined, null, '<p>SIG</p>');

    expect(result.content).toMatch(/hi.*<p>SIG<\/p>.*original/);
  });

  test('wraps a plain quote when the new text is HTML', () => {
    const result = composeBody('<b>hi</b>', { contentType: 'text', content: 'a < b' }, true);

    expect(result.contentType).toBe('html');
    expect(result.content).toMatch(/<b>hi<\/b><\/div>.*a &lt; b/);
  });
});

describe('formatSentDate', () => {
  test('formats in local time the way desktop Outlook stamps a divider', () => {
    process.env.TZ = 'America/New_York';

    expect(formatSentDate(RECEIVED)).toBe('Thursday, August 20, 2026 3:10 PM');
  });

  test('returns null for an unusable timestamp', () => {
    expect(formatSentDate(undefined)).toBeNull();
    expect(formatSentDate('not a date')).toBeNull();
  });
});

const ORIGINAL = {
  from: { emailAddress: { name: 'Daniel Ochoa', address: 'sender@example.com' } },
  toRecipients: [{ emailAddress: { name: 'Daniel Ochoa', address: 'Owner@example.com' } }],
  subject: 'Reply to this',
  receivedDateTime: RECEIVED
};

const OWNER = { mail: 'Owner@example.com', userPrincipalName: 'owner@example.com' };

// A message you sent: Graph's createReply addresses it straight back at you.
const SENT_BY_ME = {
  from: { emailAddress: { name: 'Daniel Ochoa', address: 'Owner@example.com' } },
  toRecipients: [{ emailAddress: { address: 'sender@example.com' } }],
  ccRecipients: [{ emailAddress: { address: 'watcher@example.com' } }],
  subject: 'Live test',
  receivedDateTime: RECEIVED
};

const SELF_ADDRESSED_DRAFT = draftFixture({
  toRecipients: [{ emailAddress: { address: 'Owner@example.com' } }],
  ccRecipients: []
});

const GRAPH_DIVIDER =
  '<hr tabindex="-1" style="display:inline-block; width:98%">' +
  '<div id="divRplyFwdMsg" dir="ltr"><font><b>From:</b> x<br>' +
  '<b>Sent:</b> Thursday, 20 August 2026 19:10:14</font> <div>&nbsp;</div></div>';

describe('buildDivider', () => {
  beforeEach(() => {
    process.env.TZ = 'America/New_York';
  });

  test('stamps local time and lists the original recipients', () => {
    const divider = buildDivider(ORIGINAL);

    expect(divider).toContain('border-top:solid #E1E1E1 1.0pt');
    expect(divider).toContain('<b>Sent:</b> Thursday, August 20, 2026 3:10 PM');
    expect(divider).toContain('Daniel Ochoa &lt;sender@example.com&gt;');
    expect(divider).toContain('<b>Subject:</b> Reply to this');
    expect(divider).not.toContain('<b>Cc:</b>');
  });

  test('includes a Cc line only when the original had one', () => {
    const divider = buildDivider({
      ...ORIGINAL,
      ccRecipients: [{ emailAddress: { address: 'boss@example.com' } }]
    });

    expect(divider).toContain('<b>Cc:</b> boss@example.com');
  });

  test('escapes markup in names and subjects', () => {
    const divider = buildDivider({ ...ORIGINAL, subject: '<script>alert(1)</script>' });

    expect(divider).toContain('&lt;script&gt;alert(1)&lt;/script&gt;');
    expect(divider).not.toContain('<script>');
  });

  test('gives up when the original lacks a usable timestamp or sender', () => {
    expect(buildDivider({ ...ORIGINAL, receivedDateTime: undefined, sentDateTime: undefined })).toBeNull();
    expect(buildDivider({ ...ORIGINAL, from: undefined })).toBeNull();
    expect(buildDivider(null)).toBeNull();
  });

  test('falls back to sentDateTime when the message was never received', () => {
    const divider = buildDivider({ ...ORIGINAL, receivedDateTime: undefined, sentDateTime: RECEIVED });

    expect(divider).toContain('<b>Sent:</b> Thursday, August 20, 2026 3:10 PM');
  });
});

describe('replaceDivider', () => {
  beforeEach(() => {
    process.env.TZ = 'America/New_York';
  });

  test('replaces the rule and divider block, keeping the quoted body intact', () => {
    const html = `<html><body><div dir="ltr">new</div>${GRAPH_DIVIDER}` +
                 '<div><div dir="ltr">hello <img src="cid:abc"></div></div></body></html>';

    const result = replaceDivider(html, ORIGINAL);

    expect(result).not.toContain('divRplyFwdMsg');
    expect(result).not.toContain('<hr');
    expect(result).toContain('border-top:solid #E1E1E1 1.0pt');
    // The nested <div>&nbsp;</div> must not leave a stray closing tag behind.
    expect(result).toContain('</div><div style="font-size:11.0pt; font-family:&quot;Calibri&quot;,sans-serif">&nbsp;</div>' +
                             '<div><div dir="ltr">hello <img src="cid:abc"></div></div></body>');
  });

  test('leaves a blank line on each side of the divider', () => {
    const html = `<html><body><div dir="ltr">new</div>${GRAPH_DIVIDER}<div>quoted</div></body></html>`;

    const result = replaceDivider(html, ORIGINAL);
    const spacers = result.match(/&nbsp;<\/div>/g) || [];

    expect(spacers).toHaveLength(2);
    expect(result.indexOf('&nbsp;')).toBeLessThan(result.indexOf('border-top'));
    expect(result.lastIndexOf('&nbsp;')).toBeGreaterThan(result.indexOf('border-top'));
  });

  test('leaves the body alone when the original could not be fetched', () => {
    const html = `<html><body>new${GRAPH_DIVIDER}quoted</body></html>`;

    expect(replaceDivider(html, null)).toBe(html);
  });

  test('leaves the body alone when Graph used no divider', () => {
    const html = '<html><body>new<div>quoted</div></body></html>';

    expect(replaceDivider(html, ORIGINAL)).toBe(html);
  });
});

const TEXT_DRAFT = '\n\n________________________________________\n' +
  'From: Daniel Ochoa\nSent: Thursday, 20 August 2026 19:10:14\nTo: sender@example.com\n' +
  'Subject: Reply to this\n\nOpening line.\nSecond line.\n';

describe('quotedFromText', () => {
  test('strips the underscore rule and header block, keeping the quoted message', () => {
    expect(quotedFromText(TEXT_DRAFT)).toBe('Opening line.\nSecond line.\n');
  });

  test('returns null when the draft has no rule to split on', () => {
    expect(quotedFromText('just a body')).toBeNull();
    expect(quotedFromText(undefined)).toBeNull();
  });
});

describe('composeBody on a plain-text draft', () => {
  beforeEach(() => {
    process.env.TZ = 'America/New_York';
  });

  test('rebuilds it as HTML with the styled divider', () => {
    const result = composeBody('My reply.', { contentType: 'text', content: TEXT_DRAFT }, undefined, ORIGINAL);

    expect(result.contentType).toBe('html');
    expect(result.content).toContain('<b>Sent:</b> Thursday, August 20, 2026 3:10 PM');
    expect(result.content).toContain('border-top:solid #E1E1E1 1.0pt');
    expect(result.content).toContain('Opening line.<br>Second line.');
    expect(result.content).not.toContain('___');
  });

  test('escapes markup in the quoted text', () => {
    const draft = TEXT_DRAFT.replace('Opening line.', '<script>alert(1)</script>');

    const result = composeBody('hi', { contentType: 'text', content: draft }, undefined, ORIGINAL);

    expect(result.content).toContain('&lt;script&gt;');
    expect(result.content).not.toContain('<script>');
  });

  test('rebuilds the divider for an HTML reply too', () => {
    const result = composeBody('<p>hi</p>', { contentType: 'text', content: TEXT_DRAFT }, undefined, ORIGINAL);

    expect(result.content).toContain('border-top:solid #E1E1E1 1.0pt');
    expect(result.content).not.toContain('___');
  });

  test('keeps the underscore divider when the original could not be fetched', () => {
    const result = composeBody('hi', { contentType: 'text', content: TEXT_DRAFT }, undefined, null);

    expect(result.content).toContain('___');
  });
});

describe('mergeRecipients', () => {
  test('appends new addresses and drops case-insensitive duplicates', () => {
    const existing = [{ emailAddress: { address: 'a@example.com' } }];
    const added = [{ emailAddress: { address: 'A@Example.com' } }, { emailAddress: { address: 'b@example.com' } }];

    expect(mergeRecipients(existing, added).map(r => r.emailAddress.address))
      .toEqual(['a@example.com', 'b@example.com']);
  });
});

function mockGraph(draft = draftFixture(), original = ORIGINAL, owner = OWNER) {
  callGraphAPI.mockImplementation((token, method, path) => {
    if (method === 'GET') return Promise.resolve(path === 'me' ? owner : original);
    if (method === 'POST') return Promise.resolve(draft);
    return Promise.resolve({});
  });
}

function patchPayload() {
  return callGraphAPI.mock.calls.find(call => call[1] === 'PATCH')[3];
}

describe('handleReplyEmail', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    process.env.TZ = 'America/New_York';
    ensureAuthenticated.mockResolvedValue('token');
  });

  test('creates a reply draft, patches the body and sends it', async () => {
    mockGraph();

    const result = await handleReplyEmail({ id: 'msg-1', body: 'Sounds good.' });

    expect(callGraphAPI).toHaveBeenNthCalledWith(1, 'token', 'POST', 'me/messages/msg-1/createReply');
    expect(patchPayload()).toEqual({
      body: {
        contentType: 'html',
        content: '<html><head></head><body>' +
                 '<div dir="ltr" style="font-family:Calibri,sans-serif; font-size:11pt">Sounds good.</div>' +
                 '<div id="appendonsend"></div><div>original</div></body></html>'
      }
    });
    expect(callGraphAPI).toHaveBeenLastCalledWith('token', 'POST', 'me/messages/draft-1/send');
    expect(textOf(result)).toMatch(/Reply sent/);
  });

  test('rewrites the divider with the Word-style block in local time', async () => {
    mockGraph(draftFixture({
      body: { contentType: 'html', content: `<html><body>${GRAPH_DIVIDER}<div>quoted</div></body></html>` }
    }), ORIGINAL);

    await handleReplyEmail({ id: 'msg-1', body: 'hi' });

    const content = patchPayload().body.content;
    expect(content).toContain('<b>Sent:</b> Thursday, August 20, 2026 3:10 PM');
    expect(content).toContain('border-top:solid #E1E1E1 1.0pt');
    expect(content).not.toContain('divRplyFwdMsg');
  });

  test('sends anyway when the original cannot be fetched for its divider fields', async () => {
    callGraphAPI.mockImplementation((token, method) => {
      if (method === 'GET') return Promise.reject(new Error('Graph API error (status 404)'));
      if (method === 'POST') return Promise.resolve(draftFixture());
      return Promise.resolve({});
    });

    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi' });

    expect(textOf(result)).toMatch(/Reply sent/);
  });

  test('uses createReplyAll when replyAll is set', async () => {
    mockGraph();

    await handleReplyEmail({ id: 'msg-1', body: 'hi', replyAll: true });

    expect(callGraphAPI).toHaveBeenNthCalledWith(1, 'token', 'POST', 'me/messages/msg-1/createReplyAll');
  });

  test('adds extra recipients on top of the prefilled ones', async () => {
    mockGraph();

    await handleReplyEmail({ id: 'msg-1', body: 'hi', to: 'sender@example.com, extra@example.com', cc: 'boss@example.com' });

    const patch = patchPayload();
    expect(patch.toRecipients.map(r => r.emailAddress.address))
      .toEqual(['sender@example.com', 'extra@example.com']);
    expect(patch.ccRecipients.map(r => r.emailAddress.address)).toEqual(['boss@example.com']);
  });

  test('leaves prefilled recipients untouched when none are added', async () => {
    mockGraph();

    await handleReplyEmail({ id: 'msg-1', body: 'hi' });

    expect(patchPayload()).not.toHaveProperty('toRecipients');
  });

  test('attaches the deferred send property when sendAt is given', async () => {
    mockGraph();

    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi', sendAt: FUTURE });

    expect(patchPayload().singleValueExtendedProperties)
      .toEqual([{ id: 'SystemTime 0x3FEF', value: '2099-01-31T14:00:00Z' }]);
    expect(callGraphAPI).toHaveBeenLastCalledWith('token', 'POST', 'me/messages/draft-1/send');
    expect(textOf(result)).toMatch(/Reply scheduled/);
  });

  test('does not send when saveAsDraft is set', async () => {
    mockGraph();

    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi', saveAsDraft: true });

    expect(callGraphAPI.mock.calls.some(call => call[2].endsWith('/send'))).toBe(false);
    expect(textOf(result)).toMatch(/saved as a draft/);
    expect(textOf(result)).toContain('draft-1');
  });

  test('rejects sendAt combined with saveAsDraft', async () => {
    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi', sendAt: FUTURE, saveAsDraft: true });

    expect(textOf(result)).toMatch(/not both/);
    expect(callGraphAPI).not.toHaveBeenCalled();
  });

  test('rejects a past sendAt before touching Graph', async () => {
    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi', sendAt: '2000-01-01T00:00:00Z' });

    expect(textOf(result)).toMatch(/in the past/);
    expect(callGraphAPI).not.toHaveBeenCalled();
  });

  test('requires a message id', async () => {
    const result = await handleReplyEmail({ body: 'hi' });

    expect(textOf(result)).toMatch(/Message ID is required/);
    expect(callGraphAPI).not.toHaveBeenCalled();
  });

  test('reports a missing original message', async () => {
    callGraphAPI.mockRejectedValue(new Error('Graph API error (status 404)'));

    const result = await handleReplyEmail({ id: 'gone', body: 'hi' });

    expect(textOf(result)).toMatch(/No message found with ID gone/);
  });

  test('asks for authentication when the token is missing', async () => {
    ensureAuthenticated.mockRejectedValue(new Error('Authentication required'));

    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi' });

    expect(textOf(result)).toMatch(/Authentication required/);
  });
});

describe('replying to a message you sent', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    process.env.TZ = 'America/New_York';
    ensureAuthenticated.mockResolvedValue('token');
  });

  test('addresses the people you sent it to instead of yourself', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, SENT_BY_ME);

    const result = await handleReplyEmail({ id: 'msg-1', body: 'Nudge.' });

    expect(patchPayload().toRecipients.map(r => r.emailAddress.address)).toEqual(['sender@example.com']);
    expect(textOf(result)).toMatch(/Reply sent/);
  });

  test('leaves the original CC out of a plain reply', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, SENT_BY_ME);

    await handleReplyEmail({ id: 'msg-1', body: 'Nudge.' });

    expect(patchPayload()).not.toHaveProperty('ccRecipients');
  });

  test('carries the original CC over on reply-all', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, SENT_BY_ME);

    await handleReplyEmail({ id: 'msg-1', body: 'Nudge.', replyAll: true });

    expect(patchPayload().ccRecipients.map(r => r.emailAddress.address)).toEqual(['watcher@example.com']);
  });

  test('still adds explicit recipients on top', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, SENT_BY_ME);

    await handleReplyEmail({ id: 'msg-1', body: 'Nudge.', to: 'extra@example.com' });

    expect(patchPayload().toRecipients.map(r => r.emailAddress.address))
      .toEqual(['sender@example.com', 'extra@example.com']);
  });

  test('matches the mailbox on its UPN as well as its primary address', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, SENT_BY_ME, { userPrincipalName: 'OWNER@example.com' });

    await handleReplyEmail({ id: 'msg-1', body: 'Nudge.' });

    expect(patchPayload().toRecipients.map(r => r.emailAddress.address)).toEqual(['sender@example.com']);
  });

  test('keeps Graph\'s recipients when the sent message had none to answer', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, { ...SENT_BY_ME, toRecipients: [] });

    await handleReplyEmail({ id: 'msg-1', body: 'Nudge.' });

    expect(patchPayload()).not.toHaveProperty('toRecipients');
  });

  test('keeps Graph\'s recipients when the mailbox owner cannot be identified', async () => {
    mockGraph(SELF_ADDRESSED_DRAFT, SENT_BY_ME, null);

    await handleReplyEmail({ id: 'msg-1', body: 'Nudge.' });

    expect(patchPayload()).not.toHaveProperty('toRecipients');
  });

  test('does not touch recipients when forwarding your own message', async () => {
    mockGraph(draftFixture({ toRecipients: [] }), SENT_BY_ME);

    await handleForwardEmail({ id: 'msg-1', to: 'peer@example.com', body: 'FYI' });

    expect(patchPayload().toRecipients.map(r => r.emailAddress.address)).toEqual(['peer@example.com']);
  });
});

describe('handleForwardEmail', () => {
  beforeEach(() => {
    jest.clearAllMocks();
    process.env.TZ = 'America/New_York';
    ensureAuthenticated.mockResolvedValue('token');
  });

  test('creates a forward draft with the given recipients and sends it', async () => {
    mockGraph(draftFixture({ subject: 'FW: Quarterly numbers', toRecipients: [] }));

    const result = await handleForwardEmail({ id: 'msg-1', to: 'peer@example.com', body: 'FYI' });

    expect(callGraphAPI).toHaveBeenNthCalledWith(1, 'token', 'POST', 'me/messages/msg-1/createForward');
    expect(patchPayload().toRecipients).toEqual([{ emailAddress: { address: 'peer@example.com' } }]);
    expect(callGraphAPI).toHaveBeenLastCalledWith('token', 'POST', 'me/messages/draft-1/send');
    expect(textOf(result)).toMatch(/Forward sent/);
  });

  test('requires a recipient', async () => {
    const result = await handleForwardEmail({ id: 'msg-1', body: 'FYI' });

    expect(textOf(result)).toMatch(/Recipient \(to\) is required/);
    expect(callGraphAPI).not.toHaveBeenCalled();
  });
});


describe('signature and attachments on replies', () => {
  const originalSignaturePath = config.SIGNATURE_PATH;
  let dir;
  let file;

  beforeEach(() => {
    jest.clearAllMocks();
    ensureAuthenticated.mockResolvedValue('token');
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'reply-'));
    config.SIGNATURE_PATH = path.join(dir, 'signature.html');
    fs.writeFileSync(config.SIGNATURE_PATH, '<p>SIG</p>');
    file = path.join(dir, 'invoice.pdf');
    fs.writeFileSync(file, 'pdf');
  });

  afterEach(() => {
    fs.rmSync(dir, { recursive: true });
    config.SIGNATURE_PATH = originalSignaturePath;
  });

  test('signs a reply only when asked', async () => {
    mockGraph();

    await handleReplyEmail({ id: 'msg-1', body: 'hi' });
    expect(patchPayload().body.content).not.toContain('SIG');

    callGraphAPI.mockClear();
    await handleReplyEmail({ id: 'msg-1', body: 'hi', signature: true });
    expect(patchPayload().body.content).toContain('<p>SIG</p>');
  });

  test.each([
    ['reply', handleReplyEmail, {}],
    ['forward', handleForwardEmail, { to: 'peer@example.com' }]
  ])('attaches files to a %s before sending', async (verb, handler, extra) => {
    mockGraph();

    const result = await handler({ id: 'msg-1', body: 'hi', attachments: [file], ...extra });

    const posts = callGraphAPI.mock.calls.filter(call => call[1] === 'POST').map(call => call[2]);
    expect(posts.slice(1)).toEqual(['me/messages/draft-1/attachments', 'me/messages/draft-1/send']);
    expect(textOf(result)).toMatch(/invoice\.pdf/);
  });

  test('discards the draft and sends nothing when an attachment fails', async () => {
    callGraphAPI.mockImplementation((token, method, endpoint) =>
      endpoint.endsWith('/attachments') ? Promise.reject(new Error('status 413')) : Promise.resolve(draftFixture()));

    const result = await handleReplyEmail({ id: 'msg-1', body: 'hi', attachments: [file] });

    const calls = callGraphAPI.mock.calls.map(call => `${call[1]} ${call[2]}`);
    expect(calls).toContain('DELETE me/messages/draft-1');
    expect(calls).not.toContain('POST me/messages/draft-1/send');
    expect(textOf(result)).toMatch(/413/);
  });
});
