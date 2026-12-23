const fs = require('fs');
const os = require('os');
const path = require('path');
const config = require('../../config');
const { resolveSignature } = require('../../email/signature');

describe('resolveSignature', () => {
  const originalPath = config.SIGNATURE_PATH;
  let dir;

  beforeEach(() => {
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'signature-'));
    config.SIGNATURE_PATH = path.join(dir, 'signature.html');
  });

  afterEach(() => {
    fs.rmSync(dir, { recursive: true });
    config.SIGNATURE_PATH = originalPath;
  });

  test('reads the saved signature', () => {
    fs.writeFileSync(config.SIGNATURE_PATH, '<p>SIG</p>\n');

    expect(resolveSignature(undefined, true)).toEqual({ html: '<p>SIG</p>' });
  });

  test('takes only the body of a full document', () => {
    fs.writeFileSync(config.SIGNATURE_PATH, '<html><body lang="EN"><p>SIG</p></body></html>');

    expect(resolveSignature(true, false).html).toBe('<p>SIG</p>');
  });

  test('an explicit choice beats the default', () => {
    fs.writeFileSync(config.SIGNATURE_PATH, '<p>SIG</p>');

    expect(resolveSignature(false, true)).toEqual({ html: '' });
    expect(resolveSignature(undefined, false)).toEqual({ html: '' });
  });

  test('a missing file is a note by default and an error when asked for', () => {
    expect(resolveSignature(undefined, true)).toEqual({ html: '', note: expect.stringContaining(config.SIGNATURE_PATH) });
    expect(resolveSignature(true, true).error).toContain(config.SIGNATURE_PATH);
  });
});
