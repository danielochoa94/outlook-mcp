const fs = require('fs');
const os = require('os');
const path = require('path');
const { readAttachments, attachFiles } = require('../../email/attachments');
const { callGraphAPI } = require('../../utils/graph-api');
const { uploadChunk } = require('../../utils/upload-chunk');

jest.mock('../../utils/graph-api');
jest.mock('../../utils/upload-chunk');

const MB = 1024 * 1024;

describe('attachments', () => {
  let dir;

  beforeEach(() => {
    jest.clearAllMocks();
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'attachments-'));
  });

  afterEach(() => fs.rmSync(dir, { recursive: true }));

  function write(name, content) {
    const file = path.join(dir, name);
    fs.writeFileSync(file, content);
    return file;
  }

  test('describes readable files', () => {
    const file = write('invoice.pdf', 'pdf');

    expect(readAttachments([file])).toEqual({
      files: [{ path: file, name: 'invoice.pdf', size: 3, contentType: 'application/pdf' }]
    });
    expect(readAttachments(undefined)).toEqual({ files: [] });
  });

  test('rejects missing files, folders, relative paths, empty files, and non-arrays', () => {
    expect(readAttachments([path.join(dir, 'nope.pdf')]).error).toMatch(/nope\.pdf/);
    expect(readAttachments([dir]).error).toMatch(/not a file/);
    expect(readAttachments(['invoice.pdf']).error).toMatch(/absolute/);
    expect(readAttachments([write('empty.txt', '')]).error).toMatch(/empty/);
    expect(readAttachments('/a.pdf').error).toMatch(/array/);
  });

  test('rejects a file over the Graph limit', () => {
    const file = write('huge.zip', 'x');
    fs.truncateSync(file, 151 * MB);

    expect(readAttachments([file]).error).toMatch(/150 MB/);
  });

  test('posts a small file in one request', async () => {
    callGraphAPI.mockResolvedValue({});
    const { files } = readAttachments([write('note.txt', 'hello')]);

    await attachFiles('token', 'draft-1', files);

    expect(callGraphAPI).toHaveBeenCalledWith('token', 'POST', 'me/messages/draft-1/attachments', {
      '@odata.type': '#microsoft.graph.fileAttachment',
      name: 'note.txt',
      contentType: 'text/plain',
      contentBytes: Buffer.from('hello').toString('base64')
    });
    expect(uploadChunk).not.toHaveBeenCalled();
  });

  test('sends a large file through an upload session, covering every byte once', async () => {
    callGraphAPI.mockResolvedValue({ uploadUrl: 'https://upload.example.com' });
    uploadChunk.mockResolvedValue({});
    const size = 7 * MB + 5;
    const { files } = readAttachments([write('deck.pptx', Buffer.alloc(size, 1))]);

    await attachFiles('token', 'draft-1', files);

    expect(callGraphAPI).toHaveBeenCalledWith(
      'token', 'POST', 'me/messages/draft-1/attachments/createUploadSession',
      { AttachmentItem: { attachmentType: 'file', name: 'deck.pptx', size, contentType: files[0].contentType } }
    );

    let next = 0;
    for (const [url, chunk, start, end, total] of uploadChunk.mock.calls) {
      expect(url).toBe('https://upload.example.com');
      expect(start).toBe(next);
      expect(chunk.length).toBe(end - start + 1);
      expect(chunk.length).toBeLessThan(4 * MB);
      expect(total).toBe(size);
      next = end + 1;
    }
    expect(next).toBe(size);
  });
});
