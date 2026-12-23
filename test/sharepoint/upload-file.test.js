const fs = require('fs');
const os = require('os');
const path = require('path');
const handleUploadFile = require('../../sharepoint/upload-file');
const { callGraphAPI } = require('../../utils/graph-api');
const { ensureAuthenticated } = require('../../auth');
const { uploadChunk } = require('../../utils/upload-chunk');

jest.mock('../../utils/graph-api');
jest.mock('../../auth');
jest.mock('../../utils/upload-chunk');

const MB = 1024 * 1024;
const GRAPH_CHUNK_UNIT = 320 * 1024;

describe('handleUploadFile', () => {
  let dir;

  beforeEach(() => {
    jest.clearAllMocks();
    dir = fs.mkdtempSync(path.join(os.tmpdir(), 'upload-file-'));
  });

  afterEach(() => fs.rmSync(dir, { recursive: true }));

  test('uploads a large file in chunks Graph accepts, covering every byte once', async () => {
    const size = 7 * MB + 5;
    const localPath = path.join(dir, 'deck.pptx');
    fs.writeFileSync(localPath, Buffer.alloc(size, 1));
    ensureAuthenticated.mockResolvedValue('token');
    callGraphAPI.mockResolvedValue({ uploadUrl: 'https://upload.example.com' });
    uploadChunk.mockImplementation(async (url, chunk, start, end, total) =>
      end === total - 1 ? { id: 'item-1', webUrl: 'https://sharepoint.example.com/deck.pptx' } : {});

    const result = await handleUploadFile({ siteId: 'site-1', driveId: 'drive-1', localPath });

    expect(result.content[0].text).toMatch(/item-1/);

    let next = 0;
    for (const [, chunk, start, end, total] of uploadChunk.mock.calls) {
      expect(start).toBe(next);
      expect(chunk.length).toBe(end - start + 1);
      expect(total).toBe(size);
      if (end < size - 1) {
        expect(chunk.length % GRAPH_CHUNK_UNIT).toBe(0);
      }
      next = end + 1;
    }
    expect(next).toBe(size);
  });
});