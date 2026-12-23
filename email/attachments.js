/**
 * Attaches local files to a draft message
 */
const fs = require('fs');
const os = require('os');
const path = require('path');
const { callGraphAPI } = require('../utils/graph-api');
const { uploadChunk } = require('../utils/upload-chunk');

const MB = 1024 * 1024;
// Graph takes files under 3 MB in one request and requires an upload session above that, up to 150 MB.
const SINGLE_REQUEST_LIMIT = 3 * MB;
const MAX_SIZE = 150 * MB;
const CHUNK_SIZE = 10 * 320 * 1024;

const CONTENT_TYPES = {
  '.csv': 'text/csv',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.gif': 'image/gif',
  '.html': 'text/html',
  '.jpeg': 'image/jpeg',
  '.jpg': 'image/jpeg',
  '.pdf': 'application/pdf',
  '.png': 'image/png',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.txt': 'text/plain',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.zip': 'application/zip'
};

function describeFile(input) {
  const filePath = String(input).replace(/^~(?=\/)/, os.homedir());

  if (!path.isAbsolute(filePath)) {
    return { error: `Attachment path must be absolute: ${input}` };
  }

  let stats;
  try {
    stats = fs.statSync(filePath);
    fs.accessSync(filePath, fs.constants.R_OK);
  } catch (error) {
    return { error: `Cannot read attachment ${input}: ${error.code || error.message}` };
  }

  if (!stats.isFile()) return { error: `Attachment is not a file: ${input}` };
  if (stats.size === 0) return { error: `Attachment is empty: ${input}` };
  if (stats.size > MAX_SIZE) return { error: `Attachment is over the 150 MB limit: ${input}` };

  return {
    path: filePath,
    name: path.basename(filePath),
    size: stats.size,
    contentType: CONTENT_TYPES[path.extname(filePath).toLowerCase()] || 'application/octet-stream'
  };
}

/**
 * Validates attachment paths, so a bad one is reported before anything reaches the mailbox
 * @param {Array<string>|undefined} paths - Absolute local paths
 * @returns {{ files: Array<object> } | { error: string }}
 */
function readAttachments(paths) {
  if (paths === undefined || paths === null) {
    return { files: [] };
  }

  if (!Array.isArray(paths)) {
    return { error: 'attachments must be an array of absolute file paths.' };
  }

  const files = paths.map(describeFile);
  return files.find(file => file.error) || { files };
}

async function attachFile(accessToken, messageId, file) {
  const endpoint = `me/messages/${messageId}/attachments`;
  const content = fs.readFileSync(file.path);
  const { name, contentType } = file;

  if (content.length < SINGLE_REQUEST_LIMIT) {
    await callGraphAPI(accessToken, 'POST', endpoint, {
      '@odata.type': '#microsoft.graph.fileAttachment',
      name,
      contentType,
      contentBytes: content.toString('base64')
    });
    return;
  }

  const session = await callGraphAPI(accessToken, 'POST', `${endpoint}/createUploadSession`, {
    AttachmentItem: { attachmentType: 'file', name, size: content.length, contentType }
  });

  for (let start = 0; start < content.length; start += CHUNK_SIZE) {
    const chunk = content.subarray(start, start + CHUNK_SIZE);
    await uploadChunk(session.uploadUrl, chunk, start, start + chunk.length - 1, content.length);
  }
}

/**
 * Attaches every file to a draft, discarding the draft if one fails so an incomplete message is never left behind
 * @param {string} accessToken - Graph access token
 * @param {string} messageId - Draft to attach to
 * @param {Array<object>} files - Files from readAttachments
 */
async function attachFiles(accessToken, messageId, files) {
  for (const file of files) {
    try {
      await attachFile(accessToken, messageId, file);
    } catch (error) {
      const outcome = await callGraphAPI(accessToken, 'DELETE', `me/messages/${messageId}`)
        .then(() => 'The draft was discarded', () => `The incomplete draft (${messageId}) is still in Drafts`);

      throw new Error(`could not attach ${file.name} (${error.message}). ${outcome} and nothing was sent.`);
    }
  }
}

function describeAttachments(files) {
  return files.length > 0 ? `\nAttachments: ${files.map(file => file.name).join(', ')}` : '';
}

module.exports = { readAttachments, attachFiles, describeAttachments };
