/**
 * Uploads one byte range to a Graph upload session, whose URL is pre-authenticated
 */
const https = require('https');

function uploadChunk(uploadUrl, chunk, rangeStart, rangeEnd, totalSize) {
  return new Promise((resolve, reject) => {
    const options = {
      method: 'PUT',
      headers: {
        'Content-Length': chunk.length,
        'Content-Range': `bytes ${rangeStart}-${rangeEnd}/${totalSize}`
      }
    };

    const request = https.request(uploadUrl, options, (response) => {
      let data = '';
      response.on('data', (part) => { data += part; });
      response.on('end', () => {
        if (response.statusCode >= 200 && response.statusCode < 300) {
          try {
            resolve(JSON.parse(data));
          } catch {
            resolve({});
          }
        } else {
          reject(new Error(`Chunk upload failed with status ${response.statusCode}: ${data}`));
        }
      });
    });

    request.on('error', (error) => {
      reject(new Error(`Network error during chunk upload: ${error.message}`));
    });

    request.write(chunk);
    request.end();
  });
}

module.exports = { uploadChunk };
