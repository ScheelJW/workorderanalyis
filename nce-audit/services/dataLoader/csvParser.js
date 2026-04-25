const fs = require('fs');
const { promisify } = require('util');
const csv = require('csv-parser');

const access = promisify(fs.access);

const PROGRESS_INTERVAL = 10000;

/**
 * Stream-parse a CSV file; one row at a time, no full-file buffer.
 *
 * @param {string} filePath
 * @param {object} options
 * @param {(headers: string[]) => void} [options.onHeaders]
 * @param {(row: Record<string, string>, rowNumber: number) => void} options.onRow
 * @param {string} [options.label] prepended to progress logs, e.g. [workOrders]
 * @returns {Promise<{ rowCount: number }>}
 */
async function streamCsvRows(filePath, options) {
  const { onHeaders, onRow, label } = options;
  if (typeof onRow !== 'function') {
    throw new Error('streamCsvRows: onRow is required');
  }

  const logPrefix = label && String(label).trim() ? `[${String(label).trim()}] ` : '';

  await access(filePath, fs.constants.R_OK);

  return new Promise((resolve, reject) => {
    let rowCount = 0;

    const parser = csv({
      mapHeaders: ({ header }) =>
        String(header == null ? '' : header)
          .replace(/^\uFEFF/, '')
          .trim(),
    });

    const readStream = fs.createReadStream(filePath, { highWaterMark: 256 * 1024 });
    readStream.on('error', reject);

    readStream
      .pipe(parser)
      .on('headers', (headers) => {
        if (onHeaders) onHeaders(headers);
      })
      .on('data', (row) => {
        rowCount += 1;
        if (rowCount % PROGRESS_INTERVAL === 0) {
          console.log(`${logPrefix}Processed ${rowCount} rows`);
        }
        onRow(row, rowCount);
      })
      .on('error', reject)
      .on('end', () => {
        resolve({ rowCount });
      });
  });
}

module.exports = {
  streamCsvRows,
  PROGRESS_INTERVAL,
};
