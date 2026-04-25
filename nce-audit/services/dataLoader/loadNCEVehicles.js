const { streamCsvRows } = require('./csvParser');
const { pickColumns, cell } = require('./columnResolver');
const { normalizeAssetId } = require('./normalizers');

const COLS = {
  assetId: ['Asset ID', 'Asset Id', 'Asset'],
};

async function loadNCEVehicles(filePath) {
  /** @type {Record<string, string|undefined>} */
  let keys;
  const assetIdSet = new Set();
  let totalRows = 0;

  await streamCsvRows(filePath, {
    label: 'nceVehicles',
    onHeaders(headers) {
      keys = pickColumns(headers, COLS);
    },
    onRow(row) {
      totalRows += 1;
      const aid = normalizeAssetId(cell(row, keys.assetId));
      if (aid) assetIdSet.add(aid);
    },
  });

  return {
    assetIdSet,
    totalRows,
  };
}

module.exports = {
  loadNCEVehicles,
};
