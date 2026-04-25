const { streamCsvRows } = require('./csvParser');
const { pickColumns, cell } = require('./columnResolver');
const {
  normalizeAssetId,
  normalizeWorkOrderId,
  normalizeDateFast,
  toNumberFast,
} = require('./normalizers');

const COLS = {
  workOrderId: ['Work Order Id', 'Work Order ID'],
  assetId: ['Asset Id', 'Asset ID'],
  approvalDt: ['Approval Dt', 'Approval Date'],
  rdd: ['Required Delivery Date (RDD)', 'Required Delivery Dt'],
  partDesc: ['Part Desc', 'Part Name'],
  partStockNbr: ['Part Stock Nbr', 'Part Stock Number'],
  partsOrderedQty: ['Parts Ordered Qty'],
  partsRequestedQty: ['Parts Requested Qty'],
  partUnitCost: ['Part Unit Cost'],
  partDocNbr: ['Part Doc Nbr', 'Part Document Number'],
  partDocStatus: ['Part Doc Status'],
};

function normalizePartNameFast(s) {
  if (!s) return '';
  return s.replace(/\s+/g, ' ').toUpperCase();
}

async function loadParts(filePath) {
  /** @type {Record<string, string|undefined>} */
  let keys;
  const rows = [];

  await streamCsvRows(filePath, {
    label: 'parts',
    onHeaders(headers) {
      keys = pickColumns(headers, COLS);
    },
    onRow(row) {
      const workOrderId = normalizeWorkOrderId(cell(row, keys.workOrderId));
      if (!workOrderId) return;

      const orderedQty = toNumberFast(cell(row, keys.partsOrderedQty));
      const requestedQty = toNumberFast(cell(row, keys.partsRequestedQty));
      const quantity = orderedQty || requestedQty;
      const unitCost = toNumberFast(cell(row, keys.partUnitCost));

      rows.push({
        workOrderId,
        assetId: normalizeAssetId(cell(row, keys.assetId)),
        approvalDate: normalizeDateFast(cell(row, keys.approvalDt)),
        requiredDeliveryDate: normalizeDateFast(cell(row, keys.rdd)),
        partName: normalizePartNameFast(cell(row, keys.partDesc)),
        partStockNumber: cell(row, keys.partStockNbr),
        quantity,
        unitCost,
        totalCost: Number((quantity * unitCost).toFixed(2)),
        partDocumentNumber: cell(row, keys.partDocNbr),
        partDocStatus: cell(row, keys.partDocStatus),
      });
    },
  });

  return rows;
}

module.exports = {
  loadParts,
};
