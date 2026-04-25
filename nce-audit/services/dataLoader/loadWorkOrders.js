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
  closedDt: ['Closed Dt', 'Closed Date'],
  workOrderStatus: ['Work Order Status Cd', 'Work Order Status'],
  itemDesc: ['Item Desc', 'Asset Desc'],
  maintActivity: ['Maint Activity'],
  priorityCd: ['Priority Cd', 'Priority Code'],
  remarks: ['Remarks'],
  totalActualCost: ['Total Actual Cost'],
  totalEstCost: ['Total Est Cost'],
};

async function loadWorkOrders(filePath) {
  /** @type {Record<string, string|undefined>} */
  let keys;
  const rows = [];

  await streamCsvRows(filePath, {
    label: 'workOrders',
    onHeaders(headers) {
      keys = pickColumns(headers, COLS);
    },
    onRow(row) {
      const workOrderId = normalizeWorkOrderId(cell(row, keys.workOrderId));
      if (!workOrderId) return;

      const assetId = normalizeAssetId(cell(row, keys.assetId));
      const approvalDate = normalizeDateFast(cell(row, keys.approvalDt));
      const closedDate = normalizeDateFast(cell(row, keys.closedDt));

      rows.push({
        workOrderId,
        assetId,
        approvalDate,
        closedDate,
        metadata: {
          workOrderId,
          assetId,
          approvalDate,
          closedDate,
          workOrderStatus: cell(row, keys.workOrderStatus),
          itemDescription: cell(row, keys.itemDesc),
          maintenanceActivity: cell(row, keys.maintActivity),
          priorityCode: cell(row, keys.priorityCd),
          remarks: cell(row, keys.remarks),
          totalActualCost: toNumberFast(cell(row, keys.totalActualCost)),
          totalEstimatedCost: toNumberFast(cell(row, keys.totalEstCost)),
        },
      });
    },
  });

  return rows;
}

module.exports = {
  loadWorkOrders,
};
