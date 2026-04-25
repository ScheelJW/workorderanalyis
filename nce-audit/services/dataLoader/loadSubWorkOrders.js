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
  subWorkOrderId: ['Sub Work Order Id', 'Sub Work Order ID'],
  assetId: ['Asset Id', 'Asset ID'],
  approvalDt: ['Approval Dt', 'Approval Date'],
  closedDt: ['Closed Dt', 'Closed Date'],
  requestedService: ['Requested Service'],
  servicePerformed: ['Service Performed'],
  remarks: ['Remarks'],
  actualLaborHours: ['Actual Labor Hours', 'Labor Hours'],
  actualLaborCost: ['Actual Labor Cost', 'Labor Cost'],
  actualNonLaborCost: ['Actual Non-Labor Cost'],
};

async function loadSubWorkOrders(filePath) {
  /** @type {Record<string, string|undefined>} */
  let keys;
  const rows = [];

  await streamCsvRows(filePath, {
    label: 'subWorkOrders',
    onHeaders(headers) {
      keys = pickColumns(headers, COLS);
    },
    onRow(row) {
      const workOrderId = normalizeWorkOrderId(cell(row, keys.workOrderId));
      if (!workOrderId) return;

      rows.push({
        workOrderId,
        subWorkOrderId: cell(row, keys.subWorkOrderId),
        assetId: normalizeAssetId(cell(row, keys.assetId)),
        approvalDate: normalizeDateFast(cell(row, keys.approvalDt)),
        closedDate: normalizeDateFast(cell(row, keys.closedDt)),
        requestedService: cell(row, keys.requestedService),
        servicePerformed: cell(row, keys.servicePerformed),
        remarks: cell(row, keys.remarks),
        actualLaborHours: toNumberFast(cell(row, keys.actualLaborHours)),
        actualLaborCost: toNumberFast(cell(row, keys.actualLaborCost)),
        actualNonLaborCost: toNumberFast(cell(row, keys.actualNonLaborCost)),
      });
    },
  });

  return rows;
}

module.exports = {
  loadSubWorkOrders,
};
