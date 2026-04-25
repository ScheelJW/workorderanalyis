/**
 * Single Excel audit roster: full NCE work-order list with CSV labor/parts + ELMS columns updated in place.
 */
const { stat } = require('fs').promises;
const ExcelJS = require('exceljs');

const SHEET_NAME = 'NCE Audit Roster';

const HEADERS = [
  'WorkOrderId',
  'AssetId',
  'WO_Status_CSV',
  'ApprovalDate',
  'ClosedDate',
  'ItemDescription',
  'Labor_LineCount',
  'Labor_CSV_Detail',
  'Parts_LineCount',
  'Parts_CSV_Detail',
  'ELMS_AttachmentOutcome',
  'ELMS_LinkCount',
  'ELMS_FilesSaved',
  'ELMS_ViewAttachmentsOff',
  'ELMS_RunErrors',
  'ELMS_RunSummary',
  'ELMS_FolderUnderData',
  'Audit_Status',
  'Last_Processed_UTC',
  'ReviewerComments',
];

function formatLaborDetail(jobs) {
  if (!jobs || !jobs.length) return '';
  return jobs
    .map((j) => {
      const sub = j.subWorkOrderId != null ? String(j.subWorkOrderId) : '';
      const svc = j.servicePerformed || j.requestedService || '';
      const hrs = j.actualLaborHours != null ? j.actualLaborHours : '';
      return `[${sub}] ${svc} (${hrs}h)`.trim();
    })
    .join('\n');
}

function formatPartsDetail(parts) {
  if (!parts || !parts.length) return '';
  return parts
    .map((p) => {
      const sn = p.partStockNumber || '';
      const nm = p.partName || '';
      const q = p.quantity != null ? p.quantity : '';
      return `${sn} ${nm} x${q}`.trim();
    })
    .join('\n');
}

function buildRosterWorkbookFromCombined(combined) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'nce-audit';
  wb.created = new Date();
  const ws = wb.addWorksheet(SHEET_NAME, {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  HEADERS.forEach((h, i) => {
    const c = ws.getCell(1, i + 1);
    c.value = h;
    c.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    c.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF4472C4' },
    };
  });

  const ids = Object.keys(combined).sort();
  ids.forEach((wo, idx) => {
    const bucket = combined[wo];
    const meta = bucket.metadata || {};
    const jobs = bucket.jobs || [];
    const parts = bucket.parts || [];
    const r = ws.getRow(idx + 2);
    let col = 1;
    r.getCell(col++).value = wo;
    r.getCell(col++).value = meta.assetId || '';
    r.getCell(col++).value = meta.workOrderStatus || '';
    r.getCell(col++).value = meta.approvalDate || '';
    r.getCell(col++).value = meta.closedDate || '';
    r.getCell(col++).value = meta.itemDescription || '';
    r.getCell(col++).value = jobs.length;
    r.getCell(col++).value = formatLaborDetail(jobs);
    r.getCell(col++).value = parts.length;
    r.getCell(col++).value = formatPartsDetail(parts);
    for (let k = 0; k < 6; k += 1) {
      r.getCell(col++).value = '';
    }
    r.getCell(col++).value = 'Pending';
    r.getCell(col++).value = '';
    r.getCell(col++).value = '';
  });

  const wrapCols = [8, 10, 16, 19];
  wrapCols.forEach((c) => {
    ws.getColumn(c).alignment = { wrapText: true, vertical: 'top' };
  });

  const widths = [14, 14, 14, 12, 12, 28, 10, 48, 10, 48, 18, 10, 36, 12, 36, 36, 36, 12, 22, 40];
  widths.forEach((w, i) => {
    if (w) ws.getColumn(i + 1).width = w;
  });

  if (ids.length > 0) {
    ws.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: ids.length + 1, column: HEADERS.length },
    };
  }

  return wb;
}

function readHeaderMap(sheet) {
  const map = {};
  const row = sheet.getRow(1);
  row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
    const key = String(cell.value ?? '').trim();
    if (key) map[key] = colNumber;
  });
  return map;
}

function requiredColumnsPresent(map) {
  const need = ['WorkOrderId', 'Audit_Status'];
  return need.every((k) => map[k] != null);
}

function isPendingAuditStatus(val) {
  const s = String(val ?? '')
    .trim()
    .toLowerCase();
  if (!s) return true;
  if (s === 'pending' || s === 'todo' || s === 'no' || s === 'queue') return true;
  if (s === 'done' || s === 'complete' || s === 'completed' || s === 'skipped' || s === 'skip')
    return false;
  if (s === 'error') return true;
  return true;
}

function listPendingRosterRows(sheet, map) {
  const woCol = map.WorkOrderId;
  const stCol = map.Audit_Status;
  if (!woCol) return [];

  const pending = [];
  const lastRow = sheet.lastRow ? sheet.lastRow.number : 2;
  for (let r = 2; r <= lastRow; r += 1) {
    const woCell = sheet.getRow(r).getCell(woCol);
    const wo = String(woCell.value ?? '').trim();
    if (!wo) continue;

    const stCell = stCol ? sheet.getRow(r).getCell(stCol) : null;
    const st = stCell ? stCell.value : '';
    if (!isPendingAuditStatus(st)) continue;

    const assetCol = map.AssetId;
    let assetId = '';
    if (assetCol) {
      assetId = String(sheet.getRow(r).getCell(assetCol).value ?? '').trim();
    }
    pending.push({ excelRow: r, workOrderId: wo, assetIdFromSheet: assetId });
  }
  return pending;
}

function applyElmsResultToRosterRow(sheet, excelRow, map, entry) {
  const r = sheet.getRow(excelRow);
  const set = (header, value) => {
    const col = map[header];
    if (col == null) return;
    r.getCell(col).value = value;
  };

  set('ELMS_AttachmentOutcome', entry.outcome || '');
  set('ELMS_LinkCount', entry.attachmentCount ?? '');
  set('ELMS_FilesSaved', (entry.filesDownloaded || []).join(', '));
  set('ELMS_ViewAttachmentsOff', entry.viewAttachmentsDisabled ? 'Yes' : 'No');
  set('ELMS_RunErrors', (entry.errors || []).join(' | '));
  set('ELMS_RunSummary', entry.note || '');
  set('ELMS_FolderUnderData', entry.attachmentFolderRelative || '');

  const auditError =
    entry.auditHardError === true ||
    (entry.outcome === 'error' &&
      (!entry.filesDownloaded || entry.filesDownloaded.length === 0));
  set('Audit_Status', auditError ? 'Error' : 'Done');
  set('Last_Processed_UTC', new Date().toISOString());
}

async function loadRosterWorkbook(filePath) {
  let st;
  try {
    st = await stat(filePath);
  } catch (e) {
    throw new Error(`Audit roster missing or not readable: ${filePath} — ${e.message}`);
  }
  if (!st.isFile() || st.size < 64) {
    throw new Error(
      `Audit roster is empty or too small to be a valid xlsx (${st.size} bytes): ${filePath}\n` +
        'Fix: close Excel if this file is open, delete the bad file, then run: npm run load:data\n' +
        'Or rebuild the roster: set env NCE_REBUILD_AUDIT_ROSTER=1 then npm run load:data'
    );
  }

  const wb = new ExcelJS.Workbook();
  try {
    await wb.xlsx.readFile(filePath);
  } catch (e) {
    const msg = e && e.message ? e.message : String(e);
    if (/corrupted zip|end of data|invalid signature/i.test(msg)) {
      throw new Error(
        `Audit roster xlsx is damaged or incomplete (often a failed save or Excel still writing): ${filePath}\n` +
          'Fix: close Excel, delete or replace this file, then run:\n' +
          '  NCE_REBUILD_AUDIT_ROSTER=1 npm run load:data\n' +
          `(Original error: ${msg})`
      );
    }
    throw e;
  }

  const sheet = wb.getWorksheet(SHEET_NAME) || wb.worksheets[0];
  if (!sheet) throw new Error('No worksheet in audit roster file');
  return { workbook: wb, sheet };
}

module.exports = {
  SHEET_NAME,
  HEADERS,
  buildRosterWorkbookFromCombined,
  formatLaborDetail,
  formatPartsDetail,
  readHeaderMap,
  requiredColumnsPresent,
  listPendingRosterRows,
  applyElmsResultToRosterRow,
  loadRosterWorkbook,
};
