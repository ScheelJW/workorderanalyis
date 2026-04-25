/**
 * Build data/combined.json: NCE vehicles only, optional rolling audit window (default 2 years).
 * Env: NCE_AUDIT_YEARS_BACK (number,0 = include all dates).
 * Skips voided work orders (e.g. status V-Voided / contains VOID).
 */
require('dotenv').config({ quiet: true });

const path = require('path');
const fs = require('fs-extra');

const { loadWorkOrders } = require('../services/dataLoader/loadWorkOrders');
const { loadSubWorkOrders } = require('../services/dataLoader/loadSubWorkOrders');
const { loadParts } = require('../services/dataLoader/loadParts');
const { loadNCEVehicles } = require('../services/dataLoader/loadNCEVehicles');
const { buildRosterWorkbookFromCombined } = require('../services/auditRosterWorkbook');

const ROOT_DIR = path.resolve(__dirname, '..');
const SOURCE_DIR = path.resolve(ROOT_DIR, '..');

/** @param {string|null|undefined} d */
function isoDatePrefix(d) {
  if (!d || typeof d !== 'string') return null;
  const m = d.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : null;
}

/**
 * Keep NCE work orders whose latest known approval/closed date is within the last `yearsBack` years.
 * Rows with no parseable date are kept (export may omit dates).
 */
function isInAuditYears(metadata, yearsBack) {
  if (!yearsBack || yearsBack <= 0) return true;
  const a = isoDatePrefix(metadata.approvalDate);
  const c = isoDatePrefix(metadata.closedDate);
  const dates = [a, c].filter(Boolean);
  if (dates.length === 0) return true;
  const newest = dates.sort().pop();
  const cutoff = new Date();
  cutoff.setFullYear(cutoff.getFullYear() - yearsBack);
  const cutoffStr = cutoff.toISOString().slice(0, 10);
  return newest >= cutoffStr;
}

/** ELMS-style voided rows (e.g. "V-Voided"); any status containing VOID is excluded */
function isVoidedWorkOrder(metadata) {
  const s = String(metadata.workOrderStatus || '').trim();
  if (!s) return false;
  return s.toUpperCase().includes('VOID');
}

function resolveCsvPath(envName, fallbackFileName) {
  const value = process.env[envName];
  if (value && String(value).trim()) {
    return path.resolve(value.trim());
  }
  return path.resolve(SOURCE_DIR, fallbackFileName);
}

async function main() {
  await fs.ensureDir(path.join(ROOT_DIR, 'data'));
  await fs.ensureDir(path.join(ROOT_DIR, 'downloads'));

  const filePaths = {
    workOrders: resolveCsvPath('WORK_ORDERS_CSV', 'Work Orders All.csv'),
    subWorkOrders: resolveCsvPath('SUB_WORK_ORDERS_CSV', 'sub work order data.csv'),
    parts: resolveCsvPath('PARTS_CSV', 'sub work order parts.csv'),
    nceVehicles: resolveCsvPath('NCE_VEHICLES_CSV', 'NCE Vehicle Listing.csv'),
  };

  console.log('[load:data] Source files:');
  for (const [label, filePath] of Object.entries(filePaths)) {
    console.log(`  - ${label}: ${filePath}`);
  }

  const nceVehicles = await loadNCEVehicles(filePaths.nceVehicles);
  const workOrders = await loadWorkOrders(filePaths.workOrders);
  const subWorkOrders = await loadSubWorkOrders(filePaths.subWorkOrders);
  const parts = await loadParts(filePaths.parts);

  const auditYearsBack = Number(process.env.NCE_AUDIT_YEARS_BACK || 2);

  const combined = {};
  /** Small map for downloadAttachments.js (avoids loading huge combined.json for asset id only) */
  const workOrderAssetIndex = {};
  let nceMatches = 0;
  let skipped = 0;
  let skippedOutsideAuditWindow = 0;
  let skippedVoided = 0;

  for (const wo of workOrders) {
    if (!wo.assetId || !nceVehicles.assetIdSet.has(wo.assetId)) {
      skipped += 1;
      continue;
    }

    if (isVoidedWorkOrder(wo.metadata)) {
      skipped += 1;
      skippedVoided += 1;
      continue;
    }

    if (!isInAuditYears(wo.metadata, auditYearsBack)) {
      skipped += 1;
      skippedOutsideAuditWindow += 1;
      continue;
    }

    nceMatches += 1;
    combined[wo.workOrderId] = {
      metadata: wo.metadata,
      jobs: [],
      parts: [],
    };
    if (wo.metadata && wo.metadata.assetId) {
      workOrderAssetIndex[wo.workOrderId] = String(wo.metadata.assetId).trim();
    }
  }

  let jobsAttached = 0;
  for (const job of subWorkOrders) {
    const bucket = combined[job.workOrderId];
    if (!bucket) continue;
    bucket.jobs.push(job);
    jobsAttached += 1;
  }

  let partsAttached = 0;
  for (const part of parts) {
    const bucket = combined[part.workOrderId];
    if (!bucket) continue;
    bucket.parts.push(part);
    partsAttached += 1;
  }

  const outputPath = path.join(ROOT_DIR, 'data', 'combined.json');
  await fs.writeJson(outputPath, combined, { spaces: 2 });

  const assetIndexPath = path.join(ROOT_DIR, 'data', 'work-order-asset-index.json');
  await fs.outputJson(assetIndexPath, workOrderAssetIndex);

  const rosterPath = path.join(ROOT_DIR, 'data', 'nce-audit-roster.xlsx');
  const rebuildRoster = process.env.NCE_REBUILD_AUDIT_ROSTER === '1';
  if (!(await fs.pathExists(rosterPath)) || rebuildRoster) {
    const rosterWb = buildRosterWorkbookFromCombined(combined);
    await rosterWb.xlsx.writeFile(rosterPath);
    console.log(
      `[load:data] Audit roster Excel: ${rosterPath} (${Object.keys(combined).length} rows — ELMS run reads & updates this file)`
    );
  } else {
    console.log(
      `[load:data] Keeping existing nce-audit-roster.xlsx (set NCE_REBUILD_AUDIT_ROSTER=1 to rebuild from CSV)`
    );
  }

  console.log('[load:data] Complete');
  console.log(`[load:data] Total work orders loaded: ${workOrders.length}`);
  console.log(
    `[load:data] NCE audit window: last ${auditYearsBack} year(s) (set NCE_AUDIT_YEARS_BACK=0 to disable)`
  );
  console.log(`[load:data] Total NCE matches in combined.json: ${nceMatches}`);
  console.log(
    `[load:data] Skipped (not NCE, voided, or outside audit window): ${skipped} (voided: ${skippedVoided}, outside window: ${skippedOutsideAuditWindow})`
  );
  console.log(`[load:data] Jobs attached: ${jobsAttached}`);
  console.log(`[load:data] Parts attached: ${partsAttached}`);
  console.log(`[load:data] Combined output: ${outputPath}`);
  console.log(
    `[load:data] WO→Asset index: ${assetIndexPath} (${Object.keys(workOrderAssetIndex).length} rows) — used by download script for folder names`
  );
}

main().catch((err) => {
  console.error('[load:data] Error:', err.message);
  process.exit(1);
});
