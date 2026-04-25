/**
 * ELMS attachment downloader — per work order, with run report + audit-sheet stub.
 *
 * Env:
 *   ELMS_URL
 *   ELMS_TEST_WORK_ORDER_ID — force ONE WO only (overrides combined.json — remove it to run the full queue)
 *   ELMS_WORK_ORDER_IDS — comma/space-separated IDs (batch)
 *   ELMS_WORK_ORDER_LIST_FILE — path to file with WO ids (whitespace/comma separated)
 *   SKIP_CAC_PROMPT — skip Enter after launch when profile is already logged in
 *   ELMS_CLOSE_BROWSER — set to 1 only if you want the script to close Chromium when finished.
 *     Default: browser stays open and the script waits forever so your CAC/PIN session is not torn down.
 *   ELMS_LOGOUT_ON_START — set to 1 to hit logout before login (frees stale server sessions / "max sessions").
 *   ELMS_LOGOUT_BEFORE_EXIT — set to 1 after the batch to log out and free your ELMS session slot.
 *   ELMS_LOGOUT_URL — optional full URL if your site uses a specific logout page (overrides path guesses).
 *   ELMS_SEARCH_PAGE_TIMEOUT_MS — max wait for Work Order search UI (default 60000).
 *   ELMS_SEARCH_FILTER_SELECTOR — optional Playwright/CSS locator for the Work Order *status* dropdown on Basic Search
 *     (use DevTools → Copy selector) if ELMS changes Kendo markup or default label (no longer "O - Open" / "All").
 *   ELMS_SKIP_WORK_ORDER_STATUS_FILTER=1 — skip setting status to All (only if your site does not need it).
 *   ELMS_PLAYWRIGHT_TRACE=1 — after the run, write data/playwright-traces/elms-<timestamp>.zip (view: npx playwright show-trace <path>).
 *   ELMS_SLOW_MO_MS — optional milliseconds between Playwright actions (e.g. 150) for debugging flaky UI.
 *   ELMS_KEEP_VIEWER_OPEN_ON_ERROR=1 — when attachment download automation fails, keep the viewer/tab open for manual inspection.
 *
 * Primary queue: data/nce-audit-roster.xlsx (full roster from npm run load:data).
 *   Override path: NCE_AUDIT_ROSTER_XLSX.
 *   Script reads rows where Audit_Status is Pending; after ELMS it sets Done/Error and saves the same file.
 *   Close the workbook in Excel while the script runs, or saves may fail.
 * Legacy queue: set ELMS_LEGACY_QUEUE=1 or if roster is missing — combined.json, then
 *   work-order-asset-index.json, then env IDs. There is no silent “random” default WO anymore:
 *   use ELMS_ALLOW_DEFAULT_TEST_WO=1 only if you intentionally want the placeholder WO 2025010200001.
 * Asset IDs: data/work-order-asset-index.json. Attachments: data/attachments/{assetId}/{workOrderId}/...
 * Also writes: work-order-attachment-report.{json,csv}, audit-sheet.json (JSON). Excel = roster only.
 *
 * Live run status (updated after each work order):
 *   data/download-run-progress.json — open and refresh in the editor
 *   data/download-run.log — append-only TSV; PowerShell: Get-Content -Path data/download-run.log -Wait
 */
require('dotenv').config({ quiet: true });

const path = require('path');
const fs = require('fs-extra');
const readline = require('readline');
const ExcelJS = require('exceljs');
const { chromium } = require('playwright');
const { normalizeWorkOrderId } = require('../services/dataLoader/normalizers');
const {
  loadRosterWorkbook,
  readHeaderMap,
  requiredColumnsPresent,
  listPendingRosterRows,
  applyElmsResultToRosterRow,
} = require('../services/auditRosterWorkbook');

const SELECTORS = {
  searchInput: 'input[name="workOrderSearch"]',
  searchSubmit: '#basic-search-criteria-panel-form-search-button',
  searchResultRow: 'table tbody tr',
  editButtonToolbar: '#workOrder-search-results-panel-grid-edit-button',

  attachmentsPanel: '#attachmentsPanel_Panel',
  viewAttachmentsButton: 'button:has-text("View Attachments")',

  attachmentLinks: 'a[href]',
  downloadButton: 'button:has-text("Download")',
};

function escapeRegExp(s) {
  return String(s).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

function getElmsOrigin() {
  try {
    return new URL(ELMS_URL).origin.toLowerCase();
  } catch {
    return 'https://prod.elms.dla.mil';
  }
}

function normalizeAllowedAttachmentUrl(raw, baseUrl) {
  try {
    const u = baseUrl ? new URL(raw, baseUrl) : new URL(raw);
    if (u.origin.toLowerCase() !== getElmsOrigin()) return null;
    if (
      !/\/mnu\/Pages\/Attachment\/WFGLX500(2AttachmentDetail|3GenerateImage|4AttachmentDetailController)\.aspx$/i.test(
        u.pathname
      )
    ) {
      return null;
    }
    return u.toString();
  } catch {
    return null;
  }
}

/** Kendo often keeps a hidden `workOrderSearch` input first in DOM; use the one that is actually visible. */
async function firstVisibleIn(locator) {
  const n = await locator.count();
  for (let i = 0; i < n; i += 1) {
    const el = locator.nth(i);
    if (await el.isVisible().catch(() => false)) return el;
  }
  return null;
}

const WORK_ORDER_SEARCH_INPUT_Q =
  'input[name="workOrderSearch"], input[id*="WorkOrderSearch" i], input[id*="workOrderSearch" i]';

async function isLikelyAssetField(input) {
  const meta = await input
    .evaluate((el) => {
      const label =
        el.labels && el.labels.length > 0
          ? Array.from(el.labels)
              .map((l) => l.textContent || '')
              .join(' ')
          : '';
      const describedById = el.getAttribute('aria-describedby') || '';
      const describedByText = describedById
        .split(/\s+/)
        .map((id) => document.getElementById(id)?.textContent || '')
        .join(' ');
      const joined = [
        el.getAttribute('name') || '',
        el.getAttribute('id') || '',
        el.getAttribute('aria-label') || '',
        el.getAttribute('placeholder') || '',
        label,
        describedByText,
      ]
        .join(' ')
        .replace(/\s+/g, ' ')
        .trim()
        .toLowerCase();
      return joined;
    })
    .catch(() => '');
  if (!meta) return false;
  return /\b(asset|asset\s*id|vehicle|registration)\b/i.test(meta);
}

async function resolveVisibleWorkOrderSearchInput(page, root) {
  const byName = page.locator(SELECTORS.searchInput);

  const firstVisibleNonAsset = async (locator) => {
    const n = await locator.count();
    for (let i = 0; i < n; i += 1) {
      const el = locator.nth(i);
      if (!(await el.isVisible().catch(() => false))) continue;
      if (await isLikelyAssetField(el)) continue;
      return el;
    }
    return null;
  };

  if (root) {
    const inside = await firstVisibleNonAsset(root.locator(WORK_ORDER_SEARCH_INPUT_Q));
    if (inside) return inside;
  }

  const formHint = page
    .locator('#basic-search-criteria-panel-form, form')
    .filter({ has: page.locator(SELECTORS.searchSubmit) });
  const inForm = await firstVisibleNonAsset(formHint.locator(WORK_ORDER_SEARCH_INPUT_Q));
  if (inForm) return inForm;

  const anyVis = await firstVisibleNonAsset(page.locator(WORK_ORDER_SEARCH_INPUT_Q));
  if (anyVis) return anyVis;

  const byNameNonAsset = await firstVisibleNonAsset(byName);
  if (byNameNonAsset) return byNameNonAsset;

  return byName.first();
}

async function resolveVisibleSearchSubmitButton(page, root) {
  const candidates = [
    root ? root.locator(SELECTORS.searchSubmit).first() : null,
    page.locator(SELECTORS.searchSubmit).first(),
    root ? root.getByRole('button', { name: /search/i }).first() : null,
    page.getByRole('button', { name: /search/i }).first(),
  ].filter(Boolean);

  for (const loc of candidates) {
    if (await loc.isVisible({ timeout: 1200 }).catch(() => false)) return loc;
  }
  return page.locator(SELECTORS.searchSubmit).first();
}

async function fillWorkOrderSearchInput(page, input, wo) {
  await input.scrollIntoViewIfNeeded().catch(() => {});
  await input.click({ timeout: 8000 });
  await input.clear().catch(async () => {});
  await input.press(process.platform === 'darwin' ? 'Meta+A' : 'Control+A');
  await input.press('Backspace');
  await input.fill('');
  await input.fill(wo);
  await input.dispatchEvent('input');

  let typed = (await input.inputValue().catch(() => '')).trim();
  if (normalizeWorkOrderId(typed) === normalizeWorkOrderId(wo)) return;

  await input.evaluate((el, v) => {
    el.value = v;
    el.dispatchEvent(new Event('input', { bubbles: true }));
    el.dispatchEvent(new Event('change', { bubbles: true }));
  }, wo);
  typed = (await input.inputValue().catch(() => '')).trim();
  if (normalizeWorkOrderId(typed) === normalizeWorkOrderId(wo)) return;

  await input.focus();
  await page.keyboard.press(process.platform === 'darwin' ? 'Meta+A' : 'Control+A');
  await page.keyboard.type(wo, { delay: 15 });
  typed = (await input.inputValue().catch(() => '')).trim();
  if (normalizeWorkOrderId(typed) !== normalizeWorkOrderId(wo)) {
    throw new Error(
      `Search box did not accept work order id (expected ${wo}, got "${typed}")`
    );
  }
}

/** ELMS often hides criteria until the Basic Search tab is active — `#basic-search-criteria-panel` stays missing otherwise. */
async function ensureBasicSearchTabActive(page) {
  const tab = page.getByRole('tab', { name: /basic\s*search/i });
  if ((await tab.count()) > 0) {
    try {
      await tab.first().click({ timeout: 6000 });
      await sleep(500);
    } catch {
      /* ignore */
    }
  }
  const link = page.getByRole('link', { name: /basic\s*search/i });
  if (await link.first().isVisible({ timeout: 600 }).catch(() => false)) {
    await link.first().click().catch(() => {});
    await sleep(500);
  }
}

/**
 * Container that holds `workOrderSearch` + search button — id differs by ELMS build / tab state.
 */
async function resolveBasicSearchCriteriaRoot(page) {
  await ensureBasicSearchTabActive(page);

  const tryRoot = async (loc) => {
    const l = loc.first();
    if (await l.isVisible({ timeout: 2500 }).catch(() => false)) return l;
    return null;
  };

  const idCandidates = [
    '#basic-search-criteria-panel',
    'div[id*="basic-search-criteria-panel" i]',
    '[id*="BasicSearchCriteria" i]',
    '[id*="basic-search-criteria" i]',
  ];
  for (const sel of idCandidates) {
    const r = await tryRoot(page.locator(sel));
    if (r) return r;
  }

  const byForm = page
    .locator('form')
    .filter({ has: page.locator(SELECTORS.searchInput) })
    .filter({ has: page.locator(SELECTORS.searchSubmit) });
  const rf = await tryRoot(byForm);
  if (rf) return rf;

  const activeStrip = page
    .locator('.k-tabstrip-content.k-content-active, .k-tabstrip-content.k-state-active')
    .filter({ has: page.locator(SELECTORS.searchInput) });
  const ra = await tryRoot(activeStrip);
  if (ra) return ra;

  return null;
}

/**
 * Clickable Work Order status control inside the resolved Basic Search root.
 */
async function basicSearchWorkOrderStatusDropdownClickable(page, root) {
  if (process.env.ELMS_SEARCH_FILTER_SELECTOR?.trim()) {
    return page.locator(process.env.ELMS_SEARCH_FILTER_SELECTOR.trim()).first();
  }

  if (!root) {
    return page.locator('span').filter({ hasText: 'Open' }).nth(1);
  }

  await root.scrollIntoViewIfNeeded().catch(() => {});

  const pickIfVisible = async (loc, t = 1800) => {
    if (await loc.first().isVisible({ timeout: t }).catch(() => false)) return loc.first();
    return null;
  };

  const panel = root;

  let n = await panel.locator('span.k-dropdown').count();
  if (n >= 2 && (await pickIfVisible(panel.locator('span.k-dropdown').nth(1), 1200))) {
    return panel.locator('span.k-dropdown').nth(1);
  }
  if (n === 1 && (await pickIfVisible(panel.locator('span.k-dropdown').first(), 1200))) {
    return panel.locator('span.k-dropdown').first();
  }

  n = await panel.locator('span.k-picker').count();
  if (n >= 2 && (await pickIfVisible(panel.locator('span.k-picker').nth(1), 1200))) {
    return panel.locator('span.k-picker').nth(1);
  }
  if (n === 1 && (await pickIfVisible(panel.locator('span.k-picker').first(), 1200))) {
    return panel.locator('span.k-picker').first();
  }

  const wrap = panel.locator('.k-dropdown-wrap').nth(1);
  if (await pickIfVisible(wrap, 1500)) return wrap;
  const wrap0 = panel.locator('.k-dropdown-wrap').first();
  if (await pickIfVisible(wrap0, 1500)) return wrap0;

  const openOrAll = panel.locator('span').filter({ hasText: /\b(Open|All)\b/i }).first();
  if (await pickIfVisible(openOrAll, 2000)) return openOrAll;

  console.warn(
    '[download] Basic Search: no status dropdown in criteria root — using legacy global span(Open).nth(1) (set ELMS_SEARCH_FILTER_SELECTOR if wrong)'
  );
  return page.locator('span').filter({ hasText: 'Open' }).nth(1);
}

/** True when the status field reads as All, not Open (scoped to criteria root). */
async function basicSearchWorkOrderStatusIsAll(page, root) {
  if (!root || !(await root.isVisible({ timeout: 800 }).catch(() => false))) return false;

  const inners = root.locator('.k-input-inner, span.k-input-value, span.k-input');
  const n = await inners.count();
  if (n === 0) return false;
  const idx = n >= 2 ? 1 : 0;
  const txt = ((await inners.nth(idx).innerText().catch(() => '')) || '')
    .replace(/\s+/g, ' ')
    .trim()
    .toLowerCase();
  if (!txt) return false;
  if (/\bopen\b/.test(txt)) return false;
  return /\ball\b/.test(txt);
}

async function pickWorkOrderStatusAllFromList(page) {
  const tryClick = async (locator, timeout = 1500) => {
    const el = locator.first();
    if (await el.isVisible({ timeout }).catch(() => false)) {
      await el.click();
      return true;
    }
    return false;
  };

  const listRoot = page.locator('.k-animation-container:visible').last();

  if (await tryClick(listRoot.getByRole('option', { name: /^a\s*-\s*all$/i }))) return true;
  if (await tryClick(listRoot.getByRole('option', { name: /^all$/i }))) return true;
  if (await tryClick(listRoot.locator('.k-list-item').filter({ hasText: /^a\s*-\s*all$/i })))
    return true;
  if (await tryClick(listRoot.locator('.k-list-item').filter({ hasText: /^all$/i }))) return true;

  if (await tryClick(page.locator('.k-list-container:visible .k-list-item').filter({ hasText: /\ball\b/i })))
    return true;

  if (await tryClick(page.getByRole('option', { name: /^a\s*-\s*all$/i }))) return true;
  if (await tryClick(page.getByRole('option', { name: /^all$/i }))) return true;

  const originalAll = page.getByText('All', { exact: true }).nth(5);
  if (await tryClick(originalAll, 2500)) return true;

  const fallbackAll = page.getByText('All', { exact: true }).last();
  if (await tryClick(fallbackAll, 2500)) return true;

  return false;
}

async function waitForSearchResultRowForWorkOrder(page, wo) {
  const wn = normalizeWorkOrderId(wo);
  const woReWord = new RegExp(`\\b${escapeRegExp(wn)}\\b`, 'i');
  const woReLoose = new RegExp(escapeRegExp(wn), 'i');
  const scopes = [
    page.locator('[id*="workOrder-search-results"]').first(),
    page.locator('#workOrder-search-results-panel-grid').first(),
    page.locator('.k-grid-content').first(),
    page.locator('body'),
  ];
  const rowLocators = (scope, re) =>
    scope
      .locator('table tbody tr, tbody tr, div[role="row"]')
      .filter({ hasText: re });

  const deadline = Date.now() + 35000;
  while (Date.now() < deadline) {
    for (const scope of scopes) {
      if (!(await scope.isVisible({ timeout: 400 }).catch(() => false))) {
        continue;
      }
      for (const re of [woReWord, woReLoose]) {
        const row = rowLocators(scope, re).first();
        if (await row.isVisible({ timeout: 600 }).catch(() => false)) {
          const txt = ((await row.innerText().catch(() => '')) || '').replace(/\D/g, '');
          if (txt.includes(wn.replace(/\D/g, ''))) return row;
        }
      }
    }
    await sleep(250);
  }
  throw new Error(
    `[download] No search result row containing work order ${wn} after search (wrong status filter, typo, or grid still loading)`
  );
}

async function waitForAttachmentDownloadControl(viewer, timeoutMs = 20000) {
  const deadline = Date.now() + timeoutMs;
  const candidates = [
    () =>
      viewer
        .frameLocator('frame[name="frmTop"]')
        .frameLocator('iframe')
        .locator('button:has-text("Download")')
        .first(),
    () =>
      viewer
        .frameLocator('frame[name="frmTop"]')
        .locator('button:has-text("Download"), input[value="Download"], a:has-text("Download")')
        .first(),
    () =>
      viewer
        .frameLocator('frame[name="frmTop"]')
        .locator(
          '[title*="download" i], [aria-label*="download" i], a[href*="download" i], a[onclick*="download" i], input[value*="download" i], .k-i-download, .fa-download'
        )
        .first(),
    () =>
      viewer.frameLocator('iframe').first().locator('button:has-text("Download")').first(),
    () =>
      viewer
        .frameLocator('iframe')
        .first()
        .locator(
          '[title*="download" i], [aria-label*="download" i], a[href*="download" i], a[onclick*="download" i], input[value*="download" i], .k-i-download, .fa-download'
        )
        .first(),
    () => viewer.locator('button:has-text("Download")').first(),
    () =>
      viewer
        .locator(
          '[title*="download" i], [aria-label*="download" i], a[href*="download" i], a[onclick*="download" i], input[value*="download" i], .k-i-download, .fa-download'
        )
        .first(),
    () => viewer.getByRole('button', { name: /download/i }).first(),
    () => viewer.getByRole('link', { name: /download/i }).first(),
  ];
  while (Date.now() < deadline) {
    for (const getLoc of candidates) {
      const loc = getLoc();
      if (await loc.isVisible({ timeout: 500 }).catch(() => false)) return loc;
    }
    await sleep(200);
  }
  return null;
}

function filenameFromResponseOrUrl(resp, url, fallback = 'attachment') {
  const cd = resp && resp.headers ? resp.headers()['content-disposition'] || '' : '';
  const m = /filename\*?=(?:UTF-8''|")?([^";\r\n]+)/i.exec(cd);
  if (m && m[1]) {
    try {
      return decodeURIComponent(m[1].replace(/^"+|"+$/g, '').trim());
    } catch {
      return m[1].replace(/^"+|"+$/g, '').trim();
    }
  }
  try {
    const u = new URL(url);
    const base = decodeURIComponent((u.pathname || '').split('/').pop() || '').trim();
    if (base) return base;
  } catch {
    // ignore
  }
  return fallback;
}

async function collectDownloadUrlCandidates(viewer) {
  const out = [];
  const addExtractedAttachmentUrls = (raw) => {
    const s = String(raw || '').trim();
    if (!s) return;
    const hits = s.match(
      /(https?:\/\/[^\s"'<>]+|(?:\/)?mnu\/Pages\/Attachment\/WFGLX500[234][^"'<>\s)]*)/gi
    );
    if (!hits) return;
    for (const h of hits) {
      const cleaned = String(h).replace(/^['"(]+|['")]+$/g, '').trim();
      if (!cleaned) continue;
      const allowed = normalizeAllowedAttachmentUrl(cleaned, viewer.url());
      if (allowed) out.push(allowed);
    }
  };
  const tryAdd = (raw) => {
    const s = String(raw || '').trim();
    if (!s || /^about:blank$/i.test(s)) return;
    if (/^javascript:/i.test(s)) {
      // ELMS frequently wraps attachment URLs in javascript: handlers.
      addExtractedAttachmentUrls(s);
      return;
    }
    const allowed = normalizeAllowedAttachmentUrl(s, viewer.url());
    if (allowed) out.push(allowed);
  };

  tryAdd(viewer.url());
  for (const f of viewer.frames()) {
    tryAdd(f.url());
    try {
      const urls = await f
        .locator('a[href], iframe[src], frame[src], embed[src], object[data], img[src]')
        .evaluateAll((els) =>
          els
            .map((el) => el.getAttribute('href') || el.getAttribute('src') || el.getAttribute('data'))
            .filter(Boolean)
        );
      urls.forEach(tryAdd);
      urls.forEach(addExtractedAttachmentUrls);
    } catch {
      // cross-frame / detached frame, ignore
    }
  }

  const ranked = Array.from(new Set(out)).sort((a, b) => {
    const score = (u) => {
      const t = u.toLowerCase();
      let s = 0;
      if (/download|attachment|file/.test(t)) s += 4;
      if (/\.pdf(\?|$)|\.tif(f)?(\?|$)|\.png(\?|$)|\.jpe?g(\?|$)/.test(t)) s += 3;
      if (/wfglx|mnuattachment|viewer/.test(t)) s += 1;
      return s;
    };
    return score(b) - score(a);
  });
  return ranked;
}

async function describeViewerControls(viewer) {
  const lines = [];
  for (const f of viewer.frames()) {
    try {
      const info = await f
        .locator(
          'button, a[href], input[type="button"], input[type="submit"], [title], [aria-label], .k-i-download, .fa-download'
        )
        .evaluateAll((els) =>
          els.slice(0, 40).map((el) => {
            const txt = (el.textContent || '').replace(/\s+/g, ' ').trim();
            const title = el.getAttribute('title') || '';
            const aria = el.getAttribute('aria-label') || '';
            const val = el.getAttribute('value') || '';
            const href = el.getAttribute('href') || '';
            const cls = el.getAttribute('class') || '';
            return [txt, title, aria, val, href, cls].filter(Boolean).join(' | ');
          })
        );
      const compact = info.filter(Boolean).slice(0, 12);
      lines.push(`[frame] ${f.url()}`);
      compact.forEach((x) => lines.push(`  - ${x}`));
    } catch {
      // ignore detached/cross-frame issues
    }
  }
  return lines.slice(0, 80);
}

function extractLikelyFileUrlsFromText(raw, baseUrl) {
  const out = [];
  const text = String(raw || '');
  const pushUrl = (u) => {
    const allowed = normalizeAllowedAttachmentUrl(String(u || '').trim(), baseUrl);
    if (allowed) out.push(allowed);
  };

  const patterns = [
    /https?:\/\/[^\s"'<>]+/gi,
    /(?:src|href)\s*=\s*["']([^"']+)["']/gi,
    /["']((?:\/|\.\/|\.\.\/)[^"']+\.(?:aspx|pdf|png|jpe?g|tif|tiff|gif)(?:\?[^"']*)?)["']/gi,
  ];
  for (const re of patterns) {
    let m;
    while ((m = re.exec(text))) {
      pushUrl(m[1] || m[0]);
    }
  }
  return Array.from(new Set(out));
}

function bufferLooksLikeHtml(body) {
  if (!body || body.length < 16) return false;
  const head = body
    .subarray(0, Math.min(body.length, 700))
    .toString('utf8')
    .replace(/\0/g, '')
    .toLowerCase();
  return (
    /<!doctype html|<html|<head|<body|<iframe|<script|chrome-extension:\/\/mhjfbmdgcfjbbpaeojofohoefgiehjai/.test(
      head
    )
  );
}

function inferAttachmentExt(ct, body, url = '') {
  if (!body || body.length < 4) return null;
  const b = body;
  const u = String(url || '').toLowerCase();

  if (b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46) return '.pdf'; // %PDF
  if (
    b[0] === 0x89 &&
    b[1] === 0x50 &&
    b[2] === 0x4e &&
    b[3] === 0x47 &&
    b[4] === 0x0d &&
    b[5] === 0x0a &&
    b[6] === 0x1a &&
    b[7] === 0x0a
  )
    return '.png';
  if (b[0] === 0xff && b[1] === 0xd8 && b[2] === 0xff) return '.jpg';
  if (b[0] === 0x47 && b[1] === 0x49 && b[2] === 0x46 && b[3] === 0x38) return '.gif'; // GIF8
  if (
    (b[0] === 0x49 && b[1] === 0x49 && b[2] === 0x2a && b[3] === 0x00) ||
    (b[0] === 0x4d && b[1] === 0x4d && b[2] === 0x00 && b[3] === 0x2a)
  )
    return '.tif';
  if (b[0] === 0x42 && b[1] === 0x4d) return '.bmp'; // BM

  if (ct.includes('application/pdf')) return '.pdf';
  if (ct.includes('image/png')) return '.png';
  if (ct.includes('image/jpeg')) return '.jpg';
  if (ct.includes('image/gif')) return '.gif';
  if (ct.includes('image/tiff')) return '.tif';
  if (ct.includes('image/bmp')) return '.bmp';
  if (/wfglx5003generateimage\.aspx/.test(u) && ct.includes('image/')) return '.png';

  return null;
}

function normalizeAttachmentFileName(name, inferredExt, fallbackBase) {
  let out = String(name || '').trim();
  if (!out) out = fallbackBase;
  // ELMS endpoint names (WFGLX500*.aspx) are transport URLs, not document names.
  if (/^WFGLX500[234]/i.test(out)) {
    out = fallbackBase;
  }
  if (inferredExt) {
    if (/\.(aspx|ashx|php|jsp|bin)$/i.test(out)) {
      out = out.replace(/\.[^.]+$/i, inferredExt);
    } else if (!/\.[a-z0-9]{2,5}$/i.test(out)) {
      out += inferredExt;
    }
  }
  return out.replace(/[\\/:*?"<>|]+/g, '_');
}

async function ensureUniqueAttachmentFileName(dir, fileName, index) {
  const base = String(fileName || '').trim() || `attachment_${index}`;
  const m = /^(.*?)(\.[a-z0-9]{2,5})$/i.exec(base);
  const stem = m ? m[1] : base;
  const ext = m ? m[2] : '';
  let candidate = base;
  let n = 0;
  while (await fs.pathExists(path.join(dir, candidate))) {
    n += 1;
    const suffix = n === 1 ? `_n${index}` : `_n${index}_${n}`;
    candidate = `${stem}${suffix}${ext}`;
  }
  return candidate;
}

function parseAttachmentDisplayNameFromDetailHtml(html) {
  const s = String(html || '');
  const decode = (v) =>
    String(v || '')
      .replace(/&nbsp;/gi, ' ')
      .replace(/&amp;/gi, '&')
      .replace(/&lt;/gi, '<')
      .replace(/&gt;/gi, '>')
      .replace(/&#39;/g, "'")
      .replace(/&quot;/gi, '"')
      .replace(/\s+/g, ' ')
      .trim();

  const picks = [
    /id\s*=\s*["']lblImageName["'][^>]*>\s*([^<]+?)\s*</i,
    /getElementById\(\s*["']lblImageName["']\s*\)\.(?:innerHTML|textContent|innerText)\s*=\s*["']([^"']+)["']/i,
    /Viewing image:\s*\d+\s*of\s*\d+\s*([^\r\n<]+)/i,
  ];
  for (const re of picks) {
    const m = re.exec(s);
    if (!m || !m[1]) continue;
    const name = decode(m[1]);
    if (!name) continue;
    // avoid grabbing whole descriptive lines; prefer concise attachment labels.
    if (name.length > 80) continue;
    return name;
  }
  return '';
}

async function fetchTextViaPage(page, url) {
  return page
    .evaluate(async (u) => {
      const r = await fetch(u, { credentials: 'include' });
      const ct = (r.headers.get('content-type') || '').toLowerCase();
      const txt = await r.text().catch(() => '');
      return {
        ok: r.ok,
        status: r.status,
        contentType: ct,
        text: txt,
      };
    }, url)
    .catch(() => ({ ok: false, status: 0, contentType: '', text: '' }));
}

async function tryDirectAttachmentDownload(context, viewer, dir, fileIdx, workOrderId) {
  let urls = await collectDownloadUrlCandidates(viewer);
  // ELMS WFGLX viewer often exposes the actual binary through GenerateImage endpoint.
  // Prioritize those URLs so we can save files even when the UI has no Download button.
  const genImageUrls = urls.filter((u) => /WFGLX5003GenerateImage\.aspx/i.test(u));
  if (genImageUrls.length) {
    urls = [...genImageUrls, ...urls];
  }
  const navPage = await context.newPage();
  try {
    await navPage.goto(viewer.url(), { waitUntil: 'domcontentloaded', timeout: 30000 }).catch(() => {});
    return await tryDownloadFromUrlQueueViaPage(navPage, urls, dir, fileIdx, workOrderId);
  } finally {
    await navPage.close().catch(() => {});
  }
}

async function tryDownloadFromUrlQueueViaPage(page, urls, dir, fileIdx, workOrderId, preferredBaseName = '') {
  const queue = [...urls];
  const seen = new Set();
  while (queue.length > 0) {
    const u = queue.shift();
    if (!u || seen.has(u)) continue;
    seen.add(u);
    try {
      const fetched = await page
        .evaluate(async (url) => {
          const r = await fetch(url, { credentials: 'include' });
          const ct = (r.headers.get('content-type') || '').toLowerCase();
          const cd = r.headers.get('content-disposition') || '';
          if (!r.ok) {
            return { ok: false, status: r.status, contentType: ct, contentDisposition: cd };
          }
          if (/text\/html|application\/json|text\/plain/.test(ct)) {
            const text = await r.text().catch(() => '');
            return {
              ok: true,
              contentType: ct,
              contentDisposition: cd,
              isText: true,
              text,
            };
          }
          const ab = await r.arrayBuffer();
          const bytes = new Uint8Array(ab);
          const chunk = 0x8000;
          let binary = '';
          for (let i = 0; i < bytes.length; i += chunk) {
            binary += String.fromCharCode(...bytes.subarray(i, i + chunk));
          }
          return {
            ok: true,
            contentType: ct,
            contentDisposition: cd,
            isText: false,
            base64: btoa(binary),
          };
        }, u)
        .catch(() => null);
      if (!fetched || !fetched.ok) continue;

      const ct = String(fetched.contentType || '').toLowerCase();
      if (fetched.isText) {
        const nested = extractLikelyFileUrlsFromText(fetched.text || '', u);
        nested.forEach((n) => {
          if (!seen.has(n)) queue.push(n);
        });
        continue;
      }
      if (/javascript|text\/css/.test(ct)) continue;

      const body = Buffer.from(String(fetched.base64 || ''), 'base64');
      if (!body || body.length < 128) continue;
      if (bufferLooksLikeHtml(body)) continue;
      const inferredExt = inferAttachmentExt(ct, body, u);
      if (!inferredExt) continue;

      let name = filenameFromResponseOrUrl(
        {
          headers: () => ({
            'content-disposition': fetched.contentDisposition || '',
            'content-type': ct,
          }),
        },
        u,
        preferredBaseName || `wo-${workOrderId}-attachment-${fileIdx}`
      );
      const safeName = normalizeAttachmentFileName(
        name,
        inferredExt,
        preferredBaseName || `wo-${workOrderId}-attachment-${fileIdx}`
      );
      const uniqueName = await ensureUniqueAttachmentFileName(dir, safeName, fileIdx);
      const full = path.join(dir, uniqueName);
      await fs.writeFile(full, body);
      return uniqueName;
    } catch {
      // try next candidate URL
    }
  }
  const sample = urls.slice(0, 6).join(' | ');
  if (sample) {
    console.warn(`[download] ${workOrderId}: page-nav fallback candidates (top): ${sample}`);
  }
  return null;
}

async function tryDownloadFromUrlQueue(context, urls, dir, fileIdx, workOrderId, preferredBaseName = '') {
  const queue = [...urls];
  const seen = new Set();
  while (queue.length > 0) {
    const u = queue.shift();
    if (!u || seen.has(u)) continue;
    seen.add(u);
    try {
      const resp = await context.request.get(u, { timeout: 45000 });
      if (!resp.ok()) continue;
      const ct = (resp.headers()['content-type'] || '').toLowerCase();

      // Controller responses are often JSON/HTML wrappers; mine nested URLs and keep going.
      if (/text\/html|application\/json|text\/plain/.test(ct)) {
        const txt = await resp.text().catch(() => '');
        const nested = extractLikelyFileUrlsFromText(txt, u);
        nested.forEach((n) => {
          if (!seen.has(n)) queue.push(n);
        });
        continue;
      }
      // Skip obvious viewer chrome assets.
      if (/javascript|text\/css/.test(ct)) continue;

      const body = await resp.body();
      if (!body || body.length < 128) continue;
      if (bufferLooksLikeHtml(body)) continue;
      const inferredExt = inferAttachmentExt(ct, body, u);
      if (!inferredExt) continue;

      let name = filenameFromResponseOrUrl(
        resp,
        u,
        preferredBaseName || `wo-${workOrderId}-attachment-${fileIdx}`
      );
      const safeName = normalizeAttachmentFileName(
        name,
        inferredExt,
        preferredBaseName || `wo-${workOrderId}-attachment-${fileIdx}`
      );
      const uniqueName = await ensureUniqueAttachmentFileName(dir, safeName, fileIdx);
      const full = path.join(dir, uniqueName);
      await fs.writeFile(full, body);
      return uniqueName;
    } catch {
      // try next candidate URL
    }
  }
  const sample = urls.slice(0, 6).join(' | ');
  if (sample) {
    console.warn(`[download] ${workOrderId}: direct URL fallback candidates (top): ${sample}`);
  }
  return null;
}

function buildAttachmentIndexUrlsFromListUrl(listUrl, index) {
  let base = `${getElmsOrigin()}/mnu/Pages/Attachment/`;
  try {
    const u = new URL(listUrl);
    base = `${u.origin}/mnu/Pages/Attachment/`;
  } catch {
    // keep default
  }
  return [
    new URL(`WFGLX5002AttachmentDetail.aspx?n=${index}&m=n`, base).toString(),
    new URL(`WFGLX5003GenerateImage.aspx?n=${index}`, base).toString(),
    new URL(`WFGLX5004AttachmentDetailController.aspx?n=${index}&m=n`, base).toString(),
  ];
}

async function trySequentialAttachmentIndexDownloads(context, popup, dir, workOrderId, expectedCount) {
  const maxAttempts = Math.max(Number(process.env.ELMS_ATTACHMENT_MAX_N) || 40, 1);
  const downloaded = [];
  const navPage = await context.newPage();
  try {
    await navPage.goto(popup.url(), { waitUntil: 'domcontentloaded', timeout: 30000 }).catch(() => {});

    for (let idx = 0; idx < maxAttempts; idx += 1) {
      const urls = buildAttachmentIndexUrlsFromListUrl(popup.url(), idx);
      const detailResp = await navPage.goto(urls[0], {
        waitUntil: 'domcontentloaded',
        timeout: 45000,
      }).catch(() => null);
      // Stop when ELMS indicates there are no more attachment indexes.
      if (!detailResp || !detailResp.ok()) {
        const status = detailResp ? detailResp.status() : 0;
        if (idx === 0) {
          console.warn(
            `[download] ${workOrderId}: index URL n=0 failed (${status || 'no-status'})`
          );
        }
        break;
      }

      // Prefer the rendered DOM label (what users see in the viewer).
      let displayName = await navPage
        .evaluate(() => {
          const el = document.getElementById('lblImageName');
          return (el && el.textContent ? el.textContent : '').trim();
        })
        .catch(() => '');
      if (!displayName) {
        const detailHtml = await navPage.content().catch(() => '');
        displayName = parseAttachmentDisplayNameFromDetailHtml(detailHtml);
      }
      if (!displayName) {
        // Some ELMS variants expose the display label in the controller payload/footer text.
        const ctrl = await fetchTextViaPage(navPage, urls[2]);
        if (ctrl && ctrl.ok && ctrl.text) {
          displayName = parseAttachmentDisplayNameFromDetailHtml(ctrl.text);
        }
      }
      const preferredBaseName = displayName || `attachment_${idx + 1}`;

      const fileName = await tryDownloadFromUrlQueueViaPage(
        navPage,
        urls,
        dir,
        idx + 1,
        workOrderId,
        preferredBaseName
      );
      if (fileName) {
        downloaded.push(fileName);
        console.log(`[download] ${workOrderId}: downloaded ${fileName} via index URL n=${idx}`);
        continue;
      }
      if (idx + 1 >= (Number(expectedCount) || 0) && Number(expectedCount) > 0) {
        break;
      }
    }
  } finally {
    await navPage.close().catch(() => {});
  }
  return downloaded;
}

async function tryKeyboardSaveDownload(viewer, dir, fileIdx, workOrderId) {
  const downloadPromise = viewer
    .waitForEvent('download', { timeout: 12000 })
    .catch(() => null);
  await viewer.keyboard.press('Control+S').catch(() => {});
  const dl = await downloadPromise;
  if (!dl) return null;
  const suggested = dl.suggestedFilename() || `wo-${workOrderId}-attachment-${fileIdx}.pdf`;
  const safeName = suggested.replace(/[\\/:*?"<>|]+/g, '_');
  await dl.saveAs(path.join(dir, safeName));
  return safeName;
}

async function waitForAttachmentNextControl(viewer, timeoutMs = 12000) {
  const frmBottom = viewer.frameLocator('frame[name="frmBottom"]');
  const deadline = Date.now() + timeoutMs;
  const candidates = [
    () => frmBottom.getByRole('button', { name: '>', exact: true }),
    () => frmBottom.locator('button, input[type="button"]').filter({ hasText: /^>$/ }),
    () => frmBottom.locator('button, input[type="button"]').filter({ hasText: /^›$/ }),
    () => frmBottom.locator('[title*="next" i], [aria-label*="next" i]'),
  ];
  while (Date.now() < deadline) {
    for (const getLoc of candidates) {
      const loc = getLoc().first();
      if (await loc.isVisible({ timeout: 400 }).catch(() => false)) return loc;
    }
    await sleep(200);
  }
  return null;
}

const DATA_DIR = path.join(__dirname, '..', 'data');
/** ELMS files: data/attachments/{assetId}/{workOrderId}/file.pdf */
const ATTACHMENTS_ROOT = path.join(DATA_DIR, 'attachments');
const PROFILE_DIR = path.join(__dirname, '..', '.playwright-elms-profile');
const REPORT_JSON = path.join(DATA_DIR, 'work-order-attachment-report.json');
const REPORT_CSV = path.join(DATA_DIR, 'work-order-attachment-report.csv');
const REPORT_XLSX = path.join(DATA_DIR, 'work-order-attachment-report.xlsx');
/** Master audit workbook: built by load:data, updated row-by-row by this script */
const AUDIT_ROSTER_XLSX = path.join(DATA_DIR, 'nce-audit-roster.xlsx');
/** Merge-friendly audit file; extend `inspection` when you add compliance checks */
const AUDIT_SHEET_JSON = path.join(DATA_DIR, 'audit-sheet.json');
/** Rewritten after each work order so you can refresh and see progress */
const RUN_PROGRESS_JSON = path.join(DATA_DIR, 'download-run-progress.json');
const RUN_PROGRESS_LOG = path.join(DATA_DIR, 'download-run.log');
const ASSET_INDEX_JSON = path.join(DATA_DIR, 'work-order-asset-index.json');

const ELMS_URL = process.env.ELMS_URL || 'https://prod.elms.dla.mil/';
const DEFAULT_TEST_WORK_ORDER_ID = '2025010200001';
const KEEP_VIEWER_OPEN_ON_ERROR = process.env.ELMS_KEEP_VIEWER_OPEN_ON_ERROR === '1';

/** One warning per WO when combined.json has no row (avoids spam in long runs) */
const warnedWorkOrderNotInCombined = new Set();

/** Set after first successful Basic Search "status → All"; later searches skip dropdown if still All */
let workOrderStatusFilterInitialized = false;

function ask(prompt) {
  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });
  return new Promise((res) =>
    rl.question(prompt, () => {
      rl.close();
      res();
    })
  );
}

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

async function startElmsTraceIfEnabled(context) {
  if (process.env.ELMS_PLAYWRIGHT_TRACE !== '1') return false;
  const dir = path.join(DATA_DIR, 'playwright-traces');
  await fs.ensureDir(dir);
  await context.tracing.start({ screenshots: true, snapshots: true });
  console.log(
    `[download] ELMS_PLAYWRIGHT_TRACE=1 — tracing to data/playwright-traces/elms-<timestamp>.zip when the run finishes`
  );
  return true;
}

async function stopElmsTraceIfStarted(context, started) {
  if (!started || !context) return;
  const stamp = new Date().toISOString().replace(/[:.]/g, '-');
  const out = path.join(DATA_DIR, 'playwright-traces', `elms-${stamp}.zip`);
  try {
    await context.tracing.stop({ path: out });
    console.log(`[download] Playwright trace: ${out}`);
    console.log(`[download] View trace: npx playwright show-trace "${out}"`);
  } catch (e) {
    console.warn(`[download] Could not write Playwright trace: ${e.message || e}`);
  }
}

function launchPersistentContextOptions() {
  const slow = Number(process.env.ELMS_SLOW_MO_MS);
  const opts = {
    headless: false,
    acceptDownloads: true,
  };
  if (Number.isFinite(slow) && slow > 0) {
    opts.slowMo = slow;
    console.log(`[download] ELMS_SLOW_MO_MS=${slow} — slowMo enabled`);
  }
  return opts;
}

function searchPanelTimeoutMs() {
  const n = Number(process.env.ELMS_SEARCH_PAGE_TIMEOUT_MS);
  return Number.isFinite(n) && n > 0 ? n : 60000;
}

/**
 * Best-effort ELMS server logout so session slots are released ("maximum sessions" errors).
 * The script does not log you out unless you set ELMS_LOGOUT_* env vars.
 */
async function releaseElmsServerSession(page, baseUrl) {
  const explicit = process.env.ELMS_LOGOUT_URL?.trim();
  if (explicit) {
    try {
      console.log('[download] Logout: ELMS_LOGOUT_URL');
      await page.goto(explicit, { waitUntil: 'domcontentloaded', timeout: 30000 });
      await sleep(2000);
      return;
    } catch (e) {
      console.warn(`[download] ELMS_LOGOUT_URL failed: ${e.message}`);
    }
  }

  let origin;
  try {
    origin = new URL(baseUrl).origin;
  } catch {
    console.warn('[download] Logout skipped: invalid ELMS_URL');
    return;
  }

  const paths = ['/logout', '/Logout', '/logoff', '/Logoff', '/Account/Logout', '/signout'];
  for (const p of paths) {
    try {
      await page.goto(`${origin}${p}`, { waitUntil: 'domcontentloaded', timeout: 15000 });
      await sleep(1200);
    } catch {
      //
    }
  }

  for (const pat of [/log\s*out/i, /sign\s*out/i, /log\s*off/i]) {
    try {
      const link = page.getByRole('link', { name: pat }).first();
      if (await link.isVisible({ timeout: 1000 }).catch(() => false)) {
        await link.click({ timeout: 8000 });
        await sleep(1500);
        console.log('[download] Logout: clicked a sign-out link');
        return;
      }
    } catch {
      //
    }
    try {
      const btn = page.getByRole('button', { name: pat }).first();
      if (await btn.isVisible({ timeout: 1000 }).catch(() => false)) {
        await btn.click({ timeout: 8000 });
        await sleep(1500);
        console.log('[download] Logout: clicked a sign-out button');
        return;
      }
    } catch {
      //
    }
  }
}

function sanitizePathSegment(id) {
  const s = String(id == null ? '' : id).trim() || 'UNKNOWN_ASSET';
  return s.replace(/[\\/:*?"<>|]+/g, '_').slice(0, 120);
}

function workOrderLookupKey(wo) {
  return normalizeWorkOrderId(String(wo == null ? '' : wo));
}

function normalizeWorkOrderList(ids) {
  const out = [];
  const seen = new Set();
  for (const id of ids) {
    const k = workOrderLookupKey(id);
    if (!k || seen.has(k)) continue;
    seen.add(k);
    out.push(k);
  }
  return out;
}

function loadWorkOrderAssetIndex() {
  try {
    if (!fs.pathExistsSync(ASSET_INDEX_JSON)) return {};
    const idx = fs.readJsonSync(ASSET_INDEX_JSON);
    const n = Object.keys(idx || {}).length;
    if (n > 0) {
      console.log(`[download] Using work-order-asset-index.json (${n} work orders) for folder Asset IDs`);
    }
    return idx && typeof idx === 'object' ? idx : {};
  } catch (e) {
    console.warn(`[download] Could not read work-order-asset-index.json: ${e.message}`);
    return {};
  }
}

function assetIdForWorkOrder(wo, combinedByWo, assetIndex) {
  const key = workOrderLookupKey(wo);
  if (!key) return '';

  if (assetIndex && typeof assetIndex === 'object') {
    const fromIdx = assetIndex[key];
    if (fromIdx) return String(fromIdx).trim();
  }

  if (!combinedByWo || typeof combinedByWo !== 'object') {
    combinedByWo = {};
  }

  const row = combinedByWo[key];
  if (!row) {
    if (!warnedWorkOrderNotInCombined.has(key)) {
      warnedWorkOrderNotInCombined.add(key);
      const nk = Object.keys(combinedByWo).length;
      console.warn(
        nk === 0
          ? `[download] WO ${key}: not in work-order-asset-index.json and combined.json not loaded — run: npm run load:data`
          : `[download] WO ${key} not in combined.json export — run: npm run load:data. Folder uses UNKNOWN_ASSET.`
      );
    }
    return '';
  }

  const metaAid = row.metadata && row.metadata.assetId;
  if (metaAid) return String(metaAid).trim();

  const j0 = row.jobs && row.jobs[0];
  if (j0 && j0.assetId) return String(j0.assetId).trim();

  const p0 = row.parts && row.parts[0];
  if (p0 && p0.assetId) return String(p0.assetId).trim();

  return '';
}

// 🔧 FIX: ensure UNKNOWN_ASSET is consistent (not UNDOWN_ASSET nonsense)
function normalizeAssetIdForFolder(assetId) {
  const clean = String(assetId || '').trim();
  return clean.length ? clean : 'UNKNOWN_ASSET';
}

function attachmentFolderRelative(wo, assetId) {
  const safe = sanitizePathSegment(normalizeAssetIdForFolder(assetId));
  const woKey = workOrderLookupKey(wo) || String(wo == null ? '' : wo).trim();
  return path.join('attachments', safe, woKey).replace(/\\/g, '/');
}

/** For startup logging only */
function workOrderQueueSourceLabel() {
  if (process.env.ELMS_WORK_ORDER_LIST_FILE?.trim()) {
    return `file ${process.env.ELMS_WORK_ORDER_LIST_FILE.trim()}`;
  }
  if (process.env.ELMS_WORK_ORDER_IDS?.trim()) {
    return 'ELMS_WORK_ORDER_IDS';
  }
  if (process.env.ELMS_TEST_WORK_ORDER_ID?.trim()) {
    return 'ELMS_TEST_WORK_ORDER_ID (single — unset this to use all IDs from data/combined.json)';
  }
  if (fs.pathExistsSync(path.join(DATA_DIR, 'combined.json'))) {
    return 'data/combined.json (or fallback index)';
  }
  if (fs.pathExistsSync(ASSET_INDEX_JSON)) {
    return 'data/work-order-asset-index.json (combined.json missing)';
  }
  return 'none — configure queue (see error on startup)';
}

function workOrderIdsFromAssetIndexFile() {
  if (!fs.pathExistsSync(ASSET_INDEX_JSON)) return null;
  try {
    const idx = fs.readJsonSync(ASSET_INDEX_JSON);
    if (!idx || typeof idx !== 'object') return null;
    const ids = normalizeWorkOrderList(Object.keys(idx).sort());
    return ids.length > 0 ? ids : null;
  } catch (e) {
    console.warn(`[download] Could not read work-order-asset-index.json for queue: ${e.message}`);
    return null;
  }
}

function parseWorkOrderIds() {
  const listFile = process.env.ELMS_WORK_ORDER_LIST_FILE?.trim();
  if (listFile) {
    const listPath = path.isAbsolute(listFile)
      ? listFile
      : path.join(process.cwd(), listFile);
    const raw = fs.readFileSync(listPath, 'utf8');
    return normalizeWorkOrderList(
      raw.split(/[\s,;\n\r]+/).map((s) => s.trim())
    );
  }
  const multi = process.env.ELMS_WORK_ORDER_IDS?.trim();
  if (multi) {
    return normalizeWorkOrderList(multi.split(/[\s,;]+/).map((s) => s.trim()));
  }

  const single = process.env.ELMS_TEST_WORK_ORDER_ID?.trim();
  if (single) {
    return normalizeWorkOrderList([single]);
  }

  const combinedPath = path.join(DATA_DIR, 'combined.json');
  if (fs.pathExistsSync(combinedPath)) {
    try {
      const combined = fs.readJsonSync(combinedPath);
      const rawKeys = Object.keys(combined || {}).sort();
      const ids = normalizeWorkOrderList(rawKeys);
      if (ids.length > 0) {
        console.log(
          `[download] ${ids.length} work order(s) from data/combined.json (NCE scope from load:data)`
        );
        return ids;
      }
      console.warn(
        `[download] combined.json exists but produced 0 work order IDs after normalization (${rawKeys.length} raw keys)`
      );
    } catch (e) {
      console.warn(`[download] Could not read data/combined.json: ${e.message}`);
    }
  } else {
    console.warn('[download] data/combined.json not found — run: npm run load:data');
  }

  const fromIndex = workOrderIdsFromAssetIndexFile();
  if (fromIndex) {
    console.log(
      `[download] ${fromIndex.length} work order(s) from work-order-asset-index.json (combined.json missing or unusable)`
    );
    return fromIndex;
  }

  if (process.env.ELMS_ALLOW_DEFAULT_TEST_WO === '1') {
    console.warn(
      `[download] ELMS_ALLOW_DEFAULT_TEST_WO=1 — using placeholder WO ${DEFAULT_TEST_WORK_ORDER_ID} (not from your export)`
    );
    return normalizeWorkOrderList([DEFAULT_TEST_WORK_ORDER_ID]);
  }

  throw new Error(
    '[download] No work order queue. Do one of:\n' +
      '  • npm run load:data — writes data/combined.json and data/nce-audit-roster.xlsx\n' +
      '  • Set ELMS_WORK_ORDER_IDS, ELMS_WORK_ORDER_LIST_FILE, or ELMS_TEST_WORK_ORDER_ID\n' +
      `  • Ad-hoc only: ELMS_ALLOW_DEFAULT_TEST_WO=1 (uses ${DEFAULT_TEST_WORK_ORDER_ID})`
  );
}

function csvEscape(s) {
  if (s == null) return '';
  const t = String(s);
  if (/[",\n\r]/.test(t)) return `"${t.replace(/"/g, '""')}"`;
  return t;
}

async function writeRunProgress(report, queue, options = {}) {
  const { status = 'running', currentId = null } = options;
  const payload = {
    lastUpdated: new Date().toISOString(),
    status,
    totalQueued: queue.length,
    completedCount: report.entries.length,
    currentWorkOrderId: currentId,
    entries: report.entries,
  };
  const attempts = [0, 200, 500];
  let lastErr;
  for (const waitMs of attempts) {
    try {
      if (waitMs) await sleep(waitMs);
      await fs.writeJson(RUN_PROGRESS_JSON, payload, { spaces: 2 });
      return;
    } catch (e) {
      lastErr = e;
      const msg = String(e && e.message ? e.message : e).toLowerCase();
      if (!/unknown|busy|eperm|eacces|ebusy/.test(msg)) break;
    }
  }
  throw lastErr;
}

async function appendProgressLog(entry) {
  const note = (entry.note || '').replace(/\s+/g, ' ').slice(0, 200);
  const line = `${new Date().toISOString()}\t${entry.workOrderId}\t${entry.outcome}\t${note}\n`;
  const attempts = [0, 100, 250];
  let lastErr;
  for (const waitMs of attempts) {
    try {
      if (waitMs) await sleep(waitMs);
      await fs.appendFile(RUN_PROGRESS_LOG, line, 'utf8');
      return;
    } catch (e) {
      lastErr = e;
      const msg = String(e && e.message ? e.message : e).toLowerCase();
      if (!/unknown|busy|eperm|eacces|ebusy/.test(msg)) break;
    }
  }
  throw lastErr;
}

/** Close overlays and get back to a state where top nav works (between work orders). */
async function prepareForNextWorkOrderSearch(page) {
  await page.keyboard.press('Escape').catch(() => {});
  await sleep(350);
  await page.keyboard.press('Escape').catch(() => {});
  await sleep(200);
}

/**
 * Leave work-order edit / detail so the next search targets a different WO (ELMS often stays "inside" a WO).
 */
async function exitWorkOrderDetailView(page) {
  // Close any overlays/modals and return to a neutral state
  await prepareForNextWorkOrderSearch(page);

  const tryClick = async (locator) => {
    try {
      if (await locator.isVisible({ timeout: 600 }).catch(() => false)) {
        await locator.click({ timeout: 5000 });
        await sleep(900);
        return true;
      }
    } catch {
      // ignore
    }
    return false;
  };

  // Common exit actions in ELMS/Kendo
  await tryClick(page.getByRole('button', { name: /^close$/i }).first());
  await tryClick(page.locator('.k-window-action:has(.k-i-close)').first());
  await tryClick(page.getByRole('button', { name: /cancel/i }).first());
  await tryClick(page.getByRole('link', { name: /^work order$/i }).first());

  await prepareForNextWorkOrderSearch(page);
}

async function closeActivityPopup(page) {
  const popup = page.locator('text=Select a Maintenance Activity');

  if (await popup.isVisible().catch(() => false)) {
    console.log('[download] Closing activity popup...');
    await page.locator('button:has-text("Cancel")').click().catch(() => {});
    await sleep(500);
  }
}

async function setWorkOrderStatusToAll(page, root) {
  if (process.env.ELMS_SKIP_WORK_ORDER_STATUS_FILTER === '1') {
    workOrderStatusFilterInitialized = true;
    return;
  }

  if (root && (await basicSearchWorkOrderStatusIsAll(page, root))) {
    if (!workOrderStatusFilterInitialized) {
      console.log('[download] Work order status already All — skipping filter (session start)');
    } else {
      console.log('[download] Work order status already All — skipping filter');
    }
    workOrderStatusFilterInitialized = true;
    return;
  }

  if (!root) {
    console.warn(
      '[download] Basic Search criteria block not found after tab switch — skipping Open→All (search may miss non-open WOs).'
    );
    workOrderStatusFilterInitialized = true;
    return;
  }

  console.log('[download] Setting Work Order Status to ALL (restore mode)…');

  await closeActivityPopup(page).catch(() => {});
  await page.keyboard.press('Escape').catch(() => {});
  await sleep(200);

  // 👇 THIS is your original working selector style
  try {
    const dropdown = await basicSearchWorkOrderStatusDropdownClickable(page, root);

    await dropdown.waitFor({ state: 'visible', timeout: 15000 });

    console.log('[download] Clicking Work Order status dropdown…');
    await dropdown.click();

    await sleep(450);

    const picked = await pickWorkOrderStatusAllFromList(page);
    if (!picked) {
      console.warn('[download] Could not pick "All" in status list — continuing without it');
    } else {
      await sleep(400);
    }
  } catch (e) {
    console.warn(`[download] Open→All step failed: ${e.message || e} — continuing to WO search`);
  }
  workOrderStatusFilterInitialized = true;
}

async function navigateToWorkOrder(page) {
  console.log('[download] Navigating to Work Order search...');

  await exitWorkOrderDetailView(page);

  const navT = searchPanelTimeoutMs();
  const maint = page.getByRole('button', { name: /maintenance/i });
  await maint.waitFor({ state: 'visible', timeout: navT });
  await maint.click();
  await sleep(600);

  const woNav = page
    .locator('#sub_menu_item_true_Work_Order')
    .or(page.getByRole('link', { name: 'Work Order', exact: true }))
    .first();
  await woNav.waitFor({ state: 'visible', timeout: navT });
  await woNav.click();
  await sleep(400);

  await page.waitForSelector(SELECTORS.searchInput, { timeout: navT });
  await ensureBasicSearchTabActive(page);
  await page.locator(SELECTORS.searchInput).first().waitFor({ state: 'visible', timeout: navT });

  console.log('[download] On Work Order search page');
}

async function searchWorkOrder(page, wo) {
  const root = await resolveBasicSearchCriteriaRoot(page);
  await setWorkOrderStatusToAll(page, root);
  if (!root) {
    await ensureBasicSearchTabActive(page);
  }

  const input = await resolveVisibleWorkOrderSearchInput(page, root);
  await input.waitFor({ state: 'visible', timeout: 15000 });
  await fillWorkOrderSearchInput(page, input, wo);

  console.log('[download] Searching:', wo);

  await ensureBasicSearchTabActive(page);

  const searchBtn = await resolveVisibleSearchSubmitButton(page, root);
  await searchBtn.waitFor({ state: 'visible', timeout: 10000 });
  await searchBtn.click();
  await page.waitForLoadState('networkidle', { timeout: 20000 }).catch(() => {});
  await sleep(600);

  const row = await waitForSearchResultRowForWorkOrder(page, wo);

  const checkbox = row.locator('input[type="checkbox"], .k-checkbox');
  await checkbox.waitFor({ state: 'visible', timeout: 5000 });

  console.log('👉 Selecting checkbox...');
  await checkbox.click({ force: true });

  const edit = page.locator(SELECTORS.editButtonToolbar);

  await edit.waitFor({ state: 'visible' });
  await edit.click();

  console.log('[download] Work order opened');
}

/**
 * True when View Attachments cannot be used (no attachments / grayed control).
 */
async function isViewAttachmentsDisabled(page) {
  const btn = page.locator(SELECTORS.viewAttachmentsButton).first();
  try {
    await btn.waitFor({ state: 'visible', timeout: 15000 });
  } catch {
    return { disabled: true, reason: 'button_not_found' };
  }

  const disabledAttr = await btn.isDisabled().catch(() => false);
  const aria = await btn.getAttribute('aria-disabled');
  const className = (await btn.getAttribute('class')) || '';
  const kendoDisabled = /k-state-disabled|k-disabled|disabled/i.test(
    className
  );

  const disabled =
    disabledAttr || aria === 'true' || kendoDisabled;
  return {
    disabled,
    reason: disabled ? 'view_attachments_disabled' : null,
  };
}

/**
 * @returns {Promise<{
 *   workOrderId: string,
 *   outcome: string,
 *   viewAttachmentsDisabled: boolean,
 *   attachmentCount: number,
 *   filesDownloaded: string[],
 *   errors: string[],
 *   note: string
 * }>}
 */
async function downloadAttachments(context, page, wo, assetId) {
  const woKey = workOrderLookupKey(wo) || String(wo).trim();
  const safeAsset = sanitizePathSegment(normalizeAssetIdForFolder(assetId));
  const dir = path.join(ATTACHMENTS_ROOT, safeAsset, woKey);
  await fs.ensureDir(dir);

  const result = {
    workOrderId: woKey,
    assetId: assetId || null,
    attachmentFolderRelative: attachmentFolderRelative(woKey, assetId),
    outcome: 'pending',
    viewAttachmentsDisabled: false,
    attachmentCount: 0,
    filesDownloaded: [],
    errors: [],
    note: '',
  };

  const panel = page.locator(SELECTORS.attachmentsPanel);
  await panel.scrollIntoViewIfNeeded().catch(() => {});
  await panel.click().catch(() => {});
  await sleep(600);

  let gate = await isViewAttachmentsDisabled(page);
  if (gate.reason === 'button_not_found') {
    await panel.click().catch(() => {});
    await sleep(800);
    gate = await isViewAttachmentsDisabled(page);
  }

  if (gate.reason === 'button_not_found') {
    result.outcome = 'error';
    result.errors.push('View Attachments button not visible — expand Attachments panel or UI changed');
    result.note =
      'View Attachments control not found (panel may be collapsed or screen not on work order detail)';
    console.log(`[download] ${woKey} — ${result.note}`);
    return result;
  }

  if (gate.disabled) {
    result.outcome = 'no_attachments';
    result.viewAttachmentsDisabled = true;
    result.note = 'View Attachments disabled (no attachments)';
    console.log(`[download] ${woKey} — ${result.note}`);
    return result;
  }

  // ELMS: list may open in a new tab or navigate the work-order tab. If listPageIsMainTab, never popup.close() the main page.
  let popup;
  /** True when attachment list lives on the work-order tab; do not close that tab in finally. */
  let listPageIsMainTab = false;
  try {
    const viewBtn = page.getByRole('button', { name: 'View Attachments' }).first();
    await viewBtn.waitFor({ state: 'visible', timeout: 15000 });

    const tabCountBefore = context.pages().length;
    await viewBtn.scrollIntoViewIfNeeded().catch(() => {});
    await viewBtn.click();

    const listUrlRe = /mnuattachment|attachmentviewer|wfglx|\/pages\/attachment/i;
    popup = null;
    for (let attempt = 0; attempt < 60; attempt += 1) {
      await sleep(250);
      const pages = context.pages();
      if (pages.length > tabCountBefore) {
        popup = pages[pages.length - 1];
        break;
      }
      if (listUrlRe.test(page.url())) {
        popup = page;
        listPageIsMainTab = true;
        break;
      }
    }
    if (!popup) {
      throw new Error(
        'View Attachments: no new tab appeared and URL did not change to attachment list — check UI / login'
      );
    }
  } catch (e) {
    result.outcome = 'error';
    result.errors.push(e.message || String(e));
    result.note = 'Failed to open attachments list';
    console.log(`${wo} — ${result.note}: ${result.errors[0]}`);
    return result;
  }

  await popup.waitForLoadState();

  // ELMS DataList: ctl00_..._MnuAttachmentViewer1_dlImages_ctl00_Hyperlink1, ctl01_, …
  let attachmentAnchors = popup.locator('a[id*="dlImages"][id*="Hyperlink"]');
  let count = await attachmentAnchors.count();
  if (count === 0) {
    attachmentAnchors = popup.locator('a[id*="MnuAttachmentViewer1"][id*="Hyperlink"]');
    count = await attachmentAnchors.count();
  }
  if (count === 0) {
    attachmentAnchors = popup
      .locator('tbody a[href]:not([href="#"]):not([href^="javascript"])')
      .filter({ has: popup.locator('img') });
    count = await attachmentAnchors.count();
  }
  if (count === 0) {
    attachmentAnchors = popup
      .locator('a[href]:not([href="#"]):not([href^="javascript"])')
      .filter({ has: popup.locator('img') });
    count = await attachmentAnchors.count();
  }
  result.attachmentCount = count;

  console.log(`[download] ${wo}: ${count} attachment link(s)`);

  if (count === 0) {
    result.outcome = 'no_attachments';
    result.note = 'Attachments list opened but no links';
    console.log(`${wo} — ${result.note}`);
    if (!listPageIsMainTab) {
      await popup.close().catch(() => {});
    }
    return result;
  }

  const directByIndex = await trySequentialAttachmentIndexDownloads(context, popup, dir, woKey, count);
  if (directByIndex.length > 0) {
    result.outcome = 'downloaded';
    result.filesDownloaded.push(...directByIndex);
    if (directByIndex.length >= count) {
      result.note = `Saved ${directByIndex.length} file(s) via index URL pattern`;
      if (!listPageIsMainTab) {
        await popup.close().catch(() => {});
      }
      return result;
    }
    result.note = `Partial: ${directByIndex.length}/${count} saved via index URL pattern`;
    console.log(
      `[download] ${wo}: index URL pattern pulled ${directByIndex.length}/${count}; trying viewer fallback for remaining`
    );
  }

  result.outcome = 'downloaded';

  /** ELMS: first Hyperlink opens viewer (often a new tab); frmBottom has ">" and Close. */
  let viewer = null;
  try {
    const tabsBeforeViewer = context.pages().length;
    await attachmentAnchors.first().click();

    const viewerUrlRe = /mnuattachment|attachmentviewer|wfglx|attachment\/wf/i;
    viewer = null;
    for (let attempt = 0; attempt < 60; attempt += 1) {
      await sleep(250);
      const pages = context.pages();
      if (pages.length > tabsBeforeViewer) {
        viewer = pages[pages.length - 1];
        break;
      }
      if (viewerUrlRe.test(popup.url())) {
        viewer = popup;
        break;
      }
    }
    if (!viewer) {
      throw new Error('Attachment tile did not open viewer (no new tab / no URL change on list page)');
    }
    await viewer.waitForLoadState();

    const frmBottom = viewer.frameLocator('frame[name="frmBottom"]');

    let fileIdx = 0;
    while (true) {
      fileIdx += 1;
      console.log(`[download] ${wo}: attachment viewer file ${fileIdx}`);

      const downloadBtn = await waitForAttachmentDownloadControl(viewer, 25000);
      if (!downloadBtn) {
        const keyboardName = await tryKeyboardSaveDownload(viewer, dir, fileIdx, woKey);
        if (keyboardName) {
          result.filesDownloaded.push(keyboardName);
          console.log(`[download] ${wo}: downloaded ${keyboardName} (Ctrl+S fallback)`);
        } else {
        const fallbackName = await tryDirectAttachmentDownload(context, viewer, dir, fileIdx, woKey);
        if (fallbackName) {
          result.filesDownloaded.push(fallbackName);
          console.log(
            `[download] ${wo}: downloaded ${fallbackName} (direct URL fallback; no visible Download control)`
          );
        } else {
          const debug = await describeViewerControls(viewer);
          if (debug.length) {
            console.warn('[download] Viewer controls seen when Download button was missing:');
            debug.forEach((line) => console.warn(line));
          }
          result.errors.push(`file ${fileIdx}: Download control not found in viewer (frames/UI changed?)`);
          break;
        }
        }
      } else {
        const downloadPromise = viewer
          .waitForEvent('download', { timeout: 120000 })
          .catch((e) => {
            if (/closed/i.test(e.message || '')) return null;
            return null;
          });

        await downloadBtn.click({ timeout: 15000 }).catch(() => {});

        const download = await downloadPromise;

        if (!download) {
          console.log(`[download] ${wo}: no download event for file ${fileIdx} (inline PDF or timing)`);
          const keyboardName = await tryKeyboardSaveDownload(viewer, dir, fileIdx, woKey);
          if (keyboardName) {
            result.filesDownloaded.push(keyboardName);
            console.log(`[download] ${wo}: downloaded ${keyboardName} (Ctrl+S fallback)`);
          } else {
          const fallbackName = await tryDirectAttachmentDownload(context, viewer, dir, fileIdx, woKey);
          if (fallbackName) {
            result.filesDownloaded.push(fallbackName);
            console.log(
              `[download] ${wo}: downloaded ${fallbackName} (direct URL fallback after missing download event)`
            );
          } else {
            const debug = await describeViewerControls(viewer);
            if (debug.length) {
              console.warn('[download] Viewer controls seen when download event was missing:');
              debug.forEach((line) => console.warn(line));
            }
            result.errors.push(`file ${fileIdx}: no download event`);
          }
          }
        } else {
          const fileName = download.suggestedFilename();
          await download.saveAs(path.join(dir, fileName));
          result.filesDownloaded.push(fileName);
          console.log(`[download] ${wo}: downloaded ${fileName}`);
        }
      }

      const nextBtn = await waitForAttachmentNextControl(viewer, 10000);
      if (!nextBtn) {
        break;
      }
      const nextDisabled = await nextBtn.isDisabled().catch(() => true);
      const ariaOff = (await nextBtn.getAttribute('aria-disabled').catch(() => '')) === 'true';
      if (nextDisabled || ariaOff) {
        break;
      }

      await nextBtn.click();
      await sleep(1000);
      await viewer.waitForLoadState('domcontentloaded').catch(() => {});
    }

    await frmBottom.getByRole('button', { name: 'Close' }).click({ timeout: 15000 }).catch(() => {});
    await sleep(400);
  } catch (e) {
    const msg = e && e.message ? e.message : String(e);
    result.errors.push(msg);
    console.log(`[download] ${wo}: attachment viewer error: ${msg}`);
  } finally {
    if (
      KEEP_VIEWER_OPEN_ON_ERROR &&
      result.filesDownloaded.length === 0 &&
      result.errors.length > 0
    ) {
      result.outcome = 'error';
      result.note = result.note || 'No files saved';
      console.warn(
        `[download] ${wo}: ELMS_KEEP_VIEWER_OPEN_ON_ERROR=1 — leaving viewer/list tabs open for manual inspection`
      );
      return result;
    }
    const closed = new Set();
    const safeClose = async (p) => {
      if (!p || p === page || closed.has(p)) return;
      closed.add(p);
      await p.close().catch(() => {});
    };
    await safeClose(viewer);
    if (!listPageIsMainTab) {
      await safeClose(popup);
    }
  }

  if (result.filesDownloaded.length === 0 && (result.errors.length > 0 || count > 0)) {
    result.outcome = 'error';
    result.note = 'No files saved';
  } else if (result.filesDownloaded.length < count) {
    result.note = `Partial: ${result.filesDownloaded.length}/${count} saved`;
  } else {
    result.note = `Saved ${result.filesDownloaded.length} file(s)`;
  }

  return result;
}

function buildAuditSheet(report, combinedByWo) {
  const data = combinedByWo && typeof combinedByWo === 'object' ? combinedByWo : {};
  return {
    generatedAt: report.generatedAt,
    description:
      'NCE audit: CSV export (parts/labor counts) plus ELMS attachment pull. Fill workOrders[].inspection when you add rules (e.g. required docs).',
    workOrders: report.entries.map((e) => {
      const row = data[e.workOrderId];
      const meta = row && row.metadata;
      return {
        workOrderId: e.workOrderId,
        assetId: e.assetId || (meta && meta.assetId) || null,
        attachmentFolderRelative: e.attachmentFolderRelative || null,
        fromCsvExport: row
          ? {
              approvalDate: meta.approvalDate,
              closedDate: meta.closedDate,
              workOrderStatus: meta.workOrderStatus,
              laborLineCount: row.jobs ? row.jobs.length : 0,
              partLineCount: row.parts ? row.parts.length : 0,
            }
          : null,
        attachments: {
          viewButtonDisabled: e.viewAttachmentsDisabled,
          outcome: e.outcome,
          attachmentCount: e.attachmentCount,
          filesPulled: e.filesDownloaded,
          errors: e.errors,
          note: e.note,
        },
        inspection: {},
      };
    }),
  };
}

async function writeExcelReport(report, combinedByWo) {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'nce-audit';
  wb.created = new Date();

  const ws = wb.addWorksheet('Attachment audit', {
    views: [{ state: 'frozen', ySplit: 3 }],
  });

  ws.mergeCells('A1:N1');
  const title = ws.getCell('A1');
  title.value = 'NCE work order attachment audit';
  title.font = { size: 15, bold: true };

  ws.getCell('A2').value = 'Generated (UTC)';
  ws.getCell('B2').value = report.generatedAt;
  ws.getCell('D2').value = 'ELMS';
  ws.getCell('E2').value = report.elmsUrl || '';

  const headers = [
    'Asset ID',
    'Work order ID',
    'WO status (CSV export)',
    'Approval',
    'Closed',
    'Labor lines',
    'Part lines',
    'Attachment outcome',
    'View Attachments off',
    'ELMS link count',
    'Files saved',
    'Errors',
    'Summary note',
    'Folder (under data/)',
  ];

  const headRow = ws.getRow(3);
  headers.forEach((text, i) => {
    const c = headRow.getCell(i + 1);
    c.value = text;
    c.font = { bold: true };
    c.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FFD9E1F2' },
    };
    c.border = {
      bottom: { style: 'thin', color: { argb: 'FF9CAAC9' } },
    };
  });

  const data = combinedByWo && typeof combinedByWo === 'object' ? combinedByWo : {};

  report.entries.forEach((e, idx) => {
    const rowCsv = data[e.workOrderId];
    const meta = rowCsv && rowCsv.metadata;
    const r = ws.getRow(4 + idx);
    const asset = e.assetId || (meta && meta.assetId) || '';
    r.getCell(1).value = asset;
    r.getCell(2).value = e.workOrderId;
    r.getCell(3).value = (meta && meta.workOrderStatus) || '';
    r.getCell(4).value = (meta && meta.approvalDate) || '';
    r.getCell(5).value = (meta && meta.closedDate) || '';
    r.getCell(6).value = rowCsv && rowCsv.jobs ? rowCsv.jobs.length : '';
    r.getCell(7).value = rowCsv && rowCsv.parts ? rowCsv.parts.length : '';
    r.getCell(8).value = e.outcome;
    r.getCell(9).value = e.viewAttachmentsDisabled ? 'Yes' : 'No';
    r.getCell(10).value = e.attachmentCount;
    r.getCell(11).value = e.filesDownloaded.join(', ');
    r.getCell(12).value = e.errors.join(' | ');
    r.getCell(13).value = e.note || '';
    r.getCell(14).value = e.attachmentFolderRelative || '';

    const fill =
      e.outcome === 'error' || (e.errors && e.errors.length)
        ? 'FFFCE4D6'
        : e.outcome === 'no_attachments'
          ? 'FFF2F2F2'
          : e.outcome === 'downloaded' && e.filesDownloaded.length > 0
            ? 'FFE2EFDA'
            : 'FFFFFFFF';

    [8, 9, 10].forEach((col) => {
      r.getCell(col).fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: fill },
      };
    });
  });

  const lastRow = 3 + report.entries.length;
  if (report.entries.length > 0) {
    ws.autoFilter = {
      from: { row: 3, column: 1 },
      to: { row: lastRow, column: headers.length },
    };
  }

  const widths = [16, 18, 18, 12, 12, 11, 11, 16, 14, 14, 36, 36, 36, 42];
  widths.forEach((w, i) => {
    ws.getColumn(i + 1).width = w;
  });

  await wb.xlsx.writeFile(REPORT_XLSX);
}

async function writeReports(report, options = {}) {
  const { skipAttachmentSummaryXlsx = false } = options;
  await fs.ensureDir(DATA_DIR);
  await fs.ensureDir(ATTACHMENTS_ROOT);
  await fs.writeJson(REPORT_JSON, report, { spaces: 2 });

  const header =
    'asset_id,work_order_id,outcome,view_attachments_disabled,attachment_count,files_downloaded,errors,note,folder_under_data\n';
  const lines = report.entries.map((e) =>
    [
      csvEscape(e.assetId || ''),
      csvEscape(e.workOrderId),
      csvEscape(e.outcome),
      e.viewAttachmentsDisabled ? 'yes' : 'no',
      e.attachmentCount,
      csvEscape(e.filesDownloaded.join('; ')),
      csvEscape(e.errors.join(' | ')),
      csvEscape(e.note),
      csvEscape(e.attachmentFolderRelative || ''),
    ].join(',')
  );
  await fs.writeFile(REPORT_CSV, header + lines.join('\n') + '\n', 'utf8');

  let combinedByWo = {};
  const combinedPath = path.join(DATA_DIR, 'combined.json');
  if (await fs.pathExists(combinedPath)) {
    try {
      combinedByWo = await fs.readJson(combinedPath);
    } catch {
      //
    }
  }

  if (!skipAttachmentSummaryXlsx) {
    await writeExcelReport(report, combinedByWo);
  }

  const audit = buildAuditSheet(report, combinedByWo);
  await fs.writeJson(AUDIT_SHEET_JSON, audit, { spaces: 2 });
}

function printRunSummary(report) {
  console.log('\n========== Work order attachment run ==========');
  for (const e of report.entries) {
    const tag =
      e.outcome === 'downloaded' && e.filesDownloaded.length > 0
        ? 'PULLED'
        : e.outcome === 'no_attachments'
          ? 'NO ATTACHMENTS'
          : e.outcome === 'error'
            ? 'ERROR'
            : 'DONE';
    console.log(
      `  ${e.workOrderId}  |  ${tag}  |  ${e.note || e.outcome}${
        e.filesDownloaded.length
          ? `  |  files: ${e.filesDownloaded.join(', ')}`
          : ''
      }`
    );
  }
  console.log(`\nWrote: ${REPORT_JSON}`);
  console.log(`Wrote: ${REPORT_CSV}`);
  if (report.rosterMode) {
    const rp = report.auditRosterPath || AUDIT_ROSTER_XLSX;
    console.log(`Updated: ${rp} (master audit roster — labor, parts, ELMS; ReviewerComments preserved)`);
  } else {
    console.log(`Wrote: ${REPORT_XLSX} (summary xlsx)`);
  }
  console.log(`Wrote: ${AUDIT_SHEET_JSON} (JSON snapshot)`);
  console.log(`Wrote: ${RUN_PROGRESS_JSON} (final snapshot; was updating live during run)`);
  console.log('================================================\n');
}

async function main() {
  await fs.ensureDir(DATA_DIR);
  await fs.ensureDir(ATTACHMENTS_ROOT);

  const rosterPath = process.env.NCE_AUDIT_ROSTER_XLSX?.trim()
    ? path.resolve(process.env.NCE_AUDIT_ROSTER_XLSX.trim())
    : AUDIT_ROSTER_XLSX;

  let rosterMode = false;
  let rosterWorkbook = null;
  let rosterSheet = null;
  let rosterColMap = null;
  let pendingRosterRows = [];

  if ((await fs.pathExists(rosterPath)) && process.env.ELMS_LEGACY_QUEUE !== '1') {
    rosterMode = true;
    const loaded = await loadRosterWorkbook(rosterPath);
    rosterWorkbook = loaded.workbook;
    rosterSheet = loaded.sheet;
    rosterColMap = readHeaderMap(rosterSheet);
    if (!requiredColumnsPresent(rosterColMap)) {
      throw new Error(
        `${rosterPath}: missing WorkOrderId or Audit_Status. Run: npm run load:data`
      );
    }
    pendingRosterRows = listPendingRosterRows(rosterSheet, rosterColMap);
    console.log(`[download] Audit roster: ${rosterPath}`);
    console.log(
      `[download] Pending roster rows (Audit_Status not Done/Skipped): ${pendingRosterRows.length}`
    );
    console.log(
      '[download] Close the roster workbook in Excel while this runs, or row saves may fail.'
    );
    if (pendingRosterRows.length === 0) {
      console.log(
        '[download] Nothing to do. Set Audit_Status to Pending on rows to re-run, then start again.'
      );
      return;
    }
  }

  let workOrders;
  if (rosterMode) {
    workOrders = pendingRosterRows.map((p) => workOrderLookupKey(p.workOrderId));
  } else {
    let w = parseWorkOrderIds();
    let completedSet = new Set();
    if (await fs.pathExists(RUN_PROGRESS_JSON)) {
      try {
        const progress = await fs.readJson(RUN_PROGRESS_JSON);
        if (progress && Array.isArray(progress.entries)) {
          completedSet = new Set(progress.entries.map((e) => e.workOrderId));
          console.log(
            `[download] Legacy resume: skipping ${completedSet.size} ids from download-run-progress.json`
          );
        }
      } catch {
        //
      }
    }
    w = w.filter((wo) => !completedSet.has(workOrderLookupKey(wo)));
    workOrders = w;
    console.log(
      `[download] Queue source: ${workOrderQueueSourceLabel()} | ${workOrders.length} work order(s)${
        workOrders.length > 3
          ? ` (${workOrders[0]} … ${workOrders[workOrders.length - 1]})`
          : workOrders.length > 0
            ? `: ${workOrders.join(', ')}`
            : ''
      }`
    );
  }

  const workOrderAssetIndex = loadWorkOrderAssetIndex();
  if (Object.keys(workOrderAssetIndex).length === 0) {
    console.warn(
      '[download] data/work-order-asset-index.json missing or empty — run: npm run load:data (needed for Asset ID folder names)'
    );
  }

  let combinedByWo = {};
  const combinedPath = path.join(DATA_DIR, 'combined.json');
  if (await fs.pathExists(combinedPath)) {
    try {
      combinedByWo = await fs.readJson(combinedPath);
    } catch (e) {
      console.warn(
        `[download] Could not load combined.json (${e.message}) — using asset index + roster columns only`
      );
    }
  }

  const report = {
    generatedAt: new Date().toISOString(),
    elmsUrl: ELMS_URL,
    rosterMode,
    auditRosterPath: rosterMode ? rosterPath : null,
    entries: [],
  };

  await fs.writeFile(
    RUN_PROGRESS_LOG,
    `# download run started ${report.generatedAt}\ttotal\t${workOrders.length}\n`,
    'utf8'
  );
  await writeRunProgress(report, workOrders, {
    status: 'running',
    currentId: null,
  });
  console.log(
    `[download] Live status: ${RUN_PROGRESS_JSON} (refresh in editor) | tail log: ${RUN_PROGRESS_LOG}`
  );

  const context = await chromium.launchPersistentContext(
    PROFILE_DIR,
    launchPersistentContextOptions()
  );
  let traceStarted = false;
  try {
    traceStarted = await startElmsTraceIfEnabled(context);

    const page = context.pages()[0] || (await context.newPage());

    if (process.env.ELMS_LOGOUT_ON_START === '1') {
      console.log(
        '[download] ELMS_LOGOUT_ON_START=1 — releasing prior ELMS sessions (close other ELMS browsers/tabs too).'
      );
      await releaseElmsServerSession(page, ELMS_URL);
    }

    if (process.env.ELMS_NO_INITIAL_GOTO === '1') {
      console.log('[download] ELMS_NO_INITIAL_GOTO=1 — not calling page.goto (use current tab).');
    } else {
      await page.goto(ELMS_URL, { waitUntil: 'domcontentloaded' });
    }

    if (!process.env.SKIP_CAC_PROMPT) {
      await ask('[download] Log in with CAC, then press Enter...');
    }

    for (let i = 0; i < workOrders.length; i += 1) {
      const wo = workOrders[i];
      const rosterRow = rosterMode ? pendingRosterRows[i] : null;

      console.log(
        `\n[download] ========== ${i + 1} / ${workOrders.length} — Work order ${wo} ==========\n`
      );

      await writeRunProgress(report, workOrders, {
        status: 'running',
        currentId: wo,
      });

      let entry;
      let aid = assetIdForWorkOrder(wo, combinedByWo, workOrderAssetIndex);
      if (!aid && rosterRow && rosterRow.assetIdFromSheet) {
        aid = rosterRow.assetIdFromSheet;
      }

      try {
        if (i > 0) {
          console.log('[download] Returning to Work Order search for the next roster row…');
        }
        await navigateToWorkOrder(page);
        await searchWorkOrder(page, wo);
        entry = await downloadAttachments(context, page, wo, aid);
        entry.auditHardError = false;
        report.entries.push(entry);
      } catch (err) {
        const msg = err && err.message ? err.message : String(err);
        console.error(`[download] ${wo} — run failed: ${msg}`);
        entry = {
          workOrderId: workOrderLookupKey(wo) || wo,
          assetId: aid || null,
          attachmentFolderRelative: attachmentFolderRelative(wo, aid),
          outcome: 'error',
          viewAttachmentsDisabled: false,
          attachmentCount: 0,
          filesDownloaded: [],
          errors: [msg],
          note: 'Run failed before or during attachment step',
          auditHardError: true,
        };
        report.entries.push(entry);
      }

      if (rosterMode && rosterRow && rosterWorkbook) {
        applyElmsResultToRosterRow(rosterSheet, rosterRow.excelRow, rosterColMap, entry);
        try {
          await rosterWorkbook.xlsx.writeFile(rosterPath);
        } catch (e) {
          console.error(
            `[download] Could not save ${rosterPath} — close Excel and retry. ${e.message}`
          );
        }
      }

      await writeRunProgress(report, workOrders, {
        status: 'running',
        currentId: null,
      });
      await appendProgressLog(entry);

      await prepareForNextWorkOrderSearch(page);

      console.log('[download] Ready for next work order.');
    }

    await writeRunProgress(report, workOrders, { status: 'complete' });

    await writeReports(report, { skipAttachmentSummaryXlsx: rosterMode });
    printRunSummary(report);

    if (process.env.ELMS_LOGOUT_BEFORE_EXIT === '1') {
      console.log('[download] ELMS_LOGOUT_BEFORE_EXIT=1 — logging out to free an ELMS session slot.');
      await releaseElmsServerSession(page, ELMS_URL);
    }
  } finally {
    await stopElmsTraceIfStarted(context, traceStarted);
  }

  if (process.env.ELMS_CLOSE_BROWSER === '1') {
    await context.close().catch(() => {});
    console.log('[download] DONE — browser closed (ELMS_CLOSE_BROWSER=1).');
  } else {
    console.log(
      '[download] DONE — Chromium was NOT closed so your CAC/PIN session stays valid. Leave this terminal open; close the browser window yourself when finished.'
    );
    console.log(
      '[download] To close the browser from the script next time, set ELMS_CLOSE_BROWSER=1 in .env'
    );
    await new Promise(() => {});
  }
}

main().catch((err) => {
  console.error('[download] Fatal:', err);
  process.exit(1);
});
