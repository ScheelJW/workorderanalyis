/**
 * One-time header normalization + column name resolution.
 * Avoids per-row Object.entries / Map rebuilds.
 */

function normalizeHeaderKey(str) {
  if (!str) return '';
  let out = '';
  for (let i = 0; i < str.length; i++) {
    const c = str.charCodeAt(i);
    if (c >= 65 && c <= 90) out += String.fromCharCode(c + 32);
    else if (c >= 97 && c <= 122) out += String.fromCharCode(c);
    else if (c >= 48 && c <= 57) out += String.fromCharCode(c);
  }
  return out;
}

/**
 * @param {string[]} headers
 * @returns {Map<string, string>} normalized key -> first actual column name
 */
function buildHeaderIndex(headers) {
  const map = new Map();
  for (let i = 0; i < headers.length; i++) {
    const h = headers[i];
    if (!h) continue;
    const n = normalizeHeaderKey(h);
    if (n && !map.has(n)) map.set(n, h);
  }
  return map;
}

/**
 * @param {string[]} headers
 * @param {Record<string, string[]>} spec logicalField -> alias list (first match wins)
 * @returns {Record<string, string|undefined>} logicalField -> actual CSV column name
 */
function pickColumns(headers, spec) {
  const index = buildHeaderIndex(headers);
  const out = {};
  const keys = Object.keys(spec);
  for (let k = 0; k < keys.length; k++) {
    const field = keys[k];
    const aliases = spec[field];
    for (let a = 0; a < aliases.length; a++) {
      const col = index.get(normalizeHeaderKey(aliases[a]));
      if (col) {
        out[field] = col;
        break;
      }
    }
  }
  return out;
}

/**
 * @param {Record<string, string>} row
 * @param {string|undefined} col actual column name from pickColumns
 */
function cell(row, col) {
  if (!col) return '';
  const v = row[col];
  if (v == null || v === '') return '';
  if (typeof v === 'string') return v.trim();
  return String(v).trim();
}

module.exports = {
  normalizeHeaderKey,
  pickColumns,
  cell,
};
