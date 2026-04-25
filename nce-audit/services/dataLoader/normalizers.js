function cleanString(value) {
  if (value == null) return '';
  return String(value).trim();
}

/** @deprecated Prefer pickColumns + cell() + fast helpers for hot paths */
function normalizedLookupKey(value) {
  return cleanString(value).toLowerCase().replace(/[^a-z0-9]/g, '');
}

/** @deprecated Prefer pickColumns + cell() for streaming loaders */
function getField(row, names) {
  const entries = Object.entries(row || {});
  const keyMap = new Map();
  for (let i = 0; i < entries.length; i++) {
    const key = entries[i][0];
    const val = entries[i][1];
    keyMap.set(normalizedLookupKey(key), val);
  }

  for (let n = 0; n < names.length; n++) {
    const candidate = keyMap.get(normalizedLookupKey(names[n]));
    if (candidate != null && String(candidate).trim() !== '') {
      return String(candidate).trim();
    }
  }

  return '';
}

function normalizeAssetId(value) {
  const s = cleanString(value);
  if (!s) return '';
  return s.toUpperCase().replace(/[\s-]+/g, '');
}

function normalizeWorkOrderId(value) {
  const s = cleanString(value);
  if (!s) return '';
  return s.toUpperCase().replace(/\s+/g, '');
}

function normalizeDate(value) {
  const raw = cleanString(value);
  if (!raw) return null;
  const dt = new Date(raw);
  if (Number.isNaN(dt.getTime())) return raw;
  return dt.toISOString().slice(0, 10);
}

/** @param {string} trimmed non-empty date string */
function normalizeDateFast(trimmed) {
  if (!trimmed) return null;
  const dt = new Date(trimmed);
  if (Number.isNaN(dt.getTime())) return trimmed;
  return dt.toISOString().slice(0, 10);
}

function toNumber(value) {
  const raw = cleanString(value);
  if (!raw) return 0;
  const numeric = Number.parseFloat(raw.replace(/[$,]/g, ''));
  return Number.isFinite(numeric) ? numeric : 0;
}

/** @param {string} trimmed numeric string */
function toNumberFast(trimmed) {
  if (!trimmed) return 0;
  const numeric = Number.parseFloat(trimmed.replace(/[$,]/g, ''));
  return Number.isFinite(numeric) ? numeric : 0;
}

function normalizePartName(value) {
  return cleanString(value).replace(/\s+/g, ' ').toUpperCase();
}

module.exports = {
  cleanString,
  getField,
  normalizeAssetId,
  normalizeWorkOrderId,
  normalizeDate,
  normalizeDateFast,
  toNumber,
  toNumberFast,
  normalizePartName,
};
