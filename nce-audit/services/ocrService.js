/**
 * OCR Service — Google Cloud Vision (Document Text Detection)
 *
 * Intended for receipts, DAF forms, and other scanned images. Returns plain text
 * for downstream form parsers (4355, 4354, 43AN, etc.).
 *
 * Authentication (first match wins):
 * 1. GOOGLE_APPLICATION_CREDENTIALS → path to service account JSON that exists
 * 2. GOOGLE_CLOUD_API_KEY or GOOGLE_API_KEY → REST images:annotate
 * 3. Application Default Credentials (e.g. gcloud auth application-default login)
 *
 * See Cloud Console: enable Cloud Vision API, then either create a service
 * account key or an API key (restrict the API key to Vision).
 *
 * Local PDF files are not supported by the synchronous image API; use an image
 * export or GCS-based async batch PDF processing. See:
 * https://cloud.google.com/vision/docs/pdf
 *
 * Usage:
 *   const { extractText } = require('./services/ocrService');
 *   const { text } = await extractText('/path/to/scan.png');
 */

const path = require('path');
const os = require('os');
const fs = require('fs-extra');
const vision = require('@google-cloud/vision');

/** Path gcloud uses after `gcloud auth application-default login` */
function applicationDefaultCredentialsPath() {
  if (process.platform === 'win32') {
    const base = process.env.APPDATA;
    if (base) return path.join(base, 'gcloud', 'application_default_credentials.json');
  }
  return path.join(os.homedir(), '.config', 'gcloud', 'application_default_credentials.json');
}

const SUPPORTED_IMAGE_EXT = new Set([
  '.png',
  '.jpg',
  '.jpeg',
  '.gif',
  '.bmp',
  '.webp',
  '.tiff',
  '.tif',
]);

/**
 * @param {Buffer} imageBytes
 * @param {string} apiKey
 */
async function documentTextDetectionWithApiKey(imageBytes, apiKey) {
  const url = `https://vision.googleapis.com/v1/images:annotate?key=${encodeURIComponent(apiKey)}`;
  const res = await fetch(url, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      requests: [
        {
          image: { content: imageBytes.toString('base64') },
          features: [{ type: 'DOCUMENT_TEXT_DETECTION' }],
        },
      ],
    }),
  });

  const rawText = await res.text();
  let data;
  try {
    data = JSON.parse(rawText);
  } catch {
    throw new Error(`Vision API returned non-JSON (${res.status}): ${rawText.slice(0, 500)}`);
  }

  if (!res.ok) {
    throw new Error(`Vision API HTTP ${res.status}: ${rawText.slice(0, 800)}`);
  }

  const first = data.responses && data.responses[0];
  if (!first) {
    throw new Error('Vision API: empty responses');
  }
  if (first.error) {
    throw new Error(
      `Vision API: ${first.error.message || first.error.code || JSON.stringify(first.error)}`
    );
  }

  const annotation = first.fullTextAnnotation;
  const textOut = annotation && annotation.text ? annotation.text.trim() : '';
  return { text: textOut, fullTextAnnotation: annotation || undefined };
}

/**
 * @param {vision.ImageAnnotatorClient} client
 * @param {Buffer} imageBytes
 */
async function documentTextDetectionWithClient(client, imageBytes) {
  const [result] = await client.documentTextDetection({
    image: { content: imageBytes },
  });
  const annotation = result.fullTextAnnotation;
  const textOut = annotation && annotation.text ? annotation.text.trim() : '';
  return { text: textOut, fullTextAnnotation: annotation || undefined };
}

function visionAuthHint() {
  return (
    'No valid Google Cloud Vision credentials found. Do one of the following:\n' +
    '  • Set GOOGLE_APPLICATION_CREDENTIALS to your service account JSON path (in .env or the shell).\n' +
    '  • Set GOOGLE_CLOUD_API_KEY to an API key with Cloud Vision API enabled.\n' +
    '  • Or set NCE_ALLOW_VISION_ADC=1 and use Application Default Credentials (e.g. gcloud auth application-default login).\n' +
    'Enable "Cloud Vision API" on your GCP project. See https://cloud.google.com/vision/docs/setup'
  );
}

/**
 * @param {string} filePath - Path to an image file (JPEG, PNG, etc.)
 * @returns {Promise<{ text: string, fullTextAnnotation?: object }>}
 */
async function extractText(filePath) {
  const resolved = path.resolve(filePath);
  if (!(await fs.pathExists(resolved))) {
    throw new Error(`File not found: ${resolved}`);
  }

  const ext = path.extname(resolved).toLowerCase();
  if (ext === '.pdf') {
    throw new Error(
      'Local PDF is not supported by synchronous Vision OCR. ' +
        'Use a raster image (PNG/JPEG), or async batch annotation with PDF in GCS. ' +
        'See https://cloud.google.com/vision/docs/pdf'
    );
  }

  if (!SUPPORTED_IMAGE_EXT.has(ext)) {
    throw new Error(
      `Unsupported extension "${ext}". Supported: ${[...SUPPORTED_IMAGE_EXT].join(', ')}`
    );
  }

  const imageBytes = await fs.readFile(resolved);
  const gac = process.env.GOOGLE_APPLICATION_CREDENTIALS?.trim();
  const apiKey = (process.env.GOOGLE_CLOUD_API_KEY || process.env.GOOGLE_API_KEY || '').trim();

  if (gac) {
    const keyPath = path.resolve(gac);
    if (!(await fs.pathExists(keyPath))) {
      throw new Error(
        `GOOGLE_APPLICATION_CREDENTIALS file not found: ${keyPath}\n${visionAuthHint()}`
      );
    }
    const client = new vision.ImageAnnotatorClient({ keyFilename: keyPath });
    return documentTextDetectionWithClient(client, imageBytes);
  }

  if (apiKey) {
    return documentTextDetectionWithApiKey(imageBytes, apiKey);
  }

  const allowAdc = ['1', 'true', 'yes'].includes(
    String(process.env.NCE_ALLOW_VISION_ADC || '').toLowerCase()
  );
  if (allowAdc) {
    const adcFile = applicationDefaultCredentialsPath();
    if (!(await fs.pathExists(adcFile))) {
      throw new Error(
        `Application Default Credentials file not found:\n  ${adcFile}\n\n` +
          'Run: gcloud auth application-default login\n' +
          'Then: gcloud config set project YOUR_PROJECT_ID\n' +
          '(Use the same account that can use Cloud Vision API.)'
      );
    }
    try {
      const client = new vision.ImageAnnotatorClient();
      return await documentTextDetectionWithClient(client, imageBytes);
    } catch (err) {
      const msg = err && err.message ? err.message : String(err);
      if (/Could not load the default credentials|ENOTFOUND|401|403|PERMISSION_DENIED/i.test(msg)) {
        throw new Error(`${msg}\n\n${visionAuthHint()}`);
      }
      throw err;
    }
  }

  throw new Error(visionAuthHint());
}

module.exports = {
  extractText,
  SUPPORTED_IMAGE_EXT,
};
