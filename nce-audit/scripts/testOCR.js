/**
 * NCE Work Order Audit System — OCR smoke test
 *
 * ============================================================
 * SETUP
 * ============================================================
 *
 * 1) Install dependencies (from project root `nce-audit/`):
 *      npm install
 *
 * 2) Google Cloud Vision — authenticate (pick one):
 *
 *    A) Service account JSON key (typical for automation / local dev):
 *       - Cloud Console → IAM & Admin → Service Accounts → your SA → Keys → JSON.
 *       - Enable "Cloud Vision API" on the GCP project.
 *       - Set the env var to the key file path. Options:
 *         • Add to `.env` in project root:
 *             GOOGLE_APPLICATION_CREDENTIALS=C:\path\to\key.json
 *         • Or PowerShell for current session:
 *             $env:GOOGLE_APPLICATION_CREDENTIALS="C:\path\to\key.json"
 *         • Or cmd.exe:
 *             set GOOGLE_APPLICATION_CREDENTIALS=C:\path\to\key.json
 *
 *    B) Application Default Credentials (no service account key — org policy):
 *         Install Cloud SDK, then:
 *           gcloud auth application-default login
 *           gcloud config set project YOUR_PROJECT_ID
 *         In `.env` set NCE_ALLOW_VISION_ADC=1 (see project root `.env`).
 *
 * 3) Place a sample image under `data/` (e.g. `data/sample.png`) or pass a path:
 *      npm run ocr:test -- "C:\path\to\receipt.png"
 *
 * 4) Run OCR test:
 *      npm run ocr:test
 *
 * 5) Playwright (browser automation — for future ELMS/DPAS work; not used here):
 *      npm run setup
 *      (or: npx playwright install chromium)
 *
 * Dev-only fallback: if Google Vision is not configured and OPENAI_API_KEY is set,
 * this script may call OpenAI vision so the smoke test still passes (form parsers
 * should keep using services/ocrService.js → Google Vision only).
 * Set NCE_OCR_USE_OPENAI_FALLBACK=0 to disable.
 * ============================================================
 */

require('dotenv').config({ quiet: true });

// Empty entries in .env should not override real shell env or block ADC
for (const key of [
  'GOOGLE_APPLICATION_CREDENTIALS',
  'GOOGLE_CLOUD_API_KEY',
  'GOOGLE_API_KEY',
]) {
  if (process.env[key] !== undefined && String(process.env[key]).trim() === '') {
    delete process.env[key];
  }
}

const path = require('path');
const fs = require('fs-extra');
const { extractText } = require('../services/ocrService');

function mimeForImage(filePath) {
  const ext = path.extname(filePath).toLowerCase();
  const map = {
    '.jpg': 'image/jpeg',
    '.jpeg': 'image/jpeg',
    '.png': 'image/png',
    '.gif': 'image/gif',
    '.webp': 'image/webp',
    '.bmp': 'image/bmp',
    '.tif': 'image/tiff',
    '.tiff': 'image/tiff',
  };
  return map[ext] || 'image/png';
}

/**
 * Smoke-test-only OCR when Google Vision credentials are missing (not used by ocrService).
 */
async function extractTextOpenAIVision(filePath) {
  const key = process.env.OPENAI_API_KEY && process.env.OPENAI_API_KEY.trim();
  if (!key) {
    throw new Error('OPENAI_API_KEY is not set');
  }
  const buf = await fs.readFile(filePath);
  const b64 = buf.toString('base64');
  const mime = mimeForImage(filePath);
  const body = JSON.stringify({
    model: 'gpt-4o-mini',
    messages: [
      {
        role: 'user',
        content: [
          {
            type: 'text',
            text:
              'Extract all visible text from this image. Reply with plain text only; preserve line breaks where they appear on the image.',
          },
          {
            type: 'image_url',
            image_url: { url: `data:${mime};base64,${b64}` },
          },
        ],
      },
    ],
    max_tokens: 4096,
  });

  let res;
  const maxAttempts = 2;
  for (let attempt = 1; attempt <= maxAttempts; attempt++) {
    try {
      res = await fetch('https://api.openai.com/v1/chat/completions', {
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          Authorization: `Bearer ${key}`,
        },
        body,
      });
      break;
    } catch (e) {
      const msg = e && e.message ? e.message : String(e);
      const detail = e && e.cause ? ` (${e.cause.message || e.cause})` : '';
      if (attempt === maxAttempts) {
        throw new Error(`${msg}${detail}`);
      }
      await new Promise((r) => setTimeout(r, 1000 * attempt));
    }
  }

  const raw = await res.text();
  let data;
  try {
    data = JSON.parse(raw);
  } catch {
    throw new Error(`OpenAI returned non-JSON (${res.status}): ${raw.slice(0, 400)}`);
  }
  if (!res.ok) {
    const errMsg = data.error && data.error.message ? data.error.message : raw.slice(0, 500);
    throw new Error(`OpenAI API ${res.status}: ${errMsg}`);
  }
  const text = data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content;
  if (!text || !String(text).trim()) {
    throw new Error('OpenAI returned empty text');
  }
  return String(text).trim();
}

function googleCredentialMissingMessage(msg) {
  return (
    /No valid Google Cloud Vision credentials|Could not load the default credentials|GOOGLE_APPLICATION_CREDENTIALS file not found|Application Default Credentials file not found/i.test(
      msg
    )
  );
}

async function runOcr(inputPath) {
  try {
    return await extractText(inputPath);
  } catch (err) {
    const msg = err && err.message ? err.message : String(err);
    const allowOpenAi =
      process.env.NCE_OCR_USE_OPENAI_FALLBACK !== '0' && process.env.NCE_OCR_USE_OPENAI_FALLBACK !== 'false';
    if (allowOpenAi && googleCredentialMissingMessage(msg) && process.env.OPENAI_API_KEY) {
      console.error(
        '\n[testOCR] Google Vision is not configured. Using OpenAI vision for this smoke test only.\n' +
          '[testOCR] Production OCR: set GOOGLE_APPLICATION_CREDENTIALS or GOOGLE_CLOUD_API_KEY.\n'
      );
      const text = await extractTextOpenAIVision(inputPath);
      return { text, provider: 'openai-dev-fallback' };
    }
    throw err;
  }
}

async function main() {
  const arg = process.argv[2];
  const dataDir = path.join(__dirname, '..', 'data');
  const preferredSample = path.join(dataDir, 'sample-ocr.png');
  const fallbackSample = path.join(dataDir, 'sample.png');
  const defaultSample = (await fs.pathExists(preferredSample))
    ? preferredSample
    : fallbackSample;
  const inputPath = arg ? path.resolve(arg) : defaultSample;

  if (!arg && !(await fs.pathExists(defaultSample))) {
    console.error(
      'No file path passed and no default image in data/.\n' +
        'Add sample-ocr.png / sample.png or run:\n' +
        '  npm run ocr:test -- "C:\\path\\to\\your\\image.png"'
    );
    process.exit(1);
  }

  console.log('Input file:', inputPath);

  const result = await runOcr(inputPath);
  const text = result.text;

  if (result.provider) {
    console.log('Provider:', result.provider);
  }

  console.log('\n--- Extracted text ---\n');
  console.log(text.length ? text : '(no text detected)');
  console.log('\n--- End ---\n');
}

main().catch((err) => {
  console.error('Error:', err.message);
  process.exit(1);
});
