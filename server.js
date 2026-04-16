'use strict';

require('dotenv').config();

const express = require('express');
const axios = require('axios');
const fs = require('fs');
const path = require('path');
const os = require('os');
const MarkdownIt = require('markdown-it');
const HTMLtoDOCX = require('html-to-docx');
const puppeteer = require('puppeteer');

const app = express();
const PORT = process.env.PORT || 3000;

// Normalise OUTLINE_API_URL: strip trailing slash, ensure it ends with /api
const _rawApiUrl = (process.env.OUTLINE_API_URL || '').replace(/\/$/, '');
const OUTLINE_API_URL = _rawApiUrl.endsWith('/api') ? _rawApiUrl : `${_rawApiUrl}/api`;
const OUTLINE_API_TOKEN = process.env.OUTLINE_API_TOKEN || '';

// Downloads directory — use a /downloads folder next to server.js
const DOWNLOADS_DIR = path.join(__dirname, 'downloads');
if (!fs.existsSync(DOWNLOADS_DIR)) {
  fs.mkdirSync(DOWNLOADS_DIR, { recursive: true });
}

// ── Markdown renderer ────────────────────────────────────────────────────────

const md = new MarkdownIt({
  html: true,
  linkify: true,
  typographer: true,
}).enable('table');

// ── Helper: clean HTML for Word export ───────────────────────────────────────

/**
 * cleanHtmlForDocx(html)
 *
 * Prepares HTML for clean Word output:
 *  - Wraps content in a full HTML document with Word-friendly styles
 *  - Normalises spacing around block elements
 *  - Removes Outline-specific data attributes and CSS classes
 *  - Fixes list indentation
 *  - Cleans up empty paragraphs and stray <br> sequences
 */
function cleanHtmlForDocx(html) {
  // Remove Outline data attributes
  html = html.replace(/ data-[\w-]+="[^"]*"/g, '');

  // Remove empty class attributes
  html = html.replace(/ class=""/g, '');

  // Collapse more than 2 consecutive <br> tags into a paragraph break
  html = html.replace(/(<br\s*\/?>\s*){3,}/gi, '</p><p>');

  // Remove completely empty paragraphs
  html = html.replace(/<p>\s*<\/p>/gi, '');

  // Ensure block-level elements are on their own line (cosmetic for docx engine)
  const blockTags = ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'blockquote', 'pre', 'table', 'tr', 'td', 'th'];
  blockTags.forEach((tag) => {
    const open = new RegExp(`<${tag}(\\s[^>]*)?>`, 'gi');
    const close = new RegExp(`</${tag}>`, 'gi');
    html = html.replace(open, (m) => '\n' + m);
    html = html.replace(close, (m) => m + '\n');
  });

  const wordStyles = `
    body {
      font-family: Calibri, Arial, sans-serif;
      font-size: 11pt;
      line-height: 1.5;
      color: #000000;
      margin: 0;
      padding: 0;
    }
    h1 { font-size: 20pt; font-weight: bold; margin: 18pt 0 6pt 0; color: #1a1a1a; }
    h2 { font-size: 16pt; font-weight: bold; margin: 14pt 0 4pt 0; color: #1a1a1a; }
    h3 { font-size: 13pt; font-weight: bold; margin: 12pt 0 4pt 0; color: #1a1a1a; }
    h4 { font-size: 11pt; font-weight: bold; margin: 10pt 0 4pt 0; color: #1a1a1a; }
    h5 { font-size: 11pt; font-weight: bold; font-style: italic; margin: 10pt 0 4pt 0; }
    h6 { font-size: 10pt; font-weight: bold; margin: 8pt 0 4pt 0; color: #444444; }
    p  { margin: 0 0 8pt 0; }
    ul, ol { margin: 6pt 0 6pt 0; padding-left: 24pt; }
    li { margin-bottom: 3pt; }
    blockquote {
      margin: 8pt 0 8pt 18pt;
      padding: 6pt 12pt;
      border-left: 3pt solid #cccccc;
      color: #555555;
      font-style: italic;
    }
    pre {
      background: #f5f5f5;
      border: 1pt solid #dddddd;
      padding: 8pt 10pt;
      margin: 8pt 0;
      font-family: "Courier New", Courier, monospace;
      font-size: 9pt;
      white-space: pre-wrap;
      word-break: break-word;
    }
    code {
      font-family: "Courier New", Courier, monospace;
      font-size: 9pt;
      background: #f5f5f5;
      padding: 1pt 3pt;
    }
    table {
      border-collapse: collapse;
      width: 100%;
      margin: 8pt 0;
    }
    th, td {
      border: 1pt solid #cccccc;
      padding: 5pt 8pt;
      text-align: left;
      vertical-align: top;
    }
    th {
      background: #f0f0f0;
      font-weight: bold;
    }
    a { color: #1155cc; }
    strong { font-weight: bold; }
    em { font-style: italic; }
    hr { border: none; border-top: 1pt solid #cccccc; margin: 12pt 0; }
  `;

  return `<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <style>${wordStyles}</style>
</head>
<body>
${html}
</body>
</html>`;
}

// ── Helper: build PDF HTML ────────────────────────────────────────────────────

function buildPdfHtml(bodyHtml, title) {
  return `<!DOCTYPE html>
<html>
<head>
  <meta charset="UTF-8">
  <title>${escapeHtml(title)}</title>
  <style>
    @page {
      size: A4;
      margin: 25mm 20mm 25mm 20mm;
    }
    * { box-sizing: border-box; }
    body {
      font-family: 'Segoe UI', Calibri, Arial, sans-serif;
      font-size: 11pt;
      line-height: 1.6;
      color: #1a1a1a;
      margin: 0;
      padding: 0;
    }
    h1 { font-size: 22pt; font-weight: 700; margin: 0 0 10pt 0; color: #111; border-bottom: 1.5pt solid #ddd; padding-bottom: 6pt; }
    h2 { font-size: 16pt; font-weight: 700; margin: 16pt 0 6pt 0; color: #222; }
    h3 { font-size: 13pt; font-weight: 600; margin: 12pt 0 4pt 0; color: #333; }
    h4 { font-size: 11pt; font-weight: 600; margin: 10pt 0 4pt 0; }
    h5 { font-size: 11pt; font-weight: 600; font-style: italic; margin: 10pt 0 4pt 0; }
    h6 { font-size: 10pt; font-weight: 600; color: #555; margin: 8pt 0 4pt 0; }
    p  { margin: 0 0 8pt 0; }
    ul, ol { margin: 4pt 0 8pt 0; padding-left: 20pt; }
    li { margin-bottom: 3pt; }
    blockquote {
      margin: 8pt 0 8pt 0;
      padding: 6pt 14pt;
      border-left: 3pt solid #aaa;
      color: #555;
      font-style: italic;
      background: #fafafa;
    }
    pre {
      background: #f6f6f6;
      border: 1pt solid #ddd;
      border-radius: 3pt;
      padding: 10pt 12pt;
      margin: 8pt 0;
      font-family: 'Courier New', Courier, monospace;
      font-size: 9pt;
      white-space: pre-wrap;
      word-break: break-all;
      page-break-inside: avoid;
    }
    code {
      font-family: 'Courier New', Courier, monospace;
      font-size: 9pt;
      background: #f0f0f0;
      padding: 1pt 4pt;
      border-radius: 2pt;
    }
    pre code { background: none; padding: 0; }
    table {
      border-collapse: collapse;
      width: 100%;
      margin: 8pt 0;
      font-size: 10pt;
      page-break-inside: avoid;
    }
    th, td {
      border: 0.75pt solid #ccc;
      padding: 5pt 8pt;
      text-align: left;
      vertical-align: top;
    }
    th { background: #f0f0f0; font-weight: 600; }
    tr:nth-child(even) td { background: #fafafa; }
    a { color: #1155cc; text-decoration: underline; }
    strong { font-weight: 700; }
    em { font-style: italic; }
    hr { border: none; border-top: 1pt solid #ccc; margin: 14pt 0; }
    img { max-width: 100%; height: auto; }
  </style>
</head>
<body>
${bodyHtml}
</body>
</html>`;
}

function escapeHtml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// ── Helper: extract document identifier from Outline URL ─────────────────────

/**
 * Outline URLs look like:
 *   https://app.outline.so/doc/my-doc-title-Abc123XYZ
 *   https://your-instance.com/doc/slug-abc123
 *
 * Returns { fullSlug, urlId } where:
 *   fullSlug — the entire path segment (e.g. "my-doc-title-Abc123XYZ")
 *   urlId    — the last hyphen-separated part (e.g. "Abc123XYZ"), or the
 *              full slug itself if it's a UUID or has no hyphens
 *
 * The API is tried with both values so we handle all Outline URL formats.
 */
function extractDocIdentifiers(url) {
  try {
    const parsed = new URL(url);
    const segments = parsed.pathname.split('/').filter(Boolean);

    // Find the slug segment (segment after "doc", or the last segment)
    const docIndex = segments.indexOf('doc');
    let fullSlug;
    if (docIndex !== -1 && segments[docIndex + 1]) {
      fullSlug = segments[docIndex + 1];
    } else {
      fullSlug = segments[segments.length - 1] || null;
    }

    if (!fullSlug) return null;

    // If it's already a UUID, both values are the same
    if (/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(fullSlug)) {
      return { fullSlug, urlId: fullSlug };
    }

    // Extract the urlId: last hyphen-separated segment
    const parts = fullSlug.split('-');
    const urlId = parts[parts.length - 1];

    return { fullSlug, urlId };
  } catch {
    return null;
  }
}

// ── Helper: fetch document from Outline API ───────────────────────────────────

/**
 * Calls documents.info with a given id value.
 * Returns the document data object, or null if not found.
 * Throws on auth errors or network failures.
 */
async function callDocumentsInfo(id, headers) {
  try {
    const res = await axios.post(
      `${OUTLINE_API_URL}/documents.info`,
      { id },
      { headers }
    );
    // Outline returns { ok: true, data: {...} } on success
    // and { ok: false, error: "not_found" } (still HTTP 200) on miss
    if (res.data?.ok === false || !res.data?.data) {
      return null;
    }
    return res.data.data;
  } catch (err) {
    const status = err.response?.status;
    if (status === 401 || status === 403) {
      throw Object.assign(new Error('Outline API authentication failed. Check your API token.'), { status: 401 });
    }
    // Any other HTTP error → treat as not found so we can try fallbacks
    return null;
  }
}

async function fetchOutlineDocument(fullSlug, urlId) {
  if (!OUTLINE_API_URL || !OUTLINE_API_TOKEN) {
    throw Object.assign(new Error('Server is not configured with Outline API credentials.'), { status: 500 });
  }

  const headers = {
    Authorization: `Bearer ${OUTLINE_API_TOKEN}`,
    'Content-Type': 'application/json',
  };

  // Build a deduplicated list of identifiers to try, in priority order:
  //   1. the extracted urlId (last hyphen segment)
  //   2. the full slug (entire path segment)
  // This covers both new and old Outline URL formats.
  const candidates = [...new Set([urlId, fullSlug].filter(Boolean))];

  let docData = null;
  for (const candidate of candidates) {
    docData = await callDocumentsInfo(candidate, headers);
    if (docData) break;
  }

  if (!docData) {
    throw Object.assign(
      new Error('Document not found. Check the URL and ensure your API token has access to this document.'),
      { status: 404 }
    );
  }

  // Prefer the markdown text field; fall back to documents.export
  let markdown = docData.text || '';

  if (!markdown.trim()) {
    try {
      const exportRes = await axios.post(
        `${OUTLINE_API_URL}/documents.export`,
        { id: docData.id },
        { headers }
      );
      // export endpoint returns { ok: true, data: "markdown string" }
      markdown = exportRes.data?.data || '';
    } catch {
      // ignore — we'll handle empty content below
    }
  }

  return {
    id: docData.id,
    title: docData.title || 'Untitled',
    markdown: markdown.trim(),
  };
}

// ── File cleanup: remove files older than 1 hour ─────────────────────────────

function cleanOldFiles() {
  const ONE_HOUR = 60 * 60 * 1000;
  try {
    const files = fs.readdirSync(DOWNLOADS_DIR);
    const now = Date.now();
    files.forEach((file) => {
      if (file === '.gitkeep') return;
      const filePath = path.join(DOWNLOADS_DIR, file);
      try {
        const stat = fs.statSync(filePath);
        if (now - stat.mtimeMs > ONE_HOUR) {
          fs.unlinkSync(filePath);
        }
      } catch {
        // ignore individual file errors
      }
    });
  } catch {
    // ignore if directory read fails
  }
}

// Run cleanup every 15 minutes
setInterval(cleanOldFiles, 15 * 60 * 1000);

// ── Middleware ────────────────────────────────────────────────────────────────

app.use(express.json());
app.use(express.static(path.join(__dirname, 'public')));
app.use('/downloads', express.static(DOWNLOADS_DIR));

// ── POST /export ──────────────────────────────────────────────────────────────

app.post('/export', async (req, res) => {
  const { url } = req.body || {};

  // Validate input
  if (!url || typeof url !== 'string' || !url.trim()) {
    return res.status(400).json({ error: 'Missing or invalid "url" field in request body.' });
  }

  let parsedUrl;
  try {
    parsedUrl = new URL(url.trim());
  } catch {
    return res.status(400).json({ error: 'Invalid URL. Please provide a full Outline document URL.' });
  }

  const identifiers = extractDocIdentifiers(parsedUrl.href);
  if (!identifiers) {
    return res.status(400).json({ error: 'Could not extract document identifier from the URL.' });
  }

  // Fetch document — try urlId first, then full slug as fallback
  let doc;
  try {
    doc = await fetchOutlineDocument(identifiers.fullSlug, identifiers.urlId);
  } catch (err) {
    return res.status(err.status || 500).json({ error: err.message });
  }

  if (!doc.markdown) {
    return res.status(422).json({ error: 'The document appears to be empty or has no exportable content.' });
  }

  // Unique filename prefix
  const timestamp = Date.now();
  const safeTitle = doc.title.replace(/[^a-z0-9_\-]/gi, '_').replace(/__+/g, '_').substring(0, 60);
  const prefix = `${safeTitle}_${timestamp}`;

  const mdPath   = path.join(DOWNLOADS_DIR, `${prefix}.md`);
  const docxPath = path.join(DOWNLOADS_DIR, `${prefix}.docx`);
  const pdfPath  = path.join(DOWNLOADS_DIR, `${prefix}.pdf`);

  // ── 1. Save Markdown ────────────────────────────────────────────────────────
  try {
    fs.writeFileSync(mdPath, doc.markdown, 'utf8');
  } catch (err) {
    return res.status(500).json({ error: `Failed to save Markdown file: ${err.message}` });
  }

  // ── 2. Markdown → HTML ──────────────────────────────────────────────────────
  let bodyHtml;
  try {
    bodyHtml = md.render(doc.markdown);
  } catch (err) {
    return res.status(500).json({ error: `Markdown conversion failed: ${err.message}` });
  }

  // ── 3. HTML → DOCX ──────────────────────────────────────────────────────────
  try {
    const docxHtml = cleanHtmlForDocx(bodyHtml);
    const docxBuffer = await HTMLtoDOCX(docxHtml, null, {
      orientation: 'portrait',
      margins: {
        top:    720,  // twips — 0.5 in
        right:  720,
        bottom: 720,
        left:   1080, // 0.75 in
      },
      font: 'Calibri',
      fontSize: 22, // half-points (22 = 11pt)
      table: { row: { cantSplit: true } },
    });
    fs.writeFileSync(docxPath, docxBuffer);
  } catch (err) {
    return res.status(500).json({ error: `DOCX conversion failed: ${err.message}` });
  }

  // ── 4. HTML → PDF via Puppeteer ─────────────────────────────────────────────
  // PDF generation is non-blocking — if Chrome/Puppeteer isn't available,
  // DOCX and MD are still returned. pdfError is surfaced to the client.
  let pdfError = null;
  let browser;
  try {
    // Resolve the exact Chrome executable path that Puppeteer downloaded.
    // This avoids "Could not find Chrome" errors when the cache path differs
    // from what Puppeteer expects at runtime.
    let executablePath;
    try {
      executablePath = puppeteer.executablePath();
    } catch {
      // executablePath() throws if Chrome hasn't been installed yet —
      // in that case fall back to letting Puppeteer auto-detect.
      executablePath = undefined;
    }

    browser = await puppeteer.launch({
      headless: true,
      executablePath,
      args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage'],
    });
    const page = await browser.newPage();
    const pdfHtml = buildPdfHtml(bodyHtml, doc.title);
    await page.setContent(pdfHtml, { waitUntil: 'networkidle0' });
    await page.pdf({
      path: pdfPath,
      format: 'A4',
      printBackground: true,
      margin: { top: '25mm', right: '20mm', bottom: '25mm', left: '20mm' },
      displayHeaderFooter: true,
      headerTemplate: '<div></div>',
      footerTemplate: `<div style="font-size:8pt;color:#888;width:100%;text-align:center;padding:0 20mm;">
        <span class="pageNumber"></span> / <span class="totalPages"></span>
      </div>`,
    });
  } catch (err) {
    pdfError = err.message;
    console.error('[PDF] Generation failed:', err.message);
    // Remove partial PDF file if it was created
    try { fs.unlinkSync(pdfPath); } catch { /* ignore */ }
  } finally {
    if (browser) { try { await browser.close(); } catch { /* ignore */ } }
  }

  // ── Respond with download links ─────────────────────────────────────────────
  return res.json({
    title: doc.title,
    docx: `/downloads/${path.basename(docxPath)}`,
    pdf:  pdfError ? null : `/downloads/${path.basename(pdfPath)}`,
    md:   `/downloads/${path.basename(mdPath)}`,
    pdfError: pdfError || undefined,
  });
});

// ── GET /debug-api — diagnose Outline API connectivity ───────────────────────
// Usage: GET /debug-api?url=https://your-instance.com/doc/your-slug
// Returns the raw API response so you can see what Outline is sending back.

app.get('/debug-api', async (req, res) => {
  const url = req.query.url;
  if (!url) {
    return res.json({ error: 'Pass ?url= with your document URL' });
  }

  const identifiers = extractDocIdentifiers(url);
  const result = {
    input: url,
    identifiers,
    OUTLINE_API_URL,
    hasToken: !!OUTLINE_API_TOKEN,
    attempts: [],
  };

  if (!OUTLINE_API_URL || !OUTLINE_API_TOKEN) {
    result.error = 'Missing OUTLINE_API_URL or OUTLINE_API_TOKEN in .env';
    return res.json(result);
  }

  const headers = {
    Authorization: `Bearer ${OUTLINE_API_TOKEN}`,
    'Content-Type': 'application/json',
  };

  const candidates = identifiers
    ? [...new Set([identifiers.urlId, identifiers.fullSlug].filter(Boolean))]
    : [];

  for (const candidate of candidates) {
    try {
      const apiRes = await axios.post(
        `${OUTLINE_API_URL}/documents.info`,
        { id: candidate },
        { headers }
      );
      result.attempts.push({ id: candidate, status: apiRes.status, data: apiRes.data });
    } catch (err) {
      result.attempts.push({
        id: candidate,
        status: err.response?.status,
        data: err.response?.data,
        error: err.message,
      });
    }
  }

  return res.json(result);
});

// ── 404 handler for API routes ────────────────────────────────────────────────

app.use('/api', (req, res) => {
  res.status(404).json({ error: 'Not found.' });
});

// ── Start server ──────────────────────────────────────────────────────────────

app.listen(PORT, () => {
  console.log(`Outline Exporter running on http://localhost:${PORT}`);
  if (!OUTLINE_API_URL || !OUTLINE_API_TOKEN) {
    console.warn('⚠  WARNING: OUTLINE_API_URL or OUTLINE_API_TOKEN is not set. Copy .env.example → .env and fill in your credentials.');
  }
});