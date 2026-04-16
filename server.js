'use strict';

require('dotenv').config();

const express = require('express');
const axios = require('axios');
const fs = require('fs');
const path = require('path');
const os = require('os');
const MarkdownIt = require('markdown-it');
const htmlDocx = require('html-docx-js');
const puppeteer = require('puppeteer');

const app = express();
const PORT = process.env.PORT || 3000;

const OUTLINE_API_URL = (process.env.OUTLINE_API_URL || '').replace(/\/$/, '');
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
 * Outline URLs typically look like:
 *   https://app.outline.so/doc/my-doc-title-Abc123XYZ
 *   https://your-instance.com/doc/slug-abc123
 *
 * We extract the last path segment (which may be a slug like "my-doc-Abc123"
 * or a bare UUID). Outline's API accepts both as the "id" param for
 * documents.info.
 */
function extractDocIdentifier(url) {
  try {
    const parsed = new URL(url);
    const segments = parsed.pathname.split('/').filter(Boolean);
    // Find the segment after "doc" if present, otherwise take the last segment
    const docIndex = segments.indexOf('doc');
    if (docIndex !== -1 && segments[docIndex + 1]) {
      return segments[docIndex + 1];
    }
    return segments[segments.length - 1] || null;
  } catch {
    return null;
  }
}

// ── Helper: fetch document from Outline API ───────────────────────────────────

async function fetchOutlineDocument(identifier) {
  if (!OUTLINE_API_URL || !OUTLINE_API_TOKEN) {
    throw Object.assign(new Error('Server is not configured with Outline API credentials.'), { status: 500 });
  }

  const headers = {
    Authorization: `Bearer ${OUTLINE_API_TOKEN}`,
    'Content-Type': 'application/json',
  };

  // Try documents.info first — works with id or urlId/slug
  let docData;
  try {
    const infoRes = await axios.post(
      `${OUTLINE_API_URL}/documents.info`,
      { id: identifier },
      { headers }
    );
    docData = infoRes.data?.data;
  } catch (err) {
    const status = err.response?.status;
    if (status === 401 || status === 403) {
      throw Object.assign(new Error('Outline API authentication failed. Check your API token.'), { status: 401 });
    }
    if (status === 404) {
      throw Object.assign(new Error('Document not found. Verify the URL and that the token has access.'), { status: 404 });
    }
    throw Object.assign(new Error(`Outline API error: ${err.message}`), { status: 502 });
  }

  if (!docData) {
    throw Object.assign(new Error('Document not found.'), { status: 404 });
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

  const identifier = extractDocIdentifier(parsedUrl.href);
  if (!identifier) {
    return res.status(400).json({ error: 'Could not extract document identifier from the URL.' });
  }

  // Fetch document
  let doc;
  try {
    doc = await fetchOutlineDocument(identifier);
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
    const docxBuffer = htmlDocx.asBlob(docxHtml, {
      orientation: 'portrait',
      margins: { top: 720, right: 720, bottom: 720, left: 1080 }, // twips (720 = 0.5in, 1080 = 0.75in)
    });
    // html-docx-js returns a Blob in browser context; in Node it may return a Buffer-like object
    if (Buffer.isBuffer(docxBuffer)) {
      fs.writeFileSync(docxPath, docxBuffer);
    } else if (docxBuffer && typeof docxBuffer.arrayBuffer === 'function') {
      const ab = await docxBuffer.arrayBuffer();
      fs.writeFileSync(docxPath, Buffer.from(ab));
    } else {
      fs.writeFileSync(docxPath, Buffer.from(docxBuffer));
    }
  } catch (err) {
    return res.status(500).json({ error: `DOCX conversion failed: ${err.message}` });
  }

  // ── 4. HTML → PDF via Puppeteer ─────────────────────────────────────────────
  let browser;
  try {
    browser = await puppeteer.launch({
      headless: true,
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
    return res.status(500).json({ error: `PDF generation failed: ${err.message}` });
  } finally {
    if (browser) await browser.close();
  }

  // ── Respond with download links ─────────────────────────────────────────────
  return res.json({
    title: doc.title,
    docx: `/downloads/${path.basename(docxPath)}`,
    pdf:  `/downloads/${path.basename(pdfPath)}`,
    md:   `/downloads/${path.basename(mdPath)}`,
  });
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