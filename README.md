# Outline Exporter

A lightweight Node.js application that converts [Outline](https://www.getoutline.com/) documents into clean **Word (.docx)**, **PDF**, and **Markdown** files via a simple web interface.

---

## Requirements

- **Node.js** 18 or later (LTS recommended)
- An Outline instance with API access
- An Outline API token

> **Note:** On first `npm install`, Puppeteer will download a bundled Chromium browser (~170 MB). This is required for PDF generation.

---

## Setup

### 1. Clone / copy the project

```bash
git clone <your-repo-url>
cd outline-exporter
```

### 2. Install dependencies

```bash
npm install
```

### 3. Configure environment variables

Copy the example env file and fill in your credentials:

```bash
cp .env.example .env
```

Edit `.env`:

```env
OUTLINE_API_URL=https://your-outline-instance.com/api
OUTLINE_API_TOKEN=your_api_token_here
PORT=3000
```

**How to get an API token:**
1. Log into your Outline instance
2. Go to **Settings → API Tokens**
3. Create a new token and copy it

### 4. Start the server

```bash
# Production
npm start

# Development (auto-restarts on file changes — Node 18+)
npm run dev
```

The app will be available at **http://localhost:3000**

---

## Usage

1. Open **http://localhost:3000** in your browser
2. Paste the full URL of any Outline document (e.g. `https://your-instance.com/doc/my-document-Abc123`)
3. Click **Export Document**
4. Download the generated **DOCX**, **PDF**, or **Markdown** files

Files are automatically deleted after **1 hour**.

---

## API

### `POST /export`

Export an Outline document by URL.

**Request body:**
```json
{
  "url": "https://your-outline-instance.com/doc/your-document-slug"
}
```

**Success response (`200`):**
```json
{
  "title": "Document Title",
  "docx": "/downloads/Document_Title_1234567890.docx",
  "pdf":  "/downloads/Document_Title_1234567890.pdf",
  "md":   "/downloads/Document_Title_1234567890.md"
}
```

**Error response:**
```json
{
  "error": "Human-readable error message"
}
```

| Status | Meaning |
|--------|---------|
| `400`  | Invalid or missing URL |
| `401`  | Outline API authentication failed |
| `404`  | Document not found |
| `422`  | Document is empty |
| `500`  | Server / conversion error |
| `502`  | Upstream Outline API error |

### `GET /downloads/:filename`

Serve a previously generated file. Files expire after 1 hour.

---

## Project Structure

```
outline-exporter/
├── server.js          ← Express server & export logic
├── package.json
├── .env.example       ← Environment variable template
├── README.md
├── public/
│   ├── index.html     ← Single-page web UI
│   ├── style.css      ← UI styles
│   └── app.js         ← Frontend JavaScript
└── downloads/         ← Generated files (auto-cleaned)
```

---

## How It Works

1. **URL Parsing** — Extracts the document slug/ID from the Outline URL
2. **API Fetch** — Calls `POST /documents.info` (falls back to `POST /documents.export`)
3. **Markdown → HTML** — Rendered via `markdown-it` with tables, code blocks, typographer enabled
4. **HTML → DOCX** — Converted via `html-docx-js` after `cleanHtmlForDocx()` pre-processing for clean Word spacing
5. **HTML → PDF** — Rendered via Puppeteer with A4 layout, proper margins, and page numbers
6. **File Cleanup** — A background job runs every 15 minutes, deleting files older than 1 hour

---

## Formatting Preserved

| Element | DOCX | PDF |
|---------|------|-----|
| H1 – H6 headings | ✅ | ✅ |
| Bold / italic | ✅ | ✅ |
| Bullet & numbered lists | ✅ | ✅ |
| Blockquotes | ✅ | ✅ |
| Code blocks | ✅ | ✅ |
| Inline code | ✅ | ✅ |
| Tables | ✅ | ✅ |
| Horizontal rules | ✅ | ✅ |
| Links | ✅ | ✅ |

---

## Troubleshooting

**"Outline API authentication failed"**
→ Check your `OUTLINE_API_TOKEN` in `.env`. Make sure the token hasn't expired.

**"Document not found"**
→ Verify the URL is correct and that your API token has read access to the document.

**PDF generation is slow**
→ Puppeteer launches a full Chromium instance for each export. This is normal; typical generation takes 2–5 seconds.

**Puppeteer fails on Linux/Docker**
→ Add these dependencies:
```bash
apt-get install -y libgbm-dev libnss3 libatk-bridge2.0-0 libx11-xcb1 libxcomposite1 libxcursor1 libxdamage1 libxi6 libxtst6 libappindicator3-1 libasound2
```
Or set `PUPPETEER_SKIP_CHROMIUM_DOWNLOAD=true` and point to a system Chromium via `executablePath` in `server.js`.

---

## License

MIT