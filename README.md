# Outline Exporter

A self-hosted web application that converts your [Outline](https://www.getoutline.com/) documents into clean, professional **Word (.docx)**, **PDF**, and **Markdown** files — with a single click.

Paste an Outline document URL, click **Export**, and download your files. That's it.

---

## Features

- 📄 **Word (.docx)** — Clean formatting with proper headings, lists, tables, code blocks, and margins. Ready for editing in Microsoft Word or Google Docs.
- 🖨️ **PDF** — Professional A4 layout with page numbers, proper margins, and print-ready styling via Puppeteer.
- 📝 **Markdown** — Raw Markdown source exactly as stored in Outline.
- 🔒 **Self-hosted** — Your documents never leave your own server.
- ⏱️ **Auto-cleanup** — Generated files are automatically deleted after 1 hour.
- 🛡️ **0 known vulnerabilities** — Clean dependency audit.

---

## How It Works

1. You paste an Outline document URL into the web UI
2. The server extracts the document ID from the URL
3. It fetches the document content via the Outline REST API
4. It converts Markdown → HTML → DOCX and HTML → PDF
5. Download links are returned instantly

---

## Requirements

| Requirement | Version |
|-------------|---------|
| Node.js | 18 or later (LTS recommended) |
| npm | Included with Node.js |
| An Outline instance | Self-hosted or Outline Cloud |
| An Outline API token | See setup instructions below |

> **Linux/Ubuntu servers:** The PDF generator (Puppeteer/Chrome) requires some system libraries. See the [Troubleshooting](#troubleshooting) section.

---

## Setup

### 1. Get the code

```bash
git clone https://github.com/your-username/outline-exporter.git
cd outline-exporter
```

Or just copy the project folder to your server.

### 2. Install dependencies

```bash
npm install
```

This will:
- Install all Node.js packages
- Automatically download the Chromium browser for PDF generation (~170 MB on first run)

### 3. Create your environment file

```bash
cp .env.example .env
```

Open `.env` in a text editor and fill in your values:

```env
# The base URL of your Outline instance (with or without /api — both work)
OUTLINE_API_URL=https://your-outline-instance.com

# Your Outline API token (see instructions below)
OUTLINE_API_TOKEN=ol_api_xxxxxxxxxxxxxxxxxxxx

# Port to run the server on (optional, defaults to 3000)
PORT=3000
```

### 4. Get an Outline API token

1. Log into your Outline instance
2. Click your avatar → **Settings**
3. Go to **API Tokens** in the left sidebar
4. Click **New token**, give it a name (e.g. "Exporter"), and copy the token
5. Paste it into your `.env` file as `OUTLINE_API_TOKEN`

>**Keep your API token secret.** It grants read access to your Outline workspace. Never commit your `.env` file to version control — it's already listed in `.gitignore`.

### 5. Start the server

```bash
# Production
npm start

# Development (auto-restarts when you save files)
npm run dev
```

Open your browser to **http://localhost:3000**

---

## Usage

1. Open **http://localhost:3000** (or your server's address)
2. In Outline, open any document and copy its URL from the browser address bar
   - Example: `https://your-instance.com/doc/employee-handbook-Abc123XYZ`
3. Paste the URL into the **Document URL** field
4. Click **Export Document**
5. Wait a few seconds while the files are generated
6. Download your **Word Document**, **PDF**, or **Markdown Source**

Files are available for **1 hour** after export, then automatically deleted.

---

## Deploying to a Server

### Running on a VM / VPS (Ubuntu)

```bash
# Install Node.js 20 LTS
curl -fsSL https://deb.nodesource.com/setup_20.x | sudo -E bash -
sudo apt-get install -y nodejs

# Install Chromium system dependencies (required for PDF generation)
sudo apt-get install -y \
  libgbm-dev libnss3 libatk-bridge2.0-0 libx11-xcb1 \
  libxcomposite1 libxcursor1 libxdamage1 libxi6 \
  libxtst6 libasound2

# Clone and set up
git clone https://github.com/your-username/outline-exporter.git
cd outline-exporter
npm install
cp .env.example .env
# Edit .env with your credentials
nano .env

# Start
npm start
```

### Running with PM2 (recommended for production)

[PM2](https://pm2.keymetrics.io/) keeps the server running in the background and restarts it if it crashes.

```bash
npm install -g pm2
pm2 start server.js --name outline-exporter
pm2 save
pm2 startup   # follow the instructions to auto-start on boot
```

### Running with Docker

```dockerfile
FROM node:20-slim

# Install Chromium dependencies
RUN apt-get update && apt-get install -y \
    libgbm-dev libnss3 libatk-bridge2.0-0 libx11-xcb1 \
    libxcomposite1 libxcursor1 libxdamage1 libxi6 \
    libxtst6 libasound2 wget \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY package*.json ./
RUN npm install
COPY . .

EXPOSE 3000
CMD ["node", "server.js"]
```

```bash
docker build -t outline-exporter .
docker run -d -p 3000:3000 --env-file .env outline-exporter
```

---

## API Reference

The server exposes a simple REST API if you want to integrate with other tools.

### `POST /export`

Export a document by its Outline URL.

**Request:**
```http
POST /export
Content-Type: application/json

{
  "url": "https://your-outline-instance.com/doc/your-document-slug"
}
```

**Success response (`200 OK`):**
```json
{
  "title": "Employee Handbook",
  "docx": "/downloads/Employee_Handbook_1713230400000.docx",
  "pdf":  "/downloads/Employee_Handbook_1713230400000.pdf",
  "md":   "/downloads/Employee_Handbook_1713230400000.md"
}
```

> If PDF generation fails (e.g. Chrome not installed), `pdf` will be `null` and a `pdfError` field will contain the reason. DOCX and Markdown are still returned.

**Error response:**
```json
{
  "error": "Human-readable description of what went wrong"
}
```

| HTTP Status | Meaning |
|-------------|---------|
| `400` | Missing or invalid URL |
| `401` | Outline API token is invalid or expired |
| `404` | Document not found (check URL and token permissions) |
| `422` | Document is empty |
| `500` | Server error (conversion failed) |
| `502` | Upstream Outline API error |

### `GET /downloads/:filename`

Download a previously generated file. Returns the file directly.

Files expire after 1 hour.

### `GET /debug-api?url=<document-url>`

Diagnostic endpoint. Shows exactly what identifiers are extracted from the URL and what the Outline API returns. Useful for troubleshooting "document not found" errors.

```bash
curl "http://localhost:3000/debug-api?url=https://your-instance.com/doc/my-doc-Abc123"
```

---

## Project Structure

```
outline-exporter/
├── server.js          ← Express server, API endpoint, conversion logic
├── package.json       ← Dependencies and npm scripts
├── .env.example       ← Template for environment variables (safe to commit)
├── .env               ← Your actual credentials (never commit this)
├── .gitignore
├── README.md
├── public/
│   ├── index.html     ← Single-page web UI
│   ├── style.css      ← UI styles
│   └── app.js         ← Frontend JavaScript
└── downloads/         ← Temporary export files (auto-cleaned every 15 min)
```

---

## Formatting Preserved

| Element | DOCX | PDF |
|---------|:----:|:---:|
| H1 – H6 headings | ✅ | ✅ |
| Bold & italic | ✅ | ✅ |
| Bullet lists | ✅ | ✅ |
| Numbered lists | ✅ | ✅ |
| Blockquotes | ✅ | ✅ |
| Code blocks | ✅ | ✅ |
| Inline code | ✅ | ✅ |
| Tables | ✅ | ✅ |
| Horizontal rules | ✅ | ✅ |
| Hyperlinks | ✅ | ✅ |

---



## Troubleshooting

### "Document not found"

- Make sure the URL is complete and copied from your browser's address bar
- Confirm your API token has access to the document (try opening the doc while logged in as the token owner)
- Check that `OUTLINE_API_URL` in `.env` points to your Outline instance (e.g. `https://your-instance.com`)

### "Outline API authentication failed"

- Your `OUTLINE_API_TOKEN` is incorrect or expired
- Go to **Settings → API Tokens** in Outline and create a new one

### PDF fails — "Could not find Chrome"

Run this once in your project directory:

```bash
npx puppeteer browsers install chrome
```

If it still fails on Linux, install the required system libraries:

```bash
sudo apt-get install -y \
  libgbm-dev libnss3 libatk-bridge2.0-0 libx11-xcb1 \
  libxcomposite1 libxcursor1 libxdamage1 libxi6 \
  libxtst6 libasound2
```

> DOCX and Markdown will still export successfully even if PDF fails. The UI will show a warning.

### PDF generation is slow

Puppeteer launches a full Chromium browser instance for each export. Expect 3–8 seconds per document. This is normal and cannot be significantly reduced without switching to a paid PDF API.

### The DOCX looks different from the Outline document

Outline uses a rich editor (ProseMirror) with custom block types. The exporter converts the standard Markdown representation — most formatting is preserved, but complex custom blocks (e.g. embedded cards, mentions) may be simplified to plain text.

---

## Security

- Your `.env` file (containing your API token) is excluded from version control via `.gitignore`
- The server runs with no authentication by default — if you expose it to the internet, add a reverse proxy (nginx) with HTTPS and optionally IP allowlisting or HTTP basic auth
- Generated files are stored temporarily and automatically deleted after 1 hour
- `npm audit` reports **0 known vulnerabilities**

---

## License

MIT — free to use, modify, and distribute.