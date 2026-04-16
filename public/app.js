'use strict';

(function () {
  const form      = document.getElementById('exportForm');
  const urlInput  = document.getElementById('urlInput');
  const exportBtn = document.getElementById('exportBtn');
  const errorBox  = document.getElementById('errorBox');
  const errorMsg  = document.getElementById('errorMessage');
  const resultBox = document.getElementById('resultBox');
  const docTitle  = document.getElementById('docTitle');
  const dlDocx    = document.getElementById('dlDocx');
  const dlPdf     = document.getElementById('dlPdf');
  const dlMd      = document.getElementById('dlMd');

  // ── State helpers ──────────────────────────────────────────────────────────

  function setLoading(on) {
    exportBtn.disabled = on;
    exportBtn.classList.toggle('loading', on);
    urlInput.disabled = on;
  }

  function showError(message) {
    errorMsg.textContent = message;
    errorBox.hidden = false;
    resultBox.hidden = true;
  }

  function hideError() {
    errorBox.hidden = true;
    urlInput.classList.remove('invalid');
  }

  function showResult(data) {
    docTitle.textContent = data.title || 'Document';

    // Set meaningful download filenames
    const base = (data.title || 'document').replace(/[^a-z0-9_\- ]/gi, '_').trim();

    dlDocx.href     = data.docx || '#';
    dlDocx.download = `${base}.docx`;

    dlMd.href     = data.md || '#';
    dlMd.download = `${base}.md`;

    // PDF may be unavailable if Chrome/Puppeteer isn't installed on the server
    if (data.pdf) {
      dlPdf.href     = data.pdf;
      dlPdf.download = `${base}.pdf`;
      dlPdf.classList.remove('dl-unavailable');
      dlPdf.removeAttribute('title');
    } else {
      dlPdf.href  = '#';
      dlPdf.classList.add('dl-unavailable');
      dlPdf.setAttribute('title', data.pdfError
        ? `PDF unavailable: ${data.pdfError}`
        : 'PDF unavailable — Chrome not installed on server');
    }

    resultBox.hidden = false;
    resultBox.scrollIntoView({ behavior: 'smooth', block: 'nearest' });

    // Show a non-blocking warning if PDF failed
    if (data.pdfError) {
      const note = document.getElementById('pdfWarning');
      if (note) {
        note.textContent = `⚠ PDF skipped — ${data.pdfError.includes('Chrome') ? 'Chrome is not installed on the server. Run: npx puppeteer browsers install chrome' : data.pdfError}`;
        note.hidden = false;
      }
    }
  }

  // ── Basic client-side URL validation ──────────────────────────────────────

  function isValidUrl(value) {
    // Accept anything that starts with http:// or https:// and has some content after
    return /^https?:\/\/.+/i.test(value);
  }

  // ── Form submit ────────────────────────────────────────────────────────────

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    hideError();
    resultBox.hidden = true;

    let url = urlInput.value.trim();

    if (!url) {
      urlInput.classList.add('invalid');
      showError('Please enter an Outline document URL.');
      urlInput.focus();
      return;
    }

    // Auto-prepend https:// if the user forgot
    if (!/^https?:\/\//i.test(url)) {
      url = 'https://' + url;
      urlInput.value = url;
    }

    if (!isValidUrl(url)) {
      urlInput.classList.add('invalid');
      showError('That doesn\'t look like a valid URL. Make sure to include https://');
      urlInput.focus();
      return;
    }

    setLoading(true);

    try {
      const response = await fetch('/export', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ url }),
      });

      const data = await response.json();

      if (!response.ok) {
        showError(data.error || `Server error (${response.status}). Please try again.`);
        return;
      }

      showResult(data);
    } catch (err) {
      showError('Network error — could not reach the server. Is it running?');
    } finally {
      setLoading(false);
    }
  });

  // Clear invalid state when user starts typing again
  urlInput.addEventListener('input', () => {
    urlInput.classList.remove('invalid');
    if (!errorBox.hidden) hideError();
  });
})();