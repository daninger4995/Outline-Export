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
    dlDocx.href = data.docx;
    dlPdf.href  = data.pdf;
    dlMd.href   = data.md;

    // Set meaningful download filenames
    const base = (data.title || 'document').replace(/[^a-z0-9_\- ]/gi, '_').trim();
    dlDocx.download = `${base}.docx`;
    dlPdf.download  = `${base}.pdf`;
    dlMd.download   = `${base}.md`;

    resultBox.hidden = false;
    resultBox.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }

  // ── Basic client-side URL validation ──────────────────────────────────────

  function isValidUrl(value) {
    try {
      const u = new URL(value);
      return u.protocol === 'http:' || u.protocol === 'https:';
    } catch {
      return false;
    }
  }

  // ── Form submit ────────────────────────────────────────────────────────────

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    hideError();
    resultBox.hidden = true;

    const url = urlInput.value.trim();

    if (!url) {
      urlInput.classList.add('invalid');
      showError('Please enter an Outline document URL.');
      urlInput.focus();
      return;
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