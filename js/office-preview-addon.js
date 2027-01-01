// Add-on Pratinjau On-Demand DOCX (Kompres & Gabung) untuk Convertools7
(function () {
  if (window.__ctOfficePreviewAddon) return;
  window.__ctOfficePreviewAddon = true;

  function injectStyles() {
    if (document.getElementById('ct-office-preview-style')) return;
    const st = document.createElement('style');
    st.id = 'ct-office-preview-style';
    st.textContent = `
      .ct-docx-prev-wrap {
        margin: 0.9rem 0;
        border: 1px solid var(--border, #cbd5e1);
        border-radius: 12px;
        background: var(--surface-alt, #f8fafc);
        overflow: hidden;
      }
      .ct-docx-prev-bar {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 0.6rem;
        padding: 0.65rem 0.9rem;
        background: var(--surface, #ffffff);
        border-bottom: 1px solid var(--border, #e2e8f0);
        flex-wrap: wrap;
      }
      .ct-docx-prev-bar.collapsed {
        border-bottom: none;
      }
      .ct-docx-prev-title {
        font-size: 0.86rem;
        font-weight: 600;
        color: var(--text, #0f172a);
        display: flex;
        align-items: center;
        gap: 0.45rem;
      }
      .ct-docx-prev-actions {
        display: flex;
        align-items: center;
        gap: 0.45rem;
      }
      .ct-docx-prev-note {
        font-size: 0.78rem;
        color: var(--text-muted, #64748b);
        padding: 0.5rem 0.9rem;
        margin: 0;
        background: var(--surface-alt, #f8fafc);
      }
      .ct-docx-prev-status {
        font-size: 0.82rem;
        color: var(--text-muted, #64748b);
        padding: 0.9rem;
        text-align: center;
      }
      .ct-docx-prev-frame {
        display: block;
        width: 100%;
        height: 460px;
        border: 0;
        background: #e2e8f0;
      }
      @media (max-width: 580px) {
        .ct-docx-prev-frame {
          height: 380px;
        }
      }
    `;
    document.head.appendChild(st);
  }

  function isDocxBlobLink(dlBtn) {
    if (!dlBtn) return false;
    const href = dlBtn.getAttribute('href') || '';
    const dlName = (dlBtn.getAttribute('download') || '').toLowerCase();
    return href.startsWith('blob:') && dlName.endsWith('.docx');
  }

  function init() {
    const dlBtn = document.getElementById('docx-download-btn');
    const resBody = document.getElementById('docx-result-body');
    if (!dlBtn || !resBody) return;

    injectStyles();

    const wrap = document.createElement('div');
    wrap.id = 'ct-docx-preview-wrap';
    wrap.className = 'ct-docx-prev-wrap hidden';
    wrap.innerHTML = `
      <div class="ct-docx-prev-bar collapsed" id="ct-docx-prev-bar">
        <span class="ct-docx-prev-title">
          <svg width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M1 12s4-8 11-8 11 8 11 8-4 8-11 8-11-8-11-8z"/>
            <circle cx="12" cy="12" r="3"/>
          </svg>
          <span>Pratinjau Dokumen (.docx)</span>
        </span>
        <div class="ct-docx-prev-actions">
          <button type="button" id="ct-docx-prev-toggle" class="btn-outline btn-xs">Lihat Pratinjau</button>
          <button type="button" id="ct-docx-prev-close" class="btn-outline btn-xs hidden">Tutup</button>
        </div>
      </div>
      <p id="ct-docx-prev-note" class="ct-docx-prev-note">
        Dimuat hanya saat diminta agar proses tetap cepat dan hemat RAM di HP.
      </p>
      <div id="ct-docx-prev-status" class="ct-docx-prev-status hidden">Memuat pratinjau dokumen...</div>
      <div id="ct-docx-prev-stage" class="hidden"></div>
    `;

    dlBtn.parentNode.insertBefore(wrap, dlBtn);

    const barEl = wrap.querySelector('#ct-docx-prev-bar');
    const noteEl = wrap.querySelector('#ct-docx-prev-note');
    const toggleBtn = wrap.querySelector('#ct-docx-prev-toggle');
    const closeBtn = wrap.querySelector('#ct-docx-prev-close');
    const statusEl = wrap.querySelector('#ct-docx-prev-status');
    const stageEl = wrap.querySelector('#ct-docx-prev-stage');

    let lastHref = '';
    let isRendered = false;
    let isLoading = false;

    function clearStage() {
      stageEl.innerHTML = '';
      stageEl.classList.add('hidden');
      statusEl.classList.add('hidden');
      barEl.classList.add('collapsed');
      noteEl.classList.remove('hidden');
      toggleBtn.classList.remove('hidden');
      toggleBtn.textContent = 'Lihat Pratinjau';
      toggleBtn.disabled = false;
      closeBtn.classList.add('hidden');
      isRendered = false;
      isLoading = false;
    }

    function syncVisibility() {
      const visible = isDocxBlobLink(dlBtn);
      wrap.classList.toggle('hidden', !visible);
      const curHref = dlBtn.getAttribute('href') || '';
      if (curHref !== lastHref) {
        lastHref = curHref;
        clearStage();
      }
    }

    async function renderPreview() {
      if (isLoading || !isDocxBlobLink(dlBtn)) return;
      if (!window.docx || typeof window.docx.renderAsync !== 'function') {
        statusEl.textContent = 'Library docx-preview belum termuat. Coba muat ulang halaman.';
        statusEl.classList.remove('hidden');
        return;
      }

      const blobUrl = dlBtn.getAttribute('href');
      isLoading = true;
      toggleBtn.disabled = true;
      toggleBtn.textContent = 'Memuat...';
      noteEl.classList.add('hidden');
      barEl.classList.remove('collapsed');
      statusEl.textContent = 'Merender halaman Word...';
      statusEl.classList.remove('hidden');
      stageEl.innerHTML = '';
      stageEl.classList.add('hidden');

      try {
        const res = await fetch(blobUrl);
        if (!res.ok) throw new Error('Gagal membaca file hasil.');
        const arrayBuffer = await res.arrayBuffer();

        // Jika blob berubah saat loading berlangsung, batalkan
        if ((dlBtn.getAttribute('href') || '') !== blobUrl) return;

        const iframe = document.createElement('iframe');
        iframe.className = 'ct-docx-prev-frame';
        iframe.setAttribute('title', 'Pratinjau Dokumen Word');
        iframe.setAttribute('sandbox', 'allow-same-origin');

        await new Promise((resolve) => {
          let done = false;
          const finish = () => { if (!done) { done = true; resolve(); } };
          iframe.addEventListener('load', finish, { once: true });
          setTimeout(finish, 2500);
          iframe.srcdoc = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <style>
    html, body {
      margin: 0;
      padding: 0;
      background: #e2e8f0;
      font-family: Calibri, "Segoe UI", Arial, sans-serif;
    }
    .docx-wrapper {
      background: #e2e8f0 !important;
      padding: 12px 8px !important;
      display: flex !important;
      flex-direction: column;
      align-items: center;
      gap: 12px;
    }
    section.docx {
      background: #ffffff !important;
      box-shadow: 0 2px 10px rgba(15, 23, 42, 0.14) !important;
      margin: 0 auto !important;
      max-width: 100%;
    }
    img { max-width: 100%; height: auto; }
    #ct-docx-scale-outer {
      width: 100%;
      overflow-x: auto;
      -webkit-overflow-scrolling: touch;
    }
  </style>
</head>
<body>
  <div id="ct-docx-style-host"></div>
  <div id="ct-docx-scale-outer"><div id="ct-docx-mount"></div></div>
</body>
</html>`;
          stageEl.appendChild(iframe);
        });

        const iframeDoc = iframe.contentDocument;
        const styleHost = iframeDoc && iframeDoc.getElementById('ct-docx-style-host');
        const mount = iframeDoc && iframeDoc.getElementById('ct-docx-mount');
        if (!iframeDoc || !styleHost || !mount) {
          throw new Error('Gagal menyiapkan ruang pratinjau.');
        }

        await window.docx.renderAsync(arrayBuffer, mount, styleHost, {
          className: 'docx',
          inWrapper: true,
          ignoreWidth: false,
          ignoreHeight: false,
          ignoreFonts: false,
          breakPages: true,
          ignoreLastRenderedPageBreak: false,
          useBase64URL: true
        });

        stageEl.classList.remove('hidden');
        statusEl.classList.add('hidden');
        toggleBtn.classList.add('hidden');
        closeBtn.classList.remove('hidden');
        isRendered = true;
      } catch (err) {
        console.warn('[Convertools7 DOCX Preview]', err);
        stageEl.innerHTML = '';
        stageEl.classList.add('hidden');
        statusEl.textContent = 'Pratinjau tidak dapat ditampilkan untuk file ini (' + (err.message || 'error') + '). File tetap bisa diunduh normal.';
        statusEl.classList.remove('hidden');
        toggleBtn.disabled = false;
        toggleBtn.textContent = 'Coba Lagi';
        closeBtn.classList.remove('hidden');
      } finally {
        isLoading = false;
      }
    }

    toggleBtn.addEventListener('click', () => {
      if (!isRendered) renderPreview();
    });

    closeBtn.addEventListener('click', () => {
      clearStage();
    });

    const mo = new MutationObserver(syncVisibility);
    mo.observe(dlBtn, { attributes: true, attributeFilter: ['href', 'download'] });
    syncVisibility();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init, { once: true });
  } else {
    init();
  }
})();