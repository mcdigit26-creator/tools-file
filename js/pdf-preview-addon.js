// Add-on Pratinjau Otomatis untuk seluruh output .pdf di Tab PDF (Kompres PDF, Gambar->PDF, Gabung PDF)
(function () {
  if (window.__ctPdfPreviewAddon) return;
  window.__ctPdfPreviewAddon = true;

  const WORKER_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

  function injectStyles() {
    if (document.getElementById('ct-pdf-preview-style')) return;
    const st = document.createElement('style');
    st.id = 'ct-pdf-preview-style';
    st.textContent = `
      .ct-pdf-prev-wrap {
        margin: 0 0 1rem;
        border: 1px solid var(--border, #e2e8f0);
        border-radius: 12px;
        background: var(--surface-alt, #f8fafc);
        overflow: hidden;
      }
      .ct-pdf-prev-wrap.hidden {
        display: none;
      }
      .ct-pdf-prev-head {
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 0.5rem;
        padding: 0.55rem 0.85rem;
        border-bottom: 1px solid var(--border, #e2e8f0);
        background: var(--surface, #ffffff);
        font-size: 0.8rem;
      }
      .ct-pdf-prev-head strong {
        color: var(--text, #0f172a);
        font-weight: 600;
      }
      .ct-pdf-prev-head span {
        color: var(--text-muted, #64748b);
        white-space: nowrap;
      }
      .ct-pdf-prev-scroll {
        overflow-y: auto;
        padding: 10px;
        scroll-snap-type: y proximity;
        box-sizing: border-box;
      }
      .ct-pdf-prev-img {
        width: 100%;
        max-width: 100%;
        height: auto;
        display: block;
        margin: 0 auto 12px;
        border: 1px solid #cbd5e1;
        border-radius: 6px;
        background: #ffffff;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06);
        scroll-snap-align: start;
        box-sizing: border-box;
      }
      .ct-pdf-prev-img:last-child {
        margin-bottom: 0;
      }
      .ct-pdf-prev-note {
        text-align: center;
        font-size: 0.78rem;
        color: var(--text-muted, #64748b);
        padding: 0.45rem 0.25rem 0.15rem;
        margin: 0;
      }
      .ct-pdf-prev-more {
        display: block;
        width: calc(100% - 20px);
        margin: 0 10px 10px;
        text-align: center;
        justify-content: center;
      }
    `;
    document.head.appendChild(st);
  }

  function isMobile() {
    return /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent || '') ||
      (window.matchMedia && window.matchMedia('(max-width: 768px)').matches);
  }

  function init() {
    const panel = document.getElementById('panel-pdf');
    if (!panel) return;
    const dlBtn = document.getElementById('pdf-download-btn') || panel.querySelector('a[download]');
    if (!dlBtn || !dlBtn.parentNode) return;

    injectStyles();

    const wrap = document.createElement('div');
    wrap.id = 'ct-pdf-preview-wrap';
    wrap.className = 'ct-pdf-prev-wrap hidden';

    const head = document.createElement('div');
    head.className = 'ct-pdf-prev-head';
    const headTitle = document.createElement('strong');
    headTitle.textContent = 'Pratinjau PDF';
    const headMeta = document.createElement('span');
    headMeta.textContent = '';
    head.appendChild(headTitle);
    head.appendChild(headMeta);

    const scrollBox = document.createElement('div');
    scrollBox.className = 'ct-pdf-prev-scroll';

    const moreBtn = document.createElement('button');
    moreBtn.type = 'button';
    moreBtn.className = 'btn-outline btn-sm ct-pdf-prev-more hidden';
    moreBtn.textContent = 'Muat Halaman Berikutnya';

    wrap.appendChild(head);
    wrap.appendChild(scrollBox);
    wrap.appendChild(moreBtn);
    dlBtn.parentNode.insertBefore(wrap, dlBtn);

    let lastHref = '';
    let activeToken = 0;
    let activePdfDoc = null;
    let renderedPages = 0;

    function destroyActiveDoc() {
      if (activePdfDoc) {
        try { activePdfDoc.destroy(); } catch (_) {}
        activePdfDoc = null;
      }
    }

    function clearPreview() {
      activeToken++;
      destroyActiveDoc();
      lastHref = '';
      renderedPages = 0;
      scrollBox.innerHTML = '';
      scrollBox.style.maxHeight = '';
      headMeta.textContent = '';
      moreBtn.classList.add('hidden');
      wrap.classList.add('hidden');
    }

    function showNote(text) {
      scrollBox.innerHTML = '';
      const p = document.createElement('p');
      p.className = 'ct-pdf-prev-note';
      p.textContent = text;
      scrollBox.appendChild(p);
    }

    function applyHeightFromViewport(vp) {
      const mobile = isMobile();
      const isLand = vp.width > vp.height * 1.05;
      const measuredW = scrollBox.clientWidth || (mobile ? 320 : 500);
      const innerW = Math.max(200, measuredW - 22);
      const onePageH = Math.round(innerW * (vp.height / Math.max(1, vp.width))) + 32;
      const minH = isLand ? 240 : (mobile ? 460 : 560);
      const maxH = isLand ? 520 : (mobile ? 640 : 840);
      scrollBox.style.maxHeight = `${Math.max(minH, Math.min(maxH, onePageH))}px`;
    }

    async function renderNextBatch(token) {
      if (!activePdfDoc || token !== activeToken) return;
      const total = activePdfDoc.numPages;
      const mobile = isMobile();
      const batchSize = mobile ? 3 : 5;
      const maxPixels = mobile ? 2200000 : 3500000;
      const endPage = Math.min(total, renderedPages + batchSize);

      moreBtn.disabled = true;
      for (let pNum = renderedPages + 1; pNum <= endPage; pNum++) {
        if (token !== activeToken) return;
        headMeta.textContent = `Merender ${pNum}/${total} hal.`;
        const page = await activePdfDoc.getPage(pNum);
        const vp1 = page.getViewport({ scale: 1 });
        if (pNum === 1) {
          scrollBox.innerHTML = '';
          applyHeightFromViewport(vp1);
        }
        const rawW = Math.max(200, (scrollBox.clientWidth || 360) - 22);
        const desiredScale = Math.max(1.0, Math.min(1.6, (rawW * (mobile ? 1.5 : 1.7)) / Math.max(1, vp1.width)));
        const cappedScale = Math.min(desiredScale, Math.sqrt(maxPixels / Math.max(1, vp1.width * vp1.height)));
        const vp = page.getViewport({ scale: Math.max(0.6, cappedScale) });

        const canvas = document.createElement('canvas');
        canvas.width = Math.round(vp.width);
        canvas.height = Math.round(vp.height);
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;

        if (token !== activeToken) {
          canvas.width = 0;
          canvas.height = 0;
          return;
        }

        const img = document.createElement('img');
        img.className = 'ct-pdf-prev-img';
        img.src = canvas.toDataURL('image/jpeg', 0.82);
        img.alt = `Halaman PDF ${pNum}`;
        scrollBox.appendChild(img);

        canvas.width = 0;
        canvas.height = 0;
        renderedPages = pNum;
        await new Promise(r => setTimeout(r, 12));
      }

      headMeta.textContent = `${total} halaman`;
      const remain = total - renderedPages;
      if (remain > 0) {
        moreBtn.textContent = `Muat Halaman Berikutnya (sisa ${remain} hal.)`;
        moreBtn.disabled = false;
        moreBtn.classList.remove('hidden');
      } else {
        moreBtn.classList.add('hidden');
      }
    }

    moreBtn.addEventListener('click', () => {
      renderNextBatch(activeToken);
    });

    async function loadPdfPreview(href) {
      const token = ++activeToken;
      destroyActiveDoc();
      renderedPages = 0;
      moreBtn.classList.add('hidden');
      wrap.classList.remove('hidden');
      headMeta.textContent = 'Memuat…';
      showNote('Menyiapkan pratinjau halaman PDF...');

      const pdfjs = window.pdfjsLib;
      if (!pdfjs) {
        headMeta.textContent = 'Tanpa pratinjau';
        showNote('Library PDF.js belum termuat. File PDF tetap siap diunduh.');
        return;
      }

      if (pdfjs.GlobalWorkerOptions && !pdfjs.GlobalWorkerOptions.workerSrc) {
        pdfjs.GlobalWorkerOptions.workerSrc = WORKER_URL;
      }

      try {
        const res = await fetch(href);
        const buf = await res.arrayBuffer();
        if (token !== activeToken) return;

        let loadingTask;
        let doc;
        try {
          loadingTask = pdfjs.getDocument({ data: buf.slice(0) });
          doc = await loadingTask.promise;
        } catch (workerErr) {
          // Fallback tanpa worker (mis. saat offline dan pdf.worker.min.js belum ter-cache)
          loadingTask = pdfjs.getDocument({ data: buf.slice(0), disableWorker: true });
          doc = await loadingTask.promise;
        }

        if (token !== activeToken) {
          try { doc.destroy(); } catch (_) {}
          return;
        }
        activePdfDoc = doc;
        await renderNextBatch(token);
      } catch (err) {
        if (token !== activeToken) return;
        console.warn('[Convertools PDF Preview] Gagal memuat pratinjau:', err);
        headMeta.textContent = 'Pratinjau dilewati';
        showNote('Pratinjau tidak dapat dirender pada perangkat ini. File PDF tetap siap diunduh.');
      }
    }

    function checkDownloadLink() {
      const href = dlBtn.getAttribute('href') || '';
      const dlName = (dlBtn.getAttribute('download') || '').toLowerCase();
      if (!href || !href.startsWith('blob:') || !dlName.endsWith('.pdf')) {
        if (lastHref || !wrap.classList.contains('hidden')) clearPreview();
        return;
      }
      if (href === lastHref) return;
      lastHref = href;
      loadPdfPreview(href);
    }

    const observer = new MutationObserver(checkDownloadLink);
    observer.observe(dlBtn, { attributes: true, attributeFilter: ['href', 'download'] });

    document.querySelectorAll('#pdf-mode-pills .pill').forEach(pill => {
      pill.addEventListener('click', clearPreview);
    });

    checkDownloadLink();
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init, { once: true });
  } else {
    init();
  }
})();
