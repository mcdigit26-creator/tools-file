// Add-on Pisah PDF + Pratinjau untuk Convertools7 (berbasis pdf-lib, JSZip & pdf.js)
(function () {
  if (window.__ctPdfSplitAddon) return;
  window.__ctPdfSplitAddon = true;

  const PREVIEW_BATCH_SIZE = 5;

  function formatBytes(bytes) {
    if (window.FileTools && typeof window.FileTools.formatBytes === 'function') {
      return window.FileTools.formatBytes(bytes);
    }
    if (!bytes || bytes <= 0) return '0 B';
    const units = ['B', 'KB', 'MB', 'GB'];
    const i = Math.min(units.length - 1, Math.floor(Math.log(bytes) / Math.log(1024)));
    return `${(bytes / Math.pow(1024, i)).toFixed(i === 0 ? 0 : 2)} ${units[i]}`;
  }

  function toast(msg) {
    if (window.FileTools && typeof window.FileTools.toast === 'function') {
      window.FileTools.toast(msg);
    } else {
      alert(msg);
    }
  }

  function parsePageRanges(input, maxPages) {
    const cleaned = String(input || '').trim();
    if (!cleaned) throw new Error('Masukkan nomor atau rentang halaman (contoh: 1-3, 5).');

    const result = [];
    const seen = new Set();
    const parts = cleaned.split(',');

    for (const rawPart of parts) {
      const part = rawPart.trim();
      if (!part) continue;

      if (/^\d+$/.test(part)) {
        const p = parseInt(part, 10);
        if (p < 1 || p > maxPages) {
          throw new Error(`Halaman ${p} di luar batas (1–${maxPages}).`);
        }
        if (!seen.has(p)) {
          seen.add(p);
          result.push(p - 1);
        }
      } else if (/^\d+\s*-\s*\d+$/.test(part)) {
        const [aStr, bStr] = part.split('-');
        const start = parseInt(aStr.trim(), 10);
        const end = parseInt(bStr.trim(), 10);
        if (start < 1 || end < 1 || start > maxPages || end > maxPages) {
          throw new Error(`Rentang "${part}" di luar batas (1–${maxPages}).`);
        }
        const step = start <= end ? 1 : -1;
        for (let p = start; step === 1 ? p <= end : p >= end; p += step) {
          if (!seen.has(p)) {
            seen.add(p);
            result.push(p - 1);
          }
        }
      } else {
        throw new Error(`Format "${part}" tidak valid. Gunakan angka atau rentang seperti 1-3, 5.`);
      }
    }

    if (!result.length) throw new Error('Tidak ada halaman valid yang dipilih.');
    return result;
  }

  function injectStyles() {
    if (document.getElementById('ct-pdf-split-style')) return;
    const st = document.createElement('style');
    st.id = 'ct-pdf-split-style';
    st.textContent = `
      .ct-split-range-input {
        width: 100%;
        padding: 0.65rem 0.85rem;
        border: 1px solid var(--border, #cbd5e1);
        border-radius: 10px;
        background: var(--surface, #ffffff);
        color: var(--text, #0f172a);
        font-size: 0.95rem;
        box-sizing: border-box;
      }
      .ct-split-range-input:focus {
        outline: none;
        border-color: var(--primary, #2563eb);
        box-shadow: 0 0 0 3px rgba(37, 99, 235, 0.12);
      }
      .ct-split-note {
        font-size: 0.8rem;
        color: var(--text-muted, #64748b);
        margin: 0.45rem 0 0;
        line-height: 1.45;
      }
      .ct-split-top-card {
        margin-bottom: 1rem;
      }
      .ct-split-preview-wrap {
        margin: 1rem 0;
        border: 1px solid var(--border, #cbd5e1);
        border-radius: 12px;
        background: var(--surface-alt, #f8fafc);
        overflow: hidden;
      }
      .ct-split-preview-head {
        display: flex;
        align-items: center;
        justify-content: space-between;
        padding: 0.65rem 0.9rem;
        border-bottom: 1px solid var(--border, #e2e8f0);
        background: var(--surface, #ffffff);
        font-size: 0.86rem;
      }
      .ct-split-preview-list {
        max-height: 460px;
        overflow-y: auto;
        padding: 0.85rem;
        display: flex;
        flex-direction: column;
        gap: 0.85rem;
      }
      .ct-split-page-card {
        background: #ffffff;
        border: 1px solid var(--border, #cbd5e1);
        border-radius: 8px;
        overflow: hidden;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.06);
      }
      .ct-split-page-card canvas {
        display: block;
        width: 100%;
        height: auto;
        background: #ffffff;
      }
      .ct-split-page-cap {
        padding: 0.4rem 0.65rem;
        font-size: 0.76rem;
        color: var(--text-muted, #64748b);
        border-top: 1px solid var(--border, #e2e8f0);
        background: var(--surface, #f8fafc);
        display: flex;
        justify-content: space-between;
      }
      .ct-split-more-btn {
        width: calc(100% - 1.7rem);
        margin: 0 0.85rem 0.85rem;
      }
    `;
    document.head.appendChild(st);
  }

  function init() {
    const panel = document.getElementById('panel-pdf');
    const pillsWrap = document.getElementById('pdf-mode-pills');
    if (!panel || !pillsWrap) return;
    if (pillsWrap.querySelector('[data-mode="split"]')) return;

    injectStyles();

    const origGrid = panel.querySelector('.workspace-grid');
    if (!origGrid) return;

    // 1. Tambahkan tombol pill "Pisah PDF"
    const splitPill = document.createElement('button');
    splitPill.type = 'button';
    splitPill.className = 'pill';
    splitPill.dataset.mode = 'split';
    splitPill.textContent = 'Pisah PDF';
    pillsWrap.appendChild(splitPill);

    // 2. Bangun UI Pisah PDF lengkap dengan kotak Pratinjau PDF
    const splitWrap = document.createElement('div');
    splitWrap.id = 'ct-pdf-split-workspace';
    splitWrap.className = 'workspace-grid hidden';
    splitWrap.innerHTML = `
      <div class="col-left">
        <div class="card ct-split-top-card">
          <h2 class="card-title">Mode Pisah PDF</h2>
          <div class="pill-group" id="ct-split-type-pills">
            <button type="button" class="pill active" data-split-type="range">Pilih Rentang / Halaman</button>
            <button type="button" class="pill" data-split-type="all">Pisah Per Halaman (ZIP)</button>
          </div>
        </div>

        <div class="card">
          <h2 class="card-title">Unggah File PDF</h2>
          <div id="ct-split-dropzone" class="dropzone" tabindex="0">
            <div id="ct-split-drop-empty" class="drop-empty">
              <div class="drop-icon">
                <svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
              </div>
              <p>Tarik &amp; lepas file <strong>.pdf</strong> di sini, atau klik untuk memilih</p>
              <small>Proses 100% lokal di browser tanpa upload ke server</small>
            </div>
            <div id="ct-split-drop-selected" class="file-chip hidden">
              <div class="file-badge-icon">PDF</div>
              <div class="file-meta">
                <strong id="ct-split-filename">-</strong>
                <span class="ready-badge" id="ct-split-pageinfo">&#10004; Memuat halaman...</span>
              </div>
              <button type="button" id="ct-split-change-btn" class="btn-outline btn-xs">Ganti file</button>
            </div>
            <input type="file" id="ct-split-input" accept="application/pdf,.pdf" hidden />
          </div>
        </div>

        <div class="card">
          <h2 class="card-title">Pengaturan Pemisahan</h2>
          <div id="ct-split-opt-range">
            <div class="field">
              <label class="field-label" for="ct-split-range-input">Halaman yang Ingin Diambil</label>
              <input type="text" id="ct-split-range-input" class="ct-split-range-input" placeholder="Contoh: 1-3, 5, 8-10" />
              <p class="ct-split-note">Pisahkan dengan koma. Bisa pakai rentang (<code>1-3</code>) atau halaman satuan (<code>5</code>). Urutan hasil mengikuti urutan yang Anda tulis.</p>
            </div>
          </div>
          <div id="ct-split-opt-all" class="hidden">
            <p class="ct-split-note" style="margin-top:0;">Setiap halaman PDF akan disimpan sebagai file PDF terpisah lalu dikemas menjadi 1 file <strong>.zip</strong>. Kualitas teks dan vektor tetap asli.</p>
          </div>

          <button type="button" id="ct-split-process-btn" class="btn-primary btn-lg" disabled style="margin-top:0.9rem;">
            <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><circle cx="6" cy="6" r="3"/><circle cx="6" cy="18" r="3"/><line x1="20" y1="4" x2="8.12" y2="15.88"/><line x1="14.47" y1="14.48" x2="20" y2="20"/><line x1="8.12" y1="8.12" x2="12" y2="12"/></svg>
            <span id="ct-split-process-label">Pisah PDF</span>
          </button>
        </div>
      </div>

      <div class="col-right">
        <div class="card result-card">
          <h2 class="card-title">Hasil Pemisahan PDF</h2>

          <div id="ct-split-prog-wrap" class="progress-wrap hidden">
            <div class="progress-bar"><div id="ct-split-prog-fill" class="progress-fill"></div></div>
            <p id="ct-split-prog-text" class="progress-text">Memproses...</p>
          </div>

          <div id="ct-split-res-empty" class="empty-state">
            <div class="empty-icon">
              <svg width="42" height="42" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.5"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/></svg>
            </div>
            <p>Unggah file <strong>.pdf</strong> untuk mengambil halaman tertentu atau memecah semua halaman menjadi file terpisah.</p>
          </div>

          <div id="ct-split-res-body" class="hidden">
            <div id="ct-split-banner" class="savings-banner"></div>
            <div class="stats-grid" style="grid-template-columns:repeat(3,minmax(0,1fr));">
              <div class="stat-box">
                <span class="stat-label">Halaman Asli</span>
                <strong id="ct-split-stat-orig">-</strong>
              </div>
              <div class="stat-box">
                <span class="stat-label">Hasil</span>
                <strong id="ct-split-stat-out" class="text-emerald">-</strong>
              </div>
              <div class="stat-box">
                <span class="stat-label">Ukuran File</span>
                <strong id="ct-split-stat-size">-</strong>
              </div>
            </div>

            <div id="ct-split-preview-wrap" class="ct-split-preview-wrap hidden">
              <div class="ct-split-preview-head">
                <strong>Pratinjau PDF</strong>
                <span id="ct-split-preview-count">-</span>
              </div>
              <div id="ct-split-preview-list" class="ct-split-preview-list"></div>
              <button type="button" id="ct-split-more-btn" class="btn-outline btn-sm ct-split-more-btn hidden">
                Muat Halaman Berikutnya
              </button>
            </div>

            <a id="ct-split-dl-btn" class="btn-emerald btn-lg" download>
              <svg width="18" height="18" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/></svg>
              <span id="ct-split-dl-label">Unduh Hasil</span>
            </a>
          </div>
        </div>
      </div>
    `;

    // Pindahkan #pdf-mode-pills ke kartu di atas grid agar selalu terlihat saat berpindah mode
    const modeCard = pillsWrap.closest('.card');
    if (modeCard && origGrid.parentNode === panel) {
      panel.insertBefore(modeCard, origGrid);
      modeCard.style.marginBottom = '1rem';
    }
    origGrid.parentNode.insertBefore(splitWrap, origGrid.nextSibling);

    // Ambil referensi elemen Pisah PDF
    const typePills = splitWrap.querySelectorAll('#ct-split-type-pills .pill');
    const optRange = splitWrap.querySelector('#ct-split-opt-range');
    const optAll = splitWrap.querySelector('#ct-split-opt-all');
    const dropzone = splitWrap.querySelector('#ct-split-dropzone');
    const fileInput = splitWrap.querySelector('#ct-split-input');
    const dropEmpty = splitWrap.querySelector('#ct-split-drop-empty');
    const dropSel = splitWrap.querySelector('#ct-split-drop-selected');
    const filenameEl = splitWrap.querySelector('#ct-split-filename');
    const pageInfoEl = splitWrap.querySelector('#ct-split-pageinfo');
    const changeBtn = splitWrap.querySelector('#ct-split-change-btn');
    const rangeInput = splitWrap.querySelector('#ct-split-range-input');
    const processBtn = splitWrap.querySelector('#ct-split-process-btn');
    const processLabel = splitWrap.querySelector('#ct-split-process-label');
    const progWrap = splitWrap.querySelector('#ct-split-prog-wrap');
    const progFill = splitWrap.querySelector('#ct-split-prog-fill');
    const progText = splitWrap.querySelector('#ct-split-prog-text');
    const resEmpty = splitWrap.querySelector('#ct-split-res-empty');
    const resBody = splitWrap.querySelector('#ct-split-res-body');
    const banner = splitWrap.querySelector('#ct-split-banner');
    const statOrig = splitWrap.querySelector('#ct-split-stat-orig');
    const statOut = splitWrap.querySelector('#ct-split-stat-out');
    const statSize = splitWrap.querySelector('#ct-split-stat-size');
    const previewWrap = splitWrap.querySelector('#ct-split-preview-wrap');
    const previewCount = splitWrap.querySelector('#ct-split-preview-count');
    const previewList = splitWrap.querySelector('#ct-split-preview-list');
    const moreBtn = splitWrap.querySelector('#ct-split-more-btn');
    const dlBtn = splitWrap.querySelector('#ct-split-dl-btn');
    const dlLabel = splitWrap.querySelector('#ct-split-dl-label');

    let splitType = 'range';
    let currentFile = null;
    let currentBytes = null;
    let totalPages = 0;
    let outUrl = null;

    // State pratinjau PDF (pdf.js)
    let previewPdfDoc = null;
    let previewIndices = [];
    let previewRendered = 0;
    let previewLabels = [];
    let previewToken = 0;

    function resetPreview() {
      previewToken++;
      previewRendered = 0;
      previewIndices = [];
      previewLabels = [];
      previewList.innerHTML = '';
      moreBtn.classList.add('hidden');
      previewWrap.classList.add('hidden');
      if (previewPdfDoc && typeof previewPdfDoc.destroy === 'function') {
        try { previewPdfDoc.destroy(); } catch (_) {}
      }
      previewPdfDoc = null;
    }

    async function renderPreviewBatch(token) {
      if (!previewPdfDoc || token !== previewToken) return;
      const end = Math.min(previewRendered + PREVIEW_BATCH_SIZE, previewIndices.length);
      moreBtn.disabled = true;

      for (let i = previewRendered; i < end; i++) {
        if (token !== previewToken) return;
        const pageNum = previewIndices[i] + 1;
        try {
          const page = await previewPdfDoc.getPage(pageNum);
          if (token !== previewToken) return;
          const baseVp = page.getViewport({ scale: 1 });
          const targetW = Math.min(720, Math.max(320, previewList.clientWidth - 28 || 520));
          const scale = Math.min(1.6, targetW / baseVp.width);
          const vp = page.getViewport({ scale });

          const card = document.createElement('div');
          card.className = 'ct-split-page-card';
          const canvas = document.createElement('canvas');
          canvas.width = Math.ceil(vp.width);
          canvas.height = Math.ceil(vp.height);
          const ctx = canvas.getContext('2d');
          await page.render({ canvasContext: ctx, viewport: vp }).promise;

          const cap = document.createElement('div');
          cap.className = 'ct-split-page-cap';
          cap.innerHTML = `<span>Halaman ${pageNum}</span><span>${previewLabels[i] || ''}</span>`;

          card.appendChild(canvas);
          card.appendChild(cap);
          previewList.appendChild(card);
        } catch (err) {
          console.warn('[Convertools7 Pisah PDF] Gagal render pratinjau hal.', pageNum, err);
        }
      }

      if (token !== previewToken) return;
      previewRendered = end;
      const remaining = previewIndices.length - previewRendered;
      if (remaining > 0) {
        moreBtn.textContent = `Muat Halaman Berikutnya (sisa ${remaining} hal.)`;
        moreBtn.classList.remove('hidden');
        moreBtn.disabled = false;
      } else {
        moreBtn.classList.add('hidden');
      }
    }

    async function setupPreview(pdfBytes, pageIndices, labels) {
      resetPreview();
      if (!window.pdfjsLib || typeof window.pdfjsLib.getDocument !== 'function') {
        return;
      }
      const myToken = previewToken;
      try {
        const loadingTask = window.pdfjsLib.getDocument({ data: pdfBytes.slice(0) });
        const doc = await loadingTask.promise;
        if (myToken !== previewToken) {
          try { doc.destroy(); } catch (_) {}
          return;
        }
        previewPdfDoc = doc;
        previewIndices = pageIndices;
        previewLabels = labels;
        previewCount.textContent = `${pageIndices.length} halaman`;
        previewWrap.classList.remove('hidden');
        await renderPreviewBatch(myToken);
      } catch (err) {
        console.warn('[Convertools7 Pisah PDF] Pratinjau tidak tersedia:', err);
        previewWrap.classList.add('hidden');
      }
    }

    moreBtn.addEventListener('click', () => {
      renderPreviewBatch(previewToken);
    });

    function setProgress(pct, txt) {
      progWrap.classList.remove('hidden');
      progFill.style.width = `${pct}%`;
      progText.textContent = txt;
    }

    function showSplitMode(active) {
      if (active) {
        pillsWrap.querySelectorAll('.pill').forEach(p => p.classList.remove('active'));
        splitPill.classList.add('active');
        origGrid.classList.add('hidden');
        splitWrap.classList.remove('hidden');
      } else {
        splitPill.classList.remove('active');
        splitWrap.classList.add('hidden');
        origGrid.classList.remove('hidden');
      }
    }

    splitPill.addEventListener('click', (e) => {
      e.stopPropagation();
      showSplitMode(true);
    });

    pillsWrap.querySelectorAll('.pill').forEach(p => {
      if (p === splitPill) return;
      p.addEventListener('click', () => {
        showSplitMode(false);
      });
    });

    typePills.forEach(p => {
      p.addEventListener('click', () => {
        typePills.forEach(x => x.classList.remove('active'));
        p.classList.add('active');
        splitType = p.dataset.splitType;
        optRange.classList.toggle('hidden', splitType !== 'range');
        optAll.classList.toggle('hidden', splitType !== 'all');
        processLabel.textContent = splitType === 'range' ? 'Pisah & Ambil Halaman' : 'Pisah Semua ke ZIP';
      });
    });

    async function handleFile(file) {
      if (!file || (!/\.pdf$/i.test(file.name) && file.type !== 'application/pdf')) {
        toast('Mohon pilih file PDF (.pdf).');
        return;
      }
      if (!window.PDFLib) {
        toast('Library pdf-lib belum termuat.');
        return;
      }
      currentFile = file;
      currentBytes = null;
      totalPages = 0;
      processBtn.disabled = true;
      resetPreview();
      filenameEl.textContent = `${file.name} (${formatBytes(file.size)})`;
      pageInfoEl.textContent = 'Membaca jumlah halaman...';
      dropEmpty.classList.add('hidden');
      dropSel.classList.remove('hidden');
      resBody.classList.add('hidden');
      resEmpty.classList.remove('hidden');

      try {
        const buf = await file.arrayBuffer();
        const doc = await window.PDFLib.PDFDocument.load(buf, { ignoreEncryption: true });
        currentBytes = buf;
        totalPages = doc.getPageCount();
        pageInfoEl.innerHTML = `&#10004; ${totalPages} halaman siap dipisah`;
        if (!rangeInput.value.trim()) {
          rangeInput.value = totalPages >= 3 ? `1-${Math.min(3, totalPages)}` : `1`;
        }
        processBtn.disabled = false;
      } catch (err) {
        console.error('[Convertools7 Pisah PDF]', err);
        pageInfoEl.textContent = 'Gagal membaca PDF';
        toast('Gagal membuka PDF: file mungkin rusak atau terkunci password.');
      }
    }

    changeBtn.addEventListener('click', (e) => {
      e.stopPropagation();
      fileInput.click();
    });

    dropzone.addEventListener('click', (e) => {
      if (e.target === changeBtn || changeBtn.contains(e.target)) return;
      fileInput.click();
    });

    fileInput.addEventListener('change', () => {
      if (fileInput.files && fileInput.files[0]) handleFile(fileInput.files[0]);
      fileInput.value = '';
    });

    dropzone.addEventListener('dragover', (e) => {
      e.preventDefault();
      dropzone.classList.add('dragover');
    });
    dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
    dropzone.addEventListener('drop', (e) => {
      e.preventDefault();
      dropzone.classList.remove('dragover');
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleFile(e.dataTransfer.files[0]);
      }
    });

    processBtn.addEventListener('click', async () => {
      if (!currentBytes || !totalPages) return;
      processBtn.disabled = true;
      resetPreview();
      resBody.classList.add('hidden');
      resEmpty.classList.add('hidden');

      try {
        const { PDFDocument } = window.PDFLib;
        setProgress(10, 'Memuat dokumen sumber...');
        const srcDoc = await PDFDocument.load(currentBytes, { ignoreEncryption: true });
        const baseName = currentFile.name.replace(/\.pdf$/i, '');

        if (outUrl) {
          URL.revokeObjectURL(outUrl);
          outUrl = null;
        }

        if (splitType === 'range') {
          const indices = parsePageRanges(rangeInput.value, totalPages);
          setProgress(40, `Menyalin ${indices.length} halaman...`);
          const newDoc = await PDFDocument.create();
          const copied = await newDoc.copyPages(srcDoc, indices);
          copied.forEach(page => newDoc.addPage(page));

          setProgress(85, 'Menyusun file PDF baru...');
          const outBytes = await newDoc.save();
          const blob = new Blob([outBytes], { type: 'application/pdf' });
          outUrl = URL.createObjectURL(blob);

          const outName = `${baseName}-pisah.pdf`;
          banner.innerHTML = `&#10004; Berhasil mengambil ${indices.length} halaman dari ${totalPages} halaman!`;
          statOrig.textContent = `${totalPages} hal.`;
          statOut.textContent = `${indices.length} hal. (PDF)`;
          statSize.textContent = formatBytes(blob.size);
          dlBtn.href = outUrl;
          dlBtn.download = outName;
          dlLabel.textContent = `Unduh ${outName} (${formatBytes(blob.size)})`;

          resBody.classList.remove('hidden');
          if (window.FileTools && window.FileTools.revealResult) window.FileTools.revealResult(resBody);
          const previewIndicesOut = indices.map((_, idx) => idx);
          const previewLabelsOut = indices.map(origIdx => `Asli hal. ${origIdx + 1}`);
          setupPreview(outBytes, previewIndicesOut, previewLabelsOut);
        } else {
          if (!window.JSZip) throw new Error('Library JSZip belum termuat.');
          const zip = new window.JSZip();
          const padLen = String(totalPages).length;
          const allIndices = [];
          const allLabels = [];

          for (let i = 0; i < totalPages; i++) {
            const pct = 15 + Math.round(((i + 1) / totalPages) * 70);
            setProgress(pct, `Memisah halaman ${i + 1}/${totalPages}...`);
            const singleDoc = await PDFDocument.create();
            const [page] = await singleDoc.copyPages(srcDoc, [i]);
            singleDoc.addPage(page);
            const singleBytes = await singleDoc.save();
            const num = String(i + 1).padStart(padLen, '0');
            const partName = `${baseName}-hal-${num}.pdf`;
            zip.file(partName, singleBytes);
            allIndices.push(i);
            allLabels.push(partName);
          }

          setProgress(90, 'Mengemas semua halaman ke ZIP...');
          const zipBlob = await zip.generateAsync({ type: 'blob' });
          outUrl = URL.createObjectURL(zipBlob);

          const outName = `${baseName}-per-halaman.zip`;
          banner.innerHTML = `&#10004; Berhasil memecah menjadi ${totalPages} file PDF terpisah!`;
          statOrig.textContent = `${totalPages} hal.`;
          statOut.textContent = `${totalPages} file PDF`;
          statSize.textContent = formatBytes(zipBlob.size);
          dlBtn.href = outUrl;
          dlBtn.download = outName;
          dlLabel.textContent = `Unduh ${outName} (${formatBytes(zipBlob.size)})`;

          resBody.classList.remove('hidden');
          if (window.FileTools && window.FileTools.revealResult) window.FileTools.revealResult(resBody);
          setupPreview(new Uint8Array(currentBytes), allIndices, allLabels);
        }
      } catch (err) {
        console.error('[Convertools7 Pisah PDF]', err);
        resEmpty.classList.remove('hidden');
        toast(err.message || 'Gagal memisahkan PDF.');
      } finally {
        progWrap.classList.add('hidden');
        processBtn.disabled = !currentBytes;
      }
    });
  }

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', init, { once: true });
  } else {
    init();
  }
})();