// Modul 2: PDF Tools (Kompres PDF, Gambar -> PDF, PDF -> Gambar, Gabung PDF)
(function () {
  const FT = window.FileTools;

  const modePills = document.querySelectorAll('#pdf-mode-pills .pill');
  const dropzone = document.getElementById('pdf-dropzone');
  const fileInput = document.getElementById('pdf-input');
  const dropEmpty = document.getElementById('pdf-drop-empty');
  const dropHint = document.getElementById('pdf-drop-hint');
  const dropSub = document.getElementById('pdf-drop-sub');
  const fileListEl = document.getElementById('pdf-file-list');

  const optCompress = document.getElementById('pdf-opt-compress');
  const optImg2Pdf = document.getElementById('pdf-opt-img2pdf');
  const optPdf2Img = document.getElementById('pdf-opt-pdf2img');
  const optMerge = document.getElementById('pdf-opt-merge');

  const compressLevelPills = document.querySelectorAll('#pdf-compress-level .pill');
  const pageSizePills = document.querySelectorAll('#pdf-page-size .pill');
  const outImgFmtPills = document.querySelectorAll('#pdf-out-imgfmt .pill');
  const renderScaleSlider = document.getElementById('pdf-render-scale');
  const renderScaleVal = document.getElementById('pdf-scale-val');

  const processBtn = document.getElementById('pdf-process-btn');
  const processLabel = document.getElementById('pdf-process-label');

  const progWrap = document.getElementById('pdf-progress-wrap');
  const progFill = document.getElementById('pdf-progress-fill');
  const progText = document.getElementById('pdf-progress-text');

  const resEmpty = document.getElementById('pdf-result-empty');
  const resBody = document.getElementById('pdf-result-body');
  const savingsBanner = document.getElementById('pdf-savings-banner');
  const statOrig = document.getElementById('pdf-stat-orig');
  const statNew = document.getElementById('pdf-stat-new');
  const statInfo = document.getElementById('pdf-stat-info');
  const galleryEl = document.getElementById('pdf-preview-gallery');
  const downloadBtn = document.getElementById('pdf-download-btn');
  const downloadLabel = document.getElementById('pdf-download-label');

  let mode = 'compress';
  let files = [];
  let outUrl = null;
  let compressScale = 1.3;
  let compressQuality = 0.68;
  let pageSize = 'a4';
  let pdf2ImgFmt = 'image/jpeg';

  function setProgress(pct, text) {
    progWrap.classList.remove('hidden');
    progFill.style.width = `${Math.min(100, Math.max(0, pct))}%`;
    progText.textContent = text;
  }

  function hideProgress() {
    progWrap.classList.add('hidden');
  }

  function updateModeUI() {
    files = [];
    renderFileList();
    resBody.classList.add('hidden');
    resEmpty.classList.remove('hidden');

    optCompress.classList.toggle('hidden', mode !== 'compress');
    optImg2Pdf.classList.toggle('hidden', mode !== 'img2pdf');
    optPdf2Img.classList.toggle('hidden', mode !== 'pdf2img');
    optMerge.classList.toggle('hidden', mode !== 'merge');

    if (mode === 'compress') {
      fileInput.accept = 'application/pdf';
      fileInput.multiple = false;
      dropHint.innerHTML = 'Tarik &amp; lepas file <strong>PDF</strong> di sini, atau klik untuk memilih';
      dropSub.textContent = '1 file PDF';
      processLabel.textContent = 'Kompres PDF';
    } else if (mode === 'img2pdf') {
      fileInput.accept = 'image/*';
      fileInput.multiple = true;
      dropHint.innerHTML = 'Tarik &amp; lepas <strong>beberapa gambar</strong> di sini, atau klik untuk memilih';
      dropSub.textContent = 'Mendukung JPG, PNG, WebP (bisa banyak file)';
      processLabel.textContent = 'Buat PDF dari Gambar';
    } else if (mode === 'pdf2img') {
      fileInput.accept = 'application/pdf';
      fileInput.multiple = false;
      dropHint.innerHTML = 'Tarik &amp; lepas file <strong>PDF</strong> di sini, atau klik untuk memilih';
      dropSub.textContent = 'Setiap halaman akan diubah menjadi gambar';
      processLabel.textContent = 'Konversi ke Gambar';
    } else if (mode === 'merge') {
      fileInput.accept = 'application/pdf';
      fileInput.multiple = true;
      dropHint.innerHTML = 'Tarik &amp; lepas <strong>2 atau lebih PDF</strong> di sini';
      dropSub.textContent = 'Bisa menambah file bertahap';
      processLabel.textContent = 'Gabungkan PDF';
    }
    const emptyActionLabel = document.getElementById('pdf-empty-action-label');
    if (emptyActionLabel) emptyActionLabel.textContent = processLabel.textContent;
  }

  modePills.forEach(p => {
    p.addEventListener('click', () => {
      modePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      mode = p.dataset.mode;
      updateModeUI();
    });
  });

  compressLevelPills.forEach(p => {
    p.addEventListener('click', () => {
      compressLevelPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      compressScale = parseFloat(p.dataset.scale);
      compressQuality = parseFloat(p.dataset.q);
    });
  });

  pageSizePills.forEach(p => {
    p.addEventListener('click', () => {
      pageSizePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      pageSize = p.dataset.size;
    });
  });

  outImgFmtPills.forEach(p => {
    p.addEventListener('click', () => {
      outImgFmtPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      pdf2ImgFmt = p.dataset.fmt;
    });
  });

  renderScaleSlider.addEventListener('input', () => {
    renderScaleVal.textContent = `${renderScaleSlider.value}x`;
  });

  function moveFile(idx, delta) {
    const target = idx + delta;
    if (target < 0 || target >= files.length) return;
    const temp = files[idx];
    files[idx] = files[target];
    files[target] = temp;
    renderFileList();
  }

  function renderFileList() {
    if (!files.length) {
      dropEmpty.classList.remove('hidden');
      fileListEl.classList.add('hidden');
      processBtn.disabled = true;
      return;
    }
    dropEmpty.classList.add('hidden');
    fileListEl.classList.remove('hidden');
    fileListEl.innerHTML = '';

    const isMulti = (mode === 'merge' || mode === 'img2pdf');

    files.forEach((f, idx) => {
      const row = document.createElement('div');
      row.className = 'file-list-item';

      const reorderBtns = isMulti ? `
        <button type="button" class="icon-btn" data-action="up" title="Pindah ke atas" aria-label="Pindah ke atas" ${idx === 0 ? 'disabled' : ''}>
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="18 15 12 9 6 15"/></svg>
        </button>
        <button type="button" class="icon-btn" data-action="down" title="Pindah ke bawah" aria-label="Pindah ke bawah" ${idx === files.length - 1 ? 'disabled' : ''}>
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>
        </button>
      ` : '';

      row.innerHTML = `
        <span class="file-order-badge">${idx + 1}</span>
        <div class="file-item-info">
          <span class="file-item-name" title="${f.name}">${f.name}</span>
          <span class="file-item-size">${FT.formatBytes(f.size)}</span>
        </div>
        <div class="file-item-actions">
          ${reorderBtns}
          <button type="button" class="icon-btn icon-btn-danger" data-action="remove" title="Hapus file" aria-label="Hapus file">
            <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><line x1="5" y1="12" x2="19" y2="12"/></svg>
          </button>
        </div>
      `;

      const upBtn = row.querySelector('[data-action="up"]');
      const downBtn = row.querySelector('[data-action="down"]');
      const removeBtn = row.querySelector('[data-action="remove"]');

      if (upBtn) {
        upBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          moveFile(idx, -1);
        });
      }
      if (downBtn) {
        downBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          moveFile(idx, 1);
        });
      }
      removeBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        files.splice(idx, 1);
        renderFileList();
      });

      fileListEl.appendChild(row);
    });

    // Footer toolbar: tombol + (Tambah File / Ganti File) & Hapus Semua
    const footer = document.createElement('div');
    footer.className = 'file-list-footer';
    footer.innerHTML = `
      <button type="button" class="btn-add-file" data-action="add">
        <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
        <span>${isMulti ? 'Tambah File' : 'Ganti File'}</span>
      </button>
      ${isMulti && files.length > 1 ? '<button type="button" class="btn-clear-files" data-action="clear">Hapus Semua</button>' : ''}
    `;

    footer.querySelector('[data-action="add"]').addEventListener('click', (e) => {
      e.stopPropagation();
      fileInput.click();
    });

    const clearBtn = footer.querySelector('[data-action="clear"]');
    if (clearBtn) {
      clearBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        files = [];
        renderFileList();
      });
    }

    fileListEl.appendChild(footer);
    processBtn.disabled = (mode === 'merge' && files.length < 2);
  }

  FT.setupDropzone(dropzone, fileInput, (incoming) => {
    if (mode === 'img2pdf' || mode === 'merge') {
      files = files.concat(incoming);
    } else {
      files = [incoming[0]];
    }
    renderFileList();
  });

  processBtn.addEventListener('click', async () => {
    if (!files.length) return;
    if (!window.PDFLib || !window.pdfjsLib) {
      FT.toast('Library PDF belum termuat. Pastikan ada koneksi internet saat pertama kali membuka aplikasi.');
      return;
    }

    processBtn.disabled = true;
    galleryEl.classList.add('hidden');
    galleryEl.innerHTML = '';

    try {
      if (mode === 'compress') await runCompressPdf();
      else if (mode === 'img2pdf') await runImgToPdf();
      else if (mode === 'pdf2img') await runPdfToImg();
      else if (mode === 'merge') await runMergePdf();
    } catch (err) {
      console.error(err);
      FT.toast('Gagal memproses PDF: ' + (err.message || 'Kesalahan tidak diketahui'));
    } finally {
      hideProgress();
      processBtn.disabled = false;
    }
  });

  async function runCompressPdf() {
    const file = files[0];
    setProgress(10, 'Membaca dokumen PDF...');
    const buf = await file.arrayBuffer();
    const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
    const outDoc = await window.PDFLib.PDFDocument.create();

    for (let i = 1; i <= pdf.numPages; i++) {
      setProgress(10 + (i / pdf.numPages) * 80, `Mengompres halaman ${i} dari ${pdf.numPages}...`);
      const page = await pdf.getPage(i);
      const viewport = page.getViewport({ scale: compressScale });
      const canvas = document.createElement('canvas');
      canvas.width = viewport.width;
      canvas.height = viewport.height;
      const ctx = canvas.getContext('2d');
      await page.render({ canvasContext: ctx, viewport }).promise;

      const jpegBlob = await new Promise(res => canvas.toBlob(res, 'image/jpeg', compressQuality));
      canvas.width = 0;
      canvas.height = 0;
      const jpegBytes = await jpegBlob.arrayBuffer();
      const embedded = await outDoc.embedJpg(jpegBytes);

      const origVp = page.getViewport({ scale: 1.0 });
      const newPage = outDoc.addPage([origVp.width, origVp.height]);
      newPage.drawImage(embedded, { x: 0, y: 0, width: origVp.width, height: origVp.height });
      await new Promise(r => setTimeout(r, 0));
    }

    setProgress(95, 'Menyusun file PDF baru...');
    const pdfBytes = await outDoc.save();
    const blob = new Blob([pdfBytes], { type: 'application/pdf' });
    showPdfOutput(blob, file.size, `${file.name.replace(/\.pdf$/i, '')}-compressed.pdf`, `${pdf.numPages} halaman`);
  }

  async function runImgToPdf() {
    const outDoc = await window.PDFLib.PDFDocument.create();
    let totalOrig = 0;

    for (let i = 0; i < files.length; i++) {
      const f = files[i];
      totalOrig += f.size;
      setProgress(((i + 1) / files.length) * 85, `Menambahkan gambar ${i + 1} dari ${files.length}...`);

      // Normalisasi via canvas ke JPEG agar WebP/AVIF/PNG semua kompatibel dengan pdf-lib & iOS Safari lama
      const decoded = await FT.decodeImage(f);
      const c = document.createElement('canvas');
      c.width = decoded.width;
      c.height = decoded.height;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, c.width, c.height);
      ctx.drawImage(decoded.source, 0, 0);
      if (typeof decoded.close === 'function') decoded.close();
      const jpgBlob = await new Promise(res => c.toBlob(res, 'image/jpeg', 0.9));
      c.width = 0;
      c.height = 0;
      const jpgBytes = await jpgBlob.arrayBuffer();
      const img = await outDoc.embedJpg(jpgBytes);

      if (pageSize === 'a4') {
        const a4W = 595.28, a4H = 841.89, margin = 28;
        const page = outDoc.addPage([a4W, a4H]);
        const scale = Math.min((a4W - margin * 2) / img.width, (a4H - margin * 2) / img.height);
        const drawW = img.width * scale;
        const drawH = img.height * scale;
        page.drawImage(img, {
          x: (a4W - drawW) / 2,
          y: (a4H - drawH) / 2,
          width: drawW,
          height: drawH
        });
      } else {
        const page = outDoc.addPage([img.width, img.height]);
        page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
      }
      await new Promise(r => setTimeout(r, 0));
    }

    const pdfBytes = await outDoc.save();
    const blob = new Blob([pdfBytes], { type: 'application/pdf' });
    showPdfOutput(blob, totalOrig, 'gambar-ke-pdf.pdf', `${files.length} halaman`);
  }

  async function runPdfToImg() {
    const file = files[0];
    const scale = parseFloat(renderScaleSlider.value);
    const ext = pdf2ImgFmt === 'image/png' ? 'png' : 'jpg';
    const buf = await file.arrayBuffer();
    const pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
    const zip = new window.JSZip();
    let totalImgSize = 0;

    galleryEl.classList.remove('hidden');

    for (let i = 1; i <= pdf.numPages; i++) {
      setProgress((i / pdf.numPages) * 85, `Merender halaman ${i} dari ${pdf.numPages}...`);
      const page = await pdf.getPage(i);
      const vp = page.getViewport({ scale });
      const c = document.createElement('canvas');
      c.width = vp.width;
      c.height = vp.height;
      await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;

      const blob = await new Promise(res => c.toBlob(res, pdf2ImgFmt, 0.9));
      c.width = 0;
      c.height = 0;
      totalImgSize += blob.size;
      const imgUrl = URL.createObjectURL(blob);
      const fname = `halaman-${i}.${ext}`;
      zip.file(fname, blob);

      const item = document.createElement('div');
      item.className = 'gallery-item';
      item.innerHTML = `<img src="${imgUrl}" alt="Hal ${i}" loading="lazy" /><a href="${imgUrl}" download="${fname}">Unduh Hal ${i}</a>`;
      galleryEl.appendChild(item);
      await new Promise(r => setTimeout(r, 0));
    }

    setProgress(95, 'Membungkus semua gambar ke ZIP...');
    const zipBlob = await zip.generateAsync({ type: 'blob' });
    showPdfOutput(zipBlob, file.size, `${file.name.replace(/\.pdf$/i, '')}-gambar.zip`, `${pdf.numPages} gambar (.${ext})`);
    savingsBanner.innerHTML = `&#10004; Berhasil mengekstrak ${pdf.numPages} halaman PDF menjadi gambar!`;
  }

  async function runMergePdf() {
    const merged = await window.PDFLib.PDFDocument.create();
    let totalOrig = 0;
    let totalPages = 0;

    for (let i = 0; i < files.length; i++) {
      setProgress(((i + 1) / files.length) * 90, `Menggabungkan file ${i + 1} dari ${files.length}...`);
      totalOrig += files[i].size;
      const src = await window.PDFLib.PDFDocument.load(await files[i].arrayBuffer());
      const copied = await merged.copyPages(src, src.getPageIndices());
      copied.forEach(p => merged.addPage(p));
      totalPages += copied.length;
    }

    const pdfBytes = await merged.save();
    const blob = new Blob([pdfBytes], { type: 'application/pdf' });
    showPdfOutput(blob, totalOrig, 'gabungan.pdf', `${totalPages} halaman`);
    savingsBanner.innerHTML = `&#10004; ${files.length} file PDF berhasil digabungkan (${totalPages} halaman)!`;
  }

  function showPdfOutput(blob, origSize, filename, infoText) {
    if (outUrl) URL.revokeObjectURL(outUrl);
    outUrl = URL.createObjectURL(blob);

    savingsBanner.innerHTML = FT.savingsText(origSize, blob.size);
    statOrig.textContent = FT.formatBytes(origSize);
    statNew.textContent = FT.formatBytes(blob.size);
    statInfo.textContent = infoText;

    downloadBtn.href = outUrl;
    downloadBtn.download = filename;
    downloadLabel.textContent = `Unduh ${filename} (${FT.formatBytes(blob.size)})`;

    resEmpty.classList.add('hidden');
    resBody.classList.remove('hidden');
    if (FT.revealResult) FT.revealResult(resBody);
  }
})();
