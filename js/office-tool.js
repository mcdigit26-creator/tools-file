// Modul 3 & 4: Word (.docx) & PowerPoint (.pptx) Tools
(function () {
  const FT = window.FileTools;

  // Helper: Kompres semua gambar di dalam arsip Office (word/media/ atau ppt/media/)
  async function compressOfficeMedia(file, mediaPrefix, quality, maxWidth, onProgress) {
    if (!window.JSZip) throw new Error('JSZip belum termuat.');
    onProgress(10, 'Membuka struktur dokumen...');
    const zip = await window.JSZip.loadAsync(await file.arrayBuffer());
    const mediaFiles = Object.keys(zip.files).filter(name =>
      name.startsWith(mediaPrefix) && /\.(jpe?g|png|webp)$/i.test(name) && !zip.files[name].dir
    );

    let compressedCount = 0;
    for (let i = 0; i < mediaFiles.length; i++) {
      const path = mediaFiles[i];
      onProgress(15 + (i / Math.max(1, mediaFiles.length)) * 70, `Mengompres media ${i + 1} dari ${mediaFiles.length}...`);

      const origData = await zip.files[path].async('blob');
      const isPng = /\.png$/i.test(path);
      const mime = isPng ? 'image/png' : 'image/jpeg';

      try {
        const bmp = await createImageBitmap(origData);
        let w = bmp.width;
        let h = bmp.height;
        if (maxWidth > 0 && w > maxWidth) {
          h = Math.round((h * maxWidth) / w);
          w = maxWidth;
        }
        const c = document.createElement('canvas');
        c.width = w;
        c.height = h;
        const ctx = c.getContext('2d');
        if (!isPng) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, w, h);
        }
        ctx.drawImage(bmp, 0, 0, w, h);

        // Untuk PNG besar tanpa resize, jika tetap lebih besar kita pakai JPEG hanya jika bukan PNG (jaga ekstensi agar relasi XML Office 100% aman)
        const newBlob = await new Promise(res => c.toBlob(res, mime, quality));
        if (newBlob && newBlob.size < origData.size) {
          zip.file(path, newBlob);
          compressedCount++;
        }
      } catch (e) {
        // Lewati jika gambar tidak didukung Canvas (misal EMF/WMF)
      }
    }

    onProgress(90, 'Membungkus ulang dokumen...');
    const outBlob = await zip.generateAsync({
      type: 'blob',
      compression: 'DEFLATE',
      compressionOptions: { level: 9 }
    });
    return { blob: outBlob, totalMedia: mediaFiles.length, compressedCount };
  }

  // ===================== WORD (DOCX) =====================
  const docxModePills = document.querySelectorAll('#docx-mode-pills .pill');
  const docxDrop = document.getElementById('docx-dropzone');
  const docxInput = document.getElementById('docx-input');
  const docxDropEmpty = document.getElementById('docx-drop-empty');
  const docxDropSel = document.getElementById('docx-drop-selected');
  const docxFilename = document.getElementById('docx-filename');
  const docxChangeBtn = document.getElementById('docx-change-btn');
  const docxOptComp = document.getElementById('docx-opt-compress');
  const docxOptPdf = document.getElementById('docx-opt-topdf');
  const docxOptTxt = document.getElementById('docx-opt-totxt');
  const docxQSlider = document.getElementById('docx-quality');
  const docxQVal = document.getElementById('docx-q-val');
  const docxMaxWPills = document.querySelectorAll('#docx-maxw-pills .pill');
  const docxBtn = document.getElementById('docx-process-btn');
  const docxBtnLabel = document.getElementById('docx-process-label');
  const docxProgWrap = document.getElementById('docx-progress-wrap');
  const docxProgFill = document.getElementById('docx-progress-fill');
  const docxProgText = document.getElementById('docx-progress-text');
  const docxResEmpty = document.getElementById('docx-result-empty');
  const docxResBody = document.getElementById('docx-result-body');
  const docxBanner = document.getElementById('docx-savings-banner');
  const docxStatOrig = document.getElementById('docx-stat-orig');
  const docxStatNew = document.getElementById('docx-stat-new');
  const docxStatInfo = document.getElementById('docx-stat-info');
  const docxPreview = document.getElementById('docx-preview-box');
  const docxDlBtn = document.getElementById('docx-download-btn');
  const docxDlLabel = document.getElementById('docx-download-label');

  let docxMode = 'compress';
  let docxFile = null;
  let docxMaxW = 1600;
  let docxOutUrl = null;

  docxModePills.forEach(p => {
    p.addEventListener('click', () => {
      docxModePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      docxMode = p.dataset.mode;
      docxOptComp.classList.toggle('hidden', docxMode !== 'compress');
      docxOptPdf.classList.toggle('hidden', docxMode !== 'to-pdf');
      docxOptTxt.classList.toggle('hidden', docxMode !== 'to-txt');
      docxBtnLabel.textContent =
        docxMode === 'compress' ? 'Kompres DOCX' :
        docxMode === 'to-pdf' ? 'Konversi ke PDF' : 'Ekstrak Teks';
    });
  });

  docxQSlider.addEventListener('input', () => { docxQVal.textContent = `${docxQSlider.value}%`; });
  docxMaxWPills.forEach(p => {
    p.addEventListener('click', () => {
      docxMaxWPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      docxMaxW = parseInt(p.dataset.w, 10);
    });
  });

  docxChangeBtn.addEventListener('click', () => docxInput.click());
  FT.setupDropzone(docxDrop, docxInput, (list) => {
    const f = list[0];
    if (!f || !/\.docx$/i.test(f.name)) {
      FT.toast('Mohon pilih file Word (.docx).');
      return;
    }
    docxFile = f;
    docxFilename.textContent = `${f.name} (${FT.formatBytes(f.size)})`;
    docxDropEmpty.classList.add('hidden');
    docxDropSel.classList.remove('hidden');
    docxBtn.disabled = false;
  });

  docxBtn.addEventListener('click', async () => {
    if (!docxFile) return;
    docxBtn.disabled = true;
    docxPreview.classList.add('hidden');
    const setP = (pct, txt) => {
      docxProgWrap.classList.remove('hidden');
      docxProgFill.style.width = `${pct}%`;
      docxProgText.textContent = txt;
    };

    try {
      const baseName = docxFile.name.replace(/\.docx$/i, '');
      if (docxMode === 'compress') {
        const q = parseInt(docxQSlider.value, 10) / 100;
        const res = await compressOfficeMedia(docxFile, 'word/media/', q, docxMaxW, setP);
        showDocxResult(res.blob, docxFile.size, `${baseName}-compressed.docx`, `${res.compressedCount}/${res.totalMedia} gambar dikompres`);
      } else if (docxMode === 'to-pdf') {
        if (!window.mammoth || !window.html2pdf) throw new Error('Library konversi DOCX belum termuat.');
        setP(30, 'Membaca isi dokumen Word...');
        const { value: html } = await window.mammoth.convertToHtml({ arrayBuffer: await docxFile.arrayBuffer() });
        setP(65, 'Merender halaman PDF...');
        const container = document.createElement('div');
        container.style.cssText = 'padding:24px;font-family:Inter,Arial,sans-serif;color:#111;line-height:1.6;font-size:12pt;';
        container.innerHTML = html;

        const pdfBlob = await window.html2pdf().set({
          margin: 12,
          filename: `${baseName}.pdf`,
          image: { type: 'jpeg', quality: 0.92 },
          html2canvas: { scale: 2, useCORS: true },
          jsPDF: { unit: 'mm', format: 'a4', orientation: 'portrait' }
        }).from(container).outputPdf('blob');

        docxPreview.innerHTML = html;
        docxPreview.classList.remove('hidden');
        showDocxResult(pdfBlob, docxFile.size, `${baseName}.pdf`, 'Format PDF (A4)');
        docxBanner.innerHTML = '&#10004; Dokumen Word berhasil dikonversi ke PDF!';
      } else {
        if (!window.mammoth) throw new Error('Library Mammoth belum termuat.');
        setP(40, 'Mengekstrak teks dokumen...');
        const { value: text } = await window.mammoth.extractRawText({ arrayBuffer: await docxFile.arrayBuffer() });
        const txtBlob = new Blob([text], { type: 'text/plain;charset=utf-8' });
        docxPreview.textContent = text || '(Tidak ada teks ditemukan)';
        docxPreview.classList.remove('hidden');
        showDocxResult(txtBlob, docxFile.size, `${baseName}.txt`, `${text.length.toLocaleString('id-ID')} karakter`);
        docxBanner.innerHTML = '&#10004; Teks berhasil diekstrak dari dokumen Word!';
      }
    } catch (err) {
      console.error(err);
      FT.toast('Gagal memproses DOCX: ' + err.message);
    } finally {
      docxProgWrap.classList.add('hidden');
      docxBtn.disabled = false;
    }
  });

  function showDocxResult(blob, origSize, filename, info) {
    if (docxOutUrl) URL.revokeObjectURL(docxOutUrl);
    docxOutUrl = URL.createObjectURL(blob);
    docxBanner.innerHTML = FT.savingsText(origSize, blob.size);
    docxStatOrig.textContent = FT.formatBytes(origSize);
    docxStatNew.textContent = FT.formatBytes(blob.size);
    docxStatInfo.textContent = info;
    docxDlBtn.href = docxOutUrl;
    docxDlBtn.download = filename;
    docxDlLabel.textContent = `Unduh ${filename} (${FT.formatBytes(blob.size)})`;
    docxResEmpty.classList.add('hidden');
    docxResBody.classList.remove('hidden');
  }

  // ===================== POWERPOINT (PPTX) =====================
  const pptxModePills = document.querySelectorAll('#pptx-mode-pills .pill');
  const pptxDrop = document.getElementById('pptx-dropzone');
  const pptxInput = document.getElementById('pptx-input');
  const pptxDropEmpty = document.getElementById('pptx-drop-empty');
  const pptxDropSel = document.getElementById('pptx-drop-selected');
  const pptxFilename = document.getElementById('pptx-filename');
  const pptxChangeBtn = document.getElementById('pptx-change-btn');
  const pptxOptComp = document.getElementById('pptx-opt-compress');
  const pptxOptImg = document.getElementById('pptx-opt-img');
  const pptxOptTxt = document.getElementById('pptx-opt-txt');
  const pptxQSlider = document.getElementById('pptx-quality');
  const pptxQVal = document.getElementById('pptx-q-val');
  const pptxMaxWPills = document.querySelectorAll('#pptx-maxw-pills .pill');
  const pptxBtn = document.getElementById('pptx-process-btn');
  const pptxBtnLabel = document.getElementById('pptx-process-label');
  const pptxProgWrap = document.getElementById('pptx-progress-wrap');
  const pptxProgFill = document.getElementById('pptx-progress-fill');
  const pptxProgText = document.getElementById('pptx-progress-text');
  const pptxResEmpty = document.getElementById('pptx-result-empty');
  const pptxResBody = document.getElementById('pptx-result-body');
  const pptxBanner = document.getElementById('pptx-savings-banner');
  const pptxStatOrig = document.getElementById('pptx-stat-orig');
  const pptxStatNew = document.getElementById('pptx-stat-new');
  const pptxStatInfo = document.getElementById('pptx-stat-info');
  const pptxGallery = document.getElementById('pptx-preview-gallery');
  const pptxTextPrev = document.getElementById('pptx-preview-text');
  const pptxDlBtn = document.getElementById('pptx-download-btn');
  const pptxDlLabel = document.getElementById('pptx-download-label');

  let pptxMode = 'compress';
  let pptxFile = null;
  let pptxMaxW = 1920;
  let pptxOutUrl = null;

  pptxModePills.forEach(p => {
    p.addEventListener('click', () => {
      pptxModePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      pptxMode = p.dataset.mode;
      pptxOptComp.classList.toggle('hidden', pptxMode !== 'compress');
      pptxOptImg.classList.toggle('hidden', pptxMode !== 'extract-img');
      pptxOptTxt.classList.toggle('hidden', pptxMode !== 'extract-txt');
      pptxBtnLabel.textContent =
        pptxMode === 'compress' ? 'Kompres PPTX' :
        pptxMode === 'extract-img' ? 'Ekstrak Semua Gambar' : 'Ekstrak Teks Slide';
    });
  });

  pptxQSlider.addEventListener('input', () => { pptxQVal.textContent = `${pptxQSlider.value}%`; });
  pptxMaxWPills.forEach(p => {
    p.addEventListener('click', () => {
      pptxMaxWPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      pptxMaxW = parseInt(p.dataset.w, 10);
    });
  });

  pptxChangeBtn.addEventListener('click', () => pptxInput.click());
  FT.setupDropzone(pptxDrop, pptxInput, (list) => {
    const f = list[0];
    if (!f || !/\.pptx$/i.test(f.name)) {
      FT.toast('Mohon pilih file PowerPoint (.pptx).');
      return;
    }
    pptxFile = f;
    pptxFilename.textContent = `${f.name} (${FT.formatBytes(f.size)})`;
    pptxDropEmpty.classList.add('hidden');
    pptxDropSel.classList.remove('hidden');
    pptxBtn.disabled = false;
  });

  pptxBtn.addEventListener('click', async () => {
    if (!pptxFile) return;
    pptxBtn.disabled = true;
    pptxGallery.classList.add('hidden');
    pptxGallery.innerHTML = '';
    pptxTextPrev.classList.add('hidden');

    const setP = (pct, txt) => {
      pptxProgWrap.classList.remove('hidden');
      pptxProgFill.style.width = `${pct}%`;
      pptxProgText.textContent = txt;
    };

    try {
      const baseName = pptxFile.name.replace(/\.pptx$/i, '');
      if (pptxMode === 'compress') {
        const q = parseInt(pptxQSlider.value, 10) / 100;
        const res = await compressOfficeMedia(pptxFile, 'ppt/media/', q, pptxMaxW, setP);
        showPptxResult(res.blob, pptxFile.size, `${baseName}-compressed.pptx`, `${res.compressedCount}/${res.totalMedia} media dikompres`);
      } else if (pptxMode === 'extract-img') {
        setP(20, 'Mencari gambar di dalam slide...');
        const zip = await window.JSZip.loadAsync(await pptxFile.arrayBuffer());
        const mediaPaths = Object.keys(zip.files).filter(n => n.startsWith('ppt/media/') && /\.(jpe?g|png|gif|webp|svg)$/i.test(n));
        if (!mediaPaths.length) {
          FT.toast('Tidak ada gambar yang ditemukan di dalam PPTX ini.');
          return;
        }
        const outZip = new window.JSZip();
        pptxGallery.classList.remove('hidden');
        for (let i = 0; i < mediaPaths.length; i++) {
          setP(25 + (i / mediaPaths.length) * 65, `Mengekstrak gambar ${i + 1}/${mediaPaths.length}...`);
          const blob = await zip.files[mediaPaths[i]].async('blob');
          const fname = mediaPaths[i].split('/').pop();
          outZip.file(fname, blob);
          const url = URL.createObjectURL(blob);
          const item = document.createElement('div');
          item.className = 'gallery-item';
          item.innerHTML = `<img src="${url}" alt="${fname}" /><a href="${url}" download="${fname}">${fname}</a>`;
          pptxGallery.appendChild(item);
        }
        const zipBlob = await outZip.generateAsync({ type: 'blob' });
        showPptxResult(zipBlob, pptxFile.size, `${baseName}-gambar.zip`, `${mediaPaths.length} gambar`);
        pptxBanner.innerHTML = `&#10004; Berhasil mengekstrak ${mediaPaths.length} gambar dari presentasi!`;
      } else {
        setP(30, 'Membaca teks dari setiap slide...');
        const zip = await window.JSZip.loadAsync(await pptxFile.arrayBuffer());
        const slidePaths = Object.keys(zip.files)
          .filter(n => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
          .sort((a, b) => {
            const na = parseInt(a.match(/slide(\d+)/i)[1], 10);
            const nb = parseInt(b.match(/slide(\d+)/i)[1], 10);
            return na - nb;
          });

        const parser = new DOMParser();
        const outputLines = [];
        for (let i = 0; i < slidePaths.length; i++) {
          const xmlText = await zip.files[slidePaths[i]].async('text');
          const doc = parser.parseFromString(xmlText, 'application/xml');
          const textNodes = Array.from(doc.getElementsByTagName('a:t')).map(el => el.textContent).filter(Boolean);
          outputLines.push(`=== SLIDE ${i + 1} ===\n${textNodes.join(' ')}`);
        }

        const fullText = outputLines.join('\n\n');
        const txtBlob = new Blob([fullText], { type: 'text/plain;charset=utf-8' });
        pptxTextPrev.textContent = fullText || '(Tidak ada teks ditemukan)';
        pptxTextPrev.classList.remove('hidden');
        showPptxResult(txtBlob, pptxFile.size, `${baseName}-teks.txt`, `${slidePaths.length} slide`);
        pptxBanner.innerHTML = `&#10004; Teks dari ${slidePaths.length} slide berhasil diekstrak!`;
      }
    } catch (err) {
      console.error(err);
      FT.toast('Gagal memproses PPTX: ' + err.message);
    } finally {
      pptxProgWrap.classList.add('hidden');
      pptxBtn.disabled = false;
    }
  });

  function showPptxResult(blob, origSize, filename, info) {
    if (pptxOutUrl) URL.revokeObjectURL(pptxOutUrl);
    pptxOutUrl = URL.createObjectURL(blob);
    pptxBanner.innerHTML = FT.savingsText(origSize, blob.size);
    pptxStatOrig.textContent = FT.formatBytes(origSize);
    pptxStatNew.textContent = FT.formatBytes(blob.size);
    pptxStatInfo.textContent = info;
    pptxDlBtn.href = pptxOutUrl;
    pptxDlBtn.download = filename;
    pptxDlLabel.textContent = `Unduh ${filename} (${FT.formatBytes(blob.size)})`;
    pptxResEmpty.classList.add('hidden');
    pptxResBody.classList.remove('hidden');
  }
})();
