// Modul 1: Kompresi & Konversi Gambar (HTML5 Canvas)
(function () {
  const FT = window.FileTools;

  const dropzone = document.getElementById('img-dropzone');
  const fileInput = document.getElementById('img-input');
  const dropEmpty = document.getElementById('img-drop-empty');
  const dropSelected = document.getElementById('img-drop-selected');
  const thumbImg = document.getElementById('img-thumb');
  const filenameEl = document.getElementById('img-filename');
  const changeBtn = document.getElementById('img-change-btn');

  const formatPills = document.querySelectorAll('#img-format-pills .pill');
  const qualityField = document.getElementById('img-quality-field');
  const qualitySlider = document.getElementById('img-quality');
  const qualityText = document.getElementById('img-quality-text');
  const presetChips = document.querySelectorAll('.preset-chip');

  const resizePills = document.querySelectorAll('#img-resize-pills .pill');
  const origDimPill = document.getElementById('img-orig-dim-pill');
  const customWrap = document.getElementById('img-custom-wrap');
  const customWidthInput = document.getElementById('img-custom-width');
  const keepAlphaCheck = document.getElementById('img-keep-alpha');
  const processBtn = document.getElementById('img-process-btn');

  const resEmpty = document.getElementById('img-result-empty');
  const resBody = document.getElementById('img-result-body');
  const savingsBanner = document.getElementById('img-savings-banner');
  const statOrig = document.getElementById('img-stat-orig');
  const statNew = document.getElementById('img-stat-new');
  const statFmt = document.getElementById('img-stat-fmt');
  const prevOrig = document.getElementById('img-prev-orig');
  const prevNew = document.getElementById('img-prev-new');
  const capOrig = document.getElementById('img-cap-orig');
  const capNew = document.getElementById('img-cap-new');
  const downloadBtn = document.getElementById('img-download-btn');
  const downloadLabel = document.getElementById('img-download-label');
  const resetBtn = document.getElementById('img-reset-btn');
  const copyBtn = document.getElementById('img-copy-btn');

  let currentFile = null;
  let currentImgObj = null;
  let origUrl = null;
  let outUrl = null;
  let outBlob = null;
  let selectedFormat = 'image/webp';
  let selectedResize = '0';

  function updateQualityLabel(val) {
    const v = parseInt(val, 10);
    let desc = 'Kustom';
    if (v <= 65) desc = 'Hemat';
    else if (v <= 85) desc = 'Seimbang';
    else desc = 'Kualitas Tinggi';
    qualityText.textContent = `${v}% (${desc})`;
    presetChips.forEach(c => c.classList.toggle('active', parseInt(c.dataset.quality, 10) === v));
  }

  qualitySlider.addEventListener('input', () => updateQualityLabel(qualitySlider.value));
  presetChips.forEach(chip => {
    chip.addEventListener('click', () => {
      qualitySlider.value = chip.dataset.quality;
      updateQualityLabel(chip.dataset.quality);
    });
  });

  formatPills.forEach(pill => {
    pill.addEventListener('click', () => {
      formatPills.forEach(p => p.classList.remove('active'));
      pill.classList.add('active');
      selectedFormat = pill.dataset.value;
      qualityField.classList.toggle('hidden', selectedFormat === 'image/png');
    });
  });

  resizePills.forEach(pill => {
    pill.addEventListener('click', () => {
      resizePills.forEach(p => p.classList.remove('active'));
      pill.classList.add('active');
      selectedResize = pill.dataset.width;
      customWrap.classList.toggle('hidden', selectedResize !== 'custom');
    });
  });

  changeBtn.addEventListener('click', () => fileInput.click());

  function handleFiles(files) {
    const file = files[0];
    if (!file || !file.type.startsWith('image/')) {
      FT.toast('Mohon pilih file gambar yang valid.');
      return;
    }
    currentFile = file;
    if (origUrl) URL.revokeObjectURL(origUrl);
    origUrl = URL.createObjectURL(file);

    const img = new Image();
    img.onload = () => {
      currentImgObj = img;
      thumbImg.src = origUrl;
      filenameEl.textContent = `${file.name} (${FT.formatBytes(file.size)})`;
      origDimPill.textContent = `Asli (${img.width}px)`;
      dropEmpty.classList.add('hidden');
      dropSelected.classList.remove('hidden');
      processBtn.disabled = false;
    };
    img.src = origUrl;
  }

  FT.setupDropzone(dropzone, fileInput, handleFiles);

  processBtn.addEventListener('click', () => {
    if (!currentFile || !currentImgObj) return;

    let w = currentImgObj.width;
    let h = currentImgObj.height;
    let maxW = 0;
    if (selectedResize === 'custom') {
      maxW = parseInt(customWidthInput.value, 10) || 0;
    } else {
      maxW = parseInt(selectedResize, 10) || 0;
    }

    if (maxW > 0 && w > maxW) {
      h = Math.round((h * maxW) / w);
      w = maxW;
    }

    const canvas = document.createElement('canvas');
    canvas.width = w;
    canvas.height = h;
    const ctx = canvas.getContext('2d');

    if (selectedFormat === 'image/jpeg' || !keepAlphaCheck.checked) {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, w, h);
    }
    ctx.drawImage(currentImgObj, 0, 0, w, h);

    const q = parseInt(qualitySlider.value, 10) / 100;
    canvas.toBlob((blob) => {
      if (!blob) {
        FT.toast('Format ini tidak didukung browser Anda, coba WebP atau JPG.');
        return;
      }
      outBlob = blob;
      if (outUrl) URL.revokeObjectURL(outUrl);
      outUrl = URL.createObjectURL(blob);

      const actualType = blob.type || selectedFormat;
      const ext = actualType.split('/')[1].replace('jpeg', 'jpg');
      const fmtUpper = ext.toUpperCase();
      const baseName = currentFile.name.replace(/\.[^/.]+$/, '');

      savingsBanner.innerHTML = FT.savingsText(currentFile.size, blob.size);
      statOrig.textContent = FT.formatBytes(currentFile.size);
      statNew.textContent = FT.formatBytes(blob.size);
      statFmt.textContent = `${fmtUpper} (${w} × ${h} px)`;

      prevOrig.src = origUrl;
      prevNew.src = outUrl;
      capOrig.textContent = `Asli (${FT.formatBytes(currentFile.size)})`;
      capNew.textContent = `Optimasi ${fmtUpper} (${FT.formatBytes(blob.size)})`;

      downloadBtn.href = outUrl;
      downloadBtn.download = `${baseName}-optimized.${ext}`;
      downloadLabel.textContent = `Unduh Hasil (${FT.formatBytes(blob.size)})`;

      resEmpty.classList.add('hidden');
      resBody.classList.remove('hidden');
    }, selectedFormat, q);
  });

  resetBtn.addEventListener('click', () => {
    currentFile = null;
    currentImgObj = null;
    dropEmpty.classList.remove('hidden');
    dropSelected.classList.add('hidden');
    resBody.classList.add('hidden');
    resEmpty.classList.remove('hidden');
    processBtn.disabled = true;
    origDimPill.textContent = 'Asli';
  });

  copyBtn.addEventListener('click', async () => {
    if (!outBlob) return;
    try {
      // Clipboard API requires image/png in most browsers
      let blobToCopy = outBlob;
      if (outBlob.type !== 'image/png') {
        const bmp = await createImageBitmap(outBlob);
        const c = document.createElement('canvas');
        c.width = bmp.width;
        c.height = bmp.height;
        c.getContext('2d').drawImage(bmp, 0, 0);
        blobToCopy = await new Promise(res => c.toBlob(res, 'image/png'));
      }
      await navigator.clipboard.write([new ClipboardItem({ 'image/png': blobToCopy })]);
      FT.toast('Gambar berhasil disalin ke clipboard!');
    } catch (err) {
      FT.toast('Browser tidak mengizinkan salin gambar langsung.');
    }
  });
})();
