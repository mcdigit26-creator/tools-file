// Modul Pasfoto (ID Photo): Rasio 300 DPI, Ganti Background AI (ONNX/@imgly), & Cetak 4R/A4
(function () {
  const FT = window.FileTools;

  // Sub-mode switcher inside Tab Gambar
  const subPills = document.querySelectorAll('#img-submode-pills .pill');
  const subCompress = document.getElementById('img-sub-compress');
  const subPasfoto = document.getElementById('img-sub-pasfoto');

  subPills.forEach(p => {
    p.addEventListener('click', () => {
      subPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      const mode = p.dataset.submode;
      subCompress.classList.toggle('hidden', mode !== 'compress');
      subPasfoto.classList.toggle('hidden', mode !== 'pasfoto');
    });
  });

  // DOM Elements
  const dropzone = document.getElementById('pf-dropzone');
  const fileInput = document.getElementById('pf-input');
  const dropEmpty = document.getElementById('pf-drop-empty');
  const dropSelected = document.getElementById('pf-drop-selected');
  const thumbImg = document.getElementById('pf-thumb');
  const filenameEl = document.getElementById('pf-filename');
  const statusBadge = document.getElementById('pf-status-badge');
  const changeBtn = document.getElementById('pf-change-btn');

  const sizePills = document.querySelectorAll('#pf-size-pills .pill');
  const customDimWrap = document.getElementById('pf-custom-dim');
  const customWInput = document.getElementById('pf-custom-w');
  const customHInput = document.getElementById('pf-custom-h');

  const bgPills = document.querySelectorAll('#pf-bg-pills .pill');
  const customColorInput = document.getElementById('pf-custom-color');
  const removeBgBtn = document.getElementById('pf-remove-bg-btn');
  const removeBgLabel = document.getElementById('pf-remove-bg-label');
  const aiHint = document.getElementById('pf-ai-hint');
  const aiProgWrap = document.getElementById('pf-ai-progress-wrap');
  const aiProgFill = document.getElementById('pf-ai-progress-fill');
  const aiProgText = document.getElementById('pf-ai-progress-text');
  const colorModePills = document.querySelectorAll('#pf-colormode-pills .pill');

  const zoomSlider = document.getElementById('pf-zoom');
  const zoomVal = document.getElementById('pf-zoom-val');
  const resetPosBtn = document.getElementById('pf-reset-pos');
  const guideToggle = document.getElementById('pf-guide-toggle');

  const rotateSlider = document.getElementById('pf-rotate');
  const rotateVal = document.getElementById('pf-rotate-val');
  const rotateZeroBtn = document.getElementById('pf-rotate-zero');
  const mirrorBtn = document.getElementById('pf-mirror-btn');

  // Image Adjustment Controls
  const brightnessSlider = document.getElementById('pf-brightness');
  const brightnessVal = document.getElementById('pf-brightness-val');
  const brightnessBadge = document.getElementById('pf-brightness-badge');

  const contrastSlider = document.getElementById('pf-contrast');
  const contrastVal = document.getElementById('pf-contrast-val');
  const contrastBadge = document.getElementById('pf-contrast-badge');

  const saturationSlider = document.getElementById('pf-saturation');
  const saturationVal = document.getElementById('pf-saturation-val');
  const saturationBadge = document.getElementById('pf-saturation-badge');

  const sharpnessSlider = document.getElementById('pf-sharpness');
  const sharpnessVal = document.getElementById('pf-sharpness-val');
  const sharpnessBadge = document.getElementById('pf-sharpness-badge');

  const resetAdjustBtn = document.getElementById('pf-reset-adjust');

  const undoBtn = document.getElementById('pf-undo-btn');
  const redoBtn = document.getElementById('pf-redo-btn');
  const pfSection = document.getElementById('img-sub-pasfoto');
  const editorCanvasEl = document.getElementById('pf-editor-canvas');

  let historyStack = [];
  let historyIndex = -1;
  const MAX_HISTORY = 40;

  function formatSignedPct(val, showPlusZero = false) {
    const n = Math.round(val);
    if (n > 0) return `+${n}%`;
    if (n === 0 && showPlusZero) return '+0%';
    return `${n}%`;
  }

  function syncAdjustmentUI() {
    if (brightnessSlider) brightnessSlider.value = brightness;
    if (brightnessVal) brightnessVal.textContent = `${brightness}%`;
    if (brightnessBadge) brightnessBadge.textContent = formatSignedPct(brightness, true);

    if (contrastSlider) contrastSlider.value = contrast;
    if (contrastVal) contrastVal.textContent = `${contrast}%`;
    if (contrastBadge) contrastBadge.textContent = formatSignedPct(contrast, false);

    if (saturationSlider) saturationSlider.value = saturation;
    if (saturationVal) saturationVal.textContent = `${saturation}%`;
    if (saturationBadge) saturationBadge.textContent = formatSignedPct(saturation, false);

    if (sharpnessSlider) sharpnessSlider.value = sharpness;
    if (sharpnessVal) sharpnessVal.textContent = `${sharpness}%`;
    if (sharpnessBadge) sharpnessBadge.textContent = `${sharpness}%`;
  }

  function getEditorSnapshot() {
    return {
      zoom,
      offsetX,
      offsetY,
      rotateDeg,
      isMirrored,
      brightness,
      contrast,
      saturation,
      sharpness
    };
  }

  function updateHistoryButtons() {
    if (!undoBtn || !redoBtn) return;
    undoBtn.disabled = historyIndex <= 0;
    redoBtn.disabled = historyIndex < 0 || historyIndex >= historyStack.length - 1;
  }

  function saveHistory() {
    const snap = getEditorSnapshot();
    const current = historyStack[historyIndex];
    if (
      current &&
      current.zoom === snap.zoom &&
      current.offsetX === snap.offsetX &&
      current.offsetY === snap.offsetY &&
      current.rotateDeg === snap.rotateDeg &&
      current.isMirrored === snap.isMirrored &&
      current.brightness === snap.brightness &&
      current.contrast === snap.contrast &&
      current.saturation === snap.saturation &&
      current.sharpness === snap.sharpness
    ) {
      return;
    }
    historyStack = historyStack.slice(0, historyIndex + 1);
    historyStack.push(snap);
    if (historyStack.length > MAX_HISTORY) historyStack.shift();
    historyIndex = historyStack.length - 1;
    updateHistoryButtons();
  }

  function resetHistory() {
    historyStack = [getEditorSnapshot()];
    historyIndex = 0;
    updateHistoryButtons();
  }

  function applySnapshot(snap) {
    if (!snap) return;
    zoom = snap.zoom;
    offsetX = snap.offsetX;
    offsetY = snap.offsetY;
    rotateDeg = snap.rotateDeg;
    isMirrored = snap.isMirrored;
    brightness = typeof snap.brightness === 'number' ? snap.brightness : 0;
    contrast = typeof snap.contrast === 'number' ? snap.contrast : 0;
    saturation = typeof snap.saturation === 'number' ? snap.saturation : 0;
    sharpness = typeof snap.sharpness === 'number' ? snap.sharpness : 0;

    zoomSlider.value = Math.round(zoom * 100);
    zoomVal.textContent = `${Math.round(zoom * 100)}%`;
    rotateSlider.value = rotateDeg;
    rotateVal.textContent = `${rotateDeg}°`;
    mirrorBtn.classList.toggle('active', isMirrored);
    syncAdjustmentUI();
    renderEditor();
    updateHistoryButtons();
  }

  const layoutPills = document.querySelectorAll('#pf-layout-pills .pill');
  const sheetOptions = document.getElementById('pf-sheet-options');
  const countPills = document.querySelectorAll('#pf-count-pills .pill');
  const customCountWrap = document.getElementById('pf-custom-count-wrap');
  const customCountInput = document.getElementById('pf-custom-count');
  const gapPills = document.querySelectorAll('#pf-gap-pills .pill');
  const cropmarksToggle = document.getElementById('pf-cropmarks');
  const fmtPills = document.querySelectorAll('#pf-fmt-pills .pill');

  const generateBtn = document.getElementById('pf-generate-btn');
  const generateLabel = document.getElementById('pf-generate-label');

  const dimBadge = document.getElementById('pf-dim-badge');
  const editorCanvas = document.getElementById('pf-editor-canvas');
  const editorCtx = editorCanvas.getContext('2d');
  const stagePlaceholder = document.getElementById('pf-stage-placeholder');

  const resEmpty = document.getElementById('pf-result-empty');
  const resBody = document.getElementById('pf-result-body');
  const resBanner = document.getElementById('pf-result-banner');
  const statCm = document.getElementById('pf-stat-cm');
  const statPx = document.getElementById('pf-stat-px');
  const statSize = document.getElementById('pf-stat-size');
  const resImg = document.getElementById('pf-result-img');
  const dlBtn = document.getElementById('pf-download-btn');
  const dlLabel = document.getElementById('pf-download-label');

  // Constants (300 DPI)
  const DPI = 300;
  const CM_TO_PX = DPI / 2.54;
  const MM_TO_PX = DPI / 25.4;

  const PAPER_SIZES = {
    '4r': { label: 'Kertas 4R (10.2 × 15.2 cm)', wCm: 10.2, hCm: 15.2, marginMm: 5 },
    'a4': { label: 'Kertas A4 (21.0 × 29.7 cm)', wCm: 21.0, hCm: 29.7, marginMm: 10 }
  };

  // Deteksi iOS lama (iOS 15 / 16) yang punya batas RAM WebKit ketat
  const isLegacyIOS = (() => {
    const ua = navigator.userAgent || '';
    const isIOS = /iP(hone|ad|od)/i.test(ua);
    const m = ua.match(/OS (\d+)_/);
    const ver = m ? parseInt(m[1], 10) : 99;
    return isIOS && ver <= 16;
  })();

  // State
  let currentFile = null;
  let origImg = null;
  let cutoutImg = null; // Cached transparent PNG from ONNX/Imgly
  let origUrl = null;
  let cutoutUrl = null;
  let outUrl = null;
  let imglyModule = null;
  let isAiRunning = false;

  let widthCm = 3;
  let heightCm = 4;
  let bgColor = 'original';
  let colorMode = 'color'; // color | bw
  let zoom = 1;
  let offsetX = 0; // Normalized in export canvas pixels
  let offsetY = 0;

  let rotateDeg = 0;
  let isMirrored = false;

  // Image adjustment state
  let brightness = 0; // -50 .. +50
  let contrast = 0;   // -50 .. +50
  let saturation = 0; // -100 .. +100
  let sharpness = 0;  // 0 .. 100

  let outputLayout = 'single'; // single | 4r | a4
  let photoCountMode = 'auto';
  let gapMm = 4;
  let outputFmt = 'image/jpeg';

  // Dragging state
  let isDragging = false;
  let dragStartX = 0;
  let dragStartY = 0;
  let startOffsetX = 0;
  let startOffsetY = 0;

  function clampByte(v) {
    return v < 0 ? 0 : (v > 255 ? 255 : v);
  }

  // Terapkan kecerahan, kontras, saturasi, hitam putih, dan ketajaman via piksel Canvas
  // (aman & konsisten di semua browser termasuk iOS Safari / WebKit)
  function applyImageAdjustments(ctx, w, h) {
    const hasTone =
      brightness !== 0 ||
      contrast !== 0 ||
      saturation !== 0 ||
      colorMode === 'bw';
    const hasSharp = sharpness > 0;

    if (!hasTone && !hasSharp) return;

    const imgData = ctx.getImageData(0, 0, w, h);
    const d = imgData.data;

    if (hasTone) {
      // Brightness: -50..+50 -> pergeseran level warna
      const brightOffset = brightness * 2.55 * 0.65;
      // Contrast: -50..+50 -> faktor kontras halus
      const cVal = contrast * 2.55;
      const contrastFactor = (259 * (cVal + 255)) / (255 * (259 - cVal));
      // Saturation: -100..+100 -> 0..2
      const satFactor = 1 + saturation / 100;
      const isBW = colorMode === 'bw';

      for (let i = 0; i < d.length; i += 4) {
        let r = d[i];
        let g = d[i + 1];
        let b = d[i + 2];

        // 1. Kecerahan
        if (brightness !== 0) {
          r += brightOffset;
          g += brightOffset;
          b += brightOffset;
        }

        // 2. Kontras
        if (contrast !== 0) {
          r = contrastFactor * (r - 128) + 128;
          g = contrastFactor * (g - 128) + 128;
          b = contrastFactor * (b - 128) + 128;
        }

        // 3. Hitam Putih atau Saturasi
        if (isBW) {
          const gray = 0.299 * r + 0.587 * g + 0.114 * b;
          r = g = b = gray;
        } else if (saturation !== 0) {
          const gray = 0.299 * r + 0.587 * g + 0.114 * b;
          r = gray + (r - gray) * satFactor;
          g = gray + (g - gray) * satFactor;
          b = gray + (b - gray) * satFactor;
        }

        d[i] = clampByte(r);
        d[i + 1] = clampByte(g);
        d[i + 2] = clampByte(b);
      }
    }

    if (hasSharp) {
      // Unsharp / kernel konvolusi 3x3 proporsional terhadap slider ketajaman (0..100)
      const amount = (sharpness / 100) * 0.85;
      const src = new Uint8ClampedArray(d);
      const stride = w * 4;

      for (let y = 1; y < h - 1; y++) {
        const row = y * stride;
        for (let x = 1; x < w - 1; x++) {
          const idx = row + x * 4;
          for (let ch = 0; ch < 3; ch++) {
            const center = src[idx + ch];
            const blur =
              (src[idx + ch - 4] +
                src[idx + ch + 4] +
                src[idx + ch - stride] +
                src[idx + ch + stride]) * 0.25;
            d[idx + ch] = clampByte(center + (center - blur) * amount * 2.2);
          }
        }
      }
    }

    ctx.putImageData(imgData, 0, 0);
  }

  function getTargetPx() {
    const w = Math.max(100, Math.round(widthCm * CM_TO_PX));
    const h = Math.max(100, Math.round(heightCm * CM_TO_PX));
    return { w, h };
  }

  function updateDimBadge() {
    const { w, h } = getTargetPx();
    dimBadge.textContent = `${widthCm}×${heightCm} cm • ${w}×${h} px`;
    editorCanvas.width = w;
    editorCanvas.height = h;
    renderEditor();
  }

  function getActiveImage() {
    if (bgColor !== 'original' && cutoutImg) return cutoutImg;
    return origImg;
  }

  function drawPasfotoToCanvas(ctx, w, h, showGuide) {
    ctx.clearRect(0, 0, w, h);

    // Fill background
    if (bgColor !== 'original') {
      ctx.fillStyle = bgColor;
      ctx.fillRect(0, 0, w, h);
    } else {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, w, h);
    }

    const img = getActiveImage();
    if (img) {
      const baseScale = Math.max(w / img.width, h / img.height);
      const drawW = img.width * baseScale * zoom;
      const drawH = img.height * baseScale * zoom;

      ctx.save();
      ctx.translate(w / 2 + offsetX, h / 2 + offsetY);
      if (rotateDeg !== 0) {
        ctx.rotate((rotateDeg * Math.PI) / 180);
      }
      if (isMirrored) {
        ctx.scale(-1, 1);
      }
      ctx.drawImage(img, -drawW / 2, -drawH / 2, drawW, drawH);
      ctx.restore();

      // Terapkan kecerahan, kontras, saturasi, B&W, dan ketajaman
      applyImageAdjustments(ctx, w, h);
    }

    // Face & shoulder alignment guide (only in interactive editor)
    if (showGuide && img) {
      ctx.save();
      ctx.strokeStyle = 'rgba(255, 255, 255, 0.85)';
      ctx.lineWidth = Math.max(1.5, w * 0.0045);
      ctx.setLineDash([w * 0.025, w * 0.02]);

      // Head oval guide
      const headCx = w * 0.5;
      const headCy = h * 0.39;
      const headRx = w * 0.24;
      const headRy = h * 0.24;
      ctx.beginPath();
      ctx.ellipse(headCx, headCy, headRx, headRy, 0, 0, Math.PI * 2);
      ctx.stroke();

      // Eye line
      ctx.beginPath();
      ctx.moveTo(w * 0.15, h * 0.37);
      ctx.lineTo(w * 0.85, h * 0.37);
      ctx.stroke();

      // Shoulder arc
      ctx.beginPath();
      ctx.ellipse(w * 0.5, h * 0.96, w * 0.44, h * 0.24, 0, Math.PI * 1.12, Math.PI * 1.88);
      ctx.stroke();

      // Center vertical guide
      ctx.strokeStyle = 'rgba(37, 99, 235, 0.55)';
      ctx.beginPath();
      ctx.moveTo(w * 0.5, h * 0.08);
      ctx.lineTo(w * 0.5, h * 0.92);
      ctx.stroke();
      ctx.restore();
    }
  }

  function renderEditor() {
    const { w, h } = getTargetPx();
    if (editorCanvas.width !== w || editorCanvas.height !== h) {
      editorCanvas.width = w;
      editorCanvas.height = h;
    }
    drawPasfotoToCanvas(editorCtx, w, h, guideToggle.checked);
  }

  // Pointer drag events (works for Mouse & Touch on mobile)
  editorCanvas.addEventListener('pointerdown', (e) => {
    if (!origImg) return;
    isDragging = true;
    editorCanvas.setPointerCapture(e.pointerId);
    dragStartX = e.clientX;
    dragStartY = e.clientY;
    startOffsetX = offsetX;
    startOffsetY = offsetY;
  });

  editorCanvas.addEventListener('pointermove', (e) => {
    if (!isDragging || !origImg) return;
    const rect = editorCanvas.getBoundingClientRect();
    const scaleX = editorCanvas.width / rect.width;
    const scaleY = editorCanvas.height / rect.height;
    offsetX = startOffsetX + (e.clientX - dragStartX) * scaleX;
    offsetY = startOffsetY + (e.clientY - dragStartY) * scaleY;
    renderEditor();
  });

  function stopDrag() { isDragging = false; }
  editorCanvas.addEventListener('pointerup', stopDrag);
  editorCanvas.addEventListener('pointercancel', stopDrag);

  // Upload handling
  changeBtn.addEventListener('click', () => fileInput.click());

  function handleFile(files) {
    const file = files[0];
    if (!file || !file.type.startsWith('image/')) {
      FT.toast('Mohon pilih file foto (JPG, PNG, WebP).');
      return;
    }
    currentFile = file;
    cutoutImg = null;
    if (cutoutUrl) { URL.revokeObjectURL(cutoutUrl); cutoutUrl = null; }
    if (origUrl) URL.revokeObjectURL(origUrl);
    origUrl = URL.createObjectURL(file);

    const img = new Image();
    img.onload = () => {
      origImg = img;
      thumbImg.src = origUrl;
      filenameEl.textContent = `${file.name} (${FT.formatBytes(file.size)})`;
      statusBadge.innerHTML = '&#10004; Foto siap diedit';
      dropEmpty.classList.add('hidden');
      dropSelected.classList.remove('hidden');
      stagePlaceholder.classList.add('hidden');
      removeBgBtn.disabled = false;
      removeBgLabel.textContent = 'Hapus Background (AI)';
      generateBtn.disabled = false;

      zoom = 1;
      offsetX = 0;
      offsetY = 0;
      zoomSlider.value = 100;
      zoomVal.textContent = '100%';
      rotateDeg = 0;
      isMirrored = false;
      rotateSlider.value = 0;
      rotateVal.textContent = '0°';
      mirrorBtn.classList.remove('active');

      brightness = 0;
      contrast = 0;
      saturation = 0;
      sharpness = 0;
      syncAdjustmentUI();

      resetHistory();
      renderEditor();
    };
    img.src = origUrl;
  }

  FT.setupDropzone(dropzone, fileInput, handleFile);

  // Size selection
  sizePills.forEach(p => {
    p.addEventListener('click', () => {
      sizePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      if (p.dataset.w === 'custom') {
        customDimWrap.classList.remove('hidden');
        widthCm = Math.max(1, parseFloat(customWInput.value) || 3);
        heightCm = Math.max(1, parseFloat(customHInput.value) || 4);
      } else {
        customDimWrap.classList.add('hidden');
        widthCm = parseFloat(p.dataset.w);
        heightCm = parseFloat(p.dataset.h);
      }
      updateDimBadge();
    });
  });

  function onCustomDimChange() {
    widthCm = Math.max(1, parseFloat(customWInput.value) || 3);
    heightCm = Math.max(1, parseFloat(customHInput.value) || 4);
    updateDimBadge();
  }
  customWInput.addEventListener('input', onCustomDimChange);
  customHInput.addEventListener('input', onCustomDimChange);

  // Zoom & Guide
  zoomSlider.addEventListener('input', () => {
    zoom = parseInt(zoomSlider.value, 10) / 100;
    zoomVal.textContent = `${zoomSlider.value}%`;
    renderEditor();
  });

  resetPosBtn.addEventListener('click', () => {
    zoom = 1;
    offsetX = 0;
    offsetY = 0;
    rotateDeg = 0;
    isMirrored = false;
    zoomSlider.value = 100;
    zoomVal.textContent = '100%';
    rotateSlider.value = 0;
    rotateVal.textContent = '0°';
    mirrorBtn.classList.remove('active');
    saveHistory();
    renderEditor();
  });

  rotateSlider.addEventListener('input', () => {
    rotateDeg = parseFloat(rotateSlider.value) || 0;
    rotateVal.textContent = `${rotateDeg}°`;
    renderEditor();
  });

  rotateZeroBtn.addEventListener('click', () => {
    rotateDeg = 0;
    rotateSlider.value = 0;
    rotateVal.textContent = '0°';
    saveHistory();
    renderEditor();
  });

  mirrorBtn.addEventListener('click', () => {
    isMirrored = !isMirrored;
    mirrorBtn.classList.toggle('active', isMirrored);
    saveHistory();
    renderEditor();
  });

  // Event listeners untuk Pengaturan Gambar (Kecerahan, Kontras, Saturasi, Ketajaman)
  if (brightnessSlider) {
    brightnessSlider.addEventListener('input', () => {
      brightness = parseInt(brightnessSlider.value, 10) || 0;
      syncAdjustmentUI();
      renderEditor();
    });
    brightnessSlider.addEventListener('change', saveHistory);
  }

  if (contrastSlider) {
    contrastSlider.addEventListener('input', () => {
      contrast = parseInt(contrastSlider.value, 10) || 0;
      syncAdjustmentUI();
      renderEditor();
    });
    contrastSlider.addEventListener('change', saveHistory);
  }

  if (saturationSlider) {
    saturationSlider.addEventListener('input', () => {
      saturation = parseInt(saturationSlider.value, 10) || 0;
      syncAdjustmentUI();
      renderEditor();
    });
    saturationSlider.addEventListener('change', saveHistory);
  }

  if (sharpnessSlider) {
    sharpnessSlider.addEventListener('input', () => {
      sharpness = parseInt(sharpnessSlider.value, 10) || 0;
      syncAdjustmentUI();
      renderEditor();
    });
    sharpnessSlider.addEventListener('change', saveHistory);
  }

  if (resetAdjustBtn) {
    resetAdjustBtn.addEventListener('click', () => {
      brightness = 0;
      contrast = 0;
      saturation = 0;
      sharpness = 0;
      syncAdjustmentUI();
      saveHistory();
      renderEditor();
    });
  }

  // Catat riwayat saat selesai menggeser slider atau menggeser foto
  zoomSlider.addEventListener('change', saveHistory);
  rotateSlider.addEventListener('change', saveHistory);
  ['pointerup', 'mouseup', 'touchend'].forEach((evt) => {
    editorCanvasEl.addEventListener(evt, () => setTimeout(saveHistory, 0));
  });

  // Tombol Undo & Redo
  if (undoBtn) {
    undoBtn.addEventListener('click', () => {
      if (historyIndex > 0) {
        historyIndex--;
        applySnapshot(historyStack[historyIndex]);
      }
    });
  }

  if (redoBtn) {
    redoBtn.addEventListener('click', () => {
      if (historyIndex < historyStack.length - 1) {
        historyIndex++;
        applySnapshot(historyStack[historyIndex]);
      }
    });
  }

  // Shortcut Ctrl+Z / Ctrl+Y di desktop
  document.addEventListener('keydown', (e) => {
    if (pfSection.classList.contains('hidden')) return;
    if (e.target && /^(INPUT|TEXTAREA|SELECT)$/.test(e.target.tagName)) return;
    const mod = e.ctrlKey || e.metaKey;
    if (!mod) return;

    if (e.key.toLowerCase() === 'z' && !e.shiftKey) {
      e.preventDefault();
      if (undoBtn) undoBtn.click();
    } else if (e.key.toLowerCase() === 'y' || (e.key.toLowerCase() === 'z' && e.shiftKey)) {
      e.preventDefault();
      if (redoBtn) redoBtn.click();
    }
  });

  guideToggle.addEventListener('change', renderEditor);
  colorModePills.forEach(p => {
    p.addEventListener('click', () => {
      colorModePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      colorMode = p.dataset.colormode;
      renderEditor();
    });
  });

  // Background color pills
  function selectBgColor(color, activePillEl) {
    bgPills.forEach(x => x.classList.remove('active'));
    if (activePillEl) activePillEl.classList.add('active');
    bgColor = color;

    if (color !== 'original' && currentFile && !cutoutImg && !isAiRunning) {
      FT.toast('Menjalankan AI penghapus background...');
      runBgRemoval();
    } else {
      renderEditor();
    }
  }

  bgPills.forEach(p => {
    if (p.classList.contains('pf-color-label')) return;
    p.addEventListener('click', () => selectBgColor(p.dataset.bg, p));
  });

  customColorInput.addEventListener('input', () => {
    selectBgColor(customColorInput.value, customColorInput.closest('.pf-color-label'));
  });

  // Dynamic ONNX / @imgly/background-removal loader
  async function loadImgly() {
    if (imglyModule) return imglyModule;
    const urls = [
      'https://esm.sh/@imgly/background-removal@1.5.5',
      'https://cdn.jsdelivr.net/npm/@imgly/background-removal@1.5.5/+esm'
    ];
    let lastErr = null;
    for (const url of urls) {
      try {
        imglyModule = await import(url);
        return imglyModule;
      } catch (err) {
        lastErr = err;
      }
    }
    throw lastErr || new Error('Gagal memuat library AI ONNX. Pastikan koneksi internet aktif saat pertama kali.');
  }

  // Haluskan tepi alpha (anti-halo) pada area rambut sebelum ditempel ke background merah/biru
  function refineCutoutEdges(imgOrCanvas, strength = 0.45) {
    const w = imgOrCanvas.width;
    const h = imgOrCanvas.height;
    const c = document.createElement('canvas');
    c.width = w;
    c.height = h;
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(imgOrCanvas, 0, 0, w, h);

    const imgData = ctx.getImageData(0, 0, w, h);
    const d = imgData.data;

    for (let i = 0; i < d.length; i += 4) {
      const a = d[i + 3];
      if (a === 0 || a === 255) continue;

      const norm = a / 255;
      let adjusted = norm;
      if (norm < 0.25) {
        adjusted = norm * (1 - strength);
      } else if (norm > 0.85) {
        adjusted = Math.min(1, norm + (1 - norm) * 0.35);
      }
      d[i + 3] = Math.round(adjusted * 255);

      // Sedikit gelapkan piksel semi-transparan agar sisa warna latar terang tidak menyala
      if (norm < 0.65) {
        const dim = 1 - (0.18 * strength);
        d[i] = Math.round(d[i] * dim);
        d[i + 1] = Math.round(d[i + 1] * dim);
        d[i + 2] = Math.round(d[i + 2] * dim);
      }
    }

    ctx.putImageData(imgData, 0, 0);
    return c;
  }

  // Perkecil dimensi foto sementara sebelum diproses AI agar RAM iPhone tidak jebol
  async function downscaleForAI(file, maxSide = 1024) {
    return new Promise((resolve) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        const w = img.naturalWidth || img.width;
        const h = img.naturalHeight || img.height;
        if (Math.max(w, h) <= maxSide) {
          URL.revokeObjectURL(url);
          resolve(file);
          return;
        }
        const scale = maxSide / Math.max(w, h);
        const tw = Math.round(w * scale);
        const th = Math.round(h * scale);
        const c = document.createElement('canvas');
        c.width = tw;
        c.height = th;
        const ctx = c.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, tw, th);
        ctx.drawImage(img, 0, 0, tw, th);
        c.toBlob((blob) => {
          // Bersihkan memori kanvas langsung
          c.width = 0;
          c.height = 0;
          URL.revokeObjectURL(url);
          resolve(blob || file);
        }, 'image/jpeg', 0.9);
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        resolve(file);
      };
      img.src = url;
    });
  }

  // Helper watchdog agar proses AI tidak pernah stuck selamanya di 25%
  function runWithStallGuard(taskPromise, getLastProgressAt, opts = {}) {
    const stallMs = opts.stallMs || 45000;
    const totalMs = opts.totalMs || 180000;
    const startTime = Date.now();

    return new Promise((resolve, reject) => {
      let settled = false;
      const timer = setInterval(() => {
        const now = Date.now();
        if (now - getLastProgressAt() > stallMs) {
          if (!settled) {
            settled = true;
            clearInterval(timer);
            reject(new Error('Proses AI berhenti merespons (timeout). Periksa koneksi internet atau coba ulangi.'));
          }
        } else if (now - startTime > totalMs) {
          if (!settled) {
            settled = true;
            clearInterval(timer);
            reject(new Error('Waktu pemrosesan AI habis. Coba gunakan foto berukuran lebih kecil.'));
          }
        }
      }, 2000);

      taskPromise.then(
        (res) => {
          if (!settled) {
            settled = true;
            clearInterval(timer);
            resolve(res);
          }
        },
        (err) => {
          if (!settled) {
            settled = true;
            clearInterval(timer);
            reject(err);
          }
        }
      );
    });
  }

  // Format label progress per tahap agar tidak terkesan stuck di angka file sebelumnya
  function updateAiProgressUI(key, current, total, state) {
    const k = String(key || '').toLowerCase();
    const rawPct = total > 0 ? Math.min(100, Math.round((current / total) * 100)) : 0;

    if (k.includes('fetch')) {
      const filePart = k.split('/').pop() || 'aset';
      state.files[k] = rawPct;
      const vals = Object.values(state.files);
      const avg = vals.length ? Math.round(vals.reduce((a, b) => a + b, 0) / vals.length) : rawPct;
      const displayPct = Math.max(10, Math.min(82, Math.round(10 + avg * 0.72)));
      if (displayPct >= state.maxDisplayPct) {
        state.maxDisplayPct = displayPct;
      }
      aiProgFill.style.width = `${state.maxDisplayPct}%`;
      if (filePart.includes('wasm') || filePart.includes('onnx')) {
        aiProgText.textContent = `Mengunduh komponen AI (${rawPct}%)...`;
      } else {
        aiProgText.textContent = `Mengunduh model AI (${rawPct}%)...`;
      }
    } else if (k.includes('compute') || k.includes('inference')) {
      const displayPct = Math.max(state.maxDisplayPct, Math.min(98, Math.round(82 + rawPct * 0.16)));
      state.maxDisplayPct = displayPct;
      aiProgFill.style.width = `${displayPct}%`;
      aiProgText.textContent = rawPct > 0
        ? `Memproses potongan objek AI (${rawPct}%)...`
        : 'Memproses potongan objek AI...';
    } else if (total > 0) {
      const displayPct = Math.max(state.maxDisplayPct, Math.min(95, rawPct));
      state.maxDisplayPct = displayPct;
      aiProgFill.style.width = `${displayPct}%`;
      aiProgText.textContent = `Menyiapkan AI (${rawPct}%)...`;
    }
  }

  async function runBgRemoval() {
    if (!currentFile || isAiRunning) return;
    isAiRunning = true;
    removeBgBtn.disabled = true;
    generateBtn.disabled = true;
    aiProgWrap.classList.remove('hidden');
    aiProgFill.style.width = '8%';
    aiProgText.textContent = 'Memuat mesin AI ONNX...';

    try {
      const mod = await loadImgly();
      const removeBackground = mod.removeBackground || (mod.default && mod.default.removeBackground) || mod.default;
      if (typeof removeBackground !== 'function') {
        throw new Error('Fungsi removeBackground tidak ditemukan.');
      }

      // Pada iOS 15/16: batasi resolusi 640px, model quint8, dan matikan proxyToWorker
      // agar Safari/WebKit tidak deadlock atau kehabisan RAM saat inisialisasi WASM
      const maxSide = isLegacyIOS ? 640 : 1024;
      const aiInput = await downscaleForAI(currentFile, maxSide);
      const aiModel = isLegacyIOS ? 'isnet_quint8' : 'isnet_fp16';
      const useWorker = !isLegacyIOS;

      const progState = {
        files: {},
        maxDisplayPct: 10
      };
      let lastProgressAt = Date.now();

      aiProgText.textContent = isLegacyIOS
        ? 'Menyiapkan mode hemat RAM iOS...'
        : 'Menghubungkan ke model AI...';

      const bgTask = removeBackground(aiInput, {
        model: aiModel,
        device: 'cpu',
        proxyToWorker: useWorker,
        output: { format: 'image/png', quality: isLegacyIOS ? 0.85 : 0.92 },
        progress: (key, current, total) => {
          lastProgressAt = Date.now();
          updateAiProgressUI(key, current, total, progState);
        }
      });

      const blob = await runWithStallGuard(bgTask, () => lastProgressAt, {
        stallMs: isLegacyIOS ? 60000 : 45000,
        totalMs: isLegacyIOS ? 210000 : 150000
      });

      aiProgFill.style.width = '99%';
      aiProgText.textContent = 'Merapikan tepi rambut & hasil...';

      if (cutoutUrl) URL.revokeObjectURL(cutoutUrl);
      cutoutUrl = URL.createObjectURL(blob);

      const rawCutout = await new Promise((resolve, reject) => {
        const img = new Image();
        img.onload = () => resolve(img);
        img.onerror = reject;
        img.src = cutoutUrl;
      });

      // Proses anti-halo sekali saja; ganti warna Merah/Biru/Putih tetap instan
      cutoutImg = refineCutoutEdges(rawCutout, 0.45);
      // Bebaskan URL sementara setelah gambar selesai disalin ke kanvas cutout
      URL.revokeObjectURL(cutoutUrl);
      cutoutUrl = null;

      // Jika warna masih 'original', otomatis pilih Merah agar perubahan langsung terlihat
      if (bgColor === 'original') {
        const redPill = document.querySelector('#pf-bg-pills [data-bg="#db1514"]');
        bgPills.forEach(x => x.classList.remove('active'));
        if (redPill) redPill.classList.add('active');
        bgColor = '#db1514';
      }

      statusBadge.innerHTML = '&#10004; Background AI dihapus';
      removeBgLabel.textContent = 'Background Dihapus (Ulangi AI)';
      aiHint.textContent = 'Background berhasil dihapus! Klik warna Merah, Biru, Putih, atau Custom untuk ganti warna secara instan.';
      renderEditor();
      FT.toast('Background berhasil dihapus!');
    } catch (err) {
      console.error('AI BG Removal Error:', err);
      const msg = (err && err.message) ? err.message : 'Coba ulangi atau cek koneksi internet.';
      aiHint.textContent = `Gagal memproses AI: ${msg}`;
      FT.toast('Gagal menghapus background: ' + msg);
    } finally {
      isAiRunning = false;
      aiProgWrap.classList.add('hidden');
      aiProgFill.style.width = '0%';
      removeBgBtn.disabled = !currentFile;
      generateBtn.disabled = !origImg;
    }
  }

  removeBgBtn.addEventListener('click', runBgRemoval);

  // Sheet layout controls
  layoutPills.forEach(p => {
    p.addEventListener('click', () => {
      layoutPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      outputLayout = p.dataset.layout;
      sheetOptions.classList.toggle('hidden', outputLayout === 'single');
      generateLabel.textContent =
        outputLayout === 'single' ? 'Buat Pasfoto Satuan' :
        outputLayout === '4r' ? 'Buat Lembar Cetak 4R' : 'Buat Lembar Cetak A4';
    });
  });

  countPills.forEach(p => {
    p.addEventListener('click', () => {
      countPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      photoCountMode = p.dataset.count;
      customCountWrap.classList.toggle('hidden', photoCountMode !== 'custom');
    });
  });

  gapPills.forEach(p => {
    p.addEventListener('click', () => {
      gapPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      gapMm = parseInt(p.dataset.gap, 10);
    });
  });

  fmtPills.forEach(p => {
    p.addEventListener('click', () => {
      fmtPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      outputFmt = p.dataset.fmt;
    });
  });

  // Generate final output (Single or 4R/A4 Sheet)
  generateBtn.addEventListener('click', () => {
    if (!origImg) return;

    const { w: photoW, h: photoH } = getTargetPx();

    // 1. Render clean single pasfoto (tanpa garis bantu)
    const singleCanvas = document.createElement('canvas');
    singleCanvas.width = photoW;
    singleCanvas.height = photoH;
    drawPasfotoToCanvas(singleCanvas.getContext('2d'), photoW, photoH, false);

    let finalCanvas = singleCanvas;
    let infoCm = `${widthCm} × ${heightCm} cm`;
    let bannerMsg = `&#10004; Pasfoto ${widthCm}×${heightCm} cm (300 DPI) siap diunduh!`;
    let outFileName = `pasfoto-${widthCm}x${heightCm}cm`;

    // 2. Jika mode Kertas 4R atau A4, susun rapi di kanvas kertas 300 DPI
    if (outputLayout === '4r' || outputLayout === 'a4') {
      const paper = PAPER_SIZES[outputLayout];
      const paperW = Math.round(paper.wCm * CM_TO_PX);
      const paperH = Math.round(paper.hCm * CM_TO_PX);
      const marginPx = Math.round(paper.marginMm * MM_TO_PX);
      const gapPx = Math.round(gapMm * MM_TO_PX);

      const availW = paperW - marginPx * 2;
      const availH = paperH - marginPx * 2;

      const cols = Math.max(1, Math.floor((availW + gapPx) / (photoW + gapPx)));
      const rows = Math.max(1, Math.floor((availH + gapPx) / (photoH + gapPx)));
      const maxFit = cols * rows;

      let targetCount = maxFit;
      if (photoCountMode === 'custom') {
        targetCount = Math.min(maxFit, Math.max(1, parseInt(customCountInput.value, 10) || maxFit));
      } else if (photoCountMode !== 'auto') {
        targetCount = Math.min(maxFit, parseInt(photoCountMode, 10));
      }

      const sheetCanvas = document.createElement('canvas');
      sheetCanvas.width = paperW;
      sheetCanvas.height = paperH;
      const sCtx = sheetCanvas.getContext('2d');

      // Putih bersih sebagai kertas foto
      sCtx.fillStyle = '#ffffff';
      sCtx.fillRect(0, 0, paperW, paperH);

      // Pusatkan grid secara horizontal di kertas
      const usedCols = Math.min(cols, targetCount);
      const usedRows = Math.ceil(targetCount / cols);
      const totalGridW = usedCols * photoW + (usedCols - 1) * gapPx;
      const startX = Math.round((paperW - totalGridW) / 2);
      const startY = marginPx;

      const drawCrop = cropmarksToggle.checked;

      let drawn = 0;
      for (let r = 0; r < usedRows && drawn < targetCount; r++) {
        for (let c = 0; c < cols && drawn < targetCount; c++) {
          const x = startX + c * (photoW + gapPx);
          const y = startY + r * (photoH + gapPx);
          sCtx.drawImage(singleCanvas, x, y, photoW, photoH);

          if (drawCrop) {
            sCtx.save();
            sCtx.strokeStyle = '#cbd5e1';
            sCtx.lineWidth = 2;
            sCtx.strokeRect(x, y, photoW, photoH);
            sCtx.restore();
          }
          drawn++;
        }
      }

      finalCanvas = sheetCanvas;
      infoCm = `${outputLayout.toUpperCase()} (${drawn} foto)`;
      bannerMsg = `&#10004; Lembar cetak ${outputLayout.toUpperCase()} berisi ${drawn} pasfoto (${widthCm}×${heightCm} cm) siap cetak!`;
      outFileName = `pasfoto-${widthCm}x${heightCm}cm-${outputLayout}-${drawn}pcs`;
    }

    const ext = outputFmt === 'image/png' ? 'png' : 'jpg';
    const quality = outputFmt === 'image/jpeg' ? 0.95 : undefined;

    finalCanvas.toBlob((blob) => {
      if (!blob) {
        FT.toast('Gagal membuat file gambar.');
        return;
      }
      if (outUrl) URL.revokeObjectURL(outUrl);
      outUrl = URL.createObjectURL(blob);

      resBanner.innerHTML = bannerMsg;
      statCm.textContent = infoCm;
      statPx.textContent = `${finalCanvas.width} × ${finalCanvas.height} px`;
      statSize.textContent = FT.formatBytes(blob.size);

      resImg.src = outUrl;
      dlBtn.href = outUrl;
      dlBtn.download = `${outFileName}.${ext}`;
      dlLabel.textContent = `Unduh ${outFileName}.${ext} (${FT.formatBytes(blob.size)})`;

      resEmpty.classList.add('hidden');
      resBody.classList.remove('hidden');
    }, outputFmt, quality);
  });

  // Init default badge
  syncAdjustmentUI();
  updateDimBadge();
})();

/* === AKORDION PASFOTO: DEFAULT TERBUKA DI PC, TERTUTUP DI HP === */
(() => {
  const desktopMQ = window.matchMedia('(min-width: 901px)');

  function syncPasfotoAccordions(isDesktop) {
    const accordions = document.querySelectorAll('#panel-image details');
    accordions.forEach((el) => {
      if (isDesktop) {
        el.setAttribute('open', '');
      } else {
        el.removeAttribute('open');
      }
    });
  }

  // Terapkan saat halaman pertama kali dimuat
  syncPasfotoAccordions(desktopMQ.matches);

  // Ikuti perubahan jika ukuran jendela browser diubah antara PC <-> HP
  if (typeof desktopMQ.addEventListener === 'function') {
    desktopMQ.addEventListener('change', (e) => syncPasfotoAccordions(e.matches));
  } else if (typeof desktopMQ.addListener === 'function') {
    desktopMQ.addListener((e) => syncPasfotoAccordions(e.matches));
  }

  // Pastikan tetap tersinkron saat berpindah sub-mode ke Pasfoto
  const submodePills = document.getElementById('img-submode-pills');
  if (submodePills) {
    submodePills.addEventListener('click', () => {
      setTimeout(() => syncPasfotoAccordions(desktopMQ.matches), 0);
    });
  }
})();
