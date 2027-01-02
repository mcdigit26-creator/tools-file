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
  const bgStrengthSlider = document.getElementById('pf-bg-strength');
  const bgStrengthVal = document.getElementById('pf-bg-strength-val');
  const bgProtectSlider = document.getElementById('pf-bg-protect');
  const bgProtectVal = document.getElementById('pf-bg-protect-val');
  const bgSmoothSlider = document.getElementById('pf-bg-smooth');
  const bgSmoothVal = document.getElementById('pf-bg-smooth-val');
  const bgRefinePresets = document.querySelectorAll('#pf-bg-refine-presets .pf-refine-preset');
  const bgRefineResetBtn = document.getElementById('pf-bg-refine-reset');
  const colorModePills = document.querySelectorAll('#pf-colormode-pills .pill');

  const zoomSlider = document.getElementById('pf-zoom');
  const zoomVal = document.getElementById('pf-zoom-val');
  const resetPosBtn = document.getElementById('pf-reset-pos');
  const guideToggle = document.getElementById('pf-guide-toggle');

  const rotateSlider = document.getElementById('pf-rotate');
  const rotateVal = document.getElementById('pf-rotate-val');
  const rotateZeroBtn = document.getElementById('pf-rotate-zero');
  const mirrorBtn = document.getElementById('pf-mirror-btn');

  const brightSlider = document.getElementById('pf-brightness');
  const brightVal = document.getElementById('pf-brightness-val');
  const brightBadge = document.getElementById('pf-brightness-badge');
  const contrastSlider = document.getElementById('pf-contrast');
  const contrastVal = document.getElementById('pf-contrast-val');
  const contrastBadge = document.getElementById('pf-contrast-badge');
  const satSlider = document.getElementById('pf-saturation');
  const satVal = document.getElementById('pf-saturation-val');
  const satBadge = document.getElementById('pf-saturation-badge');
  const sharpSlider = document.getElementById('pf-sharpness');
  const sharpVal = document.getElementById('pf-sharpness-val');
  const sharpBadge = document.getElementById('pf-sharpness-badge');
  const resetAdjustBtn = document.getElementById('pf-reset-adjust');

  const undoBtn = document.getElementById('pf-undo-btn');
  const redoBtn = document.getElementById('pf-redo-btn');
  const pfSection = document.getElementById('img-sub-pasfoto');
  const editorCanvasEl = document.getElementById('pf-editor-canvas');

  let historyStack = [];
  let historyIndex = -1;
  const MAX_HISTORY = 40;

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
    brightness = snap.brightness ?? 0;
    contrast = snap.contrast ?? 0;
    saturation = snap.saturation ?? 0;
    sharpness = snap.sharpness ?? 0;
    zoomSlider.value = Math.round(zoom * 100);
    zoomVal.textContent = `${Math.round(zoom * 100)}%`;
    rotateSlider.value = rotateDeg;
    rotateVal.textContent = `${rotateDeg}°`;
    mirrorBtn.classList.toggle('active', isMirrored);
    syncAdjustUI();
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

  // Deteksi iOS / iPadOS lawas (iOS 15 / 16) yang punya batas RAM WebKit ketat & tanpa WASM SIMD
  const iosInfo = (() => {
    const ua = navigator.userAgent || '';
    const isIOS = /iP(hone|ad|od)/i.test(ua) ||
      (navigator.platform === 'MacIntel' && (navigator.maxTouchPoints || 0) > 1);
    const m = ua.match(/OS (\d+)_/i) || ua.match(/Version\/(\d+)\./i);
    const ver = m ? parseInt(m[1], 10) : 99;
    return { isIOS, ver, isLegacy: isIOS && ver <= 16, isIOS15: isIOS && ver <= 15 };
  })();
  const isLegacyIOS = iosInfo.isLegacy;

  // State
  let currentFile = null;
  let origImg = null;
  let rawCutoutCanvas = null; // Raw transparent cutout before edge refinement (for instant real-time re-tuning)
  let cutoutImg = null; // Refined transparent canvas cached for preview & export
  let origUrl = null;
  let cutoutUrl = null;
  let outUrl = null;
  let imglyModule = null;
  let isAiRunning = false;
  let refineRafId = null;

  const BG_REFINE_KEY = 'ct7_pf_bg_refine';
  const BG_REFINE_DEFAULT = { strength: 45, protect: 60, smooth: 35 };
  let bgRefine = { ...BG_REFINE_DEFAULT };
  try {
    const saved = JSON.parse(localStorage.getItem(BG_REFINE_KEY) || 'null');
    if (saved && typeof saved === 'object') {
      bgRefine = {
        strength: Math.min(100, Math.max(0, Number(saved.strength ?? BG_REFINE_DEFAULT.strength))),
        protect: Math.min(100, Math.max(0, Number(saved.protect ?? BG_REFINE_DEFAULT.protect))),
        smooth: Math.min(100, Math.max(0, Number(saved.smooth ?? BG_REFINE_DEFAULT.smooth)))
      };
    }
  } catch (_) {}

  let widthCm = 3;
  let heightCm = 4;
  let bgColor = 'original';
  let colorMode = 'color'; // color | bw
  let zoom = 1;
  let offsetX = 0; // Normalized in export canvas pixels
  let offsetY = 0;

  let rotateDeg = 0;
  let isMirrored = false;

  let brightness = 0; // -50..50
  let contrast = 0;   // -50..50
  let saturation = 0; // -100..100
  let sharpness = 0;  // 0..100
  let adjustRafId = null;
  let dragRafId = null;
  let adjustedCacheCanvas = null;
  let adjustedCacheKey = '';
  let adjustedCacheSource = null;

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

  function formatSignedPct(val, showPlusForZero = false) {
    const n = Math.round(Number(val) || 0);
    if (n > 0) return `+${n}%`;
    if (n === 0 && showPlusForZero) return '+0%';
    return `${n}%`;
  }

  function syncAdjustUI() {
    if (brightSlider) brightSlider.value = String(brightness);
    if (brightVal) brightVal.textContent = formatSignedPct(brightness);
    if (brightBadge) brightBadge.textContent = formatSignedPct(brightness, true);

    if (contrastSlider) contrastSlider.value = String(contrast);
    if (contrastVal) contrastVal.textContent = formatSignedPct(contrast);
    if (contrastBadge) contrastBadge.textContent = formatSignedPct(contrast);

    if (satSlider) satSlider.value = String(saturation);
    if (satVal) satVal.textContent = formatSignedPct(saturation);
    if (satBadge) satBadge.textContent = formatSignedPct(saturation);

    if (sharpSlider) sharpSlider.value = String(sharpness);
    if (sharpVal) sharpVal.textContent = `${Math.round(sharpness)}%`;
    if (sharpBadge) sharpBadge.textContent = `${Math.round(sharpness)}%`;
  }

  // Penyesuaian warna & ketajaman berbasis ImageData (100% kompatibel iOS Safari/Chrome/Firefox)
  function applyImageAdjustments(targetCtx, w, h) {
    const imgData = targetCtx.getImageData(0, 0, w, h);
    const d = imgData.data;

    // 1. Kecerahan, Kontras, Saturasi (lewat 1 pass cepat hanya pada piksel alpha > 0)
    if (brightness !== 0 || contrast !== 0 || saturation !== 0) {
      const brightFactor = 1 + (brightness / 100) * 0.9;
      const brightLift = (brightness / 100) * 28;
      const contrastFactor = Math.max(0.2, (100 + contrast * 1.4) / 100);
      const satFactor = 1 + (saturation / 100);

      for (let i = 0; i < d.length; i += 4) {
        if (d[i + 3] === 0) continue;

        let r = d[i];
        let g = d[i + 1];
        let b = d[i + 2];

        if (brightness !== 0) {
          r = r * brightFactor + brightLift;
          g = g * brightFactor + brightLift;
          b = b * brightFactor + brightLift;
        }
        if (contrast !== 0) {
          r = (r - 128) * contrastFactor + 128;
          g = (g - 128) * contrastFactor + 128;
          b = (b - 128) * contrastFactor + 128;
        }
        if (saturation !== 0) {
          const gray = 0.299 * r + 0.587 * g + 0.114 * b;
          r = gray + (r - gray) * satFactor;
          g = gray + (g - gray) * satFactor;
          b = gray + (b - gray) * satFactor;
        }

        d[i] = r < 0 ? 0 : r > 255 ? 255 : r;
        d[i + 1] = g < 0 ? 0 : g > 255 ? 255 : g;
        d[i + 2] = b < 0 ? 0 : b > 255 ? 255 : b;
      }
    }

    // 2. Ketajaman (3x3 sharpen convolution, menjaga alpha asli)
    if (sharpness > 0 && w > 2 && h > 2) {
      const amount = (sharpness / 100) * 1.25;
      const centerW = 1 + 4 * amount;
      const src = new Uint8ClampedArray(d);
      const rowStride = w * 4;

      for (let y = 1; y < h - 1; y++) {
        const rowOff = y * rowStride;
        for (let x = 1; x < w - 1; x++) {
          const idx = rowOff + x * 4;
          if (src[idx + 3] === 0) continue;

          for (let ch = 0; ch < 3; ch++) {
            const c = src[idx + ch];
            const up = src[idx - rowStride + ch];
            const dn = src[idx + rowStride + ch];
            const lf = src[idx - 4 + ch];
            const rt = src[idx + 4 + ch];
            const v = c * centerW - (up + dn + lf + rt) * amount;
            d[idx + ch] = v < 0 ? 0 : v > 255 ? 255 : v;
          }
        }
      }
    }

    targetCtx.putImageData(imgData, 0, 0);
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

  function invalidateAdjustedCache() {
    adjustedCacheKey = '';
    adjustedCacheSource = null;
  }

  function getAdjustedImage(img) {
    const hasAdjust = brightness !== 0 || contrast !== 0 || saturation !== 0 || sharpness > 0;
    if (!hasAdjust || !img) return img;
    const key = `${brightness}|${contrast}|${saturation}|${sharpness}`;
    if (adjustedCacheCanvas && adjustedCacheSource === img && adjustedCacheKey === key) {
      return adjustedCacheCanvas;
    }

    const srcW = img.naturalWidth || img.width;
    const srcH = img.naturalHeight || img.height;
    const maxCacheSide = 1024;
    const scale = Math.max(srcW, srcH) > maxCacheSide ? maxCacheSide / Math.max(srcW, srcH) : 1;
    const tw = Math.max(1, Math.round(srcW * scale));
    const th = Math.max(1, Math.round(srcH * scale));

    if (!adjustedCacheCanvas) {
      adjustedCacheCanvas = document.createElement('canvas');
    }
    if (adjustedCacheCanvas.width !== tw || adjustedCacheCanvas.height !== th) {
      adjustedCacheCanvas.width = tw;
      adjustedCacheCanvas.height = th;
    }
    const cCtx = adjustedCacheCanvas.getContext('2d', { willReadFrequently: true });
    cCtx.clearRect(0, 0, tw, th);
    cCtx.drawImage(img, 0, 0, tw, th);
    applyImageAdjustments(cCtx, tw, th);

    adjustedCacheSource = img;
    adjustedCacheKey = key;
    return adjustedCacheCanvas;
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

    const rawImg = getActiveImage();
    if (rawImg) {
      const img = getAdjustedImage(rawImg);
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
    }
    const img = rawImg;

    // Konversi ke Hitam Putih (Grayscale) — aman di semua browser & iOS Safari
    if (colorMode === 'bw' && img) {
      const imgData = ctx.getImageData(0, 0, w, h);
      const d = imgData.data;
      for (let i = 0; i < d.length; i += 4) {
        const gray = 0.299 * d[i] + 0.587 * d[i + 1] + 0.114 * d[i + 2];
        d[i] = d[i + 1] = d[i + 2] = gray;
      }
      ctx.putImageData(imgData, 0, 0);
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
    if (!dragRafId) {
      dragRafId = requestAnimationFrame(() => {
        dragRafId = null;
        renderEditor();
      });
    }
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
    invalidateAdjustedCache();
    if (rawCutoutCanvas) { rawCutoutCanvas.width = 0; rawCutoutCanvas.height = 0; rawCutoutCanvas = null; }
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
      syncAdjustUI();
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

  function onCustomDimChange(showWarning = false) {
    const rawW = parseFloat(customWInput.value);
    const rawH = parseFloat(customHInput.value);
    const invalidW = Number.isNaN(rawW) || rawW < 1 || rawW > 20;
    const invalidH = Number.isNaN(rawH) || rawH < 1 || rawH > 25;
    widthCm = invalidW ? (rawW > 20 ? 20 : 3) : rawW;
    heightCm = invalidH ? (rawH > 25 ? 25 : 4) : rawH;
    if (showWarning && (invalidW || invalidH)) {
      customWInput.value = String(widthCm);
      customHInput.value = String(heightCm);
      FT.toast('Ukuran custom pasfoto harus 1–20 cm (L) × 1–25 cm (T).');
    }
    updateDimBadge();
  }
  customWInput.addEventListener('input', () => onCustomDimChange(false));
  customHInput.addEventListener('input', () => onCustomDimChange(false));
  customWInput.addEventListener('blur', () => onCustomDimChange(true));
  customHInput.addEventListener('blur', () => onCustomDimChange(true));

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

  // Kontrol Pengaturan Gambar (Kecerahan, Kontras, Saturasi, Ketajaman)
  function scheduleAdjustRender() {
    syncAdjustUI();
    if (!origImg) return;
    if (adjustRafId) cancelAnimationFrame(adjustRafId);
    adjustRafId = requestAnimationFrame(() => {
      adjustRafId = null;
      renderEditor();
    });
  }

  function bindAdjustSlider(sliderEl, setter) {
    if (!sliderEl) return;
    sliderEl.addEventListener('input', () => {
      setter(parseFloat(sliderEl.value) || 0);
      scheduleAdjustRender();
    });
    sliderEl.addEventListener('change', () => {
      setter(parseFloat(sliderEl.value) || 0);
      syncAdjustUI();
      saveHistory();
    });
  }

  bindAdjustSlider(brightSlider, (v) => { brightness = v; });
  bindAdjustSlider(contrastSlider, (v) => { contrast = v; });
  bindAdjustSlider(satSlider, (v) => { saturation = v; });
  bindAdjustSlider(sharpSlider, (v) => { sharpness = v; });

  if (resetAdjustBtn) {
    resetAdjustBtn.addEventListener('click', () => {
      brightness = 0;
      contrast = 0;
      saturation = 0;
      sharpness = 0;
      syncAdjustUI();
      saveHistory();
      renderEditor();
      FT.toast('Pengaturan gambar direset!');
    });
  }
  syncAdjustUI();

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
    if (typeof Object.hasOwn !== 'function') {
      Object.defineProperty(Object, 'hasOwn', {
        value: function (obj, prop) {
          if (obj == null) throw new TypeError('Cannot convert undefined or null to object');
          return Object.prototype.hasOwnProperty.call(Object(obj), prop);
        },
        configurable: true,
        writable: true
      });
    }
    const urls = [
      'https://esm.sh/@imgly/background-removal@1.5.5?target=es2020',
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

  // Haluskan tepi alpha (anti-halo) & lindungi area badan/hijab/baju agar tidak tembus
  function refineCutoutEdges(imgOrCanvas, opts = {}) {
    const strengthPct = Math.min(100, Math.max(0, Number(opts.strength ?? BG_REFINE_DEFAULT.strength)));
    const protectPct = Math.min(100, Math.max(0, Number(opts.protect ?? BG_REFINE_DEFAULT.protect)));
    const smoothPct = Math.min(100, Math.max(0, Number(opts.smooth ?? BG_REFINE_DEFAULT.smooth)));

    const s = strengthPct / 100; // 0..1: seberapa agresif latar/halo tipis dihapus
    const p = protectPct / 100;  // 0..1: seberapa kuat area badan/baju/hijab dipadatkan (anti-tembus)
    const f = smoothPct / 100;   // 0..1: lebar transisi halus di tepi objek

    // Rentang smoothstep [lowEdge, highEdge] dalam skala 0..1
    const lowBase = 0.02 + s * 0.36;    // 0.02 (0%) .. 0.38 (100%)
    const highBase = 0.96 - p * 0.62;   // 0.96 (0%) .. 0.34 (100%)
    const mid = (lowBase + highBase) * 0.5;
    const minHalf = 0.02 + f * 0.22;
    let lowEdge = Math.min(lowBase, mid - minHalf);
    let highEdge = Math.max(highBase, mid + minHalf);
    lowEdge = Math.max(0, Math.min(0.85, lowEdge));
    highEdge = Math.max(lowEdge + 0.02, Math.min(1, highEdge));

    // Precompute 256-entry alpha lookup table (sangat cepat & real-time)
    const lut = new Uint8Array(256);
    const invSpan = 1 / (highEdge - lowEdge);
    for (let i = 0; i < 256; i++) {
      const norm = i / 255;
      let out;
      if (norm <= lowEdge) {
        out = 0;
      } else if (norm >= highEdge) {
        out = 1;
      } else {
        const t = (norm - lowEdge) * invSpan;
        out = t * t * (3 - 2 * t); // cubic smoothstep
      }
      // Saat proteksi badan tinggi, angkat sedikit alpha rendah-menengah agar tidak mudah tembus
      if (p > 0.5 && norm > 0.12 && norm < highEdge) {
        const boost = (p - 0.5) * 2;
        out = Math.min(1, out + (1 - out) * boost * 0.35 * norm);
      }
      lut[i] = Math.round(out * 255);
    }

    const w = imgOrCanvas.width;
    const h = imgOrCanvas.height;
    const c = document.createElement('canvas');
    c.width = w;
    c.height = h;
    const ctx = c.getContext('2d', { willReadFrequently: true });
    ctx.drawImage(imgOrCanvas, 0, 0, w, h);

    const imgData = ctx.getImageData(0, 0, w, h);
    const d = imgData.data;
    const haloDim = 1 - (0.18 * s);

    for (let i = 0; i < d.length; i += 4) {
      const a = d[i + 3];
      if (a === 0 || a === 255) continue;

      const newA = lut[a];
      d[i + 3] = newA;

      // Gelapkan sangat tipis hanya pada piksel tepi yang masih semi-transparan agar halo latar tidak menyala
      // (Jangan gelapkan area bahu/hijab yang sudah dipulihkan jadi solid oleh Proteksi Badan!)
      if (newA > 0 && newA < 178) {
        d[i] = Math.round(d[i] * haloDim);
        d[i + 1] = Math.round(d[i + 1] * haloDim);
        d[i + 2] = Math.round(d[i + 2] * haloDim);
      }
    }

    ctx.putImageData(imgData, 0, 0);
    return c;
  }

  function saveBgRefine() {
    try { localStorage.setItem(BG_REFINE_KEY, JSON.stringify(bgRefine)); } catch (_) {}
  }

  function syncBgRefineUI() {
    if (bgStrengthSlider) bgStrengthSlider.value = String(bgRefine.strength);
    if (bgStrengthVal) bgStrengthVal.textContent = `${bgRefine.strength}%`;
    if (bgProtectSlider) bgProtectSlider.value = String(bgRefine.protect);
    if (bgProtectVal) bgProtectVal.textContent = `${bgRefine.protect}%`;
    if (bgSmoothSlider) bgSmoothSlider.value = String(bgRefine.smooth);
    if (bgSmoothVal) bgSmoothVal.textContent = `${bgRefine.smooth}%`;
    bgRefinePresets.forEach(btn => {
      const match =
        parseInt(btn.dataset.strength, 10) === bgRefine.strength &&
        parseInt(btn.dataset.protect, 10) === bgRefine.protect &&
        parseInt(btn.dataset.smooth, 10) === bgRefine.smooth;
      btn.classList.toggle('active', match);
    });
  }

  function applyCutoutRefinement(skipRender = false) {
    if (!rawCutoutCanvas) return;
    invalidateAdjustedCache();
    if (cutoutImg && cutoutImg !== rawCutoutCanvas) {
      cutoutImg.width = 0;
      cutoutImg.height = 0;
    }
    cutoutImg = refineCutoutEdges(rawCutoutCanvas, bgRefine);
    if (!skipRender) renderEditor();
  }

  function scheduleBgRefinement() {
    saveBgRefine();
    syncBgRefineUI();
    if (!rawCutoutCanvas) return;
    if (refineRafId) cancelAnimationFrame(refineRafId);
    refineRafId = requestAnimationFrame(() => {
      refineRafId = null;
      applyCutoutRefinement();
    });
  }

  if (bgStrengthSlider) {
    bgStrengthSlider.addEventListener('input', () => {
      bgRefine.strength = parseInt(bgStrengthSlider.value, 10);
      scheduleBgRefinement();
    });
  }
  if (bgProtectSlider) {
    bgProtectSlider.addEventListener('input', () => {
      bgRefine.protect = parseInt(bgProtectSlider.value, 10);
      scheduleBgRefinement();
    });
  }
  if (bgSmoothSlider) {
    bgSmoothSlider.addEventListener('input', () => {
      bgRefine.smooth = parseInt(bgSmoothSlider.value, 10);
      scheduleBgRefinement();
    });
  }
  bgRefinePresets.forEach(btn => {
    btn.addEventListener('click', () => {
      bgRefine = {
        strength: parseInt(btn.dataset.strength, 10),
        protect: parseInt(btn.dataset.protect, 10),
        smooth: parseInt(btn.dataset.smooth, 10)
      };
      scheduleBgRefinement();
      if (rawCutoutCanvas) {
        FT.toast(`Preset "${btn.textContent.trim()}" diterapkan!`);
      }
    });
  });
  if (bgRefineResetBtn) {
    bgRefineResetBtn.addEventListener('click', () => {
      bgRefine = { ...BG_REFINE_DEFAULT };
      scheduleBgRefinement();
      FT.toast('Kontrol tepi background direset ke Seimbang.');
    });
  }
  syncBgRefineUI();

  // Perkecil & konversi input ke raw RGBA8 agar melewati createImageBitmap(blob) yang rawan error di iOS 15 Safari
  async function downscaleForAI(file, maxSide = 1024) {
    return new Promise((resolve) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        const w = img.naturalWidth || img.width;
        const h = img.naturalHeight || img.height;
        const scale = Math.max(w, h) > maxSide ? maxSide / Math.max(w, h) : 1;
        const tw = Math.max(1, Math.round(w * scale));
        const th = Math.max(1, Math.round(h * scale));
        const c = document.createElement('canvas');
        c.width = tw;
        c.height = th;
        try {
          const ctx = c.getContext('2d', { willReadFrequently: true });
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, tw, th);
          ctx.drawImage(img, 0, 0, tw, th);
          const rgba = ctx.getImageData(0, 0, tw, th).data;
          const rawBlob = new Blob([rgba], { type: `image/x-rgba8;width=${tw};height=${th}` });
          c.width = 0;
          c.height = 0;
          URL.revokeObjectURL(url);
          resolve({ blob: rawBlob, width: tw, height: th });
        } catch (_) {
          c.toBlob((blob) => {
            c.width = 0;
            c.height = 0;
            URL.revokeObjectURL(url);
            resolve({ blob: blob || file, width: tw, height: th });
          }, 'image/jpeg', 0.9);
        }
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        resolve({ blob: file, width: 0, height: 0 });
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

      // Batasi resolusi agar RAM HP (terutama iOS 15/16) aman & inferensi PC jauh lebih cepat
      const maxSide = iosInfo.isIOS15 ? 512 : isLegacyIOS ? 640 : 768;
      const aiPrepared = await downscaleForAI(currentFile, maxSide);
      const aiInput = aiPrepared.blob;
      const useWorker = !iosInfo.isIOS;
      const aiModel = 'isnet_quint8';

      const progState = {
        files: {},
        maxDisplayPct: 10
      };
      let lastProgressAt = Date.now();

      aiProgText.textContent = iosInfo.isIOS15
        ? 'Menyiapkan mode kompatibel iOS 15 (hemat RAM)...'
        : isLegacyIOS
          ? 'Menyiapkan mode hemat RAM iOS...'
          : useWorker
            ? 'Menyiapkan pemrosesan AI di latar belakang...'
            : 'Menghubungkan ke model AI...';

      // Beri kesempatan browser menggambar UI progress sebelum memuat WASM/Worker
      await new Promise(r => setTimeout(r, 20));

      // Daftar sumber aset AI (prioritaskan staticimgly.com karena resources.json v1.5.5 aktif & 200 OK).
      // Di PC/Android jalankan di Web Worker (proxyToWorker: true) agar halaman tidak freeze/"This page isn't responding".
      // Jika Blob Worker diblokir browser/ekstensi, otomatis fallback ke mode non-worker.
      const primaryPath = 'https://staticimgly.com/@imgly/background-removal-data/1.5.5/dist/';
      const attempts = useWorker
        ? [
            { publicPath: primaryPath, model: aiModel, proxyToWorker: true },
            { publicPath: primaryPath, model: aiModel, proxyToWorker: false },
            { publicPath: undefined, model: 'isnet_quint8', proxyToWorker: false }
          ]
        : [
            { publicPath: primaryPath, model: aiModel, proxyToWorker: false },
            { publicPath: undefined, model: 'isnet_quint8', proxyToWorker: false }
          ];

      let blob = null;
      let lastErr = null;
      for (let idx = 0; idx < attempts.length; idx++) {
        const opt = attempts[idx];
        const cfg = {
          model: opt.model,
          device: 'cpu',
          proxyToWorker: opt.proxyToWorker,
          // PENTING: pakai image/x-rgba8 agar melewati bug P.convertToBlob() pada @imgly v1.5.5 di iOS 15 & 16.0–16.3
          output: { format: 'image/x-rgba8' },
          progress: (key, current, total) => {
            lastProgressAt = Date.now();
            updateAiProgressUI(key, current, total, progState);
          }
        };
        if (opt.publicPath) {
          cfg.publicPath = opt.publicPath;
        }

        try {
          if (idx > 0) {
            lastProgressAt = Date.now();
            const sameSource = attempts[idx - 1].publicPath === opt.publicPath;
            aiProgText.textContent = sameSource
              ? `Mencoba ulang mode kompatibel (${idx + 1}/${attempts.length})...`
              : `Mencoba ulang sumber AI (${idx + 1}/${attempts.length})...`;
            await new Promise(r => setTimeout(r, 20));
            // Hindari double-load RAM di iOS 15/16 atau saat mencoba ulang CDN yang sama (hanya ganti mode worker)
            if (!sameSource && !isLegacyIOS && typeof mod.preload === 'function') {
              try {
                await mod.preload(cfg);
              } catch (_) {}
            }
          }
          const bgTask = removeBackground(aiInput, cfg);
          blob = await runWithStallGuard(bgTask, () => lastProgressAt, {
            stallMs: iosInfo.isIOS15 ? 90000 : isLegacyIOS ? 60000 : 45000,
            totalMs: iosInfo.isIOS15 ? 240000 : isLegacyIOS ? 210000 : 150000
          });
          if (blob) break;
        } catch (err) {
          lastErr = err;
          const msg = String((err && err.message) || err || '');
          const retryable = /WebAssembly is not initialized|publicPath|create session|fetch|network|timeout|memory|wasm|convertToBlob|worker|security/i.test(msg);
          if (!retryable && idx === attempts.length - 1) {
            throw err;
          }
          console.warn(`[Pasfoto AI] Percobaan ${idx + 1} gagal:`, msg);
        }
      }

      if (!blob) {
        throw lastErr || new Error('Semua sumber model AI gagal diinisialisasi. Periksa koneksi internet.');
      }

      aiProgFill.style.width = '99%';
      aiProgText.textContent = 'Merapikan tepi rambut & hasil...';

      // Simpan cutout mentah AI sekali agar slider Kekuatan/Proteksi/Kehalusan bekerja real-time tanpa ulangi AI
      if (rawCutoutCanvas) {
        rawCutoutCanvas.width = 0;
        rawCutoutCanvas.height = 0;
      }

      const blobType = String(blob.type || '').toLowerCase();
      const isRgba8 = blobType.startsWith('image/x-rgba8');

      if (isRgba8) {
        const buf = await blob.arrayBuffer();
        const bytes = new Uint8ClampedArray(buf);
        const wm = blobType.match(/width\s*=\s*(\d+)/);
        const hm = blobType.match(/height\s*=\s*(\d+)/);
        let outW = wm ? parseInt(wm[1], 10) : 0;
        let outH = hm ? parseInt(hm[1], 10) : 0;
        if ((!outW || !outH) && aiPrepared.width && aiPrepared.height && bytes.length === aiPrepared.width * aiPrepared.height * 4) {
          outW = aiPrepared.width;
          outH = aiPrepared.height;
        }
        if (!outW || !outH || bytes.length !== outW * outH * 4) {
          throw new Error('Format output AI tidak sesuai (dimensi RGBA tidak valid).');
        }
        rawCutoutCanvas = document.createElement('canvas');
        rawCutoutCanvas.width = outW;
        rawCutoutCanvas.height = outH;
        const rCtx = rawCutoutCanvas.getContext('2d', { willReadFrequently: true });
        rCtx.putImageData(new ImageData(bytes, outW, outH), 0, 0);
      } else {
        if (cutoutUrl) URL.revokeObjectURL(cutoutUrl);
        cutoutUrl = URL.createObjectURL(blob);
        const rawCutout = await new Promise((resolve, reject) => {
          const img = new Image();
          img.onload = () => resolve(img);
          img.onerror = reject;
          img.src = cutoutUrl;
        });
        rawCutoutCanvas = document.createElement('canvas');
        rawCutoutCanvas.width = rawCutout.naturalWidth || rawCutout.width;
        rawCutoutCanvas.height = rawCutout.naturalHeight || rawCutout.height;
        rawCutoutCanvas.getContext('2d').drawImage(rawCutout, 0, 0);
        URL.revokeObjectURL(cutoutUrl);
        cutoutUrl = null;
      }

      // Terapkan pengaturan Kekuatan Hapus, Proteksi Badan, dan Kehalusan Tepi saat ini (tanpa render ganda)
      applyCutoutRefinement(true);

      // Jika warna masih 'original', otomatis pilih Merah agar perubahan langsung terlihat
      if (bgColor === 'original') {
        const redPill = document.querySelector('#pf-bg-pills [data-bg="#db1514"]');
        bgPills.forEach(x => x.classList.remove('active'));
        if (redPill) redPill.classList.add('active');
        bgColor = '#db1514';
      }

      statusBadge.innerHTML = '&#10004; Background AI dihapus';
      removeBgLabel.textContent = 'Background Dihapus (Ulangi AI)';
      aiHint.textContent = 'Background berhasil dihapus! Geser Kontrol Kekuatan & Tepi di bawah jika bahu/hijab terlihat tembus atau ada sisa halo.';
      renderEditor();
      FT.toast('Background berhasil dihapus!');
    } catch (err) {
      console.error('AI BG Removal Error:', err);
      const rawMsg = (err && err.message) ? String(err.message) : '';
      let msg = rawMsg || 'Coba ulangi atau cek koneksi internet.';
      if (/memory|out of bounds|aborted|allocation/i.test(rawMsg)) {
        msg = isLegacyIOS
          ? 'Memori Safari iOS penuh saat menjalankan AI. Tutup tab lain, muat ulang halaman, lalu coba lagi.'
          : 'Memori browser penuh saat menjalankan AI. Tutup tab lain atau gunakan foto lebih kecil.';
      } else if (/hasOwn/i.test(rawMsg)) {
        msg = 'Browser iOS terlalu lawas untuk modul AI ini. Coba muat ulang halaman atau perbarui iOS.';
      } else if (/convertToBlob/i.test(rawMsg)) {
        msg = 'Browser tidak mendukung ekspor canvas AI. Coba muat ulang halaman agar versi terbaru aktif.';
      }
      if (!cutoutImg && bgColor !== 'original') {
        bgColor = 'original';
        bgPills.forEach(x => x.classList.remove('active'));
        const origPill = document.querySelector('#pf-bg-pills [data-bg="original"]');
        if (origPill) origPill.classList.add('active');
        renderEditor();
      }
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
      if (FT.revealResult) FT.revealResult(resBody, true);
    }, outputFmt, quality);
  });

  // Init default badge
  updateDimBadge();
})();

/* === TAB KONTROL KOMPAK PASFOTO (POSISI & WARNA | BACKGROUND AI | UKURAN & CETAK) === */
(() => {
  const tabBtns = document.querySelectorAll('#pf-ctrl-tabs .pf-ctrl-tab');
  const panes = document.querySelectorAll('#img-sub-pasfoto .pf-ctrl-pane');
  if (!tabBtns.length || !panes.length) return;

  function activatePfTab(name) {
    tabBtns.forEach(btn => {
      const active = btn.dataset.pftab === name;
      btn.classList.toggle('active', active);
      btn.setAttribute('aria-selected', active ? 'true' : 'false');
    });
    panes.forEach(pane => {
      pane.classList.toggle('active', pane.dataset.pfpane === name);
    });
  }

  tabBtns.forEach(btn => {
    btn.addEventListener('click', () => activatePfTab(btn.dataset.pftab));
  });

  // Aktifkan tab default
  const initActive = document.querySelector('#pf-ctrl-tabs .pf-ctrl-tab.active');
  activatePfTab(initActive ? initActive.dataset.pftab : tabBtns[0].dataset.pftab);
})();

/* === AKORDION PASFOTO (jika masih ada details) === */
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

  syncPasfotoAccordions(desktopMQ.matches);

  if (typeof desktopMQ.addEventListener === 'function') {
    desktopMQ.addEventListener('change', (e) => syncPasfotoAccordions(e.matches));
  } else if (typeof desktopMQ.addListener === 'function') {
    desktopMQ.addListener((e) => syncPasfotoAccordions(e.matches));
  }

  const submodePills = document.getElementById('img-submode-pills');
  if (submodePills) {
    submodePills.addEventListener('click', () => {
      setTimeout(() => syncPasfotoAccordions(desktopMQ.matches), 0);
    });
  }
})();
