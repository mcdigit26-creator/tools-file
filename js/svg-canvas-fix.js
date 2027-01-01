// Pelindung kompatibilitas SVG & gambar rusak (EMF/WMF) sebelum html2canvas berjalan
(function () {
  if (window.__ctSvgCanvasFix) return;
  window.__ctSvgCanvasFix = true;

  async function rasterizeSvgImg(img) {
    const src = img.getAttribute('src') || '';
    if (!src) return;
    const isSvg = src.startsWith('data:image/svg+xml') || /\.svg(\?|$)/i.test(src);

    // Jika gambar SVG di dalam blob/data URL, ubah ke PNG agar html2canvas aman
    if (!isSvg && !src.startsWith('blob:')) return;

    try {
      const res = await fetch(src);
      const contentType = (res.headers.get('content-type') || '').toLowerCase();
      if (!isSvg && !contentType.includes('svg')) return;

      let svgText = await res.text();
      // Pastikan SVG memiliki xmlns agar dapat digambar ke canvas
      if (!/xmlns=/.test(svgText)) {
        svgText = svgText.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
      }

      const rect = img.getBoundingClientRect();
      const targetW = Math.max(64, Math.round((rect.width || img.naturalWidth || 128) * 2));
      const targetH = Math.max(64, Math.round((rect.height || img.naturalHeight || 128) * 2));

      const svgBlob = new Blob([svgText], { type: 'image/svg+xml;charset=utf-8' });
      const tmpUrl = URL.createObjectURL(svgBlob);

      await new Promise((resolve) => {
        const tmpImg = new Image();
        tmpImg.crossOrigin = 'anonymous';
        tmpImg.onload = () => {
          try {
            const c = document.createElement('canvas');
            c.width = targetW;
            c.height = targetH;
            const ctx = c.getContext('2d');
            ctx.clearRect(0, 0, targetW, targetH);
            ctx.drawImage(tmpImg, 0, 0, targetW, targetH);
            img.src = c.toDataURL('image/png');
            img.setAttribute('data-ct-svg-fixed', '1');
          } catch (_) {}
          URL.revokeObjectURL(tmpUrl);
          resolve();
        };
        tmpImg.onerror = () => {
          URL.revokeObjectURL(tmpUrl);
          resolve();
        };
        tmpImg.src = tmpUrl;
      });
    } catch (_) {}
  }

  async function sanitizeImagesInRoot(root) {
    if (!root || !root.querySelectorAll) return;
    const imgs = Array.from(root.querySelectorAll('img'));
    for (const img of imgs) {
      if (img.getAttribute('data-ct-svg-fixed') === '1') continue;
      // Rasterisasi SVG agar tidak jadi kotak putih/biru di html2canvas
      await rasterizeSvgImg(img);
      // Jika gambar benar-benar gagal dimuat (mis. EMF/WMF tanpa fallback), sembunyikan kotak patah
      if (img.complete && img.naturalWidth === 0) {
        img.style.visibility = 'hidden';
        img.style.background = 'transparent';
        img.style.border = 'none';
      }
    }
  }

  // Bungkus html2canvas secara transparan agar otomatis membersihkan SVG/EMF sebelum render
  const origCheck = setInterval(() => {
    if (typeof window.html2canvas === 'function' && !window.html2canvas.__ctWrapped) {
      const origFn = window.html2canvas;
      const wrapped = async function (el, opts) {
        try {
          await sanitizeImagesInRoot(el);
        } catch (_) {}
        return origFn.call(this, el, opts);
      };
      wrapped.__ctWrapped = true;
      window.html2canvas = wrapped;
      clearInterval(origCheck);
    }
  }, 200);
})();
