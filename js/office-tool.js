// Modul 3 & 4: Word (.docx) & PowerPoint (.pptx) Tools
(function () {
  const FT = window.FileTools;

  // Helper keamanan: Muat arsip ZIP (.docx/.pptx) dengan batas ukuran & jumlah entri (anti zip-bomb)
  const MAX_OFFICE_FILE_BYTES = 50 * 1024 * 1024;          // 50 MB
  const MAX_OFFICE_ENTRIES = 2000;                          // maks. 2.000 entri
  const MAX_OFFICE_UNCOMPRESSED_BYTES = 200 * 1024 * 1024;  // 200 MB

  async function safeLoadZip(fileOrBuffer, opts = {}) {
    if (!window.JSZip) throw new Error('JSZip belum termuat.');
    const maxFileBytes = opts.maxFileBytes || MAX_OFFICE_FILE_BYTES;
    const maxEntries = opts.maxEntries || MAX_OFFICE_ENTRIES;
    const maxUncompressedBytes = opts.maxUncompressedBytes || MAX_OFFICE_UNCOMPRESSED_BYTES;

    let buf;
    if (fileOrBuffer instanceof ArrayBuffer) {
      buf = fileOrBuffer;
    } else if (ArrayBuffer.isView(fileOrBuffer)) {
      buf = fileOrBuffer;
    } else {
      if (fileOrBuffer.size > maxFileBytes) {
        throw new Error(`Ukuran file melebihi batas aman (${FT.formatBytes(maxFileBytes)}).`);
      }
      buf = await fileOrBuffer.arrayBuffer();
    }

    if (buf.byteLength > maxFileBytes) {
      throw new Error(`Ukuran data melebihi batas aman (${FT.formatBytes(maxFileBytes)}).`);
    }

    let zip;
    try {
      zip = await window.JSZip.loadAsync(buf);
    } catch (_) {
      throw new Error('File bukan dokumen Office (.docx/.pptx) yang valid atau arsipnya rusak.');
    }
    const names = Object.keys(zip.files);
    if (names.length > maxEntries) {
      throw new Error('Isi arsip terlalu banyak dan berisiko membebani memori browser.');
    }

    let declaredTotal = 0;
    for (const name of names) {
      const entry = zip.files[name];
      if (!entry.dir && entry._data && typeof entry._data.uncompressedSize === 'number') {
        declaredTotal += Math.max(0, entry._data.uncompressedSize);
        if (declaredTotal > maxUncompressedBytes) {
          throw new Error('Total isi arsip terlalu besar (berisiko kehabisan memori).');
        }
      }
    }
    return zip;
  }

  // Helper kompatibilitas ikon PPTX/DOCX: pilih rId gambar yang didukung browser
  // Prioritas: PNG/JPG/WebP/GIF/BMP > SVG (termasuk asvg:svgBlip) > lewati EMF/WMF jika ada alternatif
  function pickBestBlipRid(blipNode, relsMap) {
    if (!blipNode) return null;
    const candidates = [];

    // 1. Cek SVG modern Office (a:extLst -> asvg:svgBlip)
    const allNodes = blipNode.getElementsByTagName('*');
    for (let i = 0; i < allNodes.length; i++) {
      const el = allNodes[i];
      if (el.localName === 'svgBlip') {
        const rid = el.getAttribute('r:embed')
          || el.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed')
          || el.getAttribute('embed');
        if (rid) candidates.push(rid);
      }
    }

    // 2. Cek r:embed standar pada a:blip
    const mainRid = blipNode.getAttribute('r:embed')
      || blipNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'embed')
      || blipNode.getAttribute('embed');
    if (mainRid) candidates.push(mainRid);

    const getTarget = (rid) => {
      const rel = relsMap && relsMap[rid];
      if (!rel) return '';
      return String(typeof rel === 'string' ? rel : (rel.fullPath || rel.target || '')).toLowerCase();
    };

    // Prioritas 1: raster yang pasti didukung browser & html2canvas
    for (const rid of candidates) {
      if (/\.(png|jpe?g|webp|gif|bmp)$/.test(getTarget(rid))) return rid;
    }
    // Prioritas 2: SVG
    for (const rid of candidates) {
      if (/\.svg$/.test(getTarget(rid))) return rid;
    }
    return mainRid || null;
  }

  // Helper kompatibilitas: ubah SVG di ppt/media/ menjadi PNG Blob agar tidak jadi kotak putih/biru di html2canvas
  async function rasterizeSvgBlob(svgBlob) {
    try {
      let svgText = await svgBlob.text();
      if (!/xmlns=/.test(svgText)) {
        svgText = svgText.replace('<svg', '<svg xmlns="http://www.w3.org/2000/svg"');
      }
      const cleanBlob = new Blob([svgText], { type: 'image/svg+xml;charset=utf-8' });
      const tmpUrl = URL.createObjectURL(cleanBlob);
      const pngBlob = await new Promise((resolve) => {
        const img = new Image();
        img.crossOrigin = 'anonymous';
        img.onload = () => {
          try {
            const w = Math.max(128, img.naturalWidth || 256);
            const h = Math.max(128, img.naturalHeight || 256);
            const c = document.createElement('canvas');
            c.width = w;
            c.height = h;
            const ctx = c.getContext('2d');
            ctx.clearRect(0, 0, w, h);
            ctx.drawImage(img, 0, 0, w, h);
            c.toBlob((res) => {
              c.width = 0;
              c.height = 0;
              URL.revokeObjectURL(tmpUrl);
              resolve(res || null);
            }, 'image/png');
          } catch (_) {
            URL.revokeObjectURL(tmpUrl);
            resolve(null);
          }
        };
        img.onerror = () => {
          URL.revokeObjectURL(tmpUrl);
          resolve(null);
        };
        img.src = tmpUrl;
      });
      return pngBlob || svgBlob;
    } catch (_) {
      return svgBlob;
    }
  }

  // Helper stabilitas UI: cegah proses stuck di HP/mode offline/iframe sandbox
  function yieldUI(ms = 0) {
    return new Promise(resolve => setTimeout(resolve, ms));
  }

  function withTimeout(promise, ms, errCode = 'TIMEOUT') {
    let timer = null;
    const timeoutPromise = new Promise((_, reject) => {
      timer = setTimeout(() => reject(new Error(errCode)), ms);
    });
    return Promise.race([
      Promise.resolve(promise).finally(() => { if (timer) clearTimeout(timer); }),
      timeoutPromise
    ]);
  }

  function waitNextPaint(maxWaitMs = 120) {
    return new Promise(resolve => {
      let done = false;
      const finish = () => { if (!done) { done = true; resolve(); } };
      const timer = setTimeout(finish, maxWaitMs);
      if (typeof window.requestAnimationFrame === 'function') {
        window.requestAnimationFrame(() => {
          clearTimeout(timer);
          finish();
        });
      }
    });
  }

  function revokeTrackedPreviewUrls(prefixUrls) {
    while (prefixUrls.length) {
      try { URL.revokeObjectURL(prefixUrls.pop()); } catch (_) {}
    }
  }
  const docxPreviewUrls = [];
  const pptxPreviewUrls = [];

  // Helper ringkasan teks cepat dari XML dokumen Word (tanpa menunggu mammoth)
  async function extractDocxQuickSummary(fileOrBlob, maxChars = 420) {
    const out = { text: '', wordCount: 0, imageCount: 0, mediaThumbs: [] };
    if (!window.JSZip) return out;
    try {
      const zip = await safeLoadZip(fileOrBlob);
      const mediaNames = Object.keys(zip.files).filter(n =>
        n.startsWith('word/media/') && !zip.files[n].dir && !n.includes('..') && /\.(jpe?g|png|webp|gif)$/i.test(n)
      );
      out.imageCount = mediaNames.length;
      const docEntry = zip.file('word/document.xml');
      if (docEntry) {
        const xmlText = await docEntry.async('text');
        const doc = new DOMParser().parseFromString(xmlText, 'application/xml');
        const tNodes = doc.getElementsByTagName('*');
        const parts = [];
        for (let i = 0; i < tNodes.length; i++) {
          const ln = tNodes[i].localName;
          if (ln === 't' && tNodes[i].textContent) parts.push(tNodes[i].textContent);
          else if (ln === 'p' && parts.length && parts[parts.length - 1] !== '\n') parts.push('\n');
        }
        const joined = parts.join(' ').replace(/ \n /g, '\n').replace(/[ \t]{2,}/g, ' ').replace(/\n{3,}/g, '\n\n').trim();
        out.wordCount = joined ? joined.split(/\s+/).filter(Boolean).length : 0;
        out.text = joined.length > maxChars ? joined.slice(0, maxChars).trimEnd() + '…' : joined;
      }
      if (mediaNames.length) {
        try {
          const firstBlob = await zip.files[mediaNames[0]].async('blob');
          out.mediaThumbs.push({
            name: mediaNames[0].split('/').pop() || 'gambar',
            blob: firstBlob
          });
        } catch (_) {}
      }
    } catch (_) {}
    return out;
  }

  // Helper ringkasan teks slide cepat dari XML PowerPoint
  async function extractPptxSlideTexts(zip, maxSlides = 15) {
    const slidePaths = Object.keys(zip.files)
      .filter(n => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => {
        const na = parseInt(a.match(/slide(\d+)/i)[1], 10);
        const nb = parseInt(b.match(/slide(\d+)/i)[1], 10);
        return na - nb;
      });
    const parser = new DOMParser();
    const lines = [];
    const limit = Math.min(slidePaths.length, maxSlides);
    for (let i = 0; i < limit; i++) {
      const xmlText = await zip.files[slidePaths[i]].async('text');
      const doc = parser.parseFromString(xmlText, 'application/xml');
      const textNodes = Array.from(doc.getElementsByTagName('a:t')).map(el => el.textContent).filter(Boolean);
      const slideText = textNodes.join(' ').replace(/\s+/g, ' ').trim();
      lines.push(`=== SLIDE ${i + 1} ===\n${slideText || '(Slide tanpa teks / berisi gambar)'}`);
    }
    if (slidePaths.length > limit) {
      lines.push(`… + ${slidePaths.length - limit} slide lainnya`);
    }
    return { totalSlides: slidePaths.length, text: lines.join('\n\n') };
  }

  // Helper: Kompres semua gambar di dalam arsip Office (word/media/ atau ppt/media/)
  async function compressOfficeMedia(file, mediaPrefix, quality, maxWidth, onProgress) {
    if (!window.JSZip) throw new Error('JSZip belum termuat.');
    onProgress(10, 'Membuka struktur dokumen...');
    const zip = await safeLoadZip(file);
    const mediaFiles = Object.keys(zip.files).filter(name =>
      name.startsWith(mediaPrefix) &&
      !name.includes('..') &&
      !name.includes('\\') &&
      /\.(jpe?g|png|webp)$/i.test(name) &&
      !zip.files[name].dir
    );

    let compressedCount = 0;
    const mediaSamples = [];
    const MAX_MEDIA_SAMPLES = 8;
    for (let i = 0; i < mediaFiles.length; i++) {
      const path = mediaFiles[i];
      onProgress(15 + (i / Math.max(1, mediaFiles.length)) * 70, `Mengompres media ${i + 1} dari ${mediaFiles.length}...`);

      const origData = await zip.files[path].async('blob');
      const isPng = /\.png$/i.test(path);
      const mime = isPng ? 'image/png' : 'image/jpeg';

      try {
        const decoded = await FT.decodeImage(origData);
        let w = decoded.width;
        let h = decoded.height;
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
        ctx.drawImage(decoded.source, 0, 0, w, h);

        // Untuk PNG besar tanpa resize, jika tetap lebih besar kita pakai JPEG hanya jika bukan PNG (jaga ekstensi agar relasi XML Office 100% aman)
        const newBlob = await new Promise(res => c.toBlob(res, mime, quality));
        c.width = 0;
        c.height = 0;
        if (typeof decoded.close === 'function') decoded.close();
        if (newBlob && newBlob.size < origData.size) {
          zip.file(path, newBlob);
          compressedCount++;
          if (mediaSamples.length < MAX_MEDIA_SAMPLES) {
            mediaSamples.push({
              name: path.split('/').pop() || `media_${i + 1}`,
              origSize: origData.size,
              newSize: newBlob.size,
              blob: newBlob,
              compressed: true
            });
          }
        } else if (mediaSamples.length < MAX_MEDIA_SAMPLES) {
          mediaSamples.push({
            name: path.split('/').pop() || `media_${i + 1}`,
            origSize: origData.size,
            newSize: origData.size,
            blob: origData,
            compressed: false
          });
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
    return { blob: outBlob, totalMedia: mediaFiles.length, compressedCount, mediaSamples };
  }

  // Helper: Gabungkan beberapa file .docx secara lokal (mempertahankan teks, tabel, gambar, & hyperlink)
  async function mergeDocxFiles(fileList, insertPageBreak, onProgress) {
    if (!window.JSZip) throw new Error('JSZip belum termuat.');
    if (fileList.length < 2) throw new Error('Pilih minimal 2 file .docx untuk digabungkan.');

    const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
    const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
    const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';

    const MIME_BY_EXT = {
      png: 'image/png',
      jpg: 'image/jpeg',
      jpeg: 'image/jpeg',
      gif: 'image/gif',
      webp: 'image/webp',
      bmp: 'image/bmp',
      svg: 'image/svg+xml',
      emf: 'image/x-emf',
      wmf: 'image/x-wmf'
    };

    const parser = new DOMParser();
    const serializer = new XMLSerializer();

    onProgress(10, `Membaca dokumen dasar (1/${fileList.length})...`);
    const baseZip = await safeLoadZip(fileList[0]);
    const baseDocEntry = baseZip.file('word/document.xml');
    if (!baseDocEntry) throw new Error(`File "${fileList[0].name}" bukan file .docx yang valid.`);

    const baseDoc = parser.parseFromString(await baseDocEntry.async('text'), 'application/xml');
    const baseBody = baseDoc.getElementsByTagNameNS(W_NS, 'body')[0] || baseDoc.getElementsByTagName('w:body')[0];
    if (!baseBody) throw new Error('Struktur body dokumen pertama tidak ditemukan.');

    // Ambil sectPr paling akhir di baseBody (jika ada) agar konten baru disisipkan sebelumnya
    let baseSectPr = null;
    for (let i = baseBody.childNodes.length - 1; i >= 0; i--) {
      const n = baseBody.childNodes[i];
      if (n.nodeType === 1 && n.localName === 'sectPr') {
        baseSectPr = n;
        break;
      }
    }

    // Parse rels & content types dokumen dasar
    const baseRelsEntry = baseZip.file('word/_rels/document.xml.rels');
    const baseRelsXml = baseRelsEntry
      ? await baseRelsEntry.async('text')
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${RELS_NS}"></Relationships>`;
    const baseRelsDoc = parser.parseFromString(baseRelsXml, 'application/xml');
    const baseRelsRoot = baseRelsDoc.documentElement;

    const ctEntry = baseZip.file('[Content_Types].xml');
    const ctDoc = ctEntry ? parser.parseFromString(await ctEntry.async('text'), 'application/xml') : null;
    const existingExts = new Set();
    if (ctDoc) {
      Array.from(ctDoc.getElementsByTagName('Default')).forEach(el => {
        const ext = (el.getAttribute('Extension') || '').toLowerCase();
        if (ext) existingExts.add(ext);
      });
    }

    function ensureContentType(ext) {
      const lower = (ext || '').toLowerCase();
      if (!ctDoc || !lower || existingExts.has(lower) || !MIME_BY_EXT[lower]) return;
      const def = ctDoc.createElementNS(CT_NS, 'Default');
      def.setAttribute('Extension', lower);
      def.setAttribute('ContentType', MIME_BY_EXT[lower]);
      ctDoc.documentElement.appendChild(def);
      existingExts.add(lower);
    }

    let nextDocPrId = 10000;
    let nextRelCounter = 1;

    for (let k = 1; k < fileList.length; k++) {
      onProgress(
        15 + (k / fileList.length) * 70,
        `Menggabungkan dokumen ${k + 1} dari ${fileList.length}...`
      );

      const srcZip = await safeLoadZip(fileList[k]);
      const srcDocEntry = srcZip.file('word/document.xml');
      if (!srcDocEntry) throw new Error(`File "${fileList[k].name}" bukan file .docx yang valid.`);

      const srcDoc = parser.parseFromString(await srcDocEntry.async('text'), 'application/xml');
      const srcBody = srcDoc.getElementsByTagNameNS(W_NS, 'body')[0] || srcDoc.getElementsByTagName('w:body')[0];
      if (!srcBody) continue;

      // Salin relasi gambar & hyperlink eksternal dari dokumen sumber
      const rIdMap = {};
      const srcRelsEntry = srcZip.file('word/_rels/document.xml.rels');
      if (srcRelsEntry) {
        const srcRelsDoc = parser.parseFromString(await srcRelsEntry.async('text'), 'application/xml');
        const relNodes = Array.from(srcRelsDoc.getElementsByTagName('Relationship'));

        for (const rel of relNodes) {
          const oldId = rel.getAttribute('Id');
          const type = rel.getAttribute('Type') || '';
          const target = rel.getAttribute('Target') || '';
          const targetMode = rel.getAttribute('TargetMode') || '';

          if (targetMode === 'External') {
            if (!/^(https?:|mailto:|#)/i.test(target.trim())) continue;
            const newId = `rIdMrg${k}_${nextRelCounter++}`;
            const newRel = baseRelsDoc.createElementNS(RELS_NS, 'Relationship');
            newRel.setAttribute('Id', newId);
            newRel.setAttribute('Type', type);
            newRel.setAttribute('Target', target);
            newRel.setAttribute('TargetMode', 'External');
            baseRelsRoot.appendChild(newRel);
            rIdMap[oldId] = newId;
          } else if (/\/image$/i.test(type)) {
            const cleanTarget = target.replace(/^\/?word\//i, '').replace(/^\//, '');
            if (!cleanTarget || cleanTarget.includes('..') || cleanTarget.includes('\\')) continue;
            const mediaEntry = srcZip.file(`word/${cleanTarget}`);
            if (mediaEntry) {
              const rawName = cleanTarget.split('/').pop() || 'image';
              const origName = rawName.replace(/[^a-zA-Z0-9._-]/g, '_');
              const ext = (origName.split('.').pop() || '').toLowerCase();
              const newMediaName = `merge_${k}_${nextRelCounter}_${origName}`;
              const mediaBytes = await mediaEntry.async('uint8array');
              baseZip.file(`word/media/${newMediaName}`, mediaBytes);
              ensureContentType(ext);

              const newId = `rIdMrg${k}_${nextRelCounter++}`;
              const newRel = baseRelsDoc.createElementNS(RELS_NS, 'Relationship');
              newRel.setAttribute('Id', newId);
              newRel.setAttribute('Type', type);
              newRel.setAttribute('Target', `media/${newMediaName}`);
              baseRelsRoot.appendChild(newRel);
              rIdMap[oldId] = newId;
            }
          }
        }
      }

      // Sisipkan Page Break antar dokumen jika diaktifkan
      if (insertPageBreak) {
        const pbP = baseDoc.createElementNS(W_NS, 'w:p');
        const pbR = baseDoc.createElementNS(W_NS, 'w:r');
        const pbBr = baseDoc.createElementNS(W_NS, 'w:br');
        pbBr.setAttributeNS(W_NS, 'w:type', 'page');
        pbR.appendChild(pbBr);
        pbP.appendChild(pbR);
        if (baseSectPr) baseBody.insertBefore(pbP, baseSectPr);
        else baseBody.appendChild(pbP);
      }

      // Salin semua elemen anak body (kecuali sectPr)
      const children = Array.from(srcBody.childNodes);
      for (const child of children) {
        if (child.nodeType !== 1 || child.localName === 'sectPr') continue;
        const imported = baseDoc.importNode(child, true);

        // Perbarui rId, docPr id, & bookmark id di seluruh elemen turunan
        const walk = (node) => {
          if (node.nodeType !== 1) return;
          if (node.attributes) {
            for (let a = 0; a < node.attributes.length; a++) {
              const attr = node.attributes[a];
              if ((attr.localName === 'embed' || attr.localName === 'id' || attr.localName === 'link') && rIdMap[attr.value]) {
                attr.value = rIdMap[attr.value];
              }
            }
          }
          if (node.localName === 'docPr' && node.hasAttribute('id')) {
            node.setAttribute('id', String(nextDocPrId++));
          }
          if (node.localName === 'bookmarkStart' || node.localName === 'bookmarkEnd') {
            const bmAttr = node.getAttributeNS(W_NS, 'id') || node.getAttribute('w:id');
            if (bmAttr !== null && /^\d+$/.test(bmAttr)) {
              const newBmId = String(parseInt(bmAttr, 10) + k * 10000);
              node.setAttributeNS(W_NS, 'w:id', newBmId);
            }
          }
          for (let c = 0; c < node.childNodes.length; c++) {
            walk(node.childNodes[c]);
          }
        };
        walk(imported);

        if (baseSectPr) baseBody.insertBefore(imported, baseSectPr);
        else baseBody.appendChild(imported);
      }
    }

    onProgress(90, 'Menyusun file .docx gabungan...');
    baseZip.file('word/document.xml', serializer.serializeToString(baseDoc));
    baseZip.file('word/_rels/document.xml.rels', serializer.serializeToString(baseRelsDoc));
    if (ctDoc) {
      baseZip.file('[Content_Types].xml', serializer.serializeToString(ctDoc));
    }

    const blob = await baseZip.generateAsync({
      type: 'blob',
      mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      compression: 'DEFLATE',
      compressionOptions: { level: 6 }
    });
    return blob;
  }

  // ===================== WORD (DOCX) =====================
  const docxModePills = document.querySelectorAll('#docx-mode-pills .pill');
  const docxDrop = document.getElementById('docx-dropzone');
  const docxInput = document.getElementById('docx-input');
  const docxDropEmpty = document.getElementById('docx-drop-empty');
  const docxDropHint = document.getElementById('docx-drop-hint');
  const docxDropSub = document.getElementById('docx-drop-sub');
  const docxFileListEl = document.getElementById('docx-file-list');

  const docxOptComp = document.getElementById('docx-opt-compress');
  const docxOptPdf = document.getElementById('docx-opt-topdf');
  const docxOptTxt = document.getElementById('docx-opt-totxt');
  const docxOptMerge = document.getElementById('docx-opt-merge');
  const docxPageBreakCheck = document.getElementById('docx-page-break');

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
  let docxFiles = [];
  let docxMaxW = 1600;
  let docxOutUrl = null;

  const docxDirectPrintBtn = document.getElementById('docx-direct-print-btn');
  const docxPrintPdfBtn = document.getElementById('docx-print-pdf-btn');

  let activePrintIframe = null;
  let activePrintBaseName = 'dokumen';
  let activePrintFileRef = null;
  let activePrintKopStats = null;
  let activePrintFmtStats = null;
  let activePrintSectionSizes = null;

  function escapeHtmlTitle(str) {
    return String(str || 'dokumen')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function clearPrintIframe() {
    if (activePrintIframe) {
      activePrintIframe.remove();
      activePrintIframe = null;
    }
    activePrintFileRef = null;
    activePrintBaseName = 'dokumen';
    activePrintKopStats = null;
    activePrintFmtStats = null;
    activePrintSectionSizes = null;
    if (docxPrintPdfBtn) docxPrintPdfBtn.classList.add('hidden');
  }

  const isMobileDevice = () =>
    /Android|iPhone|iPad|iPod|Mobile/i.test(navigator.userAgent || '') ||
    (window.matchMedia && window.matchMedia('(max-width: 768px)').matches) ||
    ((navigator.maxTouchPoints || 0) > 0 && window.matchMedia && window.matchMedia('(pointer: coarse)').matches);

  function getMedian(values) {
    const valid = values.filter(v => Number.isFinite(v) && v > 0).sort((a, b) => a - b);
    if (!valid.length) return 0;
    const mid = Math.floor(valid.length / 2);
    return valid.length % 2 ? valid[mid] : (valid[mid - 1] + valid[mid]) / 2;
  }

  function classifyPaperSize(wPxRaw, hPxRaw) {
    const wPx = Math.max(wPxRaw || 793.7, 200);
    const hPx = Math.max(hPxRaw || 1122.5, 200);
    const wPt = +(wPx * 0.75).toFixed(1);
    const hPt = +(hPx * 0.75).toFixed(1);
    const near = (a, b) => Math.abs(a - b) <= 12;

    if (near(wPt, 595.3) && near(hPt, 841.9)) return { sizeCss: 'A4 portrait', wPt: 595.3, hPt: 841.9, wPx: 793.7, hPx: 1122.5 };
    if (near(wPt, 841.9) && near(hPt, 595.3)) return { sizeCss: 'A4 landscape', wPt: 841.9, hPt: 595.3, wPx: 1122.5, hPx: 793.7 };
    if (near(wPt, 612) && near(hPt, 792)) return { sizeCss: 'letter portrait', wPt: 612, hPt: 792, wPx: 816, hPx: 1056 };
    if (near(wPt, 792) && near(hPt, 612)) return { sizeCss: 'letter landscape', wPt: 792, hPt: 612, wPx: 1056, hPx: 816 };
    return { sizeCss: `${wPt}pt ${hPt}pt`, wPt, hPt, wPx, hPx };
  }

  // Tentukan ukuran kertas PDF dari w:pgSz atau MEDIAN halaman (tidak lagi tertipu pageEls[0] yang melar)
  function pickDominantSizePair(pairs) {
    const valid = pairs.filter(p => p && Number.isFinite(p.w) && Number.isFinite(p.h) && p.w >= 200 && p.h >= 200);
    if (!valid.length) return null;
    // Kelompokkan pasangan (w, h) yang mirip agar campuran portrait + landscape tidak tercampur jadi kotak
    const buckets = new Map();
    valid.forEach(p => {
      const key = `${Math.round(p.w / 10) * 10}x${Math.round(p.h / 10) * 10}`;
      const b = buckets.get(key) || { count: 0, ws: [], hs: [] };
      b.count++;
      b.ws.push(p.w);
      b.hs.push(p.h);
      buckets.set(key, b);
    });
    let best = null;
    buckets.forEach(b => {
      if (!best || b.count > best.count) best = b;
    });
    return { w: getMedian(best.ws), h: getMedian(best.hs) };
  }

  function getPageSizeCss(pageEls, sectionSizes) {
    const list = Array.isArray(pageEls) ? pageEls : (pageEls ? [pageEls] : []);
    const xmlPairs = (sectionSizes || [])
      .filter(s => s && s.width >= 200 && s.height >= 200)
      .map(s => ({ w: s.width, h: s.height }));
    const domPairs = list.map(el => ({ w: el.offsetWidth || 0, h: el.offsetHeight || 0 }));

    const picked = pickDominantSizePair(xmlPairs) || pickDominantSizePair(domPairs);
    const wPx = picked ? picked.w : 793.7;   // default A4 96 DPI
    const hPx = picked ? picked.h : 1122.5;
    return classifyPaperSize(wPx, hPx);
  }

  // Jaga tabel body agar tidak melebar melewati batas margin kanan kertas
  function constrainOverflowingTables(iframeDoc, iframeWin, pageEls) {
    let adjusted = 0;
    pageEls.forEach(sec => {
      const secRect = sec.getBoundingClientRect();
      if (secRect.width < 200) return;
      const cs = iframeWin.getComputedStyle(sec);
      const padL = parseFloat(cs.paddingLeft) || 0;
      const padR = parseFloat(cs.paddingRight) || 0;
      const contentW = Math.max(100, secRect.width - padL - padR);
      const contentRight = secRect.right - padR;

      sec.querySelectorAll('table').forEach(tbl => {
        if (tbl.closest('header') || tbl.closest('footer')) return;
        if (tbl.parentElement && tbl.parentElement.closest('table')) return;
        const rect = tbl.getBoundingClientRect();
        if (rect.width <= contentW + 2 && rect.right <= contentRight + 2) return;

        // Jika tabel keluar karena lebarnya > contentW atau menjorok ke kanan, paksa muat ke area konten
        const startLeft = Math.max(rect.left, secRect.left + padL);
        const targetW = Math.max(100, Math.min(contentW, contentRight - startLeft));
        const ratio = rect.width > 0 ? targetW / rect.width : 1;

        const cols = Array.from(tbl.querySelectorAll(':scope > colgroup > col'));
        cols.forEach(col => {
          const cw = col.getBoundingClientRect().width || parseFloat(col.style.width) || 0;
          if (cw > 0) col.style.setProperty('width', `${(cw * ratio).toFixed(2)}px`, 'important');
        });

        // Jika tidak ada colgroup, kecilkan lebar inline sel baris pertama secara proporsional
        if (!cols.length) {
          const firstRow = tbl.querySelector('tr');
          if (firstRow) {
            Array.from(firstRow.children).forEach(cell => {
              const rawW = parseFloat(cell.style.width);
              if (Number.isFinite(rawW) && rawW > 0 && /px|pt/i.test(cell.style.width)) {
                const unit = /pt/i.test(cell.style.width) ? 'pt' : 'px';
                cell.style.setProperty('width', `${(rawW * ratio).toFixed(2)}${unit}`, 'important');
              }
            });
          }
        }

        tbl.style.setProperty('width', `${targetW.toFixed(2)}px`, 'important');
        tbl.style.setProperty('max-width', '100%', 'important');
        tbl.style.setProperty('table-layout', 'fixed', 'important');
        tbl.style.setProperty('box-sizing', 'border-box', 'important');
        if (rect.left < secRect.left + padL - 2) {
          tbl.style.setProperty('margin-left', '0px', 'important');
        }

        tbl.querySelectorAll('th, td').forEach(cell => {
          cell.style.setProperty('overflow-wrap', 'anywhere', 'important');
          cell.style.setProperty('word-break', 'break-word', 'important');
          cell.style.setProperty('box-sizing', 'border-box', 'important');
        });
        adjusted++;
      });
    });
    return adjusted;
  }

  // Jaga gambar & SVG di dalam body (di luar kop surat/header/footer) agar tidak melewati margin kanan
  function constrainOverflowingImages(iframeDoc, iframeWin, pageEls) {
    let adjusted = 0;
    pageEls.forEach(sec => {
      const secRect = sec.getBoundingClientRect();
      if (secRect.width < 200) return;
      const cs = iframeWin.getComputedStyle(sec);
      const padL = parseFloat(cs.paddingLeft) || 0;
      const padR = parseFloat(cs.paddingRight) || 0;
      const contentW = Math.max(100, secRect.width - padL - padR);
      const contentRight = secRect.right - padR;

      sec.querySelectorAll('img, svg').forEach(el => {
        if (el.closest('header') || el.closest('footer')) return;
        if (el.getAttribute('data-kop-centered') === '1') return;
        const rect = el.getBoundingClientRect();
        if (rect.width <= 12 || rect.height <= 12) return;
        if (rect.width <= contentW + 2 && rect.right <= contentRight + 2) return;

        const startLeft = Math.max(rect.left, secRect.left + padL);
        const targetW = Math.max(80, Math.min(contentW, contentRight - startLeft));
        const ratio = rect.height / Math.max(1, rect.width);

        el.style.setProperty('max-width', '100%', 'important');
        el.style.setProperty('width', `${targetW.toFixed(2)}px`, 'important');
        el.style.setProperty('height', `${(targetW * ratio).toFixed(2)}px`, 'important');
        el.style.setProperty('box-sizing', 'border-box', 'important');
        adjusted++;
      });
    });
    return adjusted;
  }

  // Hapus paragraf kosong di paling akhir halaman agar padding bawah tidak mendorong halaman kosong ekstra
  function pruneTrailingEmptyBlocks(pageEls) {
    let removed = 0;
    pageEls.forEach(sec => {
      const container = sec.querySelector('article') || sec;
      const children = Array.from(container.children);
      let visibleCount = 0;
      children.forEach(ch => { if (hasDomVisibleContent(ch)) visibleCount++; });
      if (visibleCount === 0) return;

      for (let i = children.length - 1; i >= 0; i--) {
        const ch = children[i];
        const tag = (ch.tagName || '').toLowerCase();
        if (tag !== 'p' && tag !== 'div') break;
        if (hasDomVisibleContent(ch)) break;
        if (ch.querySelector('br, img, svg, table, canvas')) break;
        ch.remove();
        removed++;
      }
    });
    return removed;
  }

  // Hapus <section.docx> yang benar-benar kosong (misal akibat pertemuan sectPr + page break)
  function pruneEmptySections(iframeDoc) {
    const sections = Array.from(iframeDoc.querySelectorAll('section.docx'));
    if (sections.length <= 1) return 0;
    let removed = 0;
    sections.forEach(sec => {
      const article = sec.querySelector('article') || sec;
      const hasAny = Array.from(article.childNodes).some(hasDomVisibleContent);
      if (!hasAny) {
        sec.remove();
        removed++;
      }
    });
    return removed;
  }

  // Gabungkan <section.docx> yang hanya berisi judul bab/heading pendek tanpa isi ke halaman berikutnya
  function joinOrphanHeadingSections(iframeDoc, iframeWin) {
    const sections = Array.from(iframeDoc.querySelectorAll('section.docx'));
    if (sections.length < 2) return 0;
    let merged = 0;

    for (let i = 0; i < sections.length - 1; i++) {
      const cur = sections[i];
      const next = sections[i + 1];
      if (!cur.parentNode || !next.parentNode || cur.parentNode !== next.parentNode) continue;

      const curArt = cur.querySelector('article') || cur;
      const nextArt = next.querySelector('article') || next;
      const curBlocks = Array.from(curArt.children).filter(el => {
        const t = (el.textContent || '').replace(/\u00a0/g, ' ').trim();
        return t.length > 0 || !!el.querySelector('img, svg, table, canvas');
      });
      if (!curBlocks.length || curBlocks.length > 2) continue;

      const totalLen = curBlocks.reduce((s, el) => s + (el.textContent || '').replace(/\u00a0/g, ' ').trim().length, 0);
      const hasMediaOrTable = curBlocks.some(el => !!el.querySelector('img, svg, table, canvas'));
      if (hasMediaOrTable || totalLen === 0 || totalLen > 65) continue;

      const joinedText = curBlocks.map(el => (el.textContent || '').trim()).join(' ');
      const looksLikeHeading =
        /^(BAB\s+[0-9IVXLC]+|DAFTAR\s+(ISI|TABEL|GAMBAR|LAMPIRAN|PUSTAKA)|KATA\s+PENGANTAR|ABSTRAK|ABSTRACT|PENUTUP|KESIMPULAN)/i.test(joinedText) ||
        curBlocks.every(el => /^H[1-6]$/i.test(el.tagName) || /heading/i.test(el.className || ''));

      if (!looksLikeHeading) continue;

      // Pindahkan blok judul yatim ke bagian paling atas <article> halaman berikutnya
      const frag = iframeDoc.createDocumentFragment();
      curBlocks.forEach(el => {
        el.style.setProperty('break-after', 'avoid', 'important');
        el.style.setProperty('page-break-after', 'avoid', 'important');
        el.style.setProperty('margin-bottom', '6px', 'important');
        frag.appendChild(el);
      });
      nextArt.insertBefore(frag, nextArt.firstChild);
      cur.remove();
      merged++;
    }
    return merged;
  }

  // Rapikan paragraf Kata Pengantar / isi agar jarak huruf, spasi kata, baris tanda tangan & indentasi rapi
  function normalizeProseParagraphs(iframeDoc, iframeWin, pageEls) {
    let fixed = 0;
    pageEls.forEach(sec => {
      sec.querySelectorAll('p').forEach(p => {
        if (p.closest('header') || p.closest('footer') || p.closest('table')) return;
        const txt = (p.textContent || '').replace(/\u00a0/g, ' ').trim();
        if (!txt) return;

        // Normalisasi letter-spacing & word-spacing agar tidak dempet atau renggang di Android/Chrome
        if (p.style.letterSpacing && p.style.letterSpacing !== '0px' && p.style.letterSpacing !== 'normal') {
          p.style.setProperty('letter-spacing', '0px', 'important');
          fixed++;
        }
        if (p.style.wordSpacing && p.style.wordSpacing !== '0px' && p.style.wordSpacing !== 'normal') {
          p.style.setProperty('word-spacing', 'normal', 'important');
          fixed++;
        }
        p.querySelectorAll('span').forEach(sp => {
          if (sp.style.letterSpacing && sp.style.letterSpacing !== '0px' && sp.style.letterSpacing !== 'normal') {
            sp.style.setProperty('letter-spacing', '0px', 'important');
            fixed++;
          }
          if (sp.style.wordSpacing && sp.style.wordSpacing !== '0px' && sp.style.wordSpacing !== 'normal') {
            sp.style.setProperty('word-spacing', 'normal', 'important');
            fixed++;
          }
        });

        // Cegah baris penutup surat / tanda tangan / baris sangat pendek terpecah aneh dengan justify
        const isSignLine = /^(Depok\/Jakarta|Penulis|Yang menyatakan|Mengetahui|Pembimbing|Penguji|Tanggal\s*:|Nama\s*:|NPM\s*:)/i.test(txt);
        const isShortSingleLine = txt.length > 0 && txt.length < 45;
        if (isSignLine || isShortSingleLine) {
          const cs = iframeWin.getComputedStyle(p);
          if (cs.textAlign === 'justify') {
            p.style.setProperty('text-align', 'left', 'important');
            fixed++;
          }
        }
        // Jaga judul subbab bernomor (mis. 2.4.2, 3.5, 3.7.2) agar tidak terpisah lintas halaman
        const isNumberedSubheading =
          /^\d+(?:\.\d+)+\.?(\s|$)/.test(txt) && txt.length <= 120;
        const isBabOrSectionHeading =
          /^(BAB\s+[0-9IVXLC]+|DAFTAR\s+(ISI|TABEL|GAMBAR|LAMPIRAN|PUSTAKA))/i.test(txt) && txt.length <= 100;
        if (isNumberedSubheading || isBabOrSectionHeading) {
          p.style.setProperty('break-inside', 'avoid', 'important');
          p.style.setProperty('page-break-inside', 'avoid', 'important');
          p.style.setProperty('break-after', 'avoid', 'important');
          p.style.setProperty('page-break-after', 'avoid', 'important');
          fixed++;
        }
        // Cegah paragraf ber-bullet/numbering (1) / (2) / - terpotong di tengah baris
        p.style.setProperty('orphans', '2');
        p.style.setProperty('widows', '2');
      });
      // Rapikan link di dalam DAFTAR ISI agar tidak biru bergaris bawah & beri jarak tipis ke nomor halaman
      sec.querySelectorAll('a').forEach(a => {
        if (a.closest('header') || a.closest('footer')) return;
        const href = a.getAttribute('href') || '';
        const text = (a.textContent || '').replace(/\u00a0/g, ' ').trim();
        const isTocLink = href.startsWith('#') || /\s+(?:[ivxlcdm]+|\d{1,3})$/i.test(text);
        if (isTocLink) {
          a.style.setProperty('color', 'inherit', 'important');
          a.style.setProperty('text-decoration', 'none', 'important');
          fixed++;
        }
      });
    });
    return fixed;
  }

  function formatRomanNum(num, lower) {
    const n = Math.max(1, Math.floor(num));
    const pairs = [
      [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
      [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
      [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I']
    ];
    let rem = n;
    let out = '';
    for (const [val, sym] of pairs) {
      while (rem >= val) { out += sym; rem -= val; }
    }
    return lower ? out.toLowerCase() : out;
  }

  // Segarkan nomor halaman statis hasil cache Word di <header>/<footer> yang mengulang angka sama (mis. vi, xiv, 4)
  function refreshStaticPageNumbers(pageEls) {
    if (!pageEls || pageEls.length < 2) return 0;
    const ROMAN_RE = /^[ivxlcdm]+$/i;
    const ARABIC_RE = /^\d{1,4}$/;

    const findPageNumNode = (sec) => {
      const hfEls = Array.from(sec.querySelectorAll('header, footer'));
      for (const hf of hfEls) {
        const spans = Array.from(hf.querySelectorAll('span, p, td'));
        for (const el of spans) {
          if (el.children.length > 0) continue;
          const raw = (el.textContent || '').trim();
          if (!raw) continue;
          if (ARABIC_RE.test(raw)) return { el, kind: 'arabic', raw };
          if (ROMAN_RE.test(raw) && raw.length <= 7) {
            return { el, kind: raw === raw.toLowerCase() ? 'lowerRoman' : 'upperRoman', raw };
          }
        }
      }
      return null;
    };

    const slots = pageEls.map(findPageNumNode);
    let updated = 0;
    let runKind = null;
    let runCounter = 0;

    for (let i = 0; i < slots.length; i++) {
      const cur = slots[i];
      if (!cur) continue;
      const prev = i > 0 ? slots[i - 1] : null;
      const next = i + 1 < slots.length ? slots[i + 1] : null;
      const sameAsNeighbor =
        (prev && prev.kind === cur.kind && prev.raw === cur.raw) ||
        (next && next.kind === cur.kind && next.raw === cur.raw);

      if (cur.kind !== runKind) {
        runKind = cur.kind;
        if (cur.kind === 'lowerRoman' || cur.kind === 'upperRoman') {
          runCounter = (i >= 1 && !slots[0]) ? (i === 1 ? 2 : i) : 1;
        } else {
          runCounter = 1;
        }
      } else {
        runCounter++;
      }

      if (sameAsNeighbor) {
        const nextText = cur.kind === 'arabic'
          ? String(runCounter)
          : formatRomanNum(runCounter, cur.kind === 'lowerRoman');
        if (cur.el.textContent.trim() !== nextText) {
          cur.el.textContent = nextText;
          updated++;
        }
      }
    }
    return updated;
  }

  // Aturan cetak vektor: gunakan named @page bermargin nyata untuk halaman lanjutan agar tidak mulai di y = 0pt
  function injectVectorPrintStyles(iframe, pageEls, sectionSizes, sectionMargins) {
    const iframeDoc = iframe && iframe.contentDocument;
    const iframeWin = iframe && iframe.contentWindow;
    if (!iframeDoc || !pageEls.length) return;

    const oldStyle = iframeDoc.getElementById('docx-print-rules');
    if (oldStyle) oldStyle.remove();

    const pageSize = getPageSizeCss(pageEls, sectionSizes);
    const defaultIsLand = pageSize.wPt > pageSize.hPt + 20;
    const altPageCss = classifyPaperSize(pageSize.hPx, pageSize.wPx);
    let needsAltNamedPage = false;
    let flowPageBlocks = '';
    let perPageRules = '';

    pageEls.forEach((el, idx) => {
      el.setAttribute('data-print-page', String(idx));
      const elW = Math.ceil(el.offsetWidth || pageSize.wPx);
      const elH = Math.ceil(Math.max(el.offsetHeight || 0, el.scrollHeight || 0));
      const elWPt = +(elW * 0.75).toFixed(1);
      const elHPt = +(elH * 0.75).toFixed(1);

      const elIsAltOrient = defaultIsLand
        ? (elHPt > elWPt + 60)
        : (elWPt > elHPt + 60);
      const targetPaper = elIsAltOrient ? altPageCss : pageSize;
      if (elIsAltOrient) needsAltNamedPage = true;

      const pageRuleProp = elIsAltOrient ? 'page: docx-alt-orient;' : '';

      if (elHPt <= targetPaper.hPt + 10) {
        // Muat 1 halaman -> kunci tinggi aman -2pt agar bebas halaman kosong ekstra
        perPageRules += `section.docx[data-print-page="${idx}"] { ${pageRuleProp} box-sizing: border-box !important; height: ${Math.max(100, targetPaper.hPt - 2).toFixed(1)}pt !important; min-height: 0 !important; break-inside: avoid; page-break-inside: avoid; overflow: hidden !important; }\n`;
      } else {
        // Halaman melar -> pindahkan margin atas/bawah Word ke @page agar pecahan halaman 2+ tetap punya margin ~3cm
        const cs = iframeWin ? iframeWin.getComputedStyle(el) : null;
        const xmlM = (sectionMargins && sectionMargins.length)
          ? sectionMargins[Math.min(idx, sectionMargins.length - 1)]
          : null;
        const rawTopPx = cs ? (parseFloat(cs.paddingTop) || 0) : 0;
        const rawBotPx = cs ? (parseFloat(cs.paddingBottom) || 0) : 0;
        const topPt = Math.min(120, Math.max(24, +((rawTopPx > 12 ? rawTopPx : (xmlM?.top || 96)) * 0.75).toFixed(1)));
        const botPt = Math.min(120, Math.max(24, +((rawBotPx > 12 ? rawBotPx : (xmlM?.bottom || 96)) * 0.75).toFixed(1)));

        const flowName = `docx-flow-${idx}`;
        flowPageBlocks += `@page ${flowName} { size: ${targetPaper.sizeCss}; margin: ${topPt}pt 0 ${botPt}pt 0; }\n`;
        perPageRules += `section.docx[data-print-page="${idx}"] { page: ${flowName}; box-sizing: border-box !important; padding-top: 0 !important; padding-bottom: 0 !important; height: auto !important; min-height: 0 !important; break-inside: auto !important; page-break-inside: auto !important; overflow: visible !important; overflow-x: clip !important; }\n`;
      }

      if (!elIsAltOrient && elWPt > targetPaper.wPt + 12) {
        perPageRules += `section.docx[data-print-page="${idx}"] { width: ${targetPaper.wPt.toFixed(1)}pt !important; }\n`;
      }
    });

    const altPageBlock = needsAltNamedPage
      ? `@page docx-alt-orient { size: ${altPageCss.sizeCss}; margin: 0; }`
      : '';

    const printStyle = iframeDoc.createElement('style');
    printStyle.id = 'docx-print-rules';
    printStyle.textContent = `
      @page {
        size: ${pageSize.sizeCss};
        margin: 0;
      }
      ${altPageBlock}
      ${flowPageBlocks}
      @media print {
        html, body {
          margin: 0 !important;
          padding: 0 !important;
          width: ${needsAltNamedPage ? 'auto' : pageSize.wPt.toFixed(1) + 'pt'} !important;
          background: #ffffff !important;
          -webkit-print-color-adjust: exact !important;
          print-color-adjust: exact !important;
        }
        * {
          -webkit-print-color-adjust: exact !important;
          print-color-adjust: exact !important;
        }
        .docx-wrapper {
          background: #ffffff !important;
          padding: 0 !important;
          margin: 0 !important;
          display: block !important;
          width: ${needsAltNamedPage ? 'auto' : pageSize.wPt.toFixed(1) + 'pt'} !important;
        }
        section.docx {
          margin: 0 !important;
          box-shadow: none !important;
          border: none !important;
          break-after: page;
          page-break-after: always;
        }
        section.docx h1, section.docx h2, section.docx h3, section.docx h4 {
          break-after: avoid;
          page-break-after: avoid;
        }
        section.docx,
        section.docx p,
        section.docx span,
        section.docx div,
        section.docx td,
        section.docx th {
          letter-spacing: 0px !important;
          word-spacing: normal !important;
          font-variant-ligatures: none;
          font-kerning: normal;
          text-rendering: geometricPrecision;
        }
        section.docx p {
          orphans: 2;
          widows: 2;
          text-justify: inter-word;
          overflow-wrap: break-word;
          word-break: normal;
        }
        section.docx a[href^="#"] {
          color: inherit !important;
          text-decoration: none !important;
        }
        section.docx:last-of-type {
          break-after: auto !important;
          page-break-after: auto !important;
        }
        ${perPageRules}
      }
    `;
    iframeDoc.head.appendChild(printStyle);
  }

  // Cari baris piksel putih terdekat agar pemotongan halaman raster tidak membelah huruf
  function findCleanBreakY(ctx, w, idealY, searchRadius) {
    const startY = Math.max(10, Math.floor(idealY - searchRadius));
    const endY = Math.min(ctx.canvas.height - 10, Math.floor(idealY));
    const h = endY - startY;
    if (h <= 4) return Math.floor(idealY);

    const data = ctx.getImageData(0, startY, w, h).data;
    const stepX = Math.max(1, Math.floor(w / 180));
    let bestY = Math.floor(idealY);
    let bestScore = Infinity;

    for (let row = h - 1; row >= 0; row--) {
      let darkCount = 0;
      const rowOffset = row * w * 4;
      for (let x = 0; x < w; x += stepX) {
        const i = rowOffset + x * 4;
        if (data[i] < 240 || data[i + 1] < 240 || data[i + 2] < 240) darkCount++;
      }
      if (darkCount === 0) return startY + row;
      if (darkCount < bestScore) {
        bestScore = darkCount;
        bestY = startY + row;
      }
    }
    return bestY;
  }

  function isCanvasMostlyBlank(ctx, w, h) {
    const stepX = Math.max(1, Math.floor(w / 80));
    const stepY = Math.max(1, Math.floor(h / 80));
    const data = ctx.getImageData(0, 0, w, h).data;
    let nonWhite = 0;
    let total = 0;
    for (let y = 0; y < h; y += stepY) {
      const rowOff = y * w * 4;
      for (let x = 0; x < w; x += stepX) {
        const i = rowOff + x * 4;
        if (data[i] < 242 || data[i + 1] < 242 || data[i + 2] < 242) nonWhite++;
        total++;
      }
    }
    return total > 0 && (nonWhite / total) < 0.001;
  }

  // Pemetaan nama font Word -> fallback ber-metrik setara agar lebar baris/titik akurat
  const DOCX_FONT_MAP = {
    'aptos display': ['Aptos Display', 'Calibri', 'Carlito', 'Arimo', 'Arial', 'sans-serif'],
    'aptos narrow': ['Aptos Narrow', 'Calibri', 'Carlito', 'Arimo', 'Arial', 'sans-serif'],
    'aptos': ['Aptos', 'Calibri', 'Carlito', 'Arimo', 'Arial', 'sans-serif'],
    'calibri light': ['Calibri Light', 'Calibri', 'Carlito', 'Arial', 'sans-serif'],
    'calibri': ['Calibri', 'Carlito', 'Arial', 'sans-serif'],
    'segoe ui': ['Segoe UI', 'Calibri', 'Carlito', 'Arial', 'sans-serif'],
    'arial': ['Arial', 'Arimo', 'sans-serif'],
    'helvetica': ['Helvetica', 'Arial', 'Arimo', 'sans-serif'],
    'verdana': ['Verdana', 'Arimo', 'Arial', 'sans-serif'],
    'tahoma': ['Tahoma', 'Arimo', 'Arial', 'sans-serif'],
    'cambria': ['Cambria', 'Caladea', 'Georgia', 'serif'],
    'times new roman': ['Times New Roman', 'Tinos', 'serif'],
    'timesnewroman': ['Times New Roman', 'Tinos', 'serif'],
    'timesnewromanpsmt': ['Times New Roman', 'Tinos', 'serif'],
    'georgia': ['Georgia', 'Caladea', 'serif']
  };

  const SANS_FONT_RE = /(calibri|aptos|arial|helvetica|segoe ui|verdana|tahoma|roboto|open sans|lato|inter|candara|corbel|trebuchet|century gothic|franklin gothic|bahnschrift)/i;

  function formatFontToken(name) {
    return /\s/.test(name) ? `'${name}'` : name;
  }

  function splitFontList(val) {
    const out = [];
    let cur = '';
    let quote = '';
    for (let i = 0; i < val.length; i++) {
      const ch = val[i];
      if (quote) {
        cur += ch;
        if (ch === quote && val[i - 1] !== '\\') quote = '';
      } else if (ch === '"' || ch === "'") {
        quote = ch;
        cur += ch;
      } else if (ch === ',') {
        if (cur.trim()) out.push(cur.trim());
        cur = '';
      } else {
        cur += ch;
      }
    }
    if (cur.trim()) out.push(cur.trim());
    return out;
  }

  function rewriteFontFamilyValue(val, remapTimesToFont) {
    const tokens = splitFontList(val);
    const expanded = [];
    const seen = new Set();
    const pushUnique = (name) => {
      const key = name.trim().toLowerCase();
      if (!key || seen.has(key)) return;
      seen.add(key);
      const isGeneric = /^(sans-serif|serif|monospace|cursive|fantasy|system-ui)$/i.test(name.trim());
      expanded.push(isGeneric ? name.trim().toLowerCase() : formatFontToken(name.trim()));
    };

    tokens.forEach(tok => {
      if (/^var\(/i.test(tok) || /^(inherit|initial|unset|revert)$/i.test(tok)) {
        if (!seen.has(tok.toLowerCase())) {
          seen.add(tok.toLowerCase());
          expanded.push(tok);
        }
        return;
      }
      const clean = tok.replace(/^['"]|['"]$/g, '').trim();
      const lower = clean.toLowerCase();
      if (/^times(\s*new\s*roman|newroman(psmt)?)$/i.test(clean) && remapTimesToFont) {
        const mapped = DOCX_FONT_MAP[remapTimesToFont.toLowerCase()];
        if (mapped) {
          mapped.forEach(pushUnique);
        } else {
          pushUnique(remapTimesToFont);
          pushUnique('Carlito');
          pushUnique('Arial');
          pushUnique('sans-serif');
        }
        return;
      }
      const mapped = DOCX_FONT_MAP[lower];
      if (mapped) {
        mapped.forEach(pushUnique);
      } else {
        pushUnique(clean);
      }
    });

    return expanded.join(', ');
  }

  function patchFontDeclarationsInCss(cssText, remapTimesToFont) {
    // Lindungi blok @font-face agar descriptor font-family di dalamnya tetap tunggal & valid
    const fontFaceBlocks = [];
    const safeCss = cssText.replace(/@font-face\s*\{[^{}]*\}/gi, (m) => {
      const token = `__CTX_FF_${fontFaceBlocks.length}__`;
      fontFaceBlocks.push(m);
      return token;
    });
    const patched = safeCss.replace(
      /(font-family|--docx-[a-z0-9_-]*font[a-z0-9_-]*)\s*:\s*([^;{}]+?)(\s*!important)?(?=[;}])/gi,
      (full, prop, value, imp) => {
        const nextVal = rewriteFontFamilyValue(value.trim(), remapTimesToFont);
        return `${prop}: ${nextVal}${imp || ''}`;
      }
    );
    return patched.replace(/__CTX_FF_(\d+)__/g, (_, idx) => fontFaceBlocks[Number(idx)]);
  }

  function mapWordJcToCss(val) {
    if (!val) return null;
    const v = String(val).toLowerCase().trim();
    if (v === 'left' || v === 'start') return 'left';
    if (v === 'right' || v === 'end') return 'right';
    if (v === 'center') return 'center';
    if (v === 'both' || v === 'distribute' || v === 'thaidistribute' ||
        v === 'mediumkashida' || v === 'highkashida' || v === 'lowkashida') return 'justify';
    return null;
  }

  function parseBoolAttr(val) {
    if (val === null || val === undefined) return null;
    const v = String(val).toLowerCase().trim();
    if (v === '1' || v === 'true' || v === 'on') return true;
    if (v === '0' || v === 'false' || v === 'off') return false;
    return null;
  }

  function normDocxText(str) {
    return String(str || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
  }

  function getXmlChild(parent, localName) {
    if (!parent) return null;
    for (let i = 0; i < parent.children.length; i++) {
      if (parent.children[i].localName === localName) return parent.children[i];
    }
    return null;
  }

  function getXmlChildren(parent, localName) {
    if (!parent) return [];
    const res = [];
    for (let i = 0; i < parent.children.length; i++) {
      if (parent.children[i].localName === localName) res.push(parent.children[i]);
    }
    return res;
  }

  function getWAttr(el, name, W_NS) {
    if (!el) return null;
    const v = el.getAttribute(`w:${name}`);
    if (v !== null) return v;
    const vNs = el.getAttributeNS(W_NS, name);
    if (vNs !== null && vNs !== '') return vNs;
    return el.getAttribute(name);
  }

  function extractParaTextFromXml(pNode) {
    const tNodes = pNode.getElementsByTagName('*');
    let out = '';
    for (let i = 0; i < tNodes.length; i++) {
      const ln = tNodes[i].localName;
      if (ln === 't') out += tNodes[i].textContent || '';
      else if (ln === 'tab') out += ' ';
      else if (ln === 'br') out += ' ';
    }
    return normDocxText(out);
  }

  function resolveRFontsNode(rFonts, themeFonts, W_NS) {
    if (!rFonts) return null;
    const asciiTheme = getWAttr(rFonts, 'asciiTheme', W_NS) || getWAttr(rFonts, 'hAnsiTheme', W_NS);
    if (asciiTheme && themeFonts) {
      const key = asciiTheme.toLowerCase();
      if (key.includes('major') && themeFonts.major) return themeFonts.major;
      if (key.includes('minor') && themeFonts.minor) return themeFonts.minor;
    }
    const ascii = getWAttr(rFonts, 'ascii', W_NS) || getWAttr(rFonts, 'hAnsi', W_NS);
    return ascii ? ascii.trim() : null;
  }

  function parseCnfFlags(cnfEl, W_NS) {
    if (!cnfEl) return {};
    const flags = {};
    const val = getWAttr(cnfEl, 'val', W_NS);
    const bitNames = [
      'firstRow', 'lastRow', 'firstCol', 'lastCol',
      'band1Vert', 'band2Vert', 'band1Horz', 'band2Horz',
      'neCell', 'nwCell', 'seCell', 'swCell'
    ];
    if (val && /^[01]{12}$/.test(val)) {
      bitNames.forEach((name, idx) => {
        if (val[idx] === '1') flags[name] = true;
      });
    }
    const attrMap = {
      firstRow: 'firstRow',
      lastRow: 'lastRow',
      firstColumn: 'firstCol',
      lastColumn: 'lastCol',
      oddVBand: 'band1Vert',
      evenVBand: 'band2Vert',
      oddHBand: 'band1Horz',
      evenHBand: 'band2Horz',
      firstRowFirstColumn: 'nwCell',
      firstRowLastColumn: 'neCell',
      lastRowFirstColumn: 'swCell',
      lastRowLastColumn: 'seCell'
    };
    Object.keys(attrMap).forEach(attr => {
      const b = parseBoolAttr(getWAttr(cnfEl, attr, W_NS));
      if (b === true) flags[attrMap[attr]] = true;
    });
    return flags;
  }

  function parseTblLook(tblLookEl, W_NS) {
    const look = { firstRow: false, lastRow: false, firstCol: false, lastCol: false, hBand: false, vBand: false };
    if (!tblLookEl) return look;

    const hexVal = getWAttr(tblLookEl, 'val', W_NS);
    if (hexVal && /^[0-9a-fA-F]{1,4}$/.test(hexVal)) {
      const mask = parseInt(hexVal, 16);
      look.firstRow = !!(mask & 0x0020);
      look.lastRow = !!(mask & 0x0040);
      look.firstCol = !!(mask & 0x0080);
      look.lastCol = !!(mask & 0x0100);
      look.hBand = !(mask & 0x0200);
      look.vBand = !(mask & 0x0400);
    }

    const fr = parseBoolAttr(getWAttr(tblLookEl, 'firstRow', W_NS));
    const lr = parseBoolAttr(getWAttr(tblLookEl, 'lastRow', W_NS));
    const fc = parseBoolAttr(getWAttr(tblLookEl, 'firstColumn', W_NS));
    const lc = parseBoolAttr(getWAttr(tblLookEl, 'lastColumn', W_NS));
    const noHB = parseBoolAttr(getWAttr(tblLookEl, 'noHBand', W_NS));
    const noVB = parseBoolAttr(getWAttr(tblLookEl, 'noVBand', W_NS));
    if (fr !== null) look.firstRow = fr;
    if (lr !== null) look.lastRow = lr;
    if (fc !== null) look.firstCol = fc;
    if (lc !== null) look.lastCol = lc;
    if (noHB !== null) look.hBand = !noHB;
    if (noVB !== null) look.vBand = !noVB;

    return look;
  }

  // Baca margin halaman, font tema/default, alignment paragraf & seluruh tabel langsung dari XML .docx
  async function readDocxFormattingModel(arrayBuffer) {
    const model = {
      sectionMargins: [],
      sectionSizes: [],
      themeFonts: { major: null, minor: null },
      docDefaultFont: null,
      docDefaultFontSizePt: null,
      explicitTimesNewRomanUsed: false,
      tables: [],
      bodyParas: [],
      drawings: []
    };
    if (!window.JSZip) return model;

    try {
      const zip = await safeLoadZip(arrayBuffer.slice(0));
      const parser = new DOMParser();
      const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const twipToPx = (val) => {
        const n = parseFloat(val);
        return Number.isFinite(n) ? (n / 1440) * 96 : null;
      };

      // 1. Baca theme1.xml (majorFont / minorFont)
      const themeEntry = zip.file('word/theme/theme1.xml');
      if (themeEntry) {
        const themeDoc = parser.parseFromString(await themeEntry.async('text'), 'application/xml');
        const allNodes = themeDoc.getElementsByTagName('*');
        for (let i = 0; i < allNodes.length; i++) {
          const el = allNodes[i];
          if (el.localName === 'majorFont') {
            const latin = getXmlChild(el, 'latin');
            if (latin && latin.getAttribute('typeface')) model.themeFonts.major = latin.getAttribute('typeface').trim();
          } else if (el.localName === 'minorFont') {
            const latin = getXmlChild(el, 'latin');
            if (latin && latin.getAttribute('typeface')) model.themeFonts.minor = latin.getAttribute('typeface').trim();
          }
        }
      }

      // 2. Baca styles.xml (docDefaults, pStyle/tblStyle, basedOn, tblStylePr)
      const stylesById = new Map();
      let defaultParaStyleId = null;
      let defaultTableStyleId = null;
      let docDefJc = null;
      let docDefBidi = false;
      let docDefFont = null;
      let docDefSzPt = null;

      const stylesEntry = zip.file('word/styles.xml');
      if (stylesEntry) {
        const stylesDoc = parser.parseFromString(await stylesEntry.async('text'), 'application/xml');
        const docDefaults = getXmlChild(stylesDoc.documentElement, 'docDefaults');
        if (docDefaults) {
          const pDef = getXmlChild(getXmlChild(docDefaults, 'pPrDefault'), 'pPr');
          if (pDef) {
            const jcEl = getXmlChild(pDef, 'jc');
            if (jcEl) docDefJc = mapWordJcToCss(getWAttr(jcEl, 'val', W_NS));
            const bidiEl = getXmlChild(pDef, 'bidi');
            if (bidiEl) docDefBidi = parseBoolAttr(getWAttr(bidiEl, 'val', W_NS)) !== false;
          }
          const rDef = getXmlChild(getXmlChild(docDefaults, 'rPrDefault'), 'rPr');
          if (rDef) {
            const rFonts = getXmlChild(rDef, 'rFonts');
            if (rFonts) {
              docDefFont = resolveRFontsNode(rFonts, model.themeFonts, W_NS);
            }
            const szEl = getXmlChild(rDef, 'sz');
            if (szEl) {
              const halfPt = parseFloat(getWAttr(szEl, 'val', W_NS));
              if (Number.isFinite(halfPt) && halfPt > 0) docDefSzPt = halfPt / 2;
            }
          }
        }

        const styleNodes = getXmlChildren(stylesDoc.documentElement, 'style');
        styleNodes.forEach(st => {
          const id = getWAttr(st, 'styleId', W_NS);
          if (!id) return;
          const type = (getWAttr(st, 'type', W_NS) || '').toLowerCase();
          const isDef = parseBoolAttr(getWAttr(st, 'default', W_NS)) === true;
          const basedOnEl = getXmlChild(st, 'basedOn');
          const basedOn = basedOnEl ? getWAttr(basedOnEl, 'val', W_NS) : null;
          const pPr = getXmlChild(st, 'pPr');
          const rPr = getXmlChild(st, 'rPr');

          let jc = null;
          let bidi = null;
          if (pPr) {
            const jcEl = getXmlChild(pPr, 'jc');
            if (jcEl) jc = mapWordJcToCss(getWAttr(jcEl, 'val', W_NS));
            const bidiEl = getXmlChild(pPr, 'bidi');
            if (bidiEl) bidi = parseBoolAttr(getWAttr(bidiEl, 'val', W_NS)) !== false;
          }

          let font = null;
          let szPt = null;
          if (rPr) {
            const rFonts = getXmlChild(rPr, 'rFonts');
            if (rFonts) font = resolveRFontsNode(rFonts, model.themeFonts, W_NS);
            const szEl = getXmlChild(rPr, 'sz');
            if (szEl) {
              const halfPt = parseFloat(getWAttr(szEl, 'val', W_NS));
              if (Number.isFinite(halfPt) && halfPt > 0) szPt = halfPt / 2;
            }
          }

          const tblStylePr = {};
          if (type === 'table') {
            getXmlChildren(st, 'tblStylePr').forEach(cond => {
              const cType = getWAttr(cond, 'type', W_NS);
              if (!cType) return;
              const cpPr = getXmlChild(cond, 'pPr');
              if (cpPr) {
                const cJcEl = getXmlChild(cpPr, 'jc');
                const cBidiEl = getXmlChild(cpPr, 'bidi');
                tblStylePr[cType] = {
                  jc: cJcEl ? mapWordJcToCss(getWAttr(cJcEl, 'val', W_NS)) : null,
                  bidi: cBidiEl ? parseBoolAttr(getWAttr(cBidiEl, 'val', W_NS)) !== false : null
                };
              }
            });
          }

          stylesById.set(id, { id, type, isDef, basedOn, jc, bidi, font, szPt, tblStylePr });
          if (type === 'paragraph' && isDef) defaultParaStyleId = id;
          if (type === 'table' && isDef) defaultTableStyleId = id;
        });
      }

      const resolveStyleProp = (styleId, prop) => {
        const visited = new Set();
        let cur = styleId;
        while (cur && !visited.has(cur)) {
          visited.add(cur);
          const s = stylesById.get(cur);
          if (!s) break;
          if (s[prop] !== null && s[prop] !== undefined) return s[prop];
          cur = s.basedOn;
        }
        return null;
      };

      const resolveTableCondJc = (tblStyleId, activeTypes) => {
        const visited = new Set();
        let cur = tblStyleId;
        while (cur && !visited.has(cur)) {
          visited.add(cur);
          const s = stylesById.get(cur);
          if (!s) break;
          for (const t of activeTypes) {
            const entry = s.tblStylePr && s.tblStylePr[t];
            if (entry && entry.jc) return entry.jc;
          }
          if (s.jc) return s.jc;
          cur = s.basedOn;
        }
        return null;
      };

      model.docDefaultFont =
        resolveStyleProp(defaultParaStyleId, 'font') ||
        docDefFont ||
        model.themeFonts.minor ||
        null;
      model.docDefaultFontSizePt =
        resolveStyleProp(defaultParaStyleId, 'szPt') ||
        docDefSzPt ||
        null;

      // 3. Baca document.xml (margin, deteksi explicit Times New Roman, paragraf body, & struktur tabel)
      const docEntry = zip.file('word/document.xml');
      if (!docEntry) return model;
      const doc = parser.parseFromString(await docEntry.async('text'), 'application/xml');

      // Cek apakah Normal/run di document.xml benar-benar meminta Times New Roman (tanpa asciiTheme/hAnsiTheme)
      if (model.docDefaultFont && /times new roman/i.test(model.docDefaultFont)) {
        model.explicitTimesNewRomanUsed = true;
      }
      if (!model.explicitTimesNewRomanUsed) {
        const allRF = doc.getElementsByTagName('*');
        for (let i = 0; i < allRF.length; i++) {
          if (allRF[i].localName === 'rFonts') {
            const asc = getWAttr(allRF[i], 'ascii', W_NS) || '';
            const hAnsi = getWAttr(allRF[i], 'hAnsi', W_NS) || '';
            const ascTh = getWAttr(allRF[i], 'asciiTheme', W_NS) || '';
            const hTh = getWAttr(allRF[i], 'hAnsiTheme', W_NS) || '';
            if ((/times new roman/i.test(asc) && !ascTh) || (/times new roman/i.test(hAnsi) && !hTh)) {
              model.explicitTimesNewRomanUsed = true;
              break;
            }
          }
        }
      }

      // Ukuran kertas (w:pgSz) & margin section (w:pgMar)
      const sectNodes = Array.from(doc.getElementsByTagName('*')).filter(el => el.localName === 'sectPr');
      model.sectionSizes = sectNodes.map(sect => {
        const pgSz = getXmlChild(sect, 'pgSz');
        if (!pgSz) return null;
        let width = twipToPx(getWAttr(pgSz, 'w', W_NS));
        let height = twipToPx(getWAttr(pgSz, 'h', W_NS));
        const orient = (getWAttr(pgSz, 'orient', W_NS) || '').toLowerCase();
        if (orient === 'landscape' && width && height && width < height) {
          const tmp = width; width = height; height = tmp;
        }
        return { width, height, orient };
      });
      model.sectionMargins = sectNodes.map(sect => {
        const pgMar = getXmlChild(sect, 'pgMar');
        if (!pgMar) return null;
        return {
          top: twipToPx(getWAttr(pgMar, 'top', W_NS)),
          right: twipToPx(getWAttr(pgMar, 'right', W_NS)),
          bottom: twipToPx(getWAttr(pgMar, 'bottom', W_NS)),
          left: twipToPx(getWAttr(pgMar, 'left', W_NS)),
          header: twipToPx(getWAttr(pgMar, 'header', W_NS)),
          footer: twipToPx(getWAttr(pgMar, 'footer', W_NS))
        };
      });

      const resolveParaAlign = (pNode, tblContext) => {
        const pPr = getXmlChild(pNode, 'pPr');
        let directJc = null;
        let pStyleId = null;
        let directBidi = null;

        if (pPr) {
          const jcEl = getXmlChild(pPr, 'jc');
          if (jcEl) directJc = mapWordJcToCss(getWAttr(jcEl, 'val', W_NS));
          const pStyleEl = getXmlChild(pPr, 'pStyle');
          if (pStyleEl) pStyleId = getWAttr(pStyleEl, 'val', W_NS);
          const bidiEl = getXmlChild(pPr, 'bidi');
          if (bidiEl) directBidi = parseBoolAttr(getWAttr(bidiEl, 'val', W_NS)) !== false;
        }

        if (directJc) return { align: directJc, explicit: true };

        const fromPStyle = resolveStyleProp(pStyleId || defaultParaStyleId, 'jc');
        // Untuk tabel, cnf/tblStylePr punya prioritas di atas default Normal jika pStyle tidak diset atau sama dgn default
        if (pStyleId && pStyleId !== defaultParaStyleId && fromPStyle) {
          return { align: fromPStyle, explicit: true };
        }

        if (tblContext && tblContext.tblStyleId) {
          const fromTblStyle = resolveTableCondJc(tblContext.tblStyleId, tblContext.activeTypes);
          if (fromTblStyle) return { align: fromTblStyle, explicit: true };
        }

        if (fromPStyle) return { align: fromPStyle, explicit: false };
        if (docDefJc) return { align: docDefJc, explicit: false };

        const isBidi = directBidi !== null ? directBidi
          : (resolveStyleProp(pStyleId || defaultParaStyleId, 'bidi') ?? docDefBidi);
        return { align: isBidi ? 'right' : 'left', explicit: false };
      };

      const parseXmlTable = (tblNode) => {
        const tblPr = getXmlChild(tblNode, 'tblPr');
        let tblJc = null;
        let tblStyleId = defaultTableStyleId;
        let tblLook = parseTblLook(null, W_NS);

        if (tblPr) {
          const jcEl = getXmlChild(tblPr, 'jc');
          if (jcEl) tblJc = mapWordJcToCss(getWAttr(jcEl, 'val', W_NS));
          const tsEl = getXmlChild(tblPr, 'tblStyle');
          if (tsEl) tblStyleId = getWAttr(tsEl, 'val', W_NS) || defaultTableStyleId;
          const lookEl = getXmlChild(tblPr, 'tblLook');
          if (lookEl) tblLook = parseTblLook(lookEl, W_NS);
        }

        const trNodes = getXmlChildren(tblNode, 'tr');
        const totalRows = trNodes.length;
        const rows = [];

        // Hitung total kolom grid dari tblGrid atau baris pertama
        const tblGrid = getXmlChild(tblNode, 'tblGrid');
        let totalCols = tblGrid ? getXmlChildren(tblGrid, 'gridCol').length : 0;
        if (!totalCols && trNodes[0]) {
          totalCols = getXmlChildren(trNodes[0], 'tc').reduce((sum, tc) => {
            const gs = getXmlChild(getXmlChild(tc, 'tcPr'), 'gridSpan');
            return sum + (gs ? Math.max(1, parseInt(getWAttr(gs, 'val', W_NS), 10) || 1) : 1);
          }, 0);
        }

        trNodes.forEach((trNode, rIdx) => {
          const trPr = getXmlChild(trNode, 'trPr');
          const trCnf = parseCnfFlags(getXmlChild(trPr, 'cnfStyle'), W_NS);
          const isHeaderRow = !!getXmlChild(trPr, 'tblHeader') || (tblLook.firstRow && rIdx === 0);
          const tcNodes = getXmlChildren(trNode, 'tc');
          const cells = [];
          let colCursor = 0;

          tcNodes.forEach(tcNode => {
            const tcPr = getXmlChild(tcNode, 'tcPr');
            const gsEl = getXmlChild(tcPr, 'gridSpan');
            const span = gsEl ? Math.max(1, parseInt(getWAttr(gsEl, 'val', W_NS), 10) || 1) : 1;
            const vmEl = getXmlChild(tcPr, 'vMerge');
            const isVMergeCont = vmEl && (getWAttr(vmEl, 'val', W_NS) || '').toLowerCase() !== 'restart';

            const curCol = colCursor;
            colCursor += span;
            if (isVMergeCont) return; // HTML rowspan menyembunyikan <td> lanjutan

            const tcCnf = Object.assign({}, trCnf, parseCnfFlags(getXmlChild(tcPr, 'cnfStyle'), W_NS));
            const flags = {
              firstRow: tcCnf.firstRow || isHeaderRow,
              lastRow: tcCnf.lastRow || (tblLook.lastRow && rIdx === totalRows - 1),
              firstCol: tcCnf.firstCol || (tblLook.firstCol && curCol === 0),
              lastCol: tcCnf.lastCol || (tblLook.lastCol && totalCols > 0 && curCol + span >= totalCols),
              band1Horz: tcCnf.band1Horz || false,
              band2Horz: tcCnf.band2Horz || false,
              band1Vert: tcCnf.band1Vert || false,
              band2Vert: tcCnf.band2Vert || false,
              nwCell: tcCnf.nwCell || false,
              neCell: tcCnf.neCell || false,
              swCell: tcCnf.swCell || false,
              seCell: tcCnf.seCell || false
            };

            if (!tcCnf.nwCell && flags.firstRow && flags.firstCol) flags.nwCell = true;
            if (!tcCnf.neCell && flags.firstRow && flags.lastCol) flags.neCell = true;
            if (!tcCnf.swCell && flags.lastRow && flags.firstCol) flags.swCell = true;
            if (!tcCnf.seCell && flags.lastRow && flags.lastCol) flags.seCell = true;

            if (tblLook.hBand && !flags.firstRow && !flags.lastRow && !flags.band1Horz && !flags.band2Horz) {
              const effR = rIdx - (tblLook.firstRow ? 1 : 0);
              if (effR % 2 === 0) flags.band1Horz = true;
              else flags.band2Horz = true;
            }
            if (tblLook.vBand && !flags.firstCol && !flags.lastCol && !flags.band1Vert && !flags.band2Vert) {
              const effC = curCol - (tblLook.firstCol ? 1 : 0);
              if (effC % 2 === 0) flags.band1Vert = true;
              else flags.band2Vert = true;
            }

            // Urutan prioritas kondisional tabel OOXML
            const activeTypes = [];
            ['nwCell', 'neCell', 'swCell', 'seCell', 'firstRow', 'lastRow', 'firstCol', 'lastCol', 'band1Vert', 'band2Vert', 'band1Horz', 'band2Horz'].forEach(k => {
              if (flags[k]) activeTypes.push(k);
            });
            activeTypes.push('wholeTable');

            const tblContext = { tblStyleId, activeTypes };
            const paras = [];
            const nestedTables = [];

            Array.from(tcNode.children).forEach(ch => {
              if (ch.localName === 'p') {
                const text = extractParaTextFromXml(ch);
                const resolved = resolveParaAlign(ch, tblContext);
                paras.push({ text, align: resolved.align, explicit: resolved.explicit });
              } else if (ch.localName === 'tbl') {
                nestedTables.push(parseXmlTable(ch));
              }
            });

            cells.push({
              span,
              paras,
              nestedTables,
              text: normDocxText(paras.map(p => p.text).join(' '))
            });
          });

          rows.push({
            cells,
            text: normDocxText(cells.map(c => c.text).join(' '))
          });
        });

        return { tblJc, tblStyleId, rows };
      };

      const bodyNode = getXmlChild(doc.documentElement, 'body');
      if (bodyNode) {
        Array.from(bodyNode.children).forEach(ch => {
          if (ch.localName === 'tbl') {
            model.tables.push(parseXmlTable(ch));
          } else if (ch.localName === 'p') {
            const text = extractParaTextFromXml(ch);
            if (text) {
              const resolved = resolveParaAlign(ch, null);
              model.bodyParas.push({ text, align: resolved.align, explicit: resolved.explicit });
            }
          }
        });

        // 4. Ekstrak seluruh gambar/logo di body (wp:inline, wp:anchor, & w:pict) sesuai urutan XML asli
        const hasAncestorName = (node, localName) => {
          let cur = node && node.parentNode;
          while (cur && cur !== bodyNode) {
            if (cur.nodeType === 1 && cur.localName === localName) return true;
            cur = cur.parentNode;
          }
          return false;
        };
        const findAncestorName = (node, localName) => {
          let cur = node && node.parentNode;
          while (cur && cur !== bodyNode) {
            if (cur.nodeType === 1 && cur.localName === localName) return cur;
            cur = cur.parentNode;
          }
          return null;
        };
        const allBodyNodes = bodyNode.getElementsByTagName('*');
        for (let i = 0; i < allBodyNodes.length; i++) {
          const el = allBodyNodes[i];
          const ln = el.localName;
          if (ln !== 'drawing' && ln !== 'pict') continue;
          if (hasAncestorName(el, 'Fallback')) continue;

          const pNode = findAncestorName(el, 'p');
          const inTable = hasAncestorName(el, 'tbl');
          const inTextbox = hasAncestorName(el, 'txbxContent');
          const paraAlign = pNode ? resolveParaAlign(pNode, null).align : 'left';

          if (ln === 'drawing') {
            // Hanya proses drawing yang berisi gambar (a:blip), bukan shape teks murni
            const hasBlip = Array.from(el.getElementsByTagName('*')).some(n => n.localName === 'blip');
            if (!hasBlip) continue;

            const anchorEl = getXmlChild(el, 'anchor');
            const inlineEl = getXmlChild(el, 'inline');
            const boxNode = anchorEl || inlineEl;
            if (!boxNode) continue;

            const extEl = getXmlChild(boxNode, 'extent');
            const wPx = extEl ? (parseFloat(extEl.getAttribute('cx') || '0') / 9525) : 0;
            const hPx = extEl ? (parseFloat(extEl.getAttribute('cy') || '0') / 9525) : 0;

            if (anchorEl) {
              const posH = getXmlChild(anchorEl, 'positionH');
              const relH = posH ? (posH.getAttribute('relativeFrom') || 'column').toLowerCase() : 'column';
              const alignEl = getXmlChild(posH, 'align');
              const offEl = getXmlChild(posH, 'posOffset');
              const alignH = alignEl ? (alignEl.textContent || '').trim().toLowerCase() : null;
              const offEmu = offEl ? parseFloat(offEl.textContent) : NaN;
              const offsetHPx = Number.isFinite(offEmu) ? (offEmu / 9525) : null;

              let wrapType = 'none';
              if (getXmlChild(anchorEl, 'wrapTopAndBottom')) wrapType = 'topAndBottom';
              else if (getXmlChild(anchorEl, 'wrapSquare')) wrapType = 'square';
              else if (getXmlChild(anchorEl, 'wrapTight')) wrapType = 'tight';
              else if (getXmlChild(anchorEl, 'wrapThrough')) wrapType = 'through';

              model.drawings.push({
                kind: 'anchor',
                wPx,
                hPx,
                inTable,
                inTextbox,
                paraAlign,
                relH,
                alignH,
                offsetHPx,
                wrapType
              });
            } else {
              model.drawings.push({
                kind: 'inline',
                wPx,
                hPx,
                inTable,
                inTextbox,
                paraAlign,
                relH: null,
                alignH: null,
                offsetHPx: null,
                wrapType: 'inline'
              });
            }
          } else if (ln === 'pict') {
            const hasImgData = Array.from(el.getElementsByTagName('*')).some(n => n.localName === 'imagedata');
            if (!hasImgData) continue;
            const shapeEl = Array.from(el.getElementsByTagName('*')).find(n => n.localName === 'shape');
            const st = shapeEl ? (shapeEl.getAttribute('style') || '') : '';
            const posMatch = st.match(/mso-position-horizontal\s*:\s*([a-z]+)/i);
            const relMatch = st.match(/mso-position-horizontal-relative\s*:\s*([a-z]+)/i);
            const mlMatch = st.match(/margin-left\s*:\s*([-0-9.]+)\s*(pt|px|in|cm|mm)/i);
            let offsetHPx = null;
            if (mlMatch) {
              const v = parseFloat(mlMatch[1]);
              const u = mlMatch[2].toLowerCase();
              if (Number.isFinite(v)) {
                offsetHPx = u === 'pt' ? (v * 96) / 72
                  : u === 'in' ? v * 96
                  : u === 'cm' ? (v * 96) / 2.54
                  : u === 'mm' ? (v * 96) / 25.4
                  : v;
              }
            }
            model.drawings.push({
              kind: posMatch ? 'anchor' : 'inline',
              wPx: 0,
              hPx: 0,
              inTable,
              inTextbox,
              paraAlign,
              relH: relMatch ? relMatch[1].toLowerCase() : 'column',
              alignH: posMatch ? posMatch[1].toLowerCase() : null,
              offsetHPx,
              wrapType: 'none'
            });
          }
        }
      }
    } catch (e) {
      console.warn('[Convertools DOCX v5] Pembacaan XML tambahan dilewati:', e);
    }

    return model;
  }

  function getDirectDomTableRows(tblEl) {
    const rows = [];
    Array.from(tblEl.children).forEach(ch => {
      const tag = (ch.tagName || '').toLowerCase();
      if (tag === 'tr') rows.push(ch);
      else if (tag === 'thead' || tag === 'tbody' || tag === 'tfoot') {
        Array.from(ch.children).forEach(sub => {
          if ((sub.tagName || '').toLowerCase() === 'tr') rows.push(sub);
        });
      }
    });
    return rows;
  }

  function getDirectDomRowCells(trEl) {
    return Array.from(trEl.children).filter(c => {
      const tag = (c.tagName || '').toLowerCase();
      return tag === 'td' || tag === 'th';
    });
  }

  function getCellDomParagraphs(tdEl) {
    const paras = [];
    const walk = (node) => {
      Array.from(node.children).forEach(ch => {
        const tag = (ch.tagName || '').toLowerCase();
        if (tag === 'table') return;
        if (tag === 'p' || tag === 'li') {
          paras.push(ch);
          return;
        }
        walk(ch);
      });
    };
    walk(tdEl);
    return paras;
  }

  function matchXmlRowSlice(domRows, xmlTable, startOffset) {
    if (!xmlTable || !domRows.length) return -1;
    if (startOffset + domRows.length > xmlTable.rows.length) return -1;
    const domTexts = domRows.map(r => normDocxText(r.textContent));
    // Cocokkan teks baris non-kosong dari startOffset
    let checks = 0;
    let matches = 0;
    for (let i = 0; i < domRows.length; i++) {
      const dt = domTexts[i];
      const xt = xmlTable.rows[startOffset + i].text;
      if (!dt && !xt) continue;
      checks++;
      if (dt === xt || (dt.length >= 6 && xt.includes(dt.slice(0, 12))) || (xt.length >= 6 && dt.includes(xt.slice(0, 12)))) {
        matches++;
      }
    }
    if (checks === 0 || matches / checks >= 0.6) return startOffset;
    return -1;
  }

  function applyXmlAlignmentToDomTable(domTbl, xmlTbl, rowOffset, rowCount, iframeWin, stats) {
    // Putuskan pewarisan text-align: center/right dari <table> (bug klasik w:tblPr/w:jc="center" di docx-preview)
    const tblCs = iframeWin.getComputedStyle(domTbl);
    const tblInlineAlign = (domTbl.style.textAlign || '').toLowerCase();
    const tblComputedAlign = (tblCs.textAlign || '').toLowerCase();

    if (xmlTbl.tblJc === 'center' && tblCs.position !== 'absolute' && tblCs.position !== 'fixed') {
      const curML = domTbl.style.marginLeft;
      const curMR = domTbl.style.marginRight;
      if (!curML && !curMR) {
        domTbl.style.setProperty('margin-left', 'auto');
        domTbl.style.setProperty('margin-right', 'auto');
      }
    } else if (xmlTbl.tblJc === 'right' && tblCs.position !== 'absolute' && tblCs.position !== 'fixed') {
      if (!domTbl.style.marginLeft) {
        domTbl.style.setProperty('margin-left', 'auto');
        domTbl.style.setProperty('margin-right', '0px');
      }
    }

    if (['center', 'right', 'end', 'justify'].includes(tblInlineAlign) ||
        ['center', 'right', 'end', 'justify'].includes(tblComputedAlign)) {
      domTbl.style.setProperty('text-align', 'left', 'important');
    }

    const domRows = getDirectDomTableRows(domTbl);
    for (let r = 0; r < rowCount; r++) {
      const domTr = domRows[r];
      const xmlTr = xmlTbl.rows[rowOffset + r];
      if (!domTr || !xmlTr) continue;

      const domCells = getDirectDomRowCells(domTr);
      const cellCount = Math.min(domCells.length, xmlTr.cells.length);
      for (let c = 0; c < cellCount; c++) {
        const domTd = domCells[c];
        const xmlTd = xmlTr.cells[c];
        const domParas = getCellDomParagraphs(domTd);
        const xmlParas = xmlTd.paras;

        const firstNonEmpty = xmlParas.find(p => p.text.length > 0) || xmlParas[0];
        const cellDefaultAlign = firstNonEmpty ? firstNonEmpty.align : 'left';
        domTd.style.setProperty('text-align', cellDefaultAlign, 'important');
        stats.cells += 1;

        if (domParas.length > 0 && xmlParas.length > 0) {
          if (domParas.length === xmlParas.length) {
            for (let p = 0; p < domParas.length; p++) {
              domParas[p].style.setProperty('text-align', xmlParas[p].align, 'important');
              stats.tableParas += 1;
            }
          } else {
            // Cocokkan berdasarkan teks terlebih dulu; jika tak ketemu pakai align default sel
            let pCursor = 0;
            domParas.forEach(dp => {
              const dt = normDocxText(dp.textContent);
              let matched = null;
              if (dt) {
                for (let k = pCursor; k < xmlParas.length; k++) {
                  if (xmlParas[k].text === dt) {
                    matched = xmlParas[k];
                    pCursor = k + 1;
                    break;
                  }
                }
              }
              dp.style.setProperty('text-align', matched ? matched.align : cellDefaultAlign, 'important');
              stats.tableParas += 1;
            });
          }
        }

        // Tangani tabel bersarang (nested table) di dalam sel
        if (xmlTd.nestedTables && xmlTd.nestedTables.length) {
          const domNested = Array.from(domTd.querySelectorAll('table')).filter(nt => nt.parentElement.closest('table') === domTbl);
          const nCount = Math.min(domNested.length, xmlTd.nestedTables.length);
          for (let nt = 0; nt < nCount; nt++) {
            const nr = getDirectDomTableRows(domNested[nt]);
            applyXmlAlignmentToDomTable(
              domNested[nt],
              xmlTd.nestedTables[nt],
              0,
              Math.min(nr.length, xmlTd.nestedTables[nt].rows.length),
              iframeWin,
              stats
            );
          }
        }
      }
    }
  }

  // Terapkan pemetaan font Word (termasuk Aptos/Calibri/Carlito) dan pulihkan alignment tabel + paragraf asli XML
  function applyDocxXmlFormatting(iframeDoc, iframeWin, pageEls, model) {
    const stats = {
      defaultFont: model.docDefaultFont,
      defaultFontSizePt: model.docDefaultFontSizePt,
      remapTimesToFont: null,
      tablesMatched: 0,
      cells: 0,
      tableParas: 0,
      bodyParasMatched: 0
    };

    const isSansDoc = !!(model.docDefaultFont && SANS_FONT_RE.test(model.docDefaultFont));
    const remapTimesToFont = (isSansDoc && !model.explicitTimesNewRomanUsed)
      ? model.docDefaultFont
      : null;
    stats.remapTimesToFont = remapTimesToFont;

    // 1. Patch font-family di semua <style> dan atribut inline [style]
    iframeDoc.querySelectorAll('style').forEach(st => {
      if (!st.textContent) return;
      if (/(font-family|--docx-[a-z0-9_-]*font)/i.test(st.textContent)) {
        st.textContent = patchFontDeclarationsInCss(st.textContent, remapTimesToFont);
      }
    });
    iframeDoc.querySelectorAll('[style]').forEach(el => {
      const raw = el.getAttribute('style');
      if (!raw) return;
      if (/(font-family|--docx-[a-z0-9_-]*font)/i.test(raw)) {
        el.setAttribute('style', patchFontDeclarationsInCss(raw, remapTimesToFont));
      }
    });

    // Terapkan font dasar hasil XML ke body/mount agar tidak jatuh ke Times New Roman bawaan browser
    if (model.docDefaultFont) {
      const baseFontCss = rewriteFontFamilyValue(model.docDefaultFont, remapTimesToFont);
      iframeDoc.body.style.fontFamily = baseFontCss;
      const mount = iframeDoc.getElementById('docx-mount');
      if (mount) mount.style.fontFamily = baseFontCss;
      pageEls.forEach(sec => {
        const curFF = iframeWin.getComputedStyle(sec).fontFamily || '';
        if (isSansDoc && (!curFF || (/times new roman/i.test(curFF) && !model.explicitTimesNewRomanUsed))) {
          sec.style.fontFamily = baseFontCss;
        }
        // Jika docx-preview menjatuhkan ukuran font default ke 12pt (16px) bawaan browser padahal XML berbeda
        if (model.docDefaultFontSizePt && Math.abs(model.docDefaultFontSizePt - 12) >= 0.4) {
          const curFsPx = parseFloat(iframeWin.getComputedStyle(sec).fontSize) || 0;
          if (Math.abs(curFsPx - 16) <= 0.3) {
            sec.style.fontSize = `${model.docDefaultFontSizePt}pt`;
          }
        }
      });
    }

    // 2. Pulihkan alignment seluruh tabel body (di luar <header>/<footer>) secara aman lintas page break
    const domTables = [];
    pageEls.forEach(sec => {
      Array.from(sec.querySelectorAll('table')).forEach(tbl => {
        if (tbl.closest('header') || tbl.closest('footer')) return;
        if (tbl.parentElement && tbl.parentElement.closest('table')) return;
        domTables.push(tbl);
      });
    });

    let tblCursor = 0;
    let rowOffset = 0;
    domTables.forEach(domTbl => {
      const domRows = getDirectDomTableRows(domTbl);
      if (!domRows.length) return;

      // Selalu putuskan pewarisan text-align center dari <table> body meskipun pencocokan XML terlewat
      const tblCs = iframeWin.getComputedStyle(domTbl);
      if (['center', 'right', 'end', 'justify'].includes((tblCs.textAlign || '').toLowerCase())) {
        if (tblCs.textAlign === 'center' && tblCs.position !== 'absolute' && !domTbl.style.marginLeft && !domTbl.style.marginRight) {
          domTbl.style.setProperty('margin-left', 'auto');
          domTbl.style.setProperty('margin-right', 'auto');
        }
        domTbl.style.setProperty('text-align', 'left', 'important');
      }

      let matchedIdx = -1;
      let matchedOff = 0;
      for (let t = tblCursor; t < model.tables.length; t++) {
        const startOff = (t === tblCursor) ? rowOffset : 0;
        const hit = matchXmlRowSlice(domRows, model.tables[t], startOff);
        if (hit !== -1) {
          matchedIdx = t;
          matchedOff = hit;
          break;
        }
      }

      if (matchedIdx !== -1) {
        const xmlTbl = model.tables[matchedIdx];
        applyXmlAlignmentToDomTable(domTbl, xmlTbl, matchedOff, domRows.length, iframeWin, stats);
        stats.tablesMatched += 1;
        tblCursor = matchedIdx;
        rowOffset = matchedOff + domRows.length;
        if (rowOffset >= xmlTbl.rows.length) {
          tblCursor = matchedIdx + 1;
          rowOffset = 0;
        }
      }
    });

    // 3. Pulihkan alignment paragraf body (di luar <table>, <header>, <footer>) berdasarkan pencocokan teks
    const domBodyParas = [];
    pageEls.forEach(sec => {
      Array.from(sec.querySelectorAll('p, li')).forEach(el => {
        if (el.closest('table') || el.closest('header') || el.closest('footer')) return;
        const t = normDocxText(el.textContent);
        if (t) domBodyParas.push({ el, text: t });
      });
    });

    let pIdx = 0;
    domBodyParas.forEach(({ el, text }) => {
      for (let k = pIdx; k < Math.min(model.bodyParas.length, pIdx + 8); k++) {
        const xp = model.bodyParas[k];
        if (xp.text === text || (text.length >= 12 && xp.text.startsWith(text)) || (xp.text.length >= 12 && text.startsWith(xp.text))) {
          el.style.setProperty('text-align', xp.align, 'important');
          stats.bodyParasMatched += 1;
          if (xp.text === text) pIdx = k + 1;
          break;
        }
      }
    });

    return stats;
  }

  function hasSiblingContentCell(cell, iframeWin) {
    const row = cell && cell.parentElement;
    if (!row) return false;
    const cells = Array.from(row.children).filter(c => c !== cell);
    for (const other of cells) {
      const cs = iframeWin.getComputedStyle(other);
      if (cs.display === 'none' || cs.visibility === 'hidden') continue;
      const rect = other.getBoundingClientRect();
      if (rect.width <= 4) continue;
      const hasMedia = !!other.querySelector('img, svg image, canvas');
      const txtLen = (other.textContent || '').replace(/\u00a0/g, ' ').trim().length;
      if (hasMedia || txtLen > 0) return true;
    }
    return false;
  }

  function findNextVisibleBlockAfter(blockEl, stopRoot, iframeWin) {
    let cur = blockEl;
    while (cur && cur !== stopRoot) {
      let sib = cur.nextElementSibling;
      while (sib) {
        const cs = iframeWin.getComputedStyle(sib);
        if (cs.display !== 'none' && cs.visibility !== 'hidden') {
          const hasImg = !!sib.querySelector('img, svg image');
          const textLen = (sib.textContent || '').replace(/\u00a0/g, ' ').trim().length;
          const rect = sib.getBoundingClientRect();
          if ((hasImg || textLen > 0) && rect.height > 0.5) {
            if ((sib.tagName || '').toLowerCase() === 'article' && sib.children.length > 0) {
              const firstChild = Array.from(sib.children).find(ch => {
                const ccs = iframeWin.getComputedStyle(ch);
                if (ccs.display === 'none' || ccs.visibility === 'hidden') return false;
                const t = (ch.textContent || '').replace(/\u00a0/g, ' ').trim().length;
                return (t > 0 || !!ch.querySelector('img, svg image')) && ch.getBoundingClientRect().height > 0.5;
              });
              if (firstChild) return firstChild;
            }
            return sib;
          }
        }
        sib = sib.nextElementSibling;
      }
      cur = cur.parentElement;
    }
    return null;
  }

  // Geser elemen secara horizontal ke targetLeft relatif terhadap halaman (section.docx)
  // dengan pengukuran delta aktual (zeroLeft) agar kebal terhadap text-align, margin, & indent
  function shiftElementToPageLeft(targetEl, measureEl, sec, targetLeft, iframeWin) {
    const tCs = iframeWin.getComputedStyle(targetEl);
    const isAbs = tCs.position === 'absolute' || tCs.position === 'fixed';

    if (isAbs) {
      targetEl.style.setProperty('right', 'auto', 'important');
      targetEl.style.setProperty('left', '0px', 'important');
    } else {
      targetEl.style.setProperty('position', 'relative', 'important');
      targetEl.style.setProperty('right', 'auto', 'important');
      targetEl.style.setProperty('left', '0px', 'important');
    }

    const secLeftNow = sec.getBoundingClientRect().left;
    const zeroLeft = measureEl.getBoundingClientRect().left;
    const exactLeft = (secLeftNow + targetLeft) - zeroLeft;
    targetEl.style.setProperty('left', `${exactLeft.toFixed(2)}px`, 'important');

    // Koreksi sisa sub-piksel jika ada transform atau aturan flex
    const checkErr = (sec.getBoundingClientRect().left + targetLeft) - measureEl.getBoundingClientRect().left;
    if (Math.abs(checkErr) > 0.5) {
      targetEl.style.setProperty('left', `${(exactLeft + checkErr).toFixed(2)}px`, 'important');
    }
  }

  // Rapikan margin horizontal (simetris di tengah halaman), skala aman, jarak atas,
  // & jarak bawah kop surat berbasis gambar/SVG di seluruh posisi (header, article, floating/wp:anchor)
  function normalizeKopSuratMargins(iframeDoc, iframeWin, pageEls, sectionMargins) {
    const stats = { found: 0, adjusted: 0, details: [] };

    pageEls.forEach((sec, pageIdx) => {
      if (!sec || !sec.getBoundingClientRect) return;
      const secRectInit = sec.getBoundingClientRect();
      if (secRectInit.width < 200) return;

      const secCs = iframeWin.getComputedStyle(sec);
      const padL = parseFloat(secCs.paddingLeft) || 0;
      const padR = parseFloat(secCs.paddingRight) || 0;
      const curPadTop = parseFloat(secCs.paddingTop) || 0;
      const contentW = Math.max(100, secRectInit.width - padL - padR);
      const xmlMargins = (sectionMargins && sectionMargins.length)
        ? sectionMargins[Math.min(pageIdx, sectionMargins.length - 1)]
        : null;

      // 1. Pindai langsung seluruh <img> dan <svg> (berisi <image>) di area atas halaman
      //    tanpa terkunci pada firstBlock / textContent.length <= 20 / wrapper height === 0
      const rawEls = Array.from(sec.querySelectorAll('img, svg'));
      const candidates = [];

      rawEls.forEach(el => {
        if (el.closest('footer')) return;
        const tag = (el.tagName || '').toLowerCase();
        if (tag === 'svg' && !el.querySelector('image')) return;

        const cs = iframeWin.getComputedStyle(el);
        if (cs.display === 'none' || cs.visibility === 'hidden') return;

        const r = el.getBoundingClientRect();
        if (r.width <= 10 || r.height <= 10) return;

        const inHeader = !!el.closest('header');
        // Hindari diagram/bagan di bagian atas halaman isi (hal. 2+) dianggap sebagai kop surat
        if (!inHeader && pageIdx > 0) return;
        const topFromSec = r.top - secRectInit.top;
        const maxTop = Math.min(340, secRectInit.height * 0.32);
        if (topFromSec < -80 || topFromSec > maxTop) return;

        const isWide = r.width >= secRectInit.width * 0.50 || r.width >= contentW * 0.62;
        if (!isWide) return;

        const aspect = r.height > 0 ? r.width / r.height : 0;
        if (inHeader) {
          if (r.height < 16 || r.height > secRectInit.height * 0.30) return;
        } else {
          if (r.height < 20 || r.height > 260 || aspect < 1.8) return;
        }

        // Lewati logo di dalam tabel multi-kolom hanya jika ada sel tetangga yang benar-benar berisi konten
        const parentCell = el.closest('td, th');
        if (parentCell && hasSiblingContentCell(parentCell, iframeWin)) return;

        candidates.push({
          el,
          inHeader,
          headerEl: el.closest('header'),
          parentCell,
          topFromSec,
          width: r.width
        });
      });

      if (!candidates.length) return;

      // Urutkan dari paling atas, lalu ambil kop paling atas (atau semua banner dalam header yang sama)
      candidates.sort((a, b) => a.topFromSec - b.topFromSec || b.width - a.width);
      const primary = candidates[0];
      const selected = candidates.filter(c =>
        c === primary ||
        (primary.inHeader && c.inHeader && c.headerEl === primary.headerEl)
      );

      stats.found += selected.length;

      // Margin aman minimum dari tepi kertas (~8mm pada A4, atau setengah margin dokumen bila sempit)
      const minEdgePx = Math.min(30, Math.max(12, Math.min(padL, padR) * 0.5));
      const maxAllowedW = Math.max(100, secRectInit.width - minEdgePx * 2);

      selected.forEach(({ el, inHeader, headerEl, parentCell }) => {
        // Buka pembatas overflow: hidden / clip di seluruh elemen pembungkus hingga section.docx
        let anc = el.parentElement;
        while (anc && anc !== sec) {
          const ancCs = iframeWin.getComputedStyle(anc);
          if (['hidden', 'clip', 'auto', 'scroll'].includes(ancCs.overflowX) ||
              ['hidden', 'clip'].includes(ancCs.overflow)) {
            anc.style.setProperty('overflow', 'visible', 'important');
            anc.style.setProperty('overflow-x', 'visible', 'important');
          }
          anc = anc.parentElement;
        }

        el.style.setProperty('max-width', 'none', 'important');

        // Tentukan elemen yang digeser: tabel 1-kolom bersih jika lebarnya membungkus gambar, selain itu el langsung
        const singleTable = parentCell ? parentCell.closest('table') : null;
        const singleTableText = singleTable ? (singleTable.textContent || '').replace(/\u00a0/g, ' ').trim() : '';
        const singleTableClean = !!(singleTable && singleTableText.length <= 25 && !hasSiblingContentCell(parentCell, iframeWin));

        let imgRect = el.getBoundingClientRect();
        let didAdjust = false;

        // Langkah A: Skalakan proporsional hanya bila gambar melebihi batas aman lebar kertas
        if (imgRect.width > maxAllowedW) {
          const aspectRatio = imgRect.width > 0 ? imgRect.height / imgRect.width : 0;
          el.style.setProperty('width', `${maxAllowedW.toFixed(2)}px`, 'important');
          if (aspectRatio > 0) {
            el.style.setProperty('height', `${(maxAllowedW * aspectRatio).toFixed(2)}px`, 'important');
          } else {
            el.style.setProperty('height', 'auto', 'important');
          }
          if (singleTableClean) {
            singleTable.style.setProperty('width', 'auto', 'important');
            singleTable.style.setProperty('max-width', 'none', 'important');
          }
          imgRect = el.getBoundingClientRect();
          didAdjust = true;
        }

        // Langkah B: Pusatkan simetris terhadap lebar halaman penuh (margin kiri = margin kanan)
        const secRect = sec.getBoundingClientRect();
        const leftFromPage = imgRect.left - secRect.left;
        const rightFromPage = secRect.right - imgRect.right;
        const overflowsContent = imgRect.width > contentW + 2;
        const overflowsPageMargin = leftFromPage < minEdgePx - 1 || rightFromPage < minEdgePx - 1;
        const unbalanced = Math.abs(leftFromPage - rightFromPage) > 2;

        const tableRect = singleTableClean ? singleTable.getBoundingClientRect() : null;
        const targetEl = (singleTableClean && tableRect && tableRect.width >= imgRect.width - 8 && tableRect.width <= imgRect.width + 24)
          ? singleTable
          : el;

        if (overflowsContent || overflowsPageMargin || unbalanced) {
          const targetLeft = (secRect.width - imgRect.width) / 2;
          shiftElementToPageLeft(targetEl, el, sec, targetLeft, iframeWin);
          didAdjust = true;
        }

        // Langkah C: Rapikan jarak atas (header distance Word) agar kop tidak terlalu turun
        const secRectV = sec.getBoundingClientRect();
        const imgRectV = el.getBoundingClientRect();
        const imgTopFromSec = imgRectV.top - secRectV.top;
        const latestPadTop = parseFloat(iframeWin.getComputedStyle(sec).paddingTop) || 0;
        const hasXmlHeader = xmlMargins && Number.isFinite(xmlMargins.header) && xmlMargins.header > 0;
        const elCs = iframeWin.getComputedStyle(el);
        let absWrapper = null;
        if (!inHeader) {
          let curNode = el;
          while (curNode && curNode !== sec) {
            const ccs = iframeWin.getComputedStyle(curNode);
            if (ccs.position === 'absolute' || ccs.position === 'fixed') {
              absWrapper = curNode;
              break;
            }
            curNode = curNode.parentElement;
          }
        }
        const isElAbs = !!absWrapper;

        if (inHeader && headerEl) {
          const targetTop = hasXmlHeader
            ? Math.min(latestPadTop, Math.max(20, xmlMargins.header))
            : Math.min(latestPadTop, 40); // fallback ~10.6mm

          const hdrCs = iframeWin.getComputedStyle(headerEl);
          if (hdrCs.position === 'absolute' || hdrCs.position === 'fixed') {
            const shiftY = targetTop - imgTopFromSec;
            if (Math.abs(shiftY) > 4) {
              const curTop = parseFloat(hdrCs.top) || 0;
              headerEl.style.setProperty('top', `${Math.max(12, curTop + shiftY).toFixed(2)}px`, 'important');
              didAdjust = true;
            }
          } else if (imgTopFromSec - targetTop > 4) {
            const beforeH = sec.offsetHeight;
            const deltaY = imgTopFromSec - targetTop;
            const reducePad = Math.min(Math.max(0, latestPadTop - 12), deltaY);
            if (reducePad > 1) {
              sec.style.setProperty('padding-top', `${(latestPadTop - reducePad).toFixed(2)}px`, 'important');
              if (sec.offsetHeight < beforeH - 0.5) {
                const curMinH = parseFloat(iframeWin.getComputedStyle(sec).minHeight) || 0;
                sec.style.setProperty('min-height', `${(curMinH + (beforeH - sec.offsetHeight)).toFixed(2)}px`, 'important');
              }
              didAdjust = true;
            }
            const remainingY = (el.getBoundingClientRect().top - sec.getBoundingClientRect().top) - targetTop;
            if (remainingY > 4) {
              const curHdrMT = parseFloat(hdrCs.marginTop) || 0;
              const pullUp = Math.min(remainingY, 60);
              headerEl.style.setProperty('margin-top', `${(curHdrMT - pullUp).toFixed(2)}px`, 'important');
              didAdjust = true;
            }
          }
        } else if (!inHeader && latestPadTop > 48 && imgTopFromSec > 46) {
          const targetTop = hasXmlHeader && xmlMargins.header < latestPadTop
            ? Math.max(24, xmlMargins.header)
            : Math.min(latestPadTop, 40);

          if (isElAbs && absWrapper) {
            // Untuk gambar mengambang (wp:anchor), geser wrapper/gambar langsung tanpa menarik teks menabraknya
            const wrapCs = iframeWin.getComputedStyle(absWrapper);
            const shiftY = targetTop - imgTopFromSec;
            if (shiftY < -4) {
              const curTop = parseFloat(wrapCs.top) || 0;
              absWrapper.style.setProperty('bottom', 'auto', 'important');
              absWrapper.style.setProperty('top', `${(curTop + shiftY).toFixed(2)}px`, 'important');
              didAdjust = true;
            }
          } else {
            const reducePad = Math.min(Math.max(0, latestPadTop - targetTop), imgTopFromSec - targetTop);
            if (reducePad > 4) {
              const beforeH = sec.offsetHeight;
              sec.style.setProperty('padding-top', `${(latestPadTop - reducePad).toFixed(2)}px`, 'important');
              if (sec.offsetHeight < beforeH - 0.5) {
                const curMinH = parseFloat(iframeWin.getComputedStyle(sec).minHeight) || 0;
                sec.style.setProperty('min-height', `${(curMinH + (beforeH - sec.offsetHeight)).toFixed(2)}px`, 'important');
              }
              didAdjust = true;
            }
          }
        }

        // Langkah D: Pastikan ada jarak napas tipis (>= 8px) antara tepi bawah kop dan blok judul isi di bawahnya
        const blockContainer = el.closest('table, p, figure, div');
        const refBlock = (inHeader && headerEl) ? headerEl : (blockContainer || el);
        const refText = (!inHeader && blockContainer)
          ? (blockContainer.textContent || '').replace(/\u00a0/g, ' ').trim()
          : '';
        const nextEl = findNextVisibleBlockAfter(refBlock, sec, iframeWin);

        if (refText.length > 0 && !inHeader) {
          // Kop gambar berada dalam paragraf yang sama dengan judul teks -> beri jarak bawah pada gambar
          const curImgMB = parseFloat(iframeWin.getComputedStyle(el).marginBottom) || 0;
          if (curImgMB < 8 && !isElAbs) {
            el.style.setProperty('margin-bottom', '10px', 'important');
            didAdjust = true;
          }
        } else if (nextEl) {
          const kopBottom = el.getBoundingClientRect().bottom;
          const nextTop = nextEl.getBoundingClientRect().top;
          const gap = nextTop - kopBottom;
          if (gap < 8) {
            const extra = Math.ceil(10 - gap);
            const refCs = iframeWin.getComputedStyle(refBlock);
            if (isElAbs || (inHeader && headerEl && (refCs.position === 'absolute' || refCs.position === 'fixed'))) {
              const curNextMT = parseFloat(iframeWin.getComputedStyle(nextEl).marginTop) || 0;
              nextEl.style.setProperty('margin-top', `${(curNextMT + extra).toFixed(2)}px`, 'important');
            } else {
              const curMB = parseFloat(refCs.marginBottom) || 0;
              refBlock.style.setProperty('margin-bottom', `${(curMB + extra).toFixed(2)}px`, 'important');
            }
            didAdjust = true;
          }
        }

        if (didAdjust) {
          el.setAttribute('data-kop-centered', '1');
          stats.adjusted += 1;
        }
        const afterRect = el.getBoundingClientRect();
        const afterSec = sec.getBoundingClientRect();
        stats.details.push({
          page: pageIdx + 1,
          inHeader,
          tag: el.tagName.toLowerCase(),
          pos: elCs.position,
          leftMm: +(((afterRect.left - afterSec.left) / 96) * 25.4).toFixed(1),
          rightMm: +(((afterSec.right - afterRect.right) / 96) * 25.4).toFixed(1),
          topMm: +(((afterRect.top - afterSec.top) / 96) * 25.4).toFixed(1),
          widthMm: +((afterRect.width / 96) * 25.4).toFixed(1)
        });
      });
    });

    return stats;
  }

  // Sinkronkan posisi & perataan seluruh gambar/logo body dengan XML Word asli (wp:inline, wp:anchor, w:pict)
  function applyDocxImagePositionsFromXml(iframeDoc, iframeWin, pageEls, drawings) {
    const stats = { xmlCount: drawings ? drawings.length : 0, domCount: 0, matched: 0, adjusted: 0 };
    if (!drawings || !drawings.length || !pageEls || !pageEls.length) return stats;

    // Kumpulkan semua elemen gambar di body (di luar header, footer, & kop surat yang sudah ditangani)
    const domImgs = [];
    pageEls.forEach(sec => {
      Array.from(sec.querySelectorAll('img, svg')).forEach(el => {
        if (el.closest('header') || el.closest('footer')) return;
        const tag = (el.tagName || '').toLowerCase();
        if (tag === 'svg' && !el.querySelector('image')) return;
        if (el.getAttribute('data-kop-centered') === '1') return;
        const cs = iframeWin.getComputedStyle(el);
        if (cs.display === 'none' || cs.visibility === 'hidden') return;
        const r = el.getBoundingClientRect();
        if (r.width <= 6 || r.height <= 6) return;
        domImgs.push({ el, sec, rect: r });
      });
    });
    stats.domCount = domImgs.length;
    if (!domImgs.length) return stats;

    const sizesRoughlyMatch = (domRect, xmlItem) => {
      if (!xmlItem.wPx || !xmlItem.hPx) return true;
      const rW = domRect.width / xmlItem.wPx;
      const rH = domRect.height / xmlItem.hPx;
      return rW >= 0.45 && rW <= 2.2 && rH >= 0.45 && rH <= 2.2;
    };

    let xmlCursor = 0;
    for (let d = 0; d < domImgs.length && xmlCursor < drawings.length; d++) {
      const { el, sec } = domImgs[d];
      const inDomTable = !!el.closest('table');

      let hitIdx = -1;
      for (let k = xmlCursor; k < Math.min(drawings.length, xmlCursor + 4); k++) {
        if (drawings[k].inTable === inDomTable && sizesRoughlyMatch(domImgs[d].rect, drawings[k])) {
          hitIdx = k;
          break;
        }
      }
      if (hitIdx === -1) {
        for (let k = xmlCursor; k < Math.min(drawings.length, xmlCursor + 3); k++) {
          if (sizesRoughlyMatch(domImgs[d].rect, drawings[k])) {
            hitIdx = k;
            break;
          }
        }
      }
      if (hitIdx === -1) continue;

      const item = drawings[hitIdx];
      xmlCursor = hitIdx + 1;
      stats.matched++;

      const pEl = el.closest('p');
      const secRect = sec.getBoundingClientRect();
      if (secRect.width < 120) continue;

      // Kasus 1: Gambar inline (mengikuti alignment paragraf Word: center / right / left)
      const isImageOnlyParaInline = !!(pEl && normDocxText(pEl.textContent) === '');
      const isEarlyCoverLogo = pageEls.indexOf(sec) <= 1 && isImageOnlyParaInline && !item.inTable;
      if (item.kind === 'inline' || item.inTextbox || (isEarlyCoverLogo && item.paraAlign === 'center')) {
        if (pEl && item.paraAlign) {
          const curAlign = (iframeWin.getComputedStyle(pEl).textAlign || '').toLowerCase();
          if (curAlign !== item.paraAlign) {
            pEl.style.setProperty('text-align', item.paraAlign, 'important');
            stats.adjusted++;
          }
          if (isImageOnlyParaInline && (item.paraAlign === 'center' || item.paraAlign === 'right')) {
            const curIndent = parseFloat(iframeWin.getComputedStyle(pEl).textIndent) || 0;
            if (Math.abs(curIndent) > 1) {
              pEl.style.setProperty('text-indent', '0px', 'important');
              stats.adjusted++;
            }
            pEl.style.setProperty('margin-left', '0px', 'important');
            pEl.style.setProperty('margin-right', '0px', 'important');
          }
          // Pastikan logo cover atau gambar display:block rata tengah berada di tengah halaman
          const elCs = iframeWin.getComputedStyle(el);
          if (item.paraAlign === 'center' && (elCs.display === 'block' || isEarlyCoverLogo)) {
            el.style.setProperty('display', 'block', 'important');
            el.style.setProperty('float', 'none', 'important');
            el.style.setProperty('position', 'static', 'important');
            el.style.setProperty('left', 'auto', 'important');
            el.style.setProperty('right', 'auto', 'important');
            el.style.setProperty('margin-left', 'auto', 'important');
            el.style.setProperty('margin-right', 'auto', 'important');
            stats.adjusted++;
          } else if (item.paraAlign === 'right' && elCs.display === 'block') {
            el.style.setProperty('margin-left', 'auto', 'important');
            el.style.setProperty('margin-right', '0px', 'important');
            stats.adjusted++;
          }
        }
        continue;
      }

      // Kasus 2: Gambar floating / anchored (wp:anchor dengan positionH align / posOffset)
      const secCs = iframeWin.getComputedStyle(sec);
      const padL = parseFloat(secCs.paddingLeft) || 0;
      const padR = parseFloat(secCs.paddingRight) || 0;
      const contentW = Math.max(80, secRect.width - padL - padR);

      let refLeft = padL;
      let refWidth = contentW;
      if (item.relH === 'page') {
        refLeft = 0;
        refWidth = secRect.width;
      } else {
        const td = el.closest('td, th');
        if (td) {
          const tdRect = td.getBoundingClientRect();
          const tdCs = iframeWin.getComputedStyle(td);
          const tdPL = parseFloat(tdCs.paddingLeft) || 0;
          const tdPR = parseFloat(tdCs.paddingRight) || 0;
          refLeft = (tdRect.left - secRect.left) + tdPL;
          refWidth = Math.max(40, tdRect.width - tdPL - tdPR);
        }
      }

      // Cari wrapper posisi/float milik drawing di dalam paragraf
      let targetEl = el;
      let anc = el.parentElement;
      while (anc && anc !== sec && anc !== pEl) {
        const tag = (anc.tagName || '').toLowerCase();
        if (tag === 'article' || tag === 'td' || tag === 'th' || tag === 'table' || tag === 'tr') break;
        const aCs = iframeWin.getComputedStyle(anc);
        if (aCs.position === 'absolute' || aCs.position === 'fixed' || aCs.position === 'relative' ||
            aCs.float === 'left' || aCs.float === 'right') {
          targetEl = anc;
        }
        anc = anc.parentElement;
      }

      const imgRect = el.getBoundingClientRect();
      let targetLeft = null;
      const isCoverCentered = pageEls.indexOf(sec) <= 1 && item.paraAlign === 'center' && !item.inTable;
      if (item.alignH === 'center' || isCoverCentered) {
        targetLeft = (secRect.width - imgRect.width) / 2;
      } else if (item.alignH === 'right') {
        targetLeft = refLeft + refWidth - imgRect.width;
      } else if (item.alignH === 'left') {
        targetLeft = refLeft;
      } else if (item.offsetHPx !== null && Number.isFinite(item.offsetHPx)) {
        targetLeft = refLeft + item.offsetHPx;
      } else if (item.paraAlign === 'center') {
        targetLeft = refLeft + (refWidth - imgRect.width) / 2;
      } else if (item.paraAlign === 'right') {
        targetLeft = refLeft + refWidth - imgRect.width;
      }

      if (targetLeft === null) continue;
      targetLeft = Math.max(0, Math.min(Math.max(0, secRect.width - imgRect.width), targetLeft));

      const currentLeft = imgRect.left - secRect.left;
      if (Math.abs(currentLeft - targetLeft) > 2) {
        const tCs = iframeWin.getComputedStyle(targetEl);
        const isImageOnlyPara = !pEl || normDocxText(pEl.textContent) === '';
        if ((tCs.float === 'left' || tCs.float === 'right') &&
            (item.alignH === 'center' || item.wrapType === 'topAndBottom' || isImageOnlyPara)) {
          targetEl.style.setProperty('float', 'none', 'important');
          targetEl.style.setProperty('display', 'block', 'important');
        }
        shiftElementToPageLeft(targetEl, el, sec, targetLeft, iframeWin);
        stats.adjusted++;
      }
    }

    return stats;
  }

  function nodeHasVisibleXmlContent(node) {
    if (!node || node.nodeType !== 1) return false;
    const stack = [node];
    while (stack.length) {
      const cur = stack.pop();
      const ln = cur.localName;
      if (ln === 'tbl' || ln === 'drawing' || ln === 'pict' || ln === 'object' || ln === 'sym' ||
          ln === 'footnoteReference' || ln === 'endnoteReference') {
        return true;
      }
      if (ln === 't') {
        if ((cur.textContent || '').trim().length > 0) return true;
        continue;
      }
      if (ln === 'pPr' || ln === 'rPr') continue;
      for (let i = cur.children.length - 1; i >= 0; i--) {
        stack.push(cur.children[i]);
      }
    }
    return false;
  }

  function isXmlPageBreakNode(node, W_NS) {
    if (!node || node.nodeType !== 1) return false;
    if (node.localName === 'lastRenderedPageBreak') return true;
    if (node.localName === 'br') {
      const t = (getWAttr(node, 'type', W_NS) || '').toLowerCase();
      return t === 'page';
    }
    return false;
  }

  function makeXmlPageBreakPara(doc, W_NS) {
    const p = doc.createElementNS(W_NS, 'w:p');
    const pPr = doc.createElementNS(W_NS, 'w:pPr');
    const sp = doc.createElementNS(W_NS, 'w:spacing');
    sp.setAttributeNS(W_NS, 'w:before', '0');
    sp.setAttributeNS(W_NS, 'w:after', '0');
    sp.setAttributeNS(W_NS, 'w:line', '20');
    sp.setAttributeNS(W_NS, 'w:lineRule', 'exact');
    pPr.appendChild(sp);
    const rPrP = doc.createElementNS(W_NS, 'w:rPr');
    const sz = doc.createElementNS(W_NS, 'w:sz');
    sz.setAttributeNS(W_NS, 'w:val', '2');
    const szCs = doc.createElementNS(W_NS, 'w:szCs');
    szCs.setAttributeNS(W_NS, 'w:val', '2');
    rPrP.appendChild(sz);
    rPrP.appendChild(szCs);
    pPr.appendChild(rPrP);
    p.appendChild(pPr);

    const r = doc.createElementNS(W_NS, 'w:r');
    const br = doc.createElementNS(W_NS, 'w:br');
    br.setAttributeNS(W_NS, 'w:type', 'page');
    r.appendChild(br);
    p.appendChild(r);
    return p;
  }

  function stripPageBreakBeforeAndSectPr(pPr, doc, W_NS, overrideToFalse, zeroFirstLine) {
    if (!pPr) {
      if (!overrideToFalse && !zeroFirstLine) return null;
      const newPPr = doc.createElementNS(W_NS, 'w:pPr');
      if (overrideToFalse) {
        const pbb = doc.createElementNS(W_NS, 'w:pageBreakBefore');
        pbb.setAttributeNS(W_NS, 'w:val', '0');
        newPPr.appendChild(pbb);
      }
      if (zeroFirstLine) {
        const ind = doc.createElementNS(W_NS, 'w:ind');
        ind.setAttributeNS(W_NS, 'w:firstLine', '0');
        newPPr.appendChild(ind);
      }
      return newPPr;
    }
    const clone = pPr.cloneNode(true);
    Array.from(clone.children).forEach(ch => {
      if (ch.localName === 'sectPr' || ch.localName === 'pageBreakBefore') {
        clone.removeChild(ch);
      }
    });
    if (overrideToFalse) {
      const pbb = doc.createElementNS(W_NS, 'w:pageBreakBefore');
      pbb.setAttributeNS(W_NS, 'w:val', '0');
      const rPrChild = getXmlChild(clone, 'rPr');
      if (rPrChild) clone.insertBefore(pbb, rPrChild);
      else clone.appendChild(pbb);
    }
    if (zeroFirstLine) {
      const ind = getXmlChild(clone, 'ind');
      if (ind) {
        ind.setAttributeNS(W_NS, 'w:firstLine', '0');
      } else {
        const newInd = doc.createElementNS(W_NS, 'w:ind');
        newInd.setAttributeNS(W_NS, 'w:firstLine', '0');
        clone.appendChild(newInd);
      }
    }
    return clone;
  }

  function formatWordNumVal(n, numFmt) {
    const v = Math.max(1, Math.floor(n));
    if (numFmt === 'lowerRoman') return formatRomanNum(v, true);
    if (numFmt === 'upperRoman') return formatRomanNum(v, false);
    if (numFmt === 'lowerLetter') return String.fromCharCode(96 + ((v - 1) % 26) + 1);
    if (numFmt === 'upperLetter') return String.fromCharCode(64 + ((v - 1) % 26) + 1);
    return String(v);
  }

  // Pra-proses XML .docx (di salinan memori):
  // 1) Unwrap <w:fldSimple> agar nilai cache SEQ/STYLEREF (Gambar 2.1, Tabel 4.1, Lampiran 1-3) tampil utuh
  // 2) Materialisasi penomoran otomatis dari styles.xml + numbering.xml (BAB 1-5, 1.1-5.2, 1.4.1, dst.)
  // 3) Normalisasi sectPr (nextPage), pageBreakBefore, br[page], & lastRenderedPageBreak agar halaman terpisah presisi
  async function normalizeDocxPageBreaksInBuffer(arrayBuffer) {
    const stats = {
      pageBreakBefore: 0,
      splitBr: 0,
      lastRendered: 0,
      sectBreaks: 0,
      unwrappedSdt: 0,
      unwrappedFldSimple: 0,
      materializedNums: 0
    };
    if (!window.JSZip) return { buffer: arrayBuffer, stats };

    try {
      const zip = await safeLoadZip(arrayBuffer.slice(0));
      const parser = new DOMParser();
      const serializer = new XMLSerializer();
      const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const XML_NS = 'http://www.w3.org/XML/1998/namespace';

      // 1. Peta style paragraf: pageBreakBefore & numPr dari word/styles.xml
      const stylePbbMap = new Map();
      const styleNumMap = new Map();
      const styleBasedOn = new Map();
      let defaultParaStyleId = null;
      const stylesEntry = zip.file('word/styles.xml');
      if (stylesEntry) {
        const stDoc = parser.parseFromString(await stylesEntry.async('text'), 'application/xml');
        if (!stDoc.getElementsByTagName('parsererror').length) {
          getXmlChildren(stDoc.documentElement, 'style').forEach(st => {
            if ((getWAttr(st, 'type', W_NS) || '').toLowerCase() !== 'paragraph') return;
            const id = getWAttr(st, 'styleId', W_NS);
            if (!id) return;
            if (parseBoolAttr(getWAttr(st, 'default', W_NS)) === true) defaultParaStyleId = id;
            const bo = getXmlChild(st, 'basedOn');
            if (bo) styleBasedOn.set(id, getWAttr(bo, 'val', W_NS));
            const pPr = getXmlChild(st, 'pPr');
            if (pPr) {
              const pbb = getXmlChild(pPr, 'pageBreakBefore');
              if (pbb) {
                const b = parseBoolAttr(getWAttr(pbb, 'val', W_NS));
                stylePbbMap.set(id, b !== false);
              }
              const numPr = getXmlChild(pPr, 'numPr');
              if (numPr) {
                const nidEl = getXmlChild(numPr, 'numId');
                const ilvEl = getXmlChild(numPr, 'ilvl');
                const nid = nidEl ? getWAttr(nidEl, 'val', W_NS) : null;
                const ilvl = ilvEl ? (parseInt(getWAttr(ilvEl, 'val', W_NS), 10) || 0) : 0;
                if (nid) styleNumMap.set(id, { numId: nid, ilvl });
              }
            }
          });
        }
      }

      const resolveStylePbb = (styleId) => {
        const visited = new Set();
        let cur = styleId || defaultParaStyleId;
        while (cur && !visited.has(cur)) {
          visited.add(cur);
          if (stylePbbMap.has(cur)) return stylePbbMap.get(cur);
          cur = styleBasedOn.get(cur);
        }
        return false;
      };

      const resolveStyleNum = (styleId) => {
        const visited = new Set();
        let cur = styleId;
        while (cur && !visited.has(cur)) {
          visited.add(cur);
          if (styleNumMap.has(cur)) return styleNumMap.get(cur);
          cur = styleBasedOn.get(cur);
        }
        return null;
      };

      // 1B. Baca word/numbering.xml untuk penomoran otomatis yang diwarisi dari style (mis. Heading1-4)
      const absLevels = new Map();
      const numToAbs = new Map();
      const numOverrides = new Map();
      const styleInheritedAbs = new Set();
      const numEntry = zip.file('word/numbering.xml');
      if (numEntry && styleNumMap.size > 0) {
        const numDoc = parser.parseFromString(await numEntry.async('text'), 'application/xml');
        if (!numDoc.getElementsByTagName('parsererror').length) {
          getXmlChildren(numDoc.documentElement, 'abstractNum').forEach(ab => {
            const aid = getWAttr(ab, 'abstractNumId', W_NS);
            if (!aid) return;
            const lvls = new Map();
            getXmlChildren(ab, 'lvl').forEach(lv => {
              const ilvl = parseInt(getWAttr(lv, 'ilvl', W_NS), 10);
              if (Number.isNaN(ilvl)) return;
              const stEl = getXmlChild(lv, 'start');
              const fmtEl = getXmlChild(lv, 'numFmt');
              const txtEl = getXmlChild(lv, 'lvlText');
              const suffEl = getXmlChild(lv, 'suff');
              const rPrEl = getXmlChild(lv, 'rPr');
              lvls.set(ilvl, {
                start: stEl ? (parseInt(getWAttr(stEl, 'val', W_NS), 10) || 1) : 1,
                fmt: fmtEl ? (getWAttr(fmtEl, 'val', W_NS) || 'decimal') : 'decimal',
                text: txtEl ? (getWAttr(txtEl, 'val', W_NS) || '') : '',
                suff: suffEl ? (getWAttr(suffEl, 'val', W_NS) || 'tab') : 'tab',
                rPr: rPrEl ? rPrEl.cloneNode(true) : null
              });
            });
            absLevels.set(aid, lvls);
          });
          getXmlChildren(numDoc.documentElement, 'num').forEach(num => {
            const nid = getWAttr(num, 'numId', W_NS);
            if (!nid) return;
            const abEl = getXmlChild(num, 'abstractNumId');
            const aid = abEl ? getWAttr(abEl, 'val', W_NS) : null;
            if (aid) numToAbs.set(nid, aid);
            const ovs = new Map();
            getXmlChildren(num, 'lvlOverride').forEach(ov => {
              const ilvl = parseInt(getWAttr(ov, 'ilvl', W_NS), 10);
              const soEl = getXmlChild(ov, 'startOverride');
              if (!Number.isNaN(ilvl) && soEl) {
                const sv = parseInt(getWAttr(soEl, 'val', W_NS), 10);
                if (!Number.isNaN(sv)) ovs.set(ilvl, sv);
              }
            });
            numOverrides.set(nid, ovs);
          });
          styleNumMap.forEach(({ numId }) => {
            const aid = numToAbs.get(numId);
            if (aid) styleInheritedAbs.add(aid);
          });
        }
      }

      const docEntry = zip.file('word/document.xml');
      if (!docEntry) return { buffer: arrayBuffer, stats };
      const rawXml = await docEntry.async('text');
      const doc = parser.parseFromString(rawXml, 'application/xml');
      if (doc.getElementsByTagName('parsererror').length) return { buffer: arrayBuffer, stats };

      const body = getXmlChild(doc.documentElement, 'body');
      if (!body) return { buffer: arrayBuffer, stats };

      let modified = false;

      // 2. Unwrap <w:fldSimple> di dalam body agar nilai cache SEQ/STYLEREF (Gambar 2.1, Tabel 4.1, Lampiran 1) tidak hilang
      const fldSimples = Array.from(body.getElementsByTagName('*')).filter(el => el.localName === 'fldSimple');
      fldSimples.forEach(fs => {
        const parent = fs.parentNode;
        if (!parent) return;
        const frag = doc.createDocumentFragment();
        while (fs.firstChild) frag.appendChild(fs.firstChild);
        parent.insertBefore(frag, fs);
        parent.removeChild(fs);
        stats.unwrappedFldSimple++;
        modified = true;
      });

      // 2B. Lepas pembungkus <w:sdt> tingkat body jika di dalamnya ada paragraf dengan pemisah halaman
      const hasAncestorLocal = (node, localName, stopAt) => {
        let cur = node.parentNode;
        while (cur && cur !== stopAt) {
          if (cur.nodeType === 1 && cur.localName === localName) return true;
          cur = cur.parentNode;
        }
        return false;
      };

      const containsPageBreak = (root) => {
        const nodes = root.getElementsByTagName('*');
        for (let i = 0; i < nodes.length; i++) {
          const el = nodes[i];
          if (el.localName === 'tbl' || hasAncestorLocal(el, 'tbl', root)) continue;
          if (isXmlPageBreakNode(el, W_NS)) return true;
          if (el.localName === 'pageBreakBefore' && parseBoolAttr(getWAttr(el, 'val', W_NS)) !== false) return true;
        }
        return false;
      };

      for (let pass = 0; pass < 3; pass++) {
        let unwrappedInPass = false;
        Array.from(body.children).forEach(ch => {
          if (ch.localName !== 'sdt') return;
          const sdtContent = getXmlChild(ch, 'sdtContent');
          if (!sdtContent) return;
          const hasBlockChild = Array.from(sdtContent.children).some(c =>
            c.localName === 'p' || c.localName === 'tbl' || c.localName === 'sdt'
          );
          if (!hasBlockChild || !containsPageBreak(sdtContent)) return;
          const frag = doc.createDocumentFragment();
          while (sdtContent.firstChild) frag.appendChild(sdtContent.firstChild);
          body.insertBefore(frag, ch);
          body.removeChild(ch);
          stats.unwrappedSdt++;
          modified = true;
          unwrappedInPass = true;
        });
        if (!unwrappedInPass) break;
      }

      // 2C. Materialisasi penomoran otomatis yang diwarisi dari style (mis. BAB 1-5, 1.1-5.2, 1.4.1, 3.7.1.1, 1./2./3.)
      if (styleInheritedAbs.size > 0) {
        const numCounters = new Map();
        const usedOverrides = new Set();
        const topParas = Array.from(body.children).filter(el => el.localName === 'p');

        for (const p of topParas) {
          const pPr = getXmlChild(p, 'pPr');
          const pStyleEl = getXmlChild(pPr, 'pStyle');
          const styleId = pStyleEl ? getWAttr(pStyleEl, 'val', W_NS) : null;
          const directNumPr = getXmlChild(pPr, 'numPr');

          let nid = null;
          let ilvl = 0;
          if (directNumPr) {
            const nidEl = getXmlChild(directNumPr, 'numId');
            const ilvEl = getXmlChild(directNumPr, 'ilvl');
            nid = nidEl ? getWAttr(nidEl, 'val', W_NS) : null;
            ilvl = ilvEl ? (parseInt(getWAttr(ilvEl, 'val', W_NS), 10) || 0) : 0;
            if (nid === '0') continue;
          } else {
            const inherited = resolveStyleNum(styleId);
            if (!inherited) continue;
            nid = inherited.numId;
            ilvl = inherited.ilvl;
          }

          if (!nid || nid === '0') continue;
          const aid = numToAbs.get(nid);
          if (!aid || !styleInheritedAbs.has(aid)) continue;
          const lvls = absLevels.get(aid);
          const lv = lvls && lvls.get(ilvl);
          if (!lv || lv.fmt === 'bullet' || !lv.text) continue;
          if (!extractParaTextFromXml(p)) continue;

          if (!numCounters.has(aid)) numCounters.set(aid, new Map());
          const cMap = numCounters.get(aid);
          const ovKey = `${nid}:${ilvl}`;
          const ovMap = numOverrides.get(nid);
          if (ovMap && ovMap.has(ilvl) && !usedOverrides.has(ovKey)) {
            cMap.set(ilvl, ovMap.get(ilvl));
            usedOverrides.add(ovKey);
          } else if (!cMap.has(ilvl)) {
            cMap.set(ilvl, lv.start);
          } else {
            cMap.set(ilvl, cMap.get(ilvl) + 1);
          }
          Array.from(cMap.keys()).forEach(d => {
            if (d > ilvl) cMap.delete(d);
          });

          let label = lv.text;
          for (let k = 1; k <= 9; k++) {
            const tok = `%${k}`;
            if (label.includes(tok)) {
              const targetLv = lvls.get(k - 1);
              const val = cMap.has(k - 1) ? cMap.get(k - 1) : (targetLv ? targetLv.start : 1);
              const fmt = targetLv ? targetLv.fmt : 'decimal';
              label = label.split(tok).join(formatWordNumVal(val, fmt));
            }
          }

          // Cek apakah run pertama berisi <w:br/> (line break, mis. BAB 1\nPENDAHULUAN) -> jangan tambah spasi sebelum <w:br/>
          const firstRun = Array.from(p.children).find(c => c.localName === 'r');
          const startsWithLineBr = !!(firstRun && Array.from(firstRun.children).some(rc =>
            rc.localName === 'br' && !getWAttr(rc, 'type', W_NS)
          ) && !extractParaTextFromXml(firstRun));

          const numRun = doc.createElementNS(W_NS, 'w:r');
          const rPrSrc = lv.rPr || getXmlChild(firstRun, 'rPr') || getXmlChild(pPr, 'rPr');
          if (rPrSrc) numRun.appendChild(rPrSrc.cloneNode(true));
          const tEl = doc.createElementNS(W_NS, 'w:t');
          tEl.setAttributeNS(XML_NS, 'xml:space', 'preserve');
          tEl.textContent = label + (!startsWithLineBr && lv.suff === 'space' ? ' ' : (!startsWithLineBr && lv.suff === 'tab' ? '  ' : ''));
          numRun.appendChild(tEl);

          const insertBeforeNode = pPr ? pPr.nextSibling : p.firstChild;
          p.insertBefore(numRun, insertBeforeNode);

          // Matikan numPr di paragraf agar docx-preview tidak menggandakan nomor
          let targetPPr = pPr;
          if (!targetPPr) {
            targetPPr = doc.createElementNS(W_NS, 'w:pPr');
            p.insertBefore(targetPPr, p.firstChild);
          }
          const existingNumPr = getXmlChild(targetPPr, 'numPr');
          if (existingNumPr) targetPPr.removeChild(existingNumPr);
          const zeroNumPr = doc.createElementNS(W_NS, 'w:numPr');
          const zeroId = doc.createElementNS(W_NS, 'w:numId');
          zeroId.setAttributeNS(W_NS, 'w:val', '0');
          zeroNumPr.appendChild(zeroId);
          targetPPr.appendChild(zeroNumPr);

          stats.materializedNums++;
          modified = true;
        }
      }

      // 2D. Tandai paragraf judul bab/heading agar docx-preview & CSS cetak menjaga tetap menyatu dengan paragraf/subbab di bawahnya
      const isHeadingStyle = (sid) => /^(heading[1-4]|title|subtitle)$/i.test(String(sid || '').trim());
      Array.from(body.children).forEach(ch => {
        if (ch.nodeType !== 1 || ch.localName !== 'p') return;
        const pPr = getXmlChild(ch, 'pPr');
        const pStyleEl = getXmlChild(pPr, 'pStyle');
        const sid = pStyleEl ? getWAttr(pStyleEl, 'val', W_NS) : null;
        const txt = extractParaTextFromXml(ch);
        const isBabTitle = /^BAB\s+[0-9IVXLC]+$/i.test(txt) || isHeadingStyle(sid);
        if (isBabTitle && txt.length > 0 && txt.length <= 120) {
          let targetPPr = pPr;
          if (!targetPPr) {
            targetPPr = doc.createElementNS(W_NS, 'w:pPr');
            ch.insertBefore(targetPPr, ch.firstChild);
          }
          if (!getXmlChild(targetPPr, 'keepNext')) {
            const kn = doc.createElementNS(W_NS, 'w:keepNext');
            targetPPr.appendChild(kn);
            modified = true;
          }
        }
      });

      // 3. Normalisasi pemisah halaman & section break (nextPage) pada anak <w:p> langsung di dalam <w:body>
      const origChildren = Array.from(body.childNodes);
      const outNodes = [];
      let sawBreak = true;

      const emitSectBreakIfNextPage = (sectPrNode) => {
        if (!sectPrNode) return;
        const stypeEl = getXmlChild(sectPrNode, 'type');
        const stype = stypeEl ? (getWAttr(stypeEl, 'val', W_NS) || '').toLowerCase() : 'nextpage';
        if (stype !== 'continuous' && !sawBreak) {
          outNodes.push(makeXmlPageBreakPara(doc, W_NS));
          stats.sectBreaks++;
          modified = true;
          sawBreak = true;
        }
      };

      let normStep = 0;
      for (const child of origChildren) {
        if (++normStep % 150 === 0) await yieldUI(0);
        if (child.nodeType !== 1) {
          outNodes.push(child);
          continue;
        }

        if (child.localName === 'sectPr') {
          outNodes.push(child);
          sawBreak = true;
          continue;
        }

        if (child.localName !== 'p') {
          outNodes.push(child);
          if (nodeHasVisibleXmlContent(child)) sawBreak = false;
          continue;
        }

        const pPr = getXmlChild(child, 'pPr');
        const sectPr = getXmlChild(pPr, 'sectPr');
        const directPbb = getXmlChild(pPr, 'pageBreakBefore');
        const pStyleEl = getXmlChild(pPr, 'pStyle');
        const styleId = pStyleEl ? getWAttr(pStyleEl, 'val', W_NS) : null;
        const hasStylePbb = resolveStylePbb(styleId);
        const effPbb = directPbb
          ? (parseBoolAttr(getWAttr(directPbb, 'val', W_NS)) !== false)
          : hasStylePbb;

        const pBodyNodes = Array.from(child.childNodes).filter(n => !(n.nodeType === 1 && n.localName === 'pPr'));
        let hasDirectRunBreak = false;
        for (const n of pBodyNodes) {
          if (n.nodeType === 1 && n.localName === 'r') {
            if (Array.from(n.childNodes).some(rc => isXmlPageBreakNode(rc, W_NS))) {
              hasDirectRunBreak = true;
              break;
            }
          }
        }

        if (!effPbb && !hasDirectRunBreak) {
          outNodes.push(child);
          if (nodeHasVisibleXmlContent(child)) sawBreak = false;
          emitSectBreakIfNextPage(sectPr);
          continue;
        }

        modified = true;

        if (effPbb) {
          stats.pageBreakBefore++;
          if (!sawBreak) {
            outNodes.push(makeXmlPageBreakPara(doc, W_NS));
            sawBreak = true;
          }
        }

        const overrideStylePbb = hasStylePbb;
        if (!hasDirectRunBreak) {
          const cleanP = doc.createElementNS(W_NS, 'w:p');
          const cleanPPr = stripPageBreakBeforeAndSectPr(pPr, doc, W_NS, overrideStylePbb, false);
          if (cleanPPr) {
            if (sectPr) cleanPPr.appendChild(sectPr.cloneNode(true));
            cleanP.appendChild(cleanPPr);
          } else if (sectPr) {
            const spWrap = doc.createElementNS(W_NS, 'w:pPr');
            spWrap.appendChild(sectPr.cloneNode(true));
            cleanP.appendChild(spWrap);
          }
          pBodyNodes.forEach(n => cleanP.appendChild(n.cloneNode(true)));
          outNodes.push(cleanP);
          if (nodeHasVisibleXmlContent(cleanP)) sawBreak = false;
          emitSectBreakIfNextPage(sectPr);
          continue;
        }

        const chunks = [];
        let curNodes = [];
        let curHasVisible = false;
        let sawAnyVisibleBeforeChunk = false;

        const pushBreakChunk = (kind) => {
          chunks.push({ nodes: curNodes, hasVisible: curHasVisible, isCont: sawAnyVisibleBeforeChunk, breakAfterKind: kind });
          if (curHasVisible) sawAnyVisibleBeforeChunk = true;
          curNodes = [];
          curHasVisible = false;
        };

        for (const n of pBodyNodes) {
          if (n.nodeType !== 1 || n.localName !== 'r') {
            curNodes.push(n.cloneNode(true));
            if (nodeHasVisibleXmlContent(n)) curHasVisible = true;
            continue;
          }
          const rPr = getXmlChild(n, 'rPr');
          let curRunKids = [];
          const flushRun = () => {
            if (!curRunKids.length) return;
            const rClone = doc.createElementNS(W_NS, 'w:r');
            Array.from(n.attributes).forEach(attr => rClone.setAttribute(attr.name, attr.value));
            if (rPr) rClone.appendChild(rPr.cloneNode(true));
            curRunKids.forEach(k => rClone.appendChild(k));
            curNodes.push(rClone);
            curRunKids = [];
          };

          for (const rc of Array.from(n.childNodes)) {
            if (rc.nodeType === 1 && rc.localName === 'rPr') continue;
            if (isXmlPageBreakNode(rc, W_NS)) {
              const kind = rc.localName === 'lastRenderedPageBreak' ? 'lastRendered' : 'br';
              flushRun();
              pushBreakChunk(kind);
            } else {
              curRunKids.push(rc.cloneNode(true));
              if (nodeHasVisibleXmlContent(rc)) curHasVisible = true;
            }
          }
          flushRun();
        }
        chunks.push({ nodes: curNodes, hasVisible: curHasVisible, isCont: sawAnyVisibleBeforeChunk, breakAfterKind: null });

        let lastEmittedPara = null;
        for (let ci = 0; ci < chunks.length; ci++) {
          const ch = chunks[ci];
          const isLast = (ci === chunks.length - 1);
          const hasRealNodes = ch.hasVisible || (isLast && !!sectPr);
          if (hasRealNodes) {
            const np = doc.createElementNS(W_NS, 'w:p');
            const npPr = stripPageBreakBeforeAndSectPr(
              pPr,
              doc,
              W_NS,
              overrideStylePbb,
              ch.isCont && ch.hasVisible
            );
            if (npPr) np.appendChild(npPr);
            ch.nodes.forEach(nd => np.appendChild(nd));
            outNodes.push(np);
            lastEmittedPara = np;
            if (ch.hasVisible) sawBreak = false;
          }

          if (ch.breakAfterKind) {
            if (ch.breakAfterKind === 'lastRendered') stats.lastRendered++;
            else stats.splitBr++;
            if (!sawBreak) {
              outNodes.push(makeXmlPageBreakPara(doc, W_NS));
              sawBreak = true;
            }
          }
        }

        if (sectPr) {
          if (!lastEmittedPara) {
            const spP = doc.createElementNS(W_NS, 'w:p');
            const spWrap = doc.createElementNS(W_NS, 'w:pPr');
            spWrap.appendChild(sectPr.cloneNode(true));
            spP.appendChild(spWrap);
            outNodes.push(spP);
          } else {
            let lPPr = getXmlChild(lastEmittedPara, 'pPr');
            if (!lPPr) {
              lPPr = doc.createElementNS(W_NS, 'w:pPr');
              lastEmittedPara.insertBefore(lPPr, lastEmittedPara.firstChild);
            }
            lPPr.appendChild(sectPr.cloneNode(true));
          }
          emitSectBreakIfNextPage(sectPr);
        }
      }

      if (!modified) return { buffer: arrayBuffer, stats };

      while (body.firstChild) body.removeChild(body.firstChild);
      outNodes.forEach(nd => body.appendChild(nd));

      let nextXml = serializer.serializeToString(doc);
      if (!/^\s*<\?xml/i.test(nextXml)) {
        nextXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + nextXml;
      }
      zip.file('word/document.xml', nextXml);
      const nextBuf = await zip.generateAsync({ type: 'arraybuffer', compression: 'STORE' });
      return { buffer: nextBuf, stats };
    } catch (e) {
      console.warn('[Convertools DOCX v9] Pra-proses page break dilewati:', e);
      return { buffer: arrayBuffer, stats };
    }
  }

  function hasDomVisibleContent(el) {
    if (!el) return false;
    if (el.nodeType === 3) return (el.textContent || '').replace(/\u00a0/g, ' ').trim().length > 0;
    if (el.nodeType !== 1) return false;
    const tag = (el.tagName || '').toLowerCase();
    if (tag === 'img' || tag === 'svg' || tag === 'canvas' || tag === 'table') return true;
    if ((el.textContent || '').replace(/\u00a0/g, ' ').trim().length > 0) return true;
    return !!el.querySelector('img, svg image, canvas, table');
  }

  function isBreakBeforeValue(val) {
    return /^(page|always|left|right|recto|verso)$/i.test(String(val || '').trim());
  }

  function clearDomBreakStyles(el) {
    if (!el || !el.style) return;
    el.style.breakBefore = 'auto';
    el.style.pageBreakBefore = 'auto';
    el.style.breakAfter = 'auto';
    el.style.pageBreakAfter = 'auto';
  }

  // Lapisan pengaman DOM: pecah <section.docx> bila docx-preview masih meninggalkan CSS break-before / break-after
  function splitSectionsAtDomPageBreaks(iframeDoc, iframeWin) {
    const sections = Array.from(iframeDoc.querySelectorAll('section.docx'));
    let splitCount = 0;

    // Cek dulu apakah ada aturan CSS page-break di stylesheet dokumen agar tidak memanggil getComputedStyle ribuan kali
    let cssHasBreakRule = false;
    const styleEls = iframeDoc.querySelectorAll('style');
    for (let s = 0; s < styleEls.length; s++) {
      const txt = styleEls[s].textContent || '';
      if (/(page-)?break-(before|after)\s*:\s*(page|always|left|right|recto|verso)/i.test(txt)) {
        cssHasBreakRule = true;
        break;
      }
    }

    const inlineHasBreak = (el) => {
      if (!el || el.nodeType !== 1) return false;
      const raw = el.getAttribute && el.getAttribute('style');
      if (raw && /(page-)?break-(before|after)/i.test(raw)) return true;
      if (el.classList && el.classList.contains('docx-page-break')) return true;
      return false;
    };

    const elementHasBreakBefore = (el) => {
      if (!el || el.nodeType !== 1) return false;
      if (isBreakBeforeValue(el.style.breakBefore) || isBreakBeforeValue(el.style.pageBreakBefore)) return true;
      if (!cssHasBreakRule && !inlineHasBreak(el)) return false;
      try {
        const cs = iframeWin.getComputedStyle(el);
        return isBreakBeforeValue(cs.breakBefore) || isBreakBeforeValue(cs.pageBreakBefore);
      } catch (_) {
        return false;
      }
    };

    const elementHasBreakAfter = (el) => {
      if (!el || el.nodeType !== 1) return false;
      if (isBreakBeforeValue(el.style.breakAfter) || isBreakBeforeValue(el.style.pageBreakAfter)) return true;
      if (!cssHasBreakRule && !inlineHasBreak(el)) return false;
      try {
        const cs = iframeWin.getComputedStyle(el);
        return isBreakBeforeValue(cs.breakAfter) || isBreakBeforeValue(cs.pageBreakAfter);
      } catch (_) {
        return false;
      }
    };

    sections.forEach(sec => {
      const article = sec.querySelector('article');
      if (!article) return;

      const children = Array.from(article.children);
      if (children.length < 2) return;

      const groups = [];
      let cur = [];

      const flushGroup = () => {
        if (cur.length && cur.some(hasDomVisibleContent)) {
          groups.push(cur);
        }
        cur = [];
      };

      for (const ch of children) {
        const tag = (ch.tagName || '').toLowerCase();
        const hasBb = elementHasBreakBefore(ch);
        const hasBa = elementHasBreakAfter(ch);
        const isBreakOnlyEl = (tag === 'br' || tag === 'hr' || (ch.classList && ch.classList.contains('docx-page-break'))) &&
          !hasDomVisibleContent(ch);

        if (hasBb || (isBreakOnlyEl && hasBa)) {
          flushGroup();
          clearDomBreakStyles(ch);
          if (!isBreakOnlyEl) cur.push(ch);
          continue;
        }

        // Periksa <br> pemisah halaman bersarang hanya bila ada style break/kelas
        if (tag === 'p' || tag === 'div') {
          const brCandidates = cssHasBreakRule
            ? Array.from(ch.querySelectorAll('br'))
            : Array.from(ch.querySelectorAll('br[style*="break"]'));
          const innerBr = brCandidates.find(b => elementHasBreakBefore(b) || elementHasBreakAfter(b));
          if (innerBr && !ch.closest('table')) {
            const beforeHas = (() => {
              const range = iframeDoc.createRange();
              range.setStart(ch, 0);
              range.setEndBefore(innerBr);
              return Array.from(range.cloneContents().childNodes).some(hasDomVisibleContent);
            })();
            const afterHas = (() => {
              const range = iframeDoc.createRange();
              range.setStartAfter(innerBr);
              range.setEnd(ch, ch.childNodes.length);
              return Array.from(range.cloneContents().childNodes).some(hasDomVisibleContent);
            })();

            if (beforeHas && afterHas) {
              const afterRange = iframeDoc.createRange();
              afterRange.setStartAfter(innerBr);
              afterRange.setEnd(ch, ch.childNodes.length);
              const afterFrag = afterRange.extractContents();
              innerBr.remove();
              cur.push(ch);
              flushGroup();

              const nextP = ch.cloneNode(false);
              clearDomBreakStyles(nextP);
              nextP.style.textIndent = '0px';
              nextP.appendChild(afterFrag);
              cur.push(nextP);
              continue;
            } else if (!beforeHas && afterHas) {
              innerBr.remove();
              flushGroup();
              clearDomBreakStyles(ch);
              cur.push(ch);
              continue;
            } else if (beforeHas && !afterHas) {
              innerBr.remove();
              cur.push(ch);
              flushGroup();
              continue;
            } else {
              innerBr.remove();
              flushGroup();
              continue;
            }
          }
        }

        cur.push(ch);
        if (hasBa) {
          clearDomBreakStyles(ch);
          flushGroup();
        }
      }
      flushGroup();

      if (groups.length <= 1) return;

      const parent = sec.parentNode;
      if (!parent) return;

      const headerTpl = sec.querySelector('header');
      const footerTpl = sec.querySelector('footer');
      const frag = iframeDoc.createDocumentFragment();

      groups.forEach((nodes, gIdx) => {
        const cloneSec = sec.cloneNode(false);
        if (headerTpl) cloneSec.appendChild(headerTpl.cloneNode(true));
        const cloneArticle = article.cloneNode(false);
        nodes.forEach(n => cloneArticle.appendChild(n));
        cloneSec.appendChild(cloneArticle);
        if (footerTpl) cloneSec.appendChild(footerTpl.cloneNode(true));
        frag.appendChild(cloneSec);
        if (gIdx > 0) splitCount++;
      });

      parent.insertBefore(frag, sec);
      parent.removeChild(sec);
    });

    return splitCount;
  }

  function resetDocxPreviewBoxStyle() {
    if (!docxPreview) return;
    docxPreview.style.maxHeight = '';
    docxPreview.style.padding = '';
    docxPreview.style.whiteSpace = '';
    docxPreview.style.overflowY = '';
    docxPreview.style.scrollSnapType = '';
  }

  function applyDocxCardPreviewStyle() {
    if (!docxPreview) return;
    docxPreview.style.maxHeight = '520px';
    docxPreview.style.padding = '12px';
    docxPreview.style.whiteSpace = 'normal';
    docxPreview.style.overflowY = 'auto';
    docxPreview.style.scrollSnapType = 'none';
  }

  async function renderLazyDocxVisualPreview(docxBlob, baseName, triggerBtn, mountTarget) {
    if (!window.docx || !window.html2canvas) {
      FT.toast('Library pratinjau visual Word belum termuat.');
      return;
    }
    triggerBtn.disabled = true;
    const origLabel = triggerBtn.textContent;
    triggerBtn.textContent = 'Memuat pratinjau halaman...';
    let tempIframe = null;
    try {
      const fakeFile = new File([docxBlob], `${baseName}.docx`, {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
      });
      const rendered = await renderDocxToIsolatedIframe(fakeFile, baseName, (_, txt) => {
        triggerBtn.textContent = txt;
      });
      tempIframe = rendered.iframe;
      const mobile = isMobileDevice();
      const maxPrev = mobile ? 3 : 5;
      const count = Math.min(rendered.pageEls.length, maxPrev);

      mountTarget.innerHTML = '';
      for (let i = 0; i < count; i++) {
        triggerBtn.textContent = `Merender pratinjau ${i + 1}/${count}...`;
        const el = rendered.pageEls[i];
        const rect = el.getBoundingClientRect();
        const capW = Math.ceil(Math.max(el.offsetWidth, rect.width, 200));
        const capH = Math.ceil(Math.max(el.offsetHeight, el.scrollHeight, rect.height, 200));
        const scale = Math.max(0.7, Math.min(1.15, Math.sqrt(2500000 / Math.max(1, capW * capH))));
        const canvas = await window.html2canvas(el, {
          scale,
          useCORS: true,
          allowTaint: false,
          backgroundColor: '#ffffff',
          imageTimeout: 2500,
          logging: false,
          x: 0,
          y: 0,
          scrollX: 0,
          scrollY: 0,
          width: capW,
          height: capH,
          onclone: (clonedDoc) => {
            clonedDoc.querySelectorAll('section.docx').forEach((sec, idx) => {
              if (idx !== i) sec.style.display = 'none';
              else {
                sec.style.margin = '0';
                sec.style.boxShadow = 'none';
              }
            });
          }
        });
        const img = document.createElement('img');
        img.src = canvas.toDataURL('image/jpeg', 0.78);
        img.alt = `Pratinjau halaman ${i + 1}`;
        img.style.cssText = 'width:100%;height:auto;display:block;margin:0 auto 10px;border:1px solid #cbd5e1;border-radius:6px;background:#fff;box-sizing:border-box;';
        mountTarget.appendChild(img);
        canvas.width = 0;
        canvas.height = 0;
        await yieldUI(16);
      }
      if (rendered.pageEls.length > count) {
        const more = document.createElement('p');
        more.style.cssText = 'text-align:center;font-size:0.78rem;color:var(--text-muted);margin:0.25rem 0 0;';
        more.textContent = `+ ${rendered.pageEls.length - count} halaman lainnya tersedia di file unduhan.`;
        mountTarget.appendChild(more);
      }
      triggerBtn.textContent = 'Pratinjau Halaman Dimuat';
    } catch (err) {
      console.warn('[Convertools DOCX v8] Pratinjau visual gagal:', err);
      FT.toast('Pratinjau visual gagal: ' + err.message);
      triggerBtn.disabled = false;
      triggerBtn.textContent = origLabel;
    } finally {
      if (tempIframe) tempIframe.remove();
    }
  }

  function renderDocxMediaPreviewCard(titleText, subtitleText, mediaSamples, snippetText, lazyBlob, baseName) {
    revokeTrackedPreviewUrls(docxPreviewUrls);
    docxPreview.innerHTML = '';

    const wrap = document.createElement('div');
    wrap.style.cssText = 'display:flex;flex-direction:column;gap:0.75rem;';

    const head = document.createElement('div');
    const title = document.createElement('strong');
    title.textContent = titleText;
    title.style.cssText = 'display:block;font-size:0.9rem;color:var(--text);margin-bottom:0.15rem;';
    const sub = document.createElement('span');
    sub.textContent = subtitleText;
    sub.style.cssText = 'display:block;font-size:0.78rem;color:var(--text-muted);';
    head.appendChild(title);
    head.appendChild(sub);
    wrap.appendChild(head);

    if (mediaSamples && mediaSamples.length) {
      const grid = document.createElement('div');
      grid.style.cssText = 'display:grid;grid-template-columns:repeat(auto-fill,minmax(92px,1fr));gap:0.5rem;';
      mediaSamples.forEach(s => {
        const card = document.createElement('div');
        card.style.cssText = 'border:1px solid var(--border);border-radius:8px;overflow:hidden;background:var(--surface);';
        const img = document.createElement('img');
        const url = URL.createObjectURL(s.blob);
        docxPreviewUrls.push(url);
        img.src = url;
        img.alt = s.name;
        img.style.cssText = 'width:100%;height:70px;object-fit:cover;display:block;background:#fff;';
        const meta = document.createElement('div');
        meta.style.cssText = 'padding:0.25rem 0.35rem;font-size:0.68rem;line-height:1.25;color:var(--text-muted);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;';
        meta.textContent = s.compressed
          ? `${FT.formatBytes(s.origSize)} → ${FT.formatBytes(s.newSize)}`
          : s.name;
        card.appendChild(img);
        card.appendChild(meta);
        grid.appendChild(card);
      });
      wrap.appendChild(grid);
    }

    if (snippetText) {
      const excerpt = document.createElement('pre');
      excerpt.style.cssText = 'margin:0;padding:0.65rem 0.75rem;border:1px solid var(--border);border-radius:8px;background:var(--surface);color:var(--text);font-family:inherit;font-size:0.79rem;line-height:1.48;white-space:pre-wrap;word-break:break-word;max-height:130px;overflow-y:auto;';
      excerpt.textContent = snippetText;
      wrap.appendChild(excerpt);
    }

    if (lazyBlob) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'btn-outline btn-sm';
      btn.style.cssText = 'width:100%;justify-content:center;';
      btn.textContent = 'Lihat Pratinjau Halaman (Visual)';
      const mount = document.createElement('div');
      btn.addEventListener('click', () => renderLazyDocxVisualPreview(lazyBlob, baseName, btn, mount));
      wrap.appendChild(btn);
      wrap.appendChild(mount);
    }

    docxPreview.appendChild(wrap);
    applyDocxCardPreviewStyle();
    docxPreview.classList.remove('hidden');
  }

  function applyDocxPreviewBoxStyle(paper, mobile) {
    if (!docxPreview) return;
    const isLand = paper.wPt > paper.hPt + 20;
    const padX = mobile ? 9 : 14;
    const padY = mobile ? 9 : 14;
    docxPreview.style.padding = `${padY}px ${padX}px`;
    docxPreview.style.whiteSpace = 'normal';
    docxPreview.style.overflowY = 'auto';
    docxPreview.style.scrollSnapType = 'y proximity';

    const measuredW = docxPreview.clientWidth || (mobile ? 320 : 500);
    const innerW = Math.max(200, measuredW - padX * 2 - 2);
    const onePageH = Math.round(innerW * (paper.hPt / Math.max(1, paper.wPt))) + padY * 2 + 6;
    const minH = isLand ? 240 : (mobile ? 460 : 560);
    const maxH = isLand ? 520 : (mobile ? 640 : 840);
    const targetMaxH = Math.max(minH, Math.min(maxH, onePageH));
    docxPreview.style.maxHeight = `${targetMaxH}px`;
  }

  async function renderDocxToIsolatedIframe(docxFile, baseName, setP) {
    if (!window.docx) {
      throw new Error('Library docx-preview belum termuat.');
    }

    if (docxFile.size > MAX_OFFICE_FILE_BYTES) {
      throw new Error(`Ukuran file melebihi batas aman (${FT.formatBytes(MAX_OFFICE_FILE_BYTES)}).`);
    }

    const isOnline = typeof navigator === 'undefined' ? true : navigator.onLine !== false;
    setP(15, 'Menyiapkan ruang render dokumen Word...');
    await yieldUI(10);
    const arrayBuffer = await docxFile.arrayBuffer();

    const iframe = document.createElement('iframe');
    iframe.setAttribute('aria-hidden', 'true');
    iframe.setAttribute('sandbox', 'allow-same-origin allow-modals');
    iframe.style.cssText =
      'position:fixed;left:-12000px;top:0;width:1200px;height:1800px;border:0;background:#ffffff;pointer-events:none;z-index:-1;';

    const fontLinksHtml = isOnline
      ? `  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Carlito:ital,wght@0,400;0,700;1,400;1,700&family=Arimo:ital,wght@0,400;0,700;1,400;1,700&family=Tinos:ital,wght@0,400;0,700;1,400;1,700&family=Caladea:ital,wght@0,400;0,700;1,400;1,700&display=swap" rel="stylesheet" />`
      : '';

    try {
      await new Promise((resolve) => {
        let done = false;
        const finish = () => { if (!done) { done = true; resolve(); } };
        iframe.addEventListener('load', finish, { once: true });
        setTimeout(finish, isOnline ? 2500 : 1200);
        iframe.srcdoc = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8" />
  <title>${escapeHtmlTitle(baseName)}</title>
${fontLinksHtml}
  <style>
    html, body {
      margin: 0;
      padding: 0;
      background: #ffffff;
      color: #000000;
      font-family: 'Calibri', 'Carlito', 'Arimo', Arial, sans-serif;
      overflow: visible;
    }
    .docx-wrapper {
      background: #ffffff !important;
      padding: 0 !important;
      display: block !important;
    }
    section.docx {
      box-shadow: none !important;
      margin: 0 !important;
      background: #ffffff !important;
      overflow: visible !important;
    }
    img {
      max-width: none;
    }
    /* Cegah pewarisan text-align: center dari <table> ke sel isi (bug umum docx-preview) */
    section.docx,
    section.docx p,
    section.docx span,
    section.docx div,
    section.docx td,
    section.docx th {
      letter-spacing: 0px !important;
      word-spacing: normal !important;
      font-variant-ligatures: none;
      font-kerning: normal;
      text-rendering: geometricPrecision;
    }
    section.docx p {
      text-justify: inter-word;
      overflow-wrap: break-word;
      word-break: normal;
    }
    section.docx a[href^="#"] {
      color: inherit !important;
      text-decoration: none !important;
    }
    section.docx table,
    section.docx thead,
    section.docx tbody,
    section.docx tfoot,
    section.docx tr,
    section.docx td,
    section.docx th {
      text-align: left;
    }
  </style>
</head>
<body>
  <div id="docx-style-host"></div>
  <div id="docx-mount"></div>
</body>
</html>`;
        document.body.appendChild(iframe);
      });

      const iframeDoc = iframe.contentDocument;
      const iframeWin = iframe.contentWindow;
      const styleHost = iframeDoc && iframeDoc.getElementById('docx-style-host');
      const mount = iframeDoc && iframeDoc.getElementById('docx-mount');
      if (!iframeDoc || !iframeWin || !styleHost || !mount) {
        throw new Error('Gagal menyiapkan ruang render terisolasi untuk dokumen Word.');
      }

      const renderOpts = {
        className: 'docx',
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        breakPages: true,
        ignoreLastRenderedPageBreak: false,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        experimental: true,
        trimXmlDeclaration: true,
        useBase64URL: true
      };

      setP(16, 'Merapikan pemisah halaman Word...');
      await yieldUI(0);
      let preBreakRes = { buffer: arrayBuffer, stats: { skipped: true } };
      try {
        preBreakRes = await withTimeout(normalizeDocxPageBreaksInBuffer(arrayBuffer), 8000, 'TIMEOUT_PREBREAK');
      } catch (preErr) {
        console.warn('[Convertools DOCX v8] Normalisasi page break dilewati:', preErr);
        preBreakRes = { buffer: arrayBuffer, stats: { skipped: true, reason: preErr.message } };
      }

      setP(18, 'Merender tata letak dokumen Word...');
      await yieldUI(10);
      let usedFallbackRender = false;
      try {
        await withTimeout(window.docx.renderAsync(preBreakRes.buffer, mount, styleHost, renderOpts), 25000, 'TIMEOUT_RENDER');
        if (!iframeDoc.querySelectorAll('section.docx').length && preBreakRes.buffer !== arrayBuffer) {
          throw new Error('EMPTY_SECTIONS');
        }
      } catch (renderErr) {
        if (preBreakRes.buffer !== arrayBuffer) {
          console.warn('[Convertools DOCX v8] Fallback ke buffer Word asli:', renderErr);
          mount.innerHTML = '';
          styleHost.innerHTML = '';
          usedFallbackRender = true;
          await withTimeout(window.docx.renderAsync(arrayBuffer, mount, styleHost, renderOpts), 25000, 'TIMEOUT_RENDER_FALLBACK');
        } else {
          throw new Error(
            renderErr.message === 'TIMEOUT_RENDER'
              ? 'Dokumen terlalu kompleks/lama untuk dirender di perangkat ini. Coba perkecil gambar atau bagi dokumen.'
              : renderErr.message
          );
        }
      }

      setP(20, 'Membaca format & tabel asli XML...');
      await yieldUI(0);
      const fmtModel = await withTimeout(readDocxFormattingModel(arrayBuffer), 8000, 'TIMEOUT_XML')
        .catch(() => ({
          sectionMargins: [],
          sectionSizes: [],
          themeFonts: { major: null, minor: null },
          docDefaultFont: null,
          docDefaultFontSizePt: null,
          explicitTimesNewRomanUsed: false,
          tables: [],
          bodyParas: [],
          drawings: []
        }));

      setP(21, 'Memeriksa pemisahan halaman...');
      await yieldUI(0);
      let domSplits = 0;
      try {
        domSplits = splitSectionsAtDomPageBreaks(iframeDoc, iframeWin);
      } catch (splitErr) {
        console.warn('[Convertools DOCX v8] Split DOM dilewati:', splitErr);
      }

      const emptySecsRemoved = pruneEmptySections(iframeDoc);
      const orphanMerged = joinOrphanHeadingSections(iframeDoc, iframeWin);
      const emptySecsAfterJoin = pruneEmptySections(iframeDoc);
      let pageEls = Array.from(iframeDoc.querySelectorAll('section.docx'));
      if (!pageEls.length) {
        pageEls = [mount];
      }

      setP(22, 'Menyesuaikan font & perataan tabel...');
      await yieldUI(0);
      const fmtStats = applyDocxXmlFormatting(iframeDoc, iframeWin, pageEls, fmtModel);

      // Tunggu Google Fonts hanya saat online & dengan batas waktu ketat agar mode Offline tidak stuck
      setP(23, 'Memuat font & gambar dokumen...');
      await yieldUI(0);
      if (isOnline) {
        const gfLinks = Array.from(iframeDoc.querySelectorAll('link[rel="stylesheet"]')).filter(lk => !lk.sheet);
        if (gfLinks.length) {
          await Promise.race([
            Promise.all(gfLinks.map(lk => new Promise(res => {
              lk.addEventListener('load', res, { once: true });
              lk.addEventListener('error', res, { once: true });
            }))),
            yieldUI(2000)
          ]);
        }

        try {
          if (iframeDoc.fonts && iframeDoc.fonts.load) {
            const fontLoads = [
              iframeDoc.fonts.load('400 12pt Tinos'),
              iframeDoc.fonts.load('700 12pt Tinos'),
              iframeDoc.fonts.load('italic 400 12pt Tinos'),
              iframeDoc.fonts.load('italic 700 12pt Tinos'),
              iframeDoc.fonts.load('400 12pt Carlito'),
              iframeDoc.fonts.load('700 12pt Carlito'),
              iframeDoc.fonts.load('400 12pt Arimo'),
              iframeDoc.fonts.load('700 12pt Arimo'),
              iframeDoc.fonts.load('400 12pt Caladea'),
              iframeDoc.fonts.load('700 12pt Caladea')
            ];
            await Promise.race([
              Promise.allSettled(fontLoads).then(() => iframeDoc.fonts.ready),
              yieldUI(3000)
            ]);
          } else if (iframeDoc.fonts && iframeDoc.fonts.ready) {
            await Promise.race([iframeDoc.fonts.ready, yieldUI(3000)]);
          }
        } catch (_) {}
      }

      // Deduplikasi & beri batas waktu 2,5 detik pada pemuatan gambar agar tidak hang jika ada gambar eksternal/klon header
      const seenImgSrc = new Set();
      const pendingImgs = [];
      Array.from(iframeDoc.querySelectorAll('img')).forEach(img => {
        if (img.complete) return;
        const srcKey = img.currentSrc || img.getAttribute('src') || '';
        if (srcKey && seenImgSrc.has(srcKey)) return;
        if (srcKey) seenImgSrc.add(srcKey);
        pendingImgs.push(
          new Promise(res => {
            let done = false;
            const finish = () => { if (!done) { done = true; res(); } };
            img.addEventListener('load', finish, { once: true });
            img.addEventListener('error', finish, { once: true });
          })
        );
      });
      if (pendingImgs.length) {
        await Promise.race([Promise.all(pendingImgs), yieldUI(2500)]);
      }

      // Pakai rAF milik window utama + fallback timer (menghindari hang iframe sandbox tanpa allow-scripts!)
      await waitNextPaint(120);
      await waitNextPaint(120);

      setP(24, 'Merapikan kop surat, tabel, gambar & halaman...');
      await yieldUI(0);
      const kopStats = normalizeKopSuratMargins(iframeDoc, iframeWin, pageEls, fmtModel.sectionMargins);
      const tablesConstrained = constrainOverflowingTables(iframeDoc, iframeWin, pageEls);
      const imagesConstrained = constrainOverflowingImages(iframeDoc, iframeWin, pageEls);
      const imgPosStats = applyDocxImagePositionsFromXml(iframeDoc, iframeWin, pageEls, fmtModel.drawings);
      const prunedEmpty = pruneTrailingEmptyBlocks(pageEls);
      const proseFixed = normalizeProseParagraphs(iframeDoc, iframeWin, pageEls);
      const refreshedPageNums = refreshStaticPageNumbers(pageEls);
      fmtStats.tablesConstrained = tablesConstrained;
      fmtStats.imagesConstrained = imagesConstrained;
      fmtStats.imgPosAdjusted = imgPosStats.adjusted;
      fmtStats.prunedEmpty = prunedEmpty;
      fmtStats.orphanMerged = orphanMerged;
      fmtStats.proseFixed = proseFixed;
      fmtStats.refreshedPageNums = refreshedPageNums;
      console.info(
        '[Convertools7 DOCX v10.2] Halaman:', pageEls.length,
        '| Offline:', !isOnline,
        '| Fallback render:', usedFallbackRender,
        '| Empty sec:', emptySecsRemoved + emptySecsAfterJoin,
        '| Orphan merged:', orphanMerged,
        '| Prose fixed:', proseFixed,
        '| Break XML:', preBreakRes.stats,
        '| Split DOM:', domSplits,
        '| Format & alignment:', fmtStats,
        '| Kop surat:', kopStats,
        '| Posisi gambar:', imgPosStats,
        '| Tabel:', tablesConstrained,
        '| Gambar dirapikan:', imagesConstrained,
        '| Baris kosong:', prunedEmpty,
        '| PageNum:', refreshedPageNums
      );

      await waitNextPaint(100);

      iframe.style.width = `${Math.max(1200, iframeDoc.body.scrollWidth + 160)}px`;
      iframe.style.height = `${Math.max(1800, iframeDoc.body.scrollHeight + 160)}px`;

      injectVectorPrintStyles(iframe, pageEls, fmtModel.sectionSizes, fmtModel.sectionMargins);
      return { iframe, iframeDoc, pageEls, kopStats, fmtStats, sectionSizes: fmtModel.sectionSizes };
    } catch (err) {
      iframe.remove();
      throw err;
    }
  }

  let activeBlobPrintUrl = null;

  function cleanupHostPrintArtifacts() {
    document.documentElement.classList.remove('ct-printing-host');
    document.body.classList.remove('ct-printing-host');
    document.querySelectorAll('[data-ct-print-temp="1"]').forEach(el => el.remove());
    const oldRoot = document.getElementById('ct-host-print-root');
    if (oldRoot) oldRoot.remove();
  }

  // Cetak vektor di Android / iOS / PWA HP menggunakan tab baru Blob HTML murni.
  // Tab ini hanya berisi dokumen hasil render (tanpa antarmuka web Convertools7 sama sekali),
  // sehingga dialog Save as PDF Android tidak akan pernah mencetak halaman form web.
  function printViaBlobTab(iframe, baseName) {
    const iframeDoc = iframe && iframe.contentDocument;
    if (!iframeDoc || !iframeDoc.body) {
      FT.toast('Pratinjau vektor belum siap. Coba proses ulang dokumen.');
      return;
    }

    const safeTitle = escapeHtmlTitle(baseName || 'dokumen');

    // 1. Kumpulkan link Google Fonts dari iframe
    const fontLinks = [];
    iframeDoc.querySelectorAll('link[rel="stylesheet"]').forEach(lk => {
      const href = lk.getAttribute('href');
      if (href) {
        fontLinks.push(`<link rel="stylesheet" href="${escapeHtmlTitle(href)}" />`);
      }
    });

    // 2. Kumpulkan seluruh CSS hasil render iframe (docx-style-host, docx-print-rules, pptx styles)
    let combinedCss = '';
    iframeDoc.querySelectorAll('style').forEach(st => {
      if (st.textContent) combinedCss += '\n' + st.textContent;
    });

    // 3. Kloning konten halaman bersih tanpa tag <script>
    const sourceNode =
      iframeDoc.getElementById('docx-mount') ||
      iframeDoc.getElementById('pptx-doc') ||
      iframeDoc.body;
    const cloned = sourceNode.cloneNode(true);
    cloned.querySelectorAll('script').forEach(s => s.remove());
    const bodyHtml = cloned.innerHTML;

    const blobHtml = `<!DOCTYPE html>
<html lang="id">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>${safeTitle}</title>
  ${fontLinks.join('\n  ')}
  <style>
    html, body {
      margin: 0;
      padding: 0;
      background: #e2e8f0;
      color: #000000;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }
    .ct-blob-toolbar {
      position: sticky;
      top: 0;
      z-index: 9999;
      display: flex;
      align-items: center;
      justify-content: center;
      gap: 10px;
      padding: 10px 14px;
      background: #0f172a;
      color: #ffffff;
      font-family: system-ui, -apple-system, sans-serif;
      font-size: 14px;
      box-shadow: 0 2px 8px rgba(0, 0, 0, 0.25);
    }
    .ct-blob-toolbar button {
      border: 0;
      border-radius: 8px;
      padding: 8px 16px;
      font-size: 14px;
      font-weight: 600;
      cursor: pointer;
    }
    .ct-blob-print-btn {
      background: #2563eb;
      color: #ffffff;
    }
    .ct-blob-close-btn {
      background: #334155;
      color: #f8fafc;
    }
    #ct-blob-doc {
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 16px;
      padding: 16px 8px 32px;
      overflow-x: auto;
    }
    #ct-blob-doc .docx-wrapper {
      background: transparent !important;
      padding: 0 !important;
      margin: 0 auto !important;
      display: flex !important;
      flex-direction: column !important;
      align-items: center !important;
      gap: 16px !important;
    }
    #ct-blob-doc section.docx {
      background: #ffffff !important;
      box-shadow: 0 4px 14px rgba(15, 23, 42, 0.14) !important;
      margin: 0 auto !important;
    }
    section.docx,
    section.docx p,
    section.docx span,
    section.docx div,
    section.docx td,
    section.docx th {
      letter-spacing: 0px !important;
      word-spacing: normal !important;
      font-variant-ligatures: none;
      font-kerning: normal;
      text-rendering: geometricPrecision;
    }
    section.docx p {
      text-justify: inter-word;
      overflow-wrap: break-word;
      word-break: normal;
    }
    section.docx a[href^="#"] {
      color: inherit !important;
      text-decoration: none !important;
    }
    @media print {
      .ct-blob-toolbar {
        display: none !important;
      }
      html, body {
        margin: 0 !important;
        padding: 0 !important;
        background: #ffffff !important;
        overflow: visible !important;
      }
      #ct-blob-doc,
      #ct-blob-doc .docx-wrapper {
        display: block !important;
        padding: 0 !important;
        margin: 0 !important;
        gap: 0 !important;
        background: #ffffff !important;
        overflow: visible !important;
      }
      #ct-blob-doc section.docx {
        box-shadow: none !important;
        margin: 0 !important;
        border: none !important;
      }
    }
  </style>
  <style>${combinedCss}</style>
</head>
<body>
  <div class="ct-blob-toolbar">
    <button type="button" class="ct-blob-print-btn" onclick="window.print()">Cetak / Simpan PDF</button>
    <button type="button" class="ct-blob-close-btn" onclick="window.close()">Tutup</button>
  </div>
  <div id="ct-blob-doc">${bodyHtml}</div>
  <script>
    (function () {
      var printed = false;
      function doPrint() {
        if (printed) return;
        printed = true;
        try { window.focus(); window.print(); } catch (e) {}
      }
      if (document.fonts && document.fonts.ready) {
        Promise.race([document.fonts.ready, new Promise(function (r) { setTimeout(r, 900); })])
          .then(function () { setTimeout(doPrint, 250); });
      } else {
        setTimeout(doPrint, 600);
      }
    })();
  <\/script>
</body>
</html>`;

    try {
      if (activeBlobPrintUrl) {
        try { URL.revokeObjectURL(activeBlobPrintUrl); } catch (_) {}
        activeBlobPrintUrl = null;
      }
      const blob = new Blob([blobHtml], { type: 'text/html;charset=utf-8' });
      const blobUrl = URL.createObjectURL(blob);
      activeBlobPrintUrl = blobUrl;

      const win = window.open(blobUrl, '_blank');
      if (!win) {
        // Fallback jika pop-up diblokir browser: arahkan lewat elemen <a> sementara
        const a = document.createElement('a');
        a.href = blobUrl;
        a.target = '_blank';
        a.rel = 'noopener';
        document.body.appendChild(a);
        a.click();
        a.remove();
        FT.toast('Membuka tab cetak dokumen bersih...');
      }

      // Revoke URL setelah tab baru punya waktu cukup untuk memuat seluruh konten
      setTimeout(() => {
        if (activeBlobPrintUrl === blobUrl) {
          try { URL.revokeObjectURL(blobUrl); } catch (_) {}
          activeBlobPrintUrl = null;
        }
      }, 120000);
    } catch (err) {
      console.error(err);
      FT.toast('Gagal membuka tab cetak dokumen: ' + err.message);
    }
  }

  function triggerIframePrint(iframe, baseName) {
    if (!iframe || !iframe.contentWindow) {
      FT.toast('Pratinjau vektor belum siap. Coba proses ulang dokumen.');
      return;
    }

    // Di HP / tablet / PWA mobile, selalu gunakan cetak jendela utama agar tombol tidak macet
    if (isMobileDevice()) {
      printViaBlobTab(iframe, baseName);
      return;
    }

    const prevTitle = document.title;
    let restored = false;
    let focusTimer = null;
    const onFocusRestore = () => {
      if (focusTimer) clearTimeout(focusTimer);
      focusTimer = setTimeout(restoreTitle, 1500);
    };
    const restoreTitle = () => {
      if (restored) return;
      restored = true;
      if (focusTimer) clearTimeout(focusTimer);
      document.title = prevTitle;
      window.removeEventListener('focus', onFocusRestore);
      window.removeEventListener('afterprint', restoreTitle);
      if (iframe && iframe.contentWindow) {
        try { iframe.contentWindow.removeEventListener('afterprint', restoreTitle); } catch (_) {}
      }
    };

    try {
      document.title = baseName || 'dokumen';
      iframe.contentWindow.addEventListener('afterprint', restoreTitle, { once: true });
      window.addEventListener('afterprint', restoreTitle, { once: true });
      window.addEventListener('focus', onFocusRestore, { once: true });
      setTimeout(restoreTitle, 30000);

      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    } catch (err) {
      restoreTitle();
      console.warn('[Convertools7] Fallback cetak vektor ke jendela utama:', err);
      printViaBlobTab(iframe, baseName);
    }
  }
  
  function moveDocxFile(idx, delta) {
    const target = idx + delta;
    if (target < 0 || target >= docxFiles.length) return;
    const temp = docxFiles[idx];
    docxFiles[idx] = docxFiles[target];
    docxFiles[target] = temp;
    renderDocxFileList();
  }

  function renderDocxFileList() {
    if (!docxFiles.length) {
      clearPrintIframe();
      if (docxDirectPrintBtn) docxDirectPrintBtn.disabled = true;
      docxDropEmpty.classList.remove('hidden');
      docxFileListEl.classList.add('hidden');
      docxBtn.disabled = true;
      return;
    }
    if (activePrintFileRef && (docxMode !== 'to-pdf' || docxFiles[0] !== activePrintFileRef)) {
      clearPrintIframe();
    }
    docxDropEmpty.classList.add('hidden');
    docxFileListEl.classList.remove('hidden');
    docxFileListEl.innerHTML = '';

    const isMulti = (docxMode === 'merge');

    docxFiles.forEach((f, idx) => {
      const row = document.createElement('div');
      row.className = 'file-list-item';

      const reorderBtns = isMulti ? `
        <button type="button" class="icon-btn" data-action="up" title="Pindah ke atas" aria-label="Pindah ke atas" ${idx === 0 ? 'disabled' : ''}>
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="18 15 12 9 6 15"/></svg>
        </button>
        <button type="button" class="icon-btn" data-action="down" title="Pindah ke bawah" aria-label="Pindah ke bawah" ${idx === docxFiles.length - 1 ? 'disabled' : ''}>
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"><polyline points="6 9 12 15 18 9"/></svg>
        </button>
      ` : '';

      const badge = document.createElement('span');
      badge.className = 'file-order-badge';
      badge.textContent = String(idx + 1);

      const info = document.createElement('div');
      info.className = 'file-item-info';

      const nameEl = document.createElement('span');
      nameEl.className = 'file-item-name';
      nameEl.title = f.name;
      nameEl.textContent = f.name;

      const sizeEl = document.createElement('span');
      sizeEl.className = 'file-item-size';
      sizeEl.textContent = FT.formatBytes(f.size);

      info.appendChild(nameEl);
      info.appendChild(sizeEl);

      const actions = document.createElement('div');
      actions.className = 'file-item-actions';
      actions.innerHTML = `
        ${reorderBtns}
        <button type="button" class="icon-btn icon-btn-danger" data-action="remove" title="Hapus file" aria-label="Hapus file">
          <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><line x1="5" y1="12" x2="19" y2="12"/></svg>
        </button>
      `;

      row.appendChild(badge);
      row.appendChild(info);
      row.appendChild(actions);

      const upBtn = row.querySelector('[data-action="up"]');
      const downBtn = row.querySelector('[data-action="down"]');
      const removeBtn = row.querySelector('[data-action="remove"]');

      if (upBtn) {
        upBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          moveDocxFile(idx, -1);
        });
      }
      if (downBtn) {
        downBtn.addEventListener('click', (e) => {
          e.stopPropagation();
          moveDocxFile(idx, 1);
        });
      }
      removeBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        docxFiles.splice(idx, 1);
        renderDocxFileList();
      });

      docxFileListEl.appendChild(row);
    });

    const footer = document.createElement('div');
    footer.className = 'file-list-footer';
    footer.innerHTML = `
      <button type="button" class="btn-add-file" data-action="add">
        <svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.5" stroke-linecap="round"><line x1="12" y1="5" x2="12" y2="19"/><line x1="5" y1="12" x2="19" y2="12"/></svg>
        <span>${isMulti ? 'Tambah File' : 'Ganti File'}</span>
      </button>
      ${isMulti && docxFiles.length > 1 ? '<button type="button" class="btn-clear-files" data-action="clear">Hapus Semua</button>' : ''}
    `;

    footer.querySelector('[data-action="add"]').addEventListener('click', (e) => {
      e.stopPropagation();
      docxInput.click();
    });

    const clearBtn = footer.querySelector('[data-action="clear"]');
    if (clearBtn) {
      clearBtn.addEventListener('click', (e) => {
        e.stopPropagation();
        docxFiles = [];
        renderDocxFileList();
      });
    }

    docxFileListEl.appendChild(footer);
    docxBtn.disabled = (docxMode === 'merge' && docxFiles.length < 2);
    if (docxDirectPrintBtn) {
      docxDirectPrintBtn.disabled = (docxMode !== 'to-pdf' || !docxFiles.length);
    }
  }

  function updateDocxModeUI() {
    docxFiles = [];
    renderDocxFileList();
    revokeTrackedPreviewUrls(docxPreviewUrls);
    resetDocxPreviewBoxStyle();
    docxResBody.classList.add('hidden');
    docxResEmpty.classList.remove('hidden');

    docxOptComp.classList.toggle('hidden', docxMode !== 'compress');
    docxOptPdf.classList.toggle('hidden', docxMode !== 'to-pdf');
    docxOptTxt.classList.toggle('hidden', docxMode !== 'to-txt');
    docxOptMerge.classList.toggle('hidden', docxMode !== 'merge');

    docxInput.multiple = (docxMode === 'merge');

    if (docxMode === 'merge') {
      docxDropHint.innerHTML = 'Tarik &amp; lepas <strong>2 atau lebih file .docx</strong> di sini';
      docxDropSub.textContent = 'Bisa menambah file bertahap & atur urutan';
      docxBtnLabel.textContent = 'Gabungkan DOCX';
    } else if (docxMode === 'compress') {
      docxDropHint.innerHTML = 'Tarik &amp; lepas file <strong>.docx</strong> di sini, atau klik untuk memilih';
      docxDropSub.textContent = 'Format teks & tabel tetap utuh saat dikompres';
      docxBtnLabel.textContent = 'Kompres DOCX';
    } else if (docxMode === 'to-pdf') {
      docxDropHint.innerHTML = 'Tarik &amp; lepas file <strong>.docx</strong> di sini, atau klik untuk memilih';
      docxDropSub.textContent = '1 file Word (.docx) ke PDF';
      docxBtnLabel.textContent = 'Konversi ke PDF';
    } else {
      docxDropHint.innerHTML = 'Tarik &amp; lepas file <strong>.docx</strong> di sini, atau klik untuk memilih';
      docxDropSub.textContent = 'Ekstrak isi teks dari 1 file .docx';
      docxBtnLabel.textContent = 'Ekstrak Teks';
    }
  }

  docxModePills.forEach(p => {
    p.addEventListener('click', () => {
      docxModePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      docxMode = p.dataset.mode;
      updateDocxModeUI();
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

  FT.setupDropzone(docxDrop, docxInput, (list) => {
    const valid = list.filter(f => f && /\.docx$/i.test(f.name));
    if (!valid.length) {
      FT.toast('Mohon pilih file Word (.docx).');
      return;
    }
    if (docxMode === 'merge') {
      docxFiles = docxFiles.concat(valid);
    } else {
      docxFiles = [valid[0]];
    }
    renderDocxFileList();
  });

  if (docxPrintPdfBtn) {
    docxPrintPdfBtn.addEventListener('click', () => {
      triggerIframePrint(activePrintIframe, activePrintBaseName);
    });
  }

  if (docxDirectPrintBtn) {
    docxDirectPrintBtn.addEventListener('click', async () => {
      if (!docxFiles.length) return;
      const docxFile = docxFiles[0];
      const baseName = docxFile.name.replace(/\.docx$/i, '');

      // Jika iframe untuk file ini sudah siap, panggil print secara sinkron
      if (activePrintIframe && activePrintFileRef === docxFile && activePrintIframe.contentDocument) {
        triggerIframePrint(activePrintIframe, activePrintBaseName);
        return;
      }

      docxDirectPrintBtn.disabled = true;
      docxBtn.disabled = true;
      const setP = (pct, txt) => {
        docxProgWrap.classList.remove('hidden');
        docxProgFill.style.width = `${pct}%`;
        docxProgText.textContent = txt;
      };

      try {
        clearPrintIframe();
        const rendered = await renderDocxToIsolatedIframe(docxFile, baseName, setP);
        activePrintIframe = rendered.iframe;
        activePrintBaseName = baseName;
        activePrintFileRef = docxFile;
        activePrintKopStats = rendered.kopStats;
        activePrintFmtStats = rendered.fmtStats;
        activePrintSectionSizes = rendered.sectionSizes;
        setP(100, 'Membuka dialog cetak PDF vektor...');
        docxProgWrap.classList.add('hidden');
        triggerIframePrint(activePrintIframe, activePrintBaseName);
      } catch (err) {
        console.error(err);
        FT.toast('Gagal menyiapkan cetak vektor: ' + err.message);
      } finally {
        docxProgWrap.classList.add('hidden');
        docxBtn.disabled = (docxMode === 'merge' && docxFiles.length < 2);
        docxDirectPrintBtn.disabled = (docxMode !== 'to-pdf' || !docxFiles.length);
      }
    });
  }

  docxBtn.addEventListener('click', async () => {
    if (!docxFiles.length) return;
    docxBtn.disabled = true;
    if (docxDirectPrintBtn) docxDirectPrintBtn.disabled = true;
    docxPreview.classList.add('hidden');
    const setP = (pct, txt) => {
      docxProgWrap.classList.remove('hidden');
      docxProgFill.style.width = `${pct}%`;
      docxProgText.textContent = txt;
    };

    try {
      if (docxMode === 'merge') {
        const totalOrig = docxFiles.reduce((sum, f) => sum + f.size, 0);
        const mergedBlob = await mergeDocxFiles(docxFiles, docxPageBreakCheck.checked, setP);
        setP(94, 'Menyiapkan pratinjau dokumen gabungan...');
        revokeTrackedPreviewUrls(docxPreviewUrls);
        docxPreview.innerHTML = '';

        const wrap = document.createElement('div');
        wrap.style.cssText = 'display:flex;flex-direction:column;gap:0.65rem;';
        const heading = document.createElement('strong');
        heading.textContent = `Urutan Gabungan (${docxFiles.length} dokumen${docxPageBreakCheck.checked ? ' • Page Break aktif' : ''})`;
        heading.style.cssText = 'font-size:0.88rem;color:var(--text);';
        wrap.appendChild(heading);

        for (let i = 0; i < docxFiles.length; i++) {
          const f = docxFiles[i];
          const sumInfo = await extractDocxQuickSummary(f, 160);
          const item = document.createElement('div');
          item.style.cssText = 'display:flex;gap:0.6rem;align-items:flex-start;padding:0.6rem 0.7rem;border:1px solid var(--border);border-radius:8px;background:var(--surface);';
          const num = document.createElement('span');
          num.className = 'file-order-badge';
          num.textContent = String(i + 1);
          const body = document.createElement('div');
          body.style.cssText = 'min-width:0;flex:1;';
          const nm = document.createElement('div');
          nm.textContent = f.name;
          nm.style.cssText = 'font-weight:600;font-size:0.82rem;color:var(--text);word-break:break-word;';
          const meta = document.createElement('div');
          meta.textContent = `${FT.formatBytes(f.size)} • ~${sumInfo.wordCount.toLocaleString('id-ID')} kata${sumInfo.imageCount ? ` • ${sumInfo.imageCount} gambar` : ''}`;
          meta.style.cssText = 'font-size:0.73rem;color:var(--text-muted);margin-top:0.1rem;';
          body.appendChild(nm);
          body.appendChild(meta);
          if (sumInfo.text) {
            const snip = document.createElement('div');
            snip.textContent = sumInfo.text;
            snip.style.cssText = 'font-size:0.75rem;color:var(--text-muted);margin-top:0.25rem;line-height:1.4;white-space:pre-wrap;word-break:break-word;';
            body.appendChild(snip);
          }
          item.appendChild(num);
          item.appendChild(body);
          if (sumInfo.mediaThumbs.length) {
            const th = document.createElement('img');
            const u = URL.createObjectURL(sumInfo.mediaThumbs[0].blob);
            docxPreviewUrls.push(u);
            th.src = u;
            th.alt = f.name;
            th.style.cssText = 'width:46px;height:46px;object-fit:cover;border-radius:6px;border:1px solid var(--border);flex-shrink:0;background:#fff;';
            item.appendChild(th);
          }
          wrap.appendChild(item);
        }

        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'btn-outline btn-sm';
        btn.style.cssText = 'width:100%;justify-content:center;';
        btn.textContent = 'Lihat Pratinjau Halaman Gabungan (Visual)';
        const mount = document.createElement('div');
        btn.addEventListener('click', () => renderLazyDocxVisualPreview(mergedBlob, 'gabungan', btn, mount));
        wrap.appendChild(btn);
        wrap.appendChild(mount);

        docxPreview.appendChild(wrap);
        applyDocxCardPreviewStyle();
        docxPreview.classList.remove('hidden');

        showDocxResult(mergedBlob, totalOrig, 'gabungan.docx', `${docxFiles.length} dokumen digabung`);
        docxBanner.innerHTML = `&#10004; ${docxFiles.length} file Word berhasil digabungkan!`;
      } else {
        const docxFile = docxFiles[0];
        const baseName = docxFile.name.replace(/\.docx$/i, '');
        if (docxMode === 'compress') {
          const q = parseInt(docxQSlider.value, 10) / 100;
          const res = await compressOfficeMedia(docxFile, 'word/media/', q, docxMaxW, setP);
          setP(95, 'Menyiapkan pratinjau hasil kompresi...');
          const summary = await extractDocxQuickSummary(res.blob, 380);
          renderDocxMediaPreviewCard(
            `Pratinjau ${docxFile.name}`,
            `~${summary.wordCount.toLocaleString('id-ID')} kata • ${res.compressedCount}/${res.totalMedia} gambar dikompres`,
            res.mediaSamples,
            summary.text ? `Cuplikan isi:\n${summary.text}` : '',
            res.blob,
            `${baseName}-compressed`
          );
          showDocxResult(res.blob, docxFile.size, `${baseName}-compressed.docx`, `${res.compressedCount}/${res.totalMedia} gambar dikompres`);
        } else if (docxMode === 'to-pdf') {
          if (!window.docx || !window.html2canvas || !window.PDFLib) {
            throw new Error('Library konversi DOCX (docx-preview / html2canvas / pdf-lib) belum termuat.');
          }

          let iframe;
          let pageEls;
          if (activePrintIframe && activePrintFileRef === docxFile && activePrintIframe.contentDocument) {
            iframe = activePrintIframe;
            const iframeDoc = iframe.contentDocument;
            pageEls = Array.from(iframeDoc.querySelectorAll('section.docx'));
            if (!pageEls.length) {
              pageEls = [iframeDoc.getElementById('docx-mount') || iframeDoc.body];
            }
          } else {
            clearPrintIframe();
            const rendered = await renderDocxToIsolatedIframe(docxFile, baseName, setP);
            iframe = rendered.iframe;
            pageEls = rendered.pageEls;
            activePrintIframe = iframe;
            activePrintBaseName = baseName;
            activePrintFileRef = docxFile;
            activePrintKopStats = rendered.kopStats;
            activePrintFmtStats = rendered.fmtStats;
            activePrintSectionSizes = rendered.sectionSizes;
          }

          const paper = getPageSizeCss(pageEls, activePrintSectionSizes);
          const mobile = isMobileDevice();
          const usePng = pageEls.length <= 10;
          const jpegQ = pageEls.length > 25 ? 0.78 : (pageEls.length > 10 ? 0.85 : 0.92);
          const baseScale = pageEls.length <= 10 ? 2 : (pageEls.length <= 25 ? (mobile ? 1.5 : 1.75) : (mobile ? 1.25 : 1.5));
          const maxPixels = mobile ? 6000000 : 12000000;
          const MAX_PREVIEWS = mobile ? 6 : 10;

          const pdfDoc = await window.PDFLib.PDFDocument.create();
          docxPreview.innerHTML = '';
          const previewFrag = document.createDocumentFragment();
          let totalOutPages = 0;
          let previewCount = 0;

          const embedSlice = async (srcCanvas, wPt, hPt, pageIdxHuman) => {
            const blob = await new Promise(r =>
              usePng ? srcCanvas.toBlob(r, 'image/png') : srcCanvas.toBlob(r, 'image/jpeg', jpegQ)
            );
            if (!blob) {
              throw new Error(`Memori browser tidak cukup saat merender halaman ${pageIdxHuman}. Gunakan tombol Cetak / Simpan PDF (Vektor).`);
            }
            const bytes = await blob.arrayBuffer();
            const pdfImg = usePng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);
            const pg = pdfDoc.addPage([wPt, hPt]);

            // Jaga rasio aspek & tempelkan di bagian atas halaman agar konten pendek tidak melar vertikal
            const imgScale = Math.min(wPt / Math.max(1, srcCanvas.width), hPt / Math.max(1, srcCanvas.height));
            const drawW = srcCanvas.width * imgScale;
            const drawH = srcCanvas.height * imgScale;
            pg.drawImage(pdfImg, {
              x: (wPt - drawW) / 2,
              y: hPt - drawH,
              width: drawW,
              height: drawH
            });
            totalOutPages++;

            if (previewCount < MAX_PREVIEWS) {
              const thumb = document.createElement('img');
              thumb.src = srcCanvas.toDataURL('image/jpeg', 0.65);
              thumb.alt = `Halaman ${totalOutPages}`;
              thumb.style.cssText =
                'width:100%;max-width:100%;height:auto;display:block;margin:0 auto 12px;border:1px solid #cbd5e1;border-radius:6px;background:#fff;box-shadow:0 2px 6px rgba(15,23,42,0.06);scroll-snap-align:start;box-sizing:border-box;';
              previewFrag.appendChild(thumb);
              previewCount++;
            }
          };

          for (let i = 0; i < pageEls.length; i++) {
            const el = pageEls[i];
            const pct = 25 + Math.round(((i + 1) / pageEls.length) * 65);
            setP(pct, `Merender halaman ${i + 1} dari ${pageEls.length}...`);

            el.style.margin = '0';
            el.style.boxShadow = 'none';
            el.style.overflow = 'visible';

            const rect = el.getBoundingClientRect();
            const rawScrollW = Math.max(el.scrollWidth, rect.width);
            const captureW = Math.ceil(rawScrollW - el.offsetWidth <= 4 ? el.offsetWidth : rawScrollW);
            const captureH = Math.ceil(Math.max(el.offsetHeight, el.scrollHeight, rect.height));
            const safeScale = Math.max(
              1.0,
              Math.min(baseScale, Math.sqrt(maxPixels / Math.max(1, captureW * captureH)))
            );

            // Deteksi bila section ini genuinely berorientasi berbeda dari kertas median dokumen
            const isAltOrient = (paper.wPt > paper.hPt + 20)
              ? (captureH > captureW + 60)
              : (captureW > captureH + 60);
            const pagePaper = isAltOrient
              ? { wPt: paper.hPt, hPt: paper.wPt }
              : { wPt: paper.wPt, hPt: paper.hPt };

            const canvas = await window.html2canvas(el, {
              scale: safeScale,
              useCORS: true,
              allowTaint: false,
              backgroundColor: '#ffffff',
              imageTimeout: 2500,
              logging: false,
              x: 0,
              y: 0,
              scrollX: 0,
              scrollY: 0,
              width: captureW,
              height: captureH,
              windowWidth: Math.max(captureW + 100, 1200),
              windowHeight: Math.max(captureH + 100, 1600),
              onclone: (clonedDoc) => {
                // Isolasi halaman aktif agar selalu mulai tepat dari koordinat (0, 0)
                clonedDoc.querySelectorAll('section.docx').forEach((sec, idx) => {
                  if (idx !== i) {
                    sec.style.display = 'none';
                  } else {
                    sec.style.margin = '0';
                    sec.style.boxShadow = 'none';
                    sec.style.overflow = 'visible';
                  }
                });
              }
            });

            const sliceMaxPxH = Math.max(100, Math.round(canvas.width * (pagePaper.hPt / pagePaper.wPt)));

            if (canvas.height <= sliceMaxPxH * 1.08) {
              // Pas 1 lembar kertas -> tetap gunakan ukuran kertas standar tanpa distorsi
              await embedSlice(canvas, pagePaper.wPt, pagePaper.hPt, i + 1);
            } else {
              // Halaman terlalu tinggi (mis. Daftar Isi panjang) -> pecah otomatis per tinggi kertas di celah putih
              const mainCtx = canvas.getContext('2d', { willReadFrequently: true });
              const iframeWinForPad = iframe && iframe.contentWindow;
              const secPadTopPx = iframeWinForPad ? (parseFloat(iframeWinForPad.getComputedStyle(el).paddingTop) || 0) : 0;
              const contPadTopPx = Math.min(Math.round(sliceMaxPxH * 0.06), Math.max(0, Math.round(secPadTopPx * safeScale)));
              let offsetY = 0;
              while (offsetY < canvas.height) {
                const topPad = offsetY > 0 ? contPadTopPx : 0;
                const availH = Math.max(100, sliceMaxPxH - topPad);
                const remain = canvas.height - offsetY;
                let cutY = canvas.height;
                if (remain > availH * 1.04) {
                  const ideal = offsetY + availH;
                  cutY = findCleanBreakY(mainCtx, canvas.width, ideal, Math.round(availH * 0.12));
                  if (cutY <= offsetY + 40) cutY = Math.min(canvas.height, ideal);
                }
                const segH = Math.min(availH, cutY - offsetY);
                const sliceCanvas = document.createElement('canvas');
                sliceCanvas.width = canvas.width;
                sliceCanvas.height = sliceMaxPxH;
                const sCtx = sliceCanvas.getContext('2d');
                sCtx.fillStyle = '#ffffff';
                sCtx.fillRect(0, 0, sliceCanvas.width, sliceCanvas.height);
                sCtx.drawImage(canvas, 0, offsetY, canvas.width, segH, 0, topPad, canvas.width, segH);

                if (offsetY === 0 || segH > sliceMaxPxH * 0.12 || !isCanvasMostlyBlank(sCtx, sliceCanvas.width, segH + topPad)) {
                  await embedSlice(sliceCanvas, pagePaper.wPt, pagePaper.hPt, i + 1);
                }
                sliceCanvas.width = 0;
                sliceCanvas.height = 0;
                offsetY = cutY;
              }
            }

            // Bebaskan buffer RAM kanvas di HP & beri napas event loop
            canvas.width = 0;
            canvas.height = 0;
            await yieldUI(mobile ? 16 : 0);
          }

          if (totalOutPages > previewCount) {
            const note = document.createElement('p');
            note.style.cssText = 'text-align:center;font-size:0.8rem;color:#64748b;margin:0.5rem 0 0;';
            note.textContent = `+ ${totalOutPages - previewCount} halaman lainnya tersedia di file PDF unduhan.`;
            previewFrag.appendChild(note);
          }

          setP(95, 'Menyusun file PDF akhir...');
          const pdfBytes = await pdfDoc.save();
          const pdfBlob = new Blob([pdfBytes], { type: 'application/pdf' });

          if (totalOutPages <= previewCount) {
            const imgsInFrag = previewFrag.querySelectorAll('img');
            if (imgsInFrag.length) imgsInFrag[imgsInFrag.length - 1].style.marginBottom = '0';
          }
          docxPreview.appendChild(previewFrag);
          docxPreview.classList.remove('hidden');
          const paperLabel = paper.sizeCss.split(' ')[0].toUpperCase();
          showDocxResult(
            pdfBlob,
            docxFile.size,
            `${baseName}.pdf`,
            `${totalOutPages} halaman (${paperLabel})`
          );
          applyDocxPreviewBoxStyle(paper, mobile);
          const notes = [];
          if (activePrintKopStats && activePrintKopStats.adjusted > 0) {
            notes.push(`kop ${activePrintKopStats.adjusted}/${activePrintKopStats.found}`);
          }
          if (activePrintFmtStats && (activePrintFmtStats.tablesMatched > 0 || activePrintFmtStats.bodyParasMatched > 0)) {
            notes.push(`${activePrintFmtStats.tablesMatched} tabel`);
          }
          if (activePrintFmtStats && activePrintFmtStats.tablesConstrained > 0) {
            notes.push(`${activePrintFmtStats.tablesConstrained} lebar tabel`);
          }
          const fixNote = notes.length ? ` (dirapikan: ${notes.join(', ')})` : '';
          docxBanner.innerHTML = `&#10004; ${totalOutPages} halaman Word berhasil dikonversi ke PDF${fixNote}. Untuk teks yang bisa diseleksi, klik <strong>Cetak / Simpan PDF (Vektor)</strong> di bawah.`;
        } else {
          if (!window.mammoth) throw new Error('Library Mammoth belum termuat.');
          setP(40, 'Mengekstrak teks dokumen...');
          const { value: text } = await window.mammoth.extractRawText({ arrayBuffer: await docxFile.arrayBuffer() });
          const txtBlob = new Blob([text], { type: 'text/plain;charset=utf-8' });
          resetDocxPreviewBoxStyle();
          docxPreview.textContent = text || '(Tidak ada teks ditemukan)';
          docxPreview.classList.remove('hidden');
          showDocxResult(txtBlob, docxFile.size, `${baseName}.txt`, `${text.length.toLocaleString('id-ID')} karakter`);
          docxBanner.innerHTML = '&#10004; Teks berhasil diekstrak dari dokumen Word!';
        }
      }
    } catch (err) {
      console.error(err);
      FT.toast('Gagal memproses DOCX: ' + err.message);
    } finally {
      docxProgWrap.classList.add('hidden');
      docxBtn.disabled = (docxMode === 'merge' && docxFiles.length < 2);
      if (docxDirectPrintBtn) {
        docxDirectPrintBtn.disabled = (docxMode !== 'to-pdf' || !docxFiles.length);
      }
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
    if (FT.revealResult) FT.revealResult(docxResBody);
    if (docxPrintPdfBtn) {
      docxPrintPdfBtn.classList.toggle('hidden', !(docxMode === 'to-pdf' && activePrintIframe));
    }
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
  const pptxOptPdf = document.getElementById('pptx-opt-topdf');
  const pptxOptImg = document.getElementById('pptx-opt-img');
  const pptxOptTxt = document.getElementById('pptx-opt-txt');
  const pptxQSlider = document.getElementById('pptx-quality');
  const pptxQVal = document.getElementById('pptx-q-val');
  const pptxMaxWPills = document.querySelectorAll('#pptx-maxw-pills .pill');
  const pptxPdfLayoutPills = document.querySelectorAll('#pptx-pdf-layout-pills .pill');
  const pptxSlideNumWrap = document.getElementById('pptx-slidenum-wrap');
  const pptxSlideNumCheck = document.getElementById('pptx-pdf-slidenum');
  const pptxDirectPrintBtn = document.getElementById('pptx-direct-print-btn');
  const pptxPrintPdfBtn = document.getElementById('pptx-print-pdf-btn');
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
  const pptxPdfPrev = document.getElementById('pptx-preview-pdf');
  const pptxDlBtn = document.getElementById('pptx-download-btn');
  const pptxDlLabel = document.getElementById('pptx-download-label');

  let pptxMode = 'compress';
  let pptxFile = null;
  let pptxMaxW = 1920;
  let pptxPdfLayout = 1; // 1, 2, 4, atau 6 slide per halaman
  let pptxOutUrl = null;

  let activePptxIframe = null;
  let activePptxBaseName = 'presentasi';
  let activePptxFileRef = null;
  let activePptxLayoutKey = '';
  const pptxRenderAssetUrls = [];

  function clearPptxPrintIframe() {
    if (activePptxIframe) {
      activePptxIframe.remove();
      activePptxIframe = null;
    }
    revokeTrackedPreviewUrls(pptxRenderAssetUrls);
    activePptxFileRef = null;
    activePptxBaseName = 'presentasi';
    activePptxLayoutKey = '';
    if (pptxPrintPdfBtn) pptxPrintPdfBtn.classList.add('hidden');
  }

  function updatePptxSlideNumToggleVisibility() {
    if (pptxSlideNumWrap) {
      pptxSlideNumWrap.classList.toggle('hidden', pptxPdfLayout === 1);
    }
  }

  // ---------- OOXML PPTX -> HTML/CSS Slide Renderer (Client-Side, Tanpa Server) ----------
  function resolveZipRelativePath(baseXmlPath, target) {
    if (!target) return '';
    if (/^[a-z]+:/i.test(target)) return '';
    const clean = target.replace(/\\/g, '/');
    if (clean.startsWith('/')) return clean.slice(1);
    const parts = baseXmlPath.split('/');
    parts.pop();
    clean.split('/').forEach(seg => {
      if (!seg || seg === '.') return;
      if (seg === '..') parts.pop();
      else parts.push(seg);
    });
    return parts.join('/');
  }

  function getRelsPathForXml(xmlPath) {
    const idx = xmlPath.lastIndexOf('/');
    const dir = idx >= 0 ? xmlPath.slice(0, idx) : '';
    const file = idx >= 0 ? xmlPath.slice(idx + 1) : xmlPath;
    return dir ? `${dir}/_rels/${file}.rels` : `_rels/${file}.rels`;
  }

  async function parseXmlRelsMap(zip, xmlPath, parser) {
    const map = {};
    const relsPath = getRelsPathForXml(xmlPath);
    const entry = zip.file(relsPath);
    if (!entry) return map;
    try {
      const doc = parser.parseFromString(await entry.async('text'), 'application/xml');
      Array.from(doc.getElementsByTagName('*')).forEach(el => {
        if (el.localName === 'Relationship') {
          const id = el.getAttribute('Id');
          const target = el.getAttribute('Target') || '';
          const type = el.getAttribute('Type') || '';
          const mode = el.getAttribute('TargetMode') || '';
          if (id) {
            map[id] = {
              target,
              type,
              mode,
              fullPath: mode === 'External' ? target : resolveZipRelativePath(xmlPath, target)
            };
          }
        }
      });
    } catch (_) {}
    return map;
  }

  function hexToRgb(hex) {
    const clean = String(hex || '').replace('#', '').trim();
    if (!/^[0-9a-fA-F]{6}$/.test(clean)) return null;
    return {
      r: parseInt(clean.slice(0, 2), 16),
      g: parseInt(clean.slice(2, 4), 16),
      b: parseInt(clean.slice(4, 6), 16)
    };
  }

  function applyColorTransforms(hex, colorNode) {
    const rgb = hexToRgb(hex);
    if (!rgb) return null;
    let { r, g, b } = rgb;
    let alpha = 1;

    Array.from(colorNode.children || []).forEach(ch => {
      const val = parseInt(ch.getAttribute('val') || '0', 10);
      if (Number.isNaN(val)) return;
      const pct = val / 100000;
      if (ch.localName === 'alpha') {
        alpha = Math.max(0, Math.min(1, pct));
      } else if (ch.localName === 'lumMod') {
        r = Math.round(r * pct);
        g = Math.round(g * pct);
        b = Math.round(b * pct);
      } else if (ch.localName === 'lumOff') {
        r = Math.round(r + 255 * pct);
        g = Math.round(g + 255 * pct);
        b = Math.round(b + 255 * pct);
      } else if (ch.localName === 'tint') {
        r = Math.round(r + (255 - r) * (1 - pct));
        g = Math.round(g + (255 - g) * (1 - pct));
        b = Math.round(b + (255 - b) * (1 - pct));
      } else if (ch.localName === 'shade') {
        r = Math.round(r * pct);
        g = Math.round(g * pct);
        b = Math.round(b * pct);
      }
    });

    r = Math.max(0, Math.min(255, r));
    g = Math.max(0, Math.min(255, g));
    b = Math.max(0, Math.min(255, b));
    return alpha < 0.999 ? `rgba(${r},${g},${b},${alpha.toFixed(3)})` : `rgb(${r},${g},${b})`;
  }

  function resolvePptxColorNode(parentEl, themeColors) {
    if (!parentEl) return null;
    const srgb = getXmlChild(parentEl, 'srgbClr');
    if (srgb) {
      const val = srgb.getAttribute('val');
      if (val) return applyColorTransforms(val, srgb);
    }
    const sch = getXmlChild(parentEl, 'schemeClr');
    if (sch) {
      const key = (sch.getAttribute('val') || '').trim();
      const aliasMap = { bg1: 'lt1', tx1: 'dk1', bg2: 'lt2', tx2: 'dk2', phClr: 'accent1' };
      const mapped = themeColors[key] || themeColors[aliasMap[key]] || null;
      if (mapped) return applyColorTransforms(mapped, sch);
    }
    const sys = getXmlChild(parentEl, 'sysClr');
    if (sys) {
      const last = sys.getAttribute('lastClr') || '000000';
      return applyColorTransforms(last, sys);
    }
    return null;
  }

  function resolvePptxFillCss(containerEl, themeColors, relsMap, imageUrlCache) {
    if (!containerEl) return null;
    if (getXmlChild(containerEl, 'noFill')) return 'transparent';
    const solid = getXmlChild(containerEl, 'solidFill');
    if (solid) return resolvePptxColorNode(solid, themeColors);
    const grad = getXmlChild(containerEl, 'gradFill');
    if (grad) {
      const gsLst = getXmlChild(grad, 'gsLst');
      const stops = getXmlChildren(gsLst, 'gs').map(gs => {
        const pos = Math.round((parseInt(gs.getAttribute('pos') || '0', 10) / 1000));
        const clr = resolvePptxColorNode(gs, themeColors) || '#ffffff';
        return `${clr} ${pos}%`;
      });
      if (stops.length >= 2) {
        const lin = getXmlChild(grad, 'lin');
        const ang = lin ? Math.round((parseInt(lin.getAttribute('ang') || '0', 10) / 60000) + 90) : 180;
        return `linear-gradient(${ang}deg, ${stops.join(', ')})`;
      }
      if (stops.length === 1) return stops[0].split(' ')[0];
    }
    const blipFill = getXmlChild(containerEl, 'blipFill');
    if (blipFill && relsMap && imageUrlCache) {
      const blip = getXmlChild(blipFill, 'blip');
      if (blip) {
        const rId = pickBestBlipRid(blip, relsMap);
        const rel = rId && relsMap[rId];
        const url = rel && imageUrlCache.get(rel.fullPath);
        if (url) return `url("${url}") center / cover no-repeat`;
      }
    }
    return null;
  }

  function parsePptxXfrm(xfrmEl, scaleX, scaleY) {
    if (!xfrmEl) return null;
    const off = getXmlChild(xfrmEl, 'off');
    const ext = getXmlChild(xfrmEl, 'ext');
    if (!off || !ext) return null;
    const x = (parseFloat(off.getAttribute('x') || '0') || 0) * scaleX;
    const y = (parseFloat(off.getAttribute('y') || '0') || 0) * scaleY;
    const w = (parseFloat(ext.getAttribute('cx') || '0') || 0) * scaleX;
    const h = (parseFloat(ext.getAttribute('cy') || '0') || 0) * scaleY;
    const rot = (parseFloat(xfrmEl.getAttribute('rot') || '0') || 0) / 60000;
    const flipH = xfrmEl.getAttribute('flipH') === '1';
    const flipV = xfrmEl.getAttribute('flipV') === '1';
    return { x, y, w, h, rot, flipH, flipV };
  }

  function buildPptxTransformCss(box) {
    const ops = [];
    if (box.rot && Math.abs(box.rot) > 0.1) ops.push(`rotate(${box.rot.toFixed(2)}deg)`);
    if (box.flipH) ops.push('scaleX(-1)');
    if (box.flipV) ops.push('scaleY(-1)');
    return ops.length ? ops.join(' ') : '';
  }

  function getPlaceholderKey(spEl) {
    const nvSpPr = getXmlChild(spEl, 'nvSpPr');
    const nvPr = getXmlChild(nvSpPr, 'nvPr');
    const ph = getXmlChild(nvPr, 'ph');
    if (!ph) return null;
    const type = ph.getAttribute('type') || 'body';
    const idx = ph.getAttribute('idx') || '';
    return { type, idx, key: `${type}:${idx}` };
  }

  function extractPlaceholderMap(docXml, scaleX, scaleY) {
    const map = new Map();
    if (!docXml) return map;
    const cSld = getXmlChild(docXml.documentElement, 'cSld');
    const spTree = getXmlChild(cSld, 'spTree');
    if (!spTree) return map;
    getXmlChildren(spTree, 'sp').forEach(sp => {
      const ph = getPlaceholderKey(sp);
      if (!ph) return;
      const spPr = getXmlChild(sp, 'spPr');
      const box = parsePptxXfrm(getXmlChild(spPr, 'xfrm'), scaleX, scaleY);
      if (box && box.w > 0 && box.h > 0) {
        map.set(ph.key, box);
        if (!map.has(ph.type)) map.set(ph.type, box);
      }
    });
    return map;
  }

  function getPptxLayoutSpec(layoutNum, slideW, slideH) {
    if (layoutNum === 2) {
      return { perPage: 2, cols: 1, rows: 2, pageW: 794, pageH: 1123, sizeCss: 'A4 portrait', wPt: 595.3, hPt: 841.9, pad: 34, gap: 22 };
    }
    if (layoutNum === 4) {
      return { perPage: 4, cols: 2, rows: 2, pageW: 1123, pageH: 794, sizeCss: 'A4 landscape', wPt: 841.9, hPt: 595.3, pad: 30, gap: 18 };
    }
    if (layoutNum === 6) {
      return { perPage: 6, cols: 2, rows: 3, pageW: 794, pageH: 1123, sizeCss: 'A4 portrait', wPt: 595.3, hPt: 841.9, pad: 28, gap: 16 };
    }
    const wPt = +(slideW * 0.75).toFixed(1);
    const hPt = +(slideH * 0.75).toFixed(1);
    return { perPage: 1, cols: 1, rows: 1, pageW: slideW, pageH: slideH, sizeCss: `${wPt}pt ${hPt}pt`, wPt, hPt, pad: 0, gap: 0 };
  }

  async function renderPptxToIsolatedIframe(file, baseName, layoutNum, showSlideNum, setP) {
    if (!window.JSZip) throw new Error('JSZip belum termuat.');
    if (file.size > MAX_OFFICE_FILE_BYTES) {
      throw new Error(`Ukuran file melebihi batas aman (${FT.formatBytes(MAX_OFFICE_FILE_BYTES)}).`);
    }

    setP(10, 'Membuka struktur presentasi PowerPoint...');
    await yieldUI(0);
    const zip = await safeLoadZip(file);
    const parser = new DOMParser();

    const presEntry = zip.file('ppt/presentation.xml');
    if (!presEntry) throw new Error('File bukan PowerPoint (.pptx) yang valid.');
    const presDoc = parser.parseFromString(await presEntry.async('text'), 'application/xml');
    const presRels = await parseXmlRelsMap(zip, 'ppt/presentation.xml', parser);

    let cx = 12192000;
    let cy = 6858000;
    const sldSz = getXmlChild(presDoc.documentElement, 'sldSz');
    if (sldSz) {
      const rx = parseFloat(sldSz.getAttribute('cx'));
      const ry = parseFloat(sldSz.getAttribute('cy'));
      if (Number.isFinite(rx) && rx > 0 && Number.isFinite(ry) && ry > 0) {
        cx = rx;
        cy = ry;
      }
    }

    const slideW = 960;
    const slideH = Math.max(360, Math.round(slideW * (cy / cx)));
    const scaleX = slideW / cx;
    const scaleY = slideH / cy;
    const ptScale = slideW / (cx / 12700);

    const slidePaths = [];
    const sldIdLst = getXmlChild(presDoc.documentElement, 'sldIdLst');
    if (sldIdLst) {
      getXmlChildren(sldIdLst, 'sldId').forEach(sid => {
        const rId = sid.getAttribute('r:id') || sid.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
        const rel = rId && presRels[rId];
        if (rel && rel.fullPath && zip.file(rel.fullPath)) {
          slidePaths.push(rel.fullPath);
        }
      });
    }
    if (!slidePaths.length) {
      Object.keys(zip.files)
        .filter(n => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
        .sort((a, b) => parseInt(a.match(/slide(\d+)/i)[1], 10) - parseInt(b.match(/slide(\d+)/i)[1], 10))
        .forEach(p => slidePaths.push(p));
    }
    if (!slidePaths.length) throw new Error('Tidak ada slide yang ditemukan di dalam PPTX.');

    const themeColors = {
      dk1: '000000', lt1: 'FFFFFF', dk2: '1F497D', lt2: 'EEECE1',
      accent1: '2563EB', accent2: 'DC2626', accent3: '16A34A',
      accent4: '7C3AED', accent5: '0891B2', accent6: 'EA580C',
      hlink: '2563EB', folHlink: '7C3AED'
    };
    const themeFonts = { major: 'Calibri', minor: 'Calibri' };
    const themePath = Object.keys(zip.files).find(n => /^ppt\/theme\/theme\d+\.xml$/i.test(n));
    if (themePath) {
      try {
        const tDoc = parser.parseFromString(await zip.files[themePath].async('text'), 'application/xml');
        const allT = tDoc.getElementsByTagName('*');
        for (let i = 0; i < allT.length; i++) {
          const el = allT[i];
          if (el.localName === 'clrScheme') {
            Array.from(el.children).forEach(ch => {
              const srgb = getXmlChild(ch, 'srgbClr');
              const sys = getXmlChild(ch, 'sysClr');
              if (srgb && srgb.getAttribute('val')) themeColors[ch.localName] = srgb.getAttribute('val');
              else if (sys && sys.getAttribute('lastClr')) themeColors[ch.localName] = sys.getAttribute('lastClr');
            });
          } else if (el.localName === 'majorFont') {
            const lat = getXmlChild(el, 'latin');
            if (lat && lat.getAttribute('typeface')) themeFonts.major = lat.getAttribute('typeface');
          } else if (el.localName === 'minorFont') {
            const lat = getXmlChild(el, 'latin');
            if (lat && lat.getAttribute('typeface')) themeFonts.minor = lat.getAttribute('typeface');
          }
        }
      } catch (_) {}
    }

    setP(16, 'Memuat aset gambar slide...');
    const imageUrlCache = new Map();
    const mediaKeys = Object.keys(zip.files).filter(n =>
      n.startsWith('ppt/media/') && !zip.files[n].dir && !n.includes('..') && /\.(jpe?g|png|gif|webp|svg|bmp)$/i.test(n)
    );
    for (let i = 0; i < mediaKeys.length; i++) {
      try {
        let blob = await zip.files[mediaKeys[i]].async('blob');
        if (/\.svg$/i.test(mediaKeys[i])) {
          blob = await rasterizeSvgBlob(blob);
        }
        const url = URL.createObjectURL(blob);
        pptxRenderAssetUrls.push(url);
        imageUrlCache.set(mediaKeys[i], url);
      } catch (_) {}
    }

    const xmlCache = new Map();
    const relsCache = new Map();
    const loadXmlCached = async (path) => {
      if (!path || !zip.file(path)) return null;
      if (!xmlCache.has(path)) {
        xmlCache.set(path, parser.parseFromString(await zip.files[path].async('text'), 'application/xml'));
      }
      return xmlCache.get(path);
    };
    const loadRelsCached = async (path) => {
      if (!path) return {};
      if (!relsCache.has(path)) {
        relsCache.set(path, await parseXmlRelsMap(zip, path, parser));
      }
      return relsCache.get(path);
    };

    const spec = getPptxLayoutSpec(layoutNum, slideW, slideH);

    const iframe = document.createElement('iframe');
    iframe.setAttribute('aria-hidden', 'true');
    iframe.setAttribute('sandbox', 'allow-same-origin allow-modals');
    iframe.style.cssText =
      `position:fixed;left:-12000px;top:0;width:${spec.pageW + 120}px;height:${spec.pageH + 120}px;border:0;background:#ffffff;pointer-events:none;z-index:-1;`;

    try {
      await new Promise((resolve) => {
        let done = false;
        const finish = () => { if (!done) { done = true; resolve(); } };
        iframe.addEventListener('load', finish, { once: true });
        setTimeout(finish, 1800);
        iframe.srcdoc = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8" />
  <title>${escapeHtmlTitle(baseName)}</title>
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      background: #ffffff;
      color: #0f172a;
      font-family: '${themeFonts.minor}', 'Calibri', 'Carlito', 'Inter', Arial, sans-serif;
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }
    .pptx-doc {
      display: block;
      background: #ffffff;
    }
    section.pptx-page {
      position: relative;
      width: ${spec.pageW}px;
      height: ${spec.pageH}px;
      background: #ffffff;
      overflow: hidden;
      margin: 0;
      padding: ${spec.pad}px;
      display: grid;
      grid-template-columns: repeat(${spec.cols}, minmax(0, 1fr));
      grid-template-rows: repeat(${spec.rows}, minmax(0, 1fr));
      gap: ${spec.gap}px;
      align-items: center;
      justify-items: center;
    }
    .pptx-slot {
      width: 100%;
      height: 100%;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: center;
      min-width: 0;
      min-height: 0;
    }
    .pptx-slide-frame {
      position: relative;
      overflow: hidden;
      background: #ffffff;
      ${spec.perPage > 1 && showSlideNum ? 'border: 1px solid #cbd5e1; border-radius: 4px; box-shadow: 0 1px 4px rgba(15,23,42,0.08);' : ''}
    }
    .pptx-slide-stage {
      position: relative;
      width: ${slideW}px;
      height: ${slideH}px;
      transform-origin: top left;
      overflow: hidden;
      background: #ffffff;
    }
    .pptx-slot-num {
      margin-top: 4px;
      font-size: 11px;
      font-weight: 600;
      color: #475569;
      line-height: 1.2;
      text-align: center;
    }
    .pptx-shape {
      position: absolute;
      overflow: visible;
      word-wrap: break-word;
      overflow-wrap: break-word;
    }
    .pptx-shape p {
      margin: 0;
    }
    .pptx-tbl {
      border-collapse: collapse;
      table-layout: fixed;
      width: 100%;
      height: 100%;
    }
    .pptx-tbl td {
      border: 1px solid #cbd5e1;
      padding: 4px 6px;
      vertical-align: middle;
      overflow-wrap: anywhere;
    }
    @page {
      size: ${spec.sizeCss};
      margin: 0;
    }
    @media print {
      html, body {
        margin: 0 !important;
        padding: 0 !important;
        width: ${spec.wPt}pt !important;
        background: #ffffff !important;
      }
      section.pptx-page {
        width: ${spec.wPt}pt !important;
        height: ${Math.max(100, spec.hPt - 1).toFixed(1)}pt !important;
        break-after: page;
        page-break-after: always;
        break-inside: avoid;
        page-break-inside: avoid;
      }
      section.pptx-page:last-of-type {
        break-after: auto !important;
        page-break-after: auto !important;
      }
    }
  </style>
</head>
<body><div id="pptx-doc" class="pptx-doc"></div></body>
</html>`;
        document.body.appendChild(iframe);
      });

      const iframeDoc = iframe.contentDocument;
      const mount = iframeDoc && iframeDoc.getElementById('pptx-doc');
      if (!iframeDoc || !mount) throw new Error('Gagal menyiapkan ruang render slide PowerPoint.');

      const cellW = (spec.pageW - spec.pad * 2 - spec.gap * (spec.cols - 1)) / spec.cols;
      const labelReserve = (spec.perPage > 1 && showSlideNum) ? 18 : 0;
      const cellH = ((spec.pageH - spec.pad * 2 - spec.gap * (spec.rows - 1)) / spec.rows) - labelReserve;
      const slotScale = spec.perPage === 1 ? 1 : Math.min(cellW / slideW, cellH / slideH);
      const frameW = Math.round(slideW * slotScale);
      const frameH = Math.round(slideH * slotScale);

      const renderTextBody = (txBody, targetEl, defaultSizePt, defaultColor) => {
        if (!txBody) return;
        const bodyPr = getXmlChild(txBody, 'bodyPr');
        const anchor = bodyPr ? (bodyPr.getAttribute('anchor') || 't') : 't';
        const lIns = bodyPr && bodyPr.getAttribute('lIns') ? parseFloat(bodyPr.getAttribute('lIns')) * scaleX : 7;
        const rIns = bodyPr && bodyPr.getAttribute('rIns') ? parseFloat(bodyPr.getAttribute('rIns')) * scaleX : 7;
        const tIns = bodyPr && bodyPr.getAttribute('tIns') ? parseFloat(bodyPr.getAttribute('tIns')) * scaleY : 4;
        const bIns = bodyPr && bodyPr.getAttribute('bIns') ? parseFloat(bodyPr.getAttribute('bIns')) * scaleY : 4;

        targetEl.style.display = 'flex';
        targetEl.style.flexDirection = 'column';
        targetEl.style.justifyContent = anchor === 'ctr' ? 'center' : (anchor === 'b' ? 'flex-end' : 'flex-start');
        targetEl.style.padding = `${Math.max(0, tIns).toFixed(1)}px ${Math.max(0, rIns).toFixed(1)}px ${Math.max(0, bIns).toFixed(1)}px ${Math.max(0, lIns).toFixed(1)}px`;

        let autoNumIdx = 0;
        getXmlChildren(txBody, 'p').forEach(pNode => {
          const pEl = iframeDoc.createElement('p');
          const pPr = getXmlChild(pNode, 'pPr');
          const algn = pPr ? (pPr.getAttribute('algn') || '') : '';
          if (algn === 'ctr') pEl.style.textAlign = 'center';
          else if (algn === 'r') pEl.style.textAlign = 'right';
          else if (algn === 'just') pEl.style.textAlign = 'justify';
          else pEl.style.textAlign = 'left';

          const lvl = pPr ? (parseInt(pPr.getAttribute('lvl') || '0', 10) || 0) : 0;
          const marL = pPr && pPr.getAttribute('marL') ? parseFloat(pPr.getAttribute('marL')) * scaleX : lvl * 18;
          if (marL > 0) pEl.style.paddingLeft = `${Math.min(180, marL).toFixed(1)}px`;
          pEl.style.lineHeight = '1.22';
          pEl.style.marginBottom = '3px';

          const buNone = pPr && getXmlChild(pPr, 'buNone');
          const buChar = pPr && getXmlChild(pPr, 'buChar');
          const buAuto = pPr && getXmlChild(pPr, 'buAutoNum');
          if (!buNone && (buChar || buAuto)) {
            const bSpan = iframeDoc.createElement('span');
            bSpan.style.marginRight = '6px';
            if (buAuto) {
              autoNumIdx++;
              bSpan.textContent = `${autoNumIdx}.`;
            } else {
              bSpan.textContent = buChar.getAttribute('char') || '•';
            }
            pEl.appendChild(bSpan);
          } else {
            autoNumIdx = 0;
          }

          let hasContent = false;
          Array.from(pNode.children).forEach(ch => {
            if (ch.localName === 'br') {
              pEl.appendChild(iframeDoc.createElement('br'));
              hasContent = true;
              return;
            }
            if (ch.localName !== 'r' && ch.localName !== 'fld') return;
            const tNode = getXmlChild(ch, 't');
            if (!tNode || !tNode.textContent) return;
            hasContent = true;

            const span = iframeDoc.createElement('span');
            const rPr = getXmlChild(ch, 'rPr');
            const szRaw = rPr && rPr.getAttribute('sz') ? parseFloat(rPr.getAttribute('sz')) / 100 : defaultSizePt;
            const fontPx = Math.max(8, szRaw * ptScale);
            span.style.fontSize = `${fontPx.toFixed(1)}px`;
            if (rPr && rPr.getAttribute('b') === '1') span.style.fontWeight = '700';
            if (rPr && rPr.getAttribute('i') === '1') span.style.fontStyle = 'italic';
            if (rPr && rPr.getAttribute('u') && rPr.getAttribute('u') !== 'none') span.style.textDecoration = 'underline';

            const clr = rPr ? resolvePptxFillCss(rPr, themeColors, null, null) : null;
            span.style.color = (clr && clr !== 'transparent') ? clr : defaultColor;

            const latin = rPr && getXmlChild(rPr, 'latin');
            if (latin && latin.getAttribute('typeface')) {
              const tf = latin.getAttribute('typeface');
              if (tf === '+mj-lt') span.style.fontFamily = `'${themeFonts.major}', 'Calibri', Arial, sans-serif`;
              else if (tf === '+mn-lt') span.style.fontFamily = `'${themeFonts.minor}', 'Calibri', Arial, sans-serif`;
              else span.style.fontFamily = `'${tf}', 'Calibri', Arial, sans-serif`;
            }
            span.textContent = tNode.textContent;
            pEl.appendChild(span);
          });

          if (!hasContent) {
            pEl.innerHTML = '&nbsp;';
            pEl.style.fontSize = `${Math.max(8, defaultSizePt * ptScale * 0.6).toFixed(1)}px`;
          }
          targetEl.appendChild(pEl);
        });
      };

      const renderShapeTree = (treeEl, parentDom, relsMap, phMap, offsetX, offsetY, grpScaleX, grpScaleY) => {
        if (!treeEl) return;
        Array.from(treeEl.children).forEach(node => {
          const ln = node.localName;

          if (ln === 'grpSp') {
            const grpSpPr = getXmlChild(node, 'grpSpPr');
            const xfrm = getXmlChild(grpSpPr, 'xfrm');
            if (!xfrm) {
              renderShapeTree(node, parentDom, relsMap, phMap, offsetX, offsetY, grpScaleX, grpScaleY);
              return;
            }
            const off = getXmlChild(xfrm, 'off');
            const ext = getXmlChild(xfrm, 'ext');
            const chOff = getXmlChild(xfrm, 'chOff');
            const chExt = getXmlChild(xfrm, 'chExt');
            const gx = (parseFloat(off?.getAttribute('x') || '0') || 0) * grpScaleX + offsetX;
            const gy = (parseFloat(off?.getAttribute('y') || '0') || 0) * grpScaleY + offsetY;
            const gw = (parseFloat(ext?.getAttribute('cx') || '0') || 0) * grpScaleX;
            const gh = (parseFloat(ext?.getAttribute('cy') || '0') || 0) * grpScaleY;
            const cx0 = parseFloat(chOff?.getAttribute('x') || '0') || 0;
            const cy0 = parseFloat(chOff?.getAttribute('y') || '0') || 0;
            const cw = parseFloat(chExt?.getAttribute('cx') || '0') || 0;
            const ch = parseFloat(chExt?.getAttribute('cy') || '0') || 0;
            const nextSX = cw > 0 && gw > 0 ? gw / cw : grpScaleX;
            const nextSY = ch > 0 && gh > 0 ? gh / ch : grpScaleY;

            const grpDiv = iframeDoc.createElement('div');
            grpDiv.className = 'pptx-shape';
            grpDiv.style.left = `${gx.toFixed(1)}px`;
            grpDiv.style.top = `${gy.toFixed(1)}px`;
            grpDiv.style.width = `${Math.max(1, gw).toFixed(1)}px`;
            grpDiv.style.height = `${Math.max(1, gh).toFixed(1)}px`;
            const rot = (parseFloat(xfrm.getAttribute('rot') || '0') || 0) / 60000;
            if (Math.abs(rot) > 0.1) grpDiv.style.transform = `rotate(${rot.toFixed(2)}deg)`;
            parentDom.appendChild(grpDiv);
            renderShapeTree(node, grpDiv, relsMap, phMap, -cx0 * nextSX, -cy0 * nextSY, nextSX, nextSY);
            return;
          }

          if (ln === 'pic') {
            const spPr = getXmlChild(node, 'spPr');
            const box = parsePptxXfrm(getXmlChild(spPr, 'xfrm'), grpScaleX, grpScaleY);
            if (!box || box.w <= 1 || box.h <= 1) return;
            const blipFill = getXmlChild(node, 'blipFill');
            const blip = getXmlChild(blipFill, 'blip');
            const rId = pickBestBlipRid(blip, relsMap);
            const rel = rId && relsMap[rId];
            const url = rel && imageUrlCache.get(rel.fullPath);
            if (!url) return;

            const wrap = iframeDoc.createElement('div');
            wrap.className = 'pptx-shape';
            wrap.style.left = `${(box.x + offsetX).toFixed(1)}px`;
            wrap.style.top = `${(box.y + offsetY).toFixed(1)}px`;
            wrap.style.width = `${box.w.toFixed(1)}px`;
            wrap.style.height = `${box.h.toFixed(1)}px`;
            wrap.style.overflow = 'hidden';
            const tf = buildPptxTransformCss(box);
            if (tf) wrap.style.transform = tf;

            const prstGeom = getXmlChild(spPr, 'prstGeom');
            const prst = prstGeom ? prstGeom.getAttribute('prst') : '';
            if (prst === 'ellipse' || prst === 'oval') wrap.style.borderRadius = '50%';
            else if (prst === 'roundRect') wrap.style.borderRadius = '10px';

            const img = iframeDoc.createElement('img');
            img.src = url;
            img.style.cssText = 'width:100%;height:100%;object-fit:fill;display:block;';
            wrap.appendChild(img);
            parentDom.appendChild(wrap);
            return;
          }

          if (ln === 'cxnSp') {
            const spPr = getXmlChild(node, 'spPr');
            const box = parsePptxXfrm(getXmlChild(spPr, 'xfrm'), grpScaleX, grpScaleY);
            if (!box) return;
            const lnEl = getXmlChild(spPr, 'ln');
            const stroke = resolvePptxFillCss(lnEl, themeColors, null, null) || '#475569';
            const sw = lnEl && lnEl.getAttribute('w') ? Math.max(1, parseFloat(lnEl.getAttribute('w')) * scaleX) : 1.5;
            const svg = iframeDoc.createElementNS('http://www.w3.org/2000/svg', 'svg');
            svg.setAttribute('class', 'pptx-shape');
            const w = Math.max(sw * 2, box.w);
            const h = Math.max(sw * 2, box.h);
            svg.style.left = `${(box.x + offsetX).toFixed(1)}px`;
            svg.style.top = `${(box.y + offsetY).toFixed(1)}px`;
            svg.style.width = `${w.toFixed(1)}px`;
            svg.style.height = `${h.toFixed(1)}px`;
            const line = iframeDoc.createElementNS('http://www.w3.org/2000/svg', 'line');
            line.setAttribute('x1', box.flipH ? String(w) : '0');
            line.setAttribute('y1', box.flipV ? String(h) : '0');
            line.setAttribute('x2', box.flipH ? '0' : String(w));
            line.setAttribute('y2', box.flipV ? '0' : String(h));
            line.setAttribute('stroke', stroke === 'transparent' ? '#475569' : stroke);
            line.setAttribute('stroke-width', sw.toFixed(1));
            svg.appendChild(line);
            parentDom.appendChild(svg);
            return;
          }

          if (ln === 'graphicFrame') {
            const xfrm = getXmlChild(node, 'xfrm');
            const box = parsePptxXfrm(xfrm, grpScaleX, grpScaleY);
            if (!box || box.w <= 10 || box.h <= 10) return;
            const tblNode = Array.from(node.getElementsByTagName('*')).find(el => el.localName === 'tbl');
            if (!tblNode) return;

            const wrap = iframeDoc.createElement('div');
            wrap.className = 'pptx-shape';
            wrap.style.left = `${(box.x + offsetX).toFixed(1)}px`;
            wrap.style.top = `${(box.y + offsetY).toFixed(1)}px`;
            wrap.style.width = `${box.w.toFixed(1)}px`;
            wrap.style.height = `${box.h.toFixed(1)}px`;
            wrap.style.overflow = 'hidden';

            const tbl = iframeDoc.createElement('table');
            tbl.className = 'pptx-tbl';
            const grid = getXmlChild(tblNode, 'tblGrid');
            const cols = getXmlChildren(grid, 'gridCol');
            const totalGridW = cols.reduce((s, c) => s + (parseFloat(c.getAttribute('w') || '0') || 0), 0);
            if (cols.length && totalGridW > 0) {
              const cg = iframeDoc.createElement('colgroup');
              cols.forEach(c => {
                const colEl = iframeDoc.createElement('col');
                colEl.style.width = `${(((parseFloat(c.getAttribute('w') || '0') || 0) / totalGridW) * 100).toFixed(2)}%`;
                cg.appendChild(colEl);
              });
              tbl.appendChild(cg);
            }

            const tbody = iframeDoc.createElement('tbody');
            getXmlChildren(tblNode, 'tr').forEach((trNode, rIdx) => {
              const tr = iframeDoc.createElement('tr');
              const trH = parseFloat(trNode.getAttribute('h') || '0') * scaleY;
              if (trH > 0) tr.style.height = `${trH.toFixed(1)}px`;
              getXmlChildren(trNode, 'tc').forEach(tcNode => {
                if (tcNode.getAttribute('hMerge') === '1' || tcNode.getAttribute('vMerge') === '1') return;
                const td = iframeDoc.createElement('td');
                const gs = parseInt(tcNode.getAttribute('gridSpan') || '1', 10);
                const rs = parseInt(tcNode.getAttribute('rowSpan') || '1', 10);
                if (gs > 1) td.colSpan = gs;
                if (rs > 1) td.rowSpan = rs;
                const tcPr = getXmlChild(tcNode, 'tcPr');
                const bg = resolvePptxFillCss(tcPr, themeColors, relsMap, imageUrlCache);
                if (bg && bg !== 'transparent') td.style.background = bg;
                else if (rIdx === 0) td.style.background = '#f1f5f9';
                const txBody = getXmlChild(tcNode, 'txBody');
                if (txBody) {
                  const inner = iframeDoc.createElement('div');
                  renderTextBody(txBody, inner, 12, '#0f172a');
                  inner.style.padding = '0';
                  td.appendChild(inner);
                }
                tr.appendChild(td);
              });
              tbody.appendChild(tr);
            });
            tbl.appendChild(tbody);
            wrap.appendChild(tbl);
            parentDom.appendChild(wrap);
            return;
          }

          if (ln === 'sp') {
            const spPr = getXmlChild(node, 'spPr');
            const ph = getPlaceholderKey(node);
            let box = parsePptxXfrm(getXmlChild(spPr, 'xfrm'), grpScaleX, grpScaleY);
            if (!box && ph && phMap) {
              box = phMap.get(ph.key) || phMap.get(ph.type) || null;
            }
            if (!box || box.w <= 1 || box.h <= 1) return;

            const txBody = getXmlChild(node, 'txBody');
            const fill = resolvePptxFillCss(spPr, themeColors, relsMap, imageUrlCache);
            const lnEl = getXmlChild(spPr, 'ln');
            const borderClr = lnEl ? resolvePptxFillCss(lnEl, themeColors, null, null) : null;
            const hasText = !!(txBody && txBody.textContent && txBody.textContent.trim().length > 0);
            if (!hasText && (!fill || fill === 'transparent') && (!borderClr || borderClr === 'transparent')) return;

            const div = iframeDoc.createElement('div');
            div.className = 'pptx-shape';
            div.style.left = `${(box.x + offsetX).toFixed(1)}px`;
            div.style.top = `${(box.y + offsetY).toFixed(1)}px`;
            div.style.width = `${box.w.toFixed(1)}px`;
            div.style.height = `${box.h.toFixed(1)}px`;
            const tf = buildPptxTransformCss(box);
            if (tf) div.style.transform = tf;

            if (fill && fill !== 'transparent') div.style.background = fill;
            if (borderClr && borderClr !== 'transparent') {
              const bw = lnEl && lnEl.getAttribute('w') ? Math.max(1, parseFloat(lnEl.getAttribute('w')) * scaleX) : 1;
              div.style.border = `${bw.toFixed(1)}px solid ${borderClr}`;
            }

            const prstGeom = getXmlChild(spPr, 'prstGeom');
            const prst = prstGeom ? prstGeom.getAttribute('prst') : '';
            if (prst === 'ellipse' || prst === 'oval') div.style.borderRadius = '50%';
            else if (prst === 'roundRect') div.style.borderRadius = '10px';

            if (txBody) {
              const isTitle = ph && (ph.type === 'title' || ph.type === 'ctrTitle');
              const isSub = ph && ph.type === 'subTitle';
              const defSz = isTitle ? 32 : (isSub ? 20 : 16);
              renderTextBody(txBody, div, defSz, `#${themeColors.dk1 || '0f172a'}`);
            }
            parentDom.appendChild(div);
          }
        });
      };

      const totalPages = Math.ceil(slidePaths.length / spec.perPage);
      let currentPageEl = null;

      for (let i = 0; i < slidePaths.length; i++) {
        if (i % spec.perPage === 0) {
          currentPageEl = iframeDoc.createElement('section');
          currentPageEl.className = 'pptx-page';
          mount.appendChild(currentPageEl);
        }

        const pct = 20 + Math.round(((i + 1) / slidePaths.length) * 35);
        setP(pct, `Menyiapkan slide ${i + 1} dari ${slidePaths.length}...`);

        const sPath = slidePaths[i];
        const sDoc = await loadXmlCached(sPath);
        const sRels = await loadRelsCached(sPath);

        const layoutRel = Object.values(sRels).find(r => /\/slideLayout$/i.test(r.type));
        const layoutDoc = layoutRel ? await loadXmlCached(layoutRel.fullPath) : null;
        const layoutRels = layoutRel ? await loadRelsCached(layoutRel.fullPath) : {};
        const masterRel = Object.values(layoutRels).find(r => /\/slideMaster$/i.test(r.type));
        const masterDoc = masterRel ? await loadXmlCached(masterRel.fullPath) : null;
        const masterRels = masterRel ? await loadRelsCached(masterRel.fullPath) : {};

        const phMap = extractPlaceholderMap(masterDoc, scaleX, scaleY);
        extractPlaceholderMap(layoutDoc, scaleX, scaleY).forEach((v, k) => phMap.set(k, v));

        const stage = iframeDoc.createElement('div');
        stage.className = 'pptx-slide-stage';
        if (slotScale !== 1) {
          stage.style.transform = `scale(${slotScale.toFixed(4)})`;
        }

        const getBgCss = (docXml, rels) => {
          if (!docXml) return null;
          const cSld = getXmlChild(docXml.documentElement, 'cSld');
          const bg = getXmlChild(cSld, 'bg');
          if (!bg) return null;
          const bgPr = getXmlChild(bg, 'bgPr');
          if (bgPr) return resolvePptxFillCss(bgPr, themeColors, rels, imageUrlCache);
          const bgRef = getXmlChild(bg, 'bgRef');
          if (bgRef) return resolvePptxColorNode(bgRef, themeColors);
          return null;
        };
        const bgCss = getBgCss(sDoc, sRels) || getBgCss(layoutDoc, layoutRels) || getBgCss(masterDoc, masterRels) || '#ffffff';
        stage.style.background = bgCss;

        const cSld = sDoc && getXmlChild(sDoc.documentElement, 'cSld');
        const spTree = cSld && getXmlChild(cSld, 'spTree');
        renderShapeTree(spTree, stage, sRels, phMap, 0, 0, scaleX, scaleY);

        const frame = iframeDoc.createElement('div');
        frame.className = 'pptx-slide-frame';
        frame.style.width = `${frameW}px`;
        frame.style.height = `${frameH}px`;
        frame.appendChild(stage);

        const slot = iframeDoc.createElement('div');
        slot.className = 'pptx-slot';
        slot.appendChild(frame);
        if (spec.perPage > 1 && showSlideNum) {
          const numLbl = iframeDoc.createElement('div');
          numLbl.className = 'pptx-slot-num';
          numLbl.textContent = `Slide ${i + 1}`;
          slot.appendChild(numLbl);
        }
        currentPageEl.appendChild(slot);

        if (i % 4 === 3) await yieldUI(0);
      }

      const pendingImgs = Array.from(iframeDoc.querySelectorAll('img')).filter(im => !im.complete).map(im =>
        new Promise(res => {
          let done = false;
          const fin = () => { if (!done) { done = true; res(); } };
          im.addEventListener('load', fin, { once: true });
          im.addEventListener('error', fin, { once: true });
        })
      );
      if (pendingImgs.length) {
        await Promise.race([Promise.all(pendingImgs), yieldUI(2500)]);
      }

      await waitNextPaint(100);
      const pageEls = Array.from(iframeDoc.querySelectorAll('section.pptx-page'));
      iframe.style.width = `${Math.max(spec.pageW + 80, 1200)}px`;
      iframe.style.height = `${Math.max(spec.pageH + 80, 1200)}px`;

      return { iframe, pageEls, slideCount: slidePaths.length, totalPages, spec };
    } catch (err) {
      iframe.remove();
      throw err;
    }
  }

  function applyPptxPdfPreviewBoxStyle(spec, mobile) {
    if (!pptxPdfPrev) return;
    const isLand = spec.wPt > spec.hPt + 20;
    const pad = mobile ? 9 : 14;
    pptxPdfPrev.style.padding = `${pad}px`;
    pptxPdfPrev.style.whiteSpace = 'normal';
    pptxPdfPrev.style.overflowY = 'auto';
    pptxPdfPrev.style.scrollSnapType = 'y proximity';
    const measuredW = pptxPdfPrev.clientWidth || (mobile ? 320 : 500);
    const innerW = Math.max(200, measuredW - pad * 2 - 2);
    const onePageH = Math.round(innerW * (spec.hPt / Math.max(1, spec.wPt))) + pad * 2 + 12;
    const minH = isLand ? 240 : (mobile ? 460 : 560);
    const maxH = isLand ? 520 : (mobile ? 640 : 840);
    pptxPdfPrev.style.maxHeight = `${Math.max(minH, Math.min(maxH, onePageH))}px`;
  }

  pptxModePills.forEach(p => {
    p.addEventListener('click', () => {
      pptxModePills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      pptxMode = p.dataset.mode;
      if (pptxOptComp) pptxOptComp.classList.toggle('hidden', pptxMode !== 'compress');
      if (pptxOptPdf) pptxOptPdf.classList.toggle('hidden', pptxMode !== 'to-pdf');
      if (pptxOptImg) pptxOptImg.classList.toggle('hidden', pptxMode !== 'extract-img');
      if (pptxOptTxt) pptxOptTxt.classList.toggle('hidden', pptxMode !== 'extract-txt');
      if (pptxMode !== 'to-pdf') clearPptxPrintIframe();
      revokeTrackedPreviewUrls(pptxPreviewUrls);
      pptxGallery.innerHTML = '';
      pptxGallery.classList.add('hidden');
      pptxTextPrev.textContent = '';
      pptxTextPrev.classList.add('hidden');
      if (pptxPdfPrev) {
        pptxPdfPrev.innerHTML = '';
        pptxPdfPrev.classList.add('hidden');
      }
      pptxResBody.classList.add('hidden');
      pptxResEmpty.classList.remove('hidden');
      pptxBtnLabel.textContent =
        pptxMode === 'compress' ? 'Kompres PPTX' :
        pptxMode === 'to-pdf' ? 'Konversi ke PDF' :
        pptxMode === 'extract-img' ? 'Ekstrak Semua Gambar' : 'Ekstrak Teks Slide';
      if (pptxDirectPrintBtn) {
        pptxDirectPrintBtn.disabled = (pptxMode !== 'to-pdf' || !pptxFile);
      }
      updatePptxSlideNumToggleVisibility();
    });
  });

  pptxPdfLayoutPills.forEach(p => {
    p.addEventListener('click', () => {
      pptxPdfLayoutPills.forEach(x => x.classList.remove('active'));
      p.classList.add('active');
      pptxPdfLayout = parseInt(p.dataset.layout, 10) || 1;
      clearPptxPrintIframe();
      updatePptxSlideNumToggleVisibility();
    });
  });

  if (pptxSlideNumCheck) {
    pptxSlideNumCheck.addEventListener('change', () => {
      clearPptxPrintIframe();
    });
  }
  updatePptxSlideNumToggleVisibility();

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
    clearPptxPrintIframe();
    pptxFile = f;
    pptxFilename.textContent = `${f.name} (${FT.formatBytes(f.size)})`;
    pptxDropEmpty.classList.add('hidden');
    pptxDropSel.classList.remove('hidden');
    pptxBtn.disabled = false;
    if (pptxDirectPrintBtn) {
      pptxDirectPrintBtn.disabled = (pptxMode !== 'to-pdf');
    }
  });

  if (pptxPrintPdfBtn) {
    pptxPrintPdfBtn.addEventListener('click', () => {
      triggerIframePrint(activePptxIframe, activePptxBaseName);
    });
  }

  if (pptxDirectPrintBtn) {
    pptxDirectPrintBtn.addEventListener('click', async () => {
      if (!pptxFile) return;
      const baseName = pptxFile.name.replace(/\.pptx$/i, '');
      const showNum = pptxSlideNumCheck ? pptxSlideNumCheck.checked : true;
      const layoutKey = `${pptxPdfLayout}:${showNum ? 1 : 0}`;

      if (activePptxIframe && activePptxFileRef === pptxFile && activePptxLayoutKey === layoutKey && activePptxIframe.contentDocument) {
        triggerIframePrint(activePptxIframe, activePptxBaseName);
        return;
      }

      pptxDirectPrintBtn.disabled = true;
      pptxBtn.disabled = true;
      const setP = (pct, txt) => {
        pptxProgWrap.classList.remove('hidden');
        pptxProgFill.style.width = `${pct}%`;
        pptxProgText.textContent = txt;
      };

      try {
        clearPptxPrintIframe();
        const rendered = await renderPptxToIsolatedIframe(pptxFile, baseName, pptxPdfLayout, showNum, setP);
        activePptxIframe = rendered.iframe;
        activePptxBaseName = baseName;
        activePptxFileRef = pptxFile;
        activePptxLayoutKey = layoutKey;
        setP(100, 'Membuka dialog cetak PDF vektor...');
        pptxProgWrap.classList.add('hidden');
        triggerIframePrint(activePptxIframe, activePptxBaseName);
      } catch (err) {
        console.error(err);
        FT.toast('Gagal menyiapkan cetak vektor PPTX: ' + err.message);
      } finally {
        pptxProgWrap.classList.add('hidden');
        pptxBtn.disabled = !pptxFile;
        pptxDirectPrintBtn.disabled = (pptxMode !== 'to-pdf' || !pptxFile);
      }
    });
  }

  pptxBtn.addEventListener('click', async () => {
    if (!pptxFile) return;
    pptxBtn.disabled = true;
    if (pptxDirectPrintBtn) pptxDirectPrintBtn.disabled = true;
    revokeTrackedPreviewUrls(pptxPreviewUrls);
    pptxGallery.classList.add('hidden');
    pptxGallery.innerHTML = '';
    pptxTextPrev.classList.add('hidden');
    if (pptxPdfPrev) {
      pptxPdfPrev.classList.add('hidden');
      pptxPdfPrev.innerHTML = '';
    }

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
        setP(95, 'Menyiapkan pratinjau slide & media...');
        if (res.mediaSamples && res.mediaSamples.length) {
          pptxGallery.classList.remove('hidden');
          res.mediaSamples.forEach(s => {
            const url = URL.createObjectURL(s.blob);
            pptxPreviewUrls.push(url);
            const item = document.createElement('div');
            item.className = 'gallery-item';
            const img = document.createElement('img');
            img.src = url;
            img.alt = s.name;
            const cap = document.createElement('span');
            cap.style.cssText = 'display:block;font-size:0.7rem;color:var(--text-muted);padding:0.25rem;text-align:center;word-break:break-word;';
            cap.textContent = s.compressed
              ? `${FT.formatBytes(s.origSize)} → ${FT.formatBytes(s.newSize)}`
              : s.name;
            item.appendChild(img);
            item.appendChild(cap);
            pptxGallery.appendChild(item);
          });
        }
        try {
          const outZip = await safeLoadZip(res.blob);
          const slideInfo = await extractPptxSlideTexts(outZip, 15);
          pptxTextPrev.textContent = `Pratinjau Teks Slide (${slideInfo.totalSlides} slide):\n\n${slideInfo.text}`;
          pptxTextPrev.classList.remove('hidden');
        } catch (_) {}
        showPptxResult(res.blob, pptxFile.size, `${baseName}-compressed.pptx`, `${res.compressedCount}/${res.totalMedia} media dikompres`);
      } else if (pptxMode === 'to-pdf') {
        if (!window.html2canvas || !window.PDFLib) {
          throw new Error('Library konversi PDF (html2canvas / pdf-lib) belum termuat.');
        }

        const showNum = pptxSlideNumCheck ? pptxSlideNumCheck.checked : true;
        const layoutKey = `${pptxPdfLayout}:${showNum ? 1 : 0}`;
        let rendered;

        if (activePptxIframe && activePptxFileRef === pptxFile && activePptxLayoutKey === layoutKey && activePptxIframe.contentDocument) {
          const pageEls = Array.from(activePptxIframe.contentDocument.querySelectorAll('section.pptx-page'));
          const slideCount = activePptxIframe.contentDocument.querySelectorAll('.pptx-slide-stage').length;
          const firstStage = activePptxIframe.contentDocument.querySelector('.pptx-slide-stage');
          const sW = firstStage ? (parseFloat(firstStage.style.width) || 960) : 960;
          const sH = firstStage ? (parseFloat(firstStage.style.height) || 540) : 540;
          rendered = { iframe: activePptxIframe, pageEls, slideCount, totalPages: pageEls.length, spec: getPptxLayoutSpec(pptxPdfLayout, sW, sH) };
        } else {
          clearPptxPrintIframe();
          rendered = await renderPptxToIsolatedIframe(pptxFile, baseName, pptxPdfLayout, showNum, setP);
          activePptxIframe = rendered.iframe;
          activePptxBaseName = baseName;
          activePptxFileRef = pptxFile;
          activePptxLayoutKey = layoutKey;
        }

        const { pageEls, slideCount, spec } = rendered;
        const mobile = isMobileDevice();
        const usePng = pageEls.length <= 8;
        const jpegQ = pageEls.length > 20 ? 0.8 : 0.88;
        const baseScale = pageEls.length <= 12 ? (mobile ? 1.6 : 2) : (mobile ? 1.25 : 1.5);
        const maxPixels = mobile ? 5000000 : 10000000;
        const MAX_PREVIEWS = mobile ? 6 : 10;

        const pdfDoc = await window.PDFLib.PDFDocument.create();
        const previewFrag = document.createDocumentFragment();
        let previewCount = 0;

        for (let i = 0; i < pageEls.length; i++) {
          const el = pageEls[i];
          setP(56 + Math.round(((i + 1) / pageEls.length) * 36), `Merender halaman PDF ${i + 1} dari ${pageEls.length}...`);

          const safeScale = Math.max(
            1.0,
            Math.min(baseScale, Math.sqrt(maxPixels / Math.max(1, spec.pageW * spec.pageH)))
          );

          const canvas = await window.html2canvas(el, {
            scale: safeScale,
            useCORS: true,
            allowTaint: false,
            backgroundColor: '#ffffff',
            imageTimeout: 2500,
            logging: false,
            x: 0,
            y: 0,
            scrollX: 0,
            scrollY: 0,
            width: spec.pageW,
            height: spec.pageH,
            windowWidth: spec.pageW + 80,
            windowHeight: spec.pageH + 80,
            onclone: (clonedDoc) => {
              clonedDoc.querySelectorAll('section.pptx-page').forEach((sec, idx) => {
                if (idx !== i) sec.style.display = 'none';
              });
            }
          });

          const blob = await new Promise(r =>
            usePng ? canvas.toBlob(r, 'image/png') : canvas.toBlob(r, 'image/jpeg', jpegQ)
          );
          if (!blob) {
            throw new Error(`Memori browser tidak cukup pada halaman ${i + 1}. Gunakan tombol Cetak / Simpan PDF (Vektor).`);
          }
          const bytes = await blob.arrayBuffer();
          const pdfImg = usePng ? await pdfDoc.embedPng(bytes) : await pdfDoc.embedJpg(bytes);
          const pg = pdfDoc.addPage([spec.wPt, spec.hPt]);
          pg.drawImage(pdfImg, { x: 0, y: 0, width: spec.wPt, height: spec.hPt });

          if (previewCount < MAX_PREVIEWS) {
            const thumb = document.createElement('img');
            thumb.src = canvas.toDataURL('image/jpeg', 0.72);
            thumb.alt = `Halaman PDF ${i + 1}`;
            thumb.style.cssText =
              'width:100%;max-width:100%;height:auto;display:block;margin:0 auto 12px;border:1px solid #cbd5e1;border-radius:6px;background:#fff;box-shadow:0 2px 6px rgba(15,23,42,0.06);scroll-snap-align:start;box-sizing:border-box;';
            previewFrag.appendChild(thumb);
            previewCount++;
          }

          canvas.width = 0;
          canvas.height = 0;
          await yieldUI(mobile ? 16 : 0);
        }

        if (pageEls.length > previewCount) {
          const note = document.createElement('p');
          note.style.cssText = 'text-align:center;font-size:0.8rem;color:#64748b;margin:0.5rem 0 0;';
          note.textContent = `+ ${pageEls.length - previewCount} halaman lainnya tersedia di file PDF unduhan.`;
          previewFrag.appendChild(note);
        } else {
          const imgsInFrag = previewFrag.querySelectorAll('img');
          if (imgsInFrag.length) imgsInFrag[imgsInFrag.length - 1].style.marginBottom = '0';
        }

        setP(95, 'Menyusun file PDF akhir...');
        const pdfBytes = await pdfDoc.save();
        const pdfBlob = new Blob([pdfBytes], { type: 'application/pdf' });

        const layoutSuffix = pptxPdfLayout === 1 ? '' : `-${pptxPdfLayout}up`;
        const layoutLabel = pptxPdfLayout === 1 ? '1 slide/hal.' : `${pptxPdfLayout} slide/hal.`;
        if (pptxPdfPrev) {
          pptxPdfPrev.appendChild(previewFrag);
          pptxPdfPrev.classList.remove('hidden');
        }
        showPptxResult(pdfBlob, pptxFile.size, `${baseName}${layoutSuffix}.pdf`, `${slideCount} slide → ${pageEls.length} hal. (${layoutLabel})`);
        applyPptxPdfPreviewBoxStyle(spec, mobile);
        pptxBanner.innerHTML = `&#10004; ${slideCount} slide berhasil dikonversi menjadi ${pageEls.length} halaman PDF (${layoutLabel}). Untuk teks vektor yang bisa diseleksi, klik <strong>Cetak / Simpan PDF (Vektor)</strong> di bawah.`;
      } else if (pptxMode === 'extract-img') {
        setP(20, 'Mencari gambar di dalam slide...');
        const zip = await safeLoadZip(pptxFile);
        const mediaPaths = Object.keys(zip.files).filter(n =>
          n.startsWith('ppt/media/') &&
          !zip.files[n].dir &&
          !n.includes('..') &&
          !n.includes('\\') &&
          /\.(jpe?g|png|gif|webp|svg)$/i.test(n)
        );
        if (!mediaPaths.length) {
          FT.toast('Tidak ada gambar yang ditemukan di dalam PPTX ini.');
          return;
        }
        const outZip = new window.JSZip();
        const usedNames = new Set();
        pptxGallery.classList.remove('hidden');
        for (let i = 0; i < mediaPaths.length; i++) {
          setP(25 + (i / mediaPaths.length) * 65, `Mengekstrak gambar ${i + 1}/${mediaPaths.length}...`);
          const blob = await zip.files[mediaPaths[i]].async('blob');
          const rawFname = mediaPaths[i].split('/').pop() || `image_${i + 1}`;
          let fname = rawFname.replace(/[^a-zA-Z0-9._-]/g, '_') || `image_${i + 1}`;
          if (usedNames.has(fname.toLowerCase())) {
            const dotIdx = fname.lastIndexOf('.');
            fname = dotIdx > 0
              ? `${fname.slice(0, dotIdx)}_${i + 1}${fname.slice(dotIdx)}`
              : `${fname}_${i + 1}`;
          }
          usedNames.add(fname.toLowerCase());
          outZip.file(fname, blob);
          const url = URL.createObjectURL(blob);
          pptxPreviewUrls.push(url);
          const item = document.createElement('div');
          item.className = 'gallery-item';
          const img = document.createElement('img');
          img.src = url;
          img.alt = fname;
          const link = document.createElement('a');
          link.href = url;
          link.download = fname;
          link.textContent = fname;
          item.appendChild(img);
          item.appendChild(link);
          pptxGallery.appendChild(item);
        }
        const zipBlob = await outZip.generateAsync({ type: 'blob' });
        showPptxResult(zipBlob, pptxFile.size, `${baseName}-gambar.zip`, `${mediaPaths.length} gambar`);
        pptxBanner.innerHTML = `&#10004; Berhasil mengekstrak ${mediaPaths.length} gambar dari presentasi!`;
      } else {
        setP(30, 'Membaca teks dari setiap slide...');
        const zip = await safeLoadZip(pptxFile);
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
      pptxBtn.disabled = !pptxFile;
      if (pptxDirectPrintBtn) {
        pptxDirectPrintBtn.disabled = (pptxMode !== 'to-pdf' || !pptxFile);
      }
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
    if (window.FileTools && window.FileTools.revealResult) window.FileTools.revealResult(pptxResBody);
    if (pptxPrintPdfBtn) {
      pptxPrintPdfBtn.classList.toggle('hidden', !(pptxMode === 'to-pdf' && activePptxIframe));
    }
  }
})();
