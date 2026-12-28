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
    const baseZip = await window.JSZip.loadAsync(await fileList[0].arrayBuffer());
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

      const srcZip = await window.JSZip.loadAsync(await fileList[k].arrayBuffer());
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
            const mediaEntry = srcZip.file(`word/${cleanTarget}`);
            if (mediaEntry) {
              const origName = cleanTarget.split('/').pop();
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

  function escapeHtmlTitle(str) {
    return String(str || 'dokumen')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  function clearPrintIframe() {
    if (activePrintIframe) {
      activePrintIframe.remove();
      activePrintIframe = null;
    }
    activePrintFileRef = null;
    activePrintBaseName = 'dokumen';
    if (docxPrintPdfBtn) docxPrintPdfBtn.classList.add('hidden');
  }

  function getPageSizeCss(sectionEl) {
    const wPx = Math.max(sectionEl.offsetWidth || 794, 200);
    const hPx = Math.max(sectionEl.offsetHeight || 1123, 200);
    const wPt = +(wPx * 0.75).toFixed(1);
    const hPt = +(hPx * 0.75).toFixed(1);
    const near = (a, b) => Math.abs(a - b) <= 10;

    if (near(wPt, 595.3) && near(hPt, 841.9)) return { sizeCss: 'A4 portrait', wPt: 595.3, hPt: 841.9 };
    if (near(wPt, 841.9) && near(hPt, 595.3)) return { sizeCss: 'A4 landscape', wPt: 841.9, hPt: 595.3 };
    if (near(wPt, 612) && near(hPt, 792)) return { sizeCss: 'letter portrait', wPt: 612, hPt: 792 };
    if (near(wPt, 792) && near(hPt, 612)) return { sizeCss: 'letter landscape', wPt: 792, hPt: 612 };
    return { sizeCss: `${wPt}pt ${hPt}pt`, wPt, hPt };
  }

  function injectVectorPrintStyles(iframe, pageEls) {
    const iframeDoc = iframe && iframe.contentDocument;
    if (!iframeDoc || !pageEls.length) return;

    const oldStyle = iframeDoc.getElementById('docx-print-rules');
    if (oldStyle) oldStyle.remove();

    const pageSize = getPageSizeCss(pageEls[0]);
    let perPageRules = '';

    pageEls.forEach((el, idx) => {
      el.setAttribute('data-print-page', String(idx));
      const elH = Math.ceil(el.offsetHeight || 0);
      const elWPt = Math.ceil((el.offsetWidth || 794) * 0.75);
      const elHPt = elH * 0.75;

      // Kurangi 2pt hanya bila isi pas satu halaman agar tidak muncul halaman kosong ekstra
      if (Math.abs(elHPt - pageSize.hPt) <= 6 && el.scrollHeight <= elH + 2) {
        perPageRules += `section.docx[data-print-page="${idx}"] { min-height: ${Math.max(100, pageSize.hPt - 2).toFixed(1)}pt !important; }\n`;
      }
      if (Math.abs(elWPt - pageSize.wPt) > 10) {
        perPageRules += `section.docx[data-print-page="${idx}"] { width: ${elWPt}pt !important; }\n`;
      }
    });

    const printStyle = iframeDoc.createElement('style');
    printStyle.id = 'docx-print-rules';
    printStyle.textContent = `
      @page {
        size: ${pageSize.sizeCss};
        margin: 0;
      }
      @media print {
        html, body {
          margin: 0 !important;
          padding: 0 !important;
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
        }
        section.docx {
          margin: 0 !important;
          box-shadow: none !important;
          border: none !important;
          overflow: visible !important;
          overflow-x: clip !important;
          break-after: page;
          page-break-after: always;
          break-inside: avoid;
          page-break-inside: avoid;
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

  async function readDocxSectionMarginsPx(arrayBuffer) {
    if (!window.JSZip) return [];
    try {
      const zip = await window.JSZip.loadAsync(arrayBuffer);
      const docEntry = zip.file('word/document.xml');
      if (!docEntry) return [];
      const xmlText = await docEntry.async('text');
      const parser = new DOMParser();
      const doc = parser.parseFromString(xmlText, 'application/xml');
      const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
      const sectNodes = Array.from(doc.getElementsByTagName('*')).filter(el => el.localName === 'sectPr');
      const twipToPx = (val) => {
        const n = parseFloat(val);
        return Number.isFinite(n) ? (n / 1440) * 96 : null; // 1 in = 1440 twips = 96 px
      };
      const getAttr = (el, name) =>
        el.getAttribute(`w:${name}`) || el.getAttributeNS(W_NS, name) || el.getAttribute(name);

      return sectNodes.map(sect => {
        const pgMar = Array.from(sect.children).find(c => c.localName === 'pgMar');
        if (!pgMar) return null;
        return {
          top: twipToPx(getAttr(pgMar, 'top')),
          right: twipToPx(getAttr(pgMar, 'right')),
          bottom: twipToPx(getAttr(pgMar, 'bottom')),
          left: twipToPx(getAttr(pgMar, 'left')),
          header: twipToPx(getAttr(pgMar, 'header')),
          footer: twipToPx(getAttr(pgMar, 'footer'))
        };
      });
    } catch (e) {
      return [];
    }
  }

  function findFirstVisibleContentBlock(root, excludeEl, iframeWin) {
    if (!root) return null;
    const stack = Array.from(root.children);
    while (stack.length) {
      const el = stack.shift();
      if (!el || el === excludeEl) continue;
      const cs = iframeWin.getComputedStyle(el);
      if (cs.display === 'none' || cs.visibility === 'hidden') continue;
      const tag = (el.tagName || '').toLowerCase();
      if (tag === 'header' || tag === 'footer' || tag === 'style' || tag === 'script') continue;
      const hasImg = !!el.querySelector('img');
      const textLen = (el.textContent || '').replace(/\u00a0/g, ' ').trim().length;
      if (!hasImg && textLen === 0) continue;
      const rect = el.getBoundingClientRect();
      if (rect.height <= 0.5 || rect.width <= 0.5) continue;
      // Jika kontainer adalah <article> atau wrapper besar yang memiliki anak blok, telusuri anaknya
      if ((tag === 'article' || tag === 'div' || tag === 'section') && el.children.length > 0 && !el.closest('table')) {
        const childHit = findFirstVisibleContentBlock(el, excludeEl, iframeWin);
        if (childHit) return childHit;
      }
      return el;
    }
    return null;
  }

  function findNextVisibleBlockAfter(blockEl, stopRoot, iframeWin) {
    let cur = blockEl;
    while (cur && cur !== stopRoot) {
      let sib = cur.nextElementSibling;
      while (sib) {
        const cs = iframeWin.getComputedStyle(sib);
        if (cs.display !== 'none' && cs.visibility !== 'hidden') {
          const hasImg = !!sib.querySelector('img');
          const textLen = (sib.textContent || '').replace(/\u00a0/g, ' ').trim().length;
          const rect = sib.getBoundingClientRect();
          if ((hasImg || textLen > 0) && rect.height > 0.5) {
            if ((sib.tagName || '').toLowerCase() === 'article' && sib.children.length > 0) {
              const firstChild = findFirstVisibleContentBlock(sib, null, iframeWin);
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

  // Rapikan margin horizontal, skala aman, jarak atas, & jarak bawah kop surat berbasis gambar
  function normalizeKopSuratMargins(iframeDoc, iframeWin, pageEls, sectionMargins) {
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

      // 1. Cari kandidat gambar kop surat:
      //    a) Gambar lebar di dalam <header>
      //    b) Gambar banner kop surat di blok paling awal <article> (jika kop ditaruh di body)
      const candidates = [];
      const seenImgs = new Set();

      const headerEls = Array.from(sec.querySelectorAll('header'));
      headerEls.forEach(hdr => {
        Array.from(hdr.querySelectorAll('img')).forEach(img => {
          if (seenImgs.has(img)) return;
          const r = img.getBoundingClientRect();
          if (r.width >= Math.min(contentW * 0.65, secRectInit.width * 0.55) && r.height >= 20) {
            seenImgs.add(img);
            candidates.push({ img, inHeader: true, headerEl: hdr, blockEl: img.closest('table, p, div') || img });
          }
        });
      });

      const articleEl = sec.querySelector('article') || sec;
      const firstBlock = findFirstVisibleContentBlock(articleEl, null, iframeWin);
      if (firstBlock && !firstBlock.closest('header')) {
        const blockText = (firstBlock.textContent || '').replace(/\u00a0/g, ' ').trim();
        if (blockText.length <= 20) {
          Array.from(firstBlock.querySelectorAll('img')).forEach(img => {
            if (seenImgs.has(img)) return;
            const r = img.getBoundingClientRect();
            const aspect = r.height > 0 ? r.width / r.height : 0;
            const topFromSec = r.top - secRectInit.top;
            if (
              topFromSec <= curPadTop + 80 &&
              r.width >= contentW * 0.72 &&
              r.height >= 24 &&
              r.height <= 230 &&
              aspect >= 2.5
            ) {
              seenImgs.add(img);
              candidates.push({ img, inHeader: false, headerEl: null, blockEl: firstBlock });
            }
          });
        }
      }

      if (!candidates.length) return;

      // Margin aman minimum dari tepi kertas (~8mm pada A4, atau setengah margin dokumen bila sangat sempit)
      const minEdgePx = Math.min(30, Math.max(12, Math.min(padL, padR) * 0.5));
      const maxAllowedW = Math.max(100, secRectInit.width - minEdgePx * 2);

      candidates.forEach(({ img, inHeader, headerEl, blockEl }) => {
        // Lewati logo kecil di dalam tabel multi-kolom (kop berbasis tabel teks + logo)
        const parentCell = img.closest('td, th');
        const parentRow = parentCell ? parentCell.parentElement : null;
        const cellCount = parentRow ? parentRow.children.length : 0;
        if (cellCount > 1) return;

        // Buka pembatas overflow: hidden di elemen pembungkus hingga batas section.docx
        let anc = img.parentElement;
        while (anc && anc !== sec) {
          const ancCs = iframeWin.getComputedStyle(anc);
          if (ancCs.overflowX === 'hidden' || ancCs.overflow === 'hidden' || ancCs.overflowX === 'clip') {
            anc.style.overflow = 'visible';
          }
          anc = anc.parentElement;
        }

        // Tentukan apakah yang digeser adalah tabel 1-kolom pembungkus atau elemen <img> langsung
        const singleTable = (cellCount === 1 && parentCell) ? parentCell.closest('table') : null;
        const singleTableClean = singleTable && ((singleTable.textContent || '').replace(/\u00a0/g, ' ').trim().length <= 20);
        let imgRect = img.getBoundingClientRect();

        // Langkah A: Skalakan proporsional hanya bila gambar melebihi batas aman lebar halaman
        if (imgRect.width > maxAllowedW) {
          img.style.width = `${maxAllowedW.toFixed(2)}px`;
          img.style.height = 'auto';
          img.style.maxWidth = 'none';
          if (singleTableClean) {
            singleTable.style.width = 'auto';
            singleTable.style.maxWidth = 'none';
          }
          imgRect = img.getBoundingClientRect();
        }

        // Langkah B: Pusatkan secara simetris terhadap halaman (kiri = kanan) bila melebar/miring
        const secRect = sec.getBoundingClientRect();
        const leftFromPage = imgRect.left - secRect.left;
        const rightFromPage = secRect.right - imgRect.right;
        const overflowsContent = imgRect.width > contentW + 2;
        const overflowsPageMargin = leftFromPage < minEdgePx - 1 || rightFromPage < minEdgePx - 1;
        const unbalanced = Math.abs(leftFromPage - rightFromPage) > 4;

        if (overflowsContent || overflowsPageMargin || unbalanced) {
          const targetLeft = (secRect.width - imgRect.width) / 2;
          const deltaX = targetLeft - leftFromPage;

          const tableRect = singleTableClean ? singleTable.getBoundingClientRect() : null;
          const targetEl = (singleTableClean && tableRect && tableRect.width >= imgRect.width - 2)
            ? singleTable
            : img;

          const tCs = iframeWin.getComputedStyle(targetEl);
          if (tCs.position === 'absolute') {
            const curLeft = parseFloat(tCs.left);
            if (!Number.isNaN(curLeft)) {
              targetEl.style.right = 'auto';
              targetEl.style.left = `${(curLeft + deltaX).toFixed(2)}px`;
            } else {
              const curML = parseFloat(tCs.marginLeft) || 0;
              targetEl.style.marginLeft = `${(curML + deltaX).toFixed(2)}px`;
            }
          } else {
            const curML = parseFloat(tCs.marginLeft) || 0;
            targetEl.style.marginLeft = `${(curML + deltaX).toFixed(2)}px`;
          }

          // Verifikasi ulang posisi aktual (menangani quirk flex justify-content / text-align)
          const checkRect = img.getBoundingClientRect();
          const checkLeft = checkRect.left - sec.getBoundingClientRect().left;
          const residual = targetLeft - checkLeft;
          if (Math.abs(residual) > 1.5) {
            const tCs2 = iframeWin.getComputedStyle(targetEl);
            if (tCs2.position === 'absolute') {
              const curLeft2 = parseFloat(tCs2.left) || 0;
              targetEl.style.right = 'auto';
              targetEl.style.left = `${(curLeft2 + residual).toFixed(2)}px`;
            } else {
              const curLeft2 = (tCs2.position === 'relative' ? parseFloat(tCs2.left) : 0) || 0;
              targetEl.style.position = 'relative';
              targetEl.style.left = `${(curLeft2 + residual).toFixed(2)}px`;
            }
          }
        }

        // Langkah C: Rapikan jarak atas (header distance Word) agar kop tidak terlalu turun
        const secRectV = sec.getBoundingClientRect();
        const imgRectV = img.getBoundingClientRect();
        const imgTopFromSec = imgRectV.top - secRectV.top;
        const latestPadTop = parseFloat(iframeWin.getComputedStyle(sec).paddingTop) || 0;
        const hasXmlHeader = xmlMargins && Number.isFinite(xmlMargins.header) && xmlMargins.header > 0;

        if (inHeader && headerEl) {
          const targetTop = hasXmlHeader
            ? Math.min(latestPadTop, Math.max(20, xmlMargins.header))
            : Math.min(latestPadTop, 40); // fallback ~10.6mm

          const hdrCs = iframeWin.getComputedStyle(headerEl);
          if (hdrCs.position === 'absolute' || hdrCs.position === 'fixed') {
            const shiftY = targetTop - imgTopFromSec;
            if (Math.abs(shiftY) > 4) {
              const curTop = parseFloat(hdrCs.top) || 0;
              headerEl.style.top = `${Math.max(12, curTop + shiftY).toFixed(2)}px`;
            }
          } else if (imgTopFromSec - targetTop > 4) {
            const beforeH = sec.offsetHeight;
            const deltaY = imgTopFromSec - targetTop;
            const reducePad = Math.min(Math.max(0, latestPadTop - 12), deltaY);
            if (reducePad > 1) {
              sec.style.paddingTop = `${(latestPadTop - reducePad).toFixed(2)}px`;
              if (secCs.boxSizing !== 'border-box' && sec.style.minHeight && sec.offsetHeight < beforeH - 0.5) {
                const curMinH = parseFloat(iframeWin.getComputedStyle(sec).minHeight) || 0;
                sec.style.minHeight = `${(curMinH + (beforeH - sec.offsetHeight)).toFixed(2)}px`;
              }
            }
            const remainingY = (img.getBoundingClientRect().top - sec.getBoundingClientRect().top) - targetTop;
            if (remainingY > 4) {
              const curHdrMT = parseFloat(hdrCs.marginTop) || 0;
              const pullUp = Math.min(remainingY, 60);
              headerEl.style.marginTop = `${(curHdrMT - pullUp).toFixed(2)}px`;
            }
          }
        } else if (!inHeader && latestPadTop > 48) {
          // Kop gambar ditaruh di paragraf pertama body: sesuaikan padding atas secara halus (~10-12mm)
          const targetTop = hasXmlHeader && xmlMargins.header < latestPadTop
            ? Math.max(24, xmlMargins.header)
            : Math.min(latestPadTop, 40);
          const reducePad = Math.min(Math.max(0, latestPadTop - targetTop), imgTopFromSec - targetTop);
          if (reducePad > 4) {
            const beforeH = sec.offsetHeight;
            sec.style.paddingTop = `${(latestPadTop - reducePad).toFixed(2)}px`;
            if (secCs.boxSizing !== 'border-box' && sec.style.minHeight && sec.offsetHeight < beforeH - 0.5) {
              const curMinH = parseFloat(iframeWin.getComputedStyle(sec).minHeight) || 0;
              sec.style.minHeight = `${(curMinH + (beforeH - sec.offsetHeight)).toFixed(2)}px`;
            }
          }
        }

        // Langkah D: Pastikan ada jarak napas tipis (>= 8px) antara tepi bawah kop dan judul isi dokumen
        const refBlock = inHeader && headerEl ? headerEl : blockEl;
        const nextEl = findNextVisibleBlockAfter(refBlock, sec, iframeWin);
        if (nextEl) {
          const kopBottom = img.getBoundingClientRect().bottom;
          const nextTop = nextEl.getBoundingClientRect().top;
          const gap = nextTop - kopBottom;
          if (gap < 8) {
            const extra = Math.ceil(10 - gap);
            const refCs = iframeWin.getComputedStyle(refBlock);
            if (inHeader && headerEl && (refCs.position === 'absolute' || refCs.position === 'fixed')) {
              const curNextMT = parseFloat(iframeWin.getComputedStyle(nextEl).marginTop) || 0;
              nextEl.style.marginTop = `${(curNextMT + extra).toFixed(2)}px`;
            } else {
              const curMB = parseFloat(refCs.marginBottom) || 0;
              refBlock.style.marginBottom = `${(curMB + extra).toFixed(2)}px`;
            }
          }
        }
      });
    });
  }

  async function renderDocxToIsolatedIframe(docxFile, baseName, setP) {
    if (!window.docx) {
      throw new Error('Library docx-preview belum termuat.');
    }

    setP(15, 'Membaca tata letak & gaya asli dokumen Word...');
    const arrayBuffer = await docxFile.arrayBuffer();

    const iframe = document.createElement('iframe');
    iframe.setAttribute('aria-hidden', 'true');
    iframe.style.cssText =
      'position:fixed;left:-12000px;top:0;width:1200px;height:1800px;border:0;background:#ffffff;pointer-events:none;z-index:-1;';

    try {
      await new Promise((resolve) => {
        let done = false;
        const finish = () => { if (!done) { done = true; resolve(); } };
        iframe.addEventListener('load', finish, { once: true });
        setTimeout(finish, 4500);
        iframe.srcdoc = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8" />
  <title>${escapeHtmlTitle(baseName)}</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Carlito:ital,wght@0,400;0,700;1,400;1,700&family=Arimo:ital,wght@0,400;0,700;1,400;1,700&family=Tinos:ital,wght@0,400;0,700;1,400;1,700&display=swap" rel="stylesheet" />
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

      await window.docx.renderAsync(arrayBuffer, mount, styleHost, {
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
      });

      // Petakan font Word ke padanan metrik agar lebar baris & tabel lebih mendekati Word
      const patchFonts = (css) => css
        .replace(/(['"]?)Calibri\s+Light\1/gi, "'Calibri Light', 'Carlito'")
        .replace(/(['"]?)Calibri\1(?!\s*(?:Light|Math))/gi, "'Calibri', 'Carlito'")
        .replace(/(['"]?)Arial\1(?!\s*(?:Black|Narrow|Rounded))/gi, "'Arial', 'Arimo'")
        .replace(/(['"]?)Times New Roman\1/gi, "'Times New Roman', 'Tinos'");

      iframeDoc.querySelectorAll('style').forEach(st => {
        if (st.textContent && /(calibri|arial|times new roman)/i.test(st.textContent)) {
          st.textContent = patchFonts(st.textContent);
        }
      });
      iframeDoc.querySelectorAll('[style]').forEach(el => {
        const raw = el.getAttribute('style');
        if (raw && /(calibri|arial|times new roman)/i.test(raw)) {
          el.setAttribute('style', patchFonts(raw));
        }
      });

      if (iframeDoc.fonts && iframeDoc.fonts.ready) {
        await Promise.race([
          iframeDoc.fonts.ready,
          new Promise(res => setTimeout(res, 3500))
        ]);
      }

      const imgs = Array.from(iframeDoc.querySelectorAll('img'));
      await Promise.all(
        imgs.map(img =>
          img.complete
            ? Promise.resolve()
            : new Promise(res => { img.onload = res; img.onerror = res; })
        )
      );

      await new Promise(res =>
        iframeWin.requestAnimationFrame(() => iframeWin.requestAnimationFrame(res))
      );

      let pageEls = Array.from(iframeDoc.querySelectorAll('section.docx'));
      if (!pageEls.length) {
        pageEls = [mount];
      }

      // Rapikan margin kiri-kanan & atas-bawah apabila kop surat menggunakan gambar
      const sectionMargins = await readDocxSectionMarginsPx(arrayBuffer);
      normalizeKopSuratMargins(iframeDoc, iframeWin, pageEls, sectionMargins);

      await new Promise(res => iframeWin.requestAnimationFrame(res));

      iframe.style.width = `${Math.max(1200, iframeDoc.body.scrollWidth + 160)}px`;
      iframe.style.height = `${Math.max(1800, iframeDoc.body.scrollHeight + 160)}px`;

      injectVectorPrintStyles(iframe, pageEls);
      return { iframe, iframeDoc, pageEls };
    } catch (err) {
      iframe.remove();
      throw err;
    }
  }

  function triggerIframePrint(iframe, baseName) {
    if (!iframe || !iframe.contentWindow) {
      FT.toast('Pratinjau vektor belum siap. Coba proses ulang dokumen.');
      return;
    }

    const prevTitle = document.title;
    let restored = false;
    const restoreTitle = () => {
      if (restored) return;
      restored = true;
      document.title = prevTitle;
    };

    try {
      document.title = baseName || 'dokumen';
      iframe.contentWindow.addEventListener('afterprint', restoreTitle, { once: true });
      window.addEventListener('afterprint', restoreTitle, { once: true });
      setTimeout(restoreTitle, 1500);

      iframe.contentWindow.focus();
      iframe.contentWindow.print();
    } catch (err) {
      restoreTitle();
      console.error(err);
      FT.toast('Browser menolak dialog cetak otomatis. Coba klik tombol Cetak sekali lagi.');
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
        showDocxResult(mergedBlob, totalOrig, 'gabungan.docx', `${docxFiles.length} dokumen digabung`);
        docxBanner.innerHTML = `&#10004; ${docxFiles.length} file Word berhasil digabungkan!`;
      } else {
        const docxFile = docxFiles[0];
        const baseName = docxFile.name.replace(/\.docx$/i, '');
        if (docxMode === 'compress') {
          const q = parseInt(docxQSlider.value, 10) / 100;
          const res = await compressOfficeMedia(docxFile, 'word/media/', q, docxMaxW, setP);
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
          }

          const pdfDoc = await window.PDFLib.PDFDocument.create();
          docxPreview.innerHTML = '';
          const previewFrag = document.createDocumentFragment();
          const usePng = pageEls.length <= 10;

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

            const canvas = await window.html2canvas(el, {
              scale: 2,
              useCORS: true,
              allowTaint: true,
              backgroundColor: '#ffffff',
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

            const pdfImg = usePng
              ? await pdfDoc.embedPng(await (await new Promise(r => canvas.toBlob(r, 'image/png'))).arrayBuffer())
              : await pdfDoc.embedJpg(await (await new Promise(r => canvas.toBlob(r, 'image/jpeg', 0.94))).arrayBuffer());

            const pageW = Math.max(200, captureW * 0.75);
            const pageH = Math.max(200, captureH * 0.75);
            const page = pdfDoc.addPage([pageW, pageH]);
            page.drawImage(pdfImg, { x: 0, y: 0, width: pageW, height: pageH });

            const thumb = document.createElement('img');
            thumb.src = canvas.toDataURL('image/jpeg', 0.8);
            thumb.alt = `Halaman ${i + 1}`;
            thumb.style.cssText =
              'width:100%;display:block;margin-bottom:10px;border:1px solid #cbd5e1;border-radius:4px;background:#fff;';
            previewFrag.appendChild(thumb);
          }

          setP(95, 'Menyusun file PDF akhir...');
          const pdfBytes = await pdfDoc.save();
          const pdfBlob = new Blob([pdfBytes], { type: 'application/pdf' });

          docxPreview.appendChild(previewFrag);
          docxPreview.classList.remove('hidden');
          showDocxResult(
            pdfBlob,
            docxFile.size,
            `${baseName}.pdf`,
            `${pageEls.length} halaman (Layout Asli)`
          );
          docxBanner.innerHTML = `&#10004; ${pageEls.length} halaman Word berhasil dikonversi ke PDF. Untuk teks yang bisa diseleksi, klik <strong>Cetak / Simpan PDF (Vektor)</strong> di bawah.`;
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
