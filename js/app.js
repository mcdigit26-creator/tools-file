// Core App: Service Worker, PWA Install, Dark Mode, Tabs, Utilities
// Polyfill Object.hasOwn untuk iOS 15.0–15.3 Safari (dipakai oleh onnxruntime-web@1.18.0)
if (typeof Object.hasOwn !== 'function') {
  Object.defineProperty(Object, 'hasOwn', {
    value: function (obj, prop) {
      if (obj == null) {
        throw new TypeError('Cannot convert undefined or null to object');
      }
      return Object.prototype.hasOwnProperty.call(Object(obj), prop);
    },
    configurable: true,
    writable: true
  });
}

window.FileTools = window.FileTools || {};

(function () {
  const FT = window.FileTools;

  // Helpers
  FT.formatBytes = function (bytes) {
    if (!bytes || bytes <= 0) return '0 B';
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / 1048576).toFixed(2) + ' MB';
  };

  FT.toast = function (msg) {
    const el = document.getElementById('toast');
    el.textContent = msg;
    el.classList.remove('hidden');
    clearTimeout(FT._toastTimer);
    FT._toastTimer = setTimeout(() => el.classList.add('hidden'), 2800);
  };

  FT.setupDropzone = function (zoneEl, inputEl, onFiles) {
    zoneEl.addEventListener('click', (e) => {
      if (e.target.closest('button')) return;
      inputEl.click();
    });
    zoneEl.addEventListener('dragover', (e) => {
      e.preventDefault();
      zoneEl.classList.add('dragover');
    });
    zoneEl.addEventListener('dragleave', () => zoneEl.classList.remove('dragover'));
    zoneEl.addEventListener('drop', (e) => {
      e.preventDefault();
      zoneEl.classList.remove('dragover');
      if (e.dataTransfer.files && e.dataTransfer.files.length) {
        onFiles(Array.from(e.dataTransfer.files));
      }
    });
    inputEl.addEventListener('change', (e) => {
      if (e.target.files && e.target.files.length) {
        onFiles(Array.from(e.target.files));
        inputEl.value = '';
      }
    });
  };

  FT.savingsText = function (origBytes, newBytes) {
    if (!origBytes) return 'Selesai diproses!';
    const diff = ((origBytes - newBytes) / origBytes) * 100;
    if (diff >= 1) return `&#127881; -${diff.toFixed(1)}% Lebih Hemat!`;
    if (diff > -1) return `&#10004; Ukuran hampir sama (${FT.formatBytes(newBytes)})`;
    return `&#9432; Ukuran menjadi +${Math.abs(diff).toFixed(1)}% (coba turunkan kualitas)`;
  };

  FT.decodeImage = async function (blobOrFile) {
    if (typeof window.createImageBitmap === 'function') {
      try {
        const bmp = await window.createImageBitmap(blobOrFile);
        return {
          source: bmp,
          width: bmp.width,
          height: bmp.height,
          close: () => { if (typeof bmp.close === 'function') bmp.close(); }
        };
      } catch (_) {
        // Fallback ke HTMLImageElement untuk iOS Safari lama / format tertentu
      }
    }
    return new Promise((resolve, reject) => {
      const url = URL.createObjectURL(blobOrFile);
      const img = new Image();
      img.onload = () => {
        resolve({
          source: img,
          width: img.naturalWidth || img.width,
          height: img.naturalHeight || img.height,
          close: () => URL.revokeObjectURL(url)
        });
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        reject(new Error('Gambar tidak dapat dibaca oleh browser.'));
      };
      img.src = url;
    });
  };

  FT.revealResult = function (el, alwaysScroll = false) {
    if (!el) return;
    if (!alwaysScroll && window.innerWidth > 900) return;
    const target = el.closest('.result-card') || el;
    setTimeout(() => {
      try {
        target.scrollIntoView({ behavior: 'smooth', block: 'start' });
      } catch (_) {
        target.scrollIntoView(true);
      }
    }, 60);
  };

  function syncTopbarHeight() {
    const tb = document.querySelector('.topbar');
    if (tb) {
      const h = Math.ceil(tb.getBoundingClientRect().height);
      document.documentElement.style.setProperty('--topbar-h', `${h}px`);
    }
  }
  syncTopbarHeight();
  window.addEventListener('resize', syncTopbarHeight, { passive: true });
  window.addEventListener('load', syncTopbarHeight);

  // Service Worker Registration
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js').catch(err => {
        console.warn('SW registration failed:', err);
      });
    });
  }

  // PWA Install Prompt (+ panduan iOS Safari)
  let deferredPrompt = null;
  const installBtn = document.getElementById('install-btn');
  const isStandalone = () =>
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true;
  const isIOSSafari = (() => {
    const ua = navigator.userAgent || '';
    const isIOS = /iP(hone|ad|od)/i.test(ua);
    const isSafari = /Safari/i.test(ua) && !/CriOS|FxiOS|EdgiOS|OPiOS/i.test(ua);
    return isIOS && isSafari;
  })();

  if (isStandalone()) {
    installBtn.classList.add('hidden');
  } else if (isIOSSafari) {
    installBtn.classList.remove('hidden');
    installBtn.title = 'Cara install di iPhone/iPad';
  }

  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    if (isStandalone()) return;
    deferredPrompt = e;
    installBtn.classList.remove('hidden');
  });

  window.addEventListener('appinstalled', () => {
    deferredPrompt = null;
    installBtn.classList.add('hidden');
    FT.toast('Convertools berhasil di-install!');
  });

  installBtn.addEventListener('click', async () => {
    if (deferredPrompt) {
      deferredPrompt.prompt();
      const { outcome } = await deferredPrompt.userChoice;
      if (outcome === 'accepted') {
        installBtn.classList.add('hidden');
      }
      deferredPrompt = null;
      return;
    }
    if (isIOSSafari && !isStandalone()) {
      FT.toast('Di iPhone/iPad: ketuk Bagikan (Share) → "Tambah ke Layar Utama".');
    }
  });

  // Dark Mode Toggle
  const themeToggle = document.getElementById('theme-toggle');
  const iconMoon = document.getElementById('icon-moon');
  const iconSun = document.getElementById('icon-sun');
  const themeLabel = document.getElementById('theme-label');
  const metaThemeColor = document.getElementById('meta-theme-color');

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('ft-theme', theme);
    const isDark = theme === 'dark';
    iconMoon.classList.toggle('hidden', isDark);
    iconSun.classList.toggle('hidden', !isDark);
    if (themeLabel) themeLabel.textContent = isDark ? 'Mode Terang' : 'Mode Gelap';
    if (themeToggle) {
      themeToggle.setAttribute('aria-label', isDark ? 'Ganti ke Mode Terang' : 'Ganti ke Mode Gelap');
    }
    if (metaThemeColor) {
      metaThemeColor.setAttribute('content', isDark ? '#0f172a' : '#2563eb');
    }
  }

  const savedTheme = localStorage.getItem('ft-theme') ||
    (window.matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light');
  applyTheme(savedTheme);

  themeToggle.addEventListener('click', () => {
    const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
    applyTheme(next);
  });

  // Tab Navigation
  const tabBtns = document.querySelectorAll('.tab-btn');
  const panels = document.querySelectorAll('.tool-panel');
  tabBtns.forEach(btn => {
    btn.addEventListener('click', () => {
      const target = btn.dataset.tab;
      tabBtns.forEach(b => b.classList.toggle('active', b === btn));
      panels.forEach(p => p.classList.toggle('active', p.id === 'panel-' + target));
    });
  });

  // Fallback indikator scroll fade untuk tab horizontal (browser tanpa scroll-driven animation)
  if (!window.CSS || !CSS.supports('animation-timeline', 'scroll()')) {
    const tabsScroller = document.querySelector('.tabs-inner');
    if (tabsScroller && tabsScroller.firstElementChild && tabsScroller.lastElementChild && 'IntersectionObserver' in window) {
      const first = tabsScroller.firstElementChild;
      const last = tabsScroller.lastElementChild;
      const observer = new IntersectionObserver(entries => {
        for (const { target, intersectionRatio } of entries) {
          tabsScroller.classList.toggle(target === first ? 'more-start' : 'more-end', intersectionRatio < 1);
        }
      }, { root: tabsScroller, threshold: 1, rootMargin: '1px' });
      observer.observe(first);
      observer.observe(last);
    }
  }

  // Configure PDF.js worker once loaded
  window.addEventListener('load', () => {
    if (window.pdfjsLib) {
      window.pdfjsLib.GlobalWorkerOptions.workerSrc =
        'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    }
  });
})();
/* === MOBILE BACK / SWIPE-BACK & EXIT CONFIRMATION GUARD === */
(() => {
  const exitModal = document.getElementById('exit-modal');
  const exitBackdrop = document.getElementById('exit-modal-backdrop');
  const exitCancelBtn = document.getElementById('exit-cancel-btn');
  const exitConfirmBtn = document.getElementById('exit-confirm-btn');
  const appClosedScreen = document.getElementById('app-closed-screen');
  const reenterAppBtn = document.getElementById('reenter-app-btn');
  const infoModal = document.getElementById('info-modal');
  const tabBtns = Array.from(document.querySelectorAll('.tab-btn'));

  if (!exitModal) {
    console.warn('[Convertools] Elemen #exit-modal tidak ditemukan di index.html.');
    return;
  }

  const activeInit = document.querySelector('.tab-btn.active');
  const tabHistory = [activeInit?.dataset.tab || 'image'];

  let isNavigatingBack = false;
  let allowExit = false;
  let isAppClosed = false;
  let guardReady = false;
  setTimeout(() => { guardReady = true; }, 1200);
  
  function openExitModal() {
    exitModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function closeExitModal() {
    exitModal.classList.add('hidden');
    if (!isAppClosed) {
      document.body.style.overflow = '';
    }
  }

  function openClosedScreen() {
    isAppClosed = true;
    exitModal.classList.add('hidden');
    if (infoModal) infoModal.classList.add('hidden');
    if (appClosedScreen) {
      document.body.classList.add('app-closed');
      appClosedScreen.classList.remove('hidden');
      document.body.style.overflow = 'hidden';
      window.scrollTo({ top: 0 });
    } else {
      console.warn('[Convertools] Elemen #app-closed-screen tidak ditemukan di index.html.');
      document.body.style.overflow = '';
      if (window.FT && typeof window.FT.toast === 'function') {
        window.FT.toast('Silakan tutup tab atau geser keluar untuk menutup aplikasi.');
      }
    }
  }

  function reopenApp() {
    isAppClosed = false;
    allowExit = false;
    if (appClosedScreen) appClosedScreen.classList.add('hidden');
    document.body.classList.remove('app-closed');
    document.body.style.overflow = '';
    if (!window.history.state || !window.history.state.ctGuard) {
      pushGuardState('root');
    }
  }

  function pushGuardState(kind = 'root') {
    if (allowExit || isAppClosed) return;
    window.history.pushState({ ctGuard: true, ctKind: kind }, '', window.location.href);
  }

  // Pasang guard hanya pada interaksi nyata pengguna agar Chrome Android tidak melewatinya
  function armRootGuardOnGesture(e) {
    if (allowExit || isAppClosed) return;
    if (e && e.isTrusted === false) return;
    if (!exitModal.classList.contains('hidden')) return;
    if (!window.history.state || !window.history.state.ctGuard) {
      pushGuardState('root');
    }
  }

  ['click', 'touchend', 'keydown'].forEach((evt) => {
    document.addEventListener(evt, armRootGuardOnGesture, { capture: true, passive: true });
  });

  // Catat riwayat tab & pasang entri baru saat berpindah tab
  tabBtns.forEach((btn) => {
    btn.addEventListener('click', (e) => {
      const tab = btn.dataset.tab;
      btn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });

      if (isNavigatingBack || isAppClosed || !tab || !e.isTrusted) return;
      if (tabHistory[tabHistory.length - 1] !== tab) {
        tabHistory.push(tab);
        if (tabHistory.length > 15) tabHistory.shift();
        pushGuardState('tab');
      }
    });
  });

  // Tangkap tombol Back / gesture swipe-back
  window.addEventListener('popstate', () => {
    if (!guardReady) return;
    const aiProg = document.getElementById('pf-ai-progress-wrap');
    if (aiProg && !aiProg.classList.contains('hidden')) return;
    if (allowExit) return;

    // Jika sedang di layar tertutup, Back berikutnya mencoba benar-benar keluar
    if (isAppClosed) {
      allowExit = true;
      window.history.back();
      return;
    }

    // 1. Jika modal Info sedang terbuka, tutup modal Info saja
    if (infoModal && !infoModal.classList.contains('hidden')) {
      infoModal.classList.add('hidden');
      document.body.style.overflow = '';
      return;
    }

    // 2. Jika dialog keluar sudah terbuka dan Back ditekan lagi -> tutup dialog dulu
    if (!exitModal.classList.contains('hidden')) {
      closeExitModal();
      return;
    }

    // 3. Jika ada riwayat tab sebelumnya, kembali ke tab itu dulu
    if (tabHistory.length > 1) {
      tabHistory.pop();
      const prevTab = tabHistory[tabHistory.length - 1];
      const targetBtn = document.querySelector(`.tab-btn[data-tab="${prevTab}"]`);
      if (targetBtn) {
        isNavigatingBack = true;
        targetBtn.click();
        isNavigatingBack = false;
        window.scrollTo({ top: 0, behavior: 'smooth' });
        return;
      }
    }

    // 4. Sudah di tab awal -> tampilkan konfirmasi keluar
    openExitModal();
  });

  function stayInApp() {
    closeExitModal();
    if (!window.history.state || !window.history.state.ctGuard) {
      pushGuardState('root');
    }
  }

  if (exitCancelBtn) exitCancelBtn.addEventListener('click', stayInApp);
  if (exitBackdrop) exitBackdrop.addEventListener('click', stayInApp);

  if (exitConfirmBtn) {
    exitConfirmBtn.addEventListener('click', (e) => {
      e.preventDefault();
      openClosedScreen();
    });
  }

  if (reenterAppBtn) {
    reenterAppBtn.addEventListener('click', (e) => {
      e.preventDefault();
      reopenApp();
    });
  }

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !exitModal.classList.contains('hidden')) {
      stayInApp();
    }
  });
})();
/* === APP INFO MODAL === */
(() => {
  const infoModal = document.getElementById('info-modal');
  const openInfoBtns = document.querySelectorAll('#open-info-btn, #header-info-btn');
  const infoBackdrop = document.getElementById('info-modal-backdrop');
  const infoCloseBtn = document.getElementById('info-close-btn');
  const infoCloseX = document.getElementById('info-close-x');

  if (!infoModal) return;

  function openInfoModal() {
    infoModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function closeInfoModal() {
    infoModal.classList.add('hidden');
    document.body.style.overflow = '';
  }

  openInfoBtns.forEach((btn) => btn.addEventListener('click', openInfoModal));
  if (infoBackdrop) infoBackdrop.addEventListener('click', closeInfoModal);
  if (infoCloseBtn) infoCloseBtn.addEventListener('click', closeInfoModal);
  if (infoCloseX) infoCloseX.addEventListener('click', closeInfoModal);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !infoModal.classList.contains('hidden')) {
      closeInfoModal();
    }
  });
})();

/* === FIRST-RUN AI MODE SETUP PROMPT === */
(() => {
  const modal = document.getElementById('ai-setup-modal');
  if (!modal) return;

  const installBtn = document.getElementById('ai-setup-install-btn');
  const skipBtn = document.getElementById('ai-setup-skip-btn');
  const backdrop = document.getElementById('ai-setup-backdrop');
  const dontAsk = document.getElementById('ai-setup-dont-ask');
  const progWrap = document.getElementById('ai-setup-progress');
  const progBar = document.getElementById('ai-setup-bar');
  const progStatus = document.getElementById('ai-setup-status');

  const KEY_READY = 'ct7_ai_ready';
  const KEY_DISMISSED = 'ct7_ai_setup_dismissed';

  // Jangan tampilkan jika sudah terunduh, ditolak permanen, atau sedang offline
  if (
    localStorage.getItem(KEY_READY) === '1' ||
    localStorage.getItem(KEY_DISMISSED) === '1' ||
    !navigator.onLine
  ) {
    return;
  }

  // Tampilkan 1.5 detik setelah aplikasi terbuka agar tidak bertabrakan dengan splash screen
  setTimeout(() => {
    modal.classList.remove('hidden');
  }, 1500);

  function closeModal() {
    if (dontAsk && dontAsk.checked) {
      localStorage.setItem(KEY_DISMISSED, '1');
    }
    modal.classList.add('hidden');
  }

  skipBtn.addEventListener('click', closeModal);
  backdrop.addEventListener('click', closeModal);

  installBtn.addEventListener('click', async () => {
    installBtn.disabled = true;
    skipBtn.disabled = true;
    progWrap.classList.remove('hidden');
    progStatus.textContent = 'Mengunduh modul AI...';

    try {
      const ua = navigator.userAgent || '';
      const isIOSLike = /iP(hone|ad|od)/i.test(ua) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
      const osMatch = ua.match(/OS (\d+)_/i) || ua.match(/Version\/(\d+)\./i);
      const iosVer = osMatch ? parseInt(osMatch[1], 10) : 99;
      const isLegacyIOS = isIOSLike && iosVer <= 16;

      // Pakai target=es2020 agar kompatibel dengan iOS 15.0–15.3 Safari
      const mod = await import('https://esm.sh/@imgly/background-removal@1.5.5?target=es2020');
      const preloadFn = mod.preload || (mod.default && mod.default.preload);

      if (typeof preloadFn === 'function') {
        await preloadFn({
          publicPath: 'https://staticimgly.com/@imgly/background-removal-data/1.5.5/dist/',
          model: isLegacyIOS ? 'isnet_quint8' : 'isnet_fp16',
          device: 'cpu',
          proxyToWorker: false,
          progress: (key, current, total) => {
            if (total > 0) {
              const pct = Math.round((current / total) * 100);
              progBar.style.width = `${pct}%`;
              progStatus.textContent = `Mengunduh model AI: ${pct}%`;
            }
          }
        });
      }

      localStorage.setItem(KEY_READY, '1');
      progBar.style.width = '100%';
      progStatus.textContent = 'Mode AI siap digunakan secara offline!';
      setTimeout(() => modal.classList.add('hidden'), 1200);
    } catch (err) {
      console.warn('[Convertools7] Gagal preload AI:', err);
      progStatus.textContent = 'Unduhan gagal. Periksa koneksi lalu coba lewat tab Pasfoto.';
      installBtn.disabled = false;
      skipBtn.disabled = false;
    }
  });
})();
