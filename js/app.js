// Core App: Service Worker, PWA Install, Dark Mode, Tabs, Utilities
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

  // Service Worker Registration
  if ('serviceWorker' in navigator) {
    window.addEventListener('load', () => {
      navigator.serviceWorker.register('./sw.js').catch(err => {
        console.warn('SW registration failed:', err);
      });
    });
  }

  // PWA Install Prompt
  let deferredPrompt = null;
  const installBtn = document.getElementById('install-btn');
  const isStandalone = () =>
    window.matchMedia('(display-mode: standalone)').matches ||
    window.navigator.standalone === true;

  if (isStandalone()) {
    installBtn.classList.add('hidden');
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
    if (!deferredPrompt) return;
    deferredPrompt.prompt();
    const { outcome } = await deferredPrompt.userChoice;
    if (outcome === 'accepted') {
      installBtn.classList.add('hidden');
    }
    deferredPrompt = null;
  });

  // Dark Mode Toggle
  const themeToggle = document.getElementById('theme-toggle');
  const iconMoon = document.getElementById('icon-moon');
  const iconSun = document.getElementById('icon-sun');
  const themeLabel = document.getElementById('theme-label');

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    localStorage.setItem('ft-theme', theme);
    const isDark = theme === 'dark';
    iconMoon.classList.toggle('hidden', isDark);
    iconSun.classList.toggle('hidden', !isDark);
    if (themeLabel) themeLabel.textContent = isDark ? 'Mode Terang' : 'Mode Gelap';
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
  const tabBtns = Array.from(document.querySelectorAll('.tab-btn'));

  if (!exitModal) return;

  const tabHistory = [];
  const activeInit = document.querySelector('.tab-btn.active');
  if (activeInit?.dataset.tab) tabHistory.push(activeInit.dataset.tab);

  let isNavigatingBack = false;
  let allowExit = false;
  let guardPushed = false;

  function ensureHistoryGuard() {
    if (allowExit) return;
    if (!window.history.state || !window.history.state.ctGuard) {
      window.history.pushState({ ctGuard: true }, '', window.location.href);
      guardPushed = true;
    }
  }

  function openExitModal() {
    exitModal.classList.remove('hidden');
    document.body.style.overflow = 'hidden';
  }

  function closeExitModal() {
    exitModal.classList.add('hidden');
    document.body.style.overflow = '';
  }

  // Pasang guard saat pertama dibuka & pastikan aktif setelah interaksi pertama (aturan Chrome Android)
  ensureHistoryGuard();
  window.addEventListener('pointerdown', () => {
    if (!guardPushed) ensureHistoryGuard();
  }, { once: true, passive: true });

  // Catat riwayat perpindahan tab & geser tab aktif ke tengah layar HP
  tabBtns.forEach((btn) => {
    btn.addEventListener('click', () => {
      const tab = btn.dataset.tab;
      btn.scrollIntoView({ behavior: 'smooth', inline: 'center', block: 'nearest' });

      if (isNavigatingBack || !tab) return;
      if (tabHistory[tabHistory.length - 1] !== tab) {
        tabHistory.push(tab);
        if (tabHistory.length > 15) tabHistory.shift();
      }
    });
  });

  // Tangkap tombol Back / gesture swipe-back di HP
  window.addEventListener('popstate', () => {
    if (allowExit) return;

    // Pasang ulang guard agar aplikasi tidak langsung tertutup
    window.history.pushState({ ctGuard: true }, '', window.location.href);
    
    // Jika modal Info sedang terbuka, tombol Back cukup menutup modal Info
    const infoModalEl = document.getElementById('info-modal');
    if (infoModalEl && !infoModalEl.classList.contains('hidden')) {
      infoModalEl.classList.add('hidden');
      document.body.style.overflow = '';
      return;
    }
    
    // Jika dialog konfirmasi sedang terbuka, tombol Back menutup dialog saja (aman)
    if (!exitModal.classList.contains('hidden')) {
      closeExitModal();
      return;
    }

    // Jika ada riwayat tab sebelumnya, kembali ke tab tersebut dulu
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

    // Sudah di halaman awal -> tampilkan bottom sheet konfirmasi keluar
    openExitModal();
  });

  exitCancelBtn.addEventListener('click', closeExitModal);
  exitBackdrop.addEventListener('click', closeExitModal);

  exitConfirmBtn.addEventListener('click', () => {
    allowExit = true;
    closeExitModal();
    window.history.go(-2);
    setTimeout(() => {
      window.close();
      if (window.FT && typeof window.FT.toast === 'function') {
        window.FT.toast('Silakan tutup tab atau geser keluar untuk menutup aplikasi.');
      }
    }, 300);
  });

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !exitModal.classList.contains('hidden')) {
      closeExitModal();
    }
  });
})();

/* === APP INFO MODAL === */
(() => {
  const infoModal = document.getElementById('info-modal');
  const openInfoBtn = document.getElementById('open-info-btn');
  const headerInfoBtn = document.getElementById('header-info-btn');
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

  if (openInfoBtn) openInfoBtn.addEventListener('click', openInfoModal);
  if (headerInfoBtn) headerInfoBtn.addEventListener('click', openInfoModal);
  if (infoBackdrop) infoBackdrop.addEventListener('click', closeInfoModal);
  if (infoCloseBtn) infoCloseBtn.addEventListener('click', closeInfoModal);
  if (infoCloseX) infoCloseX.addEventListener('click', closeInfoModal);

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !infoModal.classList.contains('hidden')) {
      closeInfoModal();
    }
  });
})();
