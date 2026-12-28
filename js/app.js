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
