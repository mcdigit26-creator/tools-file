// 1. Registrasi Service Worker untuk PWA
if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    navigator.serviceWorker.register('./sw.js')
      .then(() => console.log('Service Worker terdaftar'))
      .catch(err => console.error('Gagal daftar SW:', err));
  });
}

// 2. Elemen DOM
const dropZone = document.getElementById('drop-zone');
const fileInput = document.getElementById('file-input');
const controls = document.getElementById('controls');
const formatSelect = document.getElementById('format-select');
const qualityGroup = document.getElementById('quality-group');
const qualitySlider = document.getElementById('quality-slider');
const qualityVal = document.getElementById('quality-val');
const maxWidthInput = document.getElementById('max-width');
const processBtn = document.getElementById('process-btn');
const resultSection = document.getElementById('result');
const origSizeEl = document.getElementById('orig-size');
const newSizeEl = document.getElementById('new-size');
const savedPctEl = document.getElementById('saved-pct');
const previewImg = document.getElementById('preview-img');
const downloadBtn = document.getElementById('download-btn');

let currentFile = null;
let currentOutputUrl = null;

// Event Drag & Drop
dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('dragover'); });
dropZone.addEventListener('dragleave', () => dropZone.classList.remove('dragover'));
dropZone.addEventListener('drop', e => {
  e.preventDefault();
  dropZone.classList.remove('dragover');
  if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
});
fileInput.addEventListener('change', e => {
  if (e.target.files.length) handleFile(e.target.files[0]);
});

// Update UI Slider & Format
qualitySlider.addEventListener('input', () => { qualityVal.textContent = qualitySlider.value; });
formatSelect.addEventListener('change', () => {
  // PNG bersifat lossless di Canvas, slider kualitas tidak berpengaruh
  qualityGroup.style.display = formatSelect.value === 'image/png' ? 'none' : 'flex';
});

function handleFile(file) {
  if (!file.type.startsWith('image/')) {
    alert('Mohon pilih file gambar (JPG, PNG, WebP).');
    return;
  }
  currentFile = file;
  dropZone.querySelector('p').innerHTML = `File terpilih: <strong>${file.name}</strong>`;
  controls.classList.remove('hidden');
  resultSection.classList.add('hidden');
}

function formatBytes(bytes) {
  if (bytes < 1024) return bytes + ' B';
  if (bytes < 1048576) return (bytes / 1024).toFixed(1) + ' KB';
  return (bytes / 1048576).toFixed(2) + ' MB';
}

// 3. Logika Kompresi & Konversi via Canvas
processBtn.addEventListener('click', () => {
  if (!currentFile) return;

  const img = new Image();
  const reader = new FileReader();

  reader.onload = e => { img.src = e.target.result; };
  img.onload = () => {
    const canvas = document.createElement('canvas');
    let width = img.width;
    let height = img.height;

    const maxW = parseInt(maxWidthInput.value, 10);
    if (maxW && width > maxW) {
      height = Math.round((height * maxW) / width);
      width = maxW;
    }

    canvas.width = width;
    canvas.height = height;
    const ctx = canvas.getContext('2d');

    // Beri latar putih jika konversi ke JPEG (agar transparansi PNG tidak jadi hitam)
    const format = formatSelect.value;
    if (format === 'image/jpeg') {
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, width, height);
    }

    ctx.drawImage(img, 0, 0, width, height);

    const quality = parseInt(qualitySlider.value, 10) / 100;
    canvas.toBlob(blob => {
      if (currentOutputUrl) URL.revokeObjectURL(currentOutputUrl);
      currentOutputUrl = URL.createObjectURL(blob);

      const ext = format.split('/')[1].replace('jpeg', 'jpg');
      const baseName = currentFile.name.replace(/\.[^/.]+$/, '');

      origSizeEl.textContent = formatBytes(currentFile.size);
      newSizeEl.textContent = formatBytes(blob.size);
      const saved = (((currentFile.size - blob.size) / currentFile.size) * 100).toFixed(1);
      savedPctEl.textContent = saved > 0 ? `-${saved}%` : `+${Math.abs(saved)}%`;

      previewImg.src = currentOutputUrl;
      downloadBtn.href = currentOutputUrl;
      downloadBtn.download = `${baseName}-converted.${ext}`;
      resultSection.classList.remove('hidden');
    }, format, quality);
  };

  reader.readAsDataURL(currentFile);
});