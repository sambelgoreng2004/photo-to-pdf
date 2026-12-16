import { renderAsync } from 'docx-preview';
import html2canvas from 'html2canvas';
import { jsPDF } from 'jspdf';

const MAX_DOCX_SIZE = 50 * 1024 * 1024;

const el = {
  input: document.querySelector('#wordInput'),
  dropzone: document.querySelector('#wordDropzone'),
  browse: document.querySelector('#wordBrowseButton'),
  remove: document.querySelector('#wordRemoveButton'),
  badge: document.querySelector('#wordFileBadge'),
  details: document.querySelector('#wordDetails'),
  fileName: document.querySelector('#wordSourceFileName'),
  fileSize: document.querySelector('#wordFileSize'),
  preview: document.querySelector('#wordPreview'),
  previewStyles: document.querySelector('#wordPreviewStyles'),
  outputName: document.querySelector('#wordFileName'),
  status: document.querySelector('#wordStatus'),
  convert: document.querySelector('#wordConvertButton'),
  progress: document.querySelector('#wordProgress'),
};

let selectedFile = null;
let busy = false;

function formatBytes(bytes) {
  if (!bytes) return '0 B';

  const units = ['B', 'KB', 'MB', 'GB'];

  const index = Math.min(
    Math.floor(Math.log(bytes) / Math.log(1024)),
    3
  );

  return `${(bytes / (1024 ** index)).toFixed(index ? 1 : 0)} ${units[index]}`;
}

function safeFilename(value) {
  return String(value || '')
    .trim()
    .replace(/\.pdf$/i, '')
    .replace(/[\\/:*?"<>|]/g, '-')
    .replace(/\s+/g, '-')
    .replace(/-+/g, '-')
    .slice(0, 80) || 'hasil-konversi-word';
}

function showStatus(message, type = 'info') {
  el.status.textContent = message;
  el.status.className = `status-message ${type}`;
  el.status.hidden = false;
}

function clearStatus() {
  el.status.hidden = true;
  el.status.textContent = '';
}

function setProgress(value) {
  const clamped = Math.max(0, Math.min(100, value));

  el.progress.hidden = false;
  el.progress.querySelector('span').style.width = `${clamped}%`;
}

function resetPreview() {
  el.preview.innerHTML = '';
  el.previewStyles.innerHTML = '';
}

/* =========================================
   SELECT DOCX
========================================= */

async function selectDocx(file) {
  if (!file) return;

  clearStatus();

  const isDocx =
    file.name.toLowerCase().endsWith('.docx')
    || file.type === 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  if (!isDocx) {
    showStatus('Format tidak didukung. Gunakan dokumen .docx.', 'error');
    return;
  }

  if (file.size > MAX_DOCX_SIZE) {
    showStatus('Ukuran DOCX melebihi batas 50 MB.', 'error');
    return;
  }

  selectedFile = file;

  el.badge.textContent = '1 dokumen';
  el.fileName.textContent = file.name;
  el.fileSize.textContent = formatBytes(file.size);
  el.details.hidden = false;
  el.dropzone.hidden = true;
  el.convert.disabled = true;

  resetPreview();

  try {
    showStatus('Membaca dan menyiapkan pratinjau dokumen Word…');

    await renderAsync(
      file,
      el.preview,
      el.previewStyles,
      {
        className: 'docx',
        inWrapper: true,
        breakPages: true,
        ignoreWidth: false,
        ignoreHeight: false,
        ignoreFonts: false,
        ignoreLastRenderedPageBreak: false,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        useBase64URL: true,
        experimental: true,
      },
    );

    el.convert.disabled = false;

    showStatus(
      'Dokumen berhasil dibaca. Periksa pratinjau sebelum mengonversi.',
      'success'
    );

  } catch (error) {
    console.error('DOCX preview error:', error);

    selectedFile = null;
    el.convert.disabled = true;

    showStatus(
      `Dokumen DOCX tidak dapat dibaca: ${error.message}`,
      'error'
    );
  }

  el.input.value = '';
}

/* =========================================
   REMOVE DOCX
========================================= */

function removeDocx() {
  selectedFile = null;
  busy = false;

  el.details.hidden = true;
  el.dropzone.hidden = false;
  el.badge.textContent = 'Belum ada file';
  el.convert.disabled = true;
  el.progress.hidden = true;

  resetPreview();
  clearStatus();
}

/* =========================================
   DOCX PAGE DETECTION
========================================= */

function getDocxPages() {
  const pages = [
    ...el.preview.querySelectorAll('section.docx')
  ];

  if (pages.length) return pages;

  const wrapper = el.preview.querySelector('.docx-wrapper');

  if (wrapper) {
    return [...wrapper.children].filter(
      (node) => node.nodeType === Node.ELEMENT_NODE
    );
  }

  return el.preview.firstElementChild
    ? [el.preview.firstElementChild]
    : [el.preview];
}

/* =========================================
   CONVERT WORD TO PDF
========================================= */

async function convertWordToPdf() {
  if (!selectedFile || busy) return;

  busy = true;

  el.convert.disabled = true;
  el.convert.querySelector('span').textContent = 'Memproses…';

  clearStatus();
  setProgress(2);

  try {
    const pages = getDocxPages();

    if (!pages.length) {
      throw new Error('Halaman hasil render DOCX tidak ditemukan.');
    }

    let pdf = null;

    for (let index = 0; index < pages.length; index += 1) {
      const pageElement = pages[index];

      const rect = pageElement.getBoundingClientRect();

      if (!rect.width || !rect.height) {
        throw new Error(`Dimensi halaman ${index + 1} tidak valid.`);
      }

      const canvas = await html2canvas(pageElement, {
        scale: 2,
        backgroundColor: '#ffffff',
        useCORS: true,
        allowTaint: false,
        logging: false,
        width: Math.ceil(rect.width),
        height: Math.ceil(rect.height),
        windowWidth: Math.max(
          document.documentElement.clientWidth,
          Math.ceil(rect.width)
        ),
      });

      // Konversi CSS pixel ke milimeter.
      const pageWidthMm = rect.width * 25.4 / 96;
      const pageHeightMm = rect.height * 25.4 / 96;

      const orientation =
        pageWidthMm > pageHeightMm ? 'landscape' : 'portrait';

      if (!pdf) {
        pdf = new jsPDF({
          unit: 'mm',
          format: [pageWidthMm, pageHeightMm],
          orientation,
          compress: true,
        });

      } else {
        pdf.addPage(
          [pageWidthMm, pageHeightMm],
          orientation
        );
      }

      const imageData = canvas.toDataURL('image/png');

      pdf.addImage(
        imageData,
        'PNG',
        0,
        0,
        pageWidthMm,
        pageHeightMm,
        `docx-page-${index}`,
        'FAST'
      );

      canvas.width = 1;
      canvas.height = 1;

      setProgress(
        5 + ((index + 1) / pages.length) * 90
      );

      await new Promise(
        (resolve) => requestAnimationFrame(resolve)
      );
    }

    if (!pdf) {
      throw new Error('Tidak ada halaman yang berhasil diproses.');
    }

    const output =
      `${safeFilename(el.outputName.value)}.pdf`;

    pdf.save(output);

    setProgress(100);

    showStatus(
      `Konversi selesai. File ${output} berhasil dibuat.`,
      'success'
    );

  } catch (error) {
    console.error('Word to PDF error:', error);

    showStatus(
      `Konversi Word ke PDF gagal: ${error.message}`,
      'error'
    );

  } finally {
    busy = false;

    el.convert.disabled = !selectedFile;

    el.convert.querySelector('span').textContent =
      'Konversi ke PDF';
  }
}

/* =========================================
   DROPZONE
========================================= */

function bindDropzone() {
  el.dropzone.addEventListener('click', (event) => {
    if (!event.target.closest('button')) {
      el.input.click();
    }
  });

  el.dropzone.addEventListener('keydown', (event) => {
    if (
      event.key === 'Enter' ||
      event.key === ' '
    ) {
      event.preventDefault();
      el.input.click();
    }
  });

  el.dropzone.addEventListener('dragover', (event) => {
    event.preventDefault();
    el.dropzone.classList.add('is-dragover');
  });

  el.dropzone.addEventListener('dragleave', (event) => {
    if (!el.dropzone.contains(event.relatedTarget)) {
      el.dropzone.classList.remove('is-dragover');
    }
  });

  el.dropzone.addEventListener('drop', (event) => {
    event.preventDefault();

    el.dropzone.classList.remove('is-dragover');

    selectDocx(event.dataTransfer.files[0]);
  });
}

/* =========================================
   INITIALIZE
========================================= */

export function initWordToPdf() {
  el.browse.addEventListener(
    'click',
    () => el.input.click()
  );

  el.input.addEventListener(
    'change',
    (event) => selectDocx(event.target.files[0])
  );

  el.remove.addEventListener(
    'click',
    removeDocx
  );

  el.convert.addEventListener(
    'click',
    convertWordToPdf
  );

  bindDropzone();
}