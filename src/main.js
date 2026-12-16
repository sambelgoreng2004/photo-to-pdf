
import { jsPDF } from 'jspdf';
import './style.css';

/* =========================================
   APPLICATION STATE
========================================= */

const state = {
  photos: [],
  dragIndex: null,
  isGenerating: false,
  cropEditor: null,
};

/* =========================================
   DOM ELEMENTS
========================================= */

const el = {
  fileInput: document.querySelector('#fileInput'),
  cameraInput: document.querySelector('#cameraInput'),
  browseButton: document.querySelector('#browseButton'),
  addMoreButton: document.querySelector('#addMoreButton'),
  cameraButton: document.querySelector('#cameraButton'),
  dropzone: document.querySelector('#dropzone'),

  photoSection: document.querySelector('#photoSection'),
  photoList: document.querySelector('#photoList'),
  emptyHint: document.querySelector('#emptyHint'),
  photoCount: document.querySelector('#photoCount'),

  paperSize: document.querySelector('#paperSize'),
  orientation: document.querySelector('#orientation'),
  margin: document.querySelector('#margin'),

  previewGrid: document.querySelector('#previewGrid'),
  previewCount: document.querySelector('#previewCount'),

  downloadSummary: document.querySelector('#downloadSummary'),
  fileName: document.querySelector('#fileName'),
  downloadButton: document.querySelector('#downloadButton'),

  statusMessage: document.querySelector('#statusMessage'),

  // Crop editor
  cropDialog: document.querySelector('#cropDialog'),
  cropTitle: document.querySelector('#cropTitle'),
  cropStageFrame: document.querySelector('#cropStageFrame'),
  cropStage: document.querySelector('#cropStage'),
  cropCanvas: document.querySelector('#cropCanvas'),
  cropSelection: document.querySelector('#cropSelection'),

  cropResetButton: document.querySelector('#cropResetButton'),
  cropCancelButton: document.querySelector('#cropCancelButton'),
  cropCancelFooter: document.querySelector('#cropCancelFooter'),
  cropApplyButton: document.querySelector('#cropApplyButton'),
};

/* =========================================
   CONSTANTS
========================================= */

const PAGE_SIZES = {
  a4: [210, 297],
  a5: [148, 210],
  letter: [215.9, 279.4],
  legal: [215.9, 355.6],
};

const ACCEPTED_TYPES = new Set([
  'image/jpeg',
  'image/png',
  'image/webp',
]);

const SVG = {
  grip: `
    <svg viewBox="0 0 20 20" fill="none">
      <path d="M7 5h.01M7 10h.01M7 15h.01M13 5h.01M13 10h.01M13 15h.01"
        stroke="currentColor" stroke-width="2.7" stroke-linecap="round"/>
    </svg>
  `,

  rotate: `
    <svg viewBox="0 0 20 20" fill="none">
      <path d="M4.2 8a6.2 6.2 0 1 1-.1 4.3M4 3.8v4.5h4.5"
        stroke="currentColor" stroke-width="1.5"
        stroke-linecap="round" stroke-linejoin="round"/>
      <path d="M10 6.5v4l2.5 1.5"
        stroke="currentColor" stroke-width="1.5"
        stroke-linecap="round"/>
    </svg>
  `,

  trash: `
    <svg viewBox="0 0 20 20" fill="none">
      <path d="M4.5 6h11l-.7 10.2a1.5 1.5 0 0 1-1.5 1.4H6.7a1.5 1.5 0 0 1-1.5-1.4L4.5 6ZM3 4h14M8 4V2.7h4V4M8 8.5v6M12 8.5v6"
        stroke="currentColor" stroke-width="1.4"
        stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
  `,

  up: `
    <svg viewBox="0 0 20 20" fill="none">
      <path d="m5 12 5-5 5 5"
        stroke="currentColor" stroke-width="1.7"
        stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
  `,

  down: `
    <svg viewBox="0 0 20 20" fill="none">
      <path d="m5 8 5 5 5-5"
        stroke="currentColor" stroke-width="1.7"
        stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
  `,

  crop: `
    <svg viewBox="0 0 20 20" fill="none">
      <path d="M6 2.5v11a.5.5 0 0 0 .5.5h11M2.5 6h11a.5.5 0 0 1 .5.5v11"
        stroke="currentColor" stroke-width="1.6"
        stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
  `,
};

/* =========================================
   GENERAL UTILITIES
========================================= */

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';

  const units = ['B', 'KB', 'MB', 'GB'];

  const index = Math.min(
    Math.floor(Math.log(bytes) / Math.log(1024)),
    units.length - 1
  );

  const value = bytes / (1024 ** index);

  return `${value.toFixed(index === 0 ? 0 : 1)} ${units[index]}`;
}

function escapeHtml(value) {
  return String(value).replace(/[&<>"']/g, (char) => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;',
  })[char]);
}

function announce(message, type = 'info') {
  el.statusMessage.textContent = message;
  el.statusMessage.className = `status-message ${type}`;
  el.statusMessage.hidden = false;
}

function clearAnnouncement() {
  el.statusMessage.hidden = true;
  el.statusMessage.textContent = '';
}

function clamp(value, min, max) {
  return Math.min(max, Math.max(min, value));
}

/* =========================================
   IMAGE READER
========================================= */

function readAsDataURL(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();

    reader.onload = () => resolve(reader.result);

    reader.onerror = () => {
      reject(new Error(`Tidak dapat membaca file ${file.name}.`));
    };

    reader.readAsDataURL(file);
  });
}

function loadImage(src) {
  return new Promise((resolve, reject) => {
    const image = new Image();

    image.onload = () => resolve(image);

    image.onerror = () => {
      reject(new Error(
        'Foto tidak dapat dibuka. Pastikan format gambar didukung.'
      ));
    };

    image.src = src;
  });
}

/* =========================================
   READ JPEG EXIF ORIENTATION
========================================= */

async function readExifOrientation(file) {
  if (file.type !== 'image/jpeg') return 1;

  try {
    const buffer = await file.arrayBuffer();
    const view = new DataView(buffer);

    if (
      view.byteLength < 4 ||
      view.getUint16(0, false) !== 0xffd8
    ) {
      return 1;
    }

    let offset = 2;

    while (offset + 4 < view.byteLength) {
      if (view.getUint8(offset) !== 0xff) break;

      const marker = view.getUint8(offset + 1);
      const segmentLength = view.getUint16(offset + 2, false);

      if (segmentLength < 2) break;

      if (marker === 0xe1 && offset + 10 < view.byteLength) {
        const exifHeader = String.fromCharCode(
          view.getUint8(offset + 4),
          view.getUint8(offset + 5),
          view.getUint8(offset + 6),
          view.getUint8(offset + 7),
          view.getUint8(offset + 8),
          view.getUint8(offset + 9),
        );

        if (exifHeader === 'Exif\0\0') {
          const tiff = offset + 10;

          const byteOrder = view.getUint16(tiff, false);
          const littleEndian = byteOrder === 0x4949;

          if (!littleEndian && byteOrder !== 0x4d4d) return 1;

          if (view.getUint16(tiff + 2, littleEndian) !== 42) {
            return 1;
          }

          const ifdOffset = view.getUint32(tiff + 4, littleEndian);
          const ifd = tiff + ifdOffset;

          if (ifd + 2 > view.byteLength) return 1;

          const entryCount = view.getUint16(ifd, littleEndian);

          for (let index = 0; index < entryCount; index += 1) {
            const entry = ifd + 2 + (index * 12);

            if (entry + 12 > view.byteLength) break;

            const tag = view.getUint16(entry, littleEndian);

            if (tag === 0x0112) {
              const type = view.getUint16(entry + 2, littleEndian);
              const count = view.getUint32(entry + 4, littleEndian);

              if (type === 3 && count === 1) {
                const value = view.getUint16(entry + 8, littleEndian);

                return value >= 1 && value <= 8 ? value : 1;
              }
            }
          }
        }
      }

      if (marker === 0xd9 || marker === 0xda) break;

      offset += 2 + segmentLength;
    }
  } catch (error) {
    console.warn('EXIF orientation could not be read:', error);
  }

  return 1;
}

/* =========================================
   ADD PHOTOS
========================================= */

async function addFiles(fileList) {
  const files = Array.from(fileList || []);

  if (!files.length) return;

  clearAnnouncement();

  let added = 0;
  const rejected = [];

  for (const file of files) {
    if (!ACCEPTED_TYPES.has(file.type)) {
      rejected.push(`${file.name}: format tidak didukung`);
      continue;
    }

    try {
      const [dataUrl, exifOrientation] = await Promise.all([
        readAsDataURL(file),
        readExifOrientation(file),
      ]);

      const image = await loadImage(dataUrl);

      if (!image.naturalWidth || !image.naturalHeight) {
        throw new Error('Dimensi gambar tidak valid.');
      }

      state.photos.push({
        id: crypto.randomUUID(),
        file,
        dataUrl,
        previewUrl: URL.createObjectURL(file),
        name: file.name,

        width: image.naturalWidth,
        height: image.naturalHeight,

        rotation: 0,

        // Crop disimpan dalam koordinat relatif 0 sampai 1.
        crop: null,

        croppedPreviewUrl: null,
        exifOrientation,
      });

      added += 1;
    } catch (error) {
      rejected.push(`${file.name}: ${error.message}`);
    }
  }

  render();

  el.fileInput.value = '';
  el.cameraInput.value = '';

  if (rejected.length) {
    announce(
      `${added} foto ditambahkan. ${rejected.join('; ')}`,
      added ? 'warning' : 'error'
    );
  } else if (added) {
    announce(`${added} foto berhasil ditambahkan.`, 'success');
  }
}

/* =========================================
   PHOTO DIMENSIONS
========================================= */

function getPhotoDimensions(photo) {
  const isQuarterTurn = Math.abs(photo.rotation % 180) === 90;

  return isQuarterTurn
    ? { width: photo.height, height: photo.width }
    : { width: photo.width, height: photo.height };
}

function getProcessedPhotoDimensions(photo) {
  const dimensions = getPhotoDimensions(photo);

  if (!photo.crop) return dimensions;

  return {
    width: dimensions.width * photo.crop.width,
    height: dimensions.height * photo.crop.height,
  };
}

/* =========================================
   PDF PAGE DIMENSIONS
========================================= */

function getPageDimensions(photo) {
  const size = PAGE_SIZES[el.paperSize.value] || PAGE_SIZES.a4;

  const requested = el.orientation.value;
  const imageDimensions = getProcessedPhotoDimensions(photo);

  let orientation = requested;

  if (orientation === 'auto') {
    orientation =
      imageDimensions.width > imageDimensions.height
        ? 'landscape'
        : 'portrait';
  }

  const [shortSide, longSide] = size;

  return orientation === 'landscape'
    ? {
        width: longSide,
        height: shortSide,
        orientation,
      }
    : {
        width: shortSide,
        height: longSide,
        orientation,
      };
}

/* =========================================
   RENDER PHOTO LIST
========================================= */

function renderPhotoList() {
  el.photoList.innerHTML = state.photos.map((photo, index) => {
    const safeName = escapeHtml(photo.name);

    const previewSource =
      photo.croppedPreviewUrl || photo.previewUrl;

    const previewRotation =
      photo.croppedPreviewUrl ? 0 : photo.rotation;

    return `
      <article
        class="photo-card"
        draggable="true"
        data-id="${photo.id}"
        data-index="${index}"
      >

        <div class="drag-handle" title="Seret untuk mengurutkan">
          ${SVG.grip}
        </div>

        <div class="photo-thumb">
          <img
            src="${previewSource}"
            alt="Pratinjau ${safeName}"
            style="transform: rotate(${previewRotation}deg)"
          />
        </div>

        <div class="photo-meta">
          <strong title="${safeName}">${safeName}</strong>

          <span>
            ${photo.width} × ${photo.height} px
            · ${formatBytes(photo.file.size)}
          </span>

          <small>
            Halaman ${index + 1}
            ${photo.crop ? ' · Crop disesuaikan' : ''}
          </small>
        </div>

        <div class="photo-card-actions">

          <button
            class="icon-button"
            type="button"
            data-action="up"
            data-id="${photo.id}"
            aria-label="Pindahkan foto ke atas"
            title="Pindah ke atas"
            ${index === 0 ? 'disabled' : ''}
          >
            ${SVG.up}
          </button>

          <button
            class="icon-button"
            type="button"
            data-action="down"
            data-id="${photo.id}"
            aria-label="Pindahkan foto ke bawah"
            title="Pindah ke bawah"
            ${index === state.photos.length - 1 ? 'disabled' : ''}
          >
            ${SVG.down}
          </button>

          <button
            class="icon-button"
            type="button"
            data-action="rotate"
            data-id="${photo.id}"
            aria-label="Putar foto 90 derajat"
            title="Putar 90°"
          >
            ${SVG.rotate}
          </button>

          <button
            class="icon-button crop-action"
            type="button"
            data-action="crop"
            data-id="${photo.id}"
            aria-label="Potong foto secara manual"
            title="${photo.crop ? 'Ubah crop foto' : 'Crop foto'}"
          >
            ${SVG.crop}
          </button>

          <button
            class="icon-button danger"
            type="button"
            data-action="remove"
            data-id="${photo.id}"
            aria-label="Hapus foto"
            title="Hapus foto"
          >
            ${SVG.trash}
          </button>

        </div>
      </article>
    `;
  }).join('');

  el.photoList.querySelectorAll('.photo-card').forEach((card) => {
    card.addEventListener('dragstart', onDragStart);
    card.addEventListener('dragover', onDragOver);
    card.addEventListener('drop', onDrop);
    card.addEventListener('dragend', onDragEnd);
  });
}

/* =========================================
   RENDER PDF PREVIEW
========================================= */

function renderPreview() {
  if (!state.photos.length) {
    el.previewGrid.innerHTML = `
      <div class="preview-empty">
        <svg viewBox="0 0 24 24" fill="none">
          <path d="M6 3.75h8l4 4v12.5H6a2 2 0 0 1-2-2V5.75a2 2 0 0 1 2-2Z"
            stroke="currentColor" stroke-width="1.5"/>
          <path d="M14 3.75v4h4"
            stroke="currentColor" stroke-width="1.5"/>
        </svg>

        <span>Pratinjau muncul di sini</span>
      </div>
    `;

    return;
  }

  const previewItems = state.photos.slice(0, 6).map((photo, index) => {
    const page = getPageDimensions(photo);
    const ratio = page.width / page.height;

    const label =
      `${page.orientation === 'landscape' ? 'Landscape' : 'Portrait'} · ${el.paperSize.value.toUpperCase()}${photo.crop ? ' · Crop' : ''}`;

    const previewSource =
      photo.croppedPreviewUrl || photo.previewUrl;

    const previewRotation =
      photo.croppedPreviewUrl ? 0 : photo.rotation;

    return `
      <div class="preview-item">

        <div class="paper-preview ${ratio > 1 ? 'landscape' : 'portrait'}">

          <img
            src="${previewSource}"
            alt="Pratinjau halaman ${index + 1}"
            style="transform: rotate(${previewRotation}deg)"
          />

        </div>

        <div class="preview-label">
          <span>Halaman ${index + 1}</span>
          <small>${label}</small>
        </div>

      </div>
    `;
  }).join('');

  const extra = state.photos.length > 6
    ? `<div class="more-pages">+${state.photos.length - 6} halaman lainnya</div>`
    : '';

  el.previewGrid.innerHTML = previewItems + extra;
}

/* =========================================
   RENDER APPLICATION
========================================= */

function render() {
  const count = state.photos.length;

  el.photoCount.textContent = `${count} foto`;
  el.previewCount.textContent = `${count} halaman`;

  el.downloadSummary.textContent = count
    ? `${count} halaman · ${el.paperSize.value.toUpperCase()}`
    : 'Belum ada halaman';

  el.photoSection.hidden = count === 0;
  el.emptyHint.hidden = count !== 0;

  el.downloadButton.disabled =
    count === 0 || state.isGenerating;

  el.downloadButton.querySelector('span').textContent =
    state.isGenerating ? 'Membuat PDF…' : 'Unduh PDF';

  renderPhotoList();
  renderPreview();
}

/* =========================================
   DRAG AND DROP PHOTO ORDER
========================================= */

function onDragStart(event) {
  const card = event.currentTarget;

  state.dragIndex = Number(card.dataset.index);

  card.classList.add('dragging');

  event.dataTransfer.effectAllowed = 'move';

  event.dataTransfer.setData(
    'text/plain',
    String(state.dragIndex)
  );
}

function onDragOver(event) {
  event.preventDefault();
  event.dataTransfer.dropEffect = 'move';
}

function onDrop(event) {
  event.preventDefault();

  const targetIndex = Number(event.currentTarget.dataset.index);
  const sourceIndex = state.dragIndex;

  if (
    sourceIndex === null ||
    sourceIndex === targetIndex
  ) {
    return;
  }

  const [moved] = state.photos.splice(sourceIndex, 1);

  state.photos.splice(targetIndex, 0, moved);

  state.dragIndex = null;

  render();
}

function onDragEnd(event) {
  event.currentTarget.classList.remove('dragging');
  state.dragIndex = null;
}

function movePhoto(id, direction) {
  const index = state.photos.findIndex(
    (photo) => photo.id === id
  );

  const target = index + direction;

  if (
    index < 0 ||
    target < 0 ||
    target >= state.photos.length
  ) {
    return;
  }

  [
    state.photos[index],
    state.photos[target],
  ] = [
    state.photos[target],
    state.photos[index],
  ];

  render();
}

/* =========================================
   PHOTO ACTIONS
========================================= */

function clearCroppedPreview(photo) {
  if (photo.croppedPreviewUrl) {
    URL.revokeObjectURL(photo.croppedPreviewUrl);
  }

  photo.croppedPreviewUrl = null;
}

function handlePhotoAction(event) {
  const button = event.target.closest('button[data-action]');

  if (!button) return;

  const { action, id } = button.dataset;

  const index = state.photos.findIndex(
    (photo) => photo.id === id
  );

  if (index < 0) return;

  if (action === 'up') {
    movePhoto(id, -1);
  }

  if (action === 'down') {
    movePhoto(id, 1);
  }

  if (action === 'crop') {
    openCropEditor(id);
    return;
  }

  if (action === 'rotate') {
    const photo = state.photos[index];

    photo.rotation = (photo.rotation + 90) % 360;

    // Crop direset agar koordinat tidak bergeser
    // setelah foto mengalami rotasi.
    photo.crop = null;

    clearCroppedPreview(photo);

    render();

    announce(
      'Foto diputar. Area crop direset; sesuaikan kembali bila diperlukan.',
      'success'
    );
  }

  if (action === 'remove') {
    URL.revokeObjectURL(state.photos[index].previewUrl);

    clearCroppedPreview(state.photos[index]);

    state.photos.splice(index, 1);

    render();

    announce('Foto dihapus dari daftar.', 'success');
  }
}

/* =========================================
   CANVAS PROCESSING
========================================= */

async function createOrientedCanvas(
  photo,
  maxDimension = Infinity
) {
  const image = await loadImage(photo.dataUrl);

  const dimensions = getPhotoDimensions(photo);

  const scale = Number.isFinite(maxDimension)
    ? Math.min(
        1,
        maxDimension / Math.max(dimensions.width, dimensions.height)
      )
    : 1;

  const width = Math.max(
    1,
    Math.round(dimensions.width * scale)
  );

  const height = Math.max(
    1,
    Math.round(dimensions.height * scale)
  );

  const canvas = document.createElement('canvas');

  canvas.width = width;
  canvas.height = height;

  const context = canvas.getContext('2d');

  if (!context) {
    throw new Error(
      'Browser tidak dapat membuat kanvas untuk mengolah foto.'
    );
  }

  context.imageSmoothingEnabled = true;
  context.imageSmoothingQuality = 'high';

  context.translate(width / 2, height / 2);

  context.rotate(
    (photo.rotation * Math.PI) / 180
  );

  context.drawImage(
    image,
    -(photo.width * scale) / 2,
    -(photo.height * scale) / 2,
    photo.width * scale,
    photo.height * scale
  );

  return canvas;
}

/* =========================================
   CROP PIXEL CALCULATION
========================================= */

function getCropPixels(rect, width, height) {
  const x = clamp(
    Math.floor(rect.x * width),
    0,
    width - 1
  );

  const y = clamp(
    Math.floor(rect.y * height),
    0,
    height - 1
  );

  const right = clamp(
    Math.ceil((rect.x + rect.width) * width),
    x + 1,
    width
  );

  const bottom = clamp(
    Math.ceil((rect.y + rect.height) * height),
    y + 1,
    height
  );

  return {
    x,
    y,
    width: right - x,
    height: bottom - y,
  };
}

/* =========================================
   CROP PREVIEW
========================================= */

async function updateCroppedPreview(photo) {
  clearCroppedPreview(photo);

  if (!photo.crop) return;

  const source = await createOrientedCanvas(photo, 900);

  const pixels = getCropPixels(
    photo.crop,
    source.width,
    source.height
  );

  const scale = Math.min(
    1,
    800 / Math.max(pixels.width, pixels.height)
  );

  const preview = document.createElement('canvas');

  preview.width = Math.max(
    1,
    Math.round(pixels.width * scale)
  );

  preview.height = Math.max(
    1,
    Math.round(pixels.height * scale)
  );

  const context = preview.getContext('2d');

  if (!context) {
    throw new Error('Pratinjau crop tidak dapat dibuat.');
  }

  context.imageSmoothingEnabled = true;
  context.imageSmoothingQuality = 'high';

  context.drawImage(
    source,
    pixels.x,
    pixels.y,
    pixels.width,
    pixels.height,
    0,
    0,
    preview.width,
    preview.height
  );

  const blob = await new Promise((resolve, reject) => {
    preview.toBlob((result) => {
      if (result) {
        resolve(result);
      } else {
        reject(
          new Error('Pratinjau crop gagal disimpan sementara.')
        );
      }
    }, 'image/png');
  });

  photo.croppedPreviewUrl = URL.createObjectURL(blob);
}

/* =========================================
   CROP EDITOR COORDINATES
========================================= */

function getCropPoint(event) {
  const bounds = el.cropStage.getBoundingClientRect();

  return {
    x: clamp(
      (event.clientX - bounds.left) / bounds.width,
      0,
      1
    ),

    y: clamp(
      (event.clientY - bounds.top) / bounds.height,
      0,
      1
    ),
  };
}

/* =========================================
   RENDER CROP SELECTION
========================================= */

function renderCropSelection() {
  if (!state.cropEditor) return;

  const {
    x,
    y,
    width,
    height,
  } = state.cropEditor.rect;

  Object.assign(el.cropSelection.style, {
    left: `${x * 100}%`,
    top: `${y * 100}%`,
    width: `${width * 100}%`,
    height: `${height * 100}%`,
  });
}

/* =========================================
   RESPONSIVE CROP STAGE
========================================= */

function layoutCropStage() {
  if (
    !state.cropEditor ||
    !el.cropDialog.open
  ) {
    return;
  }

  const canvas = el.cropCanvas;

  const maxWidth = Math.max(
    220,
    el.cropStageFrame.clientWidth - 24
  );

  const maxHeight = Math.max(
    180,
    Math.min(window.innerHeight * 0.56, 620)
  );

  const scale = Math.min(
    maxWidth / canvas.width,
    maxHeight / canvas.height,
    1
  );

  const width = Math.max(
    1,
    Math.round(canvas.width * scale)
  );

  const height = Math.max(
    1,
    Math.round(canvas.height * scale)
  );

  el.cropStage.style.width = `${width}px`;
  el.cropStage.style.height = `${height}px`;

  canvas.style.width = `${width}px`;
  canvas.style.height = `${height}px`;

  renderCropSelection();
}

/* =========================================
   OPEN CROP EDITOR
========================================= */

async function openCropEditor(photoId) {
  const photo = state.photos.find(
    (item) => item.id === photoId
  );

  if (!photo) return;

  try {
    clearAnnouncement();

    // Gunakan versi preview yang dibatasi resolusinya
    // agar editor tetap ringan pada perangkat mobile.
    const source = await createOrientedCanvas(photo, 1800);

    el.cropCanvas.width = source.width;
    el.cropCanvas.height = source.height;

    const context = el.cropCanvas.getContext('2d');

    if (!context) {
      throw new Error(
        'Browser tidak dapat menampilkan editor crop.'
      );
    }

    context.drawImage(source, 0, 0);

    state.cropEditor = {
      photoId,

      rect: photo.crop
        ? { ...photo.crop }
        : {
            x: 0,
            y: 0,
            width: 1,
            height: 1,
          },

      gesture: null,
    };

    el.cropTitle.textContent = `Crop foto: ${photo.name}`;

    el.cropDialog.showModal();

    requestAnimationFrame(layoutCropStage);

  } catch (error) {
    console.error('Could not open crop editor:', error);

    announce(
      `Editor crop tidak dapat dibuka: ${error.message}`,
      'error'
    );
  }
}

/* =========================================
   CROP POINTER DOWN
========================================= */

function onCropPointerDown(event) {
  if (!state.cropEditor) return;

  const point = getCropPoint(event);

  const handle =
    event.target.closest('[data-handle]')?.dataset.handle || null;

  const rect = state.cropEditor.rect;

  const inside =
    point.x >= rect.x &&
    point.x <= rect.x + rect.width &&
    point.y >= rect.y &&
    point.y <= rect.y + rect.height;

  let mode = 'create';

  if (handle) {
    mode = 'resize';
  } else if (inside) {
    mode = 'move';
  }

  state.cropEditor.gesture = {
    mode,
    handle,
    start: point,
    initial: { ...rect },
  };

  el.cropStage.setPointerCapture(event.pointerId);

  event.preventDefault();
}

/* =========================================
   CROP POINTER MOVE
========================================= */

function onCropPointerMove(event) {
  if (!state.cropEditor?.gesture) return;

  const gesture = state.cropEditor.gesture;

  const point = getCropPoint(event);

  const dx = point.x - gesture.start.x;
  const dy = point.y - gesture.start.y;

  const minSize = 0.025;

  let next = { ...gesture.initial };

  // Membuat area crop baru.
  if (gesture.mode === 'create') {
    const left = Math.min(gesture.start.x, point.x);
    const top = Math.min(gesture.start.y, point.y);

    next = {
      x: left,
      y: top,
      width: Math.max(minSize, Math.abs(dx)),
      height: Math.max(minSize, Math.abs(dy)),
    };

    next.width = Math.min(
      next.width,
      1 - next.x
    );

    next.height = Math.min(
      next.height,
      1 - next.y
    );
  }

  // Menggeser area crop.
  else if (gesture.mode === 'move') {
    next.x = clamp(
      gesture.initial.x + dx,
      0,
      1 - gesture.initial.width
    );

    next.y = clamp(
      gesture.initial.y + dy,
      0,
      1 - gesture.initial.height
    );
  }

  // Mengubah ukuran area crop.
  else {
    const handle = gesture.handle;

    const initial = gesture.initial;

    const right = initial.x + initial.width;
    const bottom = initial.y + initial.height;

    if (handle.includes('w')) {
      next.x = clamp(
        point.x,
        0,
        right - minSize
      );

      next.width = right - next.x;
    }

    if (handle.includes('e')) {
      next.width = clamp(
        point.x - initial.x,
        minSize,
        1 - initial.x
      );
    }

    if (handle.includes('n')) {
      next.y = clamp(
        point.y,
        0,
        bottom - minSize
      );

      next.height = bottom - next.y;
    }

    if (handle.includes('s')) {
      next.height = clamp(
        point.y - initial.y,
        minSize,
        1 - initial.y
      );
    }
  }

  state.cropEditor.rect = next;

  renderCropSelection();
}

/* =========================================
   END CROP GESTURE
========================================= */

function endCropGesture() {
  if (state.cropEditor) {
    state.cropEditor.gesture = null;
  }
}

/* =========================================
   RESET CROP
========================================= */

function resetCropSelection() {
  if (!state.cropEditor) return;

  state.cropEditor.rect = {
    x: 0,
    y: 0,
    width: 1,
    height: 1,
  };

  renderCropSelection();
}

/* =========================================
   APPLY CROP
========================================= */

async function applyCropSelection() {
  if (!state.cropEditor) return;

  const editor = state.cropEditor;

  const photo = state.photos.find(
    (item) => item.id === editor.photoId
  );

  if (!photo) {
    el.cropDialog.close();
    return;
  }

  const rect = editor.rect;

  const isFullImage =
    rect.x <= 0.002 &&
    rect.y <= 0.002 &&
    rect.width >= 0.996 &&
    rect.height >= 0.996;

  photo.crop = isFullImage
    ? null
    : { ...rect };

  el.cropApplyButton.disabled = true;
  el.cropApplyButton.textContent = 'Menerapkan…';

  try {
    await updateCroppedPreview(photo);

    el.cropDialog.close();

    render();

    announce(
      photo.crop
        ? 'Area crop berhasil diterapkan ke foto.'
        : 'Crop direset. Seluruh foto akan digunakan.',
      'success'
    );

  } catch (error) {
    console.error('Could not apply crop:', error);

    photo.crop = null;

    clearCroppedPreview(photo);

    announce(
      `Crop tidak dapat diterapkan: ${error.message}`,
      'error'
    );

  } finally {
    el.cropApplyButton.disabled = false;
    el.cropApplyButton.textContent = 'Terapkan crop';
  }
}

/* =========================================
   PDF FILENAME
========================================= */

function sanitizeFilename(value) {
  const cleaned = value
    .trim()
    .replace(/\.pdf$/i, '')
    .replace(/[\\/:*?"<>|]/g, '-')
    .replace(/\s+/g, '-')
    .replace(/-+/g, '-')
    .slice(0, 80);

  return cleaned || 'hasil-konversi';
}

/* =========================================
   IMAGE FORMAT
========================================= */

function getPdfFormat(file) {
  if (file.type === 'image/jpeg') return 'JPEG';
  if (file.type === 'image/png') return 'PNG';
  if (file.type === 'image/webp') return 'WEBP';

  throw new Error(
    `Format ${file.type || 'tidak dikenal'} belum didukung.`
  );
}

/* =========================================
   PREPARE IMAGE FOR PDF
========================================= */

async function createPdfImagePayload(photo) {
  const needsCanvas =
    photo.crop ||
    photo.rotation !== 0 ||
    photo.exifOrientation !== 1;

  // Foto tanpa edit menggunakan file sumber secara langsung.
  if (!needsCanvas) {
    return {
      dataUrl: photo.dataUrl,
      format: getPdfFormat(photo.file),
      width: photo.width,
      height: photo.height,
    };
  }

  // Foto yang diedit dirender sebagai PNG lossless.
  const source = await createOrientedCanvas(photo);

  const crop = photo.crop || {
    x: 0,
    y: 0,
    width: 1,
    height: 1,
  };

  const pixels = getCropPixels(
    crop,
    source.width,
    source.height
  );

  const canvas = document.createElement('canvas');

  canvas.width = pixels.width;
  canvas.height = pixels.height;

  const context = canvas.getContext('2d');

  if (!context) {
    throw new Error(
      'Browser tidak dapat menyiapkan hasil crop.'
    );
  }

  context.drawImage(
    source,
    pixels.x,
    pixels.y,
    pixels.width,
    pixels.height,
    0,
    0,
    canvas.width,
    canvas.height
  );

  return {
    dataUrl: canvas.toDataURL('image/png'),
    format: 'PNG',
    width: canvas.width,
    height: canvas.height,
  };
}

/* =========================================
   ADD IMAGE TO PDF
========================================= */

async function addPhotoToPdf(pdf, photo, pageIndex) {
  const page = getPageDimensions(photo);

  const margin = Number(el.margin.value);

  const availableWidth = page.width - (margin * 2);
  const availableHeight = page.height - (margin * 2);

  if (
    availableWidth <= 0 ||
    availableHeight <= 0
  ) {
    throw new Error(
      'Margin terlalu besar untuk ukuran halaman yang dipilih.'
    );
  }

  const payload = await createPdfImagePayload(photo);

  // FIT TO PAGE: gunakan contain, bukan cover.
  // Seluruh bagian foto tetap terlihat.
  const scale = Math.min(
    availableWidth / payload.width,
    availableHeight / payload.height
  );

  const drawnWidth = payload.width * scale;
  const drawnHeight = payload.height * scale;

  // Posisi gambar di tengah halaman.
  const x = (page.width - drawnWidth) / 2;
  const y = (page.height - drawnHeight) / 2;

  pdf.addImage(
    payload.dataUrl,
    payload.format,
    x,
    y,
    drawnWidth,
    drawnHeight,
    `photo-${pageIndex}`,
    'NONE'
  );
}

/* =========================================
   GENERATE PDF
========================================= */

async function generatePdf() {
  if (
    !state.photos.length ||
    state.isGenerating
  ) {
    return;
  }

  state.isGenerating = true;

  render();
  clearAnnouncement();

  try {
    const firstPage = getPageDimensions(state.photos[0]);

    const pdf = new jsPDF({
      orientation: firstPage.orientation,
      unit: 'mm',
      format: [
        firstPage.width,
        firstPage.height,
      ],
      compress: false,
      putOnlyUsedFonts: true,
    });

    for (
      let index = 0;
      index < state.photos.length;
      index += 1
    ) {
      const photo = state.photos[index];

      if (index > 0) {
        const page = getPageDimensions(photo);

        pdf.addPage(
          [page.width, page.height],
          page.orientation
        );
      }

      await addPhotoToPdf(
        pdf,
        photo,
        index
      );

      // Memberi waktu browser merender UI.
      await new Promise(
        (resolve) => requestAnimationFrame(resolve)
      );
    }

    const filename =
      `${sanitizeFilename(el.fileName.value)}.pdf`;

    pdf.save(filename);

    announce(
      `PDF berhasil dibuat: ${filename}`,
      'success'
    );

  } catch (error) {
    console.error('PDF generation failed:', error);

    announce(
      `Gagal membuat PDF: ${error.message}`,
      'error'
    );

  } finally {
    state.isGenerating = false;
    render();
  }
}

/* =========================================
   EVENT LISTENERS
========================================= */

// Upload
el.browseButton.addEventListener(
  'click',
  () => el.fileInput.click()
);

el.addMoreButton.addEventListener(
  'click',
  () => el.fileInput.click()
);

el.cameraButton.addEventListener(
  'click',
  () => el.cameraInput.click()
);

el.fileInput.addEventListener(
  'change',
  (event) => addFiles(event.target.files)
);

el.cameraInput.addEventListener(
  'change',
  (event) => addFiles(event.target.files)
);

// Photo actions
el.photoList.addEventListener(
  'click',
  handlePhotoAction
);

// PDF
el.downloadButton.addEventListener(
  'click',
  generatePdf
);

// Crop pointer events
el.cropStage.addEventListener(
  'pointerdown',
  onCropPointerDown
);

el.cropStage.addEventListener(
  'pointermove',
  onCropPointerMove
);

el.cropStage.addEventListener(
  'pointerup',
  endCropGesture
);

el.cropStage.addEventListener(
  'pointercancel',
  endCropGesture
);

// Crop buttons
el.cropResetButton.addEventListener(
  'click',
  resetCropSelection
);

el.cropCancelButton.addEventListener(
  'click',
  () => el.cropDialog.close()
);

el.cropCancelFooter.addEventListener(
  'click',
  () => el.cropDialog.close()
);

el.cropApplyButton.addEventListener(
  'click',
  applyCropSelection
);

// Close crop editor
el.cropDialog.addEventListener(
  'close',
  () => {
    state.cropEditor = null;
  }
);

// Responsive crop editor
window.addEventListener(
  'resize',
  layoutCropStage
);

// PDF settings
[
  el.paperSize,
  el.orientation,
  el.margin,
].forEach((control) => {
  control.addEventListener('change', render);
});

/* =========================================
   DROPZONE EVENTS
========================================= */

el.dropzone.addEventListener('click', (event) => {
  if (event.target.closest('button')) return;

  el.fileInput.click();
});

el.dropzone.addEventListener('keydown', (event) => {
  if (
    event.key === 'Enter' ||
    event.key === ' '
  ) {
    event.preventDefault();
    el.fileInput.click();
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

  addFiles(event.dataTransfer.files);
});

/* =========================================
   CLEANUP
========================================= */

window.addEventListener('beforeunload', () => {
  state.photos.forEach((photo) => {
    URL.revokeObjectURL(photo.previewUrl);

    if (photo.croppedPreviewUrl) {
      URL.revokeObjectURL(photo.croppedPreviewUrl);
    }
  });
});

/* =========================================
   INITIALIZE
========================================= */

render();
