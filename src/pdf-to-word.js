
import {
  getDocument,
  GlobalWorkerOptions,
} from 'pdfjs-dist';

import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.mjs?url';

import {
  Document,
  Packer,
  Paragraph,
  TextRun,
  Table,
  TableRow,
  TableCell,
  ImageRun,
  PageBreak,
  AlignmentType,
  HeadingLevel,
  WidthType,
  BorderStyle,
} from 'docx';

import { createWorker } from 'tesseract.js';

GlobalWorkerOptions.workerSrc = pdfWorkerUrl;

const MAX_PDF_SIZE = 50 * 1024 * 1024;
const MAX_PAGES = 80;

const TESSDATA_URL =
  'https://tessdata.projectnaptha.com/4.0.0';

const el = {
  input: document.querySelector('#pdfInput'),
  dropzone: document.querySelector('#pdfDropzone'),
  browse: document.querySelector('#pdfBrowseButton'),
  remove: document.querySelector('#pdfRemoveButton'),

  badge: document.querySelector('#pdfFileBadge'),
  details: document.querySelector('#pdfDetails'),
  fileName: document.querySelector('#pdfFileName'),
  fileSize: document.querySelector('#pdfFileSize'),

  enableOcr: document.querySelector('#enableOcr'),
  includePageImages: document.querySelector('#includePageImages'),

  outputName: document.querySelector('#pdfWordFileName'),

  status: document.querySelector('#pdfStatus'),
  convert: document.querySelector('#pdfConvertButton'),

  progress: document.querySelector('#pdfProgress'),
  progressText: document.querySelector('#pdfProgressText'),
};

let selectedFile = null;
let busy = false;


/* =========================================
   UTILITIES
========================================= */

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) {
    return '0 B';
  }

  const units = ['B', 'KB', 'MB', 'GB'];

  const index = Math.min(
    Math.floor(Math.log(bytes) / Math.log(1024)),
    3
  );

  return `${(bytes / (1024 ** index)).toFixed(index ? 1 : 0)} ${units[index]}`;
}

function safeFilename(value) {
  const cleaned = String(value || '')
    .trim()
    .replace(/\.docx$/i, '')
    .replace(/[\\/:*?"<>|]/g, '-')
    .replace(/\s+/g, '-')
    .replace(/-+/g, '-')
    .slice(0, 80);

  return cleaned || 'hasil-konversi-pdf';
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

function setProgress(value, message = '') {
  const percent = Math.max(0, Math.min(100, value));

  el.progress.hidden = false;

  el.progress.querySelector('span').style.width =
    `${percent}%`;

  el.progressText.hidden = false;

  el.progressText.textContent =
    message || `${Math.round(percent)}%`;
}

function clearProgress() {
  el.progress.hidden = true;
  el.progressText.hidden = true;

  el.progress.querySelector('span').style.width = '0%';
}


/* =========================================
   FILE MANAGEMENT
========================================= */

function setFile(file) {
  selectedFile = file;

  el.badge.textContent = '1 dokumen';
  el.fileName.textContent = file.name;
  el.fileSize.textContent = formatBytes(file.size);

  el.details.hidden = false;
  el.dropzone.hidden = true;
  el.convert.disabled = false;

  clearStatus();
  clearProgress();
}

function selectPdf(file) {
  if (!file) return;

  const isPdf =
    file.type === 'application/pdf' ||
    file.name.toLowerCase().endsWith('.pdf');

  if (!isPdf) {
    showStatus(
      'Format tidak didukung. Pilih file PDF.',
      'error'
    );

    return;
  }

  if (file.size > MAX_PDF_SIZE) {
    showStatus(
      'Ukuran PDF melebihi batas 50 MB.',
      'error'
    );

    return;
  }

  setFile(file);
  el.input.value = '';
}

function removePdf() {
  selectedFile = null;

  el.details.hidden = true;
  el.dropzone.hidden = false;

  el.badge.textContent = 'Belum ada file';

  el.convert.disabled = true;

  clearProgress();
  clearStatus();
}

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);

  const anchor = document.createElement('a');

  anchor.href = url;
  anchor.download = filename;

  document.body.appendChild(anchor);

  anchor.click();
  anchor.remove();

  window.setTimeout(() => {
    URL.revokeObjectURL(url);
  }, 30000);
}


/* =========================================
   PDF TEXT EXTRACTION
========================================= */

function buildTextRuns(items) {
  const runs = [];

  let previous = null;

  for (const item of items) {
    if (previous) {
      const gap =
        item.x - (previous.x + previous.width);

      if (gap > Math.max(1.5, item.fontSize * 0.12)) {
        runs.push(
          new TextRun({ text: ' ' })
        );
      }
    }

    const fontName =
      String(item.fontName || '').toLowerCase();

    const options = {
      text: item.text,
      size: Math.max(
        16,
        Math.min(48, Math.round(item.fontSize * 2))
      ),
      font: 'Arial',
    };

    if (/bold|black|heavy|demi|semibold/.test(fontName)) {
      options.bold = true;
    }

    if (/italic|oblique/.test(fontName)) {
      options.italics = true;
    }

    runs.push(new TextRun(options));

    previous = item;
  }

  return runs.length
    ? runs
    : [new TextRun({ text: '' })];
}


/* =========================================
   GROUP PDF TEXT INTO LINES
========================================= */

function collectPdfLines(textItems) {
  const sourceItems = textItems
    .filter((item) => item.str && item.str.trim())
    .map((item) => {
      const transform = item.transform || [
        10, 0, 0, 10, 0, 0
      ];

      const fontSize = Math.max(
        5,
        Math.min(
          60,
          Math.hypot(transform[0], transform[1]) ||
            item.height ||
            10
        )
      );

      return {
        text: item.str,
        x: Number(transform[4]) || 0,
        y: Number(transform[5]) || 0,
        width: Number(item.width) || 0,
        height: Number(item.height) || fontSize,
        fontSize,
        fontName: item.fontName || '',
      };
    });

  const lines = [];

  for (const item of sourceItems) {
    let line = null;

    const tolerance = Math.max(
      2.2,
      item.fontSize * 0.28
    );

    for (
      let index = lines.length - 1;
      index >= Math.max(0, lines.length - 12);
      index -= 1
    ) {
      if (
        Math.abs(lines[index].y - item.y) <= tolerance
      ) {
        line = lines[index];
        break;
      }
    }

    if (!line) {
      line = {
        y: item.y,
        items: [],
        fontSize: item.fontSize,
      };

      lines.push(line);
    }

    line.items.push(item);

    line.fontSize = Math.max(
      line.fontSize,
      item.fontSize
    );
  }

  lines.forEach((line) => {
    line.items.sort((a, b) => a.x - b.x);

    line.x1 = line.items[0]?.x || 0;

    const last = line.items[line.items.length - 1];

    line.x2 = last
      ? last.x + last.width
      : line.x1;

    line.text = line.items
      .map((item) => item.text)
      .join(' ')
      .replace(/\s+/g, ' ')
      .trim();
  });

  return lines.sort((a, b) => b.y - a.y);
}


/* =========================================
   DETECT TABLE STRUCTURE
========================================= */

function splitLineIntoCells(line) {
  const cells = [];

  let current = [];

  for (const item of line.items) {
    if (!current.length) {
      current.push(item);
      continue;
    }

    const previous = current[current.length - 1];

    const gap =
      item.x - (previous.x + previous.width);

    const threshold = Math.max(
      24,
      line.fontSize * 2.2
    );

    if (gap > threshold) {
      cells.push(current);
      current = [item];
    } else {
      current.push(item);
    }
  }

  if (current.length) {
    cells.push(current);
  }

  return cells;
}


/* =========================================
   DETECT ALIGNMENT
========================================= */

function inferAlignment(line, pageWidth) {
  const center = (line.x1 + line.x2) / 2;
  const lineWidth = line.x2 - line.x1;

  if (
    lineWidth < pageWidth * 0.85 &&
    Math.abs(center - pageWidth / 2) < pageWidth * 0.075
  ) {
    return AlignmentType.CENTER;
  }

  if (line.x1 > pageWidth * 0.55) {
    return AlignmentType.RIGHT;
  }

  return AlignmentType.LEFT;
}


/* =========================================
   CREATE WORD PARAGRAPH
========================================= */

function createParagraphFromLine(line, pageWidth) {
  const leftIndent = Math.max(
    0,
    Math.round((line.x1 - 30) * 20)
  );

  return new Paragraph({
    children: buildTextRuns(line.items),

    alignment: inferAlignment(line, pageWidth),

    indent:
      leftIndent > 0 && leftIndent < 2200
        ? { left: leftIndent }
        : undefined,

    spacing: {
      after: 70,
      line: 276,
    },
  });
}


/* =========================================
   TABLE DETECTION
========================================= */

function tableRowsAt(lines, startIndex) {
  const firstCells = splitLineIntoCells(
    lines[startIndex]
  );

  if (
    firstCells.length < 2 ||
    firstCells.length > 8
  ) {
    return null;
  }

  const selected = [
    {
      line: lines[startIndex],
      cells: firstCells,
    },
  ];

  const referenceStarts = firstCells.map(
    (cell) => cell[0]?.x || 0
  );

  for (
    let index = startIndex + 1;
    index < lines.length;
    index += 1
  ) {
    const cells = splitLineIntoCells(lines[index]);

    if (
      cells.length < 2 ||
      cells.length > 8 ||
      cells.length !== firstCells.length
    ) {
      break;
    }

    const aligned = cells.every((cell, column) => {
      return Math.abs(
        (cell[0]?.x || 0) - referenceStarts[column]
      ) < 22;
    });

    if (!aligned) break;

    selected.push({
      line: lines[index],
      cells,
    });
  }

  return selected.length >= 2
    ? selected
    : null;
}


/* =========================================
   CREATE WORD TABLE
========================================= */

function createTable(rows) {
  const columnCount = Math.max(
    ...rows.map((row) => row.cells.length)
  );

  const tableRows = rows.map((row) => {
    const cells = [];

    for (
      let column = 0;
      column < columnCount;
      column += 1
    ) {
      const items = row.cells[column] || [];

      cells.push(new TableCell({
        children: [
          new Paragraph({
            children: buildTextRuns(items),
          }),
        ],

        margins: {
          top: 70,
          bottom: 70,
          left: 90,
          right: 90,
        },

        verticalAlign: 'center',
      }));
    }

    return new TableRow({
      children: cells,
    });
  });

  const border = {
    style: BorderStyle.SINGLE,
    size: 1,
    color: 'C9D2E0',
  };

  return new Table({
    rows: tableRows,

    width: {
      size: 100,
      type: WidthType.PERCENTAGE,
    },

    borders: {
      top: border,
      bottom: border,
      left: border,
      right: border,
      insideHorizontal: border,
      insideVertical: border,
    },
  });
}


/* =========================================
   BUILD PAGE CONTENT
========================================= */

function buildPageBlocks(lines, pageWidth) {
  const output = [];

  for (let index = 0; index < lines.length;) {
    const table = tableRowsAt(lines, index);

    if (table) {
      output.push(createTable(table));
      index += table.length;
      continue;
    }

    output.push(
      createParagraphFromLine(lines[index], pageWidth)
    );

    index += 1;
  }

  return output;
}


/* =========================================
   OCR TEXT CONVERSION
========================================= */

function buildOcrLines(text) {
  return String(text || '')
    .split(/\r?\n/)
    .map((line) => line.trim())
    .filter(Boolean)
    .map((line) => ({
      y: 0,
      x1: 35,
      x2: 550,
      fontSize: 11,
      text: line,

      items: [{
        text: line,
        x: 35,
        y: 0,
        width: 515,
        height: 11,
        fontSize: 11,
        fontName: '',
      }],
    }));
}


/* =========================================
   RENDER PDF PAGE
========================================= */

async function renderPdfPage(page, scale = 1.5) {
  const viewport = page.getViewport({ scale });

  const canvas = document.createElement('canvas');

  const context = canvas.getContext('2d', {
    alpha: false,
  });

  if (!context) {
    throw new Error(
      'Canvas untuk membaca halaman PDF tidak tersedia.'
    );
  }

  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);

  context.fillStyle = '#ffffff';

  context.fillRect(
    0,
    0,
    canvas.width,
    canvas.height
  );

  // PDF.js 6 mendukung parameter canvas langsung.
  await page.render({
    canvas,
    viewport,
  }).promise;

  return canvas;
}


/* =========================================
   CANVAS TO PNG
========================================= */

async function canvasToPngBytes(canvas) {
  const blob = await new Promise((resolve, reject) => {
    canvas.toBlob((result) => {
      if (result) {
        resolve(result);
      } else {
        reject(
          new Error('Gagal menyimpan gambar halaman PDF.')
        );
      }
    }, 'image/png');
  });

  return new Uint8Array(
    await blob.arrayBuffer()
  );
}


/* =========================================
   ADD PAGE TEXT
========================================= */

function addPageText(
  children,
  pageNumber,
  lines,
  pageWidth,
  ocrUsed
) {
  children.push(new Paragraph({
    text:
      `Halaman ${pageNumber}` +
      `${ocrUsed ? ' — teks dikenali dengan OCR' : ''}`,

    heading: HeadingLevel.HEADING_2,

    spacing: {
      before: 120,
      after: 100,
    },
  }));

  if (!lines.length) {
    children.push(new Paragraph({
      children: [
        new TextRun({
          text: 'Tidak ada teks yang berhasil diekstrak dari halaman ini.',
          italics: true,
          color: '777777',
        }),
      ],
    }));

    return;
  }

  children.push(
    ...buildPageBlocks(lines, pageWidth)
  );
}


/* =========================================
   PROCESS PDF
========================================= */

async function processPdf(file) {
  const enableOcr = el.enableOcr.checked;
  const includePageImages = el.includePageImages.checked;

  const data = new Uint8Array(
    await file.arrayBuffer()
  );

  // Loading task harus disimpan agar bisa dihancurkan
  // dengan benar menggunakan API PDF.js 6.
  const loadingTask = getDocument({
    data,
    isEvalSupported: false,
  });

  let pdf = null;
  let ocrWorker = null;

  let pageCount = 0;
  let recognizedPages = 0;
  let pagesWithText = 0;

  const visualSnapshots = [];

  let documentChildren = [];

  try {
    pdf = await loadingTask.promise;

    pageCount = pdf.numPages;

    if (pageCount > MAX_PAGES) {
      throw new Error(
        `Dokumen memiliki ${pageCount} halaman. Batas versi ini ${MAX_PAGES} halaman untuk menjaga penggunaan memori browser.`
      );
    }

    documentChildren = [
      new Paragraph({
        text: 'Hasil Konversi PDF ke Word',
        heading: HeadingLevel.HEADING_1,
        spacing: { after: 100 },
      }),

      new Paragraph({
        children: [
          new TextRun({
            text: `Sumber: ${file.name}`,
            italics: true,
            color: '666666',
          }),
        ],
        spacing: { after: 200 },
      }),
    ];

    for (
      let pageNumber = 1;
      pageNumber <= pageCount;
      pageNumber += 1
    ) {
      const page = await pdf.getPage(pageNumber);

      let pageCanvas = null;

      try {
        const viewport = page.getViewport({
          scale: 1,
        });

        const textContent = await page.getTextContent();

        let lines = collectPdfLines(
          textContent.items || []
        );

        const extractedCharacters = lines.reduce(
          (sum, line) => sum + line.text.length,
          0
        );

        let ocrUsed = false;

        const needsOcr =
          enableOcr && extractedCharacters < 35;

        const shouldRenderImage =
          includePageImages || needsOcr;

        if (shouldRenderImage) {
          pageCanvas = await renderPdfPage(
            page,
            needsOcr ? 1.9 : 1.15
          );
        }

        /* =====================================
           OCR
        ===================================== */

        if (needsOcr && pageCanvas) {
          if (!ocrWorker) {
            setProgress(
              ((pageNumber - 1) / pageCount) * 80,
              'Memuat mesin OCR dan model bahasa Indonesia + Inggris…'
            );

            // Tesseract.js menerima beberapa bahasa
            // melalui array, misalnya ['ind', 'eng'].
            ocrWorker = await createWorker(
              ['ind', 'eng'],
              1,
              {
                langPath: TESSDATA_URL,

                logger: (message) => {
                  if (
                    message.status === 'recognizing text' &&
                    Number.isFinite(message.progress)
                  ) {
                    const base =
                      ((pageNumber - 1) / pageCount) * 80;

                    const span = 80 / pageCount;

                    setProgress(
                      base + (message.progress * span),
                      `OCR halaman ${pageNumber}/${pageCount}…`
                    );

                  } else if (message.status) {
                    el.progressText.textContent =
                      `OCR: ${message.status}`;
                  }
                },
              }
            );
          }

          const recognition = await ocrWorker.recognize(
            pageCanvas
          );

          const ocrText =
            recognition?.data?.text || '';

          if (ocrText.trim().length > 5) {
            lines = buildOcrLines(ocrText);

            ocrUsed = true;
            recognizedPages += 1;
          }
        }

        if (lines.length) {
          pagesWithText += 1;
        }

        /* =====================================
           WORD PAGE CONTENT
        ===================================== */

        if (pageNumber > 1) {
          documentChildren.push(
            new Paragraph({
              children: [new PageBreak()],
            })
          );
        }

        addPageText(
          documentChildren,
          pageNumber,
          lines,
          viewport.width,
          ocrUsed
        );

        /* =====================================
           SAVE ORIGINAL PAGE IMAGE
        ===================================== */

        if (includePageImages && pageCanvas) {
          const imageBytes = await canvasToPngBytes(
            pageCanvas
          );

          visualSnapshots.push({
            pageNumber,
            data: imageBytes,
            width: pageCanvas.width,
            height: pageCanvas.height,
          });
        }

        setProgress(
          (pageNumber / pageCount) * 88,
          `Membaca halaman ${pageNumber}/${pageCount}…`
        );

        await new Promise(
          (resolve) => requestAnimationFrame(resolve)
        );

      } finally {
        // Bersihkan canvas setelah halaman diproses.
        if (pageCanvas) {
          pageCanvas.width = 1;
          pageCanvas.height = 1;
        }

        page.cleanup();
      }
    }

  } finally {
    /* =====================================
       CLEANUP OCR
    ===================================== */

    if (ocrWorker) {
      try {
        await ocrWorker.terminate();
      } catch (error) {
        console.warn(
          'OCR worker cleanup warning:',
          error
        );
      }
    }

    /* =====================================
       CLEANUP PDF.JS 6
    ===================================== */

    // PENTING:
    // Gunakan loadingTask.destroy().
    // Jangan gunakan pdf.destroy().
    try {
      if (!loadingTask.destroyed) {
        await loadingTask.destroy();
      }
    } catch (error) {
      console.warn(
        'PDF.js loading task cleanup warning:',
        error
      );
    }
  }


  /* =========================================
     VISUAL APPENDIX
  ========================================= */

  if (
    includePageImages &&
    visualSnapshots.length
  ) {
    documentChildren.push(
      new Paragraph({
        children: [new PageBreak()],
      })
    );

    documentChildren.push(new Paragraph({
      text: 'Lampiran Visual — Halaman Asli PDF',
      heading: HeadingLevel.HEADING_1,
      spacing: { after: 180 },
    }));

    documentChildren.push(new Paragraph({
      children: [
        new TextRun({
          text: 'Gambar berikut mempertahankan tampilan halaman sumber sebagai referensi. Teks yang dapat diedit berada pada bagian utama dokumen.',
          italics: true,
          color: '666666',
        }),
      ],
      spacing: { after: 160 },
    }));

    for (
      let index = 0;
      index < visualSnapshots.length;
      index += 1
    ) {
      const snapshot = visualSnapshots[index];

      if (index > 0) {
        documentChildren.push(
          new Paragraph({
            children: [new PageBreak()],
          })
        );
      }

      // Batasi ukuran gambar agar tidak melewati
      // area halaman DOCX.
      const scale = Math.min(
        1,
        600 / snapshot.width,
        760 / snapshot.height
      );

      const imageWidth = Math.max(
        1,
        Math.round(snapshot.width * scale)
      );

      const imageHeight = Math.max(
        1,
        Math.round(snapshot.height * scale)
      );

      documentChildren.push(new Paragraph({
        children: [
          new TextRun({
            text: `Halaman sumber ${snapshot.pageNumber}`,
            bold: true,
          }),
        ],
        spacing: { after: 80 },
      }));

      documentChildren.push(new Paragraph({
        alignment: AlignmentType.CENTER,

        children: [
          new ImageRun({
            type: 'png',
            data: snapshot.data,

            transformation: {
              width: imageWidth,
              height: imageHeight,
            },
          }),
        ],
      }));
    }
  }


  /* =========================================
     CREATE DOCX
  ========================================= */

  const doc = new Document({
    creator: 'Document Converter — Photo to PDF',

    title: `Konversi ${file.name}`,

    description:
      'Dokumen DOCX hasil ekstraksi PDF di browser.',

    sections: [
      {
        properties: {
          page: {
            margin: {
              top: 850,
              right: 850,
              bottom: 850,
              left: 850,
            },
          },
        },

        children: documentChildren,
      },
    ],
  });

  setProgress(
    94,
    'Menyusun dokumen Word…'
  );

  const blob = await Packer.toBlob(doc);

  return {
    blob,
    pages: pageCount,
    recognizedPages,
    pagesWithText,

    hasVisualAppendix:
      includePageImages && visualSnapshots.length > 0,
  };
}


/* =========================================
   CONVERT PDF TO WORD
========================================= */

async function convertPdfToWord() {
  if (!selectedFile || busy) return;

  busy = true;

  el.convert.disabled = true;

  el.convert.querySelector('span').textContent =
    'Memproses…';

  clearStatus();

  setProgress(
    1,
    'Mempersiapkan dokumen PDF…'
  );

  try {
    const result = await processPdf(selectedFile);

    const filename =
      `${safeFilename(el.outputName.value)}.docx`;

    downloadBlob(
      result.blob,
      filename
    );

    setProgress(
      100,
      'Konversi selesai.'
    );

    const notes = [
      `${result.pages} halaman diproses`,
      `${result.recognizedPages} halaman dikenali OCR`,
      `${result.pagesWithText} halaman memiliki teks`,
    ];

    if (result.hasVisualAppendix) {
      notes.push('lampiran visual disertakan');
    }

    showStatus(
      `File ${filename} berhasil dibuat. ${notes.join(' · ')}. Periksa kembali tata letak dan hasil OCR.`,
      'success'
    );

  } catch (error) {
    console.error(
      'PDF to Word error:',
      error
    );

    showStatus(
      `Konversi PDF ke Word gagal: ${error.message}`,
      'error'
    );

  } finally {
    busy = false;

    el.convert.disabled = !selectedFile;

    el.convert.querySelector('span').textContent =
      'Konversi ke Word';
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

    selectPdf(event.dataTransfer.files[0]);
  });
}


/* =========================================
   INITIALIZE
========================================= */

export function initPdfToWord() {
  el.browse.addEventListener(
    'click',
    () => el.input.click()
  );

  el.input.addEventListener(
    'change',
    (event) => selectPdf(event.target.files[0])
  );

  el.remove.addEventListener(
    'click',
    removePdf
  );

  el.convert.addEventListener(
    'click',
    convertPdfToWord
  );

  bindDropzone();
}
