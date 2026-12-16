import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import { jsPDF } from 'jspdf';
import autoTable from 'jspdf-autotable';

const MAX_FILE_SIZE = 50 * 1024 * 1024;
const MAX_PREVIEW_ROWS = 50;
const MAX_PREVIEW_COLUMNS = 16;
const MAX_PDF_ROWS = 10000;
const MAX_PDF_CELLS = 100000;

const state = {
  file: null,
  kind: null,
  sheetNames: [],
  sheets: new Map(),
  activeSheet: null,
  visibleColumns: new Map(),
  detectedDelimiter: ',',
  delimiter: '',
  encoding: 'utf-8',
  busy: false,
};

const el = {
  input: document.querySelector('#spreadsheetInput'),
  dropzone: document.querySelector('#spreadsheetDropzone'),
  browse: document.querySelector('#spreadsheetBrowseButton'),
  replace: document.querySelector('#spreadsheetReplaceButton'),
  details: document.querySelector('#spreadsheetDetails'),
  badge: document.querySelector('#spreadsheetFileBadge'),
  fileIcon: document.querySelector('#spreadsheetFileIcon'),
  fileName: document.querySelector('#spreadsheetSourceFileName'),
  fileSize: document.querySelector('#spreadsheetFileSize'),

  csvOptions: document.querySelector('#csvOptions'),
  csvEncoding: document.querySelector('#csvEncoding'),
  csvDelimiter: document.querySelector('#csvDelimiter'),
  preserveCsvText: document.querySelector('#preserveCsvText'),
  reparseCsv: document.querySelector('#reparseCsvButton'),

  sheetSelect: document.querySelector('#spreadsheetSheetSelect'),
  hasHeader: document.querySelector('#spreadsheetHasHeader'),
  columnOptions: document.querySelector('#spreadsheetColumnOptions'),
  selectAllColumns: document.querySelector('#selectAllColumnsButton'),
  clearAllColumns: document.querySelector('#clearAllColumnsButton'),
  table: document.querySelector('#spreadsheetTable'),
  previewInfo: document.querySelector('#spreadsheetPreviewInfo'),
  detectedInfo: document.querySelector('#spreadsheetDetectedInfo'),
  previewNotice: document.querySelector('#spreadsheetPreviewNotice'),

  allSheets: document.querySelector('#spreadsheetAllSheets'),
  paperSize: document.querySelector('#spreadsheetPaperSize'),
  orientation: document.querySelector('#spreadsheetOrientation'),
  margin: document.querySelector('#spreadsheetMargin'),
  fontSize: document.querySelector('#spreadsheetFontSize'),
  repeatHeader: document.querySelector('#spreadsheetRepeatHeader'),
  outputName: document.querySelector('#spreadsheetFileName'),
  outputExtension: document.querySelector('#spreadsheetFileExtension'),

  xlsxButton: document.querySelector('#spreadsheetXlsxButton'),
  csvButton: document.querySelector('#spreadsheetCsvButton'),
  pdfButton: document.querySelector('#spreadsheetPdfButton'),

  status: document.querySelector('#spreadsheetStatus'),
  progress: document.querySelector('#spreadsheetProgress'),
  progressText: document.querySelector('#spreadsheetProgressText'),
};

/* =========================================
   UTILITIES
========================================= */

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '0 B';

  const units = ['B', 'KB', 'MB', 'GB'];

  const index = Math.min(
    Math.floor(Math.log(bytes) / Math.log(1024)),
    units.length - 1
  );

  return `${(bytes / (1024 ** index)).toFixed(index ? 1 : 0)} ${units[index]}`;
}

function escapeHtml(value) {
  return String(value ?? '').replace(/[&<>"']/g, (char) => ({
    '&': '&amp;',
    '<': '&lt;',
    '>': '&gt;',
    '"': '&quot;',
    "'": '&#39;',
  })[char]);
}

function cellToText(value) {
  if (value === null || value === undefined) return '';

  if (value instanceof Date) {
    return value.toLocaleDateString('id-ID');
  }

  if (typeof value === 'object') {
    return JSON.stringify(value);
  }

  return String(value);
}

function safeFilename(value, fallback = 'hasil-spreadsheet') {
  const cleaned = String(value || '')
    .trim()
    .replace(/\.(xlsx|xls|csv|pdf)$/i, '')
    .replace(/[\\/:*?"<>|]/g, '-')
    .replace(/\s+/g, '-')
    .replace(/-+/g, '-')
    .slice(0, 80);

  return cleaned || fallback;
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

function setProgress(percent, message) {
  const value = Math.max(0, Math.min(100, percent));

  el.progress.hidden = false;

  el.progress.querySelector('span').style.width =
    `${value}%`;

  el.progressText.hidden = false;
  el.progressText.textContent =
    message || `${Math.round(value)}%`;
}

function clearProgress() {
  el.progress.hidden = true;
  el.progressText.hidden = true;
  el.progress.querySelector('span').style.width = '0%';
}

/* =========================================
   TABLE DATA UTILITIES
========================================= */

function currentRows(sheetName = state.activeSheet) {
  return state.sheets.get(sheetName) || [];
}

function getColumnCount(rows) {
  return rows.reduce(
    (max, row) => Math.max(
      max,
      Array.isArray(row) ? row.length : 0
    ),
    0
  );
}

function ensureVisibleColumns(sheetName, columnCount) {
  const current = state.visibleColumns.get(sheetName);

  if (!current) {
    state.visibleColumns.set(
      sheetName,
      new Set(
        Array.from(
          { length: columnCount },
          (_, index) => index
        )
      )
    );

    return;
  }

  // Pertahankan pilihan kolom pengguna.
  for (let index = 0; index < columnCount; index += 1) {
    if (!current.has(index) && current.size > 0) continue;
  }

  state.visibleColumns.set(sheetName, current);
}

function selectedColumnIndexes(sheetName = state.activeSheet) {
  const rows = currentRows(sheetName);

  const count = getColumnCount(rows);

  ensureVisibleColumns(sheetName, count);

  const selected = state.visibleColumns.get(sheetName);

  return [...selected]
    .filter((index) => index >= 0 && index < count)
    .sort((a, b) => a - b);
}

function getColumnLabels(rows, hasHeader) {
  const count = getColumnCount(rows);

  if (!count) return [];

  if (hasHeader && rows.length) {
    return Array.from(
      { length: count },
      (_, index) => {
        const value = cellToText(rows[0]?.[index]).trim();

        return value || `Kolom ${index + 1}`;
      }
    );
  }

  return Array.from(
    { length: count },
    (_, index) => `Kolom ${index + 1}`
  );
}

function getTableData(
  sheetName,
  { selectedOnly = true } = {}
) {
  const rows = currentRows(sheetName);

  if (!rows.length) {
    return {
      headers: [],
      body: [],
      indexes: [],
    };
  }

  const hasHeader = el.hasHeader.checked;

  const labels = getColumnLabels(rows, hasHeader);

  const visibleIndexes = selectedOnly
    ? selectedColumnIndexes(sheetName)
    : labels.map((_, index) => index);

  const headers = visibleIndexes.map(
    (index) => labels[index]
  );

  const bodySource = hasHeader
    ? rows.slice(1)
    : rows;

  const body = bodySource.map(
    (row) => visibleIndexes.map(
      (index) => row[index] ?? ''
    )
  );

  return {
    headers,
    body,
    indexes: visibleIndexes,
  };
}

/* =========================================
   OUTPUT ACTIONS
========================================= */

function setOutputActions() {
  const hasFile = Boolean(
    state.file && state.sheetNames.length
  );

  const isCsv = state.kind === 'csv';

  el.xlsxButton.hidden = !hasFile || !isCsv;
  el.csvButton.hidden = !hasFile || isCsv;
  el.pdfButton.hidden = !hasFile;

  el.xlsxButton.disabled = !hasFile || state.busy;
  el.csvButton.disabled = !hasFile || state.busy;
  el.pdfButton.disabled = !hasFile || state.busy;

  el.allSheets.disabled =
    !hasFile || state.sheetNames.length < 2;

  el.allSheets.parentElement.hidden =
    !hasFile || state.sheetNames.length < 2;

  el.csvOptions.hidden = !isCsv;

  if (isCsv) {
    el.outputExtension.textContent = '.xlsx';
  } else {
    el.outputExtension.textContent = '.pdf';
  }
}

/* =========================================
   CSV IMPORT
========================================= */

async function decodeCsvFile(file) {
  const buffer = await file.arrayBuffer();

  const encoding = el.csvEncoding.value || 'utf-8';

  let text;

  try {
    text = new TextDecoder(
      encoding,
      { fatal: false }
    ).decode(buffer);

  } catch (error) {
    throw new Error(
      `Encoding ${encoding} tidak didukung browser ini.`
    );
  }

  // Menghapus UTF-8 BOM jika tersedia.
  return text.replace(/^\uFEFF/, '');
}

function parseCsvText(text, delimiter = '') {
  const result = Papa.parse(text, {
    delimiter: delimiter || '',
    dynamicTyping: false,
    skipEmptyLines: false,
    quoteChar: '"',
    escapeChar: '"',
    newline: '',
  });

  if (!Array.isArray(result.data)) {
    throw new Error(
      'Parser tidak menghasilkan baris CSV.'
    );
  }

  const rows = result.data
    .filter((row) => Array.isArray(row))
    .map((row) => row.map((value) => value ?? ''));

  return {
    rows,
    delimiter: result.meta?.delimiter || delimiter || ',',
    errors: result.errors || [],
  };
}

async function readCsv(file) {
  const text = await decodeCsvFile(file);

  const selectedDelimiter = el.csvDelimiter.value;

  const parsed = parseCsvText(
    text,
    selectedDelimiter
  );

  state.kind = 'csv';
  state.sheetNames = ['Data'];

  state.sheets = new Map([
    ['Data', parsed.rows]
  ]);

  state.activeSheet = 'Data';

  state.detectedDelimiter = parsed.delimiter;

  state.delimiter =
    selectedDelimiter || parsed.delimiter;

  state.visibleColumns.clear();

  const columnCount = getColumnCount(parsed.rows);

  ensureVisibleColumns('Data', columnCount);

  if (parsed.errors.length) {
    const serious = parsed.errors.filter(
      (item) => item.code === 'MissingQuotes'
    );

    if (serious.length) {
      showStatus(
        'CSV memuat tanda kutip yang tidak berpasangan. Periksa hasil pratinjau sebelum mengekspor.',
        'warning'
      );
    }
  }
}

/* =========================================
   EXCEL IMPORT
========================================= */

async function readExcel(file) {
  const data = await file.arrayBuffer();

  const workbook = XLSX.read(data, {
    type: 'array',
    raw: false,
    cellDates: false,
    dense: false,
  });
  if (!workbook.SheetNames?.length) {
    throw new Error(
      'Workbook tidak memiliki worksheet yang dapat dibaca.'
    );
  }

  state.kind = 'excel';

  state.sheetNames = workbook.SheetNames.slice();

  state.sheets = new Map();

  state.activeSheet = state.sheetNames[0];

  state.visibleColumns.clear();

  for (const sheetName of state.sheetNames) {
    const worksheet = workbook.Sheets[sheetName];

    const rows = XLSX.utils.sheet_to_json(
      worksheet,
      {
        header: 1,
        raw: false,
        defval: '',
        blankrows: false,
      }
    );

    state.sheets.set(sheetName, rows);

    ensureVisibleColumns(
      sheetName,
      getColumnCount(rows)
    );
  }
}

/* =========================================
   SELECT FILE
========================================= */

async function selectSpreadsheet(file) {
  if (!file) return;

  clearStatus();
  clearProgress();

  if (file.size > MAX_FILE_SIZE) {
    showStatus(
      'Ukuran file melebihi batas 50 MB. Gunakan file yang lebih kecil.',
      'error'
    );

    return;
  }

  const extension = file.name
    .split('.')
    .pop()
    .toLowerCase();

  const isCsv =
    extension === 'csv' ||
    file.type === 'text/csv';

  const isExcel = ['xlsx', 'xls'].includes(extension);

  if (!isCsv && !isExcel) {
    showStatus(
      'Format tidak didukung. Pilih file CSV, XLSX, atau XLS.',
      'error'
    );

    return;
  }

  state.file = file;
  state.busy = true;

  el.input.value = '';

  el.details.hidden = false;
  el.dropzone.hidden = true;

  el.badge.textContent = isCsv
    ? 'File CSV'
    : 'File Excel';

  el.fileIcon.textContent = isCsv
    ? 'CSV'
    : 'XLS';

  el.fileIcon.className =
    `document-file-icon spreadsheet-file-icon ${
      isCsv ? 'csv-file-icon' : ''
    }`;

  el.fileName.textContent = file.name;

  el.fileSize.textContent = formatBytes(file.size);

  try {
    showStatus('Membaca file spreadsheet…');

    setProgress(15, 'Membaca file…');

    if (isCsv) {
      await readCsv(file);
    } else {
      await readExcel(file);
    }

    const firstRows = currentRows();

    if (
      !firstRows.length ||
      !getColumnCount(firstRows)
    ) {
      throw new Error(
        'File tidak memiliki data tabel yang dapat ditampilkan.'
      );
    }

    el.sheetSelect.innerHTML = state.sheetNames
      .map((name) => (
        `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`
      ))
      .join('');

    el.sheetSelect.value = state.activeSheet;

    el.outputName.value = safeFilename(file.name);

    setProgress(100, 'File siap diproses.');

    renderSpreadsheet();

    setStatusForLoadedFile();

  } catch (error) {
    console.error('Spreadsheet import failed:', error);

    resetSpreadsheet();

    showStatus(
      `File tidak dapat dibaca: ${error.message}`,
      'error'
    );

  } finally {
    state.busy = false;

    setOutputActions();

    el.input.value = '';
  }
}

function setStatusForLoadedFile() {
  const rows = currentRows();

  const rowCount = rows.length;

  const columnCount = getColumnCount(rows);

  const fileKind =
    state.kind === 'csv' ? 'CSV' : 'Excel';

  const delimiterInfo = state.kind === 'csv'
    ? ` Pemisah terdeteksi: ${
        state.detectedDelimiter === '\t'
          ? 'Tab'
          : state.detectedDelimiter
      }.`
    : '';

  showStatus(
    `${fileKind} berhasil dibaca: ${state.sheetNames.length} worksheet, ${rowCount.toLocaleString('id-ID')} baris dan ${columnCount} kolom pada worksheet aktif.${delimiterInfo}`,
    'success',
  );
}

function resetSpreadsheet() {
  state.file = null;
  state.kind = null;
  state.sheetNames = [];
  state.sheets.clear();
  state.activeSheet = null;
  state.visibleColumns.clear();
  state.busy = false;

  el.details.hidden = true;
  el.dropzone.hidden = false;

  el.badge.textContent = 'Belum ada file';
  el.fileName.textContent = '';
  el.fileSize.textContent = '';

  el.sheetSelect.innerHTML = '';
  el.columnOptions.innerHTML = '';
  el.table.innerHTML = '';

  el.detectedInfo.textContent = '-';

  el.previewInfo.textContent =
    'Maksimal 50 baris ditampilkan.';

  el.previewNotice.textContent = '';

  clearProgress();
  clearStatus();

  setOutputActions();
}

/* =========================================
   COLUMN FILTERS
========================================= */

function renderColumnOptions() {
  const rows = currentRows();

  const count = getColumnCount(rows);

  const labels = getColumnLabels(
    rows,
    el.hasHeader.checked
  );

  const selected = new Set(
    selectedColumnIndexes()
  );

  if (!count) {
    el.columnOptions.innerHTML =
      '<span class="muted-small">Tidak ada kolom.</span>';

    return;
  }

  el.columnOptions.innerHTML = labels
    .map((label, index) => `
      <label class="column-option" title="${escapeHtml(label)}">
        <input
          type="checkbox"
          data-column-index="${index}"
          ${selected.has(index) ? 'checked' : ''}
        />
        <span>${escapeHtml(label)}</span>
      </label>
    `)
    .join('');
}

/* =========================================
   TABLE PREVIEW
========================================= */

function renderTablePreview() {
  const rows = currentRows();

  const rowCount = rows.length;

  const columnCount = getColumnCount(rows);

  const selected = selectedColumnIndexes();

  if (!selected.length) {
    el.table.innerHTML =
      '<div class="spreadsheet-empty">Pilih minimal satu kolom untuk melihat pratinjau.</div>';

    return;
  }

  const hasHeader = el.hasHeader.checked;

  const labels = getColumnLabels(
    rows,
    hasHeader
  );

  const bodyRows = hasHeader
    ? rows.slice(1)
    : rows;

  const visibleRows = bodyRows.slice(
    0,
    MAX_PREVIEW_ROWS
  );

  const head = selected
    .map((index) => (
      `<th>${escapeHtml(labels[index])}</th>`
    ))
    .join('');

  const body = visibleRows
    .map((row) => `
      <tr>
        ${selected.map((index) => (
          `<td title="${escapeHtml(cellToText(row[index]))}">${escapeHtml(cellToText(row[index]))}</td>`
        )).join('')}
      </tr>
    `)
    .join('');

  el.table.innerHTML = `
    <table class="data-preview-table">
      <thead>
        <tr>${head}</tr>
      </thead>

      <tbody>
        ${
          body ||
          `<tr><td colspan="${selected.length}">Tidak ada baris data.</td></tr>`
        }
      </tbody>
    </table>
  `;

  const displayedRows = visibleRows.length;

  el.previewInfo.textContent =
    `Menampilkan ${displayedRows.toLocaleString('id-ID')} dari ${bodyRows.length.toLocaleString('id-ID')} baris data.`;

  el.detectedInfo.textContent =
    `${rowCount.toLocaleString('id-ID')} baris · ${columnCount} kolom`;

  const notices = [];

  if (bodyRows.length > MAX_PREVIEW_ROWS) {
    notices.push(
      `Pratinjau dibatasi ${MAX_PREVIEW_ROWS} baris. Seluruh data tetap digunakan saat ekspor.`
    );
  }

  if (columnCount > MAX_PREVIEW_COLUMNS) {
    notices.push(
      `File memiliki ${columnCount} kolom. Gunakan pilihan kolom untuk menampilkan kolom yang diperlukan.`
    );
  }

  el.previewNotice.textContent = notices.join(' ');
}

/* =========================================
   RENDER SPREADSHEET
========================================= */

function renderSpreadsheet() {
  if (!state.file) return;

  const isCsv = state.kind === 'csv';

  el.csvOptions.hidden = !isCsv;

  el.sheetSelect.innerHTML = state.sheetNames
    .map((name) => (
      `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`
    ))
    .join('');

  el.sheetSelect.value = state.activeSheet;

  renderColumnOptions();
  renderTablePreview();
  setOutputActions();
}

/* =========================================
   CSV -> XLSX
========================================= */

function inferCsvCell(value) {
  const text = String(value ?? '');

  if (text === '') return '';

  // Jangan ubah angka dengan nol di depan.
  if (/^0\d+/.test(text)) return text;

  // Jangan ubah kode identitas panjang.
  if (/^\d{10,}$/.test(text)) return text;

  if (/^-?(?:0|[1-9]\d*)(?:\.\d+)?$/.test(text)) {
    const numeric = Number(text);

    if (Number.isFinite(numeric)) {
      return numeric;
    }
  }

  return text;
}

function convertCsvToXlsx() {
  if (
    state.kind !== 'csv' ||
    !state.file ||
    state.busy
  ) {
    return;
  }

  try {
    state.busy = true;

    setOutputActions();
    clearStatus();

    const rawRows = currentRows('Data');

    if (!rawRows.length) {
      throw new Error('CSV tidak memiliki data.');
    }

    const preserveText = el.preserveCsvText.checked;

    const aoa = rawRows.map(
      (row) => row.map((cell) => (
        preserveText
          ? String(cell ?? '')
          : inferCsvCell(cell)
      ))
    );

    const worksheet = XLSX.utils.aoa_to_sheet(
      aoa,
      { cellDates: false }
    );

    const workbook = XLSX.utils.book_new();

    XLSX.utils.book_append_sheet(
      workbook,
      worksheet,
      'Data'
    );

    const filename =
      `${safeFilename(el.outputName.value)}.xlsx`;

    XLSX.writeFile(
      workbook,
      filename,
      {
        bookType: 'xlsx',
        compression: true,
      }
    );

    showStatus(
      `Berhasil membuat ${filename}. ${
        preserveText
          ? 'Semua nilai disimpan sebagai teks agar kode tetap utuh.'
          : 'Angka yang aman dikonversi menjadi tipe numerik.'
      }`,
      'success',
    );

  } catch (error) {
    console.error('CSV to XLSX failed:', error);

    showStatus(
      `CSV ke XLSX gagal: ${error.message}`,
      'error'
    );

  } finally {
    state.busy = false;
    setOutputActions();
  }
}

/* =========================================
   EXCEL -> CSV
========================================= */

function exportSheetToCsv() {
  if (
    state.kind !== 'excel' ||
    !state.file ||
    state.busy
  ) {
    return;
  }

  try {
    const rows = currentRows();

    const indexes = selectedColumnIndexes();

    if (!rows.length || !indexes.length) {
      throw new Error(
        'Tidak ada data atau kolom yang dipilih.'
      );
    }

    const outputRows = rows.map(
      (row) => indexes.map(
        (index) => row[index] ?? ''
      )
    );

    const delimiter =
      el.csvDelimiter.value || ',';

    const csv = Papa.unparse(
      outputRows,
      {
        delimiter,
        newline: '\r\n',
        quotes: true,
        escapeFormulae: true,
      }
    );

    const blob = new Blob(
      ['\uFEFF', csv],
      {
        type: 'text/csv;charset=utf-8',
      }
    );

    const filename =
      `${safeFilename(el.outputName.value)}-${safeFilename(state.activeSheet, 'sheet')}.csv`;

    downloadBlob(blob, filename);

    showStatus(
      `Worksheet ${state.activeSheet} berhasil diekspor menjadi CSV.`,
      'success'
    );

  } catch (error) {
    console.error('Excel to CSV failed:', error);
    showStatus(
      `Ekspor CSV gagal: ${error.message}`,
      'error'
    );
  }
}

/* =========================================
   SPREADSHEET -> PDF
========================================= */

function getPdfOrientation(columnCount) {
  const requested = el.orientation.value;

  if (requested !== 'auto') {
    return requested;
  }

  return columnCount >= 7
    ? 'landscape'
    : 'portrait';
}

function exportSpreadsheetToPdf() {
  if (!state.file || state.busy) return;

  const targetSheets =
    state.kind === 'excel' && el.allSheets.checked
      ? state.sheetNames
      : [state.activeSheet];

  if (!targetSheets.length) {
    showStatus(
      'Tidak ada worksheet yang dapat diekspor.',
      'error'
    );

    return;
  }

  const planned = targetSheets.map((sheetName) => {
    const data = getTableData(sheetName);

    return {
      sheetName,
      ...data,
    };
  });

  const valid = planned.filter(
    (sheet) => sheet.headers.length > 0
  );

  if (!valid.length) {
    showStatus(
      'Pilih minimal satu kolom sebelum mengekspor PDF.',
      'error'
    );

    return;
  }

  const totalRows = valid.reduce(
    (sum, sheet) => sum + sheet.body.length,
    0
  );

  const totalCells = valid.reduce(
    (sum, sheet) => sum + (
      sheet.body.length * sheet.headers.length
    ),
    0
  );

  if (
    totalRows > MAX_PDF_ROWS ||
    totalCells > MAX_PDF_CELLS
  ) {
    showStatus(
      `Ekspor PDF dibatasi ${MAX_PDF_ROWS.toLocaleString('id-ID')} baris atau ${MAX_PDF_CELLS.toLocaleString('id-ID')} sel per proses. Kurangi jumlah worksheet/kolom atau pecah file terlebih dahulu.`,
      'warning'
    );

    return;
  }

  state.busy = true;

  setOutputActions();

  clearStatus();

  setProgress(5, 'Menyiapkan PDF…');

  try {
    const paper = el.paperSize.value;

    const margin = Number(el.margin.value);

    const fontSize = Number(el.fontSize.value);

    const repeatHeader = el.repeatHeader.checked;

    const filename =
      `${safeFilename(el.outputName.value)}.pdf`;

    let pdf = null;

    valid.forEach((sheet, sheetIndex) => {
      const orientation = getPdfOrientation(
        sheet.headers.length
      );

      if (!pdf) {
        pdf = new jsPDF({
          orientation,
          unit: 'mm',
          format: paper,
          compress: true,
          putOnlyUsedFonts: true,
        });

      } else {
        pdf.addPage(paper, orientation);
      }

      autoTable(pdf, {
        head: [
          sheet.headers.map(
            (value) => cellToText(value)
          )
        ],

        body: sheet.body.map(
          (row) => row.map(
            (value) => cellToText(value)
          )
        ),

        startY: margin + 13,

        margin: {
          top: margin + 13,
          right: margin,
          bottom: margin + 12,
          left: margin,
        },

        theme: 'grid',

        showHead: repeatHeader
          ? 'everyPage'
          : 'firstPage',

        styles: {
          font: 'helvetica',
          fontSize,

          cellPadding: fontSize <= 7 ? 1.5 : 2,

          overflow: 'linebreak',
          valign: 'middle',

          lineColor: [218, 225, 235],
          lineWidth: 0.15,

          textColor: [47, 59, 77],
        },

        headStyles: {
          fillColor: [43, 83, 174],
          textColor: [255, 255, 255],
          fontStyle: 'bold',
        },

        alternateRowStyles: {
          fillColor: [247, 249, 253],
        },

        // Jika kolom banyak, tabel boleh berlanjut secara horizontal.
        horizontalPageBreak: sheet.headers.length > 8,

        horizontalPageBreakRepeat:
          sheet.headers.length > 8
            ? [0]
            : undefined,

        didDrawPage: () => {
          pdf.setFont('helvetica', 'bold');
          pdf.setFontSize(9);
          pdf.setTextColor(47, 61, 85);

          pdf.text(
            `Worksheet: ${sheet.sheetName}`,
            margin,
            margin + 6
          );
        },
      });

      setProgress(
        10 + ((sheetIndex + 1) / valid.length) * 75,
        `Memproses worksheet ${sheetIndex + 1} dari ${valid.length}…`
      );
    });

    if (!pdf) {
      throw new Error(
        'Tidak ada tabel yang berhasil dibuat.'
      );
    }

    // Nomor halaman ditambahkan setelah seluruh worksheet selesai.
    const pageCount = pdf.getNumberOfPages();

    for (
      let page = 1;
      page <= pageCount;
      page += 1
    ) {
      pdf.setPage(page);

      const pageWidth =
        pdf.internal.pageSize.getWidth();

      const pageHeight =
        pdf.internal.pageSize.getHeight();

      pdf.setFont('helvetica', 'normal');
      pdf.setFontSize(8);
      pdf.setTextColor(115, 126, 145);

      pdf.text(
        `Halaman ${page} dari ${pageCount}`,
        pageWidth - margin,
        pageHeight - Math.max(3, margin / 2),
        {
          align: 'right',
        }
      );
    }

    pdf.save(filename);

    setProgress(100, 'PDF siap diunduh.');

    showStatus(
      `Berhasil membuat ${filename} dari ${valid.length} worksheet. Total ${totalRows.toLocaleString('id-ID')} baris data.`,
      'success'
    );

  } catch (error) {
    console.error('Spreadsheet to PDF failed:', error);

    showStatus(
      `Konversi spreadsheet ke PDF gagal: ${error.message}`,
      'error'
    );

  } finally {
    state.busy = false;
    setOutputActions();
  }
}

/* =========================================
   DOWNLOAD BLOB
========================================= */

function downloadBlob(blob, filename) {
  const url = URL.createObjectURL(blob);

  const anchor = document.createElement('a');

  anchor.href = url;
  anchor.download = filename;

  document.body.appendChild(anchor);

  anchor.click();
  anchor.remove();

  window.setTimeout(
    () => URL.revokeObjectURL(url),
    30000
  );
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

    selectSpreadsheet(
      event.dataTransfer.files[0]
    );
  });
}

/* =========================================
   EVENT BINDING
========================================= */

function bindEvents() {
  el.browse.addEventListener(
    'click',
    () => el.input.click()
  );

  el.replace.addEventListener(
    'click',
    () => el.input.click()
  );

  el.input.addEventListener(
    'change',
    (event) => selectSpreadsheet(event.target.files[0])
  );

  // Pilih worksheet.
  el.sheetSelect.addEventListener('change', () => {
    state.activeSheet = el.sheetSelect.value;

    renderSpreadsheet();
  });

  // Header.
  el.hasHeader.addEventListener(
    'change',
    renderSpreadsheet
  );

  // Pilih kolom.
  el.columnOptions.addEventListener('change', (event) => {
    const checkbox = event.target.closest(
      'input[data-column-index]'
    );

    if (!checkbox || !state.activeSheet) return;

    const index = Number(
      checkbox.dataset.columnIndex
    );

    const selected =
      state.visibleColumns.get(state.activeSheet)
      || new Set();

    if (checkbox.checked) {
      selected.add(index);
    } else {
      selected.delete(index);
    }

    state.visibleColumns.set(
      state.activeSheet,
      selected
    );

    renderTablePreview();
  });

  // Pilih semua kolom.
  el.selectAllColumns.addEventListener('click', () => {
    const count = getColumnCount(currentRows());

    state.visibleColumns.set(
      state.activeSheet,
      new Set(
        Array.from(
          { length: count },
          (_, index) => index
        )
      )
    );

    renderSpreadsheet();
  });

  // Kosongkan pilihan kolom.
  el.clearAllColumns.addEventListener('click', () => {
    state.visibleColumns.set(
      state.activeSheet,
      new Set()
    );

    renderSpreadsheet();
  });

  // Terapkan ulang encoding dan delimiter.
  el.reparseCsv.addEventListener('click', async () => {
    if (state.kind !== 'csv' || !state.file) return;

    const currentFile = state.file;

    try {
      showStatus(
        'Menerapkan encoding dan delimiter CSV…'
      );

      await readCsv(currentFile);

      renderSpreadsheet();

      setStatusForLoadedFile();

    } catch (error) {
      showStatus(
        `CSV gagal diproses ulang: ${error.message}`,
        'error'
      );
    }
  });

  el.csvDelimiter.addEventListener('change', () => {
    if (state.kind === 'csv') {
      el.reparseCsv.click();
    }
  });

  el.csvEncoding.addEventListener('change', () => {
    if (state.kind === 'csv') {
      el.reparseCsv.click();
    }
  });

  el.xlsxButton.addEventListener(
    'click',
    convertCsvToXlsx
  );

  el.csvButton.addEventListener(
    'click',
    exportSheetToCsv
  );

  el.pdfButton.addEventListener(
    'click',
    exportSpreadsheetToPdf
  );

  [
    el.paperSize,
    el.orientation,
    el.margin,
    el.fontSize,
    el.repeatHeader,
    el.allSheets,
  ].forEach((control) => {
    control.addEventListener('change', () => {
      if (state.file) {
        renderSpreadsheet();
      }
    });
  });
}

/* =========================================
   INITIALIZE
========================================= */

export function initSpreadsheetConverter() {
  bindDropzone();
  bindEvents();
  resetSpreadsheet();
}