import './style.css';
import { initPhotoToPdf } from './photo-pdf.js';

const initialized = new Set(['photo']);
const tabs = [...document.querySelectorAll('[data-tool]')];
const panels = [...document.querySelectorAll('[data-tool-panel]')];
const photoHowItWorks = document.querySelector('#photoHowItWorks');
const pending = new Map();

async function activateTool(tool) {
  tabs.forEach((button) => {
    const active = button.dataset.tool === tool;

    button.classList.toggle('is-active', active);
    button.setAttribute('aria-pressed', String(active));
  });

  panels.forEach((panel) => {
    panel.hidden = panel.dataset.toolPanel !== tool;
  });

  if (photoHowItWorks) {
    photoHowItWorks.hidden = tool !== 'photo';
  }

  if (initialized.has(tool)) return;

  if (pending.has(tool)) {
    return pending.get(tool);
  }

  const loading = (async () => {
    if (tool === 'word') {
      const module = await import('./word-to-pdf.js');
      module.initWordToPdf();

    } else if (tool === 'pdf') {
      const module = await import('./pdf-to-word.js');
      module.initPdfToWord();

    } else if (tool === 'spreadsheet') {
      const module = await import('./spreadsheet-converter.js');
      module.initSpreadsheetConverter();
    }

    initialized.add(tool);
  })();

  pending.set(tool, loading);

  try {
    await loading;

  } catch (error) {
    console.error(
      `Unable to initialize ${tool} converter:`,
      error
    );

    const statusIds = {
      word: '#wordStatus',
      pdf: '#pdfStatus',
      spreadsheet: '#spreadsheetStatus',
    };

    const status = document.querySelector(statusIds[tool]);

    if (status) {
      status.textContent =
        `Modul konversi tidak dapat dimuat: ${error.message}`;

      status.className = 'status-message error';
      status.hidden = false;
    }

  } finally {
    pending.delete(tool);
  }
}

tabs.forEach((button) => {
  button.addEventListener('click', () => {
    activateTool(button.dataset.tool);
  });
});

initPhotoToPdf();
activateTool('photo');