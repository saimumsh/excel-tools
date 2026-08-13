function setupTabs() {
  const tabs = Array.from(document.querySelectorAll('.tab-btn'));
  if (!tabs.length) return;

  function activate(tab, { focus } = { focus: true }) {
    tabs.forEach((t) => {
      const isActive = t === tab;
      t.classList.toggle('active', isActive);
      t.setAttribute('aria-selected', String(isActive));
      t.tabIndex = isActive ? 0 : -1;
      document.getElementById(t.dataset.panel).classList.toggle('hidden', !isActive);
    });
    if (focus) tab.focus();
  }

  tabs.forEach((tab, idx) => {
    tab.addEventListener('click', () => activate(tab, { focus: false }));

    tab.addEventListener('keydown', (e) => {
      let targetIdx = null;
      if (e.key === 'ArrowRight') targetIdx = (idx + 1) % tabs.length;
      else if (e.key === 'ArrowLeft') targetIdx = (idx - 1 + tabs.length) % tabs.length;
      else if (e.key === 'Home') targetIdx = 0;
      else if (e.key === 'End') targetIdx = tabs.length - 1;

      if (targetIdx !== null) {
        e.preventDefault();
        activate(tabs[targetIdx]);
      }
    });
  });
}

function filenameFromResponse(res, fallback) {
  const disposition = res.headers.get('Content-Disposition') || '';
  const match = disposition.match(/filename="?([^";]+)"?/);
  return match ? match[1] : fallback;
}

function debounce(fn, delay) {
  let timer = null;
  return (...args) => {
    clearTimeout(timer);
    timer = setTimeout(() => fn(...args), delay);
  };
}

function enableDragAndDrop(dropZone, fileInput) {
  if (!dropZone) return;
  ['dragover', 'dragenter'].forEach((evt) => {
    dropZone.addEventListener(evt, (e) => {
      e.preventDefault();
      dropZone.classList.add('drag-active');
    });
  });
  ['dragleave', 'dragend'].forEach((evt) => {
    dropZone.addEventListener(evt, () => dropZone.classList.remove('drag-active'));
  });
  dropZone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropZone.classList.remove('drag-active');
    if (e.dataTransfer.files.length) {
      fileInput.files = e.dataTransfer.files;
      fileInput.dispatchEvent(new Event('change'));
    }
  });
}

// Renders a real spreadsheet-style preview (actual rows/columns) of an xlsx
// blob into wrapEl, using the vendored SheetJS library. Returns metadata
// about the sheet so callers can build a summary line.
async function renderXlsxTablePreview(blob, wrapEl, { maxRows = 10, maxCols = 12 } = {}) {
  const buf = await blob.arrayBuffer();
  const workbook = XLSX.read(buf, { type: 'array' });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' });

  wrapEl.innerHTML = '';
  if (!rows.length) {
    const empty = document.createElement('p');
    empty.className = 'hint-text';
    empty.textContent = 'No data to preview.';
    wrapEl.appendChild(empty);
    return { sheetName, sheetCount: workbook.SheetNames.length, rowCount: 0 };
  }

  const displayRows = rows.slice(0, maxRows + 1);
  const colCount = Math.min(maxCols, rows.reduce((max, r) => Math.max(max, r.length), 1));

  const table = document.createElement('table');
  table.className = 'data-preview-table';

  const thead = document.createElement('thead');
  const headTr = document.createElement('tr');
  for (let c = 0; c < colCount; c++) {
    const th = document.createElement('th');
    th.textContent = displayRows[0][c] ?? '';
    headTr.appendChild(th);
  }
  thead.appendChild(headTr);
  table.appendChild(thead);

  const tbody = document.createElement('tbody');
  displayRows.slice(1).forEach((row) => {
    const tr = document.createElement('tr');
    for (let c = 0; c < colCount; c++) {
      const td = document.createElement('td');
      td.textContent = row[c] ?? '';
      tr.appendChild(td);
    }
    tbody.appendChild(tr);
  });
  table.appendChild(tbody);
  wrapEl.appendChild(table);

  return { sheetName, sheetCount: workbook.SheetNames.length, rowCount: rows.length - 1 };
}

function summarizeXlsxPreview(info) {
  const parts = [`Sheet "${info.sheetName}"`, `${info.rowCount} data row${info.rowCount === 1 ? '' : 's'}`];
  if (info.sheetCount > 1) {
    parts.push(`+${info.sheetCount - 1} more sheet${info.sheetCount - 1 === 1 ? '' : 's'} not shown`);
  }
  return parts.join(' — ');
}

// Renders page 1 of a PDF blob onto a canvas using PDF.js. Rendering to a
// canvas (rather than an <iframe>/<embed> pointed at a blob: URL) avoids
// depending on the browser's native PDF viewer being enabled — some
// browser/headless configurations silently download a blob PDF instead of
// displaying it inline, which would defeat the point of a preview.
async function renderPdfPreview(blob, canvasEl) {
  if (window.pdfjsLib && !pdfjsLib.GlobalWorkerOptions.workerSrc) {
    pdfjsLib.GlobalWorkerOptions.workerSrc = window.PDF_WORKER_URL;
  }
  const buf = await blob.arrayBuffer();
  const pdf = await pdfjsLib.getDocument({ data: buf }).promise;
  const page = await pdf.getPage(1);
  const viewport = page.getViewport({ scale: 1.4 });
  canvasEl.width = viewport.width;
  canvasEl.height = viewport.height;
  await page.render({ canvasContext: canvasEl.getContext('2d'), viewport }).promise;
  return { pageCount: pdf.numPages };
}

// Renders a real preview (actual paragraphs/tables, not a text summary) of
// a .docx blob into containerEl, using the vendored docx-preview library —
// parsed entirely client-side from the blob already in hand, no extra
// request, same principle as renderXlsxTablePreview/renderPdfPreview.
async function renderDocxPreview(blob, containerEl) {
  containerEl.innerHTML = '';
  await docx.renderAsync(blob, containerEl, containerEl, { inWrapper: false, ignoreHeight: true });
}

function setupExcelToPdfTool() {
  const form = document.getElementById('excel-to-pdf-form');
  const fileInput = document.getElementById('excel-file');
  const label = document.getElementById('excel-file-label');
  const previewContainer = document.getElementById('excel-to-pdf-preview');
  const canvas = document.getElementById('excel-to-pdf-canvas');
  const previewNote = document.getElementById('excel-to-pdf-preview-note');
  const confirmBtn = document.getElementById('excel-to-pdf-confirm-btn');
  const downloadBtn = document.getElementById('excel-to-pdf-download-btn');
  const status = document.getElementById('excel-to-pdf-status');

  let pendingBlob = null;
  let pendingFilename = null;

  enableDragAndDrop(fileInput.closest('.file-drop'), fileInput);

  function resetResult() {
    pendingBlob = null;
    pendingFilename = null;
    downloadBtn.classList.add('hidden');
    previewContainer.classList.add('hidden');
    previewNote.textContent = '';
  }

  fileInput.addEventListener('change', () => {
    label.textContent = fileInput.files[0]?.name || 'Choose a .xlsx or .xls file';
    status.textContent = '';
    status.className = 'status';
    resetResult();
  });

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const file = fileInput.files[0];
    if (!file) return;

    status.textContent = '';
    status.className = 'status';
    resetResult();
    confirmBtn.disabled = true;
    const originalText = confirmBtn.textContent;
    confirmBtn.textContent = 'Converting…';

    try {
      const formData = new FormData();
      formData.append('file', file);
      const res = await fetch('/api/v1/convert/excel-to-pdf', { method: 'POST', body: formData });

      if (!res.ok) {
        const message = (await res.json().catch(() => null))?.error || `Conversion failed (${res.status})`;
        status.textContent = message;
        status.className = 'status status-error';
        return;
      }

      pendingFilename = filenameFromResponse(res, 'converted.pdf');
      pendingBlob = await res.blob();

      const { pageCount } = await renderPdfPreview(pendingBlob, canvas);
      previewNote.textContent =
        pageCount > 1 ? `Page 1 of ${pageCount} shown.` : 'Full document shown (1 page).';
      previewContainer.classList.remove('hidden');
      downloadBtn.classList.remove('hidden');

      status.textContent = 'Preview ready. Click Download to save the PDF.';
      status.className = 'status status-success';
    } catch (err) {
      status.textContent = 'Something went wrong. Please try again.';
      status.className = 'status status-error';
    } finally {
      confirmBtn.disabled = false;
      confirmBtn.textContent = originalText;
    }
  });

  downloadBtn.addEventListener('click', () => {
    if (!pendingBlob) return;
    const url = URL.createObjectURL(pendingBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = pendingFilename;
    a.click();
    URL.revokeObjectURL(url);
    status.textContent = `Downloaded ${pendingFilename}`;
    status.className = 'status status-success';
  });
}

function setupPdfToExcelTool() {
  const form = document.getElementById('pdf-to-excel-form');
  const fileInput = document.getElementById('pdf-file');
  const label = document.getElementById('pdf-file-label');
  const previewContainer = document.getElementById('pdf-to-excel-preview');
  const previewSummary = document.getElementById('pdf-to-excel-preview-summary');
  const previewWrap = document.getElementById('pdf-to-excel-preview-wrap');
  const confirmBtn = document.getElementById('pdf-to-excel-confirm-btn');
  const downloadBtn = document.getElementById('pdf-to-excel-download-btn');
  const status = document.getElementById('pdf-to-excel-status');

  let pendingBlob = null;
  let pendingFilename = null;

  enableDragAndDrop(fileInput.closest('.file-drop'), fileInput);

  function resetResult() {
    pendingBlob = null;
    pendingFilename = null;
    downloadBtn.classList.add('hidden');
    previewContainer.classList.add('hidden');
    previewWrap.innerHTML = '';
  }

  fileInput.addEventListener('change', () => {
    label.textContent = fileInput.files[0]?.name || 'Choose a .pdf file';
    status.textContent = '';
    status.className = 'status';
    resetResult();
  });

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const file = fileInput.files[0];
    if (!file) return;

    status.textContent = '';
    status.className = 'status';
    resetResult();
    confirmBtn.disabled = true;
    const originalText = confirmBtn.textContent;
    confirmBtn.textContent = 'Converting…';

    try {
      const formData = new FormData();
      formData.append('file', file);
      const res = await fetch('/api/v1/convert/pdf-to-excel', { method: 'POST', body: formData });

      if (!res.ok) {
        const message = (await res.json().catch(() => null))?.error || `Conversion failed (${res.status})`;
        status.textContent = message;
        status.className = 'status status-error';
        return;
      }

      pendingFilename = filenameFromResponse(res, 'converted.xlsx');
      pendingBlob = await res.blob();

      const info = await renderXlsxTablePreview(pendingBlob, previewWrap);
      previewSummary.textContent = summarizeXlsxPreview(info);
      previewContainer.classList.remove('hidden');
      downloadBtn.classList.remove('hidden');

      status.textContent = 'Preview ready. Click Download to save the file.';
      status.className = 'status status-success';
    } catch (err) {
      status.textContent = 'Something went wrong. Please try again.';
      status.className = 'status status-error';
    } finally {
      confirmBtn.disabled = false;
      confirmBtn.textContent = originalText;
    }
  });

  downloadBtn.addEventListener('click', () => {
    if (!pendingBlob) return;
    const url = URL.createObjectURL(pendingBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = pendingFilename;
    a.click();
    URL.revokeObjectURL(url);
    status.textContent = `Downloaded ${pendingFilename}`;
    status.className = 'status status-success';
  });
}

function setupPdfToWordTool() {
  const form = document.getElementById('pdf-to-word-form');
  const fileInput = document.getElementById('pdf-word-file');
  const label = document.getElementById('pdf-word-file-label');
  const previewContainer = document.getElementById('pdf-to-word-preview');
  const previewInner = document.getElementById('pdf-to-word-preview-container');
  const confirmBtn = document.getElementById('pdf-to-word-confirm-btn');
  const downloadBtn = document.getElementById('pdf-to-word-download-btn');
  const status = document.getElementById('pdf-to-word-status');

  let pendingBlob = null;
  let pendingFilename = null;

  enableDragAndDrop(fileInput.closest('.file-drop'), fileInput);

  function resetResult() {
    pendingBlob = null;
    pendingFilename = null;
    downloadBtn.classList.add('hidden');
    previewContainer.classList.add('hidden');
    previewInner.innerHTML = '';
  }

  fileInput.addEventListener('change', () => {
    label.textContent = fileInput.files[0]?.name || 'Choose a .pdf file';
    status.textContent = '';
    status.className = 'status';
    resetResult();
  });

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    const file = fileInput.files[0];
    if (!file) return;

    status.textContent = '';
    status.className = 'status';
    resetResult();
    confirmBtn.disabled = true;
    const originalText = confirmBtn.textContent;
    confirmBtn.textContent = 'Converting…';

    try {
      const formData = new FormData();
      formData.append('file', file);
      const res = await fetch('/api/v1/convert/pdf-to-word', { method: 'POST', body: formData });

      if (!res.ok) {
        const message = (await res.json().catch(() => null))?.error || `Conversion failed (${res.status})`;
        status.textContent = message;
        status.className = 'status status-error';
        return;
      }

      pendingFilename = filenameFromResponse(res, 'converted.docx');
      pendingBlob = await res.blob();

      await renderDocxPreview(pendingBlob, previewInner);
      previewContainer.classList.remove('hidden');
      downloadBtn.classList.remove('hidden');

      status.textContent = 'Preview ready. Click Download to save the Word document.';
      status.className = 'status status-success';
    } catch (err) {
      status.textContent = 'Something went wrong. Please try again.';
      status.className = 'status status-error';
    } finally {
      confirmBtn.disabled = false;
      confirmBtn.textContent = originalText;
    }
  });

  downloadBtn.addEventListener('click', () => {
    if (!pendingBlob) return;
    const url = URL.createObjectURL(pendingBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = pendingFilename;
    a.click();
    URL.revokeObjectURL(url);
    status.textContent = `Downloaded ${pendingFilename}`;
    status.className = 'status status-success';
  });
}

function setupReplaceTool() {
  const form = document.getElementById('replace-form');
  const toggleButtons = form.querySelectorAll('.toggle-btn');
  const fileModeEl = document.getElementById('mapping-file-mode');
  const manualModeEl = document.getElementById('mapping-manual-mode');
  const mappingFileInput = document.getElementById('mapping-file');
  const mappingFileLabel = document.getElementById('mapping-file-label');
  const mappingTableBody = document.getElementById('mapping-table-body');
  const addRowBtn = document.getElementById('add-mapping-row');
  const mainFileInput = document.getElementById('replace-main-file');
  const mainFileLabel = document.getElementById('replace-main-file-label');
  const previewPanel = document.getElementById('replace-preview');
  const mappingSummaryEl = document.getElementById('preview-mapping-summary');
  const impactSummaryEl = document.getElementById('preview-impact-summary');
  const warningsEl = document.getElementById('preview-warnings');
  const diffWrap = document.getElementById('diff-table-wrap');
  const diffBody = document.getElementById('diff-table-body');
  const confirmBtn = document.getElementById('replace-confirm-btn');
  const downloadBtn = document.getElementById('replace-download-btn');
  const status = document.getElementById('replace-status');
  const resultPreview = document.getElementById('replace-result-preview');
  const resultPreviewWrap = document.getElementById('replace-result-preview-wrap');

  let mode = 'file';
  let lastPreviewOk = false;
  let pendingBlob = null;
  let pendingFilename = null;

  enableDragAndDrop(mappingFileInput.closest('.file-drop'), mappingFileInput);
  enableDragAndDrop(mainFileInput.closest('.file-drop'), mainFileInput);

  function resetDownload() {
    pendingBlob = null;
    pendingFilename = null;
    downloadBtn.classList.add('hidden');
    resultPreview.classList.add('hidden');
    resultPreviewWrap.innerHTML = '';
  }

  function resetPreview() {
    previewPanel.classList.add('hidden');
    diffWrap.classList.add('hidden');
    confirmBtn.disabled = true;
    lastPreviewOk = false;
    resetDownload();
  }

  function collectManualPairs() {
    const pairs = [];
    mappingTableBody.querySelectorAll('tr').forEach((tr) => {
      const oldVal = tr.querySelector('.mapping-old').value;
      const newVal = tr.querySelector('.mapping-new').value;
      if (oldVal.trim()) pairs.push({ old: oldVal, new: newVal });
    });
    return pairs;
  }

  function buildFormData() {
    const formData = new FormData();

    if (mode === 'file') {
      const mappingFile = mappingFileInput.files[0];
      if (!mappingFile) return null;
      formData.append('mapping_file', mappingFile);
    } else {
      const pairs = collectManualPairs();
      if (!pairs.length) return null;
      formData.append('mapping_json', JSON.stringify(pairs));
    }

    const mainFile = mainFileInput.files[0];
    if (!mainFile) return null;
    formData.append('main_file', mainFile);

    return formData;
  }

  function renderPreview(data) {
    resetDownload();
    status.textContent = '';
    status.className = 'status';
    previewPanel.classList.remove('hidden');
    mappingSummaryEl.textContent = `${data.mapping_count} mapping${data.mapping_count === 1 ? '' : 's'} loaded`;
    mappingSummaryEl.className = 'preview-summary';

    warningsEl.innerHTML = '';
    (data.mapping_warnings || []).forEach((w) => {
      const li = document.createElement('li');
      li.textContent = w;
      warningsEl.appendChild(li);
    });

    if (data.total > 0) {
      const perSheet = Object.entries(data.per_sheet || {})
        .map(([sheet, count]) => `${sheet}: ${count}`)
        .join(', ');
      impactSummaryEl.textContent =
        `This will replace ${data.total} cell${data.total === 1 ? '' : 's'}` + (perSheet ? ` (${perSheet}).` : '.');
      impactSummaryEl.className = 'preview-summary preview-ok';
      confirmBtn.disabled = false;
      lastPreviewOk = true;
    } else {
      impactSummaryEl.textContent = 'No matches found. Check spelling, case, or extra spaces.';
      impactSummaryEl.className = 'preview-summary preview-error';
      confirmBtn.disabled = true;
      lastPreviewOk = false;
    }

    diffBody.innerHTML = '';
    if (data.sample && data.sample.length) {
      data.sample.forEach((change) => {
        const tr = document.createElement('tr');
        [change.sheet, change.cell, change.old, change.new].forEach((val) => {
          const td = document.createElement('td');
          td.textContent = val;
          tr.appendChild(td);
        });
        diffBody.appendChild(tr);
      });
      diffWrap.classList.remove('hidden');
    } else {
      diffWrap.classList.add('hidden');
    }
  }

  async function runPreview() {
    const formData = buildFormData();
    if (!formData) {
      resetPreview();
      return;
    }

    try {
      const res = await fetch('/api/v1/replace/preview', { method: 'POST', body: formData });
      const data = await res.json().catch(() => null);

      if (!res.ok) {
        resetDownload();
        previewPanel.classList.remove('hidden');
        mappingSummaryEl.textContent = '';
        impactSummaryEl.textContent = data?.error || `Preview failed (${res.status})`;
        impactSummaryEl.className = 'preview-summary preview-error';
        warningsEl.innerHTML = '';
        diffWrap.classList.add('hidden');
        confirmBtn.disabled = true;
        lastPreviewOk = false;
        return;
      }

      renderPreview(data);
    } catch (err) {
      resetPreview();
    }
  }

  const debouncedPreview = debounce(runPreview, 400);

  function onInputsChanged() {
    resetDownload();
    debouncedPreview();
  }

  function wireRow(tr) {
    tr.querySelectorAll('input').forEach((input) => input.addEventListener('input', onInputsChanged));
    tr.querySelector('.remove-row').addEventListener('click', () => {
      tr.remove();
      onInputsChanged();
    });
  }

  function createMappingRow() {
    const tr = document.createElement('tr');
    tr.innerHTML = `
      <td><input type="text" class="mapping-old" placeholder="Old value"></td>
      <td><input type="text" class="mapping-new" placeholder="New value"></td>
      <td><button type="button" class="remove-row" aria-label="Remove row">&times;</button></td>
    `;
    mappingTableBody.appendChild(tr);
    wireRow(tr);
    return tr;
  }

  mappingTableBody.querySelectorAll('tr').forEach(wireRow);

  addRowBtn.addEventListener('click', () => createMappingRow());

  // Pasting a copied 2-column range (e.g. from Excel) fills multiple rows
  // instead of dumping the whole tab/newline-separated block into one field.
  mappingTableBody.addEventListener('paste', (e) => {
    const target = e.target;
    if (!target.matches('.mapping-old, .mapping-new')) return;

    const text = (e.clipboardData || window.clipboardData).getData('text');
    if (!text) return;

    const lines = text.replace(/\r\n/g, '\n').replace(/\r/g, '\n').split('\n');
    if (lines.length && lines[lines.length - 1] === '') lines.pop();
    if (!lines.length) return;

    const looksMultiCell = lines.length > 1 || lines[0].includes('\t');
    if (!looksMultiCell) return; // let the default single-value paste happen

    e.preventDefault();

    const startColumn = target.classList.contains('mapping-old') ? 'old' : 'new';
    let rows = Array.from(mappingTableBody.querySelectorAll('tr'));
    let startIndex = rows.indexOf(target.closest('tr'));

    lines.forEach((line, i) => {
      const cells = line.split('\t');
      let tr = rows[startIndex + i];
      if (!tr) {
        tr = createMappingRow();
        rows.push(tr);
      }
      const oldInput = tr.querySelector('.mapping-old');
      const newInput = tr.querySelector('.mapping-new');

      if (cells.length > 1) {
        oldInput.value = cells[0];
        newInput.value = cells[1];
      } else if (startColumn === 'old') {
        oldInput.value = cells[0];
      } else {
        newInput.value = cells[0];
      }
    });

    onInputsChanged();
  });

  toggleButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      toggleButtons.forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      mode = btn.dataset.mode;
      fileModeEl.classList.toggle('hidden', mode !== 'file');
      manualModeEl.classList.toggle('hidden', mode !== 'manual');
      onInputsChanged();
    });
  });

  mappingFileInput.addEventListener('change', () => {
    mappingFileLabel.textContent = mappingFileInput.files[0]?.name || 'Choose mapping file (Old Name / New Name columns)';
    onInputsChanged();
  });

  mainFileInput.addEventListener('change', () => {
    mainFileLabel.textContent = mainFileInput.files[0]?.name || 'Choose the Excel file to update';
    onInputsChanged();
  });

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!lastPreviewOk) return;
    const formData = buildFormData();
    if (!formData) return;

    status.textContent = '';
    status.className = 'status';
    resetDownload();
    confirmBtn.disabled = true;
    const originalText = confirmBtn.textContent;
    confirmBtn.textContent = 'Applying…';

    try {
      const res = await fetch('/api/v1/replace/excel', { method: 'POST', body: formData });

      if (!res.ok) {
        const message = (await res.json().catch(() => null))?.error || `Replace failed (${res.status})`;
        status.textContent = message;
        status.className = 'status status-error';
        return;
      }

      const count = res.headers.get('X-Replacement-Count') || '0';
      pendingFilename = filenameFromResponse(res, 'replaced.xlsx');
      pendingBlob = await res.blob();
      await renderXlsxTablePreview(pendingBlob, resultPreviewWrap);
      resultPreview.classList.remove('hidden');
      downloadBtn.classList.remove('hidden');

      status.textContent = `${count} cell${count === '1' ? '' : 's'} replaced. Ready to download.`;
      status.className = 'status status-success';
    } catch (err) {
      status.textContent = 'Something went wrong. Please try again.';
      status.className = 'status status-error';
    } finally {
      confirmBtn.disabled = !lastPreviewOk;
      confirmBtn.textContent = originalText;
    }
  });

  downloadBtn.addEventListener('click', () => {
    if (!pendingBlob) return;
    const url = URL.createObjectURL(pendingBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = pendingFilename;
    a.click();
    URL.revokeObjectURL(url);

    status.textContent = `Downloaded ${pendingFilename}`;
    status.className = 'status status-success';
  });
}

function setupSplitTool() {
  const form = document.getElementById('split-form');
  const fileInput = document.getElementById('split-file');
  const fileLabel = document.getElementById('split-file-label');

  const sheetPicker = document.getElementById('split-sheet-picker');
  const sheetSelect = document.getElementById('split-sheet-select');

  const headerPicker = document.getElementById('split-header-picker');
  const previewBody = document.getElementById('split-preview-body');

  const strategyButtons = form.querySelectorAll('.toggle-btn[data-strategy]');
  const outputButtons = form.querySelectorAll('.toggle-btn[data-output]');
  const columnMode = document.getElementById('split-by-column-mode');
  const columnSelect = document.getElementById('split-column-select');
  const rowsMode = document.getElementById('split-by-rows-mode');
  const rowsInput = document.getElementById('split-rows-input');
  const duplicatesNote = document.getElementById('split-duplicates-note');

  const previewPanel = document.getElementById('split-preview');
  const previewSummary = document.getElementById('split-preview-summary');
  const previewList = document.getElementById('split-preview-list');

  const confirmBtn = document.getElementById('split-confirm-btn');
  const downloadBtn = document.getElementById('split-download-btn');
  const status = document.getElementById('split-status');
  const resultPreview = document.getElementById('split-result-preview');
  const resultPreviewSummary = document.getElementById('split-result-preview-summary');
  const resultPreviewWrap = document.getElementById('split-result-preview-wrap');

  let previewRows = [];
  let selectedHeaderRow = null;
  let strategy = 'column';
  let outputAs = 'files';
  let lastPreviewOk = false;
  let pendingBlob = null;
  let pendingFilename = null;

  enableDragAndDrop(fileInput.closest('.file-drop'), fileInput);

  function resetDownload() {
    pendingBlob = null;
    pendingFilename = null;
    downloadBtn.classList.add('hidden');
    resultPreview.classList.add('hidden');
    resultPreviewWrap.innerHTML = '';
  }

  function resetPreviewPanel() {
    previewPanel.classList.add('hidden');
    confirmBtn.disabled = true;
    lastPreviewOk = false;
    resetDownload();
  }

  function disableColumnSelect() {
    columnSelect.disabled = true;
    columnSelect.innerHTML = '<option value="">Upload a file and pick a header row first</option>';
  }

  function resetAfterFileChange() {
    sheetPicker.classList.add('hidden');
    headerPicker.classList.add('hidden');
    disableColumnSelect();
    previewRows = [];
    selectedHeaderRow = null;
    resetPreviewPanel();
  }

  function renderHeaderPreview() {
    previewBody.innerHTML = '';
    previewRows.forEach((row, idx) => {
      const rowNumber = idx + 1;
      const tr = document.createElement('tr');
      if (rowNumber === selectedHeaderRow) tr.classList.add('selected');

      const numTd = document.createElement('td');
      numTd.className = 'row-number';
      numTd.textContent = rowNumber;
      tr.appendChild(numTd);

      row.forEach((val) => {
        const td = document.createElement('td');
        td.textContent = val;
        tr.appendChild(td);
      });

      tr.addEventListener('click', () => selectHeaderRow(rowNumber));
      previewBody.appendChild(tr);
    });
  }

  function populateColumnSelect() {
    const headerValues = previewRows[selectedHeaderRow - 1] || [];
    columnSelect.innerHTML = '';
    headerValues.forEach((val, idx) => {
      const option = document.createElement('option');
      option.value = String(idx + 1);
      option.textContent = val ? val : `Column ${idx + 1}`;
      columnSelect.appendChild(option);
    });
    columnSelect.disabled = false;
  }

  function selectHeaderRow(rowNumber) {
    selectedHeaderRow = rowNumber;
    renderHeaderPreview();
    populateColumnSelect();
    onControlsChanged();
  }

  async function inspectFile(sheetName) {
    const file = fileInput.files[0];
    if (!file) return;

    const formData = new FormData();
    formData.append('file', file);
    if (sheetName) formData.append('sheet_name', sheetName);

    status.textContent = '';
    status.className = 'status';

    try {
      const res = await fetch('/api/v1/split/inspect', { method: 'POST', body: formData });
      const data = await res.json().catch(() => null);

      if (!res.ok) {
        resetAfterFileChange();
        status.textContent = data?.error || `Could not read file (${res.status})`;
        status.className = 'status status-error';
        return;
      }

      previewRows = data.preview_rows;
      selectedHeaderRow = null;
      resetPreviewPanel();
      disableColumnSelect();

      sheetSelect.innerHTML = '';
      data.sheet_names.forEach((name) => {
        const option = document.createElement('option');
        option.value = name;
        option.textContent = name;
        if (name === data.active_sheet) option.selected = true;
        sheetSelect.appendChild(option);
      });
      sheetPicker.classList.toggle('hidden', data.sheet_names.length < 2);

      renderHeaderPreview();
      headerPicker.classList.remove('hidden');
    } catch (err) {
      resetAfterFileChange();
      status.textContent = 'Something went wrong reading that file.';
      status.className = 'status status-error';
    }
  }

  fileInput.addEventListener('change', () => {
    fileLabel.textContent = fileInput.files[0]?.name || 'Choose a .xlsx or .xls file';
    resetAfterFileChange();
    if (fileInput.files[0]) inspectFile();
  });

  sheetSelect.addEventListener('change', () => {
    previewRows = [];
    selectedHeaderRow = null;
    headerPicker.classList.add('hidden');
    disableColumnSelect();
    resetPreviewPanel();
    inspectFile(sheetSelect.value);
  });

  function buildFormData() {
    const file = fileInput.files[0];
    if (!file || !selectedHeaderRow) return null;

    const formData = new FormData();
    formData.append('file', file);
    formData.append('sheet_name', sheetSelect.value || '');
    formData.append('header_row', String(selectedHeaderRow));
    formData.append('strategy', strategy);
    formData.append('output_as', outputAs);

    if (strategy === 'column') {
      if (!columnSelect.value) return null;
      formData.append('column_index', columnSelect.value);
    } else if (strategy === 'rows') {
      const rows = parseInt(rowsInput.value, 10);
      if (!rows || rows < 1) return null;
      formData.append('rows_per_chunk', String(rows));
    }

    return formData;
  }

  function renderPreview(data) {
    resetDownload();
    status.textContent = '';
    status.className = 'status';
    previewPanel.classList.remove('hidden');

    if (data.total_groups > 0) {
      const noun = outputAs === 'files' ? 'file' : 'sheet';
      previewSummary.textContent =
        `This will create ${data.total_groups} ${noun}${data.total_groups === 1 ? '' : 's'} ` +
        `covering ${data.total_rows} row${data.total_rows === 1 ? '' : 's'}.`;
      previewSummary.className = 'preview-summary preview-ok';
      confirmBtn.disabled = false;
      lastPreviewOk = true;
    } else {
      previewSummary.textContent = 'No data rows found to split.';
      previewSummary.className = 'preview-summary preview-error';
      confirmBtn.disabled = true;
      lastPreviewOk = false;
    }

    previewList.innerHTML = '';
    (data.sample || []).forEach((group) => {
      const li = document.createElement('li');
      li.textContent = `${group.label}: ${group.count} row${group.count === 1 ? '' : 's'}`;
      previewList.appendChild(li);
    });
    if (data.truncated) {
      const li = document.createElement('li');
      li.textContent = `…and ${data.total_groups - (data.sample || []).length} more`;
      previewList.appendChild(li);
    }
  }

  async function runPreview() {
    const formData = buildFormData();
    if (!formData) {
      resetPreviewPanel();
      return;
    }

    try {
      const res = await fetch('/api/v1/split/preview', { method: 'POST', body: formData });
      const data = await res.json().catch(() => null);

      if (!res.ok) {
        resetDownload();
        previewPanel.classList.remove('hidden');
        previewSummary.textContent = data?.error || `Preview failed (${res.status})`;
        previewSummary.className = 'preview-summary preview-error';
        previewList.innerHTML = '';
        confirmBtn.disabled = true;
        lastPreviewOk = false;
        return;
      }

      renderPreview(data);
    } catch (err) {
      resetPreviewPanel();
    }
  }

  const debouncedPreview = debounce(runPreview, 400);

  function onControlsChanged() {
    resetDownload();
    debouncedPreview();
  }

  strategyButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      strategyButtons.forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      strategy = btn.dataset.strategy;
      columnMode.classList.toggle('hidden', strategy !== 'column');
      rowsMode.classList.toggle('hidden', strategy !== 'rows');
      duplicatesNote.classList.toggle('hidden', strategy !== 'duplicates');
      onControlsChanged();
    });
  });

  outputButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      outputButtons.forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      outputAs = btn.dataset.output;
      onControlsChanged();
    });
  });

  columnSelect.addEventListener('change', onControlsChanged);
  rowsInput.addEventListener('input', onControlsChanged);

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!lastPreviewOk) return;
    const formData = buildFormData();
    if (!formData) return;

    status.textContent = '';
    status.className = 'status';
    resetDownload();
    confirmBtn.disabled = true;
    const originalText = confirmBtn.textContent;
    confirmBtn.textContent = 'Applying…';

    try {
      const res = await fetch('/api/v1/split/excel', { method: 'POST', body: formData });

      if (!res.ok) {
        const message = (await res.json().catch(() => null))?.error || `Split failed (${res.status})`;
        status.textContent = message;
        status.className = 'status status-error';
        return;
      }

      const count = res.headers.get('X-Group-Count') || '0';
      pendingFilename = filenameFromResponse(res, outputAs === 'files' ? 'split.zip' : 'split.xlsx');
      pendingBlob = await res.blob();

      if (outputAs === 'sheets') {
        const info = await renderXlsxTablePreview(pendingBlob, resultPreviewWrap);
        resultPreviewSummary.textContent = `Preview of the result — ${summarizeXlsxPreview(info)}`;
        resultPreviewWrap.classList.remove('hidden');
      } else {
        resultPreviewWrap.innerHTML = '';
        resultPreviewWrap.classList.add('hidden');
        resultPreviewSummary.textContent = 'This is a .zip of separate spreadsheets — download to view its contents.';
      }
      resultPreview.classList.remove('hidden');
      downloadBtn.classList.remove('hidden');

      const noun = outputAs === 'files' ? 'file' : 'sheet';
      status.textContent = `${count} ${noun}${count === '1' ? '' : 's'} created. Ready to download.`;
      status.className = 'status status-success';
    } catch (err) {
      status.textContent = 'Something went wrong. Please try again.';
      status.className = 'status status-error';
    } finally {
      confirmBtn.disabled = !lastPreviewOk;
      confirmBtn.textContent = originalText;
    }
  });

  downloadBtn.addEventListener('click', () => {
    if (!pendingBlob) return;
    const url = URL.createObjectURL(pendingBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = pendingFilename;
    a.click();
    URL.revokeObjectURL(url);

    status.textContent = `Downloaded ${pendingFilename}`;
    status.className = 'status status-success';
  });
}

function setupMergeTool() {
  const form = document.getElementById('merge-form');
  const fileInput = document.getElementById('merge-files');
  const fileLabel = document.getElementById('merge-files-label');
  const fileListEl = document.getElementById('merge-file-list');
  const previewsContainer = document.getElementById('merge-file-previews');
  const modeButtons = form.querySelectorAll('.toggle-btn[data-mode]');
  const modeNote = document.getElementById('merge-mode-note');
  const sourceColumnCheckbox = document.getElementById('merge-source-column');

  const previewPanel = document.getElementById('merge-preview');
  const previewSummary = document.getElementById('merge-preview-summary');
  const previewWarnings = document.getElementById('merge-preview-warnings');

  const confirmBtn = document.getElementById('merge-confirm-btn');
  const downloadBtn = document.getElementById('merge-download-btn');
  const status = document.getElementById('merge-status');
  const resultPreview = document.getElementById('merge-result-preview');
  const resultPreviewSummary = document.getElementById('merge-result-preview-summary');
  const resultPreviewWrap = document.getElementById('merge-result-preview-wrap');

  const MODE_NOTES = {
    position: 'Click the first row of real data in each file below — everything above it is skipped as a banner, nothing is assumed.',
    header: 'Click the row that contains column headers in each file below — files are matched by column name, not position, and headers can sit at different rows in different files.',
  };

  let files = [];
  let filePreviewRows = [];
  let selectedRows = [];
  let mode = 'position';
  let lastPreviewOk = false;
  let pendingBlob = null;
  let pendingFilename = null;

  enableDragAndDrop(fileInput.closest('.file-drop'), fileInput);
  modeNote.textContent = MODE_NOTES[mode];

  function resetDownload() {
    pendingBlob = null;
    pendingFilename = null;
    downloadBtn.classList.add('hidden');
    resultPreview.classList.add('hidden');
    resultPreviewWrap.innerHTML = '';
  }

  function resetPreviewPanel() {
    previewPanel.classList.add('hidden');
    confirmBtn.disabled = true;
    lastPreviewOk = false;
    resetDownload();
  }

  function renderFileList() {
    fileListEl.innerHTML = '';
    files.forEach((file, idx) => {
      const item = document.createElement('div');
      item.className = 'merge-file-list-item';

      const name = document.createElement('span');
      name.textContent = file.name;
      item.appendChild(name);

      const removeBtn = document.createElement('button');
      removeBtn.type = 'button';
      removeBtn.className = 'remove-row';
      removeBtn.setAttribute('aria-label', 'Remove file');
      removeBtn.innerHTML = '&times;';
      removeBtn.addEventListener('click', () => removeFile(idx));
      item.appendChild(removeBtn);

      fileListEl.appendChild(item);
    });
  }

  function renderFilePreview(idx) {
    const block = previewsContainer.children[idx];
    if (!block) return;
    const tbody = block.querySelector('tbody');
    tbody.innerHTML = '';
    (filePreviewRows[idx] || []).forEach((row, rIdx) => {
      const rowNumber = rIdx + 1;
      const tr = document.createElement('tr');
      if (rowNumber === selectedRows[idx]) tr.classList.add('selected');

      const numTd = document.createElement('td');
      numTd.className = 'row-number';
      numTd.textContent = rowNumber;
      tr.appendChild(numTd);

      row.forEach((val) => {
        const td = document.createElement('td');
        td.textContent = val;
        tr.appendChild(td);
      });

      tr.addEventListener('click', () => {
        selectedRows[idx] = rowNumber;
        renderFilePreview(idx);
        onControlsChanged();
      });
      tbody.appendChild(tr);
    });
  }

  function renderAllPreviews() {
    previewsContainer.innerHTML = '';
    files.forEach((file, idx) => {
      const block = document.createElement('div');
      block.className = 'merge-file-block';
      block.innerHTML = `
        <div class="merge-file-header">
          <span class="merge-file-name">${file.name}</span>
        </div>
        <div class="diff-table-wrap">
          <table class="diff-table merge-preview-table"><tbody></tbody></table>
        </div>
      `;
      previewsContainer.appendChild(block);
      renderFilePreview(idx);
    });
  }

  function updateFileLabel() {
    fileLabel.textContent = files.length
      ? `Add more files (${files.length} selected so far)`
      : 'Choose 2 or more .xlsx or .xls files';
  }

  function removeFile(idx) {
    files.splice(idx, 1);
    filePreviewRows.splice(idx, 1);
    selectedRows.splice(idx, 1);
    renderFileList();
    renderAllPreviews();
    resetPreviewPanel();
    updateFileLabel();
    onControlsChanged();
  }

  // Re-inspects the full current file list (simplest correct approach — the
  // inspect endpoint has no partial/incremental mode), but preserves any
  // row a user already picked for a file that was already in the list, so
  // adding one more file doesn't force re-picking every earlier file's row.
  async function inspectFiles() {
    if (!files.length) {
      filePreviewRows = [];
      selectedRows = [];
      previewsContainer.innerHTML = '';
      resetPreviewPanel();
      return;
    }

    const previousSelectedRows = selectedRows;
    status.textContent = '';
    status.className = 'status';

    const formData = new FormData();
    files.forEach((f) => formData.append('files', f));

    try {
      const res = await fetch('/api/v1/merge/inspect', { method: 'POST', body: formData });
      const data = await res.json().catch(() => null);

      if (!res.ok) {
        status.textContent = data?.error || `Could not read files (${res.status})`;
        status.className = 'status status-error';
        filePreviewRows = files.map(() => []);
        selectedRows = files.map((_, idx) => previousSelectedRows[idx] ?? null);
        renderAllPreviews();
        resetPreviewPanel();
        return;
      }

      filePreviewRows = data.files.map((f) => f.preview_rows);
      selectedRows = files.map((_, idx) => previousSelectedRows[idx] ?? null);
      renderAllPreviews();
      resetPreviewPanel();
    } catch (err) {
      status.textContent = 'Something went wrong reading those files.';
      status.className = 'status status-error';
    }
  }

  fileInput.addEventListener('change', () => {
    const newFiles = Array.from(fileInput.files);
    // Reset the native input so the picker can be reopened to add more
    // files later — without this, selecting the same file(s) again would
    // be a no-op (the browser only fires 'change' when the FileList differs).
    fileInput.value = '';
    if (!newFiles.length) return;

    const existingKeys = new Set(files.map((f) => `${f.name}::${f.size}::${f.lastModified}`));
    const toAdd = newFiles.filter((f) => !existingKeys.has(`${f.name}::${f.size}::${f.lastModified}`));
    if (!toAdd.length) return; // every picked file is already in the list

    files = files.concat(toAdd);
    updateFileLabel();
    renderFileList();
    inspectFiles();
  });

  function allRowsPicked() {
    return files.length >= 2 && selectedRows.length === files.length && selectedRows.every((r) => r !== null);
  }

  function buildFormData() {
    if (!allRowsPicked()) return null;
    const formData = new FormData();
    files.forEach((f) => formData.append('files', f));
    formData.append('mode', mode);
    formData.append('rows', JSON.stringify(selectedRows));
    formData.append('add_source_column', sourceColumnCheckbox.checked ? 'true' : 'false');
    return formData;
  }

  function renderPreview(data) {
    resetDownload();
    status.textContent = '';
    status.className = 'status';
    previewPanel.classList.remove('hidden');

    if (data.total_rows > 0) {
      previewSummary.textContent =
        `This will merge ${files.length} files into ${data.total_rows} row${data.total_rows === 1 ? '' : 's'} ` +
        `across ${data.columns.length} column${data.columns.length === 1 ? '' : 's'}.`;
      previewSummary.className = 'preview-summary preview-ok';
      confirmBtn.disabled = false;
      lastPreviewOk = true;
    } else {
      previewSummary.textContent = 'No data rows found to merge.';
      previewSummary.className = 'preview-summary preview-error';
      confirmBtn.disabled = true;
      lastPreviewOk = false;
    }

    previewWarnings.innerHTML = '';
    (data.missing_columns || []).forEach((w) => {
      const li = document.createElement('li');
      li.textContent = w;
      previewWarnings.appendChild(li);
    });
  }

  async function runPreview() {
    const formData = buildFormData();
    if (!formData) {
      resetPreviewPanel();
      return;
    }

    try {
      const res = await fetch('/api/v1/merge/preview', { method: 'POST', body: formData });
      const data = await res.json().catch(() => null);

      if (!res.ok) {
        resetDownload();
        previewPanel.classList.remove('hidden');
        previewSummary.textContent = data?.error || `Preview failed (${res.status})`;
        previewSummary.className = 'preview-summary preview-error';
        previewWarnings.innerHTML = '';
        confirmBtn.disabled = true;
        lastPreviewOk = false;
        return;
      }

      renderPreview(data);
    } catch (err) {
      resetPreviewPanel();
    }
  }

  const debouncedPreview = debounce(runPreview, 400);

  function onControlsChanged() {
    resetDownload();
    debouncedPreview();
  }

  modeButtons.forEach((btn) => {
    btn.addEventListener('click', () => {
      modeButtons.forEach((b) => b.classList.remove('active'));
      btn.classList.add('active');
      mode = btn.dataset.mode;
      modeNote.textContent = MODE_NOTES[mode];
      onControlsChanged();
    });
  });

  sourceColumnCheckbox.addEventListener('change', onControlsChanged);

  form.addEventListener('submit', async (e) => {
    e.preventDefault();
    if (!lastPreviewOk) return;
    const formData = buildFormData();
    if (!formData) return;

    status.textContent = '';
    status.className = 'status';
    resetDownload();
    confirmBtn.disabled = true;
    const originalText = confirmBtn.textContent;
    confirmBtn.textContent = 'Merging…';

    try {
      const res = await fetch('/api/v1/merge/excel', { method: 'POST', body: formData });

      if (!res.ok) {
        const message = (await res.json().catch(() => null))?.error || `Merge failed (${res.status})`;
        status.textContent = message;
        status.className = 'status status-error';
        return;
      }

      const rowCount = res.headers.get('X-Row-Count') || '0';
      const fileCount = res.headers.get('X-File-Count') || String(files.length);
      pendingFilename = filenameFromResponse(res, 'merged.xlsx');
      pendingBlob = await res.blob();
      const info = await renderXlsxTablePreview(pendingBlob, resultPreviewWrap);
      resultPreviewSummary.textContent = `Preview of the result — ${summarizeXlsxPreview(info)}`;
      resultPreview.classList.remove('hidden');
      downloadBtn.classList.remove('hidden');

      status.textContent = `Merged ${fileCount} files into ${rowCount} row${rowCount === '1' ? '' : 's'}. Ready to download.`;
      status.className = 'status status-success';
    } catch (err) {
      status.textContent = 'Something went wrong. Please try again.';
      status.className = 'status status-error';
    } finally {
      confirmBtn.disabled = !lastPreviewOk;
      confirmBtn.textContent = originalText;
    }
  });

  downloadBtn.addEventListener('click', () => {
    if (!pendingBlob) return;
    const url = URL.createObjectURL(pendingBlob);
    const a = document.createElement('a');
    a.href = url;
    a.download = pendingFilename;
    a.click();
    URL.revokeObjectURL(url);

    status.textContent = `Downloaded ${pendingFilename}`;
    status.className = 'status status-success';
  });
}

setupExcelToPdfTool();
setupPdfToExcelTool();
setupPdfToWordTool();
setupReplaceTool();
setupSplitTool();
setupMergeTool();
setupTabs();
