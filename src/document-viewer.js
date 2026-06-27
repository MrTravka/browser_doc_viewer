import XLSXStyle from 'https://esm.sh/xlsx-js-style@1.2.0';
import JSZip from 'https://esm.sh/jszip@3.10.1';
import { renderAsync } from 'https://esm.sh/docx-preview@0.3.6';

const XLSX = normalizeXlsxModule(XLSXStyle);

function normalizeXlsxModule(module) {
  const candidate = module?.read ? module : module?.default;
  if (!candidate?.read || !candidate?.utils) {
    throw new Error('Не удалось загрузить Excel-парсер: XLSX.read недоступен. Проверьте импорт xlsx-js-style.');
  }
  return candidate;
}

const template = document.createElement('template');
template.innerHTML = `
  <style>
    :host {
      display: block;
      width: 100%;
      height: calc(100vh - 32px);
      min-height: 520px;
      font-family: Inter, ui-sans-serif, system-ui, -apple-system, BlinkMacSystemFont, "Segoe UI", Arial, sans-serif;
      color: #172033;
      --dv-border: #d8dee9;
      --dv-muted: #667085;
      --dv-bg: #ffffff;
      --dv-panel: #f8fafc;
      --dv-accent: #2563eb;
      --dv-grid: #e2e8f0;
    }

    * { box-sizing: border-box; }

    .viewer {
      height: 100%;
      border: 1px solid var(--dv-border);
      border-radius: 10px;
      background: var(--dv-bg);
      overflow: hidden;
      display: flex;
      flex-direction: column;
      box-shadow: 0 10px 30px rgba(15, 23, 42, .08);
    }

    .toolbar {
      min-height: 44px;
      display: flex;
      align-items: center;
      gap: 8px;
      padding: 7px 10px;
      border-bottom: 1px solid var(--dv-border);
      background: var(--dv-panel);
      flex: 0 0 auto;
    }

    .title {
      flex: 1;
      min-width: 0;
      font-size: 14px;
      font-weight: 600;
      overflow: hidden;
      white-space: nowrap;
      text-overflow: ellipsis;
    }

    .meta {
      color: var(--dv-muted);
      font-size: 12px;
      margin-left: 8px;
      font-weight: 400;
    }

    button {
      border: 1px solid var(--dv-border);
      background: #fff;
      border-radius: 8px;
      padding: 6px 9px;
      font: inherit;
      font-size: 13px;
      cursor: pointer;
    }

    button:hover { border-color: var(--dv-accent); }

    .content {
      flex: 1 1 auto;
      min-height: 0;
      overflow: hidden;
      background: #eef2f7;
      position: relative;
    }

    .empty, .error, .loading {
      height: 100%;
      display: grid;
      place-items: center;
      padding: 24px;
      text-align: center;
      color: var(--dv-muted);
      background: var(--dv-bg);
    }

    .error { color: #b42318; }

    .sheet-shell {
      height: 100%;
      min-height: 0;
      display: flex;
      flex-direction: column;
      background: #eef2f7;
    }

    .sheet-viewport {
      flex: 1 1 auto;
      min-height: 0;
      overflow: auto;
      padding: 14px;
      background: #eef2f7;
    }

    .sheet-wrap {
      display: inline-block;
      min-width: 100%;
      padding: 0;
      background: #fff;
      box-shadow: 0 1px 2px rgba(16, 24, 40, .08);
      transform-origin: top left;
      zoom: var(--sheet-zoom, 1);
    }

    table.sheet {
      border-collapse: separate;
      border-spacing: 0;
      table-layout: fixed;
      background: #fff;
      font-size: 11pt;
      line-height: 1.25;
    }

    table.sheet th,
    table.sheet td {
      box-sizing: border-box;
      margin: 0;
      padding: 3px 5px;
      vertical-align: bottom;
      white-space: pre;
      overflow: hidden;
      overflow-wrap: normal;
      word-break: normal;
      text-overflow: clip;
      border: 0;
      border-right: 1px solid var(--dv-grid);
      border-bottom: 1px solid var(--dv-grid);
      background-clip: padding-box;
      color: #111827;
    }

    table.sheet td {
      min-width: 0;
      max-width: none;
      position: relative;
    }

    table.sheet td.allow-text-overflow {
      overflow: visible;
      z-index: 2;
    }

    table.sheet td.block-text-overflow {
      overflow: hidden;
      z-index: 1;
    }

    table.sheet .cell-value {
      display: block;
      min-width: 0;
      max-width: 100%;
      overflow: hidden;
      text-overflow: clip;
      pointer-events: none;
    }

    table.sheet td.allow-text-overflow > .cell-value {
      position: relative;
      z-index: 3;
      max-width: none;
      overflow: visible;
      white-space: pre;
    }

    table.sheet td.wrap-text > .cell-value {
      max-width: 100%;
      overflow: hidden;
      white-space: pre-wrap;
      overflow-wrap: break-word;
      word-break: normal;
    }

    table.sheet th.col-head {
      position: sticky;
      top: 0;
      z-index: 4;
      height: 24px;
      background: #f1f5f9;
      color: #475569;
      text-align: center;
      font-weight: 600;
      font-size: 12px;
      border-right: 1px solid #cbd5e1;
      border-bottom: 1px solid #cbd5e1;
      padding: 3px 4px;
    }

    table.sheet .row-head {
      position: sticky;
      left: 0;
      z-index: 3;
      width: 46px;
      min-width: 46px;
      max-width: 46px;
      background: #f1f5f9;
      color: #475569;
      text-align: right;
      font-weight: 600;
      font-size: 12px;
      border-right: 1px solid #cbd5e1;
      border-bottom: 1px solid #cbd5e1;
      padding: 3px 5px;
    }

    table.sheet thead .row-head {
      top: 0;
      z-index: 5;
      text-align: center;
    }

    .sheet-bottom {
      flex: 0 0 auto;
      display: flex;
      align-items: flex-end;
      min-height: 40px;
      border-top: 1px solid #cbd5e1;
      background: #e9edf5;
      overflow: hidden;
    }

    .sheet-tabs {
      flex: 1 1 auto;
      min-width: 0;
      display: flex;
      align-items: flex-end;
      gap: 0;
      min-height: 39px;
      padding: 5px 8px 0 8px;
      overflow-x: auto;
      overflow-y: hidden;
    }

    .zoom-controls {
      flex: 0 0 auto;
      display: flex;
      align-items: center;
      gap: 6px;
      min-height: 39px;
      padding: 5px 10px 5px 8px;
      border-left: 1px solid #cbd5e1;
      color: #334155;
      font-size: 12px;
      white-space: nowrap;
    }

    .zoom-controls button {
      width: 28px;
      height: 28px;
      padding: 0;
      border-radius: 6px;
      line-height: 1;
      background: #fff;
    }

    .zoom-controls select {
      height: 28px;
      border: 1px solid var(--dv-border);
      border-radius: 6px;
      background: #fff;
      font: inherit;
      font-size: 12px;
      padding: 0 6px;
    }

    table.sheet td.wrap-text {
      white-space: pre-wrap;
      overflow-wrap: break-word;
      word-break: normal;
    }

    .sheet-tab {
      height: 30px;
      max-width: 220px;
      border: 1px solid #cbd5e1;
      border-bottom: 0;
      border-radius: 7px 7px 0 0;
      background: #f8fafc;
      color: #334155;
      padding: 6px 14px;
      margin-right: 2px;
      font-size: 13px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      cursor: pointer;
    }

    .sheet-tab.active {
      background: #fff;
      color: #111827;
      font-weight: 700;
      border-color: #94a3b8;
      box-shadow: inset 0 2px 0 var(--dv-accent);
    }

    .docx-shell {
      height: 100%;
      min-height: 0;
      display: flex;
      flex-direction: column;
      background: #eef2f7;
    }

    .docx-viewport {
      flex: 1 1 auto;
      min-height: 0;
      overflow: auto;
      padding: 24px 18px;
      background: #eef2f7;
    }

    .docx-surface {
      width: max-content;
      min-width: 100%;
      margin: 0 auto;
      transform-origin: top center;
      zoom: var(--docx-zoom, 1);
    }

    .docx-container {
      min-height: 100%;
      overflow: visible;
      background: transparent;
    }

    .docx-container .docx-wrapper {
      background: transparent !important;
      padding: 0 !important;
      display: flex !important;
      flex-direction: column;
      align-items: center;
      gap: 28px;
    }

    .docx-container section.docx {
      position: relative;
      background: #fff !important;
      box-shadow: 0 4px 24px rgba(16, 24, 40, .18);
      margin: 0 auto !important;
      overflow: hidden;
      page-break-after: always;
    }

    .docx-container section.docx::after {
      content: attr(data-page-label);
      position: absolute;
      right: 10px;
      bottom: 6px;
      color: rgba(100, 116, 139, .65);
      font: 10px/1 system-ui, sans-serif;
      pointer-events: none;
    }

    .docx-container table {
      border-collapse: collapse;
      border-spacing: 0;
      max-width: 100%;
    }

    .docx-container table td,
    .docx-container table th {
      vertical-align: top;
      overflow-wrap: break-word;
      word-break: normal;
      background-clip: padding-box;
    }

    .docx-container table p {
      margin-top: 0;
      margin-bottom: 0;
    }

    .docx-container img,
    .docx-container svg {
      max-width: 100%;
      height: auto;
    }

    .docx-container .docx-page-break {
      display: block;
      height: 0;
      break-after: page;
      page-break-after: always;
    }

    .docx-bottom {
      flex: 0 0 auto;
      min-height: 40px;
      display: flex;
      align-items: center;
      justify-content: flex-end;
      gap: 8px;
      padding: 6px 10px;
      border-top: 1px solid #cbd5e1;
      background: #e9edf5;
      color: #334155;
      font-size: 12px;
    }

    .docx-bottom button {
      width: 30px;
      height: 28px;
      padding: 0;
      border-radius: 6px;
      background: #fff;
    }

    .docx-bottom select {
      height: 28px;
      border: 1px solid var(--dv-border);
      border-radius: 6px;
      background: #fff;
      font: inherit;
      font-size: 12px;
      padding: 0 6px;
    }

    .docx-page-label {
      min-width: 78px;
      text-align: center;
      color: #475569;
    }
  </style>

  <div class="viewer">
    <div class="toolbar">
      <div class="title">Документ не выбран <span class="meta"></span></div>
      <button class="download" hidden>Скачать</button>
    </div>
    <div class="content"><div class="empty">Передайте src или вызовите element.open(file)</div></div>
  </div>
`;

const supportedExcel = new Set(['xlsx', 'xls', 'xlsm', 'xlsb', 'csv', 'ods']);
const supportedDocx = new Set(['docx']);

class BrowserDocumentViewer extends HTMLElement {
  static get observedAttributes() {
    return ['src', 'api-src', 'filename', 'initial-sheet', 'zoom'];
  }

  constructor() {
    super();
    this.attachShadow({ mode: 'open' });
    this.shadowRoot.appendChild(template.content.cloneNode(true));
    this.contentEl = this.shadowRoot.querySelector('.content');
    this.titleEl = this.shadowRoot.querySelector('.title');
    this.metaEl = this.shadowRoot.querySelector('.meta');
    this.downloadBtn = this.shadowRoot.querySelector('.download');
    this.workbook = null;
    this.ooxmlWorkbook = null;
    this.currentSheetName = '';
    this.currentZoom = 1;
    this.zoomSelect = null;
    this.currentObjectUrl = null;
    this.currentSourceUrl = null;
    this.currentFilename = '';
    this.docxPages = [];
    this.currentDocxPage = 1;
    this.docxZoom = 1;
    this.docxSurface = null;
    this.docxPageSelect = null;
    this.docxZoomSelect = null;
    this.docxPageLabel = null;

    this.downloadBtn.addEventListener('click', () => this.downloadCurrent());
  }

  connectedCallback() {
    const apiSrc = this.getAttribute('api-src');
    const src = this.getAttribute('src');
    if (apiSrc) this.openUrl(apiSrc);
    else if (src) this.openUrl(src);
  }

  attributeChangedCallback(name, oldValue, newValue) {
    if (oldValue === newValue || !this.isConnected) return;
    if ((name === 'src' || name === 'api-src') && newValue) this.openUrl(newValue);
    if (name === 'filename') this.currentFilename = newValue || this.currentFilename;
    if (name === 'initial-sheet' && newValue && this.workbook) this.setSheet(newValue);
    if (name === 'zoom' && newValue) {
      if (this.workbook) this.setZoom(newValue);
      else if (this.docxSurface) this.setDocxZoom(newValue);
    }
  }

  async open(input, filename = '') {
    try {
      this.reset();
      this.showLoading('Загружаю документ…');

      let buffer;
      let name = filename;
      let sourceUrl = '';

      if (input instanceof File) {
        name = filename || input.name;
        buffer = await input.arrayBuffer();
        this.currentObjectUrl = URL.createObjectURL(input);
        sourceUrl = this.currentObjectUrl;
      } else if (input instanceof Blob) {
        name = filename || 'document';
        buffer = await input.arrayBuffer();
        this.currentObjectUrl = URL.createObjectURL(input);
        sourceUrl = this.currentObjectUrl;
      } else if (input instanceof ArrayBuffer) {
        name = filename || 'document';
        buffer = input;
      } else if (input instanceof Uint8Array) {
        name = filename || 'document';
        buffer = input.buffer.slice(input.byteOffset, input.byteOffset + input.byteLength);
      } else if (typeof input === 'string') {
        await this.openUrl(input, { filename });
        return;
      } else {
        throw new Error('open() принимает File, Blob, ArrayBuffer, Uint8Array или URL-строку');
      }

      this.currentFilename = name;
      this.currentSourceUrl = sourceUrl;
      await this.renderByExtension(buffer, name);
    } catch (error) {
      this.showError(error);
    }
  }

  async loadFromSrc(src, filename = '') {
    return this.openUrl(src, { filename });
  }

  async openUrl(src, options = {}) {
    try {
      this.reset();
      this.showLoading('Загружаю документ…');

      const requestInit = {
        method: options.method || 'GET',
        credentials: options.credentials || this.getAttribute('credentials') || 'same-origin',
        headers: options.headers || undefined,
        body: options.body,
      };

      if (requestInit.method === 'GET') delete requestInit.body;

      const response = await fetch(src, requestInit);
      if (!response.ok) throw new Error(`Не удалось загрузить файл: HTTP ${response.status}`);

      const buffer = await response.arrayBuffer();
      const name = options.filename
        || this.getAttribute('filename')
        || this.filenameFromContentDisposition(response.headers.get('content-disposition'))
        || this.nameFromUrl(src);

      this.currentFilename = name;
      this.currentSourceUrl = src;
      await this.renderByExtension(buffer, name);
    } catch (error) {
      this.showError(error);
    }
  }

  async openApi(apiUrl, options = {}) {
    return this.openUrl(apiUrl, options);
  }

  async renderByExtension(buffer, filename) {
    const ext = this.extensionOf(filename);
    this.setTitle(filename, `${Math.round(buffer.byteLength / 1024)} КБ`);
    this.downloadBtn.hidden = !this.currentSourceUrl;

    if (supportedExcel.has(ext)) {
      await this.renderWorkbook(buffer, ext);
      return;
    }

    if (supportedDocx.has(ext)) {
      await this.renderDocx(buffer);
      return;
    }

    if (ext === 'doc') {
      throw new Error('Формат .doc не поддерживается в браузере напрямую. Сконвертируйте файл на сервере в .docx или PDF.');
    }

    throw new Error(`Формат .${ext || 'unknown'} не поддерживается. Поддерживаются: xlsx, xls, xlsm, csv, ods, docx.`);
  }

  async renderWorkbook(buffer, ext = '') {
    this.ooxmlWorkbook = ['xlsx', 'xlsm', 'xlsb'].includes(ext)
      ? await this.parseOoxmlWorkbook(buffer).catch(() => null)
      : null;

    this.workbook = XLSX.read(buffer, {
      type: 'array',
      cellStyles: true,
      cellDates: true,
      sheetStubs: true,
      cellNF: true,
      cellHTML: true,
    });
    this.renderExcelShell(this.workbook.SheetNames[0]);
  }

  renderExcelShell(initialSheetName) {
    const shell = document.createElement('div');
    shell.className = 'sheet-shell';

    const viewport = document.createElement('div');
    viewport.className = 'sheet-viewport';

    const bottom = document.createElement('div');
    bottom.className = 'sheet-bottom';

    const tabs = document.createElement('div');
    tabs.className = 'sheet-tabs';

    const zoomControls = this.createZoomControls(viewport);

    for (const sheetName of this.workbook.SheetNames) {
      const tab = document.createElement('button');
      tab.type = 'button';
      tab.className = 'sheet-tab';
      tab.textContent = sheetName;
      tab.title = sheetName;
      tab.addEventListener('click', () => {
        this.currentSheetName = sheetName;
        this.currentZoom = this.sheetZoomFactor(sheetName);
        this.renderSheetInto(viewport, sheetName);
        this.updateZoomControl();
        for (const item of tabs.querySelectorAll('.sheet-tab')) item.classList.toggle('active', item === tab);
      });
      tabs.appendChild(tab);
    }

    bottom.appendChild(tabs);
    bottom.appendChild(zoomControls);
    shell.appendChild(viewport);
    shell.appendChild(bottom);
    this.contentEl.replaceChildren(shell);

    const requestedSheet = this.getAttribute('initial-sheet');
    const sheetToOpen = requestedSheet && this.workbook.SheetNames.includes(requestedSheet)
      ? requestedSheet
      : initialSheetName;

    this.currentSheetName = sheetToOpen;
    this.currentZoom = this.parseZoomAttribute() || this.sheetZoomFactor(sheetToOpen);
    this.renderSheetInto(viewport, sheetToOpen);
    this.updateZoomControl();
    for (const item of tabs.querySelectorAll('.sheet-tab')) item.classList.toggle('active', item.textContent === sheetToOpen);
  }

  setSheet(sheetName) {
    if (!this.workbook || !this.workbook.SheetNames.includes(sheetName)) return false;
    const viewport = this.shadowRoot.querySelector('.sheet-viewport');
    this.currentSheetName = sheetName;
    this.currentZoom = this.parseZoomAttribute() || this.sheetZoomFactor(sheetName);
    this.renderSheetInto(viewport, sheetName);
    this.updateZoomControl();
    for (const tab of this.shadowRoot.querySelectorAll('.sheet-tab')) tab.classList.toggle('active', tab.textContent === sheetName);
    this.dispatchEvent(new CustomEvent('sheet-change', { detail: { sheetName } }));
    return true;
  }

  setZoom(value) {
    if (this.workbook) this.setSheetZoom(this.normalizeZoomInput(value));
    else if (this.docxSurface) this.setDocxZoom(value);
  }

  normalizeZoomInput(value) {
    if (typeof value === 'string') {
      const clean = value.trim().replace('%', '').replace(',', '.');
      const numeric = Number(clean);
      if (!Number.isFinite(numeric)) return 1;
      return numeric > 4 ? numeric / 100 : numeric;
    }
    const numeric = Number(value);
    return numeric > 4 ? numeric / 100 : numeric;
  }

  parseZoomAttribute() {
    if (!this.hasAttribute('zoom')) return null;
    return this.normalizeZoomInput(this.getAttribute('zoom'));
  }

  createZoomControls(viewport) {
    const box = document.createElement('div');
    box.className = 'zoom-controls';

    const minus = document.createElement('button');
    minus.type = 'button';
    minus.textContent = '−';
    minus.title = 'Уменьшить масштаб';
    minus.addEventListener('click', () => this.setSheetZoom(this.currentZoom - 0.1, viewport));

    const select = document.createElement('select');
    select.title = 'Масштаб';
    for (const value of [0.5, 0.75, 0.85, 1, 1.1, 1.25, 1.5, 1.75, 2]) {
      const option = document.createElement('option');
      option.value = String(value);
      option.textContent = `${Math.round(value * 100)}%`;
      select.appendChild(option);
    }
    select.addEventListener('change', () => this.setSheetZoom(Number(select.value), viewport));
    this.zoomSelect = select;

    const plus = document.createElement('button');
    plus.type = 'button';
    plus.textContent = '+';
    plus.title = 'Увеличить масштаб';
    plus.addEventListener('click', () => this.setSheetZoom(this.currentZoom + 0.1, viewport));

    box.appendChild(minus);
    box.appendChild(select);
    box.appendChild(plus);
    return box;
  }

  setSheetZoom(value, viewport = this.shadowRoot.querySelector('.sheet-viewport')) {
    const zoom = Math.min(4, Math.max(0.25, Number(value) || 1));
    this.currentZoom = Math.round(zoom * 100) / 100;
    this.applySheetZoom(viewport);
    this.updateZoomControl();
    this.dispatchEvent(new CustomEvent('sheet-zoom-change', { detail: { sheetName: this.currentSheetName, zoom: this.currentZoom } }));
  }

  applySheetZoom(container = this.shadowRoot.querySelector('.sheet-viewport')) {
    const wrap = container?.querySelector('.sheet-wrap');
    if (wrap) wrap.style.setProperty('--sheet-zoom', String(this.currentZoom || 1));
  }

  updateZoomControl() {
    if (!this.zoomSelect) return;
    const value = String(this.currentZoom || 1);
    if (![...this.zoomSelect.options].some(option => option.value === value)) {
      const option = document.createElement('option');
      option.value = value;
      option.textContent = `${Math.round((this.currentZoom || 1) * 100)}%`;
      this.zoomSelect.appendChild(option);
    }
    this.zoomSelect.value = value;
  }

  sheetZoomFactor(sheetName) {
    const zoomScale = this.ooxmlWorkbook?.sheets?.get(sheetName)?.zoomScale;
    const percent = Number.isFinite(zoomScale) ? zoomScale : 100;
    return Math.min(4, Math.max(0.25, percent / 100));
  }

  renderSheetInto(container, sheetName) {
    const ws = this.workbook.Sheets[sheetName];
    const ref = ws?.['!ref'];

    const wrap = document.createElement('div');
    wrap.className = 'sheet-wrap';
    wrap.style.setProperty('--sheet-zoom', String(this.currentZoom || 1));
    const table = document.createElement('table');
    table.className = 'sheet';

    if (!ref) {
      const tbody = document.createElement('tbody');
      const tr = document.createElement('tr');
      const td = document.createElement('td');
      td.textContent = 'Лист пустой';
      tr.appendChild(td);
      tbody.appendChild(tr);
      table.appendChild(tbody);
      wrap.appendChild(table);
      container.replaceChildren(wrap);
      return;
    }

    const range = XLSX.utils.decode_range(ref);
    const ooxmlSheet = this.ooxmlWorkbook?.sheets?.get(sheetName);
    const merges = this.mergeRanges(ws['!merges'] || [], ooxmlSheet?.merges || []);
    const coveredCells = this.collectMergedCoveredCells(merges);
    const mergeStarts = this.collectMergeStarts(merges);

    const visibleCols = this.getVisibleColumns(ws, ooxmlSheet, range);
    const colWidths = visibleCols.map(c => this.columnWidthPx(ws, ooxmlSheet, c));
    const tableWidth = 46 + colWidths.reduce((sum, width) => sum + width, 0);

    table.style.width = `${tableWidth}px`;
    table.style.minWidth = `${tableWidth}px`;
    table.appendChild(this.buildColGroup(ws, ooxmlSheet, visibleCols, colWidths));

    const thead = document.createElement('thead');
    const headerRow = document.createElement('tr');
    headerRow.appendChild(this.rowHeaderCell(''));
    for (const c of visibleCols) headerRow.appendChild(this.colHeaderCell(this.columnName(c)));
    thead.appendChild(headerRow);
    table.appendChild(thead);

    const tbody = document.createElement('tbody');
    for (let r = range.s.r; r <= range.e.r; r++) {
      const rowMeta = this.rowMeta(ws, ooxmlSheet, r);
      if (rowMeta?.hidden) continue;

      const tr = document.createElement('tr');
      const rowHeight = this.excelRowHeightToPx(rowMeta);
      if (rowHeight) tr.style.height = `${rowHeight}px`;

      const rowHead = this.rowHeaderCell(String(r + 1));
      if (rowHeight) rowHead.style.height = `${rowHeight}px`;
      tr.appendChild(rowHead);

      for (const c of visibleCols) {
        const colMeta = this.colMeta(ws, ooxmlSheet, c);

        const key = `${r}:${c}`;
        if (coveredCells.has(key)) continue;

        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        const td = document.createElement('td');
        const style = this.styleForCell(ooxmlSheet, r, c, cell?.s);

        const valueElement = this.setCellContent(td, cell, style);

        const merge = mergeStarts.get(key);
        if (merge) {
          td.rowSpan = merge.e.r - merge.s.r + 1;
          td.colSpan = merge.e.c - merge.s.c + 1;
        }

        const colWidth = this.columnWidthPx(ws, ooxmlSheet, c);
        const rowHeightForCell = this.excelRowHeightToPx(rowMeta);
        if (colWidth) td.style.width = `${colWidth}px`;
        if (rowHeightForCell) {
          td.style.height = `${rowHeightForCell}px`;
          td.style.maxHeight = `${rowHeightForCell}px`;
        }

        this.applyExcelStyle(td, style);
        const centeredAcross = this.applyCenterAcrossSelection(td, valueElement, ws, ooxmlSheet, r, c, visibleCols, colWidths, style, coveredCells, mergeStarts);
        if (!centeredAcross) this.applyNoWrapOverflow(td, valueElement, ws, ooxmlSheet, r, c, visibleCols, colWidths, style, coveredCells, mergeStarts);
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }

    table.appendChild(tbody);
    wrap.appendChild(table);
    container.replaceChildren(wrap);
  }

  buildColGroup(ws, ooxmlSheet, visibleCols, colWidths) {
    const colgroup = document.createElement('colgroup');
    const rowHeadCol = document.createElement('col');
    rowHeadCol.style.width = '46px';
    colgroup.appendChild(rowHeadCol);

    visibleCols.forEach((c, index) => {
      const col = document.createElement('col');
      col.style.width = `${colWidths[index]}px`;
      colgroup.appendChild(col);
    });

    return colgroup;
  }

  collectMergedCoveredCells(merges) {
    const covered = new Set();
    for (const merge of merges) {
      for (let r = merge.s.r; r <= merge.e.r; r++) {
        for (let c = merge.s.c; c <= merge.e.c; c++) {
          if (r === merge.s.r && c === merge.s.c) continue;
          covered.add(`${r}:${c}`);
        }
      }
    }
    return covered;
  }

  collectMergeStarts(merges) {
    const starts = new Map();
    for (const merge of merges) starts.set(`${merge.s.r}:${merge.s.c}`, merge);
    return starts;
  }

  mergeRanges(...rangeLists) {
    const result = [];
    const seen = new Set();
    for (const list of rangeLists) {
      for (const range of list || []) {
        if (!range?.s || !range?.e) continue;
        const normalized = {
          s: { r: Number(range.s.r), c: Number(range.s.c) },
          e: { r: Number(range.e.r), c: Number(range.e.c) },
        };
        if (!Number.isFinite(normalized.s.r) || !Number.isFinite(normalized.s.c) || !Number.isFinite(normalized.e.r) || !Number.isFinite(normalized.e.c)) continue;
        const key = `${normalized.s.r}:${normalized.s.c}:${normalized.e.r}:${normalized.e.c}`;
        if (seen.has(key)) continue;
        seen.add(key);
        result.push(normalized);
      }
    }
    return result;
  }

  setCellContent(element, cell, style = {}) {
    const value = document.createElement('span');
    value.className = 'cell-value';

    if (!cell) {
      value.textContent = '';
      element.replaceChildren(value);
      return value;
    }

    if (cell.h && typeof cell.h === 'string' && !this.isNumericCell(cell)) {
      value.innerHTML = this.sanitizeHtml(cell.h);
      element.replaceChildren(value);
      return value;
    }

    value.textContent = this.formatCellValue(cell, style);
    element.replaceChildren(value);
    return value;
  }

  formatCellValue(cell, style = {}) {
    if (!cell) return '';
    if (cell.v == null) return '';

    if (this.isNumericCell(cell)) {
      const formatted = this.formatNumericCell(cell, style);
      if (formatted != null) return formatted;
    }

    if (cell.w != null) return String(cell.w);
    try {
      return XLSX.utils.format_cell(cell);
    } catch {
      return String(cell.v);
    }
  }

  isNumericCell(cell) {
    return cell && (String(cell.t || '').toLowerCase() === 'n' || typeof cell.v === 'number');
  }

  formatNumericCell(cell, style = {}) {
    const raw = Number(cell.v);
    if (!Number.isFinite(raw)) return cell.w != null ? String(cell.w) : String(cell.v ?? '');

    const formatCode = String(style?.numFmt || cell.z || '').trim();
    if (this.isDateLikeNumFmt(formatCode)) return cell.w != null ? String(cell.w) : null;

    if (!formatCode || /general/i.test(formatCode)) {
      return String(cell.v).replace('.', ',');
    }

    const positiveFormat = formatCode.split(';')[raw < 0 ? 1 : 0] || formatCode.split(';')[0] || formatCode;
    const percent = positiveFormat.includes('%');
    const value = percent ? raw * 100 : raw;
    const decimalPlaces = this.decimalPlacesFromNumFmt(positiveFormat);
    const useGrouping = this.numFmtUsesGrouping(positiveFormat);

    const formatted = new Intl.NumberFormat('ru-RU', {
      minimumFractionDigits: decimalPlaces,
      maximumFractionDigits: decimalPlaces,
      useGrouping,
    }).format(value).replace(/ /g, ' ');

    return percent ? `${formatted}%` : formatted;
  }

  isDateLikeNumFmt(formatCode = '') {
    const cleaned = String(formatCode).replace(/\\.|"[^"]*"|\[[^\]]*\]/g, '').toLowerCase();
    return /[ymdhHs]/.test(cleaned) && !/[#0?]/.test(cleaned.replace(/[ymdhHs]/g, ''));
  }

  decimalPlacesFromNumFmt(formatCode = '') {
    const cleaned = String(formatCode).replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
    const lastDot = cleaned.lastIndexOf('.');
    const lastComma = cleaned.lastIndexOf(',');
    const index = Math.max(lastDot, lastComma);
    if (index < 0) return 0;
    const sep = cleaned[index];
    const tail = cleaned.slice(index + 1).match(/^[0#?]+/)?.[0] || '';
    if (!tail) return 0;
    // In OOXML, comma before exactly 3 placeholders is commonly a thousands
    // separator (#,##0). Decimal comma formats normally have 1, 2, 4... digits.
    if (sep === ',' && lastDot < 0 && tail.length === 3 && /[#0?],[#0?]{3}/.test(cleaned)) return 0;
    return tail.length;
  }

  numFmtUsesGrouping(formatCode = '') {
    const cleaned = String(formatCode).replace(/"[^"]*"|\[[^\]]*\]|\\./g, '');
    return /[#0?],[#0?]{3}/.test(cleaned) || /[#0?]\s[#0?]{3}/.test(cleaned);
  }

  applyExcelStyle(element, style = {}) {
    if (!style || typeof style !== 'object') return;

    this.applyFontStyle(element, style.font);
    this.applyFillStyle(element, style.fill);
    this.applyAlignmentStyle(element, style.alignment);

    // Excel does not show sheet gridlines through cells that have a fill, even if
    // the fill is plain white. The test workbook uses white-filled cells in the
    // upper header area, so drawing our default grid there looked like fake borders.
    // Hide only the fallback gridline; explicit OOXML borders are applied below and
    // remain visible.
    this.applyGridlineVisibility(element, style);
    this.applyBorderStyle(element, style.border);

    if (style.numFmt === '@') element.style.fontVariantNumeric = 'tabular-nums';
  }

  applyFontStyle(element, font = {}) {
    if (!font || typeof font !== 'object') return;
    if (font.name) element.style.fontFamily = this.safeFontFamily(font.name);
    if (font.sz) element.style.fontSize = `${font.sz}pt`;
    if (font.bold) element.style.fontWeight = '700';
    if (font.italic) element.style.fontStyle = 'italic';

    const textDecorations = [];
    if (font.underline) textDecorations.push('underline');
    if (font.strike) textDecorations.push('line-through');
    if (textDecorations.length) element.style.textDecoration = textDecorations.join(' ');

    const color = this.excelColorToCss(font.color);
    if (color) element.style.color = color;
  }

  applyFillStyle(element, fill = {}) {
    if (!fill || typeof fill !== 'object') return;

    if (Array.isArray(fill.gradientColors) && fill.gradientColors.length) {
      const colors = fill.gradientColors.map(color => this.excelColorToCss(color)).filter(Boolean);
      if (colors.length === 1) element.style.backgroundColor = colors[0];
      if (colors.length > 1) element.style.backgroundImage = `linear-gradient(90deg, ${colors.join(', ')})`;
      return;
    }

    const patternType = String(fill.patternType || '').trim();
    if (!patternType || patternType === 'none' || patternType === 'gray125') return;

    // Excel stores solid fills in fgColor. bgColor is mostly the pattern background
    // and must not override fgColor for ordinary cell fills.
    const fg = this.excelColorToCss(fill.fgColor);
    const bg = this.excelColorToCss(fill.bgColor);

    if (patternType === 'solid') {
      if (fg) element.style.backgroundColor = fg;
      return;
    }

    // Browser HTML cannot reproduce all Excel hatch/pattern fills perfectly.
    // Use the background color as the base and draw a lightweight foreground pattern
    // when Excel saved both colors.
    if (bg) element.style.backgroundColor = bg;
    else if (fg) element.style.backgroundColor = fg;

    if (fg && bg && fg.toLowerCase() !== bg.toLowerCase()) {
      element.style.backgroundImage = this.patternFillToCss(patternType, fg, bg);
      element.style.backgroundClip = 'padding-box';
    }
  }

  applyGridlineVisibility(element, style = {}) {
    if (!this.hasVisibleFill(style?.fill)) return;

    // These are only the viewer's fallback gridlines from CSS. Real Excel borders
    // from styles.xml are written after this method and therefore override them.
    element.style.borderRightColor = 'transparent';
    element.style.borderBottomColor = 'transparent';
  }

  hasVisibleFill(fill = {}) {
    if (!fill || typeof fill !== 'object') return false;

    if (Array.isArray(fill.gradientColors) && fill.gradientColors.some(color => this.excelColorToCss(color))) return true;

    const patternType = String(fill.patternType || '').trim();
    if (!patternType || patternType === 'none' || patternType === 'gray125') return false;

    const fg = this.excelColorToCss(fill.fgColor);
    const bg = this.excelColorToCss(fill.bgColor);

    if (patternType === 'solid') return Boolean(fg);

    return Boolean(fg || bg);
  }

  patternFillToCss(patternType, fg, bg) {
    const thin = `linear-gradient(45deg, ${fg} 12.5%, transparent 12.5%, transparent 50%, ${fg} 50%, ${fg} 62.5%, transparent 62.5%, transparent)`;
    const horizontal = `repeating-linear-gradient(0deg, ${bg}, ${bg} 3px, ${fg} 3px, ${fg} 4px)`;
    const vertical = `repeating-linear-gradient(90deg, ${bg}, ${bg} 3px, ${fg} 3px, ${fg} 4px)`;
    const gray = `repeating-linear-gradient(45deg, ${bg}, ${bg} 2px, ${fg} 2px, ${fg} 3px)`;
    const map = {
      darkHorizontal: horizontal,
      lightHorizontal: horizontal,
      darkVertical: vertical,
      lightVertical: vertical,
      darkGray: gray,
      mediumGray: gray,
      lightGray: gray,
      darkGrid: `${horizontal}, ${vertical}`,
      lightGrid: `${horizontal}, ${vertical}`,
      darkTrellis: `${thin}`,
      lightTrellis: `${thin}`,
      darkDown: `repeating-linear-gradient(135deg, ${bg}, ${bg} 4px, ${fg} 4px, ${fg} 5px)`,
      lightDown: `repeating-linear-gradient(135deg, ${bg}, ${bg} 4px, ${fg} 4px, ${fg} 5px)`,
      darkUp: `repeating-linear-gradient(45deg, ${bg}, ${bg} 4px, ${fg} 4px, ${fg} 5px)`,
      lightUp: `repeating-linear-gradient(45deg, ${bg}, ${bg} 4px, ${fg} 4px, ${fg} 5px)`,
    };
    return map[patternType] || '';
  }

  applyAlignmentStyle(element, alignment = {}) {
    if (!alignment || typeof alignment !== 'object') return;
    if (alignment.horizontal) {
      const map = { center: 'center', centerContinuous: 'center', right: 'right', left: 'left', justify: 'justify', fill: 'left', distributed: 'justify', general: 'left' };
      element.style.textAlign = map[alignment.horizontal] || alignment.horizontal;
    }
    if (alignment.vertical) {
      const map = { center: 'middle', top: 'top', bottom: 'bottom', justify: 'middle', distributed: 'middle' };
      element.style.verticalAlign = map[alignment.vertical] || alignment.vertical;
    }
    if (alignment.wrapText === true) {
      element.classList.add('wrap-text');
      element.style.whiteSpace = 'pre-wrap';
      element.style.overflowWrap = 'break-word';
      element.style.wordBreak = 'normal';
    } else {
      element.classList.remove('wrap-text');
      element.style.whiteSpace = 'pre';
      element.style.overflowWrap = 'normal';
      element.style.wordBreak = 'normal';
    }
    if (alignment.indent) element.style.paddingLeft = `${5 + Number(alignment.indent) * 12}px`;
    if (alignment.textRotation) {
      const rotation = alignment.textRotation === 255 ? -90 : Number(alignment.textRotation);
      if (Number.isFinite(rotation) && Math.abs(rotation) !== 90) element.style.transform = `rotate(${rotation}deg)`;
      if (Number.isFinite(rotation) && Math.abs(rotation) === 90) element.style.writingMode = 'vertical-rl';
    }
  }

  applyCenterAcrossSelection(element, valueElement, ws, ooxmlSheet, r, c, visibleCols, colWidths, style = {}, coveredCells, mergeStarts) {
    if (!valueElement) return false;
    const horizontal = String(style?.alignment?.horizontal || '').toLowerCase();
    if (horizontal !== 'centercontinuous') return false;
    const text = valueElement.textContent || '';
    if (!text && valueElement.children.length === 0) return false;

    const visibleIndex = visibleCols.indexOf(c);
    if (visibleIndex < 0) return false;

    let availableWidth = colWidths[visibleIndex] || this.columnWidthPx(ws, ooxmlSheet, c);
    for (let i = visibleIndex + 1; i < visibleCols.length; i++) {
      const nextC = visibleCols[i];
      if (!this.canOverflowThroughCell(ws, r, nextC, coveredCells, mergeStarts)) break;
      availableWidth += colWidths[i] || this.columnWidthPx(ws, ooxmlSheet, nextC);
    }

    valueElement.style.width = `${Math.max(availableWidth - 10, 0)}px`;
    valueElement.style.maxWidth = 'none';
    valueElement.style.textAlign = 'center';
    valueElement.style.whiteSpace = 'pre';
    valueElement.style.overflow = 'visible';
    element.style.textAlign = 'left';
    element.classList.add('allow-text-overflow');
    return true;
  }

  applyNoWrapOverflow(element, valueElement, ws, ooxmlSheet, r, c, visibleCols, colWidths, style = {}, coveredCells, mergeStarts) {
    if (!valueElement) return;

    const addr = XLSX.utils.encode_cell({ r, c });
    const cell = ws?.[addr];
    const text = valueElement.textContent || '';
    const hasHtml = valueElement.children.length > 0;
    const hasVisibleContent = hasHtml || text.length > 0;
    const wrapEnabled = style?.alignment?.wrapText === true || style?.alignment?.wrapText === '1' || style?.alignment?.wrapText === 1;

    // Excel overflows only text-like cells through empty cells. Numeric/date/formula
    // results should stay in their own cell. In the previous build right-aligned
    // numbers were given a very wide span, so they looked as if they moved to the
    // far-right empty columns.
    if (!hasVisibleContent || wrapEnabled || !this.isTextOverflowCandidate(cell, style)) {
      element.classList.add('block-text-overflow');
      return;
    }

    const visibleIndex = visibleCols.indexOf(c);
    if (visibleIndex < 0) return;

    let availableWidth = colWidths[visibleIndex] || this.columnWidthPx(ws, ooxmlSheet, c);
    for (let i = visibleIndex + 1; i < visibleCols.length; i++) {
      const nextC = visibleCols[i];
      if (!this.canOverflowThroughCell(ws, r, nextC, coveredCells, mergeStarts)) break;
      availableWidth += colWidths[i] || this.columnWidthPx(ws, ooxmlSheet, nextC);
    }

    valueElement.style.width = `${Math.max(availableWidth - 10, 0)}px`;
    valueElement.style.maxWidth = 'none';
    valueElement.style.whiteSpace = 'pre';
    valueElement.style.overflow = 'visible';
    element.classList.add('allow-text-overflow');
  }

  isTextOverflowCandidate(cell, style = {}) {
    if (!cell) return false;

    const horizontal = String(style?.alignment?.horizontal || '').toLowerCase();
    // The requested behavior is overflow to the right. Right/center aligned cells
    // must not be stretched to the right, otherwise numbers and captions appear in
    // the wrong columns.
    if (horizontal === 'right' || horizontal === 'center') return false;

    const type = String(cell.t || '').toLowerCase();
    if (type === 's' || type === 'str' || type === 'inlineStr'.toLowerCase()) return true;
    if (typeof cell.v === 'string') return true;

    return false;
  }

  canOverflowThroughCell(ws, r, c, coveredCells, mergeStarts) {
    const key = `${r}:${c}`;
    if (coveredCells?.has(key) || mergeStarts?.has(key)) return false;
    const addr = XLSX.utils.encode_cell({ r, c });
    const cell = ws[addr];
    if (!cell) return true;
    if (cell.v == null && cell.w == null && cell.h == null) return true;
    const value = this.formatCellValue(cell);
    return value == null || String(value).length === 0;
  }

  applyBorderStyle(element, border = {}) {
    if (!border || typeof border !== 'object') return;
    const sides = ['top', 'right', 'bottom', 'left'];
    for (const side of sides) {
      const value = border[side];
      if (!value) continue;
      const css = this.excelBorderToCss(value);
      if (css) element.style[`border${side[0].toUpperCase()}${side.slice(1)}`] = css;
    }
  }

  excelBorderToCss(borderSide = {}) {
    const style = String(borderSide?.style || '').trim();
    // In OOXML <left/>, <right/>, <top/> or <bottom/> without a style attribute
    // means: no visible border. Previous versions treated an empty style as a
    // thin black line, which created borders in places where Excel shows none.
    if (!style || style === 'none') return null;
    const color = this.excelColorToCss(borderSide.color) || '#000000';
    const styles = {
      thin: `1px solid ${color}`,
      medium: `2px solid ${color}`,
      thick: `3px solid ${color}`,
      dashed: `1px dashed ${color}`,
      dotted: `1px dotted ${color}`,
      double: `3px double ${color}`,
      hair: `1px solid ${color}`,
      dashDot: `1px dashed ${color}`,
      dashDotDot: `1px dashed ${color}`,
      mediumDashed: `2px dashed ${color}`,
      mediumDashDot: `2px dashed ${color}`,
      mediumDashDotDot: `2px dashed ${color}`,
      slantDashDot: `2px dashed ${color}`,
    };
    return styles[style] || `1px solid ${color}`;
  }

  excelColorToCss(color = {}) {
    if (!color || typeof color !== 'object') return '';
    if (color.rgb) return this.rgbToCss(color.rgb);
    if (color.indexed != null) return this.indexedColorToCss(color.indexed);
    if (color.theme != null) return this.themeColorToCss(color.theme, color.tint);
    if (color.auto) return '';
    return '';
  }

  rgbToCss(rgb) {
    const clean = String(rgb).replace(/^#/, '').trim();
    if (/^[0-9a-f]{8}$/i.test(clean)) return `#${clean.slice(2)}`;
    if (/^[0-9a-f]{6}$/i.test(clean)) return `#${clean}`;
    return '';
  }

  indexedColorToCss(index) {
    const colors = [
      '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
      '#000000', '#FFFFFF', '#FF0000', '#00FF00', '#0000FF', '#FFFF00', '#FF00FF', '#00FFFF',
      '#800000', '#008000', '#000080', '#808000', '#800080', '#008080', '#C0C0C0', '#808080',
      '#9999FF', '#993366', '#FFFFCC', '#CCFFFF', '#660066', '#FF8080', '#0066CC', '#CCCCFF',
      '#000080', '#FF00FF', '#FFFF00', '#00FFFF', '#800080', '#800000', '#008080', '#0000FF',
      '#00CCFF', '#CCFFFF', '#CCFFCC', '#FFFF99', '#99CCFF', '#FF99CC', '#CC99FF', '#FFCC99',
      '#3366FF', '#33CCCC', '#99CC00', '#FFCC00', '#FF9900', '#FF6600', '#666699', '#969696',
      '#003366', '#339966', '#003300', '#333300', '#993300', '#993366', '#333399', '#333333'
    ];
    return colors[index] || '';
  }

  themeColorToCss(theme, tint = 0) {
    const base = ['#FFFFFF', '#000000', '#EEECE1', '#1F497D', '#4F81BD', '#C0504D', '#9BBB59', '#8064A2', '#4BACC6', '#F79646'];
    const color = base[Number(theme)];
    if (!color) return '';
    return this.applyTint(color, Number(tint || 0));
  }

  applyTint(hex, tint) {
    const clean = hex.replace('#', '');
    let r = parseInt(clean.slice(0, 2), 16);
    let g = parseInt(clean.slice(2, 4), 16);
    let b = parseInt(clean.slice(4, 6), 16);
    const adjust = value => {
      if (tint < 0) return Math.round(value * (1 + tint));
      return Math.round(value + (255 - value) * tint);
    };
    r = Math.max(0, Math.min(255, adjust(r)));
    g = Math.max(0, Math.min(255, adjust(g)));
    b = Math.max(0, Math.min(255, adjust(b)));
    return `#${[r, g, b].map(v => v.toString(16).padStart(2, '0')).join('')}`;
  }

  excelColWidthToPx(meta = {}) {
    if (!meta || typeof meta !== 'object') return 64;
    if (meta.wpx != null) return Math.max(8, Math.round(Number(meta.wpx)));
    if (meta.width != null) return Math.max(8, Math.round(Number(meta.width) * 7 + 5));
    if (meta.wch != null) return Math.max(8, Math.round(Number(meta.wch) * 7 + 5));
    return 64;
  }

  excelRowHeightToPx(meta = {}) {
    if (!meta || typeof meta !== 'object') return 0;
    if (meta.hpx != null) return Math.max(8, Math.round(Number(meta.hpx)));
    if (meta.hpt != null) return Math.max(8, Math.round(Number(meta.hpt) * 96 / 72));
    return 0;
  }

  safeFontFamily(name) {
    return `"${String(name).replace(/[";&{}]/g, '')}", Arial, sans-serif`;
  }

  sanitizeHtml(html) {
    const template = document.createElement('template');
    template.innerHTML = html;
    const allowedTags = new Set(['B', 'I', 'U', 'S', 'STRIKE', 'SPAN', 'BR', 'SUP', 'SUB']);
    const allowedStyle = new Set(['font-weight', 'font-style', 'text-decoration', 'color', 'background-color', 'font-size', 'font-family']);

    const walk = node => {
      for (const child of [...node.children]) {
        if (!allowedTags.has(child.tagName)) {
          child.replaceWith(document.createTextNode(child.textContent || ''));
          continue;
        }
        for (const attr of [...child.attributes]) {
          if (attr.name.toLowerCase() !== 'style') child.removeAttribute(attr.name);
        }
        if (child.hasAttribute('style')) {
          const kept = [];
          for (const rule of child.getAttribute('style').split(';')) {
            const [prop, ...rest] = rule.split(':');
            if (!prop || !rest.length) continue;
            const name = prop.trim().toLowerCase();
            const value = rest.join(':').trim().replace(/[<>]/g, '');
            if (allowedStyle.has(name)) kept.push(`${name}: ${value}`);
          }
          if (kept.length) child.setAttribute('style', kept.join('; '));
          else child.removeAttribute('style');
        }
        walk(child);
      }
    };
    walk(template.content);
    return template.innerHTML;
  }


  async parseOoxmlWorkbook(buffer) {
    const zip = await JSZip.loadAsync(buffer);
    const workbookXml = await this.zipText(zip, 'xl/workbook.xml');
    const workbookRelsXml = await this.zipText(zip, 'xl/_rels/workbook.xml.rels');
    if (!workbookXml || !workbookRelsXml) return null;

    const styles = await this.parseOoxmlStyles(zip);
    const workbookDoc = this.parseXml(workbookXml);
    const relsDoc = this.parseXml(workbookRelsXml);
    const rels = this.parseRelationships(relsDoc, 'xl/');
    const sheets = new Map();

    for (const sheetNode of this.childrenByName(workbookDoc.documentElement, 'sheets').flatMap(node => this.childrenByName(node, 'sheet'))) {
      const name = sheetNode.getAttribute('name');
      const relId = sheetNode.getAttribute('r:id') || sheetNode.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const sheetPath = rels.get(relId);
      if (!name || !sheetPath) continue;
      const sheetXml = await this.zipText(zip, sheetPath);
      if (!sheetXml) continue;
      const sheetDoc = this.parseXml(sheetXml);
      const sheetRels = await this.parseSheetRelationships(zip, sheetPath);
      sheets.set(name, await this.parseOoxmlSheet(zip, sheetDoc, sheetPath, sheetRels, styles));
    }

    return { styles, sheets };
  }

  async parseOoxmlStyles(zip) {
    const xml = await this.zipText(zip, 'xl/styles.xml');
    if (!xml) return { fonts: [], fills: [], borders: [], cellXfs: [] };
    const doc = this.parseXml(xml);
    const styleSheet = doc.documentElement;
    const numFmts = new Map(Object.entries(this.builtinNumFmts()).map(([id, code]) => [Number(id), code]));
    for (const numFmt of this.childrenByName(this.firstChildByName(styleSheet, 'numFmts'), 'numFmt')) {
      const id = Number(numFmt.getAttribute('numFmtId'));
      const code = numFmt.getAttribute('formatCode') || '';
      if (Number.isFinite(id) && code) numFmts.set(id, code);
    }

    const fonts = this.childrenByName(this.firstChildByName(styleSheet, 'fonts'), 'font').map(font => {
      const colorNode = this.firstChildByName(font, 'color');
      return {
        name: this.firstChildByName(font, 'name')?.getAttribute('val') || '',
        sz: Number(this.firstChildByName(font, 'sz')?.getAttribute('val') || '') || undefined,
        bold: Boolean(this.firstChildByName(font, 'b')),
        italic: Boolean(this.firstChildByName(font, 'i')),
        underline: Boolean(this.firstChildByName(font, 'u')),
        strike: Boolean(this.firstChildByName(font, 'strike')),
        color: this.ooxmlColor(colorNode),
      };
    });

    const fills = this.childrenByName(this.firstChildByName(styleSheet, 'fills'), 'fill').map(fill => {
      const pattern = this.firstChildByName(fill, 'patternFill');
      const gradient = this.firstChildByName(fill, 'gradientFill');
      const stops = gradient ? this.childrenByName(gradient, 'stop').map(stop => this.ooxmlColor(this.firstChildByName(stop, 'color'))).filter(Boolean) : [];
      return {
        patternType: pattern?.getAttribute('patternType') || '',
        fgColor: this.ooxmlColor(this.firstChildByName(pattern, 'fgColor')),
        bgColor: this.ooxmlColor(this.firstChildByName(pattern, 'bgColor')),
        gradientColors: stops,
      };
    });

    const borders = this.childrenByName(this.firstChildByName(styleSheet, 'borders'), 'border').map(border => {
      const result = {};
      for (const side of ['left', 'right', 'top', 'bottom']) {
        const sideNode = this.firstChildByName(border, side);
        if (!sideNode) continue;
        result[side] = {
          style: sideNode.getAttribute('style') || '',
          color: this.ooxmlColor(this.firstChildByName(sideNode, 'color')),
        };
      }
      return result;
    });

    const cellXfs = this.childrenByName(this.firstChildByName(styleSheet, 'cellXfs'), 'xf').map(xf => {
      const alignmentNode = this.firstChildByName(xf, 'alignment');
      const fontId = Number(xf.getAttribute('fontId') || 0);
      const fillId = Number(xf.getAttribute('fillId') || 0);
      const borderId = Number(xf.getAttribute('borderId') || 0);
      const numFmtId = Number(xf.getAttribute('numFmtId') || 0);
      return {
        font: fonts[fontId] || {},
        fill: fills[fillId] || {},
        border: borders[borderId] || {},
        numFmt: numFmts.get(numFmtId) || '',
        numFmtId,
        alignment: alignmentNode ? Object.fromEntries([...alignmentNode.attributes].map(attr => [attr.name, this.coerceOoxmlValue(attr.value)])) : {},
      };
    });

    return { fonts, fills, borders, cellXfs };
  }

  builtinNumFmts() {
    return {
      0: 'General',
      1: '0',
      2: '0.00',
      3: '#,##0',
      4: '#,##0.00',
      9: '0%',
      10: '0.00%',
      11: '0.00E+00',
      12: '# ?/?',
      13: '# ??/??',
      14: 'm/d/yy',
      15: 'd-mmm-yy',
      16: 'd-mmm',
      17: 'mmm-yy',
      18: 'h:mm AM/PM',
      19: 'h:mm:ss AM/PM',
      20: 'h:mm',
      21: 'h:mm:ss',
      22: 'm/d/yy h:mm',
      37: '#,##0 ;(#,##0)',
      38: '#,##0 ;[Red](#,##0)',
      39: '#,##0.00;(#,##0.00)',
      40: '#,##0.00;[Red](#,##0.00)',
      45: 'mm:ss',
      46: '[h]:mm:ss',
      47: 'mmss.0',
      48: '##0.0E+0',
      49: '@',
    };
  }

  async parseSheetRelationships(zip, sheetPath) {
    const file = sheetPath.split('/').pop();
    const dir = sheetPath.slice(0, sheetPath.lastIndexOf('/'));
    const relPath = `${dir}/_rels/${file}.rels`;
    const xml = await this.zipText(zip, relPath);
    if (!xml) return new Map();
    return this.parseRelationships(this.parseXml(xml), `${dir}/`);
  }

  async parseOoxmlSheet(zip, sheetDoc, sheetPath, sheetRels, styles) {
    const cols = [];
    const rows = [];
    const cellStyles = new Map();
    const tableRanges = [];
    const merges = [];
    const sheetView = this.firstChildByName(this.firstChildByName(sheetDoc.documentElement, 'sheetViews'), 'sheetView');
    const zoomScaleRaw = Number(sheetView?.getAttribute('zoomScale') || sheetView?.getAttribute('zoomScaleNormal') || 100);
    const zoomScale = Number.isFinite(zoomScaleRaw) ? Math.min(400, Math.max(25, zoomScaleRaw)) : 100;

    for (const col of sheetDoc.getElementsByTagName('col')) {
      const min = Number(col.getAttribute('min') || 1) - 1;
      const max = Number(col.getAttribute('max') || min + 1) - 1;
      const width = Number(col.getAttribute('width') || '');
      const hidden = col.getAttribute('hidden') === '1' || col.getAttribute('hidden') === 'true';
      for (let c = min; c <= max; c++) {
        cols[c] = {
          ...(cols[c] || {}),
          hidden,
          width: Number.isFinite(width) ? width : undefined,
          wpx: Number.isFinite(width) ? this.ooxmlColumnWidthToPx(width) : undefined,
        };
      }
    }

    for (const row of sheetDoc.getElementsByTagName('row')) {
      const r = Number(row.getAttribute('r') || 0) - 1;
      if (r < 0) continue;
      const hpt = Number(row.getAttribute('ht') || '');
      rows[r] = {
        ...(rows[r] || {}),
        hidden: row.getAttribute('hidden') === '1' || row.getAttribute('hidden') === 'true',
        hpt: Number.isFinite(hpt) ? hpt : undefined,
        hpx: Number.isFinite(hpt) ? Math.round(hpt * 96 / 72) : undefined,
      };

      const rowStyleIndex = Number(row.getAttribute('s') || '');
      for (const cNode of this.childrenByName(row, 'c')) {
        const ref = cNode.getAttribute('r');
        if (!ref) continue;
        const pos = this.decodeCellRef(ref);
        if (!pos) continue;
        const styleIndex = Number(cNode.getAttribute('s') ?? rowStyleIndex);
        if (Number.isFinite(styleIndex) && styles.cellXfs[styleIndex]) {
          cellStyles.set(`${pos.r}:${pos.c}`, this.cloneStyle(styles.cellXfs[styleIndex]));
        }
      }
    }

    for (const mergeCell of sheetDoc.getElementsByTagName('mergeCell')) {
      const ref = mergeCell.getAttribute('ref');
      const range = ref ? this.decodeRangeRef(ref) : null;
      if (range?.s && range?.e) merges.push(range);
    }

    const tablePartNodes = sheetDoc.getElementsByTagName('tablePart');
    for (const tablePart of tablePartNodes) {
      const relId = tablePart.getAttribute('r:id') || tablePart.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id');
      const tablePath = sheetRels.get(relId);
      if (!tablePath) continue;
      const tableXml = await this.zipText(zip, tablePath);
      if (!tableXml) continue;
      const tableDoc = this.parseXml(tableXml);
      const table = tableDoc.documentElement;
      const ref = table.getAttribute('ref');
      if (ref) {
        const tableStyleInfo = this.firstChildByName(table, 'tableStyleInfo');
        tableRanges.push({
          range: this.decodeRangeRef(ref),
          styleName: tableStyleInfo?.getAttribute('name') || '',
          borderColor: this.tableStyleBorderColor(tableStyleInfo?.getAttribute('name') || ''),
        });
      }
    }

    return { cols, rows, cellStyles, tableRanges, merges, zoomScale };
  }

  getVisibleColumns(ws, ooxmlSheet, range) {
    const cols = [];
    for (let c = range.s.c; c <= range.e.c; c++) {
      if (this.colMeta(ws, ooxmlSheet, c)?.hidden) continue;
      cols.push(c);
    }
    return cols;
  }

  colMeta(ws, ooxmlSheet, c) {
    return { ...(ws['!cols']?.[c] || {}), ...(ooxmlSheet?.cols?.[c] || {}) };
  }

  rowMeta(ws, ooxmlSheet, r) {
    return { ...(ws['!rows']?.[r] || {}), ...(ooxmlSheet?.rows?.[r] || {}) };
  }

  columnWidthPx(ws, ooxmlSheet, c) {
    return this.excelColWidthToPx(this.colMeta(ws, ooxmlSheet, c));
  }

  styleForCell(ooxmlSheet, r, c, fallbackStyle) {
    return ooxmlSheet?.cellStyles?.get(`${r}:${c}`) || fallbackStyle || {};
  }

  applyTableRangeFallbackBorder(element, ooxmlSheet, r, c, style = {}) {
    // Disabled by default. Excel table styles do not necessarily mean actual cell borders.
    // Drawing inferred borders caused false black rectangles on sheets where Excel only
    // shows normal gridlines. Keep this method for custom opt-in extensions only.
    return;
    if (this.hasAnyBorder(style?.border)) return;
    const tableInfo = ooxmlSheet?.tableRanges?.find(info => this.cellInRange(r, c, info.range || info));
    if (!tableInfo) return;
    const color = tableInfo.borderColor || '#b7c0cc';
    element.style.borderTop = element.style.borderTop || `1px solid ${color}`;
    element.style.borderRight = element.style.borderRight || `1px solid ${color}`;
    element.style.borderBottom = element.style.borderBottom || `1px solid ${color}`;
    element.style.borderLeft = element.style.borderLeft || `1px solid ${color}`;
  }

  tableStyleBorderColor(styleName = '') {
    const name = String(styleName);
    const accent = name.match(/Accent(\d+)/i)?.[1];
    if (accent) return this.themeColorToCss(3 + Number(accent), 0.35) || '#b7c0cc';
    const medium = name.match(/Medium(\d+)/i)?.[1];
    if (medium) {
      const palette = ['#9bbb59', '#4f81bd', '#c0504d', '#8064a2', '#4bacc6', '#f79646'];
      return this.applyTint(palette[(Number(medium) - 1) % palette.length], 0.35);
    }
    const light = name.match(/Light(\d+)/i)?.[1];
    if (light) return this.applyTint('#4f81bd', 0.55);
    return '#b7c0cc';
  }

  hasAnyBorder(border = {}) {
    return Boolean(border && ['top', 'right', 'bottom', 'left'].some(side => border[side]?.style));
  }

  cellInRange(r, c, range) {
    return range?.s && range?.e && r >= range.s.r && r <= range.e.r && c >= range.s.c && c <= range.e.c;
  }

  zipText(zip, path) {
    const normalized = path.replace(/^\//, '');
    return zip.file(normalized)?.async('text') || Promise.resolve('');
  }

  parseRelationships(doc, baseDir = '') {
    const rels = new Map();
    for (const rel of doc.getElementsByTagName('Relationship')) {
      const id = rel.getAttribute('Id');
      const target = rel.getAttribute('Target');
      if (!id || !target) continue;
      rels.set(id, this.resolveZipPath(baseDir, target));
    }
    return rels;
  }

  resolveZipPath(baseDir, target) {
    if (target.startsWith('/')) return target.slice(1);
    const parts = `${baseDir}${target}`.split('/');
    const stack = [];
    for (const part of parts) {
      if (!part || part === '.') continue;
      if (part === '..') stack.pop();
      else stack.push(part);
    }
    return stack.join('/');
  }

  parseXml(xml) {
    return new DOMParser().parseFromString(xml, 'application/xml');
  }

  childrenByName(node, name) {
    if (!node) return [];
    return [...node.children].filter(child => child.localName === name || child.nodeName === name);
  }

  firstChildByName(node, name) {
    return this.childrenByName(node, name)[0] || null;
  }

  ooxmlColor(node) {
    if (!node) return {};
    const color = {};
    if (node.hasAttribute('rgb')) color.rgb = node.getAttribute('rgb');
    if (node.hasAttribute('indexed')) color.indexed = Number(node.getAttribute('indexed'));
    if (node.hasAttribute('theme')) color.theme = Number(node.getAttribute('theme'));
    if (node.hasAttribute('tint')) color.tint = Number(node.getAttribute('tint'));
    if (node.hasAttribute('auto')) color.auto = node.getAttribute('auto') === '1' || node.getAttribute('auto') === 'true';
    return color;
  }

  coerceOoxmlValue(value) {
    if (value === '1' || value === 'true') return true;
    if (value === '0' || value === 'false') return false;
    const numeric = Number(value);
    return Number.isFinite(numeric) && value.trim() !== '' ? numeric : value;
  }

  cloneStyle(style) {
    return JSON.parse(JSON.stringify(style || {}));
  }

  ooxmlColumnWidthToPx(width) {
    const mdw = 7;
    if (!Number.isFinite(width)) return 64;
    if (width < 1) return Math.max(8, Math.floor(width * (mdw + 5)));
    return Math.max(8, Math.floor(width * mdw + 5));
  }

  decodeCellRef(ref) {
    const match = String(ref).match(/^([A-Z]+)(\d+)$/i);
    if (!match) return null;
    let c = 0;
    for (const char of match[1].toUpperCase()) c = c * 26 + char.charCodeAt(0) - 64;
    return { r: Number(match[2]) - 1, c: c - 1 };
  }

  decodeRangeRef(ref) {
    const [start, end = start] = String(ref).split(':');
    return { s: this.decodeCellRef(start), e: this.decodeCellRef(end) };
  }

  async renderDocx(buffer) {
    this.docxPages = [];
    this.currentDocxPage = 1;
    this.docxZoom = this.parseZoomAttribute() || 1;

    const shell = document.createElement('div');
    shell.className = 'docx-shell';

    const viewport = document.createElement('div');
    viewport.className = 'docx-viewport';

    const surface = document.createElement('div');
    surface.className = 'docx-surface';
    surface.style.setProperty('--docx-zoom', String(this.docxZoom));
    this.docxSurface = surface;

    const container = document.createElement('div');
    container.className = 'docx-container';

    const bottom = this.createDocxControls(viewport);

    surface.appendChild(container);
    viewport.appendChild(surface);
    shell.appendChild(viewport);
    shell.appendChild(bottom);
    this.contentEl.replaceChildren(shell);

    await renderAsync(buffer, container, null, {
      className: 'docx',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      ignoreFonts: false,
      ignoreLastRenderedPageBreak: false,
      breakPages: true,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      renderComments: true,
      renderAltChunks: true,
      experimental: true,
      trimXmlDeclaration: true,
      useBase64URL: true,
    });

    this.enhanceDocxRendering(container);
    this.refreshDocxPages(viewport);
    this.applyDocxZoom();
    this.updateDocxControls();
  }

  createDocxControls(viewport) {
    const bottom = document.createElement('div');
    bottom.className = 'docx-bottom';

    const prev = document.createElement('button');
    prev.type = 'button';
    prev.textContent = '‹';
    prev.title = 'Предыдущая страница';
    prev.addEventListener('click', () => this.setDocxPage(this.currentDocxPage - 1));

    const pageSelect = document.createElement('select');
    pageSelect.title = 'Страница';
    pageSelect.addEventListener('change', () => this.setDocxPage(Number(pageSelect.value)));
    this.docxPageSelect = pageSelect;

    const label = document.createElement('span');
    label.className = 'docx-page-label';
    label.textContent = 'Стр. 0 / 0';
    this.docxPageLabel = label;

    const next = document.createElement('button');
    next.type = 'button';
    next.textContent = '›';
    next.title = 'Следующая страница';
    next.addEventListener('click', () => this.setDocxPage(this.currentDocxPage + 1));

    const minus = document.createElement('button');
    minus.type = 'button';
    minus.textContent = '−';
    minus.title = 'Уменьшить масштаб';
    minus.addEventListener('click', () => this.setDocxZoom(this.docxZoom - 0.1));

    const zoomSelect = document.createElement('select');
    zoomSelect.title = 'Масштаб DOCX';
    for (const value of [0.5, 0.75, 0.85, 1, 1.1, 1.25, 1.5, 1.75, 2]) {
      const option = document.createElement('option');
      option.value = String(value);
      option.textContent = `${Math.round(value * 100)}%`;
      zoomSelect.appendChild(option);
    }
    zoomSelect.addEventListener('change', () => this.setDocxZoom(Number(zoomSelect.value)));
    this.docxZoomSelect = zoomSelect;

    const plus = document.createElement('button');
    plus.type = 'button';
    plus.textContent = '+';
    plus.title = 'Увеличить масштаб';
    plus.addEventListener('click', () => this.setDocxZoom(this.docxZoom + 0.1));

    viewport.addEventListener('scroll', () => this.updateCurrentDocxPageFromScroll(viewport), { passive: true });

    bottom.appendChild(prev);
    bottom.appendChild(pageSelect);
    bottom.appendChild(label);
    bottom.appendChild(next);
    bottom.appendChild(minus);
    bottom.appendChild(zoomSelect);
    bottom.appendChild(plus);
    return bottom;
  }

  enhanceDocxRendering(container) {
    const pages = [...container.querySelectorAll('section.docx')];
    pages.forEach((page, index) => {
      page.dataset.page = String(index + 1);
      page.dataset.pageLabel = `Стр. ${index + 1}`;
      page.setAttribute('role', 'document');
    });

    for (const table of container.querySelectorAll('table')) {
      table.classList.add('docx-table');
      table.style.borderCollapse = table.style.borderCollapse || 'collapse';
      table.style.maxWidth = table.style.maxWidth || '100%';
    }

    for (const cell of container.querySelectorAll('td, th')) {
      cell.style.verticalAlign = cell.style.verticalAlign || 'top';
      cell.style.overflowWrap = cell.style.overflowWrap || 'break-word';
    }

    for (const paragraph of container.querySelectorAll('td p, th p')) {
      paragraph.style.marginTop = paragraph.style.marginTop || '0px';
      paragraph.style.marginBottom = paragraph.style.marginBottom || '0px';
    }

    for (const image of container.querySelectorAll('img, svg')) {
      image.style.maxWidth = image.style.maxWidth || '100%';
      if (image.tagName.toLowerCase() === 'img') image.loading = 'lazy';
    }
  }

  refreshDocxPages(viewport = this.shadowRoot.querySelector('.docx-viewport')) {
    this.docxPages = [...this.shadowRoot.querySelectorAll('.docx-container section.docx')];
    if (!this.docxPages.length) {
      const single = this.shadowRoot.querySelector('.docx-container');
      if (single) this.docxPages = [single];
    }

    if (this.docxPageSelect) {
      this.docxPageSelect.replaceChildren();
      this.docxPages.forEach((_, index) => {
        const option = document.createElement('option');
        option.value = String(index + 1);
        option.textContent = `Страница ${index + 1}`;
        this.docxPageSelect.appendChild(option);
      });
    }

    this.currentDocxPage = Math.min(Math.max(this.currentDocxPage, 1), Math.max(this.docxPages.length, 1));
    this.updateCurrentDocxPageFromScroll(viewport);
  }

  setDocxPage(pageNumber) {
    if (!this.docxPages.length) return false;
    const page = Math.min(Math.max(Number(pageNumber) || 1, 1), this.docxPages.length);
    this.currentDocxPage = page;
    this.updateDocxControls();
    this.docxPages[page - 1]?.scrollIntoView({ behavior: 'smooth', block: 'start', inline: 'center' });
    this.dispatchEvent(new CustomEvent('docx-page-change', { detail: { page, pageCount: this.docxPages.length } }));
    return true;
  }

  updateCurrentDocxPageFromScroll(viewport = this.shadowRoot.querySelector('.docx-viewport')) {
    if (!viewport || !this.docxPages.length) return;
    const top = viewport.getBoundingClientRect().top;
    let bestIndex = 0;
    let bestDistance = Infinity;
    this.docxPages.forEach((page, index) => {
      const distance = Math.abs(page.getBoundingClientRect().top - top - 16);
      if (distance < bestDistance) {
        bestDistance = distance;
        bestIndex = index;
      }
    });
    const nextPage = bestIndex + 1;
    if (nextPage !== this.currentDocxPage) {
      this.currentDocxPage = nextPage;
      this.updateDocxControls();
    }
  }

  setDocxZoom(value) {
    const zoom = Math.min(4, Math.max(0.25, this.normalizeZoomInput(value) || 1));
    this.docxZoom = Math.round(zoom * 100) / 100;
    this.applyDocxZoom();
    this.updateDocxControls();
    this.dispatchEvent(new CustomEvent('docx-zoom-change', { detail: { zoom: this.docxZoom } }));
  }

  applyDocxZoom() {
    if (this.docxSurface) this.docxSurface.style.setProperty('--docx-zoom', String(this.docxZoom || 1));
  }

  updateDocxControls() {
    if (this.docxPageLabel) this.docxPageLabel.textContent = `Стр. ${this.currentDocxPage} / ${this.docxPages.length || 1}`;
    if (this.docxPageSelect && this.docxPageSelect.options.length) this.docxPageSelect.value = String(this.currentDocxPage);
    if (this.docxZoomSelect) {
      const value = String(this.docxZoom || 1);
      if (![...this.docxZoomSelect.options].some(option => option.value === value)) {
        const option = document.createElement('option');
        option.value = value;
        option.textContent = `${Math.round((this.docxZoom || 1) * 100)}%`;
        this.docxZoomSelect.appendChild(option);
      }
      this.docxZoomSelect.value = value;
    }
  }

  downloadCurrent() {
    if (!this.currentSourceUrl) return;
    const a = document.createElement('a');
    a.href = this.currentSourceUrl;
    a.download = this.currentFilename || 'document';
    a.click();
  }

  reset() {
    if (this.currentObjectUrl) URL.revokeObjectURL(this.currentObjectUrl);
    this.currentObjectUrl = null;
    this.currentSourceUrl = null;
    this.workbook = null;
    this.ooxmlWorkbook = null;
    this.currentSheetName = '';
    this.currentZoom = 1;
    this.zoomSelect = null;
    this.docxPages = [];
    this.currentDocxPage = 1;
    this.docxZoom = 1;
    this.docxSurface = null;
    this.docxPageSelect = null;
    this.docxZoomSelect = null;
    this.docxPageLabel = null;
    this.downloadBtn.hidden = true;
  }

  showLoading(text) {
    this.setTitle(this.currentFilename || 'Документ');
    this.contentEl.innerHTML = `<div class="loading">${this.escape(text)}</div>`;
  }

  showError(error) {
    const message = error instanceof Error ? error.message : String(error);
    this.setTitle('Ошибка просмотра');
    this.downloadBtn.hidden = true;
    this.contentEl.innerHTML = `<div class="error">${this.escape(message)}</div>`;
    this.dispatchEvent(new CustomEvent('viewer-error', { detail: { error, message } }));
  }

  setTitle(title, meta = '') {
    this.titleEl.firstChild.nodeValue = title || 'Документ';
    this.metaEl.textContent = meta ? ` · ${meta}` : '';
  }

  rowHeaderCell(text) {
    const th = document.createElement('th');
    th.className = 'row-head';
    th.textContent = text;
    return th;
  }

  colHeaderCell(text) {
    const th = document.createElement('th');
    th.className = 'col-head';
    th.textContent = text;
    return th;
  }

  columnName(index) {
    let name = '';
    let n = index + 1;
    while (n > 0) {
      const rem = (n - 1) % 26;
      name = String.fromCharCode(65 + rem) + name;
      n = Math.floor((n - 1) / 26);
    }
    return name;
  }

  extensionOf(filename) {
    const clean = String(filename || '').split('?')[0].split('#')[0];
    const match = clean.match(/\.([a-z0-9]+)$/i);
    return match ? match[1].toLowerCase() : '';
  }

  filenameFromContentDisposition(header) {
    if (!header) return '';
    const utfMatch = header.match(/filename\*=UTF-8''([^;]+)/i);
    if (utfMatch) {
      try { return decodeURIComponent(utfMatch[1].trim().replace(/^"|"$/g, '')); } catch { return utfMatch[1]; }
    }
    const asciiMatch = header.match(/filename=([^;]+)/i);
    if (asciiMatch) return asciiMatch[1].trim().replace(/^"|"$/g, '');
    return '';
  }

  nameFromUrl(url) {
    try {
      const parsed = new URL(url, window.location.href);
      return decodeURIComponent(parsed.pathname.split('/').pop() || 'document');
    } catch {
      return String(url).split('/').pop() || 'document';
    }
  }

  escape(value) {
    return String(value).replace(/[&<>"]/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[char]));
  }
}

if (!customElements.get('browser-document-viewer')) {
  customElements.define('browser-document-viewer', BrowserDocumentViewer);
}

export { BrowserDocumentViewer };
