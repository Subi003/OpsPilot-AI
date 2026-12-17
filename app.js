// MISFlow application behavior
const MAX_FILE_SIZE_BYTES = 50 * 1024 * 1024;

const SAMPLE_DATA = [
  { Location: 'Bengaluru', Revenue: 1050000, Expense: 740000 },
  { Location: 'Hyderabad', Revenue: 980000, Expense: 700000 },
  { Location: 'Chennai', Revenue: 860000, Expense: 610000 },
  { Location: 'Bengaluru', Revenue: 1160000, Expense: 810000 },
  { Location: 'Pune', Revenue: 730000, Expense: 520000 },
  { Location: 'Hyderabad', Revenue: 890000, Expense: 670000 },
  { Location: 'Chennai', Revenue: 760000, Expense: 540000 },
  { Location: 'Pune', Revenue: 675000, Expense: 495000 },
  { Location: 'Delhi', Revenue: 930000, Expense: 690000 },
  { Location: 'Delhi', Revenue: 1040000, Expense: 780000 }
];

const SAMPLE_EXCEL_ROWS = [
  ['Location', 'Revenue', 'Expense'],
  ...SAMPLE_DATA.map((row) => [row.Location, row.Revenue, row.Expense])
];

const state = {
  files: [],
  rows: [],
  mapping: { location: '', revenue: [], expense: [] },
  reportRows: [],
  summary: null,
  filterText: '',
  sortValue: 'revenue-desc',
  detailSelection: { column: '', value: '', rows: [] }
};

const currencyFormatter = new Intl.NumberFormat('en-IN', {
  style: 'currency', currency: 'INR', maximumFractionDigits: 2
});
const numberFormatter = new Intl.NumberFormat('en-IN', { maximumFractionDigits: 0 });

document.addEventListener('DOMContentLoaded', initializeApp);

function initializeApp() {
  const fileInput = document.getElementById('fileInput');
  const uploadZone = document.getElementById('uploadZone');
  const uploadBtn = document.getElementById('uploadBtn');
  const loadSampleBtn = document.getElementById('loadSampleBtn');
  const clearDataBtn = document.getElementById('clearDataBtn');
  const exportBtn = document.getElementById('exportBtn');
  const searchInput = document.getElementById('reportSearch');
  const sortSelect = document.getElementById('sortBy');
  const downloadSampleExcelBtn = document.getElementById('downloadSampleExcelBtn');
  const menuButton = document.getElementById('menuButton');
  const sidebar = document.getElementById('sidebar');
  const sidebarCloseBtn = document.getElementById('sidebarCloseBtn');
  const sidebarOverlay = document.getElementById('sidebarOverlay');

  if (!fileInput || !uploadZone || !loadSampleBtn || !clearDataBtn || !exportBtn || !searchInput || !sortSelect) {
    console.error('One or more required UI elements are missing.');
    return;
  }

  const openSidebar = () => {
    sidebar?.classList.add('open');
    menuButton?.setAttribute('aria-expanded', 'true');
    if (sidebarOverlay) sidebarOverlay.hidden = false;
  };
  const closeSidebar = (restoreFocus = false) => {
    sidebar?.classList.remove('open');
    menuButton?.setAttribute('aria-expanded', 'false');
    if (sidebarOverlay) sidebarOverlay.hidden = true;
    if (restoreFocus) menuButton?.focus();
  };

  menuButton?.addEventListener('click', openSidebar);
  sidebarCloseBtn?.addEventListener('click', () => closeSidebar(true));
  sidebarOverlay?.addEventListener('click', () => closeSidebar());
  sidebar?.querySelectorAll('a').forEach((link) => link.addEventListener('click', () => {
    sidebar.querySelectorAll('.nav-link').forEach((item) => {
      const isActive = item === link;
      item.classList.toggle('active', isActive);
      if (isActive && link.hash) item.setAttribute('aria-current', 'location');
      else item.removeAttribute('aria-current');
    });
    closeSidebar();
  }));

  uploadBtn?.addEventListener('click', () => fileInput.click());
  fileInput.addEventListener('change', async (event) => {
    const files = Array.from(event.target.files || []);
    if (files.length) {
      await handleFiles(files);
      event.target.value = '';
    }
  });

  ['dragenter', 'dragover'].forEach((type) => {
    uploadZone.addEventListener(type, (event) => {
      event.preventDefault();
      uploadZone.classList.add('dragover');
    });
  });
  uploadZone.addEventListener('dragleave', (event) => {
    event.preventDefault();
    if (event.relatedTarget && uploadZone.contains(event.relatedTarget)) return;
    uploadZone.classList.remove('dragover');
  });
  uploadZone.addEventListener('drop', (event) => {
    event.preventDefault();
    uploadZone.classList.remove('dragover');
  });
  uploadZone.addEventListener('drop', async (event) => {
    const files = Array.from(event.dataTransfer?.files || []);
    if (files.length) await handleFiles(files);
  });

  downloadSampleExcelBtn?.addEventListener('click', downloadSampleExcel);
  loadSampleBtn.addEventListener('click', loadSampleData);
  clearDataBtn.addEventListener('click', clearAllData);
  exportBtn.addEventListener('click', exportCurrentReport);
  searchInput.addEventListener('input', (event) => {
    state.filterText = normalizeSearchText(event.target.value);
    renderReportTable();
  });
  sortSelect.addEventListener('change', (event) => {
    state.sortValue = event.target.value;
    renderReportTable();
  });

  const chatbotToggleBtn = document.getElementById('chatbotToggleBtn');
  const chatbotWidget = document.getElementById('chatbotWidget');
  const chatbotCloseBtn = document.getElementById('chatbotCloseBtn');
  const chatbotForm = document.getElementById('chatbotForm');
  const chatbotInput = document.getElementById('chatbotInput');

  chatbotToggleBtn?.addEventListener('click', () => toggleChatbot());
  chatbotCloseBtn?.addEventListener('click', () => toggleChatbot(false));
  chatbotForm?.addEventListener('submit', (event) => {
    event.preventDefault();
    const value = chatbotInput.value.trim();
    if (value) {
      handleChatbotPrompt(value);
      chatbotInput.value = '';
      chatbotInput.focus();
    }
  });
  document.querySelectorAll('[data-chat-prompt]').forEach((button) => {
    button.addEventListener('click', () => handleChatbotPrompt(button.dataset.chatPrompt || ''));
  });
  document.addEventListener('keydown', (event) => {
    if (event.key !== 'Escape') return;
    if (chatbotWidget && !chatbotWidget.hidden) toggleChatbot(false);
    if (sidebar?.classList.contains('open')) closeSidebar(true);
  });

  if (typeof XLSX === 'undefined') {
    setStatus('error', 'SheetJS could not load. Refresh the page or check the CDN connection.');
  }

  renderAll();
}

function toggleChatbot(forceOpen) {
  const widget = document.getElementById('chatbotWidget');
  if (!widget) return;
  const shouldOpen = typeof forceOpen === 'boolean' ? forceOpen : widget.hidden;
  widget.hidden = !shouldOpen;
  const toggleButton = document.getElementById('chatbotToggleBtn');
  toggleButton?.setAttribute('aria-expanded', String(shouldOpen));
  toggleButton?.setAttribute('aria-label', shouldOpen ? 'Close OpsPilot assistant' : 'Open OpsPilot assistant');
  if (shouldOpen) document.getElementById('chatbotInput')?.focus();
  else toggleButton?.focus();
}

function addChatbotMessage(text, type = 'bot') {
  const container = document.getElementById('chatbotMessages');
  if (!container) return;
  const message = document.createElement('div');
  message.className = `chatbot-message ${type}`;
  message.textContent = text;
  container.appendChild(message);
  while (container.children.length > 100) container.firstElementChild.remove();
  container.scrollTop = container.scrollHeight;
}

function handleChatbotPrompt(prompt) {
  const trimmed = String(prompt || '').trim();
  if (!trimmed) return;
  addChatbotMessage(trimmed, 'user');
  const response = generateChatbotResponse(trimmed);
  window.setTimeout(() => addChatbotMessage(response, 'bot'), 150);
}

function generateChatbotResponse(prompt) {
  const text = prompt.toLowerCase();
  const location = state.mapping.location || 'not selected';
  const revenue = state.mapping.revenue.join(', ') || 'not selected';
  const expense = state.mapping.expense.join(', ') || 'not selected';

  if (!state.rows.length) {
    return 'Load sample data or upload a CSV, XLS, or XLSX file to begin.';
  }
  if (text.includes('map') || text.includes('column')) {
    return `Current mapping: Location = "${location}", Revenue = "${revenue}", Expense = "${expense}".`;
  }
  if (text.includes('export')) {
    return state.summary
      ? 'Use Export CSV to download the current location-wise report.'
      : 'Complete the column mapping before exporting.';
  }
  if (text.includes('summary') || text.includes('revenue') || text.includes('ebitda')) {
    if (!state.summary) return 'Map revenue and expense columns first.';
    return `Revenue ${formatCurrency(state.summary.totalRevenue)}, Expense ${formatCurrency(state.summary.totalExpense)}, EBITDA ${formatCurrency(state.summary.ebitda)}.`;
  }
  return `The dashboard has ${state.rows.length} rows loaded and ${state.summary?.locationCount || 0} locations.`;
}

function normalizeColumnName(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function normalizeSearchText(value) {
  return String(value || '').normalize('NFKD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
}

function normalizeSelectedColumns(value) {
  if (Array.isArray(value)) return value.filter(Boolean);
  return typeof value === 'string' && value ? [value] : [];
}

function isRevenueLikeColumn(column) {
  const value = normalizeColumnName(column);
  return ['revenue', 'sales', 'income', 'turnover', 'amount', 'net sales', 'total revenue'].some((item) => value.includes(item));
}

function isExpenseLikeColumn(column) {
  const value = normalizeColumnName(column);
  return ['expense', 'cost', 'spend', 'salary', 'rent', 'payroll', 'overhead', 'marketing'].some((item) => value.includes(item));
}

function preferMapping(columns) {
  const rules = {
    location: ['branch', 'location', 'store', 'site', 'region', 'city', 'office', 'area'],
    revenue: ['revenue', 'sales', 'income', 'turnover', 'amount', 'net sales', 'total revenue'],
    expense: ['expense', 'cost', 'spend', 'operating expense', 'total expense']
  };
  const matches = {};
  Object.entries(rules).forEach(([key, keywords]) => {
    const found = columns.filter((column) => keywords.some((keyword) => normalizeColumnName(column).includes(keyword)));
    matches[key] = key === 'location' ? (found[0] || '') : found;
  });
  return matches;
}

function isSupportedFile(file) {
  return ['csv', 'xls', 'xlsx'].includes(file.name.split('.').pop()?.toLowerCase() || '');
}

function downloadSampleExcel() {
  if (typeof XLSX === 'undefined') {
    setStatus('error', 'SheetJS did not load correctly.');
    return;
  }
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(SAMPLE_EXCEL_ROWS), 'MISFlow_Data');
  const buffer = XLSX.write(workbook, { bookType: 'xlsx', type: 'array' });
  const url = URL.createObjectURL(new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = `misflow-sample-${formatLocalDate(new Date())}.xlsx`;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  setStatus('success', 'Sample Excel downloaded. Upload it to test the report flow.');
}

async function handleFiles(files) {
  if (document.getElementById('uploadZone')?.getAttribute('aria-busy') === 'true') return;
  const validFiles = [];
  const errors = [];
  const seenFiles = new Set(state.files.map((item) => `${item.name.toLowerCase()}:${item.size}`));
  for (const file of files) {
    if (!isSupportedFile(file)) errors.push(`${file.name} is not supported.`);
    else if (file.size > MAX_FILE_SIZE_BYTES) errors.push(`${file.name} exceeds 50 MB.`);
    else if (seenFiles.has(`${file.name.toLowerCase()}:${file.size}`)) errors.push(`${file.name} is already loaded.`);
    else { seenFiles.add(`${file.name.toLowerCase()}:${file.size}`); validFiles.push(file); }
  }
  if (!validFiles.length) {
    if (errors.length) setStatus('error', errors.join(' '));
    return;
  }

  if (typeof XLSX === 'undefined') {
    setStatus('error', 'Spreadsheet reader is unavailable. Check your connection and refresh the page.');
    return;
  }
  setStatus('info', `Reading ${validFiles.length} file(s)…`);
  const fileInput = document.getElementById('fileInput');
  const uploadZone = document.getElementById('uploadZone');
  if (fileInput) fileInput.disabled = true;
  uploadZone?.setAttribute('aria-busy', 'true');
  const addedFiles = [];
  const fileErrors = [];
  try {
    for (let index = 0; index < validFiles.length; index++) {
      const file = validFiles[index];
    setStatus('info', `Reading ${file.name} (${index + 1} of ${validFiles.length})…`);
    try {
      const rows = await parseWorkbook(file);
      if (!rows.length) fileErrors.push(`${file.name} is empty or has no usable rows.`);
      else addedFiles.push({ name: file.name, size: file.size, rows, rowsCount: rows.length });
    } catch (error) {
      fileErrors.push(`${file.name} could not be read: ${error.message || 'invalid format'}.`);
    }
    }
  } finally {
    if (fileInput) fileInput.disabled = false;
    uploadZone?.setAttribute('aria-busy', 'false');
  }
  if (!addedFiles.length) {
    setStatus('error', fileErrors.join(' '));
    return;
  }

  state.files.push(...addedFiles);
  state.rows = state.files.flatMap((item) => item.rows);
  state.detailSelection = { column: '', value: '', rows: [] };
  buildMappingsFromCurrentData();
  setStatus(fileErrors.length ? 'warning' : 'success', fileErrors.length
    ? `${fileErrors.join(' ')} Some files were skipped.`
    : `${addedFiles.length} file(s) processed successfully (${state.rows.length} rows).`);
  renderAll();
}

async function parseWorkbook(file) {
  const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', raw: false, cellDates: true });
  if (!workbook.SheetNames?.length) throw new Error('The workbook does not contain a readable worksheet.');
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  if (!sheet) throw new Error('No worksheets found');
  return XLSX.utils.sheet_to_json(sheet, { raw: false, defval: '', blankrows: false });
}

function loadSampleData() {
  const rows = SAMPLE_DATA.map((row) => ({ ...row }));
  state.files = [{ name: 'sample-business-report.csv', size: 0, rows, rowsCount: rows.length }];
  state.rows = rows;
  state.filterText = '';
  state.sortValue = 'revenue-desc';
  const search = document.getElementById('reportSearch');
  const sort = document.getElementById('sortBy');
  if (search) search.value = '';
  if (sort) sort.value = 'revenue-desc';
  state.detailSelection = { column: '', value: '', rows: [] };
  buildMappingsFromCurrentData();
  setStatus('success', 'Sample data loaded.');
  renderAll();
}

function clearAllData() {
  state.files = [];
  state.rows = [];
  state.mapping = { location: '', revenue: [], expense: [] };
  state.reportRows = [];
  state.summary = null;
  state.filterText = '';
  state.sortValue = 'revenue-desc';
  state.detailSelection = { column: '', value: '', rows: [] };
  const search = document.getElementById('reportSearch');
  const sort = document.getElementById('sortBy');
  if (search) search.value = '';
  if (sort) sort.value = 'revenue-desc';
  document.getElementById('exportBtn').disabled = true;
  setStatus('info', 'All uploaded data was cleared.');
  renderAll();
}

function getAllColumns(rows) {
  const columns = new Set();
  rows.forEach((row) => Object.keys(row || {}).forEach((key) => columns.add(key)));
  return [...columns];
}

function filterAvailableColumns(columns, selected) {
  const available = new Set(columns);
  return normalizeSelectedColumns(selected).filter((column) => available.has(column));
}

function buildMappingsFromCurrentData() {
  const columns = getAllColumns(state.rows);
  const inferred = preferMapping(columns);
  const previousLocation = typeof state.mapping?.location === 'string' ? state.mapping.location : '';
  const previousRevenue = normalizeSelectedColumns(state.mapping?.revenue);
  const previousExpense = normalizeSelectedColumns(state.mapping?.expense);
  const location = columns.includes(previousLocation) ? previousLocation : (inferred.location || '');
  const revenuePrevious = filterAvailableColumns(columns, previousRevenue);
  const expensePrevious = filterAvailableColumns(columns, previousExpense);

  state.mapping = {
    location,
    revenue: revenuePrevious.length ? revenuePrevious : (inferred.revenue.length ? inferred.revenue : columns.filter(isRevenueLikeColumn).slice(0, 3)),
    expense: expensePrevious.length ? expensePrevious : (inferred.expense.length ? inferred.expense : columns.filter(isExpenseLikeColumn).slice(0, 3))
  };
  renderMappingControls();
}

function setMappingValue(key, value) {
  state.detailSelection = { column: '', value: '', rows: [] };
  if (key === 'location') state.mapping.location = value || '';
  else state.mapping[key] = Array.isArray(value) ? value.filter(Boolean) : normalizeSelectedColumns(value);
}

function renderMappingControls() {
  const grid = document.getElementById('mappingGrid');
  const columns = getAllColumns(state.rows);
  if (!columns.length) {
    grid.innerHTML = '<p class="empty-copy">Upload data to map location, revenue, and expense columns.</p>'; 
    return;
  }
  grid.innerHTML = '';
  const fields = [
    { key: 'location', label: 'Location / branch', multi: false },
    { key: 'revenue', label: 'Revenue columns', multi: true },
    { key: 'expense', label: 'Expense columns', multi: true }
  ];
  fields.forEach(({ key, label, multi }) => {
    const field = document.createElement('div');
    field.className = 'map-field';
    const labelEl = document.createElement('label');
    labelEl.htmlFor = `mapping-${key}`;
    labelEl.textContent = label;
    const select = document.createElement('select');
    select.id = `mapping-${key}`;
    select.setAttribute('aria-label', label);
    if (multi) {
      select.multiple = true;
      select.size = Math.min(columns.length + 1, 6);
      select.setAttribute('aria-describedby', `mapping-${key}-hint`);
    }
    else {
      const option = document.createElement('option');
      option.value = '';
      option.textContent = 'Select a column';
      select.appendChild(option);
    }
    columns.forEach((column) => {
      const option = document.createElement('option');
      option.value = column;
      option.textContent = column;
      if (multi) option.selected = normalizeSelectedColumns(state.mapping[key]).includes(column);
      else option.selected = state.mapping.location === column;
      select.appendChild(option);
    });
    select.addEventListener('change', (event) => {
      const value = multi ? Array.from(event.target.selectedOptions).map((option) => option.value) : event.target.value;
      setMappingValue(key, value);
      renderAll();
    });
    field.append(labelEl, select);
    if (multi) {
      const hint = document.createElement('p');
      hint.id = `mapping-${key}-hint`;
      hint.className = 'empty-copy';
      hint.textContent = 'Hold Ctrl or Command to select multiple columns.';
      field.appendChild(hint);
    }
    grid.appendChild(field);
  });
}

function renderUploadedFiles() {
  const list = document.getElementById('uploadedFilesList');
  list.innerHTML = '';
  if (!state.files.length) {
    list.classList.add('empty');
    list.innerHTML = '<li>No files uploaded yet.</li>'; 
    return;
  }
  list.classList.remove('empty');
  state.files.forEach((item) => {
    const li = document.createElement('li');
    const meta = document.createElement('div');
    meta.className = 'file-meta';
    const name = document.createElement('span');
    name.className = 'file-name';
    name.textContent = item.name;
    const size = document.createElement('span');
    size.className = 'file-size';
    size.textContent = `${item.rowsCount} rows • ${formatBytes(item.size)}`;
    meta.append(name, size);

    const remove = document.createElement('button');
    remove.type = 'button';
    remove.className = 'remove-file-btn';
    remove.textContent = 'Remove';
    remove.setAttribute('aria-label', `Remove ${item.name}`);
    remove.addEventListener('click', () => {
      const index = state.files.findIndex((entry) => entry === item);
      if (index >= 0) {
        state.files.splice(index, 1);
        state.rows = state.files.flatMap((entry) => entry.rows);
        state.detailSelection = { column: '', value: '', rows: [] };
        if (!state.files.length) state.mapping = { location: '', revenue: [], expense: [] };
        else buildMappingsFromCurrentData();
        setStatus('info', `${item.name} removed. ${state.files.length} file(s) remain.`);
        renderAll();
      }
    });
    li.append(meta, remove);
    list.appendChild(li);
  });
}

function renderAll() {
  renderUploadedFiles();
  renderMappingControls();
  renderPreviewTable();
  renderReportTable();
  renderDetailPanel();
}

function renderPreviewTable() {
  const head = document.getElementById('previewTableHead');
  const body = document.getElementById('previewTableBody');
  const note = document.getElementById('previewNote');
  head.innerHTML = '';
  body.innerHTML = '';
  const columns = getAllColumns(state.rows);
  if (!columns.length) {
    if (note) note.textContent = 'Upload a file to preview rows and columns.';
    head.innerHTML = '<th>No data</th>';
    body.innerHTML = '<tr><td>No preview available.</td></tr>'; 
    return;
  }
  const shown = columns.slice(0, 8);
  if (note) note.textContent = `Showing ${Math.min(state.rows.length, 8)} of ${state.rows.length} rows and ${shown.length} of ${columns.length} columns.`;
  shown.forEach((column) => {
    const th = document.createElement('th');
    th.textContent = column;
    head.appendChild(th);
  });
  state.rows.slice(0, 8).forEach((row) => {
    const tr = document.createElement('tr');
    shown.forEach((column) => {
      const td = document.createElement('td');
      const value = row[column];
      td.textContent = formatCellValue(value);
      if (value !== null && value !== undefined && String(value).trim()) {
        td.classList.add('clickable-cell');
        td.tabIndex = 0;
        td.setAttribute('role', 'button');
        td.setAttribute('aria-label', `Show records where ${column} is ${value}`);
        const inspectValue = () => showDetailForValue(column, value);
        td.addEventListener('click', inspectValue);
        td.addEventListener('keydown', (event) => {
          if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); inspectValue(); }
        });
      }
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
}

function showDetailForValue(column, value) {
  const normalized = String(value).trim();
  const rows = state.rows.filter((row) => {
    const value = String(row[column] ?? '').trim();
    return value === normalized || (column === state.mapping.location && normalized === 'Unassigned' && !value);
  });
  state.detailSelection = { column, value: normalized, rows };
  renderDetailPanel();
}

function renderDetailPanel() {
  const summary = document.getElementById('detailSummary');
  const head = document.getElementById('detailTableHead');
  const body = document.getElementById('detailTableBody');
  if (!summary || !head || !body) return;

  const { column, value, rows } = state.detailSelection;
  if (!column || !value || !rows.length) {
    summary.textContent = 'Click a value in the preview or report to inspect matching records.';
    head.innerHTML = '';
    body.innerHTML = '<tr><td colspan="1" class="detail-empty">No matching records yet.</td></tr>';
    return;
  }
  const columns = getAllColumns(rows);
  summary.textContent = `Showing ${rows.length} record${rows.length === 1 ? '' : 's'} for ${column} = ${value}.`;
  head.innerHTML = '';
  body.innerHTML = '';
  columns.forEach((columnName) => {
    const th = document.createElement('th');
    th.textContent = columnName;
    head.appendChild(th);
  });
  rows.forEach((row) => {
    const tr = document.createElement('tr');
    columns.forEach((columnName) => {
      const td = document.createElement('td');
      td.textContent = formatCellValue(row[columnName]);
      tr.appendChild(td);
    });
    body.appendChild(tr);
  });
}

function parseCurrency(value) {
  const raw = String(value ?? '').trim();
  if (!raw) return null;
  const accountingNegative = /^\(.*\)$/.test(raw);
  const normalized = raw.replace(/^\((.*)\)$/, '$1');
  const parsed = Number(normalized.replace(/[$£€₹,]/g, '').replace(/\s+/g, ''));
  return Number.isFinite(parsed) ? (accountingNegative ? -Math.abs(parsed) : parsed) : null;
}

function formatCurrency(value) {
  return currencyFormatter.format(Number(value || 0));
}

function formatLocalDate(date) {
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, '0');
  const day = String(date.getDate()).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

function formatBytes(bytes) {
  if (!bytes) return '0 KB';
  const units = ['B', 'KB', 'MB', 'GB'];
  let value = bytes;
  let index = 0;
  while (value >= 1024 && index < units.length - 1) {
    value /= 1024;
    index++;
  }
  return `${numberFormatter.format(value)} ${units[index]}`;
}

function formatCellValue(value) {
  return value === null || value === undefined ? '' : String(value).trim();
}

function sumSelectedColumns(row, columns) {
  return columns
    .map((column) => parseCurrency(row[column]))
    .filter((value) => value !== null && Number.isFinite(value))
    .reduce((sum, value) => sum + value, 0);
}

function buildReport() {
  const locationColumn = state.mapping.location;
  const revenueColumns = normalizeSelectedColumns(state.mapping.revenue);
  const expenseColumns = normalizeSelectedColumns(state.mapping.expense);
  const totals = new Map();

  state.rows.forEach((row) => {
    const location = String(row[locationColumn] ?? '').trim() || 'Unassigned';
    if (!totals.has(location)) totals.set(location, { location, revenue: 0, expense: 0 });
    const entry = totals.get(location);
    entry.revenue += sumSelectedColumns(row, revenueColumns);
    entry.expense += sumSelectedColumns(row, expenseColumns);
  });

  const rows = [...totals.values()].map((entry) => ({
    ...entry,
    ebitda: entry.revenue - entry.expense,
    isTotal: false
  }));
  const totalRevenue = rows.reduce((sum, row) => sum + row.revenue, 0);
  const totalExpense = rows.reduce((sum, row) => sum + row.expense, 0);
  rows.push({
    location: 'Total',
    revenue: totalRevenue,
    expense: totalExpense,
    ebitda: totalRevenue - totalExpense,
    isTotal: true
  });

  return {
    rows,
    summary: {
      totalRevenue,
      totalExpense,
      ebitda: totalRevenue - totalExpense,
      locationCount: totals.size
    }
  };
}

function applySorting(rows, value) {
  const sorted = [...rows];
  switch (value) {
    case 'revenue-asc': return sorted.sort((a, b) => (a.revenue - b.revenue) || a.location.localeCompare(b.location, undefined, { sensitivity: 'base' }));
    case 'ebitda-desc': return sorted.sort((a, b) => (b.ebitda - a.ebitda) || a.location.localeCompare(b.location, undefined, { sensitivity: 'base' }));
    case 'ebitda-asc': return sorted.sort((a, b) => (a.ebitda - b.ebitda) || a.location.localeCompare(b.location, undefined, { sensitivity: 'base' }));
    case 'location-asc': return sorted.sort((a, b) => a.location.localeCompare(b.location, undefined, { sensitivity: 'base' }));
    default: return sorted.sort((a, b) => (b.revenue - a.revenue) || a.location.localeCompare(b.location, undefined, { sensitivity: 'base' }));
  }
}

function renderReportTable() {
  const body = document.getElementById('reportTableBody');
  const resultCount = document.getElementById('reportResultCount');
  body.innerHTML = '';
  const location = state.mapping.location;
  const revenue = normalizeSelectedColumns(state.mapping.revenue);
  const expense = normalizeSelectedColumns(state.mapping.expense);

  if (!state.rows.length || !location || !revenue.length || !expense.length) {
    if (resultCount) resultCount.textContent = 'Map columns to see locations.';
    state.reportRows = [];
    state.summary = null;
    body.innerHTML = '<tr><td colspan="4">Complete the column mapping to generate the report.</td></tr>';
    document.getElementById('exportBtn').disabled = true;
    document.getElementById('chartBars').innerHTML = '';
    updateKpiCards();
    return;
  }

  const report = buildReport();
  state.reportRows = report.rows;
  state.summary = report.summary;
  document.getElementById('exportBtn').disabled = false;

  const filtered = report.rows.filter((row) =>
    !row.isTotal && (!state.filterText || normalizeSearchText(row.location).includes(state.filterText))
  );
  const sorted = applySorting(filtered, state.sortValue);
  if (resultCount) resultCount.textContent = `${sorted.length} location${sorted.length === 1 ? '' : 's'} shown`;

  if (!sorted.length) {
    body.innerHTML = '<tr><td colspan="4">No matching locations found for your search.</td></tr>';
    renderChart([]);
    updateKpiCards();
    return;
  }

  const visibleRows = state.filterText ? sorted : [...sorted, report.rows.find((row) => row.isTotal)].filter(Boolean);
  visibleRows.forEach((row) => {
    const tr = document.createElement('tr');
    if (row.isTotal) tr.classList.add('total-row');

    const locationCell = document.createElement('td');
    locationCell.textContent = row.location;
    if (!row.isTotal) {
      locationCell.classList.add('clickable-value');
      locationCell.tabIndex = 0;
      locationCell.setAttribute('role', 'button');
      locationCell.setAttribute('aria-label', `Show records for ${row.location}`);
      const inspectLocation = () => showDetailForValue(state.mapping.location, row.location);
      locationCell.addEventListener('click', inspectLocation);
      locationCell.addEventListener('keydown', (event) => {
        if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); inspectLocation(); }
      });
    }
    const revenueCell = document.createElement('td');
    revenueCell.textContent = formatCurrency(row.revenue);
    const expenseCell = document.createElement('td');
    expenseCell.textContent = formatCurrency(row.expense);
    const ebitdaCell = document.createElement('td');
    ebitdaCell.textContent = formatCurrency(row.ebitda);
    ebitdaCell.classList.toggle('negative', row.ebitda < 0);
    ebitdaCell.classList.toggle('positive', row.ebitda >= 0);

    tr.append(locationCell, revenueCell, expenseCell, ebitdaCell);
    body.appendChild(tr);
  });

  renderChart(sorted.filter((row) => !row.isTotal));
  updateKpiCards();
}

function renderChart(rows) {
  const chart = document.getElementById('chartBars');
  chart.innerHTML = '';
  if (!rows.length) {
    chart.innerHTML = '<p class="empty-copy">No chart data available.</p>'; 
    return;
  }
  const max = rows.reduce((largest, row) => Math.max(largest, Math.abs(row.revenue)), 1);
  rows.slice(0, 6).forEach((row) => {
    const wrap = document.createElement('div');
    wrap.className = 'chart-row';
    wrap.setAttribute('role', 'img');
    wrap.setAttribute('aria-label', `${row.location}: revenue ${formatCurrency(row.revenue)}`);
    const top = document.createElement('div');
    top.className = 'chart-row-top';
    const label = document.createElement('span');
    label.textContent = row.location;
    const value = document.createElement('span');
    value.textContent = formatCurrency(row.revenue);
    top.append(label, value);

    const track = document.createElement('div');
    track.className = 'bar-track';
    const fill = document.createElement('div');
    fill.className = 'bar-fill';
    fill.style.width = row.revenue === 0 ? '0%' : `${Math.min(100, Math.max((Math.abs(row.revenue) / max) * 100, 6))}%`;
    track.appendChild(fill);
    wrap.append(top, track);
    chart.appendChild(wrap);
  });
}

function updateKpiCards() {
  const summary = state.summary;
  const values = {
    kpiRevenue: '₹0',
    kpiExpense: '₹0',
    kpiEbitda: '₹0',
    kpiLocations: '0'
  };
  if (summary) {
    values.kpiRevenue = formatCurrency(summary.totalRevenue);
    values.kpiExpense = formatCurrency(summary.totalExpense);
    values.kpiEbitda = formatCurrency(summary.ebitda);
    values.kpiLocations = String(summary.locationCount);
  }
  Object.entries(values).forEach(([id, value]) => {
    const card = document.getElementById(id);
    if (card) card.textContent = value;
  });
  const ebitda = document.getElementById('kpiEbitda');
  ebitda?.classList.toggle('negative', Boolean(summary && summary.ebitda < 0));
}

function sanitizeCsvCell(value) {
  if (typeof value === 'number' && Number.isFinite(value)) return String(value);
  const text = String(value ?? '');
  return /^[\u0000-\u0020\uFEFF]*[=+\-@]/.test(text) ? `'${text}` : text;
}

function exportCurrentReport() {
  if (!state.summary || !state.reportRows.length) {
    setStatus('warning', 'There is no report to export yet.');
    return;
  }
  const rows = state.reportRows.filter((row) => !row.isTotal);
  const total = state.reportRows.find((row) => row.isTotal);
  const csv = [
    ['Location', 'Revenue', 'Expense', 'EBITDA'],
    ...rows.map((row) => [row.location, row.revenue, row.expense, row.ebitda]),
    ['Total', total?.revenue || 0, total?.expense || 0, total?.ebitda || 0]
  ].map((row) => row.map((cell) => {
    const safe = sanitizeCsvCell(cell);
    return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
  }).join(',')).join('\r\n');

  const url = URL.createObjectURL(new Blob(['\uFEFF', csv], { type: 'text/csv;charset=utf-8;' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = `misflow-report-${formatLocalDate(new Date())}.csv`;
  link.click();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
  setStatus('success', `CSV export created with ${rows.length} location rows.`);
}

function setStatus(type, message) {
  const banner = document.getElementById('statusBanner');
  if (!banner) return;
  banner.className = `status-banner ${type}`;
  banner.textContent = message;
}

window.addEventListener('beforeunload', () => {
  // Uploaded financial data is intentionally not persisted.
});

