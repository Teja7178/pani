/**
 * ============================================================
 *  app.js — Application Controller
 *  Excel Organizer & Cleaner
 * ============================================================
 *  Orchestrates: file upload → DSA analysis → dashboard →
 *                detail views → search/filter/sort → delete/undo
 *                → download cleaned file
 * ============================================================
 */

'use strict';

/* ──────────────────────────────────────────
   STATE
   ────────────────────────────────────────── */
const State = {
  headers:      [],        // column names
  records:      [],        // full dynamic array of record objects
  stats:        {},        // analysis statistics
  fileName:     '',        // original file name
  currentView:  null,      // 'duplicates' | 'missing' | 'inconsistent' | 'sorted' | 'clean'
  viewRecords:  [],        // records shown in current detail view (may be filtered/sorted)
  sortColIdx:   -1,        // currently sorted column for table header highlighting
  sortDir:      'asc',
  undoStack:    null,      // UndoStack instance
  searchQuery:  '',        // current search string
  modalAction:  null,      // pending modal action function
};

/* ──────────────────────────────────────────
   SCREEN MANAGEMENT
   ────────────────────────────────────────── */
function showScreen(id) {
  document.querySelectorAll('.screen').forEach(s => {
    s.classList.remove('active');
  });
  const target = document.getElementById(id);
  if (target) target.classList.add('active');
}

/* ──────────────────────────────────────────
   TOAST NOTIFICATIONS
   ────────────────────────────────────────── */
let _toastTimer = null;
function toast(msg, type = 'info', duration = 3000) {
  const el = document.getElementById('toast');
  el.textContent = msg;
  el.className = `toast show ${type}`;
  clearTimeout(_toastTimer);
  _toastTimer = setTimeout(() => {
    el.classList.remove('show');
  }, duration);
}

/* ──────────────────────────────────────────
   PROGRESS BAR (for loading screen)
   ────────────────────────────────────────── */
function setProgress(pct, label) {
  document.getElementById('progress-bar').style.width = pct + '%';
  document.getElementById('loading-status').textContent = label;
}

/* ──────────────────────────────────────────
   DRAG & DROP + FILE INPUT HANDLING
   ────────────────────────────────────────── */
function initUpload() {
  const zone  = document.getElementById('drop-zone');
  const input = document.getElementById('file-input');

  // ── Drag & Drop Events ──
  zone.addEventListener('dragover', e => {
    e.preventDefault();
    zone.classList.add('drag-over');
  });

  zone.addEventListener('dragleave', e => {
    if (!zone.contains(e.relatedTarget)) zone.classList.remove('drag-over');
  });

  zone.addEventListener('drop', e => {
    e.preventDefault();
    zone.classList.remove('drag-over');
    const file = e.dataTransfer?.files?.[0];
    if (file) handleFile(file);
  });

  // ── Click to Browse ──
  input.addEventListener('change', () => {
    const file = input.files?.[0];
    if (file) handleFile(file);
    input.value = '';   // reset so same file can be re-selected
  });

  // Click zone (except button) also opens dialog
  zone.addEventListener('click', e => {
    if (e.target.closest('#browse-btn')) return;
    input.click();
  });
}

/* ──────────────────────────────────────────
   PARSE FILE (SheetJS)
   ────────────────────────────────────────── */
function handleFile(file) {
  const ext = file.name.split('.').pop().toLowerCase();
  if (!['xlsx', 'csv'].includes(ext)) {
    toast('Please upload a .xlsx or .csv file.', 'error');
    return;
  }

  State.fileName = file.name;
  showScreen('loading-screen');
  setProgress(10, 'Reading file...');

  const reader = new FileReader();
  reader.onload = e => {
    try {
      setProgress(30, 'Parsing Excel data...');

      // Use SheetJS to parse both xlsx and csv
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type: 'array', cellText: true, cellDates: true });
      const sheetName = workbook.SheetNames[0];
      const ws = workbook.Sheets[sheetName];

      // Convert to 2D array (array of arrays)
      const rawData = XLSX.utils.sheet_to_json(ws, {
        header: 1,
        defval: '',
        raw: false       // keep as strings for consistent comparison
      });

      if (!rawData || rawData.length < 2) {
        showScreen('upload-screen');
        toast('File must have at least a header row and one data row.', 'error');
        return;
      }

      setProgress(50, 'Building record store...');
      const headers = rawData[0].map(h => String(h ?? '').trim());
      const rows    = rawData.slice(1).filter(r => r.some(c => String(c ?? '').trim() !== ''));

      setProgress(70, 'Running DSA algorithms...');

      // Small delay so loading UI renders before heavy JS
      setTimeout(() => {
        const { records, stats } = DSA.analyzeData(rows, headers);

        setProgress(90, 'Building dashboard...');
        State.headers   = headers;
        State.records   = records;
        State.stats     = stats;
        State.undoStack = new DSA.UndoStack();

        setTimeout(() => {
          setProgress(100, 'Done!');
          buildDashboard();
          showScreen('dashboard-screen');
        }, 300);
      }, 100);

    } catch (err) {
      console.error(err);
      showScreen('upload-screen');
      toast('Error parsing file: ' + err.message, 'error');
    }
  };
  reader.readAsArrayBuffer(file);
}

/* ──────────────────────────────────────────
   BUILD DASHBOARD
   ────────────────────────────────────────── */
function buildDashboard() {
  const { stats, headers, fileName } = State;

  // Navbar
  document.getElementById('nav-filename').textContent = fileName;
  document.getElementById('nav-rows').textContent = stats.totalRows + ' rows';

  // Stats strip
  document.getElementById('stat-total').textContent   = stats.totalRows;
  document.getElementById('stat-valid').textContent   = stats.validRows;
  document.getElementById('stat-invalid').textContent = stats.invalidRows;
  document.getElementById('stat-cols').textContent    = stats.colCount;

  // Cards
  document.getElementById('dup-count').textContent  = stats.dupCount;
  document.getElementById('miss-count').textContent = stats.missCount;
  document.getElementById('inc-count').textContent  = stats.incCount;
  document.getElementById('sort-count').textContent = stats.totalRows;

  // Clean count = rows with NO issues at all
  const cleanCount = State.records.filter(r =>
    !r.flags.isDuplicate && !r.flags.isMissing && !r.flags.isInconsistent
  ).length;
  document.getElementById('clean-count').textContent = cleanCount;

  // Before / After bar chart
  updateBeforeAfterChart();
}

function updateBeforeAfterChart() {
  const { stats } = State;
  const currentTotal = State.records.length;
  const maxVal = Math.max(stats.totalRows, 1);

  const beforePct = (stats.totalRows / maxVal) * 100;
  const afterPct  = (currentTotal / maxVal) * 100;
  const dupPct    = (stats.dupCount  / maxVal) * 100;
  const missPct   = (stats.missCount / maxVal) * 100;

  setBarHeight('before-bar', beforePct);
  setBarHeight('after-bar',  afterPct);
  setBarHeight('dup-bar',    dupPct);
  setBarHeight('miss-bar',   missPct);

  document.getElementById('before-num').textContent  = stats.totalRows;
  document.getElementById('after-num').textContent   = currentTotal;
  document.getElementById('dup-bar-num').textContent = stats.dupCount;
  document.getElementById('miss-bar-num').textContent = stats.missCount;
}

function setBarHeight(id, pct) {
  document.getElementById(id).style.height = Math.max(pct, 2) + '%';
}

/* ──────────────────────────────────────────
   DETAIL VIEW — open / close
   ────────────────────────────────────────── */
function openView(viewName) {
  State.currentView = viewName;
  State.searchQuery = '';
  State.sortColIdx  = -1;
  State.sortDir     = 'asc';

  // Reset search input
  document.getElementById('search-input').value = '';

  // Set heading
  const titles = {
    duplicates:   '🔁 Duplicate Records',
    missing:      '⚠️ Missing Values',
    inconsistent: '🚨 Inconsistent Data',
    sorted:       '📊 Sorted Data',
    clean:        '✅ Clean Records Only'
  };
  document.getElementById('detail-heading').textContent = titles[viewName];

  // Populate sort column options
  const sortSel = document.getElementById('sort-col');
  sortSel.innerHTML = '<option value="">— Column —</option>';
  State.headers.forEach((h, i) => {
    const opt = document.createElement('option');
    opt.value = i;
    opt.textContent = h || `Col ${i + 1}`;
    sortSel.appendChild(opt);
  });

  // Reset sort direction
  document.getElementById('sort-dir').value = 'asc';

  // Prepare viewRecords based on view type
  prepareViewRecords(viewName);
  renderTable();
  showScreen('detail-screen');
}

function closeView() {
  // Refresh dashboard stats (records may have been deleted)
  refreshDashboardCounts();
  showScreen('dashboard-screen');
}

/**
 * Prepares State.viewRecords for the selected view.
 * Valid records go first, then problematic records.
 */
function prepareViewRecords(viewName) {
  let problemSet, validSet;

  if (viewName === 'duplicates') {
    problemSet = State.records.filter(r => r.flags.isDuplicate);
    validSet   = State.records.filter(r => !r.flags.isDuplicate);
  } else if (viewName === 'missing') {
    problemSet = State.records.filter(r => r.flags.isMissing);
    validSet   = State.records.filter(r => !r.flags.isMissing);
  } else if (viewName === 'inconsistent') {
    problemSet = State.records.filter(r => r.flags.isInconsistent);
    validSet   = State.records.filter(r => !r.flags.isInconsistent);
  } else if (viewName === 'clean') {
    // ✅ CLEAN VIEW: only rows with absolutely no flags
    State.viewRecords = State.records.filter(r =>
      !r.flags.isDuplicate && !r.flags.isMissing && !r.flags.isInconsistent
    );
    return;
  } else {
    // Sorted view — merge sort all records by first column
    const colIdx  = 0;
    const sorted  = DSA.mergeSort(State.records, colIdx, 'asc');
    State.viewRecords = sorted;
    State.sortColIdx  = colIdx;
    return;
  }

  // Valid records first, then problematic (invalid) records
  State.viewRecords = [...validSet, ...problemSet];
}

/* ──────────────────────────────────────────
   RENDER TABLE
   ────────────────────────────────────────── */
function renderTable() {
  const viewName = State.currentView;
  const records  = getFilteredRecords();

  // ── Build Header ──
  const thead = document.getElementById('table-head');
  thead.innerHTML = '';
  const headerRow = document.createElement('tr');

  // Checkbox column
  const chkTh = document.createElement('th');
  chkTh.className = 'row-check';
  chkTh.innerHTML = '<input type="checkbox" id="select-all-chk" onchange="toggleSelectAll(this)" title="Select all visible rows" />';
  headerRow.appendChild(chkTh);

  // Status column
  const statusTh = document.createElement('th');
  statusTh.textContent = 'Status';
  headerRow.appendChild(statusTh);

  // Data columns
  State.headers.forEach((h, i) => {
    const th = document.createElement('th');
    th.textContent = h || `Col ${i + 1}`;
    th.dataset.colIdx = i;
    if (i === State.sortColIdx) {
      th.classList.add(State.sortDir === 'asc' ? 'sorted-asc' : 'sorted-desc');
    }
    th.addEventListener('click', () => clickSortHeader(i));
    headerRow.appendChild(th);
  });

  thead.appendChild(headerRow);

  // ── Build Body ──
  const tbody = document.getElementById('table-body');
  tbody.innerHTML = '';

  if (records.length === 0) {
    const emptyRow = document.createElement('tr');
    const emptyTd  = document.createElement('td');
    emptyTd.colSpan = State.headers.length + 2;
    emptyTd.textContent = 'No records found.';
    emptyTd.style.cssText = 'text-align:center; padding: 40px; color: var(--text-3);';
    emptyRow.appendChild(emptyTd);
    tbody.appendChild(emptyRow);
  } else {
    records.forEach(rec => {
      tbody.appendChild(buildTableRow(rec, viewName));
    });
  }

  // Update counters
  updateSelectionCount();
  document.getElementById('row-count-label').textContent =
    `Showing ${records.length} of ${State.viewRecords.length} rows`;
}

/**
 * Builds a <tr> element for a single record.
 */
function buildTableRow(rec, viewName) {
  const tr = document.createElement('tr');
  tr.dataset.recordId = rec.id;

  // Determine row class
  const isProblematic = (
    (viewName === 'duplicates'   && rec.flags.isDuplicate) ||
    (viewName === 'missing'      && rec.flags.isMissing) ||
    (viewName === 'inconsistent' && rec.flags.isInconsistent) ||
    (viewName === 'sorted'       && false)
  );
  const hasMissing = rec.flags.isMissing && viewName === 'missing';

  if (hasMissing)      tr.classList.add('row-missing');
  else if (isProblematic) tr.classList.add('row-invalid');
  else                    tr.classList.add('row-valid');

  // Checkbox cell
  const chkTd = document.createElement('td');
  chkTd.className = 'row-check';
  const chk = document.createElement('input');
  chk.type = 'checkbox';
  chk.id   = `chk-${rec.id}`;
  chk.addEventListener('change', () => {
    tr.classList.toggle('row-selected', chk.checked);
    updateSelectionCount();
  });
  chkTd.appendChild(chk);
  tr.appendChild(chkTd);

  // Status badge cell
  const statusTd = document.createElement('td');
  let badgeClass = 'badge-valid', badgeText = 'Valid';
  if (rec.flags.isDuplicate)    { badgeClass = 'badge-dup';  badgeText = 'Duplicate'; }
  else if (rec.flags.isMissing) { badgeClass = 'badge-miss'; badgeText = 'Missing'; }
  else if (rec.flags.isInconsistent) { badgeClass = 'badge-inc'; badgeText = 'Inconsistent'; }
  statusTd.innerHTML = `<span class="row-status-badge ${badgeClass}">${badgeText}</span>`;
  tr.appendChild(statusTd);

  // Data cells
  rec.data.forEach((val, j) => {
    const td = document.createElement('td');
    const isMissingCell      = rec.flags.missingCols?.includes(j);
    const isInconsistentCell = rec.flags.inconsistentCols?.includes(j);

    if (isMissingCell) {
      td.classList.add('cell-missing');
      td.textContent = val === '' || val == null ? '(empty)' : val;
    } else if (isInconsistentCell) {
      td.classList.add('cell-bad');
      td.textContent = val;
    } else {
      td.textContent = val;
    }
    td.title = String(val);   // tooltip for truncated cells
    tr.appendChild(td);
  });

  return tr;
}

/* ──────────────────────────────────────────
   FILTER / SEARCH
   ────────────────────────────────────────── */
function filterTable() {
  State.searchQuery = document.getElementById('search-input').value.toLowerCase().trim();
  renderTable();
}

function getFilteredRecords() {
  if (!State.searchQuery) return State.viewRecords;
  const q = State.searchQuery;
  return State.viewRecords.filter(rec =>
    rec.data.some(v => String(v ?? '').toLowerCase().includes(q))
  );
}

/* ──────────────────────────────────────────
   SORT (in detail view)
   ────────────────────────────────────────── */
function applySortView() {
  const colIdxStr = document.getElementById('sort-col').value;
  const dir       = document.getElementById('sort-dir').value;
  if (colIdxStr === '') return;

  const colIdx = parseInt(colIdxStr, 10);
  State.sortColIdx = colIdx;
  State.sortDir    = dir;

  // Re-sort viewRecords using Merge Sort
  State.viewRecords = DSA.mergeSort(State.viewRecords, colIdx, dir);
  renderTable();
  toast(`Sorted by "${State.headers[colIdx]}" (${dir === 'asc' ? '↑ Ascending' : '↓ Descending'})`, 'info');
}

/** Click on table header to sort */
function clickSortHeader(colIdx) {
  const newDir = (State.sortColIdx === colIdx && State.sortDir === 'asc') ? 'desc' : 'asc';
  State.sortColIdx = colIdx;
  State.sortDir    = newDir;
  document.getElementById('sort-col').value = colIdx;
  document.getElementById('sort-dir').value = newDir;

  State.viewRecords = DSA.mergeSort(State.viewRecords, colIdx, newDir);
  renderTable();
}

/* ──────────────────────────────────────────
   SELECTION MANAGEMENT
   ────────────────────────────────────────── */
function updateSelectionCount() {
  const checked = document.querySelectorAll('#table-body input[type="checkbox"]:checked').length;
  document.getElementById('sel-count').textContent = `${checked} selected`;
}

function selectAllRows() {
  const checkboxes = document.querySelectorAll('#table-body input[type="checkbox"]');
  const allChecked = [...checkboxes].every(c => c.checked);
  checkboxes.forEach(c => {
    c.checked = !allChecked;
    c.closest('tr').classList.toggle('row-selected', !allChecked);
  });
  // Also sync header checkbox
  const headerChk = document.getElementById('select-all-chk');
  if (headerChk) headerChk.checked = !allChecked;
  updateSelectionCount();
}

function toggleSelectAll(headerChk) {
  const checkboxes = document.querySelectorAll('#table-body input[type="checkbox"]');
  checkboxes.forEach(c => {
    c.checked = headerChk.checked;
    c.closest('tr').classList.toggle('row-selected', headerChk.checked);
  });
  updateSelectionCount();
}

/* ──────────────────────────────────────────
   DELETE SELECTED
   ────────────────────────────────────────── */
function deleteSelected() {
  const checkedRows = [...document.querySelectorAll('#table-body input[type="checkbox"]:checked')];
  if (checkedRows.length === 0) {
    toast('No rows selected.', 'error');
    return;
  }

  // Collect IDs to delete
  const deleteIds = new Set(
    checkedRows.map(c => parseInt(c.closest('tr').dataset.recordId, 10))
  );

  // Snapshot deleted records for undo (push onto Stack)
  const snapshot = State.records.filter(r => deleteIds.has(r.id));
  State.undoStack.push(snapshot);

  // Remove from master records array (dynamic array splice O(n))
  State.records = State.records.filter(r => !deleteIds.has(r.id));

  // Remove from viewRecords
  State.viewRecords = State.viewRecords.filter(r => !deleteIds.has(r.id));

  // Re-render immediately
  renderTable();

  toast(`Deleted ${snapshot.length} row(s). Click Undo to restore.`, 'success');
  refreshDashboardCounts();
}

/* ──────────────────────────────────────────
   UNDO (Stack pop)
   ────────────────────────────────────────── */
function undoDelete() {
  if (State.undoStack.isEmpty) {
    toast('Nothing to undo.', 'error');
    return;
  }

  // Pop last deleted snapshot from Stack
  const restored = State.undoStack.pop();

  // Restore to master array — merge back
  State.records = [...State.records, ...restored];

  // Sort by original index to maintain order
  State.records.sort((a, b) => a.originalIdx - b.originalIdx);

  // Rebuild view
  prepareViewRecords(State.currentView);
  renderTable();
  refreshDashboardCounts();

  toast(`Restored ${restored.length} row(s).`, 'success');
}

/* ──────────────────────────────────────────
   REFRESH DASHBOARD COUNTS
   ────────────────────────────────────────── */
function refreshDashboardCounts() {
  const records = State.records;
  const dupCount  = records.filter(r => r.flags.isDuplicate).length;
  const missCount = records.filter(r => r.flags.isMissing).length;
  const incCount  = records.filter(r => r.flags.isInconsistent).length;
  const cleanCount = records.filter(r =>
    !r.flags.isDuplicate && !r.flags.isMissing && !r.flags.isInconsistent
  ).length;
  const total     = records.length;
  const invalid   = records.filter(r =>
    r.flags.isDuplicate || r.flags.isMissing || r.flags.isInconsistent
  ).length;
  const valid = total - invalid;

  document.getElementById('dup-count').textContent   = dupCount;
  document.getElementById('miss-count').textContent  = missCount;
  document.getElementById('inc-count').textContent   = incCount;
  document.getElementById('sort-count').textContent  = total;
  document.getElementById('clean-count').textContent = cleanCount;
  document.getElementById('stat-total').textContent  = total;
  document.getElementById('stat-valid').textContent  = valid;
  document.getElementById('stat-invalid').textContent = invalid;
  document.getElementById('nav-rows').textContent    = total + ' rows';

  updateBeforeAfterChart();
}

/* ──────────────────────────────────────────
   DOWNLOAD CLEANED FILE
   ────────────────────────────────────────── */
function downloadClean() {
  if (!State.records.length) {
    toast('No data to download.', 'error');
    return;
  }

  // Build 2D array: headers + data rows
  const wsData = [
    State.headers,
    ...State.records.map(r => [...r.data])
  ];

  const ws = XLSX.utils.aoa_to_sheet(wsData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Cleaned Data');

  // Generate filename
  const base = State.fileName.replace(/\.[^.]+$/, '');
  const downloadName = `${base}_cleaned.xlsx`;

  XLSX.writeFile(wb, downloadName);
  toast(`Downloaded "${downloadName}"`, 'success');
}

/**
 * Download ONLY the fully valid rows (no duplicates, no missing, no inconsistencies).
 * Uses HashMap filter — O(n) pass through records array.
 */
function downloadCleanOnly() {
  // Filter: keep only rows with zero flags (Dynamic Array filter O(n))
  const cleanRows = State.records.filter(r =>
    !r.flags.isDuplicate && !r.flags.isMissing && !r.flags.isInconsistent
  );

  if (cleanRows.length === 0) {
    toast('No fully clean records found to download!', 'error');
    return;
  }

  const wsData = [
    State.headers,
    ...cleanRows.map(r => [...r.data])
  ];

  const ws = XLSX.utils.aoa_to_sheet(wsData);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Clean Data Only');

  const base = State.fileName.replace(/\.[^.]+$/, '');
  const downloadName = `${base}_clean_only.xlsx`;

  XLSX.writeFile(wb, downloadName);
  toast(`✅ Downloaded ${cleanRows.length} clean rows as "${downloadName}"`, 'success', 4000);
}

/* ──────────────────────────────────────────
   CONFIRM MODAL (Remove All Duplicates)
   ────────────────────────────────────────── */

/**
 * Shows a confirmation modal before bulk-removing all duplicates.
 * @param {'duplicates'} type
 */
function confirmRemoveAll(type) {
  const dupCount = State.records.filter(r => r.flags.isDuplicate).length;
  const keepCount = State.records.filter(r => !r.flags.isDuplicate).length;

  if (dupCount === 0) {
    toast('No duplicate records found!', 'info');
    return;
  }

  // Populate modal content
  document.getElementById('modal-title').textContent = 'Remove All Duplicates?';
  document.getElementById('modal-msg').textContent =
    'This will permanently delete all duplicate rows, keeping only the first occurrence of each record. You can undo this action.';

  document.getElementById('modal-stats').innerHTML = `
    <span class="modal-stat-chip mchip-red">🗑️ ${dupCount} duplicates removed</span>
    <span class="modal-stat-chip mchip-green">✅ ${keepCount} records kept</span>
  `;

  document.getElementById('modal-confirm-btn').textContent = 'Yes, Remove All Duplicates';

  // Store the pending action
  State.modalAction = () => removeAllDuplicates();

  // Show modal
  const modal = document.getElementById('confirm-modal');
  modal.style.display = 'flex';

  // Close on backdrop click
  modal.onclick = (e) => { if (e.target === modal) closeModal(); };
}

function closeModal() {
  document.getElementById('confirm-modal').style.display = 'none';
  State.modalAction = null;
}

function executeModalAction() {
  if (State.modalAction) {
    State.modalAction();
    State.modalAction = null;
  }
  closeModal();
}

/**
 * Removes ALL duplicate records from State.records.
 * Keeps only the first occurrence of each row (HashMap approach O(n)).
 * Pushes deleted batch onto UndoStack for recovery.
 */
function removeAllDuplicates() {
  const toDelete = State.records.filter(r => r.flags.isDuplicate);

  if (toDelete.length === 0) {
    toast('No duplicates found.', 'info');
    return;
  }

  // Push snapshot to undo stack (LIFO Stack)
  State.undoStack.push(toDelete);

  // Remove duplicates (Dynamic Array filter O(n))
  const deleteIds = new Set(toDelete.map(r => r.id));
  State.records = State.records.filter(r => !deleteIds.has(r.id));

  // If we're currently in the duplicates detail view, refresh it
  if (State.currentView === 'duplicates') {
    prepareViewRecords('duplicates');
    renderTable();
  }

  refreshDashboardCounts();
  toast(`✅ Removed ${toDelete.length} duplicate row(s). Undo available.`, 'success', 4000);
}

/* ──────────────────────────────────────────
   RESET APP
   ────────────────────────────────────────── */
function resetApp() {
  State.headers     = [];
  State.records     = [];
  State.stats       = {};
  State.fileName    = '';
  State.currentView = null;
  State.viewRecords = [];
  State.sortColIdx  = -1;
  State.sortDir     = 'asc';
  State.undoStack   = null;
  State.searchQuery = '';
  showScreen('upload-screen');
}

/* ──────────────────────────────────────────
   INIT
   ────────────────────────────────────────── */
document.addEventListener('DOMContentLoaded', () => {
  initUpload();
  showScreen('upload-screen');
});
